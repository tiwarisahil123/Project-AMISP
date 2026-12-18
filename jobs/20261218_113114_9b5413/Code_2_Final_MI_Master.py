#!/usr/bin/env python3
"""Code 2 - build the final MI master from Code 1 consolidated CSVs.

Folder layout expected (same project folder and Input folder as Code 1):
    Project_Folder/
        Code_1_Source_Consolidation.py
        Code_2_Final_MI_Master.py
        Input/
            HES 26-11-2026.xlsx (or HES .xlsx/.xlsm file)
            HES Billing .xlsb/.xlsx file OR a ZIP containing billing CSV files
        Output/
            Consolidated/       (created by Code 1)
            Final/               (created by this script)
            _Code2_Work/         (temporary SQLite lookup database)

Install dependencies with: python -m pip install openpyxl pyxlsb\n\nThe script uses SQLite-backed indexed lookups so the large CSV masters are
processed without loading every source file into RAM at once.
"""

from __future__ import annotations

import csv
import io
import re
import sqlite3
import sys
import time
import zipfile
from collections import Counter
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Iterable

try:
    from openpyxl import load_workbook
except ImportError as exc:  # pragma: no cover - runtime guidance
    raise SystemExit(
        "Missing dependency: openpyxl. Install it with: python -m pip install openpyxl pyxlsb"
    ) from exc


# ---------------------------------------------------------------------------
# CONFIGURATION
# ---------------------------------------------------------------------------

PROJECT_DIR = Path(__file__).resolve().parent
INPUT_DIR = PROJECT_DIR / "Input"
CONSOLIDATED_DIR = PROJECT_DIR / "Output" / "Consolidated"
FINAL_DIR = PROJECT_DIR / "Output" / "Final"
WORK_DIR = PROJECT_DIR / "Output" / "_Code2_Work"
DB_PATH = WORK_DIR / "code2_lookup.sqlite"

FILES = {
    "mi": CONSOLIDATED_DIR / "MI_Master.csv",
    "mdm": CONSOLIDATED_DIR / "MDM_Master.csv",
    "pd": CONSOLIDATED_DIR / "PD_Master.csv",
    "billing": CONSOLIDATED_DIR / "Billing_Master.csv",
    "sat": CONSOLIDATED_DIR / "SAT_Master.csv",
    "sm": CONSOLIDATED_DIR / "SM_to_SM_Master.csv",
    "complaints": CONSOLIDATED_DIR / "Combined_Complaints.csv",
    "tdpd": CONSOLIDATED_DIR / "TD_PD_Master.csv",
}

OUTPUT_FILE = FINAL_DIR / "Final_MI_Master.csv"
SUMMARY_FILE = FINAL_DIR / "Part2_Summary.csv"

OUTPUT_COLUMNS = [
    "Type",
    "MI Date (All MIs including DTR, Feeder , Consumer )",
    "MI Date",
    "Raised Complaint Date",
    "Master Creation Date",
    "Region",
    "Circle",
    "Division",
    "DC/Zone",
    "SS",
    "DTR",
    "Feeder (All)",
    "Installer ID(Installer)",
    "Contractor ID",
    "Consumer No./IVRS",
    "MSN",
    "SM to SM",
    "SM to SM Installer",
    "Present MSN",
    "SIM Number",
    "SIM Type",
    "Is SIM Change",
    "Old SIM Number",
    "Old SIM Type",
    "New SIM Number",
    "New SIM Type",
    "Comm Status",
    "Comm Time",
    "Comm (True/False)",
    "Comm Description",
    "Master Status",
    "PD Status",
    "Billing Status",
    "SAT No",
    "SAT Status",
    "Master Present - Billing Present",
    "SAT Meter - Bill Present",
    "DISCOM Approval Status on MI",
    "Contractor Approval Status on MI",
    "Supervisor Approval Status on MI",
    "Complaints Status",
    "HES Billing Status",
    "Codified Remarks",
    "SubRemarks",
    "Other Remarks",
    "Manual Read",
    "Action Perform ID",
    "TD/PD Discom Approval Status",
    "TD/PD DIscom Approval Status Time",
]

BATCH_SIZE = 20_000
RECENT_COMM_HOURS = 72  # Kept from the supplied reference script.


# ---------------------------------------------------------------------------
# COMMON HELPERS
# ---------------------------------------------------------------------------

def log(message: str) -> None:
    print(message, flush=True)


def clean_header(value: Any) -> str:
    """Normalize a column name for case/punctuation-insensitive matching."""
    return re.sub(r"[^a-z0-9]+", "", str(value or "").strip().lower())


def clean_key(value: Any) -> str:
    """Normalize meter/consumer identifiers without changing their characters."""
    if value is None:
        return ""
    text = str(value).strip().upper()
    if text in {"", "NAN", "NONE", "NULL", "#N/A", "N/A"}:
        return ""
    # Prevent numeric IDs that were rendered as 12345.0 from failing a join.
    if re.fullmatch(r"\d+\.0", text):
        text = text[:-2]
    return text


def safe_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, (datetime, date)):
        return value.isoformat(sep=" ") if isinstance(value, datetime) else value.isoformat()
    text = str(value).strip()
    if text.lower() in {"nan", "none", "null"}:
        return ""
    return text


def parse_datetime(value: Any) -> datetime | None:
    """Parse the date/time formats used in the provided exports."""
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.replace(tzinfo=None)
    if isinstance(value, date):
        return datetime.combine(value, datetime.min.time())
    text = str(value).strip()
    if not text or text.lower() in {"nan", "none", "null", "#n/a"}:
        return None

    formats = (
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d %H:%M",
        "%Y-%m-%dT%H:%M:%S",
        "%Y-%m-%d",
        "%d-%b-%Y %H:%M:%S",
        "%d-%b-%Y %H:%M",
        "%d-%b-%Y",
        "%d-%B-%Y %H:%M:%S",
        "%d-%B-%Y",
        "%m/%d/%Y %I:%M:%S %p",
        "%m/%d/%Y %I:%M %p",
        "%m/%d/%Y %H:%M:%S",
        "%m/%d/%Y",
        "%d-%m-%Y %H:%M:%S",
        "%d-%m-%Y",
    )
    for fmt in formats:
        try:
            return datetime.strptime(text, fmt)
        except ValueError:
            pass
    # ISO strings with fractional seconds or a timezone suffix.
    try:
        return datetime.fromisoformat(text.replace("Z", "+00:00")).replace(tzinfo=None)
    except ValueError:
        return None


def dt_sort(value: Any) -> str:
    parsed = parse_datetime(value)
    return parsed.strftime("%Y-%m-%d %H:%M:%S.%f") if parsed else "0000-00-00 00:00:00.000000"


def truth_value(value: Any) -> bool | None:
    if isinstance(value, bool):
        return value
    text = str(value or "").strip().lower()
    if text in {"1", "true", "yes", "y", "ok", "communicated", "in communication"}:
        return True
    if text in {"0", "false", "no", "n", "not communicated", "non communication", "not in communication"}:
        return False
    return None


def make_header_map(fieldnames: Iterable[str]) -> dict[str, str]:
    result: dict[str, str] = {}
    for name in fieldnames:
        key = clean_header(name)
        if key and key not in result:
            result[key] = name
    return result


def getv(row: dict[str, Any], hmap: dict[str, str], *aliases: str) -> str:
    for alias in aliases:
        actual = hmap.get(clean_header(alias))
        if actual is not None:
            value = safe_text(row.get(actual, ""))
            if value:
                return value
    return ""


def read_csv_dicts(path: Path):
    """Open a consolidated CSV as a streaming DictReader."""
    if not path.exists():
        raise FileNotFoundError(f"Required consolidated source not found: {path}")
    fh = path.open("r", encoding="utf-8-sig", errors="replace", newline="")
    reader = csv.DictReader(fh)
    if not reader.fieldnames:
        fh.close()
        raise ValueError(f"The CSV has no header row: {path}")
    return fh, reader, make_header_map(reader.fieldnames)


def insert_batches(connection: sqlite3.Connection, sql: str, records: list[tuple]) -> None:
    if records:
        connection.executemany(sql, records)
        records.clear()


def make_db() -> sqlite3.Connection:
    WORK_DIR.mkdir(parents=True, exist_ok=True)
    if DB_PATH.exists():
        DB_PATH.unlink()
    db = sqlite3.connect(DB_PATH)
    db.execute("PRAGMA journal_mode=OFF")
    db.execute("PRAGMA synchronous=OFF")
    db.execute("PRAGMA temp_store=MEMORY")
    db.execute("PRAGMA cache_size=-100000")
    db.executescript(
        """
        CREATE TABLE mdm (
            msn TEXT, ivrs TEXT, source_type TEXT, connection_status TEXT,
            creation_date TEXT, creation_sort TEXT
        );
        CREATE TABLE pd (
            msn TEXT, ivrs TEXT, connection_status TEXT, pd_date TEXT, pd_sort TEXT
        );
        CREATE TABLE billing (
            msn TEXT, billing_timestamp TEXT, billing_sort TEXT
        );
        CREATE TABLE sat (
            match_msn TEXT, sat_no TEXT, sat_msn TEXT, present_msn TEXT,
            meter_type TEXT, installation_date TEXT
        );
        CREATE TABLE sm (
            old_msn TEXT, new_msn TEXT, key_type TEXT, key_value TEXT,
            install_date TEXT, install_sort TEXT, source_type TEXT, installer_id TEXT
        );
        CREATE TABLE complaints (
            msn TEXT, key_type TEXT, key_value TEXT, raised_date TEXT, raised_sort TEXT,
            complaint_status TEXT, codified_remarks TEXT, subremarks TEXT,
            closure_remark TEXT, action_remark TEXT, manual_read TEXT, action_perform_id TEXT,
            is_sim_change TEXT, old_sim_number TEXT, new_sim_number TEXT
        );
        CREATE TABLE feeder_ss (feeder_code TEXT, ss TEXT);
        CREATE TABLE mdm_feeder_ss (feeder_code TEXT, ss TEXT);
        CREATE TABLE tdpd (
            msn TEXT, consumer_no TEXT, raised_date TEXT, raised_sort TEXT,
            approval_status TEXT, approval_time TEXT, approval_sort TEXT
        );
        CREATE TABLE hes (
            msn TEXT, communicated TEXT, comm_time TEXT, comm_sort TEXT, description TEXT
        );
        CREATE TABLE hes_billing (msn TEXT PRIMARY KEY);
        CREATE TABLE hes_billing_meta (source_found INTEGER NOT NULL);
        CREATE TABLE airtel_sims (sim_number TEXT PRIMARY KEY);
        """
    )
    return db


# ---------------------------------------------------------------------------
# LOAD CONSOLIDATED SOURCES INTO SQLITE LOOKUPS
# ---------------------------------------------------------------------------

def is_missing_text(value: Any) -> bool:
    return safe_text(value).strip().upper() in {"", "#N/A", "N/A", "NA", "NAN", "NONE", "NULL"}


def code_from_label(value: Any) -> str:
    """Extract the code from legacy labels formatted as Name (Code)."""
    text = safe_text(value).strip()
    if is_missing_text(text):
        return ""
    match = re.search(r"\(([^()]*)\)\s*$", text)
    return clean_key(match.group(1)) if match else ""


def load_feeder_ss(db: sqlite3.Connection) -> int:
    """Build a feeder-code -> most frequently reported Substation lookup.

    A feeder is expected to belong to one Substation. If a few source rows
    disagree, the most frequently occurring nonblank SS is selected.
    """
    fh, reader, hm = read_csv_dicts(FILES["mi"])
    count = 0
    batch: list[tuple[str, str]] = []
    try:
        for row in reader:
            feeder_code = clean_key(
                getv(row, hm, "Feeder Code") or code_from_label(getv(row, hm, "Feeder", "Feeder Name"))
            )
            ss = getv(row, hm, "Substation", "SubStation", "Sub Station", "Substation Name")
            if is_missing_text(ss):
                continue
            if feeder_code:
                batch.append((feeder_code, ss.strip()))
                count += 1
                if len(batch) >= BATCH_SIZE:
                    db.executemany("INSERT INTO feeder_ss VALUES (?,?)", batch)
                    batch.clear()
        if batch:
            db.executemany("INSERT INTO feeder_ss VALUES (?,?)", batch)
    finally:
        fh.close()

    db.execute("CREATE INDEX idx_feeder_ss_code ON feeder_ss(feeder_code)")
    # Pick the modal SS for each feeder code, making the mapping deterministic.
    db.execute("""
        CREATE TABLE feeder_ss_best AS
        SELECT feeder_code, ss
        FROM (
            SELECT feeder_code, ss,
                   ROW_NUMBER() OVER (
                       PARTITION BY feeder_code
                       ORDER BY COUNT(*) DESC, ss
                   ) AS rn
            FROM feeder_ss
            GROUP BY feeder_code, ss
        )
        WHERE rn = 1
    """)
    db.execute("CREATE UNIQUE INDEX idx_feeder_ss_best_code ON feeder_ss_best(feeder_code)")
    db.commit()
    log(f"[SS MAP] {count:,} feeder/substation source rows indexed")
    return count


def lookup_feeder_ss(db: sqlite3.Connection, feeder_code: str) -> str:
    if not feeder_code:
        return ""
    row = db.execute(
        "SELECT ss FROM feeder_ss_best WHERE feeder_code=? LIMIT 1",
        (feeder_code,),
    ).fetchone()
    if row and row[0]:
        return row[0]
    # Second-level fallback: use the feeder/substation relationship in MDM.
    row = db.execute(
        "SELECT ss FROM mdm_feeder_ss_best WHERE feeder_code=? LIMIT 1",
        (feeder_code,),
    ).fetchone()
    return row[0] if row else ""


def normalize_sim_number(value: Any) -> str:
    """Normalize SIM ICCID values, including Excel's leading apostrophe marker."""
    text = safe_text(value).strip().strip('"').strip()
    while text.startswith("'"):
        text = text[1:].strip()
    text = re.sub(r"\\s+", "", text)
    if text.lower() in {"", "nan", "none", "null", "#n/a", "n/a"}:
        return ""
    return text.upper()


def find_airtel_sim_file() -> Path:
    candidates = [
        p for p in INPUT_DIR.rglob("*")
        if p.is_file()
        and p.suffix.lower() in {".xlsx", ".xlsm"}
        and "airtel" in p.name.lower()
        and "sim" in p.name.lower()
    ]
    if not candidates:
        raise FileNotFoundError(
            "Airtel SIM inventory not found. Place 'Airtel SIM details.xlsx' "
            "inside the project's Input folder."
        )
    return sorted(candidates, key=lambda p: p.name.lower())[0]


def load_airtel_sims(db: sqlite3.Connection) -> int:
    path = find_airtel_sim_file()
    log(f"[SIM] Reading Airtel inventory: {path.name}")
    workbook = load_workbook(path, read_only=True, data_only=True)
    count = 0
    try:
        sheet = workbook.active
        rows = sheet.iter_rows(values_only=True)
        headers = next(rows, None)
        if not headers:
            raise ValueError(f"Airtel SIM inventory has no header row: {path.name}")
        hmap = make_header_map([safe_text(h) for h in headers])
        sim_col = hmap.get(clean_header("SIM_NO")) or hmap.get(clean_header("SIM Number"))
        if sim_col is None:
            raise ValueError(
                f"SIM_NO column not found in Airtel inventory: {path.name}. "
                f"Available columns: {[safe_text(h) for h in headers]}"
            )
        header_names = [safe_text(h) for h in headers]
        sim_index = next(i for i, h in enumerate(header_names) if clean_header(h) == clean_header(sim_col))
        batch: list[tuple[str]] = []
        for values in rows:
            raw = values[sim_index] if sim_index < len(values) else None
            sim = normalize_sim_number(raw)
            if not sim:
                continue
            batch.append((sim,))
            if len(batch) >= BATCH_SIZE:
                db.executemany("INSERT OR IGNORE INTO airtel_sims VALUES (?)", batch)
                count += len(batch)
                batch.clear()
        if batch:
            db.executemany("INSERT OR IGNORE INTO airtel_sims VALUES (?)", batch)
            count += len(batch)
    finally:
        workbook.close()
    db.commit()
    actual = db.execute("SELECT COUNT(*) FROM airtel_sims").fetchone()[0]
    log(f"[SIM] Airtel SIM numbers indexed: {actual:,}")
    return actual


def classify_sim_type(db: sqlite3.Connection, sim_number: str) -> str:
    normalized = normalize_sim_number(sim_number)
    if not normalized:
        return ""
    found = db.execute(
        "SELECT 1 FROM airtel_sims WHERE sim_number=? LIMIT 1",
        (normalized,),
    ).fetchone()
    return "Airtel" if found else "Jio"


def load_mdm(db: sqlite3.Connection) -> int:
    path = FILES["mdm"]
    fh, reader, hm = read_csv_dicts(path)
    count = 0
    batch: list[tuple] = []
    sql = "INSERT INTO mdm VALUES (?,?,?,?,?,?)"
    try:
        mdm_ss_batch: list[tuple[str, str]] = []
        for row in reader:
            # MDM DTR/Feeder master rows may not contain an MSN. Capture their
            # feeder-to-substation relationship before applying the MSN filter.
            feeder_code_for_ss = clean_key(
                getv(row, hm, "Feeder Code", "Feeder ID", "Feeder Id")
                or code_from_label(getv(row, hm, "Feeder", "Feeder Name"))
            )
            mdm_ss_value = getv(
                row, hm, "Substation", "SubStation", "Sub Station",
                "Substation Name", "SS Name", "Substation Description"
            )
            if feeder_code_for_ss and not is_missing_text(mdm_ss_value):
                mdm_ss_batch.append((feeder_code_for_ss, mdm_ss_value.strip()))
                if len(mdm_ss_batch) >= BATCH_SIZE:
                    db.executemany("INSERT INTO mdm_feeder_ss VALUES (?,?)", mdm_ss_batch)
                    mdm_ss_batch.clear()

            msn = clean_key(getv(row, hm, "Msn", "MSN", "Meter Serial No", "New Meter Serial Number"))
            if not msn:
                continue
            ivrs = clean_key(getv(
                row, hm, "Ivrs", "IVRS", "IVRS Number", "Consumer No",
                "Consumer Number", "Consumer No./IVRS"
            ))
            source_type = getv(row, hm, "MDM Source Type")
            status = getv(row, hm, "Connection status", "Connection Status")
            created = getv(row, hm, "Mdm asset timestamp", "MDM Asset Timestamp", "Master Creation Date")
            batch.append((msn, ivrs, source_type, status, created, dt_sort(created)))
            count += 1
            if len(batch) >= BATCH_SIZE:
                insert_batches(db, sql, batch)
        insert_batches(db, sql, batch)
        if mdm_ss_batch:
            db.executemany("INSERT INTO mdm_feeder_ss VALUES (?,?)", mdm_ss_batch)
    finally:
        fh.close()
    db.execute("CREATE INDEX idx_mdm_msn ON mdm(msn)")
    db.execute("CREATE INDEX idx_mdm_feeder_ss_code ON mdm_feeder_ss(feeder_code)")
    db.execute("""
        CREATE TABLE mdm_feeder_ss_best AS
        SELECT feeder_code, ss
        FROM (
            SELECT feeder_code, ss,
                   ROW_NUMBER() OVER (
                       PARTITION BY feeder_code
                       ORDER BY COUNT(*) DESC, ss
                   ) AS rn
            FROM mdm_feeder_ss
            GROUP BY feeder_code, ss
        )
        WHERE rn = 1
    """)
    db.execute("CREATE UNIQUE INDEX idx_mdm_feeder_ss_best_code ON mdm_feeder_ss_best(feeder_code)")
    db.commit()
    mdm_ss_count = db.execute("SELECT COUNT(*) FROM mdm_feeder_ss").fetchone()[0]
    log(f"[MDM SS MAP] {mdm_ss_count:,} feeder/substation rows indexed from MDM")
    return count


def load_pd(db: sqlite3.Connection) -> int:
    fh, reader, hm = read_csv_dicts(FILES["pd"])
    count = 0
    batch: list[tuple] = []
    sql = "INSERT INTO pd VALUES (?,?,?,?,?)"
    try:
        for row in reader:
            msn = clean_key(getv(row, hm, "Msn", "MSN", "Meter Serial No"))
            if not msn:
                continue
            ivrs = clean_key(getv(
                row, hm, "Ivrs", "IVRS", "IVRS Number", "Consumer No",
                "Consumer Number", "Consumer No./IVRS"
            ))
            status = getv(row, hm, "Connection status", "Connection Status")
            pd_date = getv(row, hm, "Pd date", "PD Date")
            batch.append((msn, ivrs, status, pd_date, dt_sort(pd_date)))
            count += 1
            if len(batch) >= BATCH_SIZE:
                insert_batches(db, sql, batch)
        insert_batches(db, sql, batch)
    finally:
        fh.close()
    db.execute("CREATE INDEX idx_pd_msn ON pd(msn)")
    db.execute("CREATE INDEX idx_pd_msn_ivrs_date ON pd(msn,ivrs,pd_sort)")
    db.commit()
    return count


def load_billing(db: sqlite3.Connection) -> int:
    fh, reader, hm = read_csv_dicts(FILES["billing"])
    count = 0
    batch: list[tuple] = []
    sql = "INSERT INTO billing VALUES (?,?,?)"
    try:
        for row in reader:
            msn = clean_key(getv(row, hm, "Msn", "MSN", "Meter Serial No"))
            if not msn:
                continue
            timestamp = getv(row, hm, "Billing timestamp", "Billing TimeStamp", "Bill timestamp")
            batch.append((msn, timestamp, dt_sort(timestamp)))
            count += 1
            if len(batch) >= BATCH_SIZE:
                insert_batches(db, sql, batch)
        insert_batches(db, sql, batch)
    finally:
        fh.close()
    db.execute("CREATE INDEX idx_billing_msn ON billing(msn)")
    db.commit()
    return count


def load_sat(db: sqlite3.Connection) -> int:
    fh, reader, hm = read_csv_dicts(FILES["sat"])
    count = 0
    batch: list[tuple] = []
    sql = "INSERT INTO sat VALUES (?,?,?,?,?,?)"
    try:
        for row in reader:
            sat_no = getv(row, hm, "Sat no", "SAT No", "SAT Number")
            sat_msn = clean_key(getv(row, hm, "Sat msn", "SAT MSN"))
            present_msn = clean_key(getv(row, hm, "Present msn", "Present MSN"))
            meter_type = getv(row, hm, "Meter type", "Meter Type")
            install_date = getv(row, hm, "Installation date", "Installation Date")
            for key in {sat_msn, present_msn} - {""}:
                batch.append((key, sat_no, sat_msn, present_msn, meter_type, install_date))
                count += 1
            if len(batch) >= BATCH_SIZE:
                insert_batches(db, sql, batch)
        insert_batches(db, sql, batch)
    finally:
        fh.close()
    db.execute("CREATE INDEX idx_sat_match_msn ON sat(match_msn)")
    db.commit()
    return count


def combine_date_time(date_value: str, time_value: str) -> str:
    date_value = safe_text(date_value)
    time_value = safe_text(time_value)
    if date_value and time_value:
        return f"{date_value} {time_value}"
    return date_value or time_value


def load_sm(db: sqlite3.Connection) -> int:
    fh, reader, hm = read_csv_dicts(FILES["sm"])
    count = 0
    batch: list[tuple] = []
    sql = "INSERT INTO sm VALUES (?,?,?,?,?,?,?,?)"
    try:
        for row in reader:
            old_msn = clean_key(getv(row, hm, "Old Meter Serial Number", "Old MSN", "Old Meter MSN"))
            new_msn = clean_key(getv(row, hm, "New Meter Serial Number", "New MSN", "Present MSN"))
            if not old_msn or not new_msn or old_msn == new_msn:
                continue

            install_date = getv(row, hm, "Installation DateTime", "Installation Submit time", "Installation Date")
            if not getv(row, hm, "Installation DateTime", "Installation Submit time"):
                install_date = combine_date_time(
                    getv(row, hm, "Installation Date"),
                    getv(row, hm, "Installation Time"),
                )

            source_type = getv(row, hm, "SM to SM Source Type")
            sm_installer = getv(
                row, hm,
                "Installer loginID", "Installer Login ID", "Installer ID",
                "Installer", "Installation Installer ID", "Installed By",
                "User ID"
            )
            ivrs = clean_key(getv(row, hm, "IVRS", "IVRS Number", "Consumer No", "Consumer Number"))
            dtr_code = clean_key(getv(row, hm, "DTR Code"))
            feeder_code = clean_key(getv(row, hm, "Feeder Code"))

            key_type = ""
            key_value = ""
            if ivrs:
                key_type, key_value = "IVRS", ivrs
            elif "DTR" in source_type.upper() and dtr_code:
                key_type, key_value = "DTR", dtr_code
            elif "FEEDER" in source_type.upper() and feeder_code:
                key_type, key_value = "FEEDER", feeder_code
            elif dtr_code:
                key_type, key_value = "DTR", dtr_code
            elif feeder_code:
                key_type, key_value = "FEEDER", feeder_code

            batch.append((
                old_msn, new_msn, key_type, key_value, install_date,
                dt_sort(install_date), source_type, sm_installer
            ))
            count += 1
            if len(batch) >= BATCH_SIZE:
                insert_batches(db, sql, batch)
        insert_batches(db, sql, batch)
    finally:
        fh.close()
    db.execute("CREATE INDEX idx_sm_old_key_date ON sm(old_msn,key_type,key_value,install_sort)")
    db.execute("CREATE INDEX idx_sm_old_msn ON sm(old_msn,install_sort)")
    db.commit()
    return count


def load_complaints(db: sqlite3.Connection) -> int:
    fh, reader, hm = read_csv_dicts(FILES["complaints"])
    count = 0
    batch: list[tuple] = []
    sql = "INSERT INTO complaints VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)"
    try:
        for row in reader:
            category = getv(row, hm, "Complaint Category", "Complaint Type")
            if not category:
                if clean_key(getv(row, hm, "DTR Code", "DTR")):
                    category = "DTR"
                elif clean_key(getv(row, hm, "Feeder Code", "Feeder")):
                    category = "FEEDER"
            msn = clean_key(getv(row, hm, "MSN", "Meter Serial No"))
            if not msn:
                msn = clean_key(getv(row, hm, "New MSN", "SM To SM Newmsn"))

            key_type = ""
            key_value = ""
            cat = category.strip().upper()
            if cat == "CONSUMER":
                key_value = clean_key(getv(row, hm, "Consumer No", "IVRS", "IVRS Number", "Consumer Number"))
                key_type = "IVRS" if key_value else ""
            elif cat == "DTR":
                key_value = clean_key(getv(row, hm, "DTR Code"))
                key_type = "DTR" if key_value else ""
            elif cat == "FEEDER":
                key_value = clean_key(getv(row, hm, "Feeder Code"))
                key_type = "FEEDER" if key_value else ""

            raised = getv(row, hm, "Raised Date", "Raised Ticket Date")
            status = getv(row, hm, "Complaint Status")
            codified = getv(row, hm, "Codified Remarks")
            subremarks = getv(row, hm, "Others Codified Remarks", "SubRemarks")
            closure = getv(row, hm, "Complaint Closure Remark")
            action_remark = getv(row, hm, "Action Remark")
            manual_read = getv(row, hm, "Meter Manual Read", "Manual Read")
            action_id = getv(row, hm, "Action Perform ID")
            is_sim_change = getv(row, hm, "Is Sim Card Change", "Is SIM Change")
            old_sim_number = getv(row, hm, "oldsim", "Old SIM Number", "Old Sim Number")
            new_sim_number = getv(row, hm, "newsim", "New SIM Number", "New Sim Number")

            if not msn and not key_value:
                continue
            batch.append((msn, key_type, key_value, raised, dt_sort(raised), status,
                          codified, subremarks, closure, action_remark, manual_read, action_id,
                          is_sim_change, old_sim_number, new_sim_number))
            count += 1
            if len(batch) >= BATCH_SIZE:
                insert_batches(db, sql, batch)
        insert_batches(db, sql, batch)
    finally:
        fh.close()
    db.execute("CREATE INDEX idx_complaints_msn_date ON complaints(msn,raised_sort)")
    db.execute("CREATE INDEX idx_complaints_key_date ON complaints(key_type,key_value,raised_sort)")
    db.commit()
    return count


def load_tdpd(db: sqlite3.Connection) -> int:
    fh, reader, hm = read_csv_dicts(FILES["tdpd"])
    count = 0
    batch: list[tuple] = []
    sql = "INSERT INTO tdpd VALUES (?,?,?,?,?,?,?)"
    try:
        for row in reader:
            msn = clean_key(getv(row, hm, "MSN", "Meter Serial No"))
            consumer_no = clean_key(getv(row, hm, "Consumer No", "IVRS", "IVRS Number"))
            if not msn and not consumer_no:
                continue
            raised = getv(row, hm, "Raised Date")
            status = getv(row, hm, "Discom Status")
            approval_time = getv(row, hm, "Discom Approver TimeStamp")
            batch.append((msn, consumer_no, raised, dt_sort(raised), status,
                          approval_time, dt_sort(approval_time)))
            count += 1
            if len(batch) >= BATCH_SIZE:
                insert_batches(db, sql, batch)
        insert_batches(db, sql, batch)
    finally:
        fh.close()
    db.execute("CREATE INDEX idx_tdpd_msn_date ON tdpd(msn,raised_sort)")
    db.execute("CREATE INDEX idx_tdpd_consumer_date ON tdpd(consumer_no,raised_sort)")
    db.commit()
    return count


def find_hes_file() -> Path:
    candidates = sorted(
        p for p in INPUT_DIR.rglob("*")
        if p.is_file() and p.suffix.lower() in {".xlsx", ".xlsm"}
        and "hes" in p.name.lower()
    )
    if not candidates:
        # If the HES filename does not contain HES, use the only workbook in Input.
        candidates = sorted(
            p for p in INPUT_DIR.rglob("*")
            if p.is_file() and p.suffix.lower() in {".xlsx", ".xlsm"}
        )
    if not candidates:
        raise FileNotFoundError(
            f"HES workbook not found in {INPUT_DIR}. Place the HES .xlsx/.xlsm file in Input."
        )
    if len(candidates) > 1:
        log("[INFO] Multiple Excel files found; using HES workbook: " + candidates[0].name)
    return candidates[0]


def load_hes(db: sqlite3.Connection) -> int:
    """Load all uploaded HES communication workbooks into one indexed lookup.

    HES is optional. HES Billing and Airtel SIM inventory workbooks are excluded
    from this discovery so they cannot be mistaken for communication exports.
    """
    candidates = sorted(
        p for p in INPUT_DIR.rglob("*")
        if p.is_file()
        and p.suffix.lower() in {".xlsx", ".xlsm"}
        and "hes" in p.name.lower()
        and not any(token in p.name.lower() for token in ("billing", "schedule", "airtel"))
    )
    if not candidates:
        log("[WARNING] HES Communication not uploaded; communication fields will show unavailable status.")
        return 0

    total_count = 0
    for path in candidates:
        log(f"[HES] Reading workbook: {path.name}")
        wb = load_workbook(path, read_only=True, data_only=True, keep_links=False)
        try:
            ws = wb["HES"] if "HES" in wb.sheetnames else wb[wb.sheetnames[0]]
            header = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), ())
            raw_headers = [safe_text(x) for x in header]
            hmap = make_header_map(raw_headers)

            def find_header(*names):
                for name in names:
                    key = clean_header(name)
                    if key in hmap:
                        return hmap[key]
                return None

            msn_header = find_header("Meter Serial No", "MSN", "Meter MSN", "Meter Serial Number")
            comm_header = find_header("Communicated", "Communication Status", "Comm Status")
            time_header = find_header("Communicated Time", "Communication Time", "Last Communication Time", "Comm Time")
            desc_header = find_header("Column1", "Description", "Comm Description", "Communication Description")

            missing = [
                label for label, value in (
                    ("MSN", msn_header),
                    ("Communicated status", comm_header),
                    ("Communication timestamp", time_header),
                ) if not value
            ]
            if missing:
                log(f"[WARNING] Skipping {path.name}; missing required HES columns: {', '.join(missing)}")
                continue

            header_positions = {safe_text(name): i for i, name in enumerate(raw_headers)}
            indexes = {
                "msn": header_positions[msn_header],
                "communicated": header_positions[comm_header],
                "comm_time": header_positions[time_header],
                "description": header_positions[desc_header] if desc_header else None,
            }
            min_idx = min(i for i in indexes.values() if i is not None)
            max_idx = max(i for i in indexes.values() if i is not None)

            batch = []
            for values in ws.iter_rows(min_row=2, min_col=min_idx + 1, max_col=max_idx + 1, values_only=True):
                def pick(key):
                    absolute_idx = indexes[key]
                    if absolute_idx is None:
                        return ""
                    return safe_text(values[absolute_idx - min_idx]) if absolute_idx - min_idx < len(values) else ""

                msn = clean_key(pick("msn"))
                if not msn:
                    continue
                comm = pick("communicated")
                comm_time = pick("comm_time")
                description = pick("description")
                batch.append((msn, comm, comm_time, dt_sort(comm_time), description))
                total_count += 1
                if len(batch) >= BATCH_SIZE:
                    insert_batches(db, "INSERT INTO hes VALUES (?,?,?,?,?)", batch)

            insert_batches(db, "INSERT INTO hes VALUES (?,?,?,?,?)", batch)
        finally:
            wb.close()

    db.execute("CREATE INDEX IF NOT EXISTS idx_hes_msn_time ON hes(msn,comm_sort)")
    db.commit()
    log(f"[HES] Total communication rows loaded: {total_count:,}")
    return total_count


def find_hes_billing_source() -> tuple[str, Path] | tuple[None, None]:
    """Find the HES Billing export without confusing it with the HES communication workbook.

    Priority:
      1) Explicit HES Billing / Billing workbook (including .xlsb)
      2) Explicit HES Billing / Billing / Schedule ZIP containing CSVs with an MSN header
      3) Schedule-named workbook
    A generic workbook whose name only contains "HES" is deliberately excluded.
    """
    all_files = [p for p in INPUT_DIR.rglob("*") if p.is_file()]

    # Never treat the ordinary HES communication workbook (e.g. "HES 11 Dec.xlsx")
    # as the HES Billing source just because its filename contains "HES".
    billing_workbooks = [
        p for p in all_files
        if p.suffix.lower() in {".xlsb", ".xlsx", ".xlsm"}
        and ("billing" in p.name.lower() or "schedule" in p.name.lower())
    ]
    if billing_workbooks:
        def workbook_priority(path: Path) -> tuple[int, str]:
            name = path.name.lower()
            if "hes billing" in name or "billing data" in name:
                priority = 0
            elif "billing" in name:
                priority = 1
            else:
                priority = 2  # Schedule-named workbook
            return priority, name

        selected = sorted(billing_workbooks, key=workbook_priority)[0]
        return "workbook", selected

    archives = [
        p for p in all_files
        if p.suffix.lower() == ".zip"
        and any(tag in p.name.lower() for tag in ("hes", "billing", "schedule"))
    ]
    # Prefer explicitly named billing archives, then schedule archives.
    archives.sort(key=lambda p: (
        0 if "hes billing" in p.name.lower() or "billing" in p.name.lower()
        else 1 if "schedule" in p.name.lower()
        else 2,
        p.name.lower(),
    ))
    for archive_path in archives:
        try:
            with zipfile.ZipFile(archive_path, "r") as archive:
                for member in archive.namelist():
                    if not member.lower().endswith(".csv") or member.endswith("/"):
                        continue
                    # The ZIP may contain generic names such as _file_1.csv.
                    # Therefore identify the export by its actual CSV header.
                    with archive.open(member, "r") as raw:
                        sample = raw.read(8192).decode("utf-8-sig", errors="replace")
                    first_line = sample.splitlines()[0] if sample.splitlines() else ""
                    headers = next(csv.reader([first_line]), [])
                    if any(clean_header(h) == "msn" for h in headers):
                        return "zip", archive_path
        except (zipfile.BadZipFile, OSError, IndexError):
            continue

    return None, None


def load_hes_billing(db: sqlite3.Connection) -> int:
    """Load unique MSNs from an HES Billing workbook or a ZIP containing CSV files."""
    source_type, source_path = find_hes_billing_source()
    if not source_path:
        log("[WARNING] HES Billing source not found in Input; status will be 'HES Billing Source Not Found'.")
        return 0

    log(f"[HES BILLING] Reading {source_type}: {source_path.name}")
    db.execute("DELETE FROM hes_billing_meta")
    db.execute("INSERT INTO hes_billing_meta(source_found) VALUES (1)")
    count = 0
    batch: list[tuple[str]] = []

    def add_msn(value: Any) -> None:
        nonlocal count
        msn = clean_key(value)
        if msn:
            batch.append((msn,))
            count += 1
            if len(batch) >= BATCH_SIZE:
                db.executemany("INSERT OR IGNORE INTO hes_billing(msn) VALUES (?)", batch)
                batch.clear()

    if source_type == "workbook":
        if source_path.suffix.lower() == ".xlsb":
            try:
                from pyxlsb import open_workbook as open_xlsb
            except ImportError as exc:
                raise SystemExit(
                    "Missing dependency for HES Billing .xlsb: install it with "
                    "'python -m pip install pyxlsb'"
                ) from exc
            with open_xlsb(str(source_path)) as wb:
                sheet_name = wb.sheets[0]
                with wb.get_sheet(sheet_name) as ws:
                    rows = ws.rows()
                    header_row = next(rows, [])
                    headers = [safe_text(cell.v) for cell in header_row]
                    msn_index = next((i for i, h in enumerate(headers) if clean_header(h) == "msn"), None)
                    if msn_index is None:
                        raise ValueError(f"MSN column not found in HES Billing workbook: {source_path.name}")
                    for row in rows:
                        if msn_index < len(row):
                            add_msn(row[msn_index].v)
        else:
            wb = load_workbook(source_path, read_only=True, data_only=True)
            try:
                ws = wb[wb.sheetnames[0]]
                rows = ws.iter_rows(values_only=True)
                header_row = next(rows, ())
                msn_index = next((i for i, h in enumerate(header_row) if clean_header(h) == "msn"), None)
                if msn_index is None:
                    raise ValueError(f"MSN column not found in HES Billing workbook: {source_path.name}")
                for row in rows:
                    if msn_index < len(row):
                        add_msn(row[msn_index])
            finally:
                wb.close()
    else:
        with zipfile.ZipFile(source_path, "r") as archive:
            members = [
                name for name in archive.namelist()
                if name.lower().endswith(".csv") and not name.endswith("/")
            ]
            for member in members:
                with archive.open(member, "r") as raw:
                    text_stream = io.TextIOWrapper(raw, encoding="utf-8-sig", errors="replace", newline="")
                    reader = csv.DictReader(text_stream)
                    if not reader.fieldnames:
                        continue
                    hmap = make_header_map(reader.fieldnames)
                    msn_header = hmap.get("msn")
                    if not msn_header:
                        continue
                    for row in reader:
                        add_msn(row.get(msn_header, ""))
                    try:
                        text_stream.detach()
                    except Exception:
                        pass

    if batch:
        db.executemany("INSERT OR IGNORE INTO hes_billing(msn) VALUES (?)", batch)
        batch.clear()
    db.execute("CREATE INDEX IF NOT EXISTS idx_hes_billing_msn ON hes_billing(msn)")
    db.commit()
    unique_count = db.execute("SELECT COUNT(*) FROM hes_billing").fetchone()[0]
    log(f"[HES BILLING] {unique_count:,} unique MSNs indexed")
    return unique_count


def hes_billing_status(db: sqlite3.Connection, present_msn: str, base_msn: str) -> str:
    for msn in dict.fromkeys(x for x in (present_msn, base_msn) if x):
        hit = db.execute("SELECT 1 FROM hes_billing WHERE msn=? LIMIT 1", (msn,)).fetchone()
        if hit:
            return "HES Billing Available"
    source_found = db.execute("SELECT source_found FROM hes_billing_meta LIMIT 1").fetchone()
    if not source_found:
        return "HES Billing Source Not Found"
    return "HES Billing Not Available"


# ---------------------------------------------------------------------------
# LOOKUPS
# ---------------------------------------------------------------------------

def lookup_one(db: sqlite3.Connection, sql: str, params: tuple):
    return db.execute(sql, params).fetchone()


def lookup_by_msn(db: sqlite3.Connection, table: str, msn: str):
    if not msn:
        return None
    if table == "mdm":
        return lookup_one(
            db,
            "SELECT source_type, connection_status, creation_date FROM mdm "
            "WHERE msn=? ORDER BY CASE WHEN connection_status<>'' THEN 0 ELSE 1 END, "
            "creation_sort DESC LIMIT 1",
            (msn,),
        )
    if table == "pd":
        return lookup_one(db, "SELECT connection_status,pd_date FROM pd WHERE msn=? ORDER BY pd_sort DESC LIMIT 1", (msn,))
    if table == "billing":
        return lookup_one(db, "SELECT billing_timestamp FROM billing WHERE msn=? ORDER BY billing_sort DESC LIMIT 1", (msn,))
    if table == "sat":
        return lookup_one(db, "SELECT sat_no,sat_msn,present_msn,meter_type,installation_date FROM sat WHERE match_msn=? LIMIT 1", (msn,))
    if table == "hes":
        return lookup_one(db, "SELECT communicated,comm_time,description FROM hes WHERE msn=? ORDER BY comm_sort DESC LIMIT 1", (msn,))
    if table == "tdpd":
        return lookup_one(db, "SELECT approval_status,approval_time FROM tdpd WHERE msn=? ORDER BY raised_sort DESC, approval_sort DESC LIMIT 1", (msn,))
    return None


def find_sm_link(db: sqlite3.Connection, old_msn: str, key_type: str, key_value: str):
    if not old_msn:
        return None
    if key_type and key_value:
        hit = lookup_one(
            db,
            "SELECT new_msn,install_date,installer_id FROM sm WHERE old_msn=? AND key_type=? AND key_value=? "
            "ORDER BY install_sort DESC,rowid DESC LIMIT 1",
            (old_msn, key_type, key_value),
        )
        if hit:
            return hit
    # MSN fallback when no exact IVRS / DTR code / Feeder code match exists.
    return lookup_one(
        db,
        "SELECT new_msn,install_date,installer_id FROM sm WHERE old_msn=? "
        "ORDER BY install_sort DESC,rowid DESC LIMIT 1",
        (old_msn,),
    )


def lookup_complaint(db: sqlite3.Connection, msn: str, key_type: str, key_value: str):
    conditions = []
    params: list[str] = []
    if msn:
        conditions.append("msn=?")
        params.append(msn)
    if key_type and key_value:
        conditions.append("(key_type=? AND key_value=?)")
        params.extend([key_type, key_value])
    if not conditions:
        return None
    sql = (
        "SELECT raised_date,complaint_status,codified_remarks,subremarks,closure_remark,action_remark,"
        "manual_read,action_perform_id,is_sim_change,old_sim_number,new_sim_number "
        "FROM complaints WHERE "
        + " OR ".join(conditions)
        + " ORDER BY raised_sort DESC,rowid DESC LIMIT 1"
    )
    return lookup_one(db, sql, tuple(params))


def lookup_tdpd_with_fallback(db: sqlite3.Connection, present_msn: str, base_msn: str, consumer_no: str):
    for msn in dict.fromkeys(x for x in (present_msn, base_msn) if x):
        row = lookup_by_msn(db, "tdpd", msn)
        if row:
            return row
    if consumer_no:
        return lookup_one(
            db,
            "SELECT approval_status,approval_time FROM tdpd WHERE consumer_no=? "
            "ORDER BY raised_sort DESC,approval_sort DESC LIMIT 1",
            (consumer_no,),
        )
    return None


def latest_hes(db: sqlite3.Connection, present_msn: str, base_msn: str):
    for msn in dict.fromkeys(x for x in (present_msn, base_msn) if x):
        row = lookup_by_msn(db, "hes", msn)
        if row:
            return row
    return None


def status_from_hes(row) -> tuple[str, str, str, str]:
    if not row:
        return "Data not in HES", "", "", ""
    communicated_raw, comm_time, description = row
    flag = truth_value(communicated_raw)
    if flag is True:
        status = "Communication"
        bool_text = "TRUE"
    elif flag is False:
        bool_text = "FALSE"
        parsed_time = parse_datetime(comm_time)
        if parsed_time is None:
            status = "Never Communication"
        elif datetime.now() - parsed_time <= timedelta(hours=RECENT_COMM_HOURS):
            status = "Communicated Last 72 Hrs"
        else:
            status = "Non Communication"
    else:
        bool_text = ""
        status = safe_text(description) or "Data not in HES"
    return status, safe_text(comm_time), bool_text, safe_text(description)


def first_found_by_msn(db: sqlite3.Connection, table: str, present_msn: str, base_msn: str):
    for msn in dict.fromkeys(x for x in (present_msn, base_msn) if x):
        hit = lookup_by_msn(db, table, msn)
        if hit:
            return hit
    return None


def lookup_pd_status(
    db: sqlite3.Connection, ivrs: str, present_msn: str, base_msn: str
) -> tuple[str | None, str]:
    """Return a PD master status only when the IVRS/MSN identity is validated.

    Normal IVRS values require an exact IVRS + MSN pair. A CZ-prefixed IVRS
    follows the approved exception and may match on MSN alone. The function
    also distinguishes an MSN-only hit with a different IVRS so it can be
    surfaced for review instead of being incorrectly marked PD.
    """
    candidate_msns = list(dict.fromkeys(x for x in (present_msn, base_msn) if x))
    if not candidate_msns:
        return None, "Not in PD Master"

    is_cz = bool(ivrs and ivrs.startswith("CZ"))
    for msn in candidate_msns:
        if is_cz:
            hit = lookup_one(
                db,
                "SELECT connection_status FROM pd WHERE msn=? "
                "ORDER BY pd_sort DESC LIMIT 1",
                (msn,),
            )
        elif ivrs:
            hit = lookup_one(
                db,
                "SELECT connection_status FROM pd WHERE msn=? AND ivrs=? "
                "ORDER BY pd_sort DESC LIMIT 1",
                (msn, ivrs),
            )
        else:
            hit = None

        if hit:
            source_status = safe_text(hit[0])
            # A PD Master row is treated as a PD candidate only when its status
            # is blank or explicitly a permanent-disconnection status.
            status_norm = clean_header(source_status)
            if status_norm and status_norm not in {
                "pd", "permanentlydisconnected", "permanentdisconnected",
                "permanentlydisconnect", "permanentdisconnect",
            }:
                return None, "PD Master status requires recheck"
            return (source_status or "PD"), ("CZ exception" if is_cz else "IVRS+MSN match")

    # The same meter number under a different IVRS is not a valid match.
    for msn in candidate_msns:
        other_ivrs = lookup_one(
            db,
            "SELECT ivrs FROM pd WHERE msn=? AND ivrs<>'' "
            "ORDER BY pd_sort DESC LIMIT 1",
            (msn,),
        )
        if other_ivrs:
            return None, "IVRS/MSN mismatch"

    if not ivrs:
        return None, "IVRS missing; PD match not validated"
    return None, "Not in PD Master"


def mdm_rows_for_msns(db: sqlite3.Connection, present_msn: str, base_msn: str):
    msns = list(dict.fromkeys(x for x in (present_msn, base_msn) if x))
    if not msns:
        return []
    placeholders = ",".join("?" for _ in msns)
    return db.execute(
        f"SELECT msn,ivrs,source_type,connection_status FROM mdm "
        f"WHERE msn IN ({placeholders})",
        tuple(msns),
    ).fetchall()


def is_mdm_non_pd_evidence(status: str) -> bool:
    """Recognize explicit MDM states that contradict a PD classification."""
    normalized = clean_header(status)
    if not normalized:
        return False
    # Deliberately do not treat Non-Comm / Never-Comm as proof of PD or proof
    # against PD. Positive/connected states and TD are explicit contradictions.
    return normalized in {
        "comm", "communication", "communicated", "incommunication",
        "connected", "active", "normal", "energized", "energised",
        "td", "temporarydisconnected", "temporarydisconnection",
        "notpd", "nonpd",
    }


def hes_rows_for_msns(db: sqlite3.Connection, present_msn: str, base_msn: str):
    msns = list(dict.fromkeys(x for x in (present_msn, base_msn) if x))
    if not msns:
        return []
    placeholders = ",".join("?" for _ in msns)
    return db.execute(
        f"SELECT msn,communicated,comm_time,comm_sort,description FROM hes "
        f"WHERE msn IN ({placeholders}) ORDER BY comm_sort DESC",
        tuple(msns),
    ).fetchall()


def is_hes_communication_evidence(communicated: str, comm_time: str, description: str) -> bool:
    """True when HES positively shows communication for this meter lineage."""
    if truth_value(communicated) is True:
        return True

    description_norm = clean_header(description)
    negative_descriptions = {
        "notincommunication", "noncommunication", "nevercommunication",
        "notcommunicated", "noncomm", "nocommunication",
    }
    if description_norm in negative_descriptions:
        return False
    if description_norm in {
        "communication", "communicated", "communicating", "incommunication",
    } or ("incommunication" in description_norm and not description_norm.startswith(("not", "non", "never", "no"))):
        return True

    # The existing status logic identifies a recent timestamp as
    # 'Communicated Last 72 Hrs'; that is also communication evidence.
    parsed = parse_datetime(comm_time)
    if truth_value(communicated) is False and parsed is not None:
        age = datetime.now() - parsed
        if timedelta(0) <= age <= timedelta(hours=RECENT_COMM_HOURS):
            return True
    return False


def validate_pd_candidate(
    db: sqlite3.Connection,
    ivrs: str,
    present_msn: str,
    base_msn: str,
    meter_type: str,
) -> tuple[str, str]:
    """Apply PD pair matching, CZ exception, HES exclusion and MDM cross-checks."""
    # The uploaded PD Master is a Consumer IVRS/MSN register. DTR and Feeder
    # meters must not accidentally match it using their equipment codes.
    if meter_type != "Consumer":
        return "Not in PD Master", "PD Master applies to Consumer IVRS/MSN records"

    candidate_status, match_reason = lookup_pd_status(db, ivrs, present_msn, base_msn)
    candidate_msns = list(dict.fromkeys(x for x in (present_msn, base_msn) if x))
    pd_msn_hit = False
    for msn in candidate_msns:
        if lookup_one(db, "SELECT 1 FROM pd WHERE msn=? LIMIT 1", (msn,)):
            pd_msn_hit = True
            break

    # Only perform contradiction checks when the PD Master contains the same
    # meter number. This also handles a PD row whose IVRS does not match.
    if pd_msn_hit:
        # Any HES communication evidence takes precedence over a PD candidate.
        hes_rows = hes_rows_for_msns(db, present_msn, base_msn)
        for hes_row in hes_rows:
            _hes_msn, communicated, comm_time, _comm_sort, description = hes_row
            if is_hes_communication_evidence(communicated, comm_time, description):
                return "Not PD - HES Communication", "HES communication evidence found"

        mdm_rows = mdm_rows_for_msns(db, present_msn, base_msn)
        mdm_comm_statuses = [row[3] for row in mdm_rows if is_mdm_non_pd_evidence(row[3])]

        # CZ-prefixed IVRS is the approved exception to IVRS matching, so it
        # is not rejected by an MDM IVRS mismatch. HES/MDM status checks above
        # still apply to CZ meters.
        is_cz = bool(ivrs and ivrs.startswith("CZ"))
        mdm_ivrs_mismatch = False
        if ivrs and not is_cz:
            consumer_mdm_ivrs = {
                clean_key(row[1])
                for row in mdm_rows
                if row[1] and (not row[2] or clean_header(row[2]) in {"consumer", "consumermeter"})
            }
            mdm_ivrs_mismatch = bool(
                consumer_mdm_ivrs and consumer_mdm_ivrs != {ivrs}
            )

        # Even when MDM says Comm/TD, the identity pair is rechecked above and
        # its IVRS is compared here. Keep the status as a recheck, not PD.
        if mdm_comm_statuses:
            status_text = ", ".join(sorted(set(safe_text(x) for x in mdm_comm_statuses)))
            extra = "; MDM IVRS mismatch also found" if mdm_ivrs_mismatch else ""
            return "Recheck - MDM Non-PD Status", f"MDM status: {status_text}{extra}"
        if mdm_ivrs_mismatch:
            return "Recheck - MDM IVRS Mismatch", "MDM IVRS differs from or conflicts with MI IVRS"

    if candidate_status is None:
        if match_reason == "IVRS/MSN mismatch":
            return "Recheck - PD IVRS/MSN Mismatch", match_reason
        if match_reason == "IVRS missing; PD match not validated":
            return "Recheck - IVRS Missing", match_reason
        if match_reason == "PD Master status requires recheck":
            return "Recheck - PD Master Status", match_reason
        return "Not in PD Master", match_reason

    return candidate_status, match_reason


def compare_source_presence(
    left_present: bool, right_present: bool, left_label: str, right_label: str
) -> str:
    """Describe whether two source masters contain this meter lineage.

    Presence follows the same lookup rule as the individual status columns:
    check Present MSN first, then fall back to the original MI MSN.
    """
    if left_present and right_present:
        return "Both Present"
    if left_present:
        return f"{left_label} Only"
    if right_present:
        return f"{right_label} Only"
    return "Neither Present"


# ---------------------------------------------------------------------------
# BUILD FINAL MI MASTER
# ---------------------------------------------------------------------------

def normalize_type(value: str) -> str:
    text = safe_text(value).strip().upper()
    if text.startswith("CONSUMER"):
        return "Consumer"
    if text.startswith("DTR"):
        return "DTR"
    if text.startswith("FEEDER"):
        return "Feeder"
    return ""


def source_entity_key(row: dict[str, Any], hm: dict[str, str], meter_type: str) -> tuple[str, str, str]:
    ivrs = clean_key(getv(row, hm, "IVRS Number", "IVRS", "Consumer No", "Consumer Number"))
    dtr_code = clean_key(getv(row, hm, "DTR Code"))
    feeder_code = clean_key(getv(row, hm, "Feeder Code"))
    if meter_type == "Consumer":
        return ("IVRS", ivrs, ivrs)
    if meter_type == "DTR":
        key = dtr_code or clean_key(getv(row, hm, "DTR"))
        return ("DTR", key, key)
    if meter_type == "Feeder":
        key = feeder_code or clean_key(getv(row, hm, "Feeder"))
        return ("FEEDER", key, key)
    # Do not create a fourth MI category.
    return ("", "", ivrs or dtr_code or feeder_code)


def build_final(db: sqlite3.Connection) -> dict[str, int]:
    path = FILES["mi"]
    fh, reader, hm = read_csv_dicts(path)
    FINAL_DIR.mkdir(parents=True, exist_ok=True)
    stats = Counter()
    t0 = time.time()
    try:
        with OUTPUT_FILE.open("w", encoding="utf-8-sig", newline="") as out:
            writer = csv.DictWriter(out, fieldnames=OUTPUT_COLUMNS, extrasaction="ignore")
            writer.writeheader()

            for row in reader:
                meter_type = normalize_type(getv(row, hm, "Type", "MI Category", "Meter Type"))
                if not meter_type:
                    stats["Skipped rows with unknown Type"] += 1
                    continue

                base_msn = clean_key(getv(row, hm, "New Meter Serial Number", "New MSN", "MSN"))
                sim_number = normalize_sim_number(getv(
                    row, hm, "SIM Number", "SIM No", "SIM_NO",
                    "SIM Serial Number", "SIM Card Number", "Sim Id", "SIM ID", "SIM"
                ))
                sim_type = classify_sim_type(db, sim_number)
                entity_type, entity_key, consumer_no = source_entity_key(row, hm, meter_type)
                base_mi_date = getv(row, hm, "Installation DateTime", "Installation Submit time", "Installation Date")

                # Chain up to three replacements. Each hop prefers IVRS / DTR code /
                # Feeder code, then falls back to the exact Old MSN -> New MSN link.
                present_msn = base_msn
                chain: list[str] = []
                latest_sm_date = ""
                latest_sm_installer = ""
                for _ in range(3):
                    link = find_sm_link(db, present_msn, entity_type, entity_key)
                    if not link:
                        break
                    new_msn, replacement_date, replacement_installer = link
                    if not new_msn or new_msn == present_msn:
                        break
                    chain.append(new_msn)
                    present_msn = new_msn
                    latest_sm_date = replacement_date or latest_sm_date
                    latest_sm_installer = replacement_installer or latest_sm_installer
                    stats["SM replacement hops"] += 1

                # Master/PD/Billing/SAT/HES checks use the current Present MSN first,
                # and fall back to the original MI MSN when the current one has no row.
                mdm = first_found_by_msn(db, "mdm", present_msn, base_msn)
                if mdm:
                    mdm_source_type, mdm_status, mdm_created = mdm
                    if mdm_status:
                        master_status = mdm_status
                    elif mdm_source_type.strip().upper() in {"DTR", "FEEDER"}:
                        master_status = mdm_source_type.strip().title()
                    elif meter_type in {"DTR", "Feeder"}:
                        master_status = meter_type
                    else:
                        master_status = "Present in MDM Master"
                    stats["MDM matches"] += 1
                else:
                    master_status, mdm_created = "MDM Master not Created", ""

                pd_status, pd_reason = validate_pd_candidate(
                    db, consumer_no, present_msn, base_msn, meter_type
                )
                pd_is_confirmed = clean_header(pd_status) in {
                    "pd", "permanentlydisconnected", "permanentdisconnected",
                    "permanentlydisconnect", "permanentdisconnect",
                }
                if pd_is_confirmed:
                    stats["PD matches"] += 1
                    if pd_reason == "CZ exception":
                        stats["PD CZ exception matches"] += 1
                    elif pd_reason == "IVRS+MSN match":
                        stats["PD IVRS+MSN exact matches"] += 1
                if pd_status == "Not PD - HES Communication":
                    stats["PD excluded - HES communication"] += 1
                elif pd_status == "Recheck - MDM Non-PD Status":
                    stats["PD excluded - MDM non-PD status"] += 1
                elif pd_status == "Recheck - MDM IVRS Mismatch":
                    stats["PD recheck - MDM IVRS mismatch"] += 1
                elif pd_status == "Recheck - PD IVRS/MSN Mismatch":
                    stats["PD recheck - PD IVRS/MSN mismatch"] += 1

                billing_row = first_found_by_msn(db, "billing", present_msn, base_msn)
                billing_status = "Available" if billing_row else "Not Available"
                if billing_row:
                    stats["Billing matches"] += 1

                sat_row = first_found_by_msn(db, "sat", present_msn, base_msn)
                sat_no = safe_text(sat_row[0]) if sat_row else ""
                sat_status = "Available" if sat_row else "Not Available"
                if sat_row:
                    stats["SAT matches"] += 1

                master_billing_comparison = compare_source_presence(
                    mdm is not None, billing_row is not None, "Master", "Billing"
                )
                sat_billing_comparison = compare_source_presence(
                    sat_row is not None, billing_row is not None, "SAT", "Billing"
                )
                stats[f"Master vs Billing - {master_billing_comparison}"] += 1
                stats[f"SAT vs Billing - {sat_billing_comparison}"] += 1

                hes_row = latest_hes(db, present_msn, base_msn)
                comm_status, comm_time, comm_bool, comm_description = status_from_hes(hes_row)
                if hes_row:
                    stats["HES matches"] += 1

                complaint = lookup_complaint(db, present_msn, entity_type, entity_key)
                if not complaint and base_msn and base_msn != present_msn:
                    complaint = lookup_complaint(db, base_msn, entity_type, entity_key)
                if complaint:
                    (raised_complaint_date, complaint_status, codified, subremarks, closure_remark,
                     action_remark, manual_read, action_perform_id,
                     is_sim_change, old_sim_number, new_sim_number) = complaint
                    other_remarks = closure_remark or action_remark
                    stats["Complaint matches"] += 1
                else:
                    raised_complaint_date = complaint_status = codified = subremarks = other_remarks = ""
                    manual_read = action_perform_id = ""
                    is_sim_change = old_sim_number = new_sim_number = ""

                tdpd = lookup_tdpd_with_fallback(db, present_msn, base_msn, consumer_no)
                if tdpd:
                    tdpd_status, tdpd_time = tdpd
                    stats["TD-PD matches"] += 1
                else:
                    tdpd_status = tdpd_time = ""

                feeder_code = clean_key(
                    getv(row, hm, "Feeder Code") or code_from_label(getv(row, hm, "Feeder", "Feeder Name"))
                )
                dtr_code = clean_key(
                    getv(row, hm, "DTR Code") or code_from_label(getv(row, hm, "DTR"))
                )
                ss_value = getv(row, hm, "Substation", "SubStation", "Sub Station", "Substation Name")
                if is_missing_text(ss_value):
                    ss_value = lookup_feeder_ss(db, feeder_code)

                output_row = {
                    "Type": meter_type,
                    "MI Date (All MIs including DTR, Feeder , Consumer )": base_mi_date,
                    "MI Date": latest_sm_date or base_mi_date,
                    "Raised Complaint Date": raised_complaint_date,
                    "Master Creation Date": mdm_created,
                    "Region": getv(row, hm, "Region"),
                    "Circle": getv(row, hm, "Circle"),
                    "Division": getv(row, hm, "Division"),
                    "DC/Zone": getv(row, hm, "Zone/DC", "DC/Zone", "Zone"),
                    "SS": "" if is_missing_text(ss_value) else ss_value,
                    "DTR": dtr_code,
                    "Feeder (All)": feeder_code,
                    "Installer ID(Installer)": getv(row, hm, "Installer loginID", "Installer ID", "Installer"),
                    "Contractor ID": getv(row, hm, "Mapped Contractor ID", "Contractor ID"),
                    "SIM Number": sim_number,
                    "SIM Type": sim_type,
                    "Consumer No./IVRS": consumer_no,
                    "MSN": base_msn,
                    "SM to SM": " -> ".join(chain),
                    "SM to SM Installer": latest_sm_installer,
                    "Present MSN": present_msn,
                    "Comm Status": comm_status,
                    "Comm Time": comm_time,
                    "Comm (True/False)": comm_bool,
                    "Comm Description": comm_description,
                    "Master Status": master_status,
                    "PD Status": pd_status,
                    "Billing Status": billing_status,
                    "SAT No": sat_no,
                    "SAT Status": sat_status,
                    "Master Present - Billing Present": master_billing_comparison,
                    "SAT Meter - Bill Present": sat_billing_comparison,
                    "DISCOM Approval Status on MI": getv(row, hm, "Discom Action", "DISCOM Approval Status"),
                    "Contractor Approval Status on MI": getv(row, hm, "Contractor Action"),
                    "Supervisor Approval Status on MI": getv(row, hm, "Supervisor Action"),
                    "Complaints Status": complaint_status,
                    "Is SIM Change": is_sim_change,
                     "Old SIM Number": old_sim_number,
                    "Old SIM Type": classify_sim_type(db, old_sim_number),
                    "New SIM Number": new_sim_number,
                    "New SIM Type": classify_sim_type(db, new_sim_number),
                    "HES Billing Status": hes_billing_status(db, present_msn, base_msn),
                    "Codified Remarks": codified,
                    "SubRemarks": subremarks,
                    "Other Remarks": other_remarks,
                    "Manual Read": manual_read,
                    "Action Perform ID": action_perform_id,
                    "TD/PD Discom Approval Status": tdpd_status,
                    "TD/PD DIscom Approval Status Time": tdpd_time,
                }
                writer.writerow(output_row)
                stats["MI rows written"] += 1
                if stats["MI rows written"] % 50_000 == 0:
                    elapsed = round(time.time() - t0, 1)
                    log(f"[MI] {stats['MI rows written']:,} rows written | elapsed {elapsed}s")
    finally:
        fh.close()

    return dict(stats)


def write_summary(stats: dict[str, int], load_counts: dict[str, int], elapsed: float) -> None:
    rows = [
        ("Generated file", str(OUTPUT_FILE)),
        ("MI rows written", str(stats.get("MI rows written", 0))),
        ("Rows skipped - unknown Type", str(stats.get("Skipped rows with unknown Type", 0))),
        ("SM replacement hops applied", str(stats.get("SM replacement hops", 0))),
        ("HES matches", str(stats.get("HES matches", 0))),
        ("MDM matches", str(stats.get("MDM matches", 0))),
        ("PD matches", str(stats.get("PD matches", 0))),
        ("PD exact IVRS+MSN matches", str(stats.get("PD IVRS+MSN exact matches", 0))),
        ("PD CZ exception matches", str(stats.get("PD CZ exception matches", 0))),
        ("PD excluded - HES communication", str(stats.get("PD excluded - HES communication", 0))),
        ("PD excluded - MDM non-PD status", str(stats.get("PD excluded - MDM non-PD status", 0))),
        ("PD recheck - MDM IVRS mismatch", str(stats.get("PD recheck - MDM IVRS mismatch", 0))),
        ("PD recheck - PD IVRS/MSN mismatch", str(stats.get("PD recheck - PD IVRS/MSN mismatch", 0))),
        ("Billing matches", str(stats.get("Billing matches", 0))),
        ("SAT matches", str(stats.get("SAT matches", 0))),
        ("Master vs Billing - Both Present", str(stats.get("Master vs Billing - Both Present", 0))),
        ("Master vs Billing - Master Only", str(stats.get("Master vs Billing - Master Only", 0))),
        ("Master vs Billing - Billing Only", str(stats.get("Master vs Billing - Billing Only", 0))),
        ("Master vs Billing - Neither Present", str(stats.get("Master vs Billing - Neither Present", 0))),
        ("SAT vs Billing - Both Present", str(stats.get("SAT vs Billing - Both Present", 0))),
        ("SAT vs Billing - SAT Only", str(stats.get("SAT vs Billing - SAT Only", 0))),
        ("SAT vs Billing - Billing Only", str(stats.get("SAT vs Billing - Billing Only", 0))),
        ("SAT vs Billing - Neither Present", str(stats.get("SAT vs Billing - Neither Present", 0))),
        ("Complaint matches", str(stats.get("Complaint matches", 0))),
        ("TD-PD matches", str(stats.get("TD-PD matches", 0))),
        ("Total runtime seconds", str(round(elapsed, 2))),
    ]
    for name, count in load_counts.items():
        rows.append((f"Lookup rows loaded - {name}", str(count)))
    with SUMMARY_FILE.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(["Metric", "Value"])
        writer.writerows(rows)


def validate_inputs() -> None:
    missing = [str(path) for path in FILES.values() if not path.exists()]
    if missing:
        details = "\n".join(f"  - {p}" for p in missing)
        raise FileNotFoundError(
            "One or more Code 1 consolidated CSVs are missing. Run Code 1 first.\n" + details
        )
    if not INPUT_DIR.exists():
        raise FileNotFoundError(f"Input folder not found: {INPUT_DIR}")


def main() -> int:
    start = time.time()
    log("🚀 Code 2 - Final MI Master Generation started")
    log(f"[INPUT] Consolidated data: {CONSOLIDATED_DIR}")
    log(f"[OUTPUT] Final master: {OUTPUT_FILE}")
    validate_inputs()
    db = make_db()
    try:
        load_counts = {}
        loaders = [
            ("MDM", load_mdm),
            ("PD", load_pd),
            ("Billing", load_billing),
            ("SAT", load_sat),
            ("SM-to-SM", load_sm),
            ("Complaints", load_complaints),
            ("TD-PD", load_tdpd),
            ("HES", load_hes),
            ("HES Billing", load_hes_billing),
            ("Feeder-SS Map", load_feeder_ss),
            ("Airtel SIM Inventory", load_airtel_sims),
        ]
        for label, loader in loaders:
            log(f"[LOAD] {label} lookup started")
            count = loader(db)
            load_counts[label] = count
            log(f"[LOAD] {label}: {count:,} lookup rows loaded")

        log("[BUILD] Creating final MI master")
        stats = build_final(db)
        elapsed = time.time() - start
        write_summary(stats, load_counts, elapsed)
        log("✅ Code 2 completed")
        log(f"[OUTPUT] {OUTPUT_FILE}")
        log(f"[SUMMARY] {SUMMARY_FILE}")
        log(f"[TIME] {elapsed:.2f} seconds")
        return 0
    finally:
        db.close()


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except KeyboardInterrupt:
        log("\n[STOPPED] User interrupted processing. Re-run Code 2 to start fresh.")
        raise SystemExit(130)
    except Exception as exc:
        log(f"\n❌ ERROR: {exc}")
        log("Check that Code 1 has completed and all consolidated CSV files are in Output/Consolidated.")
        raise SystemExit(1)
