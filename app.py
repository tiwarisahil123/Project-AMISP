from __future__ import annotations

import csv
import io
import json
import os
import hashlib
import hmac
import secrets
import re
import shutil
import subprocess
import sys
import time
import uuid
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Iterable

import streamlit as st
from openpyxl import Workbook, load_workbook

BASE_DIR = Path(__file__).resolve().parent
ENGINE_DIR = BASE_DIR / "engine"

# Local default: project folder. Render Free: /tmp (ephemeral). Paid Render: /var/data (persistent disk).
DATA_DIR = Path(os.environ.get("METER_TRACKER_DATA_DIR", str(BASE_DIR))).expanduser()
JOBS_DIR = DATA_DIR / "jobs"
OUTPUTS_DIR = DATA_DIR / "outputs"
JOBS_DIR.mkdir(parents=True, exist_ok=True)
OUTPUTS_DIR.mkdir(parents=True, exist_ok=True)
UPLOAD_LIMIT_MB = int(os.environ.get("METER_TRACKER_UPLOAD_LIMIT_MB", "2048"))

st.set_page_config(
    page_title="Meter Billing Tracker",
    page_icon="⚡",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# The latest Code 1/2 engines use these stable source names to classify uploads.
EMPTY_MASTERS = {
    "MDM_Master.csv": [
        "MDM Source Type", "MSN", "IVRS", "Connection status",
        "MDM Asset Timestamp", "Feeder Code", "Feeder", "Substation",
    ],
    "Billing_Master.csv": ["MSN", "Billing timestamp"],
    "PD_Master.csv": ["MSN", "IVRS", "Connection status", "PD date"],
    "SAT_Master.csv": ["Sat no", "Sat msn", "Present msn", "Meter type", "Installation date"],
    "SM_to_SM_Master.csv": [
        "SM to SM Source Type", "Old Meter Serial Number", "New Meter Serial Number",
        "Installation DateTime", "Installation Date", "Installation Time",
        "IVRS", "DTR Code", "Feeder Code", "Installer loginID",
    ],
    "Combined_Complaints.csv": [
        "Complaint Category", "MSN", "Consumer No", "DTR Code", "Feeder Code",
        "Raised Date", "Complaint Status", "Codified Remarks", "Others Codified Remarks",
        "Complaint Closure Remark", "Action Remark", "Meter Manual Read",
        "Action Perform ID", "Is Sim Card Change", "oldsim", "newsim",
    ],
    "TD_PD_Master.csv": [
        "MSN", "Consumer No", "Raised Date", "Discom Status", "Discom Approver TimeStamp",
    ],
}

def safe_name(name: str) -> str:
    name = Path(name).name
    name = re.sub(r"[^A-Za-z0-9._ -]+", "_", name).strip(" .")
    return name or f"upload_{uuid.uuid4().hex[:8]}"

def is_live_uploaded_file(item) -> bool:
    """Return True only for a current Streamlit UploadedFile, not DeletedFile placeholders.

    Streamlit may leave DeletedFile sentinels in widget state after a user removes
    an upload. Those sentinels do not expose `.name`, `.read` or `.seek` like a
    live UploadedFile, and must never reach display or processing code.
    """
    try:
        name = getattr(item, "name", None)
        read_method = getattr(item, "read", None)
        seek_method = getattr(item, "seek", None)
        return isinstance(name, str) and bool(name.strip()) and callable(read_method) and callable(seek_method)
    except Exception:
        return False


def live_uploaded_files(value) -> list:
    """Normalize one/many Streamlit uploads and discard deleted/invalid sentinels."""
    if value is None:
        return []
    candidates = value if isinstance(value, (list, tuple)) else [value]
    return [item for item in candidates if is_live_uploaded_file(item)]

def save_uploaded(uploaded, destination: Path) -> Path:
    if not is_live_uploaded_file(uploaded):
        raise ValueError("An uploaded file was removed or expired. Please reselect it and try again.")
    destination.parent.mkdir(parents=True, exist_ok=True)
    uploaded.seek(0)
    with destination.open("wb") as f:
        shutil.copyfileobj(uploaded, f, length=8 * 1024 * 1024)
    uploaded.seek(0)
    return destination

def write_empty_master(path: Path, headers: list[str]) -> None:
    if path.exists():
        return
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        csv.writer(f).writerow(headers)

def archive_code1_inputs(input_dir: Path) -> None:
    """Keep only HES communication, HES billing and Airtel inventory in Input for Code 2."""
    archive = input_dir.parent / "_Code1_Source_Archive"
    archive.mkdir(parents=True, exist_ok=True)
    keep_tokens = ("hes communication", "hes billing", "airtel sim inventory")
    for path in list(input_dir.iterdir()):
        if not path.is_file():
            continue
        lower = path.name.lower()
        if any(token in lower for token in keep_tokens):
            continue
        shutil.move(str(path), str(archive / path.name))

def normalize_header(value) -> str:
    return re.sub(r"[^a-z0-9]+", "", str(value or "").strip().lower())

def create_airtel_inventory(uploads: list, input_dir: Path, log_lines: list[str]) -> None:
    """Merge multiple Airtel inventories into the one workbook expected by Code 2."""
    out_path = input_dir / "Airtel SIM Inventory.xlsx"
    wb_out = Workbook(write_only=True)
    ws_out = wb_out.create_sheet("Inventory")
    ws_out.append(["SIM_NO"])
    total = 0

    for uploaded in live_uploaded_files(uploads):
        name = safe_name(uploaded.name)
        suffix = Path(name).suffix.lower()
        try:
            if suffix == ".csv":
                uploaded.seek(0)
                sample = uploaded.read(8192).decode("utf-8-sig", errors="replace")
                uploaded.seek(0)
                reader = csv.reader(io.StringIO(sample))
                header = next(reader, [])
                sim_idx = next((i for i, h in enumerate(header)
                                if normalize_header(h) in {"simno", "simnumber", "iccid", "simid"}), None)
                if sim_idx is None:
                    log_lines.append(f"[WARNING] Airtel inventory skipped (SIM_NO header not found): {name}")
                    continue
                for row in csv.reader(io.TextIOWrapper(uploaded, encoding="utf-8-sig", errors="replace")):
                    if sim_idx < len(row) and str(row[sim_idx]).strip():
                        ws_out.append([row[sim_idx]])
                        total += 1
            elif suffix in {".xlsx", ".xlsm"}:
                uploaded.seek(0)
                wb_in = load_workbook(uploaded, read_only=True, data_only=True, keep_links=False)
                try:
                    ws = wb_in[wb_in.sheetnames[0]]
                    rows = ws.iter_rows(values_only=True)
                    header = next(rows, ())
                    sim_idx = next((i for i, h in enumerate(header)
                                    if normalize_header(h) in {"simno", "simnumber", "iccid", "simid"}), None)
                    if sim_idx is None:
                        log_lines.append(f"[WARNING] Airtel inventory skipped (SIM_NO header not found): {name}")
                        continue
                    for row in rows:
                        if sim_idx < len(row) and row[sim_idx] is not None and str(row[sim_idx]).strip():
                            ws_out.append([row[sim_idx]])
                            total += 1
                finally:
                    wb_in.close()
            else:
                log_lines.append(f"[WARNING] Unsupported Airtel inventory type: {name}")
        except Exception as exc:
            log_lines.append(f"[WARNING] Could not read Airtel inventory {name}: {exc}")

    wb_out.save(out_path)
    log_lines.append(f"[AIRTEL] Combined inventory rows written: {total:,}")
    if total == 0:
        log_lines.append("[WARNING] No Airtel SIM identifiers were loaded. Nonblank SIMs may fall back to Jio classification.")

def get_uploads():
    """Return only live UploadedFile objects; ignore Streamlit DeletedFile sentinels."""
    keys = (
        "mi_consumer", "mi_dtr", "mi_feeder", "sm_to_sm", "hes_comm", "hes_billing",
        "mdm_consumer", "mdm_dtr", "mdm_feeder", "mdm_billing", "billing_push",
        "compl_consumer", "compl_dtr", "compl_feeder", "sat", "pd", "tdpd", "airtel",
    )
    return {key: live_uploaded_files(st.session_state.get(key)) for key in keys}


def iter_billing_push_records(path: Path, log_lines: list[str]) -> list[dict]:
    """Read billing-push CSV/XLSX records, including CSV members in ZIP files."""
    records = []

    def consume_rows(headers, rows, label):
        hmap = {normalize_header(h): i for i, h in enumerate(headers)}
        msn_aliases = ("msn", "meterserialno", "meterserialnumber", "meterid", "presentmsn", "newmsn")
        status_aliases = ("billingpushstatus", "pushstatus", "status", "result", "response", "billingstatus")
        remark_aliases = ("billingpushremarks", "remarks", "remark", "error", "message", "description")
        time_aliases = ("pushedon", "pushtime", "timestamp", "createdon", "datetime", "date")
        find = lambda aliases: next((hmap[a] for a in aliases if a in hmap), None)
        mi, si, ri, ti = find(msn_aliases), find(status_aliases), find(remark_aliases), find(time_aliases)
        if mi is None or si is None:
            log_lines.append(f"[WARNING] Billing Push skipped for {label}: MSN/status headers not detected.")
            return
        for row in rows:
            if mi >= len(row):
                continue
            msn = str(row[mi] or "").strip().upper()
            if not msn:
                continue
            records.append({
                "msn": msn,
                "status": str(row[si] or "").strip() if si < len(row) else "",
                "remarks": str(row[ri] or "").strip() if ri is not None and ri < len(row) else "",
                "timestamp": str(row[ti] or "").strip() if ti is not None and ti < len(row) else "",
            })

    suffix = path.suffix.lower()
    if suffix == ".csv":
        with path.open("r", encoding="utf-8-sig", errors="replace", newline="") as f:
            reader = csv.reader(f)
            headers = next(reader, [])
            consume_rows(headers, reader, path.name)
    elif suffix in {".xlsx", ".xlsm"}:
        wb = load_workbook(path, read_only=True, data_only=True, keep_links=False)
        try:
            ws = wb[wb.sheetnames[0]]
            rows = ws.iter_rows(values_only=True)
            headers = next(rows, ())
            consume_rows(headers, rows, path.name)
        finally:
            wb.close()
    elif suffix == ".zip":
        with zipfile.ZipFile(path) as archive:
            for member in archive.namelist():
                if member.lower().endswith(".csv") and not member.endswith("/"):
                    with archive.open(member) as raw:
                        text = io.TextIOWrapper(raw, encoding="utf-8-sig", errors="replace", newline="")
                        reader = csv.reader(text)
                        headers = next(reader, [])
                        consume_rows(headers, reader, f"{path.name}!{member}")
    return records

def append_billing_push(final_csv: Path, push_dir: Path, log_lines: list[str]) -> None:
    files = sorted(p for p in push_dir.rglob("*") if p.is_file())
    if not files:
        log_lines.append("[BILLING PUSH] No Billing Push report uploaded; skipped.")
        return

    push_map = {}
    for path in files:
        try:
            for record in iter_billing_push_records(path, log_lines):
                key = re.sub(r"\.0$", "", record["msn"]).strip()
                old = push_map.get(key)
                # Prefer the latest timestamp when present; otherwise preserve last encountered row.
                if old is None or (record["timestamp"] and record["timestamp"] >= old.get("timestamp", "")):
                    push_map[key] = record
        except Exception as exc:
            log_lines.append(f"[WARNING] Billing Push read failed for {path.name}: {exc}")

    if not push_map:
        log_lines.append("[BILLING PUSH] No usable MSN/status records found; no columns appended.")
        return

    temp = final_csv.with_suffix(".billing_push.tmp")
    matched = 0
    with final_csv.open("r", encoding="utf-8-sig", errors="replace", newline="") as src, \
         temp.open("w", encoding="utf-8-sig", newline="") as dst:
        reader = csv.DictReader(src)
        base_fields = list(reader.fieldnames or [])
        extra = ["Billing Push Status", "Billing Push Remarks", "Billing Push Timestamp"]
        fields = base_fields + [x for x in extra if x not in base_fields]
        writer = csv.DictWriter(dst, fieldnames=fields, extrasaction="ignore")
        writer.writeheader()
        for row in reader:
            keys = [
                re.sub(r"\.0$", "", str(row.get("Present MSN", "") or "").strip().upper()),
                re.sub(r"\.0$", "", str(row.get("MSN", "") or "").strip().upper()),
            ]
            hit = next((push_map[k] for k in keys if k and k in push_map), None)
            if hit:
                matched += 1
                row["Billing Push Status"] = hit["status"]
                row["Billing Push Remarks"] = hit["remarks"]
                row["Billing Push Timestamp"] = hit["timestamp"]
            writer.writerow(row)
    temp.replace(final_csv)
    log_lines.append(f"[BILLING PUSH] Records matched to Final MI Master rows: {matched:,}")

def prepare_empty_optional_masters(consolidated_dir: Path) -> None:
    for filename, headers in EMPTY_MASTERS.items():
        write_empty_master(consolidated_dir / filename, headers)

class JobExecutionError(RuntimeError):
    def __init__(self, message: str, job_id: str, logs: list[str]):
        super().__init__(message)
        self.job_id = job_id
        self.logs = logs

def run_engine(script: Path, cwd: Path, label: str, log_lines: list[str], log_placeholder=None) -> int:
    """Run an engine while streaming its console output into the Streamlit page."""
    log_lines.append(f"[RUN] {label}")
    process = subprocess.Popen(
        [sys.executable, str(script)],
        cwd=str(cwd),
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        text=True,
        encoding="utf-8",
        errors="replace",
        bufsize=1,
    )
    assert process.stdout is not None
    for raw_line in process.stdout:
        line = raw_line.rstrip("\r\n")
        log_lines.append(line)
        if log_placeholder is not None:
            log_placeholder.code("\n".join(log_lines[-45:]), language="text")
    return process.wait()

def execute_job(uploads: dict, log_placeholder=None) -> tuple[str, Path, list[str]]:
    job_id = datetime.now().strftime("%Y%m%d_%H%M%S") + "_" + uuid.uuid4().hex[:6]
    job_dir = JOBS_DIR / job_id
    input_dir = job_dir / "Input"
    output_dir = job_dir / "Output"
    push_dir = job_dir / "Billing_Push"
    for d in (input_dir, output_dir, push_dir):
        d.mkdir(parents=True, exist_ok=True)

    log_lines = []
    saved_manifest = []

    def save_group(items, prefix, group, ext_filter=None):
        for idx, item in enumerate(live_uploaded_files(items), start=1):
            original = safe_name(item.name)
            suffix = Path(original).suffix.lower()
            if ext_filter and suffix not in ext_filter:
                log_lines.append(f"[WARNING] Unsupported type for {group}: {original}")
                continue
            destination = input_dir / f"{prefix}__{idx:02d}__{original}"
            save_uploaded(item, destination)
            saved_manifest.append({"group": group, "original_name": original, "saved_as": destination.name})
            log_lines.append(f"[UPLOAD] {group}: {original}")

    # Stable filename prefixes keep Code 1's existing classifier intact.
    save_group(uploads["mi_consumer"], "Consumer Consolidated MI", "MI Consumer", {".zip", ".csv", ".xlsx"})
    save_group(uploads["mi_dtr"], "DTR MI Status Report", "MI DTR", {".zip", ".csv", ".xlsx"})
    save_group(uploads["mi_feeder"], "Feeder MI Status Report", "MI Feeder", {".zip", ".csv", ".xlsx"})
    save_group(uploads["sm_to_sm"], "SM to SM", "SM to SM", {".zip", ".csv", ".xlsx"})
    save_group(uploads["hes_comm"], "HES Communication", "HES Communication", {".xlsx", ".xlsm"})
    # Multiple HES Billing sources are combined by the Code 2 loader.
    save_group(
        uploads["hes_billing"], "HES Billing", "HES Billing",
        {".zip", ".csv", ".xlsx", ".xlsb", ".xlsm"}
    )
    save_group(uploads["mdm_consumer"], "Master Information", "MDM Consumer", {".zip", ".csv", ".xlsx"})
    save_group(uploads["mdm_dtr"], "DTR Information", "MDM DTR", {".zip", ".csv", ".xlsx"})
    save_group(uploads["mdm_feeder"], "Feeder Master Information", "MDM Feeder", {".zip", ".csv", ".xlsx"})
    save_group(uploads["mdm_billing"], "Monthly Billing Data", "MDM Billing", {".zip", ".csv", ".xlsx"})
    save_group(uploads["compl_consumer"], "Consumer Complaint Report", "Complaints Consumer", {".zip", ".csv", ".xlsx"})
    save_group(uploads["compl_dtr"], "DTR Complaint Report", "Complaints DTR", {".zip", ".csv", ".xlsx"})
    save_group(uploads["compl_feeder"], "Feeder Complaint Report", "Complaints Feeder", {".zip", ".csv", ".xlsx"})
    save_group(uploads["sat"], "SAT Master", "SAT", {".zip", ".csv", ".xlsx"})
    save_group(uploads["pd"], "PD Master", "PD", {".zip", ".csv", ".xlsx"})
    save_group(uploads["tdpd"], "TD PD", "TD-PD", {".zip", ".csv", ".xlsx"})

    for idx, item in enumerate(live_uploaded_files(uploads["billing_push"]), start=1):
        original = safe_name(item.name)
        destination = push_dir / f"{idx:02d}__{original}"
        save_uploaded(item, destination)
        saved_manifest.append({"group": "Billing Push", "original_name": original, "saved_as": str(destination.relative_to(job_dir))})
        log_lines.append(f"[UPLOAD] Billing Push: {original}")

    create_airtel_inventory(uploads["airtel"], input_dir, log_lines)
    saved_manifest.append({"group": "Airtel SIM Inventory", "saved_as": "Input/Airtel SIM Inventory.xlsx"})

    if not any(uploads[k] for k in ("mi_consumer", "mi_dtr", "mi_feeder")):
        raise ValueError("MI Report is required. Upload at least one Consumer, DTR or Feeder MI report.")

    (job_dir / "upload_manifest.json").write_text(json.dumps(saved_manifest, indent=2), encoding="utf-8")

    # Auto-inventory supplied source groups. Code 1 consolidates all matching files;
    # missing optional groups are stubbed with header-only masters for Code 2.
    group_counts = {}
    for item in saved_manifest:
        group_counts[item["group"]] = group_counts.get(item["group"], 0) + 1
    log_lines.append("[AUTO-DETECT] Uploaded source inventory:")
    for group, count in sorted(group_counts.items()):
        log_lines.append(f"  - {group}: {count} file(s)")
    missing_optional = [
        label for key, label in (
            ("sm_to_sm", "SM to SM"), ("hes_comm", "HES Communication"),
            ("hes_billing", "HES Billing"), ("mdm_consumer", "Consumer MDM"),
            ("mdm_dtr", "DTR MDM"), ("mdm_feeder", "Feeder MDM"),
            ("mdm_billing", "MDM Billing"), ("billing_push", "Billing Push"),
            ("compl_consumer", "Consumer Complaints"), ("compl_dtr", "DTR Complaints"),
            ("compl_feeder", "Feeder Complaints"), ("sat", "SAT Master"),
            ("pd", "PD Master"), ("tdpd", "TD-PD"),
        ) if not uploads.get(key)
    ]
    if missing_optional:
        log_lines.append("[AUTO-DETECT] Optional groups not supplied: " + ", ".join(missing_optional))

    # Place the engine files beside Input/Output, since the scripts resolve paths from __file__.
    shutil.copy2(ENGINE_DIR / "Code_1_Source_Consolidation.py", job_dir / "Code_1_Source_Consolidation.py")
    shutil.copy2(ENGINE_DIR / "Code_2_Final_MI_Master.py", job_dir / "Code_2_Final_MI_Master.py")

    engine1 = job_dir / "Code_1_Source_Consolidation.py"
    engine2 = job_dir / "Code_2_Final_MI_Master.py"

    # Run Code 1.
    log_lines.append("=== CODE 1: SOURCE CONSOLIDATION ===")
    p1_returncode = run_engine(engine1, job_dir, "Code 1 - Source Consolidation", log_lines, log_placeholder)
    if p1_returncode != 0:
        log_file = job_dir / "processing.log"
        log_file.write_text("\n".join(log_lines), encoding="utf-8")
        raise JobExecutionError("Code 1 failed. Review the processing log.", job_id, log_lines)

    consolidated = output_dir / "Consolidated"
    consolidated.mkdir(parents=True, exist_ok=True)
    prepare_empty_optional_masters(consolidated)
    # Code 1 has already consumed these. Keep only HES inputs and Airtel inventory
    # in Input so Code 2 cannot confuse MDM Billing with HES Billing.
    archive_code1_inputs(input_dir)

    # Run Code 2.
    log_lines.append("=== CODE 2: FINAL MI MASTER ===")
    p2_returncode = run_engine(engine2, job_dir, "Code 2 - Final MI Master", log_lines, log_placeholder)
    if p2_returncode != 0:
        log_file = job_dir / "processing.log"
        log_file.write_text("\n".join(log_lines), encoding="utf-8")
        raise JobExecutionError("Code 2 failed. Review the processing log.", job_id, log_lines)

    final_csv = output_dir / "Final" / "Final_MI_Master.csv"
    if not final_csv.exists():
        log_file = job_dir / "processing.log"
        log_file.write_text("\n".join(log_lines), encoding="utf-8")
        raise JobExecutionError("Code 2 completed without producing Final_MI_Master.csv.", job_id, log_lines)

    append_billing_push(final_csv, push_dir, log_lines)
    summary = output_dir / "Final" / "Part2_Summary.csv"
    log_file = job_dir / "processing.log"
    log_file.write_text("\n".join(log_lines), encoding="utf-8")

    # Share access is per-job: another user needs both the Job ID and this key.
    access_key = secrets.token_urlsafe(24)
    access_metadata = {
        "job_id": job_id,
        "status": "complete",
        "created_at": datetime.now().isoformat(timespec="seconds"),
        "access_key_sha256": hashlib.sha256(access_key.encode("utf-8")).hexdigest(),
    }
    (job_dir / "download_access.json").write_text(
        json.dumps(access_metadata, indent=2), encoding="utf-8"
    )
    log_lines.append("[DOWNLOAD] Secure per-job download key generated.")
    return job_id, final_csv, log_lines, access_key

def make_output_zip(job_id: str) -> Path:
    job_dir = JOBS_DIR / job_id
    zip_path = OUTPUTS_DIR / f"Meter_Billing_Tracker_{job_id}.zip"
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as z:
        candidates = [
            job_dir / "Output" / "Final" / "Final_MI_Master.csv",
            job_dir / "Output" / "Final" / "Part2_Summary.csv",
            job_dir / "Output" / "Consolidated" / "Consolidation_Summary.csv",
            job_dir / "processing.log",
            job_dir / "upload_manifest.json",
        ]
        for p in candidates:
            if p.exists():
                z.write(p, p.name)
    return zip_path


def safe_job_dir(job_id: str) -> Path | None:
    if not re.fullmatch(r"\d{8}_\d{6}_[a-f0-9]{6}", str(job_id or "")):
        return None
    candidate = (JOBS_DIR / job_id).resolve()
    try:
        candidate.relative_to(JOBS_DIR.resolve())
    except ValueError:
        return None
    return candidate if candidate.is_dir() else None


def verify_job_access(job_id: str, access_key: str) -> tuple[bool, str]:
    job_dir = safe_job_dir(job_id)
    if not job_dir:
        return False, "Job ID was not found."
    meta_file = job_dir / "download_access.json"
    if not meta_file.exists():
        return False, "No share key is available for this report."
    try:
        metadata = json.loads(meta_file.read_text(encoding="utf-8"))
    except Exception:
        return False, "Download metadata is unreadable."
    supplied_hash = hashlib.sha256(str(access_key or "").encode("utf-8")).hexdigest()
    stored_hash = str(metadata.get("access_key_sha256", ""))
    if metadata.get("status") != "complete" or not stored_hash or not hmac.compare_digest(supplied_hash, stored_hash):
        return False, "Invalid Job ID or download key."
    final_csv = job_dir / "Output" / "Final" / "Final_MI_Master.csv"
    zip_file = OUTPUTS_DIR / f"Meter_Billing_Tracker_{job_id}.zip"
    if not final_csv.exists() and not zip_file.exists():
        return False, "Report files are no longer available on this Render instance."
    return True, ""


def deferred_file(path: Path):
    def _open_file():
        return path.open("rb")
    return _open_file


def render_job_downloads(job_id: str, access_key: str, widget_prefix: str):
    ok, reason = verify_job_access(job_id, access_key)
    if not ok:
        st.error(reason)
        return
    job_dir = safe_job_dir(job_id)
    final_csv = job_dir / "Output" / "Final" / "Final_MI_Master.csv"
    zip_file = OUTPUTS_DIR / f"Meter_Billing_Tracker_{job_id}.zip"
    st.success(f"Report ready · Job ID: {job_id}")
    c1, c2 = st.columns(2, gap="medium")
    with c1:
        if final_csv.exists():
            st.download_button(
                "⬇ Download Final MI Master CSV",
                data=deferred_file(final_csv),
                file_name="Final_MI_Master.csv",
                mime="text/csv",
                key=f"{widget_prefix}_csv_{job_id}",
                on_click="ignore",
                use_container_width=True,
                help=f"File size: {final_csv.stat().st_size / (1024*1024):,.1f} MB",
            )
    with c2:
        if zip_file.exists():
            st.download_button(
                "⬇ Download Complete Output ZIP",
                data=deferred_file(zip_file),
                file_name=zip_file.name,
                mime="application/zip",
                key=f"{widget_prefix}_zip_{job_id}",
                on_click="ignore",
                use_container_width=True,
                help=f"File size: {zip_file.stat().st_size / (1024*1024):,.1f} MB",
            )


def render_shared_download_center():
    st.divider()
    st.markdown("<div class='section-heading'>Download a shared report</div>", unsafe_allow_html=True)
    st.markdown("<div class='section-copy'>Enter the Job ID and Download Key shared by the report creator.</div>", unsafe_allow_html=True)
    with st.form("shared_report_download_form", clear_on_submit=False):
        c1, c2 = st.columns(2, gap="medium")
        with c1:
            shared_job_id = st.text_input("Job ID", placeholder="20261218_123456_a1b2c3")
        with c2:
            shared_key = st.text_input("Download Key", type="password", placeholder="Paste shared key")
        submitted = st.form_submit_button("Find report", use_container_width=True)
    if submitted:
        ok, reason = verify_job_access(shared_job_id.strip(), shared_key.strip())
        if ok:
            st.session_state["shared_download_job_id"] = shared_job_id.strip()
            st.session_state["shared_download_key"] = shared_key.strip()
        else:
            st.session_state.pop("shared_download_job_id", None)
            st.session_state.pop("shared_download_key", None)
            st.error(reason)
    job_id = st.session_state.get("shared_download_job_id")
    key = st.session_state.get("shared_download_key")
    if job_id and key:
        render_job_downloads(job_id, key, "shared")


def upload_widget(label: str, key: str, file_types: list[str], multiple: bool = True, help_text: str | None = None):
    files = st.file_uploader(
        label,
        type=file_types,
        accept_multiple_files=multiple,
        key=key,
        help=help_text,
        max_upload_size=UPLOAD_LIMIT_MB,
    )
    files = live_uploaded_files(files)
    count = len(files)
    if count:
        st.caption(f"✓ {count} file{'s' if count != 1 else ''} selected")
    else:
        st.caption("No file selected")
    return files

def upload_card(title: str, description: str, required: bool = False):
    container = st.container(border=True)
    with container:
        left, right = st.columns([5, 1])
        with left:
            st.markdown(f"#### {title}")
        with right:
            st.markdown(
                f"<div class='status-pill {'required' if required else 'optional'}'>"
                f"{'REQUIRED' if required else 'OPTIONAL'}</div>",
                unsafe_allow_html=True,
            )
        st.markdown(f"<div class='card-description'>{description}</div>", unsafe_allow_html=True)

def selected_file_total(uploads: dict) -> int:
    total = 0
    for value in uploads.values():
        if isinstance(value, list):
            total += len(value)
        elif value:
            total += 1
    return total

st.markdown("""
<style>
:root {
    --brand: #146c72;
    --brand-dark: #0d555b;
    --ink: #172b3a;
    --muted: #687887;
    --line: #dce5ec;
}
.block-container {
    max-width: 1580px;
    padding-top: 2rem;
    padding-bottom: 3rem;
}
[data-testid="stHeader"] {background: transparent;}
[data-testid="stSidebar"] {border-right: 1px solid var(--line);}
.hero {
    background: linear-gradient(115deg, #123d5a 0%, #146c72 58%, #23958c 100%);
    border-radius: 20px;
    padding: 28px 32px;
    color: white;
    margin-bottom: 22px;
    box-shadow: 0 12px 28px rgba(18, 61, 90, .13);
}
.hero-kicker {
    font-size: .76rem;
    font-weight: 750;
    letter-spacing: .12em;
    text-transform: uppercase;
    color: #bcebe5;
    margin-bottom: 8px;
}
.hero-title {
    color: white !important;
    font-size: clamp(1.8rem, 3vw, 2.6rem);
    font-weight: 800;
    line-height: 1.12;
    margin: 0;
}
.hero-copy {
    color: #e2f1f1;
    font-size: 1rem;
    margin-top: 9px;
    max-width: 760px;
}
.hero-tags {margin-top: 18px; display:flex; flex-wrap:wrap; gap:8px;}
.hero-tag {
    border: 1px solid rgba(255,255,255,.28);
    background: rgba(255,255,255,.12);
    color: #fff;
    border-radius: 999px;
    padding: 5px 11px;
    font-size: .78rem;
    font-weight: 600;
}
.section-heading {
    color: var(--ink);
    font-size: 1.2rem;
    font-weight: 800;
    margin: 8px 0 3px;
}
.section-copy {color: var(--muted); font-size: .9rem; margin-bottom: 12px;}
div[data-testid="stVerticalBlockBorderWrapper"] {
    border-radius: 15px;
    border-color: var(--line);
    background: #fff;
}
.status-pill {
    display:inline-block;
    padding:4px 8px;
    border-radius:999px;
    font-size:.64rem;
    font-weight:800;
    letter-spacing:.04em;
    white-space:nowrap;
    margin-top:5px;
}
.status-pill.required {background:#fff1e8; color:#b45309;}
.status-pill.optional {background:#eef3f7; color:#607487;}
.card-description {color:var(--muted); font-size:.86rem; margin-top:-7px; margin-bottom:12px;}
div[data-testid="stFileUploader"] {
    border: 1px dashed #c7d6df;
    border-radius: 11px;
    padding: 8px 10px;
    background: #f8fafc;
}
div[data-testid="stFileUploader"] section {padding: 2px 0;}
div[data-testid="stFileUploader"] button {
    border-radius: 8px;
    font-weight: 650;
}
div[data-testid="stFileUploader"] small {color:#6b7d8b;}
.stTabs [data-baseweb="tab-list"] {
    gap: 8px;
    border-bottom: 1px solid var(--line);
}
.stTabs [data-baseweb="tab"] {
    border-radius: 10px 10px 0 0;
    padding: 12px 17px;
    font-weight: 700;
}
.stTabs [aria-selected="true"] {
    color: var(--brand) !important;
}
div.stButton > button[kind="primary"] {
    min-height: 3.25rem;
    border-radius: 11px;
    font-size: 1rem;
    font-weight: 800;
    background: var(--brand);
    border-color: var(--brand);
}
div.stButton > button[kind="primary"]:hover {
    background: var(--brand-dark);
    border-color: var(--brand-dark);
}
div[data-testid="stMetric"] {
    background: #fff;
    border: 1px solid var(--line);
    padding: 12px 15px;
    border-radius: 13px;
}
div[data-testid="stMetricLabel"] {color:var(--muted);}
.helper-box {
    background:#eff7f7;
    border:1px solid #d6e9e8;
    border-radius:12px;
    padding:13px 15px;
    color:#315b60;
    font-size:.88rem;
}
.footer-note {color:#8796a3; font-size:.78rem; text-align:center; margin-top:24px;}
@media (max-width: 900px) {
    .block-container {padding-left:1rem; padding-right:1rem;}
    .hero {padding:22px 20px;}
}
</style>
""", unsafe_allow_html=True)

st.markdown("""
<div class="hero">
  <div class="hero-kicker">Smart Meter Operations · MIS Portal</div>
  <div class="hero-title">Meter Billing Tracker</div>
  <div class="hero-copy">
    Upload daily MI and supporting reports, run your existing Code 1 + Code 2
    processing pipeline, and download the consolidated Final MI Master.
  </div>
  <div class="hero-tags">
    <span class="hero-tag">Multi-file upload</span>
    <span class="hero-tag">Job-wise processing</span>
    <span class="hero-tag">CSV output</span>
    <span class="hero-tag">Local workspace</span>
  </div>
</div>
""", unsafe_allow_html=True)

with st.sidebar:
    st.markdown("### ⚡ Meter Billing Tracker")
    st.caption("Smart Meter MIS generation portal")
    st.divider()
    st.markdown("**Processing pipeline**")
    st.markdown("1. Source uploads")
    st.markdown("2. Code 1 · Consolidation")
    st.markdown("3. Code 2 · Final MI Master")
    st.markdown("4. Billing Push mapping")
    st.divider()
    st.markdown("**Supported formats**")
    st.caption("ZIP · CSV · XLSX · XLSM · XLSB (HES Billing)")
    st.info("MI reports are required. All other upload sections are optional.")
    st.caption("Local version · Add authentication before public deployment.")

st.markdown("<div class='section-heading'>Upload your reports</div>", unsafe_allow_html=True)
st.caption("Removed or expired upload entries are ignored automatically. Re-select any file that shows as no longer available.")
st.markdown(
    "<div class='section-copy'>Select one or more files in each section. "
    "You can upload Consumer, DTR and Feeder reports together.</div>",
    unsafe_allow_html=True,
)

tab_core, tab_enrichment, tab_reference = st.tabs([
    "①  Core Reports",
    "②  Billing & Communication",
    "③  Complaints & Masters",
])

with tab_core:
    left, right = st.columns([1.35, 1], gap="large")
    with left:
        upload_card("MI Reports", "At least one MI report is required. Upload multiple files for any category.", True)
        mi_a, mi_b, mi_c = st.columns(3, gap="medium")
        with mi_a:
            upload_widget("Consumer MI", "mi_consumer", ["zip", "csv", "xlsx"])
        with mi_b:
            upload_widget("DTR MI", "mi_dtr", ["zip", "csv", "xlsx"])
        with mi_c:
            upload_widget("Feeder MI", "mi_feeder", ["zip", "csv", "xlsx"])
        st.markdown(
            "<div class='helper-box'>Required: upload at least one Consumer, DTR or Feeder MI report.</div>",
            unsafe_allow_html=True,
        )
    with right:
        upload_card("SM to SM", "Optional meter replacement and MSN mapping reports.")
        upload_widget("SM to SM files", "sm_to_sm", ["zip", "csv", "xlsx"])
        st.write("")
        upload_card("HES Communication", "Optional current communication status and timestamp workbooks.")
        upload_widget("HES Communication workbooks", "hes_comm", ["xlsx", "xlsm"])

with tab_enrichment:
    left, right = st.columns(2, gap="large")
    with left:
        upload_card("HES Billing", "Upload the billing workbook or Schedule ZIP. One source is used by the current engine.")
        upload_widget("HES Billing sources", "hes_billing", ["xlsx", "xlsb", "xlsm", "zip", "csv"], multiple=True)
        st.write("")
        upload_card("MDM Billing", "Optional billing source files consolidated by Code 1.")
        upload_widget("MDM Billing files", "mdm_billing", ["zip", "csv", "xlsx"])
    with right:
        upload_card("MDM Master", "Optional Consumer, DTR and Feeder master reports.")
        mdm_a, mdm_b, mdm_c = st.columns(3, gap="small")
        with mdm_a:
            upload_widget("Consumer MDM", "mdm_consumer", ["zip", "csv", "xlsx"])
        with mdm_b:
            upload_widget("DTR MDM", "mdm_dtr", ["zip", "csv", "xlsx"])
        with mdm_c:
            upload_widget("Feeder MDM", "mdm_feeder", ["zip", "csv", "xlsx"])
        st.write("")
        upload_card("Billing Push", "Optional Success, Reject, Pending and error/remarks report.")
        upload_widget("Billing Push reports", "billing_push", ["zip", "csv", "xlsx", "xlsm"])

with tab_reference:
    left, right = st.columns(2, gap="large")
    with left:
        upload_card("Complaint Reports", "Optional Consumer, DTR and Feeder complaint exports.")
        upload_widget("Consumer complaints", "compl_consumer", ["zip", "csv", "xlsx"])
        upload_widget("DTR complaints", "compl_dtr", ["zip", "csv", "xlsx"])
        upload_widget("Feeder complaints", "compl_feeder", ["zip", "csv", "xlsx"])
    with right:
        upload_card("Reference Masters", "Optional SAT, PD and TD-PD reports.")
        upload_widget("SAT Master", "sat", ["zip", "csv", "xlsx"])
        upload_widget("PD Master", "pd", ["zip", "csv", "xlsx"])
        upload_widget("TD-PD reports", "tdpd", ["zip", "csv", "xlsx"])
        st.write("")
        upload_card("SIM Classification", "Upload Airtel SIM inventory for accurate Airtel/Jio classification.")
        upload_widget("Airtel SIM inventory (SIM_NO)", "airtel", ["xlsx", "xlsm", "csv"])

st.divider()
uploads = get_uploads()
mi_count = sum(len(uploads[k] or []) for k in ("mi_consumer", "mi_dtr", "mi_feeder"))
total_count = selected_file_total(uploads)
hes_count = len(uploads["hes_comm"] or [])

st.info(f"Multiple files are supported. Per-file uploader limit: {UPLOAD_LIMIT_MB:,} MB. Actual total processing capacity depends on Render RAM, CPU and storage.")
st.markdown("<div class='section-heading'>Ready to generate?</div>", unsafe_allow_html=True)
st.markdown(
    "<div class='section-copy'>Review your selected files, then run the consolidation and Final MI Master generation.</div>",
    unsafe_allow_html=True,
)
metric_a, metric_b, metric_c = st.columns(3, gap="medium")
metric_a.metric("MI files selected", mi_count, help="At least one MI report is required.")
metric_b.metric("Total files selected", total_count)
metric_c.metric("HES communication files", hes_count)

with st.expander("Review selected files", expanded=False):
    has_any = False
    group_labels = {
        "mi_consumer": "Consumer MI", "mi_dtr": "DTR MI", "mi_feeder": "Feeder MI",
        "sm_to_sm": "SM to SM", "hes_comm": "HES Communication", "hes_billing": "HES Billing",
        "mdm_consumer": "Consumer MDM", "mdm_dtr": "DTR MDM", "mdm_feeder": "Feeder MDM",
        "mdm_billing": "MDM Billing", "billing_push": "Billing Push",
        "compl_consumer": "Consumer Complaints", "compl_dtr": "DTR Complaints",
        "compl_feeder": "Feeder Complaints", "sat": "SAT Master", "pd": "PD Master",
        "tdpd": "TD-PD", "airtel": "Airtel SIM Inventory",
    }
    for key, label in group_labels.items():
        value = uploads.get(key)
        files = live_uploaded_files(value)
        if files:
            has_any = True
            st.markdown(f"**{label}**")
            st.caption(" · ".join(safe_name(f.name) for f in files))
    if not has_any:
        st.caption("No files selected yet.")

left_action, right_action = st.columns([3, 1])
with left_action:
    st.markdown(
        "<div class='helper-box'>Your files are processed in a separate job folder. "
        "The original upload files are not modified. Code 1 runs first, followed by Code 2.</div>",
        unsafe_allow_html=True,
    )
with right_action:
    generate = st.button(
        "⚡ Generate Final MI Master",
        type="primary",
        use_container_width=True,
        disabled=(mi_count == 0),
    )

if generate:
    try:
        with st.status("Preparing and processing reports…", expanded=True) as status:
            st.write("Saving uploaded files into an isolated job folder.")
            live_log = st.empty()
            job_id, final_csv, logs, access_key = execute_job(uploads, live_log)
            zip_path = make_output_zip(job_id)
            status.update(label="Report generated successfully", state="complete", expanded=False)
        st.session_state["last_job_id"] = job_id
        st.session_state["last_final_csv"] = str(final_csv)
        st.session_state["last_zip"] = str(zip_path)
        st.session_state["last_job_access_key"] = access_key
        st.success(f"Generated Final MI Master for job {job_id}")
    except Exception as exc:
        st.error(str(exc))
        st.session_state["last_error"] = str(exc)
        if getattr(exc, "logs", None):
            st.code("\\n".join(exc.logs[-100:]), language="text")
        else:
            st.exception(exc)

last_job_id = st.session_state.get("last_job_id")
if last_job_id:
    final_path = Path(st.session_state.get("last_final_csv", ""))
    access_key = st.session_state.get("last_job_access_key", "")
    if final_path.exists():
        st.divider()
        st.markdown("<div class='section-heading'>Generated reports</div>", unsafe_allow_html=True)
        st.caption(f"Job ID: {last_job_id}")
        render_job_downloads(last_job_id, access_key, "owner")
        with st.expander("Share this report with another user", expanded=True):
            st.write("Share both values with the colleague who needs to download this report.")
            ca, cb = st.columns(2, gap="medium")
            with ca:
                st.text_input("Share Job ID", value=last_job_id, disabled=True, key=f"share_job_{last_job_id}")
            with cb:
                st.text_input("Share Download Key", value=access_key, disabled=True, key=f"share_key_{last_job_id}")
            st.warning("Treat the Download Key like a password. Anyone with both values can download this report.")
        log_path = JOBS_DIR / last_job_id / "processing.log"
        if log_path.exists():
            with st.expander("View processing log"):
                st.code(log_path.read_text(encoding="utf-8", errors="replace"), language="text")

render_shared_download_center()

st.markdown("<div class='footer-note'>Meter Billing Tracker · Streamlit Local Edition · Powered by Code 1 + Code 2</div>", unsafe_allow_html=True)
