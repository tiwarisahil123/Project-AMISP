#!/usr/bin/env python3
"""Code 1 - consolidate source exports for the MDM / MI project.

Folder layout expected:
    Project_Folder/
        Code_1_Source_Consolidation.py
        Code_2_Final_MI_Master.py       (future module; uses the same Input folder)
        Input/                          (put the supplied ZIP/XLSX/CSV files here)
        Output/
            Consolidated/

This module only consolidates source files. It does not apply HES mapping,
SM-to-SM chain logic, latest-complaint selection, approval logic, or final MI
classification. Those belong to Code 2 after its rules are finalized.

Large CSV sources are streamed row-by-row. XLSX sources are read in read-only
mode so complete workbooks are not loaded into pandas DataFrames.
"""

from __future__ import annotations

import csv
import io
import os
import shutil
import sys
import tempfile
import zipfile
from contextlib import contextmanager
from dataclasses import dataclass, field
from datetime import date, datetime, time
from pathlib import Path
from typing import Iterator, Optional

try:
    from openpyxl import load_workbook
except ImportError as exc:  # pragma: no cover - run-time guidance
    raise SystemExit(
        "Missing dependency: openpyxl. Install it with: pip install openpyxl"
    ) from exc


# ---------------------------------------------------------------------------
# CONFIGURATION
# ---------------------------------------------------------------------------

PROJECT_DIR = Path(__file__).resolve().parent
INPUT_DIR = PROJECT_DIR / "Input"
OUTPUT_DIR = PROJECT_DIR / "Output" / "Consolidated"
TEMP_DIR = PROJECT_DIR / "Output" / "_Code1_Temp"

OUTPUT_FILES = {
    "MDM": "MDM_Master.csv",
    "BILLING": "Billing_Master.csv",
    "PD": "PD_Master.csv",
    "SAT": "SAT_Master.csv",
    "MI": "MI_Master.csv",
    "SM_TO_SM": "SM_to_SM_Master.csv",
    "COMPLAINTS": "Combined_Complaints.csv",
    "TD_PD": "TD_PD_Master.csv",
}

# The source exports inspected for this project have their actual table
# headers after report metadata rows. The detector below finds that row
# automatically, so a changed report timestamp does not affect processing.
HEADER_SCAN_LIMIT = 50

# Extra source-identification columns are added only to consolidated source
# masters. Original source columns are retained.
TAG_COLUMNS = {
    "MDM": "MDM Source Type",
    "MI": "Type",  # The only MI categories are Consumer, DTR and Feeder.
    "SM_TO_SM": "SM to SM Source Type",
    "COMPLAINTS": "Complaint Category",
}

CSV_ENCODING = "utf-8-sig"
CSV_OUTPUT_ENCODING = "utf-8-sig"


# ---------------------------------------------------------------------------
# SOURCE MODEL
# ---------------------------------------------------------------------------

@dataclass
class SourceFile:
    group: str
    tag_value: str
    extension: str
    display_name: str
    direct_path: Optional[Path] = None
    archive_path: Optional[Path] = None
    member_name: Optional[str] = None
    local_xlsx_path: Optional[Path] = None
    headers: list[str] = field(default_factory=list)
    header_row_number: Optional[int] = None  # One-based Excel row number.

    @property
    def is_xlsx(self) -> bool:
        return self.extension == ".xlsx"


# ---------------------------------------------------------------------------
# GENERAL HELPERS
# ---------------------------------------------------------------------------

def log(message: str) -> None:
    print(message, flush=True)


def safe_text(value) -> str:
    """Convert a cell value to stable CSV text without turning blanks into nan."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, (datetime, date, time)):
        return value.isoformat(sep=" ") if isinstance(value, datetime) else value.isoformat()
    return str(value)


def unique_headers(raw_headers) -> list[str]:
    """Trim header names and make blank/duplicate labels safe for CSV merging."""
    result: list[str] = []
    used: dict[str, int] = {}
    for index, raw in enumerate(raw_headers, start=1):
        name = safe_text(raw).strip()
        if not name:
            name = f"Unnamed_{index}"
        count = used.get(name, 0) + 1
        used[name] = count
        if count > 1:
            name = f"{name}_{count}"
        result.append(name)
    return result


def set_csv_field_limit() -> None:
    # Some source exports contain long remarks or text fields.
    try:
        csv.field_size_limit(2_147_483_647)
    except (OverflowError, AttributeError):  # pragma: no cover - platform-specific
        csv.field_size_limit(100_000_000)


def normalized_name(value: str) -> str:
    return " ".join(value.lower().replace("_", " ").replace("-", " ").split())


# ---------------------------------------------------------------------------
# FILE CLASSIFICATION
# ---------------------------------------------------------------------------

def classify_source(name_text: str) -> Optional[tuple[str, str]]:
    """Return (output group, source tag) from the ZIP/member/file name.

    The order is deliberate: TD-PD and complaint/SM-to-SM names are checked
    before generic PD/MI/master terms to avoid misclassification.
    """
    name = normalized_name(name_text)

    # TD-PD must be checked before PD Master.
    if "td pd" in name or "tdpd" in name:
        return "TD_PD", "TD-PD"

    if "complaint report" in name:
        if "consumer" in name:
            return "COMPLAINTS", "Consumer"
        if "dtr" in name:
            return "COMPLAINTS", "DTR"
        if "feeder" in name:
            return "COMPLAINTS", "Feeder"
        return "COMPLAINTS", "Other"

    # The SM-to-SM MI status report is part of the SM-to-SM source group.
    if "sm to sm" in name or "sm to sm".replace(" ", "") in name:
        if "dtr" in name:
            return "SM_TO_SM", "DTR"
        if "feeder" in name:
            return "SM_TO_SM", "Feeder"
        return "SM_TO_SM", "SM-to-SM MI"

    if "monthly billing data" in name or "billing data" in name:
        return "BILLING", ""

    if "sat meter master" in name or "sat master" in name:
        return "SAT", ""

    if "pd master" in name:
        return "PD", ""

    if "dtr information" in name:
        return "MDM", "DTR"

    if "feeder master information" in name:
        return "MDM", "Feeder"

    # Generic MDM Master Information export is the consumer MDM master.
    if "master information" in name:
        return "MDM", "Consumer"

    if "consumer consolidated mi" in name:
        return "MI", "Consumer"

    if "dtr mi status report" in name:
        return "MI", "DTR"

    if "feeder mi status report" in name:
        return "MI", "Feeder"

    return None


# ---------------------------------------------------------------------------
# INPUT DISCOVERY AND SAFE ZIP HANDLING
# ---------------------------------------------------------------------------

def discover_sources() -> list[SourceFile]:
    if not INPUT_DIR.exists():
        raise FileNotFoundError(
            f"Input folder not found: {INPUT_DIR}\n"
            "Create an Input folder beside this script and place the source files inside it."
        )

    found: list[SourceFile] = []
    input_files = sorted(p for p in INPUT_DIR.rglob("*") if p.is_file())

    for path in input_files:
        suffix = path.suffix.lower()

        if suffix == ".zip":
            try:
                with zipfile.ZipFile(path, "r") as archive:
                    for item in archive.infolist():
                        if item.is_dir():
                            continue
                        member_suffix = Path(item.filename).suffix.lower()
                        if member_suffix not in {".csv", ".xlsx"}:
                            continue
                        # Use both outer and inner names. Export archives often
                        # have numeric names while the member has the report name.
                        classified = classify_source(
                            f"{path.name} {item.filename}"
                        )
                        if not classified:
                            continue
                        group, tag = classified
                        found.append(
                            SourceFile(
                                group=group,
                                tag_value=tag,
                                extension=member_suffix,
                                display_name=f"{path.name}!{item.filename}",
                                archive_path=path,
                                member_name=item.filename,
                            )
                        )
            except zipfile.BadZipFile as exc:
                log(f"[WARNING] Skipping invalid ZIP: {path.name} ({exc})")

        elif suffix in {".csv", ".xlsx"}:
            # HES is a direct input for Code 2; it is not consolidated by Code 1.
            if suffix == ".xlsx" and "hes" in path.name.lower():
                continue
            classified = classify_source(str(path.relative_to(INPUT_DIR)))
            if not classified:
                continue
            group, tag = classified
            found.append(
                SourceFile(
                    group=group,
                    tag_value=tag,
                    extension=suffix,
                    display_name=str(path.relative_to(INPUT_DIR)),
                    direct_path=path,
                )
            )

    found.sort(key=lambda item: (item.group, item.display_name.lower()))
    return found


@contextmanager
def open_source_binary(source: SourceFile):
    """Open a CSV source as a binary stream, whether direct or inside a ZIP."""
    if source.direct_path is not None:
        with source.direct_path.open("rb") as stream:
            yield stream
    elif source.archive_path is not None and source.member_name is not None:
        with zipfile.ZipFile(source.archive_path, "r") as archive:
            with archive.open(source.member_name, "r") as stream:
                yield stream
    else:  # pragma: no cover - defensive validation
        raise RuntimeError(f"Source path not available: {source.display_name}")


def materialize_xlsx(source: SourceFile) -> Path:
    """Extract one XLSX member to temporary disk storage for openpyxl."""
    if source.direct_path is not None:
        return source.direct_path

    if source.local_xlsx_path is not None and source.local_xlsx_path.exists():
        return source.local_xlsx_path

    if source.archive_path is None or source.member_name is None:
        raise RuntimeError(f"XLSX path not available: {source.display_name}")

    suffix = Path(source.member_name).suffix or ".xlsx"
    fd, temp_name = tempfile.mkstemp(prefix="code1_", suffix=suffix, dir=TEMP_DIR)
    os.close(fd)
    temp_path = Path(temp_name)
    try:
        with zipfile.ZipFile(source.archive_path, "r") as archive:
            with archive.open(source.member_name, "r") as src, temp_path.open("wb") as dst:
                shutil.copyfileobj(src, dst, length=8 * 1024 * 1024)
    except Exception:
        temp_path.unlink(missing_ok=True)
        raise

    source.local_xlsx_path = temp_path
    return temp_path


# ---------------------------------------------------------------------------
# HEADER DISCOVERY
# ---------------------------------------------------------------------------

def read_csv_headers(source: SourceFile) -> list[str]:
    with open_source_binary(source) as raw:
        text = io.TextIOWrapper(raw, encoding=CSV_ENCODING, errors="replace", newline="")
        reader = csv.reader(text)
        try:
            raw_headers = next(reader)
        except StopIteration:
            return []
        # Detach the wrapper so the context manager remains responsible for raw.
        try:
            text.detach()
        except Exception:
            pass
    return unique_headers(raw_headers)


def detect_excel_header(source: SourceFile) -> tuple[int, list[str]]:
    """Find the table header row after title/report metadata rows."""
    xlsx_path = materialize_xlsx(source)
    workbook = load_workbook(
        filename=xlsx_path,
        read_only=True,
        data_only=True,
        keep_links=False,
    )
    try:
        if not workbook.worksheets:
            raise ValueError(f"No worksheets found in {source.display_name}")
        sheet = workbook.worksheets[0]

        best: Optional[tuple[int, int, list[str]]] = None
        for row_number, values in enumerate(
            sheet.iter_rows(min_row=1, max_row=HEADER_SCAN_LIMIT, values_only=True),
            start=1,
        ):
            text_values = [safe_text(value).strip() for value in values]
            nonempty = [value for value in text_values if value]
            unique_count = len(set(nonempty))
            # The inspected MDM/Billing/PD/SAT reports have metadata rows with
            # repeated labels, followed by a distinct table-header row.
            if len(nonempty) >= 6 and unique_count >= 6:
                candidate = (unique_count, len(nonempty), text_values)
                if best is None or candidate[:2] > best[:2]:
                    best = (candidate[0], candidate[1], [safe_text(v) for v in values])

        if best is None:
            raise ValueError(
                f"Could not detect a table header in the first {HEADER_SCAN_LIMIT} rows: "
                f"{source.display_name}"
            )

        # Choose the earliest row with the best distinct/nonempty score.
        # Re-scan the small header window so we can return its actual row number.
        target_score = best[:2]
        for row_number, values in enumerate(
            sheet.iter_rows(min_row=1, max_row=HEADER_SCAN_LIMIT, values_only=True),
            start=1,
        ):
            text_values = [safe_text(value).strip() for value in values]
            nonempty = [value for value in text_values if value]
            if (len(set(nonempty)), len(nonempty)) == target_score:
                return row_number, unique_headers(values)

        raise RuntimeError(f"Header row could not be resolved: {source.display_name}")
    finally:
        workbook.close()


def normalize_mi_headers(source: SourceFile) -> None:
    """Normalize SIM identifier headers across Consumer, DTR and Feeder MI exports.

    DTR/Feeder exports use labels such as 'Sim Id', while other MI exports
    may use 'SIM Number' or equivalent labels. A single canonical header keeps
    all source values in one MI_Master.csv column.
    """
    if source.group != "MI":
        return

    aliases = {
        "sim id", "sim identifier", "sim number", "sim no",
        "sim mobile number", "sim card number",
    }
    candidates = [
        i for i, header in enumerate(source.headers)
        if normalized_name(header) in aliases
    ]
    if not candidates:
        return

    # Prefer an already-canonical SIM Number column if a source happens to
    # contain more than one SIM-labelled field.
    preferred = next(
        (i for i in candidates if normalized_name(source.headers[i]) == "sim number"),
        candidates[0],
    )
    source.headers[preferred] = "SIM Number"

    # Keep any additional SIM-labelled fields distinct rather than silently
    # overwriting data in a duplicate CSV output column.
    extra_number = 2
    for i in candidates:
        if i == preferred:
            continue
        source.headers[i] = f"SIM Number (Additional {extra_number})"
        extra_number += 1


def prepare_source_headers(sources: list[SourceFile]) -> None:
    for source in sources:
        if source.extension == ".csv":
            source.headers = read_csv_headers(source)
            source.header_row_number = 1
        elif source.extension == ".xlsx":
            source.header_row_number, source.headers = detect_excel_header(source)
        else:  # pragma: no cover - discovery limits file extensions
            raise ValueError(f"Unsupported input type: {source.extension}")

        normalize_mi_headers(source)

        if not source.headers:
            log(f"[WARNING] Empty source skipped: {source.display_name}")


def build_output_headers(group: str, sources: list[SourceFile]) -> list[str]:
    tag_column = TAG_COLUMNS.get(group)
    union: list[str] = []
    seen: set[str] = set()

    if tag_column:
        union.append(tag_column)
        seen.add(tag_column)

    for source in sources:
        for column in source.headers:
            if column not in seen:
                union.append(column)
                seen.add(column)

    return union


# ---------------------------------------------------------------------------
# STREAMING SOURCE READERS
# ---------------------------------------------------------------------------

def iter_csv_rows(source: SourceFile) -> Iterator[list[str]]:
    with open_source_binary(source) as raw:
        text = io.TextIOWrapper(raw, encoding=CSV_ENCODING, errors="replace", newline="")
        reader = csv.reader(text)
        try:
            next(reader, None)  # Skip the source header row.
            for row in reader:
                if not row or not any(value.strip() for value in row if isinstance(value, str)):
                    continue
                if len(row) > len(source.headers):
                    # Only discard overflow cells when they are all empty.
                    overflow = row[len(source.headers):]
                    if any(str(value).strip() for value in overflow):
                        raise ValueError(
                            f"Row has {len(row)} cells but header has {len(source.headers)} "
                            f"in {source.display_name}; possible malformed CSV row {reader.line_num}"
                        )
                    row = row[:len(source.headers)]
                if len(row) < len(source.headers):
                    row.extend([""] * (len(source.headers) - len(row)))
                yield row
        finally:
            try:
                text.detach()
            except Exception:
                pass


def iter_excel_rows(source: SourceFile) -> Iterator[list[str]]:
    xlsx_path = materialize_xlsx(source)
    workbook = load_workbook(
        filename=xlsx_path,
        read_only=True,
        data_only=True,
        keep_links=False,
    )
    try:
        sheet = workbook.worksheets[0]
        assert source.header_row_number is not None
        for values in sheet.iter_rows(
            min_row=source.header_row_number + 1,
            values_only=True,
        ):
            row = [safe_text(value) for value in values[:len(source.headers)]]
            if not any(value.strip() for value in row):
                continue
            if len(row) < len(source.headers):
                row.extend([""] * (len(source.headers) - len(row)))
            yield row
    finally:
        workbook.close()


def iter_source_rows(source: SourceFile) -> Iterator[list[str]]:
    if source.extension == ".csv":
        yield from iter_csv_rows(source)
    else:
        yield from iter_excel_rows(source)


# ---------------------------------------------------------------------------
# MERGE ENGINE
# ---------------------------------------------------------------------------

def merge_group(group: str, sources: list[SourceFile]) -> tuple[str, int, int]:
    """Merge one category into a single UTF-8 CSV without holding rows in RAM."""
    sources = [source for source in sources if source.headers]
    if not sources:
        return OUTPUT_FILES[group], 0, 0

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    final_path = OUTPUT_DIR / OUTPUT_FILES[group]
    temp_path = final_path.with_suffix(final_path.suffix + ".tmp")

    output_headers = build_output_headers(group, sources)
    output_index = {name: index for index, name in enumerate(output_headers)}
    tag_column = TAG_COLUMNS.get(group)
    tag_index = output_index.get(tag_column) if tag_column else None

    total_rows = 0
    processed_sources = 0

    try:
        with temp_path.open("w", encoding=CSV_OUTPUT_ENCODING, newline="") as output_file:
            writer = csv.writer(output_file, quoting=csv.QUOTE_MINIMAL)
            writer.writerow(output_headers)

            for source in sources:
                log(f"  -> {source.display_name} | {len(source.headers)} columns")
                positions = [
                    (source_index, output_index[column])
                    for source_index, column in enumerate(source.headers)
                    if column in output_index
                ]
                source_rows = 0

                for source_row in iter_source_rows(source):
                    output_row = [""] * len(output_headers)
                    if tag_index is not None:
                        output_row[tag_index] = source.tag_value
                    for source_index, target_index in positions:
                        if source_index < len(source_row):
                            output_row[target_index] = source_row[source_index]
                    writer.writerow(output_row)
                    source_rows += 1

                total_rows += source_rows
                processed_sources += 1
                log(f"     rows written: {source_rows:,}")

        # Replace only after the entire category has been written successfully.
        temp_path.replace(final_path)
        return final_path.name, total_rows, processed_sources

    except Exception:
        temp_path.unlink(missing_ok=True)
        raise


# ---------------------------------------------------------------------------
# MAIN
# ---------------------------------------------------------------------------

def main() -> int:
    set_csv_field_limit()
    log("\n============================================================")
    log("CODE 1 - SOURCE DATA CONSOLIDATION")
    log("============================================================")
    log(f"Input : {INPUT_DIR}")
    log(f"Output: {OUTPUT_DIR}\n")

    INPUT_DIR.mkdir(parents=True, exist_ok=True)
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    TEMP_DIR.mkdir(parents=True, exist_ok=True)

    summary_rows: list[list[str]] = []
    errors: list[str] = []

    try:
        sources = discover_sources()
        if not sources:
            log("[ERROR] No recognized source files found in Input.")
            log("Place the supplied source ZIP files in the Input folder and run again.")
            return 1

        log(f"Recognized source files: {len(sources)}")
        groups: dict[str, list[SourceFile]] = {}
        for source in sources:
            groups.setdefault(source.group, []).append(source)

        # Identify table headers before writing any outputs. This also creates
        # temporary XLSX copies from ZIP files, without modifying the originals.
        log("\n[1/2] Reading source headers...")
        for group, group_sources in groups.items():
            for source in group_sources:
                try:
                    prepare_source_headers([source])
                except Exception as exc:
                    errors.append(f"HEADER ERROR | {source.display_name} | {exc}")
                    log(f"[ERROR] Header read failed: {source.display_name} | {exc}")
                    raise
            valid = [source for source in group_sources if source.headers]
            log(f"  {group}: {len(valid)} source file(s)")

        log("\n[2/2] Consolidating source groups...")
        for group in OUTPUT_FILES:
            group_sources = groups.get(group, [])
            if not group_sources:
                log(f"[SKIP] {group}: no matching inputs found")
                continue
            try:
                output_name, rows, file_count = merge_group(group, group_sources)
                summary_rows.append([group, output_name, str(file_count), str(rows), "SUCCESS"])
                log(f"[DONE] {output_name}: {rows:,} rows from {file_count} file(s)\n")
            except Exception as exc:
                message = f"MERGE ERROR | {group} | {exc}"
                errors.append(message)
                summary_rows.append([group, OUTPUT_FILES[group], "", "", "FAILED"])
                log(f"[ERROR] {message}\n")

        summary_path = OUTPUT_DIR / "Consolidation_Summary.csv"
        with summary_path.open("w", encoding=CSV_OUTPUT_ENCODING, newline="") as file:
            writer = csv.writer(file)
            writer.writerow(["Source Group", "Output File", "Source Files", "Rows Written", "Status"])
            writer.writerows(summary_rows)

        if errors:
            log("\nConsolidation completed with errors. See the error list below:")
            for error in errors:
                log(f" - {error}")
            log(f"Summary: {summary_path}")
            return 2

        log("\n============================================================")
        log("ALL AVAILABLE SOURCE GROUPS CONSOLIDATED SUCCESSFULLY")
        log(f"Summary: {summary_path}")
        log("HES workbook was left untouched for Code 2.")
        log("============================================================\n")
        return 0

    finally:
        # Temporary extracted XLSX files are safe to remove after Code 1 ends.
        shutil.rmtree(TEMP_DIR, ignore_errors=True)


if __name__ == "__main__":
    raise SystemExit(main())
