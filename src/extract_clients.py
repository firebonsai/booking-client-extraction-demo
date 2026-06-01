from __future__ import annotations

import argparse
import json
import re
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
RAW_JSON = ROOT / "data" / "raw" / "bookings_export.json"
RAW_CSV = ROOT / "data" / "raw" / "bookings_export.csv"
OUTPUT_XLSX = ROOT / "reports" / "client_contacts_clean.xlsx"
VALIDATION_CSV = ROOT / "reports" / "validation_issues.csv"

EMAIL_RE = re.compile(r"^[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}$", re.I)
PHONE_DIGITS_RE = re.compile(r"\D+")


def normalize_name(value: str) -> str:
    return " ".join(str(value or "").strip().title().split())


def normalize_email(value: str) -> str:
    return str(value or "").strip().lower()


def normalize_phone(value: str) -> str:
    raw = str(value or "").strip()
    digits = PHONE_DIGITS_RE.sub("", raw)
    if not digits or len(digits) < 10:
        return ""
    if len(digits) == 10:
        return f"+1{digits}"
    if len(digits) == 11 and digits.startswith("1"):
        return f"+{digits}"
    return f"+{digits}"


def load_booking_export(path: Path) -> pd.DataFrame:
    if path.suffix.lower() == ".json":
        records = json.loads(path.read_text())
        rows = []
        for item in records:
            rows.append({
                "booking_id": item.get("booking_id", ""),
                "client_name": item.get("client", {}).get("full_name", ""),
                "contact_number": item.get("client", {}).get("phone", ""),
                "email": item.get("client", {}).get("email", ""),
                "booking_date": item.get("booking", {}).get("date", ""),
                "service": item.get("booking", {}).get("service", ""),
                "status": item.get("booking", {}).get("status", ""),
            })
        return pd.DataFrame(rows)
    if path.suffix.lower() == ".csv":
        return pd.read_csv(path)
    raise ValueError(f"Unsupported file type: {path.suffix}")


def extract_clean_clients(bookings: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    required = {"client_name", "contact_number", "email"}
    missing = required - set(bookings.columns)
    if missing:
        raise ValueError(f"Missing required columns: {sorted(missing)}")

    df = bookings.copy()
    df["client_name"] = df["client_name"].map(normalize_name)
    df["email"] = df["email"].map(normalize_email)
    df["contact_number"] = df["contact_number"].map(normalize_phone)
    df["booking_date"] = pd.to_datetime(df.get("booking_date", ""), errors="coerce")

    issues = []
    for idx, row in df.iterrows():
        row_issues = []
        if not row["client_name"]:
            row_issues.append("missing_name")
        if not row["contact_number"]:
            row_issues.append("missing_or_invalid_phone")
        if not EMAIL_RE.match(row["email"]):
            row_issues.append("invalid_email")
        if row_issues:
            issues.append({
                "source_row": int(idx) + 2,
                "booking_id": row.get("booking_id", ""),
                "client_name": row.get("client_name", ""),
                "contact_number": row.get("contact_number", ""),
                "email": row.get("email", ""),
                "issues": ", ".join(row_issues),
            })

    valid = df[df["client_name"].ne("") & df["contact_number"].ne("") & df["email"].map(lambda x: bool(EMAIL_RE.match(x)))].copy()
    valid["dedupe_key"] = valid["email"].str.lower().fillna("")
    valid = valid.sort_values(["dedupe_key", "booking_date"], na_position="last")
    latest = valid.groupby("dedupe_key", as_index=False).tail(1)

    booking_counts = valid.groupby("dedupe_key", as_index=False).agg(
        total_bookings=("booking_id", "nunique"),
        first_booking_date=("booking_date", "min"),
        last_booking_date=("booking_date", "max"),
    )
    clients = latest.merge(booking_counts, on="dedupe_key", how="left")
    clients = clients[["client_name", "contact_number", "email", "total_bookings", "first_booking_date", "last_booking_date"]]
    clients = clients.rename(columns={
        "client_name": "Client Name",
        "contact_number": "Contact Number",
        "email": "Email",
        "total_bookings": "Total Bookings",
        "first_booking_date": "First Booking Date",
        "last_booking_date": "Last Booking Date",
    }).sort_values("Client Name")
    for col in ["First Booking Date", "Last Booking Date"]:
        clients[col] = pd.to_datetime(clients[col]).dt.date.astype(str)
    return clients.reset_index(drop=True), pd.DataFrame(issues)


def write_excel(clients: pd.DataFrame, issues: pd.DataFrame, output_path: Path = OUTPUT_XLSX) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        clients.to_excel(writer, sheet_name="Clean Client Contacts", index=False)
        issues.to_excel(writer, sheet_name="Validation Issues", index=False)
        summary = pd.DataFrame([{
            "clean_unique_clients": len(clients),
            "validation_issues": len(issues),
            "columns_extracted": "Client Name, Contact Number, Email",
        }])
        summary.to_excel(writer, sheet_name="Summary", index=False)
    wb = load_workbook(output_path)
    for ws in wb.worksheets:
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="2F5597")
        ws.freeze_panes = "A2"
        for col_idx, column_cells in enumerate(ws.columns, start=1):
            width = max(len(str(c.value or "")) for c in column_cells[:50]) + 2
            ws.column_dimensions[get_column_letter(col_idx)].width = min(max(width, 12), 35)
    wb.save(output_path)


def run(input_path: Path = RAW_JSON, output_path: Path = OUTPUT_XLSX) -> tuple[pd.DataFrame, pd.DataFrame]:
    bookings = load_booking_export(input_path)
    clients, issues = extract_clean_clients(bookings)
    write_excel(clients, issues, output_path)
    VALIDATION_CSV.parent.mkdir(parents=True, exist_ok=True)
    issues.to_csv(VALIDATION_CSV, index=False)
    return clients, issues


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Extract clean client contact list from booking-system export")
    parser.add_argument("--input", type=Path, default=RAW_JSON, help="Booking export file: .json or .csv")
    parser.add_argument("--output", type=Path, default=OUTPUT_XLSX, help="Output Excel workbook")
    args = parser.parse_args()
    clients, issues = run(args.input, args.output)
    print(f"Extracted clean unique clients: {len(clients)}")
    print(f"Validation issues found: {len(issues)}")
    print(f"Excel output: {args.output}")
    print(f"Validation CSV: {VALIDATION_CSV}")
