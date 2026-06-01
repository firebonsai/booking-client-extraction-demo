# Booking Client Data Extraction Demo

Portfolio demo untuk pekerjaan seperti: **extract client data from a booking system and put it into an Excel worksheet**.

Demo ini menunjukkan kemampuan Python untuk mengambil data booking mentah, membersihkan contact data, validasi email/phone, dedupe client, lalu menghasilkan Excel workbook rapi.

## Use case

Client punya export dari booking system dan hanya butuh kolom:

- Client Name
- Contact Number
- Email

Masalah umum:

- data berasal dari JSON/CSV export;
- phone number format berbeda-beda;
- email invalid;
- client booking lebih dari sekali;
- perlu Excel final yang bersih dan mudah dicek.

## Architecture

```text
data/raw/bookings_export.json or .csv
  -> src/extract_clients.py
  -> validation + normalization + deduplication
  -> reports/client_contacts_clean.xlsx
  -> reports/validation_issues.csv
```

## Stack

- Python
- Pandas
- OpenPyXL
- Pytest

## Quickstart

```bash
cd ~/booking-client-extraction-demo
uv sync
uv run python src/extract_clients.py --input data/raw/bookings_export.json
uv run pytest -q
```

## Output

Generated workbook:

`reports/client_contacts_clean.xlsx`

Sheets:

1. `Clean Client Contacts` — final client list.
2. `Validation Issues` — rows that need manual review.
3. `Summary` — output counts and extracted columns.

## What this demonstrates to a client

- I can handle booking-system exports.
- I can extract only the required client fields.
- I can clean phone/email/name formatting.
- I can remove duplicates safely.
- I can provide a validation report instead of silently dropping bad data.
- I can deliver a polished Excel workbook.

## Client-facing note

This demo uses synthetic data. For a real project, I would ask the client to provide an export file from their booking system, then map the exact columns and return a clean Excel file.
