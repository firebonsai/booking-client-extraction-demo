import pandas as pd

from src.extract_clients import extract_clean_clients, normalize_email, normalize_name, normalize_phone


def test_normalizers():
    assert normalize_name("  jane   DOE ") == "Jane Doe"
    assert normalize_email(" JANE@Example.COM ") == "jane@example.com"
    assert normalize_phone("(555) 123-4567") == "+15551234567"


def test_extract_clean_clients_dedupes_and_flags_invalid_rows():
    df = pd.DataFrame([
        {"booking_id":"1","client_name":"Jane Doe","contact_number":"555-123-4567","email":"JANE@example.com","booking_date":"2026-01-01"},
        {"booking_id":"2","client_name":"Jane Doe","contact_number":"555-123-4567","email":"jane@example.com","booking_date":"2026-02-01"},
        {"booking_id":"3","client_name":"Bad Email","contact_number":"555-222-1111","email":"bad-email","booking_date":"2026-01-03"},
        {"booking_id":"4","client_name":"No Phone","contact_number":"N/A","email":"phone@example.com","booking_date":"2026-01-04"},
    ])
    clients, issues = extract_clean_clients(df)
    assert len(clients) == 1
    assert clients.iloc[0]["Email"] == "jane@example.com"
    assert int(clients.iloc[0]["Total Bookings"]) == 2
    assert len(issues) == 2
    assert set(issues["issues"]) == {"invalid_email", "missing_or_invalid_phone"}
