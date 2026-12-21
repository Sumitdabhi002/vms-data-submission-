"""
test_fastapi_server.py - Automated Unit & Integration Tests for FastAPI Backend
================================================================================
Tests rate normalization, mapping lookup, workbook cleaning, and integrity checks.
"""

import io
import openpyxl
from cleaner_engine import normalize_rate, normalize_name, process_vms_workbook


def test_rate_normalization():
    test_cases = [
        ("$105k/yr", 105000),
        ("105k/yr", 105000),
        ("$105K/year", 105000),
        ("105 K", 105000),
        ("$105,000/year", 105000),
        (105000, 105000),
        ("105000", 105000),
        ("$55", 55),
        ("55/hr", 55),
        (55, 55),
        (None, 0),
        ("", 0),
        ("no", 0),
        ("No", 0),
        ("NO", 0),
        ("  no  ", 0),
    ]

    for val, expected in test_cases:
        ok, res, reason, is_blank = normalize_rate(val)
        assert ok and res == expected, f"Failed normalization for '{val}': got {res}, expected {expected}"

    # Ambiguous
    for amb in ["TBD", "Open", "50-60", "Negotiable"]:
        ok, res, reason, is_blank = normalize_rate(amb)
        assert not ok, f"Ambiguous rate '{amb}' should fail normalization but got {res}"

    print("[PASS] Rate Normalization Tests")


def test_process_vms_workbook_success():
    # Build sample workbook in memory
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Submissions"

    headers = [
        "Serial Number", "Employee Name", "Team Leader", "Submission Date",
        "Consultant Name", "Consultant Email", "Marketer Name", "Marketer Email",
        "Employer", "Rate", "Technology", "Location"
    ]
    ws.append(headers)

    # Row 2: Complete match
    ws.append([
        1, "John Doe", "Leader A", "09/18/2026",
        "Khushbu Patel", "old.khushbu@email.com", "Fenil Dave", "old.fenil@email.com",
        "Old Corp", "$105k/yr", "Java", "New York"
    ])

    # Row 3: Hourly rate & Urvashi marketer
    ws.append([
        2, "Jane Smith", "Leader B", "09/19/2026",
        "Unknown Consultant", "cons@test.com", "Urvashi", "old.urvashi@email.com",
        "Old Corp", "55/hr", "Python", "California"
    ])

    # Row 4: Ambiguous rate
    ws.append([
        3, "Bob Martin", "Leader C", "09/20/2026",
        "Khushbu Patel", "cons2@test.com", "Fenil Dave", "fenil@old.com",
        "Old Corp", "TBD", "React", "Texas"
    ])

    # Row 5: Empty rate cell -> should become 0
    ws.append([
        4, "Alice Brown", "Leader D", "09/21/2026",
        "Khushbu Patel", "cons3@test.com", "Fenil Dave", "fenil@old.com",
        "Old Corp", None, "Angular", "Florida"
    ])

    # Row 6: "no" rate string -> should become 0
    ws.append([
        5, "Charlie Green", "Leader E", "09/22/2026",
        "Khushbu Patel", "cons4@test.com", "Urvashi", "urvashi@old.com",
        "Old Corp", "no", "DevOps", "Washington"
    ])

    in_io = io.BytesIO()
    wb.save(in_io)
    in_bytes = in_io.getvalue()

    marketer_map = {
        "Fenil Dave": "fenil.dave@technmanconsulting.com",
        "Urvashi": "urvashi@technmanconsulting.com"
    }
    consultant_map = {
        "Khushbu Patel": "khushbu.patel@technmanconsulting.com"
    }

    out_bytes, audit = process_vms_workbook(in_bytes, marketer_map, consultant_map)

    # Verify audit
    assert audit["total_rows"] == 5
    assert audit["marketer_emails_updated"] == 5
    assert audit["consultant_emails_updated"] == 4
    assert audit["employer_updated"] == 5
    assert audit["rates_normalized"] == 4  # rows 2, 3, 5, 6
    assert len(audit["unmatched_consultants"]) == 1
    assert len(audit["unconverted_rates"]) == 1  # row 4 (TBD)
    assert audit["verification_passed"] is True

    # Read back generated workbook
    out_wb = openpyxl.load_workbook(io.BytesIO(out_bytes))
    out_ws = out_wb.active

    # Row 2 verifications:
    assert out_ws.cell(row=2, column=10).value == 105000
    assert isinstance(out_ws.cell(row=2, column=10).value, int)

    # Row 3 rate: 55 integer
    assert out_ws.cell(row=3, column=10).value == 55
    assert isinstance(out_ws.cell(row=3, column=10).value, int)

    # Row 4 ambiguous rate unchanged:
    assert out_ws.cell(row=4, column=10).value == "TBD"

    # Row 5 empty cell converted to 0
    assert out_ws.cell(row=5, column=10).value == 0
    assert isinstance(out_ws.cell(row=5, column=10).value, int)

    # Row 6 "no" converted to 0
    assert out_ws.cell(row=6, column=10).value == 0
    assert isinstance(out_ws.cell(row=6, column=10).value, int)

    print("[PASS] Full Workbook Processing & Strict Whitelist Verification Tests")


def test_submission_type_and_dedup():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Submissions"

    headers = [
        "Serial Number", "Submission Date",
        "Consultant Name", "Consultant Email", "Marketer Name", "Marketer Email",
        "Employer", "Rate", "Type of Submission"
    ]
    ws.append(headers)

    # Row 2: FT -> Full time
    ws.append([1, "12/14/2026", "Khushbu Patel", "old@x.com", "Fenil Dave", "old@m.com", "Old", "110", "FT"])
    # Row 3: FTE -> Full time
    ws.append([2, "12/14/2026", "Khushbu Patel", "old@x.com", "Fenil Dave", "old@m.com", "Old", "120", "FTE"])
    # Row 4: Parttime -> removed
    ws.append([3, "12/16/2026", "Khushbu Patel", "old@x.com", "Fenil Dave", "old@m.com", "Old", "150", "Parttime"])
    # Row 5: Part time -> removed
    ws.append([4, "12/16/2026", "Khushbu Patel", "old@x.com", "Fenil Dave", "old@m.com", "Old", "90", "Part time"])
    # Row 6: W2 row
    ws.append([5, "11/30/2026", "Khushbu Patel", "old@x.com", "Fenil Dave", "old@m.com", "Old", "58", "W2"])
    # Row 7: Exact duplicate of Row 6 -> removed
    ws.append([5, "11/30/2026", "Khushbu Patel", "different@x.com", "Fenil Dave", "different@m.com", "Other", "$58", "W2"])

    in_io = io.BytesIO()
    wb.save(in_io)

    marketer_map = {"Fenil Dave": "fenil.dave@technmanconsulting.com"}
    consultant_map = {"Khushbu Patel": "khushbu.patel@technmanconsulting.com"}

    out_bytes, audit = process_vms_workbook(in_io.getvalue(), marketer_map, consultant_map)

    assert audit["verification_passed"] is True
    assert audit["submission_types_normalized"] == 2
    assert audit["parttime_rows_removed"] == 2
    assert audit["duplicate_rows_removed"] == 1

    out_wb = openpyxl.load_workbook(io.BytesIO(out_bytes))
    out_ws = out_wb.active

    # Header + 3 surviving rows (Row 2 FT, Row 3 FTE, Row 6 W2) = 4 rows total
    assert out_ws.max_row == 4, f"Expected 4 rows, got {out_ws.max_row}"
    assert out_ws.cell(row=2, column=9).value == "Full time"
    assert out_ws.cell(row=3, column=9).value == "Full time"
    assert out_ws.cell(row=4, column=9).value == "W2"

    print("[PASS] FT -> Full time, Parttime Removal, and Duplicate Row Removal Tests")


if __name__ == "__main__":
    test_rate_normalization()
    test_process_vms_workbook_success()
    test_submission_type_and_dedup()
    print("\nALL BACKEND TESTS PASSED SUCCESSFULLY!")
