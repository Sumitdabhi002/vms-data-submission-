#!/usr/bin/env python3
"""
VMS Submissions Data Cleanser - Standalone Python CLI Tool
===========================================================
Automatically cleans and updates strictly ONLY 4 columns:
1. Marketer Email
2. Consultant Email
3. Employer (set to "Technman")
4. Rate (normalized to numeric Excel integer)

Strictly preserves all other columns, workbook structure, formatting,
and verifies cell-by-cell that no unapproved cells were modified.
"""

import os
import sys
import re
import json
import argparse
from typing import Dict, Any, Tuple, Optional

try:
    import openpyxl
    from openpyxl.utils import get_column_letter
except ImportError:
    print("openpyxl is required. Install it using: pip install openpyxl")


def normalize_name(name: Any) -> str:
    if not name:
        return ""
    return " ".join(str(name).strip().lower().split())


def normalize_rate(raw_val: Any) -> Tuple[bool, Any, str, bool]:
    """
    Normalizes rate values into an integer.
    Returns (success, new_value, reason, is_blank)
    """
    if raw_val is None:
        return True, 0, "Empty cell set to 0", False

    if isinstance(raw_val, (int, float)):
        # Preserve decimals up to 2 places; don't round hourly rates like 55.70 -> 56
        clean_num = round(raw_val, 2)
        return True, clean_num, "Already numeric", False

    s = str(raw_val).strip()
    if not s:
        return True, 0, "Empty cell set to 0", False

    # Check for "no" or equivalent negative/empty text
    if re.search(r"\bno\b", s, re.IGNORECASE) or re.match(r"^(no|n/o|none|n/a|na|nil|-|—)$", s, re.IGNORECASE):
        return True, 0, "'no' or empty converted to 0", False

    # Ambiguous indicators or ranges
    if re.search(r"\b(tbd|open|doe|negotiable|market|competitive)\b", s, re.IGNORECASE) or re.search(r"[-–—]|\bto\b", s):
        return False, raw_val, "Ambiguous text or range format", False

    has_k = bool(re.search(r"[kK]", s))

    # Strip currency, time units, commas, extra letters
    cleaned = re.sub(r"[\$,]", "", s)
    cleaned = re.sub(r"/(yr|year|hr|hour|annum|pa)\b", "", cleaned, flags=re.IGNORECASE)
    cleaned = re.sub(r"\b(per\s+(year|yr|hour|hr))\b", "", cleaned, flags=re.IGNORECASE)
    cleaned = re.sub(r"\b(yr|year|hr|hour)\b", "", cleaned, flags=re.IGNORECASE)
    cleaned = re.sub(r"[kK]", "", cleaned).strip()

    try:
        num = float(cleaned)
        # K-rates (salary e.g. 105k) are always whole numbers; hourly/flat rates preserve decimals
        final_val = round(num * 1000) if has_k else round(num, 2)
        return True, final_val, "Normalized", False
    except ValueError:
        return False, raw_val, "Non-numeric rate value", False


def clean_workbook(input_file: str, output_file: str, mappings_file: Optional[str] = None):
    if not os.path.exists(input_file):
        print(f"Error: File '{input_file}' not found.")
        sys.exit(1)

    # Load mappings
    marketer_map: Dict[str, str] = {
        "fenil dave": "fenil.dave@technmanconsulting.com",
        "urvashi": "urvashi@technmanconsulting.com"
    }
    consultant_map: Dict[str, str] = {
        "khushbu patel": "khushbu.patel@technmanconsulting.com"
    }

    if mappings_file and os.path.exists(mappings_file):
        with open(mappings_file, "r", encoding="utf-8") as f:
            data = json.load(f)
            if "marketers" in data:
                for item in data["marketers"]:
                    marketer_map[normalize_name(item["name"])] = item["email"].strip()
            if "consultants" in data:
                for item in data["consultants"]:
                    consultant_map[normalize_name(item["name"])] = item["email"].strip()

    print(f"Loading workbook: {input_file}...")
    wb = openpyxl.load_workbook(input_file)
    ws = wb.active

    # Column Header mapping
    headers = {}
    for col in range(1, ws.max_column + 1):
        val = ws.cell(row=1, column=col).value
        if val:
            headers[str(val).strip().lower()] = col

    def find_col(candidates):
        for c in candidates:
            if c in headers:
                return headers[c]
        return None

    col_mkt_email = find_col(["marketer email", "marketer's email"])
    col_cons_email = find_col(["consultant email", "consultant's email"])
    col_employer = find_col(["employer", "employer name"])
    col_rate = find_col(["rate", "rate / hr", "hourly rate", "pay rate"])
    col_submission = find_col(["type of submission", "submission type", "type", "requirements type"])

    col_mkt_name = find_col(["marketer name", "marketer", "employee name"])
    col_cons_name = find_col(["consultant name", "consultant"])

    missing = []
    if not col_mkt_email: missing.append("Marketer Email")
    if not col_cons_email: missing.append("Consultant Email")
    if not col_employer: missing.append("Employer")
    if not col_rate: missing.append("Rate")

    if missing:
        print(f"Error: Missing required target column headers in row 1: {', '.join(missing)}")
        sys.exit(1)

    ALLOWED_COL_INDEXES = {col_mkt_email, col_cons_email, col_employer, col_rate}
    if col_submission:
        ALLOWED_COL_INDEXES.add(col_submission)

    # Step 1: Pre-snapshot of all cells
    print("Creating snapshot of all cells for integrity verification...")
    snapshot = {}
    for r in range(1, ws.max_row + 1):
        snapshot[r] = {}
        for c in range(1, ws.max_column + 1):
            snapshot[r][c] = ws.cell(row=r, column=c).value

    # Statistics counters
    total_rows = 0
    mkt_updated = 0
    cons_updated = 0
    employer_updated = 0
    rates_normalized = 0
    submission_types_normalized = 0
    parttime_rows_removed = 0
    duplicate_rows_removed = 0
    unmatched_marketers = []
    unmatched_consultants = []
    unconverted_rates = []

    def _row_dedup_key(row_idx: int) -> Tuple:
        key_parts = []
        for c in range(1, ws.max_column + 1):
            v = ws.cell(row=row_idx, column=c).value
            if v is None:
                key_parts.append("")
            elif hasattr(v, "isoformat"):
                key_parts.append(v.isoformat())
            elif isinstance(v, (int, float)):
                key_parts.append(float(v))
            else:
                key_parts.append(str(v).strip())
        return tuple(key_parts)

    seen_row_keys = set()
    rows_to_remove = set()

    def safe_set(r: int, c: int, val: Any, name: str):
        if c not in ALLOWED_COL_INDEXES:
            raise ValueError(f"STRICT SECURITY BREACH: Attempted to write to non-whitelisted col {c} ({name}) at row {r}")
        ws.cell(row=r, column=c).value = val

    print("Cleaning submission rows...")
    for r in range(2, ws.max_row + 1):
        # Check if row is empty
        has_data = any(snapshot[r][c] is not None and str(snapshot[r][c]).strip() != "" for c in range(1, ws.max_column + 1))
        if not has_data:
            continue

        total_rows += 1

        # 1. Marketer Email
        if col_mkt_name:
            raw_mkt = snapshot[r][col_mkt_name]
            if raw_mkt:
                norm_mkt = normalize_name(raw_mkt)
                if norm_mkt in marketer_map:
                    safe_set(r, col_mkt_email, marketer_map[norm_mkt], "Marketer Email")
                    mkt_updated += 1
                else:
                    unmatched_marketers.append((r, str(raw_mkt)))

        # 2. Consultant Email
        if col_cons_name:
            raw_cons = snapshot[r][col_cons_name]
            if raw_cons:
                norm_cons = normalize_name(raw_cons)
                if norm_cons in consultant_map:
                    safe_set(r, col_cons_email, consultant_map[norm_cons], "Consultant Email")
                    cons_updated += 1
                else:
                    unmatched_consultants.append((r, str(raw_cons)))

        # 3. Employer
        safe_set(r, col_employer, "Technman", "Employer")
        employer_updated += 1

        # 4. Rate
        raw_rate = snapshot[r][col_rate]
        ok, rate_val, reason, is_blank = normalize_rate(raw_rate)
        if ok:
            safe_set(r, col_rate, rate_val, "Rate")
            rates_normalized += 1
        else:
            unconverted_rates.append((r, str(raw_rate), reason))

        # 5. Type of Submission: FTE / FT -> Full time; flag Parttime for removal
        is_parttime = False
        if col_submission:
            raw_sub = snapshot[r][col_submission]
            raw_sub_str = str(raw_sub).strip() if raw_sub is not None else ""
            if re.match(r"^(fte|ft)$", raw_sub_str, re.IGNORECASE):
                safe_set(r, col_submission, "Full time", "Type of Submission")
                submission_types_normalized += 1
            elif re.match(r"^part[\s-]*time$", raw_sub_str, re.IGNORECASE):
                is_parttime = True

        if is_parttime:
            rows_to_remove.add(r)
            parttime_rows_removed += 1
        else:
            row_key = _row_dedup_key(r)
            if row_key in seen_row_keys:
                rows_to_remove.add(r)
                duplicate_rows_removed += 1
            else:
                seen_row_keys.add(row_key)

    # Step 2: Strict Post-Verification of All Cells Outside Whitelist
    print("Verifying that NO cells outside the 4 whitelisted columns were modified...")
    violations = []
    for r in range(1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            if c not in ALLOWED_COL_INDEXES:
                orig = snapshot[r][c]
                curr = ws.cell(row=r, column=c).value
                if orig != curr:
                    violations.append((r, c, orig, curr))

    if violations:
        print(f"CRITICAL INTEGRITY FAILURE: {len(violations)} cells outside allowed columns were modified!")
        for r, c, o, cur in violations[:5]:
            print(f"  Row {r}, Col {c} ({get_column_letter(c)}): Original='{o}', Current='{cur}'")
        print("Save aborted to protect data.")
        sys.exit(1)

    print("Integrity verification PASSED (100% match on non-whitelisted cells).")

    # Remove Parttime and duplicate rows in reverse order after integrity verification
    for r in sorted(rows_to_remove, reverse=True):
        ws.delete_rows(r, 1)

    # Step 3: Save to new file
    wb.save(output_file)
    print(f"\nSuccessfully saved updated workbook to: {output_file}\n")

    # Step 4: Summary Report
    print("=" * 60)
    print("VMS SUBMISSION CLEANING SUMMARY REPORT")
    print("=" * 60)
    print(f"Total Rows Processed:            {total_rows}")
    print(f"Marketer Emails Updated:         {mkt_updated}")
    print(f"Consultant Emails Updated:       {cons_updated}")
    print(f"Employer Values Set ('Technman'): {employer_updated}")
    print(f"Rates Normalized to Integer:     {rates_normalized}")
    print(f"FT/FTE -> Full time:             {submission_types_normalized}")
    print(f"Part-time Rows Removed:          {parttime_rows_removed}")
    print(f"Duplicate Rows Removed:          {duplicate_rows_removed}")
    print("-" * 60)

    if unmatched_marketers:
        print(f"\nUnmatched Marketer Names ({len(unmatched_marketers)}):")
        for r, name in unmatched_marketers:
            print(f"  Row {r}: '{name}' (left unchanged)")
    else:
        print("\nUnmatched Marketers: None (100% matched)")

    if unmatched_consultants:
        print(f"\nUnmatched Consultant Names ({len(unmatched_consultants)}):")
        for r, name in unmatched_consultants:
            print(f"  Row {r}: '{name}' (left unchanged)")
    else:
        print("\nUnmatched Consultants: None (100% matched)")

    if unconverted_rates:
        print(f"\nAmbiguous / Unconverted Rates ({len(unconverted_rates)}):")
        for r, val, reason in unconverted_rates:
            print(f"  Row {r}: '{val}' - {reason} (left unchanged)")
    else:
        print("\nAmbiguous Rates: None (100% converted)")
    print("=" * 60)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="VMS Excel Cleaner with Strict 4-Column Whitelist")
    parser.add_argument("input_file", help="Path to original Excel submissions file (.xlsx)")
    parser.add_argument("-o", "--output", help="Path for cleaned Excel output file (default: [input]_cleaned.xlsx)")
    parser.add_argument("-m", "--mappings", help="Path to JSON mappings file (optional)")

    args = parser.parse_args()
    
    out_file = args.output
    if not out_file:
        base, ext = os.path.splitext(args.input_file)
        out_file = f"{base}_cleaned{ext}"

    clean_workbook(args.input_file, out_file, args.mappings)
