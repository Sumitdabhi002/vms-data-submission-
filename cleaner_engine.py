"""
cleaner_engine.py - Core VMS Excel Cleaner Engine
===================================================
Enforces strict 5-column write whitelist and cell-by-cell integrity verification.
Allowed columns: Marketer Email, Consultant Email, Employer, Rate, Type of Submission.
"""

import io
import re
from datetime import datetime, timedelta
from typing import Dict, Any, Tuple, Optional, List
import openpyxl
from openpyxl.utils import get_column_letter


def normalize_name(name: Any) -> str:
    """Normalizes names by lowercasing and trimming extra internal and external whitespace."""
    if name is None:
        return ""
    return " ".join(str(name).strip().lower().split())


def get_week_window() -> Tuple[datetime, datetime]:
    """
    Returns (last_friday, this_thursday) for the current submission week.
    The week always runs Friday -> Thursday.
    """
    today = datetime.today().replace(hour=0, minute=0, second=0, microsecond=0)
    # weekday(): Monday=0 ... Friday=4 ... Sunday=6
    days_since_friday = (today.weekday() - 4) % 7
    last_friday = today - timedelta(days=days_since_friday)
    this_thursday = last_friday + timedelta(days=6)
    return last_friday, this_thursday


def validate_submission_dates(
    ws,
    snapshot: Dict[int, Dict[int, Any]],
    headers: Dict[str, int],
    max_row: int,
    excluded_rows: Optional[set] = None
) -> Tuple[List[Dict], str, str]:
    """
    Read-only date check. Finds the 'Submission Date' column and validates:
    1. Format must be MM/DD/YYYY (or an actual datetime object from Excel).
    2. Date must fall within the current Friday–Thursday week window.
    Returns: (warnings_list, week_start_str, week_end_str)
    """
    DATE_COL_NAMES = ["submission date", "date", "sub date", "submitted date"]
    col_date = None
    for name in DATE_COL_NAMES:
        if name in headers:
            col_date = headers[name]
            break

    last_friday, this_thursday = get_week_window()
    week_start_str = last_friday.strftime("%m/%d/%Y")
    week_end_str   = this_thursday.strftime("%m/%d/%Y")

    if col_date is None:
        return [], week_start_str, week_end_str

    warnings = []
    for r in range(2, max_row + 1):
        if excluded_rows and r in excluded_rows:
            continue
        raw = snapshot[r].get(col_date)
        if raw is None or str(raw).strip() == "":
            continue

        parsed = None
        issue  = None

        if isinstance(raw, datetime):
            parsed = raw.replace(hour=0, minute=0, second=0, microsecond=0)
        else:
            s = str(raw).strip()
            # Accept MM/DD/YYYY only
            m = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{4})$", s)
            if m:
                try:
                    parsed = datetime(int(m.group(3)), int(m.group(1)), int(m.group(2)))
                except ValueError:
                    issue = "Invalid date value (e.g. month 13 or day 32)"
            else:
                issue = f"Wrong format — expected MM/DD/YYYY, got '{s}'"

        if issue is None and parsed is not None:
            if not (last_friday <= parsed <= this_thursday):
                issue = (
                    f"Date {parsed.strftime('%m/%d/%Y')} is outside the current week "
                    f"({week_start_str} — {week_end_str})"
                )

        if issue:
            warnings.append({
                "row_number": r,
                "date_value": str(raw),
                "issue": issue,
                "action": "Manual correction required — date cell is NOT modified by this tool"
            })

    return warnings, week_start_str, week_end_str


def normalize_rate(raw_val: Any) -> Tuple[bool, Any, str, bool]:
    """
    Normalizes a rate cell value to an Excel numeric integer.
    Returns: (success: bool, value: Any, reason: str, is_blank: bool)
    
    Examples:
    - $105k/yr       -> 105000
    - 105k/yr        -> 105000
    - $105K/year     -> 105000
    - 105 K          -> 105000
    - $105,000/year  -> 105000
    - 105000         -> 105000
    - $55            -> 55
    - 55/hr          -> 55
    - Blank          -> blank
    - Ambiguous      -> unchanged + logged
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

    # Ambiguous indicators or range symbols (e.g. 50-60, TBD, open)
    if re.search(r"\b(tbd|open|doe|negotiable|market|competitive)\b", s, re.IGNORECASE) or re.search(r"[-–—]|\bto\b", s):
        return False, raw_val, "Ambiguous text or range format", False

    has_k = bool(re.search(r"[kK]", s))

    # Strip currency symbols, time units, commas, extra letters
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


def process_vms_workbook(
    file_bytes: bytes,
    marketer_map: Dict[str, str],
    consultant_map: Dict[str, str],
    sheet_name: Optional[str] = None
) -> Tuple[bytes, Dict[str, Any]]:
    """
    Processes the uploaded workbook, strictly modifies only the 4 allowed columns,
    verifies cell-by-cell integrity against the original, and returns the output bytes and audit dict.
    """
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes))
    
    if sheet_name and sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
    else:
        ws = wb.active

    # Normalize maps keys
    norm_marketer_map = {normalize_name(k): v.strip() for k, v in marketer_map.items()}
    norm_consultant_map = {normalize_name(k): v.strip() for k, v in consultant_map.items()}

    # Map column headers from row 1
    headers = {}
    for col in range(1, ws.max_column + 1):
        val = ws.cell(row=1, column=col).value
        if val:
            headers[str(val).strip().lower()] = col

    def find_col(candidates: List[str]) -> Optional[int]:
        for c in candidates:
            if c.lower() in headers:
                return headers[c.lower()]
        return None

    col_mkt_email  = find_col(["marketer email", "marketer's email"])
    col_cons_email = find_col(["consultant email", "consultant's email"])
    col_employer   = find_col(["employer", "employer name"])
    col_rate       = find_col(["rate", "rate / hr", "hourly rate", "pay rate"])
    col_submission = find_col(["type of submission", "submission type", "type", "requirements type"])

    col_mkt_name  = find_col(["marketer name", "marketer", "employee name"])
    col_cons_name = find_col(["consultant name", "consultant"])

    missing = []
    if not col_mkt_email:  missing.append("Marketer Email")
    if not col_cons_email: missing.append("Consultant Email")
    if not col_employer:   missing.append("Employer")
    if not col_rate:       missing.append("Rate")

    if missing:
        raise ValueError(f"Missing required target column headers in row 1: {', '.join(missing)}")

    ALLOWED_COL_INDEXES = {col_mkt_email, col_cons_email, col_employer, col_rate}
    if col_submission:
        ALLOWED_COL_INDEXES.add(col_submission)

    # Step 1: Create immutable deep snapshot of all cells for integrity check
    max_row = ws.max_row
    max_col = ws.max_column
    snapshot = {}
    for r in range(1, max_row + 1):
        snapshot[r] = {}
        for c in range(1, max_col + 1):
            snapshot[r][c] = ws.cell(row=r, column=c).value

    # Dedicated safe set barrier
    def safe_set(r: int, c: int, val: Any, col_name: str):
        if c not in ALLOWED_COL_INDEXES:
            raise PermissionError(
                f"STRICT SECURITY BREACH: Modification attempted on non-whitelisted column {c} ({col_name}) at row {r}."
            )
        ws.cell(row=r, column=c).value = val

    # Audit counters and lists
    audit = {
        "total_rows": 0,
        "marketer_emails_updated": 0,
        "consultant_emails_updated": 0,
        "employer_updated": 0,
        "rates_normalized": 0,
        "submission_types_normalized": 0,
        "parttime_rows_removed": 0,
        "duplicate_rows_removed": 0,
        "unmatched_marketers": [],
        "unmatched_consultants": [],
        "unconverted_rates": [],
        "diff_preview": []
    }

    def _row_dedup_key(row_idx: int) -> Tuple:
        key_parts = []
        for c in range(1, max_col + 1):
            v = ws.cell(row=row_idx, column=c).value
            if v is None:
                key_parts.append("")
            elif isinstance(v, datetime):
                key_parts.append(v.isoformat())
            elif isinstance(v, (int, float)):
                key_parts.append(float(v))
            else:
                key_parts.append(str(v).strip())
        return tuple(key_parts)

    seen_row_keys = set()
    rows_to_remove = set()

    # Process populated rows (row 2 to max_row)
    for r in range(2, max_row + 1):
        # Check if row is blank
        has_content = any(snapshot[r][c] is not None and str(snapshot[r][c]).strip() != "" for c in range(1, max_col + 1))
        if not has_content:
            continue

        audit["total_rows"] += 1

        diff = {
            "row_number": r,
            "marketer_name": "",
            "marketer_email_before": snapshot[r][col_mkt_email],
            "marketer_email_after": snapshot[r][col_mkt_email],
            "consultant_name": "",
            "consultant_email_before": snapshot[r][col_cons_email],
            "consultant_email_after": snapshot[r][col_cons_email],
            "employer_before": snapshot[r][col_employer],
            "employer_after": "Technman",
            "rate_before": snapshot[r][col_rate],
            "rate_after": snapshot[r][col_rate],
            "submission_before": snapshot[r][col_submission] if col_submission else None,
            "submission_after": snapshot[r][col_submission] if col_submission else None
        }

        # 1. Marketer Email
        if col_mkt_name:
            raw_mkt = snapshot[r][col_mkt_name]
            diff["marketer_name"] = str(raw_mkt).strip() if raw_mkt is not None else ""
            if diff["marketer_name"]:
                norm_mkt = normalize_name(diff["marketer_name"])
                if norm_mkt in norm_marketer_map:
                    new_email = norm_marketer_map[norm_mkt]
                    safe_set(r, col_mkt_email, new_email, "Marketer Email")
                    diff["marketer_email_after"] = new_email
                    audit["marketer_emails_updated"] += 1
                else:
                    audit["unmatched_marketers"].append({
                        "row_number": r,
                        "name": diff["marketer_name"],
                        "status": "Unmatched in Marketer Mapping",
                        "action": "Original cell left unchanged"
                    })

        # 2. Consultant Email
        if col_cons_name:
            raw_cons = snapshot[r][col_cons_name]
            diff["consultant_name"] = str(raw_cons).strip() if raw_cons is not None else ""
            if diff["consultant_name"]:
                norm_cons = normalize_name(diff["consultant_name"])
                if norm_cons in norm_consultant_map:
                    new_email = norm_consultant_map[norm_cons]
                    safe_set(r, col_cons_email, new_email, "Consultant Email")
                    diff["consultant_email_after"] = new_email
                    audit["consultant_emails_updated"] += 1
                else:
                    audit["unmatched_consultants"].append({
                        "row_number": r,
                        "name": diff["consultant_name"],
                        "status": "Unmatched in Consultant Mapping",
                        "action": "Original cell left unchanged"
                    })

        # 3. Employer
        safe_set(r, col_employer, "Technman", "Employer")
        audit["employer_updated"] += 1

        # 4. Rate Normalization
        raw_rate = snapshot[r][col_rate]
        ok, rate_val, reason, is_blank = normalize_rate(raw_rate)
        if ok:
            safe_set(r, col_rate, rate_val, "Rate")
            diff["rate_after"] = rate_val
            audit["rates_normalized"] += 1
        else:
            audit["unconverted_rates"].append({
                "row_number": r,
                "original_value": str(raw_rate),
                "reason": reason,
                "action": "Original value left unchanged"
            })

        # 5. Type of Submission normalization: FTE / FT -> Full time; flag Parttime for removal
        is_parttime = False
        if col_submission:
            raw_sub = snapshot[r][col_submission]
            raw_sub_str = str(raw_sub).strip() if raw_sub is not None else ""
            if re.match(r"^(fte|ft)$", raw_sub_str, re.IGNORECASE):
                safe_set(r, col_submission, "Full time", "Type of Submission")
                diff["submission_after"] = "Full time"
                audit["submission_types_normalized"] += 1
            elif re.match(r"^part[\s-]*time$", raw_sub_str, re.IGNORECASE):
                is_parttime = True

        if is_parttime:
            rows_to_remove.add(r)
            audit["parttime_rows_removed"] += 1
        else:
            row_key = _row_dedup_key(r)
            if row_key in seen_row_keys:
                rows_to_remove.add(r)
                audit["duplicate_rows_removed"] += 1
            else:
                seen_row_keys.add(row_key)

        if len(audit["diff_preview"]) < 100:
            audit["diff_preview"].append(diff)

    # Step 2: Strict Cell-by-Cell Post-Modification Integrity Verification
    violations = []
    for r in range(1, max_row + 1):
        for c in range(1, max_col + 1):
            if c not in ALLOWED_COL_INDEXES:
                orig = snapshot[r][c]
                curr = ws.cell(row=r, column=c).value
                if orig != curr:
                    violations.append({
                        "row": r,
                        "col": c,
                        "col_letter": get_column_letter(c),
                        "original": str(orig),
                        "current": str(curr)
                    })

    if violations:
        raise RuntimeError(
            f"CRITICAL INTEGRITY FAILURE: {len(violations)} non-whitelisted cells modified! First violation at Row {violations[0]['row']}, Col {violations[0]['col']}."
        )

    # Step 3: Read-only date validation (never modifies cells)
    date_warnings, week_start, week_end = validate_submission_dates(
        ws, snapshot, headers, max_row, excluded_rows=rows_to_remove
    )
    audit["date_warnings"]  = date_warnings
    audit["week_start"]     = week_start
    audit["week_end"]       = week_end

    # Step 4: Remove Parttime and duplicate rows (in reverse order after integrity verification)
    for r in sorted(rows_to_remove, reverse=True):
        ws.delete_rows(r, 1)

    # Output bytes
    out_io = io.BytesIO()
    wb.save(out_io)
    out_io.seek(0)

    audit["verification_passed"] = True
    return out_io.getvalue(), audit
