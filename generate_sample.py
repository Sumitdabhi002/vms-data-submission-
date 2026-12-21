"""
generate_sample.py - Generates a sample VMS Submissions Excel file for testing
"""
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Submissions"

headers = [
    "Serial Number",
    "Employee Name",
    "Team Leader",
    "Submission Date",
    "Consultant Name",
    "Consultant Email",
    "Marketer Name",
    "Marketer Email",
    "Employer",
    "Rate",
    "Technology",
    "Module",
    "Job Title",
    "Location",
    "States",
    "Vendor Name: POC",
    "Vendor Company Name",
    "Implementation Partner",
    "IP Name",
    "End Client",
    "Type of Submission",
    "Submission Feed Back",
    "Candidate Inform for Interview",
    "Interview (Status/Updates)",
    "Employee Comment - Interview",
    "Interview Set up comment",
    "Interview Feed back",
    "Offer",
    "Vendor conversation",
    "Project Start Date",
    "Project Cordinator Comment",
]

# Style headers
header_fill = PatternFill(start_color="1F2937", end_color="1F2937", fill_type="solid")
header_font = Font(color="FFFFFF", bold=True, size=10)
thin_border = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)

ws.append(headers)
for col_idx, _ in enumerate(headers, start=1):
    cell = ws.cell(row=1, column=col_idx)
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = thin_border

ws.row_dimensions[1].height = 40

# Sample data rows covering all rate test cases
rows = [
    [1, "Jhon Doe",        "Sarah Lee",  "09/18/2026", "Khushbu Patel",  "",                  "Fenil Dave", "",                  "",        "$105k/yr",      "Java",       "Spring",    "Java Developer",    "New York",    "NY", "Mike", "VendorCo A",    "Partner A", "IP A", "ClientX", "Direct",   "Shortlisted",    "Yes",   "Scheduled 09/25",  "Excited", "Scheduled", "Good", "",  "Discussed",  "",             "On track"  ],
    [2, "Jane Smith",      "Sarah Lee",  "09/19/2026", "Khushbu Patel",  "",                  "Urvashi",    "",                  "",        "55/hr",         "Python",     "Django",    "Python Dev",        "California",  "CA", "Tom",  "VendorCo B",    "Partner B", "IP B", "ClientY", "MSP",      "Interview Done", "Yes",   "Completed",        "Positive", "Confirmed", "Pass", "",  "Email sent", "",             "Started"   ],
    [3, "Bob Martin",      "Alex King",  "09/20/2026", "Khushbu Patel",  "",                  "Fenil Dave", "",                  "",        "$105,000/year", "React",      "Frontend",  "React Developer",   "Texas",       "TX", "Lisa", "VendorCo C",    "Partner C", "IP C", "ClientZ", "Corp-to-Corp","Pending",       "No",    "TBD",              "Nervous",  "Pending",   "",     "",  "",           "10/01/2026",   "Awaiting"  ],
    [4, "Alice Brown",     "Alex King",  "09/21/2026", "Khushbu Patel",  "",                  "Fenil Dave", "",                  "",        "105 K",         "Angular",    "SPA",       "Frontend Dev",      "Florida",     "FL", "John", "VendorCo D",    "Partner D", "IP D", "ClientA", "Direct",   "Resume Sent",    "Yes",   "Not Yet",          "",         "",          "",     "",  "",           "",             ""          ],
    [5, "Charlie Green",   "Bob West",   "09/22/2026", "Khushbu Patel",  "",                  "Urvashi",    "",                  "",        "no",            "DevOps",     "CI/CD",     "DevOps Engineer",   "Washington",  "WA", "Ava",  "VendorCo E",    "Partner E", "IP E", "ClientB", "MSP",      "In Review",      "No",    "",                 "Neutral",  "",          "",     "",  "",           "",             ""          ],
    [6, "Eve Davis",       "Bob West",   "09/23/2026", "Unknown Person", "",                  "Fenil Dave", "",                  "",        "",              "Salesforce", "CRM",       "CRM Dev",           "Seattle",     "WA", "Dan",  "VendorCo F",    "Partner F", "IP F", "ClientC", "Direct",   "Applied",        "No",    "",                 "",         "",          "",     "",  "",           "",             ""          ],
    [7, "Frank Wilson",    "Carol Nix",  "09/24/2026", "Khushbu Patel",  "",                  "Unknown",    "",                  "",        "$55",           "SQL Server", "DBA",       "Database Admin",    "Ohio",        "OH", "Sam",  "VendorCo G",    "Partner G", "IP G", "ClientD", "Corp-to-Corp","Hold",          "Yes",   "Rescheduled",      "",         "Done",      "Fail", "",  "",           "",             "On hold"   ],
    [8, "Grace Hall",      "Carol Nix",  "09/25/2026", "Khushbu Patel",  "",                  "Fenil Dave", "",                  "",        "TBD",           "AWS",        "Cloud",     "Cloud Architect",   "Denver",      "CO", "Kim",  "VendorCo H",    "Partner H", "IP H", "ClientE", "Direct",   "Submitted",      "Yes",   "Next Week",        "Optimistic","Booked",   "Pending","","",       "10/10/2026",   "Good"      ],
]

for row in rows:
    ws.append(row)
    cur_row = ws.max_row
    for col_idx in range(1, len(headers) + 1):
        ws.cell(row=cur_row, column=col_idx).border = thin_border
        ws.cell(row=cur_row, column=col_idx).alignment = Alignment(vertical="center")

# Set column widths
col_widths = {
    1: 8, 2: 18, 3: 15, 4: 14, 5: 18, 6: 25, 7: 15, 8: 28,
    9: 12, 10: 16, 11: 12, 12: 12, 13: 20, 14: 14, 15: 6,
    16: 16, 17: 18, 18: 14, 19: 12, 20: 14, 21: 16, 22: 18,
    23: 20, 24: 20, 25: 22, 26: 20, 27: 18, 28: 10, 29: 14, 30: 15, 31: 20
}
for col_idx, width in col_widths.items():
    ws.column_dimensions[get_column_letter(col_idx)].width = width

ws.freeze_panes = "A2"
ws.auto_filter.ref = ws.dimensions

wb.save("sample_vms_submissions.xlsx")
print("Sample file created: sample_vms_submissions.xlsx")
print()
print("Expected results after cleaning:")
print("  Row 2: Rate $105k/yr  -> 105000")
print("  Row 3: Rate 55/hr     -> 55")
print("  Row 4: Rate $105,000  -> 105000")
print("  Row 5: Rate 105 K     -> 105000")
print("  Row 6: Rate 'no'      -> 0")
print("  Row 7: Rate (empty)   -> 0")
print("  Row 8: Rate $55       -> 55")
print("  Row 9: Rate TBD       -> TBD (ambiguous, reported)")
print()
print("  All Khushbu Patel -> khushbu.patel@technmanconsulting.com")
print("  All Fenil Dave    -> fenil.dave@technmanconsulting.com")
print("  All Urvashi       -> urvashi@technmanconsulting.com")
print("  Unknown Person    -> unmatched (reported)")
print("  Unknown marketer  -> unmatched (reported)")
print("  All Employer      -> Technman")
