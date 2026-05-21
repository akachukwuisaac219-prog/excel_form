"""
Registration Form Generator
Requires: pip install openpyxl
Run:      python create_registration_form.py
Output:   Registration_Form.xlsx
"""

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import column_index_from_string
from openpyxl.worksheet.datavalidation import DataValidation

wb = Workbook()
ws = wb.active
ws.title = "Registration Form"

# ── Colour palette ──────────────────────────────────────────
NAVY       = "0D1B2A"
ROYAL_BLUE = "1565C0"
ACCENT     = "1E88E5"
PALE_BG    = "F0F4FA"
WHITE      = "FFFFFF"
GOLD       = "FFB300"
DARK_GRAY  = "37474F"

# ── Helper utilities ────────────────────────────────────────
def ci(col_letter):
    return column_index_from_string(col_letter)

def fill(h):
    return PatternFill("solid", start_color=h, fgColor=h)

def bottom_brd(color=ACCENT):
    return Border(bottom=Side(style="medium", color=color))

def full_brd(color="CFD8DC"):
    s = Side(style="thin", color=color)
    return Border(left=s, right=s, top=s, bottom=s)

def aln(h="left", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

# ── Column widths ───────────────────────────────────────────
for col, w in {'A':2.5,'B':18,'C':22,'D':5,'E':18,'F':22,'G':2.5}.items():
    ws.column_dimensions[col].width = w

# ── Row heights ─────────────────────────────────────────────
row_heights = {
    1:8, 2:55, 3:20, 4:14, 5:25, 6:38, 7:38, 8:38, 9:38, 10:38,
    11:38, 12:38, 13:38, 14:14, 15:25, 16:38, 17:38, 18:38, 19:14,
    20:25, 21:38, 22:38, 23:38, 24:14, 25:25, 26:38, 27:38,
    28:14, 29:25, 30:38, 31:48, 32:12
}
for r, h in row_heights.items():
    ws.row_dimensions[r].height = h

# ── Pale background across entire form ─────────────────────
for row in range(1, 33):
    for col in range(1, 8):
        ws.cell(row=row, column=col).fill = fill(PALE_BG)

# ── Row 1 – navy top strip ──────────────────────────────────
for col in range(1, 8):
    ws.cell(row=1, column=col).fill = fill(NAVY)

# ── Row 2 – hero header ─────────────────────────────────────
for col in range(1, 8):
    ws.cell(row=2, column=col).fill = fill(NAVY)
ws.merge_cells("A2:G2")
c = ws["A2"]
c.value = "\u2756  PARTICIPANT REGISTRATION FORM  \u2756"
c.font = Font(name="Arial", size=22, bold=True, color=GOLD)
c.alignment = aln("center", "center")

# ── Row 3 – subtitle ────────────────────────────────────────
for col in range(1, 8):
    ws.cell(row=3, column=col).fill = fill(ROYAL_BLUE)
ws.merge_cells("A3:G3")
c = ws["A3"]
c.value = "Please complete all required fields marked with  \u2605"
c.font = Font(name="Arial", size=10, italic=True, color="E3F2FD")
c.alignment = aln("center", "center")


# ── Reusable: section header ────────────────────────────────
def section_header(row, title, icon=""):
    ws.merge_cells(f"A{row}:G{row}")
    c = ws.cell(row=row, column=1)
    c.value = f"  {icon}  {title}"
    c.font = Font(name="Arial", size=10, bold=True, color=WHITE)
    c.fill = fill(ACCENT)
    c.alignment = aln("left", "center")


# ── Reusable: label + input field ───────────────────────────
def make_field(row, lbl_col, inp_col, label, inp_span=1, req=False):
    lc = ci(lbl_col)
    ic = ci(inp_col)
    star = " \u2605" if req else ""

    label_cell = ws.cell(row=row, column=lc)
    label_cell.value = label + star
    label_cell.font = Font(name="Arial", size=9, bold=True, color=DARK_GRAY)
    label_cell.alignment = aln("left", "bottom")
    label_cell.fill = fill(PALE_BG)

    end_c = ic + inp_span - 1
    if inp_span > 1:
        ws.merge_cells(start_row=row, start_column=ic, end_row=row, end_column=end_c)
    inp = ws.cell(row=row, column=ic)
    inp.fill = fill(WHITE)
    inp.alignment = aln("left", "center")
    inp.font = Font(name="Arial", size=10, color=DARK_GRAY)
    inp.border = bottom_brd(ACCENT)

    ws.cell(row=row, column=1).fill = fill(PALE_BG)
    ws.cell(row=row, column=7).fill = fill(PALE_BG)


# ═══════════════════════════════════════════════════════════
# SECTION 1 – Personal Information
# ═══════════════════════════════════════════════════════════
section_header(5, "PERSONAL INFORMATION", "\U0001f464")
make_field(6,  "B", "C", "First Name",         1, True)
make_field(6,  "E", "F", "Last Name",           1, True)
make_field(7,  "B", "C", "Date of Birth",       1, True)
make_field(7,  "E", "F", "Gender",              1, True)
make_field(8,  "B", "C", "Nationality",         1)
make_field(8,  "E", "F", "ID / Passport No.",   1, True)
make_field(9,  "B", "C", "Email Address",       4, True)
make_field(10, "B", "C", "Phone Number",        1, True)
make_field(10, "E", "F", "Alternate Phone")
make_field(11, "B", "C", "Street Address",      4, True)
make_field(12, "B", "C", "City",                1, True)
make_field(12, "E", "F", "State / Province",    1, True)
make_field(13, "B", "C", "Postal Code",         1, True)
make_field(13, "E", "F", "Country",             1, True)

ws.merge_cells("A14:G14")

# ═══════════════════════════════════════════════════════════
# SECTION 2 – Professional Details
# ═══════════════════════════════════════════════════════════
section_header(15, "PROFESSIONAL DETAILS", "\U0001f4bc")
make_field(16, "B", "C", "Organization / Company", 4)
make_field(17, "B", "C", "Job Title / Position",   1)
make_field(17, "E", "F", "Department")
make_field(18, "B", "C", "Work Email",              4)

ws.merge_cells("A19:G19")

# ═══════════════════════════════════════════════════════════
# SECTION 3 – Event / Program Details
# ═══════════════════════════════════════════════════════════
section_header(20, "EVENT / PROGRAM DETAILS", "\U0001f4cb")
make_field(21, "B", "C", "Registration Category", 1, True)
make_field(21, "E", "F", "Session Preference",     1, True)
make_field(22, "B", "C", "Dietary Requirements",   4)
make_field(23, "B", "C", "Special Accommodations", 4)

ws.merge_cells("A24:G24")

# ═══════════════════════════════════════════════════════════
# SECTION 4 – Emergency Contact
# ═══════════════════════════════════════════════════════════
section_header(25, "EMERGENCY CONTACT", "\U0001f6a8")
make_field(26, "B", "C", "Contact Name",        1, True)
make_field(26, "E", "F", "Relationship",         1, True)
make_field(27, "B", "C", "Emergency Phone",      1, True)
make_field(27, "E", "F", "Alt. Emergency Phone")

ws.merge_cells("A28:G28")

# ═══════════════════════════════════════════════════════════
# SECTION 5 – Declaration & Consent
# ═══════════════════════════════════════════════════════════
section_header(29, "DECLARATION & CONSENT", "\u2705")

ws.merge_cells("A30:G30")
c = ws["A30"]
c.value = (
    "  \u2610  I confirm all information is accurate and complete."
    "          "
    "\u2610  I agree to the Terms & Conditions and Privacy Policy."
)
c.font = Font(name="Arial", size=9, color=DARK_GRAY)
c.alignment = aln("left", "center")
c.fill = fill(WHITE)
c.border = full_brd("B0BEC5")

# ── Submit button ───────────────────────────────────────────
ws.merge_cells("C31:E31")
btn = ws["C31"]
btn.value = "\u25b6   SUBMIT REGISTRATION"
btn.font = Font(name="Arial", size=12, bold=True, color=WHITE)
btn.fill = fill(ROYAL_BLUE)
btn.alignment = aln("center", "center")
btn.border = Border(
    left=Side(style="medium",  color=GOLD),
    right=Side(style="medium", color=GOLD),
    top=Side(style="medium",   color=GOLD),
    bottom=Side(style="medium", color=GOLD),
)
for col in [1, 2, 6, 7]:
    ws.cell(row=31, column=col).fill = fill(PALE_BG)

# ── Footer ──────────────────────────────────────────────────
for col in range(1, 8):
    ws.cell(row=32, column=col).fill = fill(NAVY)
ws.merge_cells("A32:G32")
f = ws["A32"]
f.value = "For assistance: registration@organization.com  |  \u00a9 2026 All Rights Reserved"
f.font = Font(name="Arial", size=8, italic=True, color="90A4AE")
f.alignment = aln("center", "center")

# ── Data validation dropdowns ───────────────────────────────
dv1 = DataValidation(type="list",
                     formula1='"Male,Female,Non-Binary,Prefer not to say"',
                     allow_blank=True)
dv1.sqref = "F7"
ws.add_data_validation(dv1)

dv2 = DataValidation(type="list",
                     formula1='"Early Bird,Standard,Student,VIP,Group"',
                     allow_blank=True)
dv2.sqref = "C21"
ws.add_data_validation(dv2)

dv3 = DataValidation(type="list",
                     formula1='"Morning,Afternoon,Evening,Full Day"',
                     allow_blank=True)
dv3.sqref = "F21"
ws.add_data_validation(dv3)

# ── Sheet display settings ──────────────────────────────────
ws.sheet_view.showGridLines = False
ws.sheet_properties.tabColor = ROYAL_BLUE
ws.print_area = "A1:G32"

# ═══════════════════════════════════════════════════════════
# INSTRUCTIONS SHEET
# ═══════════════════════════════════════════════════════════
ws2 = wb.create_sheet("Instructions")
ws2.sheet_properties.tabColor = GOLD
ws2.column_dimensions['A'].width = 3
ws2.column_dimensions['B'].width = 30
ws2.column_dimensions['C'].width = 55

for row in range(1, 18):
    for col in range(1, 6):
        ws2.cell(row=row, column=col).fill = fill("F8F9FA")

ws2.row_dimensions[1].height = 8
ws2.row_dimensions[2].height = 50

for col in range(1, 6):
    ws2.cell(row=2, column=col).fill = fill(NAVY)
ws2.merge_cells("A2:E2")
t = ws2["A2"]
t.value = "\U0001f4cb  HOW TO COMPLETE THIS FORM"
t.font = Font(name="Arial", size=18, bold=True, color=GOLD)
t.alignment = aln("center", "center")

instructions = [
    ("\u2605 Required Fields", "Fields marked with \u2605 are mandatory and must be filled."),
    ("\U0001f4c5 Date Format",  "Enter dates as DD/MM/YYYY — e.g., 15/04/1990."),
    ("\U0001f4e7 Email",        "Use a valid email — your confirmation is sent here."),
    ("\U0001f4cb Dropdowns",    "Click Gender, Category & Session cells to choose from a list."),
    ("\U0001f6a8 Emergency",    "The emergency contact is notified only if needed."),
    ("\u2705 Declaration",      "Tick both consent boxes before submitting the form."),
    ("\U0001f4be Save",         "Save as .xlsx to keep all formatting and dropdowns intact."),
    ("\U0001f4e4 Submit",       "Email the completed form to: registration@organization.com"),
]

for i, (lbl, desc) in enumerate(instructions, start=4):
    ws2.row_dimensions[i].height = 28
    l = ws2.cell(row=i, column=2)
    l.value = lbl
    l.font = Font(name="Arial", size=10, bold=True, color=ROYAL_BLUE)
    l.alignment = aln("left", "center")
    ws2.merge_cells(start_row=i, start_column=3, end_row=i, end_column=5)
    d = ws2.cell(row=i, column=3)
    d.value = desc
    d.font = Font(name="Arial", size=10, color=DARK_GRAY)
    d.alignment = aln("left", "center")

ws2.sheet_view.showGridLines = False

# ── Save ─────────────────────────────────────────────────────
wb.save("Registration_Form.xlsx")
print("✅  Registration_Form.xlsx created successfully!")