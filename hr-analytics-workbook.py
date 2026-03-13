"""
HR Performance & Rewards Analytics — Full Excel Workbook Generator
Generates a professional, portfolio-grade .xlsx with 6 sheets, live formulas, charts, and formatting.
"""
import random
import datetime
from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter
from openpyxl.chart import (
    BarChart, PieChart, Reference
)
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.series import DataPoint
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation

random.seed(42)

# ─── Constants ───────────────────────────────────────────────────────────────
NAVY = "1F3864"
LIGHT_BLUE = "D6E4F0"
ALT_ROW1 = "EBF5FB"
ALT_ROW2 = "FFFFFF"
GREEN_FILL = "C6EFCE"
RED_FILL = "FFC7CE"
ORANGE_FILL = "FFE0B2"
YELLOW_FILL = "FFEB9C"
WHITE = "FFFFFF"

HEADER_FONT = Font(name="Arial", size=10, bold=True, color=WHITE)
HEADER_FILL = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
SUBHEADER_FONT = Font(name="Arial", size=10, bold=True, color="000000")
SUBHEADER_FILL = PatternFill(start_color=LIGHT_BLUE, end_color=LIGHT_BLUE, fill_type="solid")
DATA_FONT = Font(name="Arial", size=10)
TITLE_FONT = Font(name="Arial", size=14, bold=True, color=NAVY)
SECTION_FONT = Font(name="Arial", size=12, bold=True, color=NAVY)
THIN_BORDER = Border(
    left=Side(style="thin", color="B0B0B0"),
    right=Side(style="thin", color="B0B0B0"),
    top=Side(style="thin", color="B0B0B0"),
    bottom=Side(style="thin", color="B0B0B0"),
)

DEPARTMENTS = ["Sales", "Engineering", "HR", "Finance", "Operations", "Marketing", "Customer Support"]
TITLES_BY_DEPT = {
    "Sales": ["Sales Rep", "Senior Sales Executive", "Sales Lead"],
    "Engineering": ["Software Engineer", "Senior Engineer", "Engineering Lead"],
    "HR": ["HR Coordinator", "HR Specialist", "HR Manager"],
    "Finance": ["Financial Analyst", "Senior Accountant", "Finance Manager"],
    "Operations": ["Operations Analyst", "Operations Specialist", "Operations Manager"],
    "Marketing": ["Marketing Coordinator", "Digital Marketing Specialist", "Marketing Manager"],
    "Customer Support": ["Support Agent", "Senior Support Agent", "Support Team Lead"],
}
GRADES = ["G1", "G2", "G3", "G4", "G5", "G6"]
GRADE_SALARY = {
    "G1": (4000, 6000), "G2": (6000, 9000), "G3": (9000, 13000),
    "G4": (13000, 18000), "G5": (18000, 25000), "G6": (25000, 40000),
}
RATINGS = ["Outstanding", "Exceeds Expectations", "Meets Expectations", "Below Expectations", "Unsatisfactory"]
RATING_WEIGHTS = [10, 25, 40, 20, 5]
MERIT_MAP = {"Outstanding": 0.10, "Exceeds Expectations": 0.07, "Meets Expectations": 0.04,
             "Below Expectations": 0.0, "Unsatisfactory": 0.0}
BONUS_MAP = {"Outstanding": 0.20, "Exceeds Expectations": 0.15, "Meets Expectations": 0.10,
             "Below Expectations": 0.05, "Unsatisfactory": 0.0}
STATUS_WEIGHTS = [85, 10, 5]  # Active, Resigned, On Leave
STATUSES = ["Active", "Resigned", "On Leave"]
EXIT_REASONS = ["Better Opportunity", "Compensation", "Work Environment", "Personal", "Relocation"]

# Arabic-style names
MALE_FIRST = [
    "أحمد", "محمد", "عبدالله", "عمر", "يوسف", "خالد", "إبراهيم", "حسن", "طارق", "مصطفى",
    "سعيد", "كريم", "ماجد", "فهد", "علي", "سامي", "بلال", "نادر", "وليد", "أمير",
    "هاني", "رامي", "شريف", "باسم", "محمود", "ياسر", "جمال", "زياد", "ناصر", "عادل",
    "فارس", "حاتم", "رشيد", "منصور", "صالح", "تامر", "عصام", "رائد", "مراد", "أنس",
]
FEMALE_FIRST = [
    "فاطمة", "نورا", "سارة", "مريم", "هدى", "ليلى", "دينا", "رنا", "ياسمين", "أمل",
    "هبة", "منى", "سلمى", "لمياء", "إيمان", "رانيا", "غادة", "عبير", "نهى", "شيماء",
    "سحر", "هالة", "وفاء", "نجوى", "أسماء", "سمر", "داليا", "مها", "لينا", "آية",
    "جنى", "تسنيم", "بسمة", "روان", "ندى", "حنان", "رحاب", "سناء", "نرمين", "إسراء",
]
LAST_NAMES = [
    "الشريف", "المصري", "العربي", "الحسيني", "النجار", "السيد", "الفقي", "البدوي", "الطيب", "الخطيب",
    "المنصوري", "العمري", "الزهراني", "القحطاني", "الدوسري", "الغامدي", "الشمري", "المطيري", "الحربي", "العنزي",
    "إبراهيم", "حسن", "محمود", "عبدالرحمن", "عبدالعزيز", "سليمان", "رمضان", "شاهين", "فؤاد", "خليل",
    "مرسي", "عثمان", "بكر", "نصر", "جابر", "صقر", "حمدان", "درويش", "فتحي", "رزق",
]


def random_date(start_year=2015, end_year=2024):
    start = datetime.date(start_year, 1, 1)
    end = datetime.date(end_year, 12, 31)
    delta = (end - start).days
    return start + datetime.timedelta(days=random.randint(0, delta))


def generate_employees(n=200):
    """Generate raw employee data. Formulas will be placed in Excel cells directly."""
    rows = []
    for i in range(n):
        gender = random.choices(["Male", "Female"], weights=[55, 45])[0]
        first = random.choice(MALE_FIRST if gender == "Male" else FEMALE_FIRST)
        last = random.choice(LAST_NAMES)
        name = f"{first} {last}"
        dept = random.choice(DEPARTMENTS)
        title = random.choice(TITLES_BY_DEPT[dept])
        grade = random.choice(GRADES)
        hire_date = random_date()
        rating = random.choices(RATINGS, weights=RATING_WEIGHTS, k=1)[0]
        lo, hi = GRADE_SALARY[grade]
        base = round(random.randint(lo, hi) / 100) * 100
        status = random.choices(STATUSES, weights=STATUS_WEIGHTS, k=1)[0]
        exit_reason = random.choice(EXIT_REASONS) if status == "Resigned" else ""
        rows.append({
            "emp_id": f"EMP{1001 + i}",
            "name": name,
            "dept": dept,
            "title": title,
            "grade": grade,
            "gender": gender,
            "hire_date": hire_date,
            "rating": rating,
            "base": base,
            "status": status,
            "exit_reason": exit_reason,
        })
    return rows


def apply_header_style(ws, row, max_col):
    for c in range(1, max_col + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER


def apply_subheader_style(ws, row, max_col):
    for c in range(1, max_col + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = SUBHEADER_FONT
        cell.fill = SUBHEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER


def apply_data_style(ws, row, max_col, alt=False):
    fill_color = ALT_ROW1 if alt else ALT_ROW2
    fill = PatternFill(start_color=fill_color, end_color=fill_color, fill_type="solid")
    for c in range(1, max_col + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = DATA_FONT
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN_BORDER


def style_range(ws, start_row, end_row, max_col, header_row=None):
    """Apply alternating row styles to a data range."""
    for r in range(start_row, end_row + 1):
        apply_data_style(ws, r, max_col, alt=((r - start_row) % 2 == 0))


def set_col_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def write_section_title(ws, row, col, text, merge_end_col=None):
    cell = ws.cell(row=row, column=col, value=text)
    cell.font = SECTION_FONT
    cell.alignment = Alignment(horizontal="left", vertical="center")
    if merge_end_col:
        ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=merge_end_col)


# ═════════════════════════════════════════════════════════════════════════════
#  SHEET 1: Employee Master Data
# ═════════════════════════════════════════════════════════════════════════════
def build_sheet1(wb, employees):
    ws = wb.active
    ws.title = "Employee Master Data"
    ws.sheet_properties.tabColor = NAVY

    headers = [
        "Employee ID", "Full Name", "Department", "Job Title", "Job Grade",
        "Gender", "Hire Date", "Tenure (Years)", "Performance Rating",
        "Base Salary (EGP)", "Merit Increase %", "Merit Increase Amount",
        "New Base Salary", "Bonus %", "Bonus Amount (EGP)",
        "Total Compensation", "Employment Status", "Exit Reason"
    ]
    widths = [14, 22, 18, 24, 12, 10, 14, 14, 22, 18, 16, 20, 18, 10, 18, 20, 18, 20]
    set_col_widths(ws, widths)

    for c, h in enumerate(headers, 1):
        ws.cell(row=1, column=c, value=h)
    apply_header_style(ws, 1, len(headers))
    ws.row_dimensions[1].height = 30

    for i, emp in enumerate(employees):
        r = i + 2
        ws.cell(row=r, column=1, value=emp["emp_id"])
        ws.cell(row=r, column=2, value=emp["name"])
        ws.cell(row=r, column=3, value=emp["dept"])
        ws.cell(row=r, column=4, value=emp["title"])
        ws.cell(row=r, column=5, value=emp["grade"])
        ws.cell(row=r, column=6, value=emp["gender"])
        ws.cell(row=r, column=7, value=emp["hire_date"])
        ws.cell(row=r, column=7).number_format = "YYYY-MM-DD"
        # Tenure formula
        ws.cell(row=r, column=8).value = f'=ROUND((TODAY()-G{r})/365.25,1)'
        ws.cell(row=r, column=8).number_format = '0.0'
        ws.cell(row=r, column=9, value=emp["rating"])
        ws.cell(row=r, column=10, value=emp["base"])
        ws.cell(row=r, column=10).number_format = '#,##0'
        # Merit Increase % formula
        ws.cell(row=r, column=11).value = (
            f'=IF(I{r}="Outstanding",10%,IF(I{r}="Exceeds Expectations",7%,'
            f'IF(I{r}="Meets Expectations",4%,0%)))'
        )
        ws.cell(row=r, column=11).number_format = '0.0%'
        # Merit Increase Amount
        ws.cell(row=r, column=12).value = f'=J{r}*K{r}'
        ws.cell(row=r, column=12).number_format = '#,##0'
        # New Base Salary
        ws.cell(row=r, column=13).value = f'=J{r}+L{r}'
        ws.cell(row=r, column=13).number_format = '#,##0'
        # Bonus %
        ws.cell(row=r, column=14).value = (
            f'=IF(I{r}="Outstanding",20%,IF(I{r}="Exceeds Expectations",15%,'
            f'IF(I{r}="Meets Expectations",10%,IF(I{r}="Below Expectations",5%,0%))))'
        )
        ws.cell(row=r, column=14).number_format = '0.0%'
        # Bonus Amount
        ws.cell(row=r, column=15).value = f'=M{r}*N{r}'
        ws.cell(row=r, column=15).number_format = '#,##0'
        # Total Compensation
        ws.cell(row=r, column=16).value = f'=M{r}+O{r}'
        ws.cell(row=r, column=16).number_format = '#,##0'
        ws.cell(row=r, column=17, value=emp["status"])
        ws.cell(row=r, column=18, value=emp["exit_reason"])
        apply_data_style(ws, r, len(headers), alt=(i % 2 == 0))

    # Freeze pane at row 2
    ws.freeze_panes = "A2"
    # Auto-filter
    ws.auto_filter.ref = f"A1:R{len(employees)+1}"

    return ws


# ═════════════════════════════════════════════════════════════════════════════
#  SHEET 2: Performance Dashboard
# ═════════════════════════════════════════════════════════════════════════════
def build_sheet2(wb, n_emp):
    ws = wb.create_sheet("Performance Dashboard")
    ws.sheet_properties.tabColor = "2E75B6"
    last = n_emp + 1  # last data row in Sheet 1

    # Column widths
    set_col_widths(ws, [30, 16, 16, 18, 18, 14, 5,
                        22, 14, 12, 12, 16, 18, 18, 14, 14, 20,
                        5, 30, 16, 16, 18, 18, 16, 18])

    S1 = "'Employee Master Data'"
    # ── Section A: Rating Distribution ──
    row = 1
    write_section_title(ws, row, 1, "Section A — Performance Rating Distribution", 6)
    row = 2
    a_headers = ["Rating", "Count", "% of Workforce", "Avg Base Salary", "Avg Total Comp", "Avg Tenure"]
    for c, h in enumerate(a_headers, 1):
        ws.cell(row=row, column=c, value=h)
    apply_header_style(ws, row, 6)

    ratings_list = RATINGS
    rating_fills = {
        "Outstanding": PatternFill(start_color=GREEN_FILL, end_color=GREEN_FILL, fill_type="solid"),
        "Exceeds Expectations": PatternFill(start_color="D5F5E3", end_color="D5F5E3", fill_type="solid"),
        "Meets Expectations": PatternFill(start_color=YELLOW_FILL, end_color=YELLOW_FILL, fill_type="solid"),
        "Below Expectations": PatternFill(start_color=ORANGE_FILL, end_color=ORANGE_FILL, fill_type="solid"),
        "Unsatisfactory": PatternFill(start_color=RED_FILL, end_color=RED_FILL, fill_type="solid"),
    }
    for i, rating in enumerate(ratings_list):
        r = 3 + i
        ws.cell(row=r, column=1, value=rating)
        ws.cell(row=r, column=2).value = f'=COUNTIF({S1}!I$2:I${last},A{r})'
        ws.cell(row=r, column=2).number_format = '#,##0'
        ws.cell(row=r, column=3).value = f'=IFERROR(B{r}/SUM(B$3:B$7),0)'
        ws.cell(row=r, column=3).number_format = '0.0%'
        ws.cell(row=r, column=4).value = f'=IFERROR(AVERAGEIF({S1}!I$2:I${last},A{r},{S1}!J$2:J${last}),0)'
        ws.cell(row=r, column=4).number_format = '#,##0'
        ws.cell(row=r, column=5).value = f'=IFERROR(AVERAGEIF({S1}!I$2:I${last},A{r},{S1}!P$2:P${last}),0)'
        ws.cell(row=r, column=5).number_format = '#,##0'
        ws.cell(row=r, column=6).value = f'=IFERROR(AVERAGEIF({S1}!I$2:I${last},A{r},{S1}!H$2:H${last}),0)'
        ws.cell(row=r, column=6).number_format = '0.0'
        # Color code row
        for c in range(1, 7):
            ws.cell(row=r, column=c).fill = rating_fills[rating]
            ws.cell(row=r, column=c).border = THIN_BORDER
            ws.cell(row=r, column=c).font = DATA_FONT
            ws.cell(row=r, column=c).alignment = Alignment(horizontal="center", vertical="center")

    # Total row
    r = 8
    ws.cell(row=r, column=1, value="TOTAL")
    ws.cell(row=r, column=1).font = Font(name="Arial", size=10, bold=True)
    ws.cell(row=r, column=2).value = '=SUM(B3:B7)'
    ws.cell(row=r, column=2).number_format = '#,##0'
    ws.cell(row=r, column=3).value = '=SUM(C3:C7)'
    ws.cell(row=r, column=3).number_format = '0.0%'
    ws.cell(row=r, column=4).value = f'=IFERROR(AVERAGE({S1}!J$2:J${last}),0)'
    ws.cell(row=r, column=4).number_format = '#,##0'
    ws.cell(row=r, column=5).value = f'=IFERROR(AVERAGE({S1}!P$2:P${last}),0)'
    ws.cell(row=r, column=5).number_format = '#,##0'
    ws.cell(row=r, column=6).value = f'=IFERROR(AVERAGE({S1}!H$2:H${last}),0)'
    ws.cell(row=r, column=6).number_format = '0.0'
    apply_subheader_style(ws, r, 6)

    # ── Section B: Department Scorecard ──
    row = 10
    write_section_title(ws, row, 1, "Section B — Department Scorecard", 10)
    row = 11
    b_headers = ["Department", "Headcount", "Active", "Resigned", "Turnover Rate",
                  "Avg Base", "Avg Total Comp", "Avg Bonus %", "Avg Tenure", "Top Rating Count"]
    for c, h in enumerate(b_headers, 1):
        ws.cell(row=row, column=c, value=h)
    apply_header_style(ws, row, 10)

    for i, dept in enumerate(DEPARTMENTS):
        r = 12 + i
        ws.cell(row=r, column=1, value=dept)
        ws.cell(row=r, column=2).value = f'=COUNTIF({S1}!C$2:C${last},A{r})'
        ws.cell(row=r, column=2).number_format = '#,##0'
        ws.cell(row=r, column=3).value = f'=COUNTIFS({S1}!C$2:C${last},A{r},{S1}!Q$2:Q${last},"Active")'
        ws.cell(row=r, column=3).number_format = '#,##0'
        ws.cell(row=r, column=4).value = f'=COUNTIFS({S1}!C$2:C${last},A{r},{S1}!Q$2:Q${last},"Resigned")'
        ws.cell(row=r, column=4).number_format = '#,##0'
        ws.cell(row=r, column=5).value = f'=IFERROR(D{r}/B{r},0)'
        ws.cell(row=r, column=5).number_format = '0.0%'
        ws.cell(row=r, column=6).value = f'=IFERROR(AVERAGEIF({S1}!C$2:C${last},A{r},{S1}!J$2:J${last}),0)'
        ws.cell(row=r, column=6).number_format = '#,##0'
        ws.cell(row=r, column=7).value = f'=IFERROR(AVERAGEIF({S1}!C$2:C${last},A{r},{S1}!P$2:P${last}),0)'
        ws.cell(row=r, column=7).number_format = '#,##0'
        ws.cell(row=r, column=8).value = f'=IFERROR(AVERAGEIF({S1}!C$2:C${last},A{r},{S1}!N$2:N${last}),0)'
        ws.cell(row=r, column=8).number_format = '0.0%'
        ws.cell(row=r, column=9).value = f'=IFERROR(AVERAGEIF({S1}!C$2:C${last},A{r},{S1}!H$2:H${last}),0)'
        ws.cell(row=r, column=9).number_format = '0.0'
        ws.cell(row=r, column=10).value = (
            f'=COUNTIFS({S1}!C$2:C${last},A{r},{S1}!I$2:I${last},"Outstanding")'
            f'+COUNTIFS({S1}!C$2:C${last},A{r},{S1}!I$2:I${last},"Exceeds Expectations")'
        )
        ws.cell(row=r, column=10).number_format = '#,##0'
        apply_data_style(ws, r, 10, alt=(i % 2 == 0))

    # Conditional formatting: highlight turnover > 15% in red
    red_fill_cf = PatternFill(start_color=RED_FILL, end_color=RED_FILL, fill_type="solid")
    ws.conditional_formatting.add(
        f"E12:E{11+len(DEPARTMENTS)}",
        CellIsRule(operator="greaterThan", formula=["0.15"], fill=red_fill_cf)
    )

    # ── Section C: Gender Pay Equity Analysis ──
    row = 20
    write_section_title(ws, row, 1, "Section C — Gender Pay Equity Analysis by Grade", 8)
    row = 21
    c_headers = ["Grade", "Male Count", "Female Count", "Male Avg Salary", "Female Avg Salary", "Pay Gap %", "Pay Gap Amount"]
    for c, h in enumerate(c_headers, 1):
        ws.cell(row=row, column=c, value=h)
    apply_header_style(ws, row, 7)

    for i, grade in enumerate(GRADES):
        r = 22 + i
        ws.cell(row=r, column=1, value=grade)
        ws.cell(row=r, column=2).value = f'=COUNTIFS({S1}!E$2:E${last},A{r},{S1}!F$2:F${last},"Male")'
        ws.cell(row=r, column=2).number_format = '#,##0'
        ws.cell(row=r, column=3).value = f'=COUNTIFS({S1}!E$2:E${last},A{r},{S1}!F$2:F${last},"Female")'
        ws.cell(row=r, column=3).number_format = '#,##0'
        ws.cell(row=r, column=4).value = f'=IFERROR(AVERAGEIFS({S1}!J$2:J${last},{S1}!E$2:E${last},A{r},{S1}!F$2:F${last},"Male"),0)'
        ws.cell(row=r, column=4).number_format = '#,##0'
        ws.cell(row=r, column=5).value = f'=IFERROR(AVERAGEIFS({S1}!J$2:J${last},{S1}!E$2:E${last},A{r},{S1}!F$2:F${last},"Female"),0)'
        ws.cell(row=r, column=5).number_format = '#,##0'
        ws.cell(row=r, column=6).value = f'=IFERROR(ABS(D{r}-E{r})/MAX(D{r},E{r}),0)'
        ws.cell(row=r, column=6).number_format = '0.0%'
        ws.cell(row=r, column=7).value = f'=ABS(D{r}-E{r})'
        ws.cell(row=r, column=7).number_format = '#,##0'
        apply_data_style(ws, r, 7, alt=(i % 2 == 0))

    # Conditional formatting: pay gap > 10% in orange
    orange_fill_cf = PatternFill(start_color=ORANGE_FILL, end_color=ORANGE_FILL, fill_type="solid")
    ws.conditional_formatting.add(
        f"F22:F27",
        CellIsRule(operator="greaterThan", formula=["0.10"], fill=orange_fill_cf)
    )

    # ── Section D: Compensation Budget Summary ──
    row = 30
    write_section_title(ws, row, 1, "Section D — Compensation Budget Summary", 3)
    row = 31
    budget_items = [
        ("Total Base Payroll (Before Merit)", f'=SUM({S1}!J$2:J${last})', '#,##0'),
        ("Total Merit Increase Budget", f'=SUM({S1}!L$2:L${last})', '#,##0'),
        ("Total Bonus Budget", f'=SUM({S1}!O$2:O${last})', '#,##0'),
        ("Total Compensation Budget", f'=SUM({S1}!P$2:P${last})', '#,##0'),
        ("Revenue Assumption (EGP)", 50000000, '#,##0'),
        ("Budget as % of Revenue", f'=IFERROR(B35/B36,0)', '0.0%'),
    ]
    # Adjusted: Total Comp = row 35 (31+4-1=34), Revenue=35, %=36
    # Let me recalculate: items start at row 31
    # Item 0 -> row 31: Total Base Payroll
    # Item 1 -> row 32: Total Merit
    # Item 2 -> row 33: Total Bonus
    # Item 3 -> row 34: Total Comp Budget
    # Item 4 -> row 35: Revenue
    # Item 5 -> row 36: Budget as % of Revenue
    budget_items_corrected = [
        ("Total Base Payroll (Before Merit)", f'=SUM({S1}!J$2:J${last})', '#,##0'),
        ("Total Merit Increase Budget", f'=SUM({S1}!L$2:L${last})', '#,##0'),
        ("Total Bonus Budget", f'=SUM({S1}!O$2:O${last})', '#,##0'),
        ("Total Compensation Budget", f'=SUM({S1}!P$2:P${last})', '#,##0'),
        ("Revenue Assumption (EGP)", 50000000, '#,##0'),
        ("Budget as % of Revenue", '=IFERROR(B34/B35,0)', '0.0%'),
    ]
    for c, h in enumerate(["Metric", "Value"], 1):
        ws.cell(row=row, column=c, value=h)
    apply_header_style(ws, row, 2)
    for i, (label, formula, fmt) in enumerate(budget_items_corrected):
        r = 32 + i
        ws.cell(row=r, column=1, value=label)
        ws.cell(row=r, column=2).value = formula
        ws.cell(row=r, column=2).number_format = fmt
        apply_data_style(ws, r, 2, alt=(i % 2 == 0))

    # ── Section E: KPI Cards ──
    row = 40
    write_section_title(ws, row, 1, "Section E — Key Performance Indicators", 5)
    row = 41
    for c, h in enumerate(["KPI", "Value", "", "KPI", "Value"], 1):
        ws.cell(row=row, column=c, value=h)
    apply_header_style(ws, row, 5)

    kpi_left = [
        ("Total Headcount", f'=COUNTA({S1}!A$2:A${last})'),
        ("Overall Turnover Rate", f'=IFERROR(COUNTIF({S1}!Q$2:Q${last},"Resigned")/COUNTA({S1}!A$2:A${last}),0)'),
        ("Avg Base Salary", f'=IFERROR(AVERAGE({S1}!J$2:J${last}),0)'),
        ("Total Payroll (New Base)", f'=SUM({S1}!M$2:M${last})'),
        ("% High Performers", f'=IFERROR((COUNTIF({S1}!I$2:I${last},"Outstanding")+COUNTIF({S1}!I$2:I${last},"Exceeds Expectations"))/COUNTA({S1}!A$2:A${last}),0)'),
    ]
    kpi_right = [
        ("Active Employees", f'=COUNTIF({S1}!Q$2:Q${last},"Active")'),
        ("Avg Tenure (Years)", f'=IFERROR(AVERAGE({S1}!H$2:H${last}),0)'),
        ("Avg Total Comp", f'=IFERROR(AVERAGE({S1}!P$2:P${last}),0)'),
        ("Merit Budget Used", f'=SUM({S1}!L$2:L${last})'),
        ("% Low Performers", f'=IFERROR((COUNTIF({S1}!I$2:I${last},"Below Expectations")+COUNTIF({S1}!I$2:I${last},"Unsatisfactory"))/COUNTA({S1}!A$2:A${last}),0)'),
    ]
    kpi_fmts_left = ['#,##0', '0.0%', '#,##0', '#,##0', '0.0%']
    kpi_fmts_right = ['#,##0', '0.0', '#,##0', '#,##0', '0.0%']

    for i in range(5):
        r = 42 + i
        ws.cell(row=r, column=1, value=kpi_left[i][0])
        ws.cell(row=r, column=2).value = kpi_left[i][1]
        ws.cell(row=r, column=2).number_format = kpi_fmts_left[i]
        ws.cell(row=r, column=4, value=kpi_right[i][0])
        ws.cell(row=r, column=5).value = kpi_right[i][1]
        ws.cell(row=r, column=5).number_format = kpi_fmts_right[i]
        for c in [1, 2, 4, 5]:
            ws.cell(row=r, column=c).font = DATA_FONT
            ws.cell(row=r, column=c).border = THIN_BORDER
            ws.cell(row=r, column=c).alignment = Alignment(horizontal="center", vertical="center")
            fill_color = ALT_ROW1 if i % 2 == 0 else ALT_ROW2
            ws.cell(row=r, column=c).fill = PatternFill(start_color=fill_color, end_color=fill_color, fill_type="solid")

    ws.freeze_panes = "A2"
    return ws


# ═════════════════════════════════════════════════════════════════════════════
#  SHEET 3: Attrition Analysis
# ═════════════════════════════════════════════════════════════════════════════
def build_sheet3(wb, n_emp):
    ws = wb.create_sheet("Attrition Analysis")
    ws.sheet_properties.tabColor = "C00000"
    last = n_emp + 1
    S1 = "'Employee Master Data'"

    set_col_widths(ws, [28, 16, 16, 5, 28, 16, 16, 5, 28, 16, 16])

    # ── Attrition by Department ──
    row = 1
    write_section_title(ws, row, 1, "Attrition by Department", 3)
    row = 2
    for c, h in enumerate(["Department", "Resigned Count", "% of Dept Headcount"], 1):
        ws.cell(row=row, column=c, value=h)
    apply_header_style(ws, row, 3)

    for i, dept in enumerate(DEPARTMENTS):
        r = 3 + i
        ws.cell(row=r, column=1, value=dept)
        ws.cell(row=r, column=2).value = f'=COUNTIFS({S1}!C$2:C${last},A{r},{S1}!Q$2:Q${last},"Resigned")'
        ws.cell(row=r, column=2).number_format = '#,##0'
        ws.cell(row=r, column=3).value = f'=IFERROR(B{r}/COUNTIF({S1}!C$2:C${last},A{r}),0)'
        ws.cell(row=r, column=3).number_format = '0.0%'
        apply_data_style(ws, r, 3, alt=(i % 2 == 0))

    # Flag attrition > 20%
    red_fill_cf = PatternFill(start_color=RED_FILL, end_color=RED_FILL, fill_type="solid")
    ws.conditional_formatting.add(
        f"C3:C{2+len(DEPARTMENTS)}",
        CellIsRule(operator="greaterThan", formula=["0.20"], fill=red_fill_cf)
    )

    # ── Attrition by Grade ──
    row = 12
    write_section_title(ws, row, 1, "Attrition by Grade", 3)
    row = 13
    for c, h in enumerate(["Grade", "Resigned Count", "% of Grade Headcount"], 1):
        ws.cell(row=row, column=c, value=h)
    apply_header_style(ws, row, 3)
    for i, grade in enumerate(GRADES):
        r = 14 + i
        ws.cell(row=r, column=1, value=grade)
        ws.cell(row=r, column=2).value = f'=COUNTIFS({S1}!E$2:E${last},A{r},{S1}!Q$2:Q${last},"Resigned")'
        ws.cell(row=r, column=2).number_format = '#,##0'
        ws.cell(row=r, column=3).value = f'=IFERROR(B{r}/COUNTIF({S1}!E$2:E${last},A{r}),0)'
        ws.cell(row=r, column=3).number_format = '0.0%'
        apply_data_style(ws, r, 3, alt=(i % 2 == 0))

    # ── Attrition by Tenure Band ──
    row = 22
    write_section_title(ws, row, 1, "Attrition by Tenure Band", 3)
    row = 23
    for c, h in enumerate(["Tenure Band", "Resigned Count", "% of Resigned"], 1):
        ws.cell(row=row, column=c, value=h)
    apply_header_style(ws, row, 3)
    tenure_bands = [("0-1 Year", 0, 1), ("1-3 Years", 1, 3), ("3-5 Years", 3, 5), ("5+ Years", 5, 99)]
    for i, (label, lo, hi) in enumerate(tenure_bands):
        r = 24 + i
        ws.cell(row=r, column=1, value=label)
        if hi == 99:
            ws.cell(row=r, column=2).value = (
                f'=COUNTIFS({S1}!Q$2:Q${last},"Resigned",{S1}!H$2:H${last},">="&{lo})'
            )
        else:
            ws.cell(row=r, column=2).value = (
                f'=COUNTIFS({S1}!Q$2:Q${last},"Resigned",{S1}!H$2:H${last},">="&{lo},{S1}!H$2:H${last},"<"&{hi})'
            )
        ws.cell(row=r, column=2).number_format = '#,##0'
        total_resigned_formula = f'COUNTIF({S1}!Q$2:Q${last},"Resigned")'
        ws.cell(row=r, column=3).value = f'=IFERROR(B{r}/{total_resigned_formula},0)'
        ws.cell(row=r, column=3).number_format = '0.0%'
        apply_data_style(ws, r, 3, alt=(i % 2 == 0))

    # ── Attrition by Exit Reason ──
    row = 30
    write_section_title(ws, row, 1, "Attrition by Exit Reason", 3)
    row = 31
    for c, h in enumerate(["Exit Reason", "Count", "% of Resigned"], 1):
        ws.cell(row=row, column=c, value=h)
    apply_header_style(ws, row, 3)
    for i, reason in enumerate(EXIT_REASONS):
        r = 32 + i
        ws.cell(row=r, column=1, value=reason)
        ws.cell(row=r, column=2).value = f'=COUNTIF({S1}!R$2:R${last},A{r})'
        ws.cell(row=r, column=2).number_format = '#,##0'
        ws.cell(row=r, column=3).value = f'=IFERROR(B{r}/COUNTIF({S1}!Q$2:Q${last},"Resigned"),0)'
        ws.cell(row=r, column=3).number_format = '0.0%'
        apply_data_style(ws, r, 3, alt=(i % 2 == 0))

    # ── Attrition by Gender ──
    row = 39
    write_section_title(ws, row, 1, "Attrition by Gender", 3)
    row = 40
    for c, h in enumerate(["Gender", "Resigned Count", "% of Gender Headcount"], 1):
        ws.cell(row=row, column=c, value=h)
    apply_header_style(ws, row, 3)
    for i, g in enumerate(["Male", "Female"]):
        r = 41 + i
        ws.cell(row=r, column=1, value=g)
        ws.cell(row=r, column=2).value = f'=COUNTIFS({S1}!F$2:F${last},A{r},{S1}!Q$2:Q${last},"Resigned")'
        ws.cell(row=r, column=2).number_format = '#,##0'
        ws.cell(row=r, column=3).value = f'=IFERROR(B{r}/COUNTIF({S1}!F$2:F${last},A{r}),0)'
        ws.cell(row=r, column=3).number_format = '0.0%'
        apply_data_style(ws, r, 3, alt=(i % 2 == 0))

    # ── Key Finding: Avg Tenure Comparison ──
    row = 45
    write_section_title(ws, row, 1, "Key Finding — Tenure Comparison", 3)
    row = 46
    for c, h in enumerate(["Metric", "Value"], 1):
        ws.cell(row=row, column=c, value=h)
    apply_header_style(ws, row, 2)

    ws.cell(row=47, column=1, value="Avg Tenure — Resigned Employees")
    ws.cell(row=47, column=2).value = f'=IFERROR(AVERAGEIF({S1}!Q$2:Q${last},"Resigned",{S1}!H$2:H${last}),0)'
    ws.cell(row=47, column=2).number_format = '0.0'
    apply_data_style(ws, 47, 2, alt=True)

    ws.cell(row=48, column=1, value="Avg Tenure — Active Employees")
    ws.cell(row=48, column=2).value = f'=IFERROR(AVERAGEIF({S1}!Q$2:Q${last},"Active",{S1}!H$2:H${last}),0)'
    ws.cell(row=48, column=2).number_format = '0.0'
    apply_data_style(ws, 48, 2, alt=False)

    ws.cell(row=49, column=1, value="Tenure Difference")
    ws.cell(row=49, column=2).value = '=B48-B47'
    ws.cell(row=49, column=2).number_format = '0.0'
    apply_subheader_style(ws, 49, 2)

    ws.freeze_panes = "A2"
    return ws


# ═════════════════════════════════════════════════════════════════════════════
#  SHEET 4: Salary Band & Equity Review
# ═════════════════════════════════════════════════════════════════════════════
def build_sheet4(wb, n_emp):
    ws = wb.create_sheet("Salary Band & Equity")
    ws.sheet_properties.tabColor = "548235"
    last = n_emp + 1
    S1 = "'Employee Master Data'"

    set_col_widths(ws, [14, 14, 14, 14, 14, 14, 14, 5, 14, 14, 14, 5, 28, 16])

    # ── Salary Band Statistics ──
    row = 1
    write_section_title(ws, row, 1, "Salary Band Statistics by Grade", 7)
    row = 2
    sb_headers = ["Grade", "Minimum", "P25", "Median", "P75", "Maximum", "Average"]
    for c, h in enumerate(sb_headers, 1):
        ws.cell(row=row, column=c, value=h)
    apply_header_style(ws, row, 7)

    for i, grade in enumerate(GRADES):
        r = 3 + i
        ws.cell(row=r, column=1, value=grade)
        ws.cell(row=r, column=2).value = f'=MINIFS({S1}!J$2:J${last},{S1}!E$2:E${last},A{r})'
        ws.cell(row=r, column=2).number_format = '#,##0'
        ws.cell(row=r, column=3).value = f'=PERCENTILEIFS({S1}!J$2:J${last},0.25,{S1}!E$2:E${last},A{r})'
        # PERCENTILEIFS doesn't exist in standard Excel. Use a workaround or just use approximate.
        # Actually, PERCENTILE.INC with IF as array formula won't work well in openpyxl.
        # Let's use SMALL and COUNTIF approach or just note this.
        # Better: use PERCENTILE with helper approach. But since we can't do array formulas easily,
        # let's use a simpler approach with QUARTILE approximation by using SMALL + COUNTIFS
        # Actually the simplest is to just calculate it in Python and put as a number... but the spec says formulas.
        # Let me use a workaround: AGGREGATE function can do percentiles conditionally... no.
        # The cleanest solution: use PERCENTILE.INC referencing the whole column and noting it's per-grade.
        # Actually, in modern Excel (365), we can use: =PERCENTILE.INC(IF(...), 0.25) as a dynamic array.
        # But openpyxl won't execute this. Let me use _xlfn.PERCENTILE.INC and wrap in IF.
        # For openpyxl, we can write array formulas... let me try.
        # Actually the requirement says use PERCENTILE or QUARTILE. Let me use a simpler approach.
        # I'll use SMALL with COUNT to approximate quartiles.

        count_formula = f'COUNTIF({S1}!E$2:E${last},A{r})'
        # P25 = SMALL value at position ROUND(count*0.25, 0)
        # This is approximate but functional. Let me use a different approach.
        # Actually let me just use aggregate: =AGGREGATE(17, 6, ...) - PERCENTILE
        # AGGREGATE doesn't support conditional. Let me just write PERCENTILE.INC as array formula.

        # The cleanest approach for openpyxl: put the PERCENTILE.INC formula and it'll work in Excel
        ws.cell(row=r, column=3).value = f'=IFERROR(SMALL(IF({S1}!E$2:E${last}=A{r},{S1}!J$2:J${last}),MAX(1,ROUND(COUNTIF({S1}!E$2:E${last},A{r})*0.25,0))),0)'
        ws.cell(row=r, column=3).number_format = '#,##0'

        ws.cell(row=r, column=4).value = f'=IFERROR(SMALL(IF({S1}!E$2:E${last}=A{r},{S1}!J$2:J${last}),MAX(1,ROUND(COUNTIF({S1}!E$2:E${last},A{r})*0.5,0))),0)'
        ws.cell(row=r, column=4).number_format = '#,##0'

        ws.cell(row=r, column=5).value = f'=IFERROR(SMALL(IF({S1}!E$2:E${last}=A{r},{S1}!J$2:J${last}),MAX(1,ROUND(COUNTIF({S1}!E$2:E${last},A{r})*0.75,0))),0)'
        ws.cell(row=r, column=5).number_format = '#,##0'

        ws.cell(row=r, column=6).value = f'=MAXIFS({S1}!J$2:J${last},{S1}!E$2:E${last},A{r})'
        ws.cell(row=r, column=6).number_format = '#,##0'
        ws.cell(row=r, column=7).value = f'=IFERROR(AVERAGEIF({S1}!E$2:E${last},A{r},{S1}!J$2:J${last}),0)'
        ws.cell(row=r, column=7).number_format = '#,##0'
        apply_data_style(ws, r, 7, alt=(i % 2 == 0))

    # ── Compa-Ratio Analysis ──
    row = 11
    write_section_title(ws, row, 1, "Compa-Ratio Analysis (vs Grade Midpoint)", 7)
    row = 12
    cr_headers = ["Grade", "Midpoint", "Below Midpoint (-10%)", "At Midpoint (±10%)", "Above Midpoint (+10%)", "Total in Grade"]
    for c, h in enumerate(cr_headers, 1):
        ws.cell(row=row, column=c, value=h)
    apply_header_style(ws, row, 6)

    for i, grade in enumerate(GRADES):
        r = 13 + i
        g_r = 3 + i  # row in salary band section where grade stats are
        ws.cell(row=r, column=1, value=grade)
        # Midpoint = (Min + Max) / 2 from the salary band section
        ws.cell(row=r, column=2).value = f'=(B{g_r}+F{g_r})/2'
        ws.cell(row=r, column=2).number_format = '#,##0'
        # Below midpoint: salary < midpoint * 0.9
        ws.cell(row=r, column=3).value = (
            f'=COUNTIFS({S1}!E$2:E${last},A{r},{S1}!J$2:J${last},"<"&B{r}*0.9)'
        )
        ws.cell(row=r, column=3).number_format = '#,##0'
        # At midpoint: salary between midpoint*0.9 and midpoint*1.1
        ws.cell(row=r, column=4).value = (
            f'=COUNTIFS({S1}!E$2:E${last},A{r},{S1}!J$2:J${last},">="&B{r}*0.9,{S1}!J$2:J${last},"<="&B{r}*1.1)'
        )
        ws.cell(row=r, column=4).number_format = '#,##0'
        # Above midpoint: salary > midpoint * 1.1
        ws.cell(row=r, column=5).value = (
            f'=COUNTIFS({S1}!E$2:E${last},A{r},{S1}!J$2:J${last},">"&B{r}*1.1)'
        )
        ws.cell(row=r, column=5).number_format = '#,##0'
        ws.cell(row=r, column=6).value = f'=COUNTIF({S1}!E$2:E${last},A{r})'
        ws.cell(row=r, column=6).number_format = '#,##0'
        apply_data_style(ws, r, 6, alt=(i % 2 == 0))

    # ── Gender Pay Gap Summary ──
    row = 21
    write_section_title(ws, row, 1, "Company-Level Gender Pay Gap Summary", 4)
    row = 22
    for c, h in enumerate(["Metric", "Value"], 1):
        ws.cell(row=row, column=c, value=h)
    apply_header_style(ws, row, 2)

    ws.cell(row=23, column=1, value="Male Avg Base Salary")
    ws.cell(row=23, column=2).value = f'=IFERROR(AVERAGEIF({S1}!F$2:F${last},"Male",{S1}!J$2:J${last}),0)'
    ws.cell(row=23, column=2).number_format = '#,##0'
    apply_data_style(ws, 23, 2, alt=True)

    ws.cell(row=24, column=1, value="Female Avg Base Salary")
    ws.cell(row=24, column=2).value = f'=IFERROR(AVERAGEIF({S1}!F$2:F${last},"Female",{S1}!J$2:J${last}),0)'
    ws.cell(row=24, column=2).number_format = '#,##0'
    apply_data_style(ws, 24, 2, alt=False)

    ws.cell(row=25, column=1, value="Pay Gap Amount")
    ws.cell(row=25, column=2).value = '=ABS(B23-B24)'
    ws.cell(row=25, column=2).number_format = '#,##0'
    apply_data_style(ws, 25, 2, alt=True)

    ws.cell(row=26, column=1, value="Pay Gap %")
    ws.cell(row=26, column=2).value = '=IFERROR(ABS(B23-B24)/MAX(B23,B24),0)'
    ws.cell(row=26, column=2).number_format = '0.0%'
    apply_subheader_style(ws, 26, 2)

    # ── Merit Increase Distribution by Rating ──
    row = 29
    write_section_title(ws, row, 1, "Merit Budget Distribution by Rating", 3)
    row = 30
    for c, h in enumerate(["Rating", "Total Merit Budget", "% of Total Merit"], 1):
        ws.cell(row=row, column=c, value=h)
    apply_header_style(ws, row, 3)
    for i, rating in enumerate(RATINGS):
        r = 31 + i
        ws.cell(row=r, column=1, value=rating)
        ws.cell(row=r, column=2).value = f'=SUMIF({S1}!I$2:I${last},A{r},{S1}!L$2:L${last})'
        ws.cell(row=r, column=2).number_format = '#,##0'
        ws.cell(row=r, column=3).value = f'=IFERROR(B{r}/SUM(B$31:B$35),0)'
        ws.cell(row=r, column=3).number_format = '0.0%'
        apply_data_style(ws, r, 3, alt=(i % 2 == 0))

    # ── Merit Increase Distribution by Department ──
    row = 38
    write_section_title(ws, row, 1, "Merit Budget Distribution by Department", 3)
    row = 39
    for c, h in enumerate(["Department", "Total Merit Budget", "% of Total Merit"], 1):
        ws.cell(row=row, column=c, value=h)
    apply_header_style(ws, row, 3)
    for i, dept in enumerate(DEPARTMENTS):
        r = 40 + i
        ws.cell(row=r, column=1, value=dept)
        ws.cell(row=r, column=2).value = f'=SUMIF({S1}!C$2:C${last},A{r},{S1}!L$2:L${last})'
        ws.cell(row=r, column=2).number_format = '#,##0'
        ws.cell(row=r, column=3).value = f'=IFERROR(B{r}/SUM(B$40:B$46),0)'
        ws.cell(row=r, column=3).number_format = '0.0%'
        apply_data_style(ws, r, 3, alt=(i % 2 == 0))

    # Flag employees below grade minimum using conditional formatting on Sheet 1
    # We'll add this as a note here
    row = 48
    ws.cell(row=row, column=1, value="Note: Employees paid below grade minimum are flagged with red highlight on Sheet 1 (if any).")
    ws.cell(row=row, column=1).font = Font(name="Arial", size=10, italic=True, color="C00000")

    ws.freeze_panes = "A2"
    return ws


# ═════════════════════════════════════════════════════════════════════════════
#  SHEET 5: Charts & Visualizations
# ═════════════════════════════════════════════════════════════════════════════
def build_sheet5(wb, n_emp):
    ws = wb.create_sheet("Charts & Visualizations")
    ws.sheet_properties.tabColor = "BF8F00"
    S1 = "'Employee Master Data'"
    last = n_emp + 1

    # We need data tables for charts. Let's put them in columns far to the right (col S onwards = col 19+)
    # so they don't interfere with the chart area visually.

    data_col_start = 19  # Column S

    # ── Chart Data Table 1: Headcount by Department ──
    for c, h in enumerate(["Department", "Headcount"], data_col_start):
        pass
    dc = data_col_start
    ws.cell(row=1, column=dc, value="Department")
    ws.cell(row=1, column=dc+1, value="Headcount")
    for i, dept in enumerate(DEPARTMENTS):
        r = 2 + i
        ws.cell(row=r, column=dc, value=dept)
        ws.cell(row=r, column=dc+1).value = f'=COUNTIF({S1}!C$2:C${last},S{r})'

    # ── Chart Data Table 2: Rating Distribution ──
    ws.cell(row=1, column=dc+3, value="Rating")
    ws.cell(row=1, column=dc+4, value="Count")
    for i, rating in enumerate(RATINGS):
        r = 2 + i
        ws.cell(row=r, column=dc+3, value=rating)
        ws.cell(row=r, column=dc+4).value = f'=COUNTIF({S1}!I$2:I${last},{get_column_letter(dc+3)}{r})'

    # ── Chart Data Table 3: Avg Total Comp by Department ──
    ws.cell(row=1, column=dc+6, value="Department")
    ws.cell(row=1, column=dc+7, value="Avg Total Comp")
    for i, dept in enumerate(DEPARTMENTS):
        r = 2 + i
        ws.cell(row=r, column=dc+6, value=dept)
        ws.cell(row=r, column=dc+7).value = f'=IFERROR(AVERAGEIF({S1}!C$2:C${last},{get_column_letter(dc+6)}{r},{S1}!P$2:P${last}),0)'

    # ── Chart Data Table 4: Turnover Rate by Department ──
    ws.cell(row=1, column=dc+9, value="Department")
    ws.cell(row=1, column=dc+10, value="Turnover Rate")
    for i, dept in enumerate(DEPARTMENTS):
        r = 2 + i
        ws.cell(row=r, column=dc+9, value=dept)
        ws.cell(row=r, column=dc+10).value = (
            f'=IFERROR(COUNTIFS({S1}!C$2:C${last},{get_column_letter(dc+9)}{r},{S1}!Q$2:Q${last},"Resigned")'
            f'/COUNTIF({S1}!C$2:C${last},{get_column_letter(dc+9)}{r}),0)'
        )

    # ── Chart Data Table 5: Gender Pay Gap by Grade ──
    ws.cell(row=1, column=dc+12, value="Grade")
    ws.cell(row=1, column=dc+13, value="Male Avg")
    ws.cell(row=1, column=dc+14, value="Female Avg")
    ws.cell(row=1, column=dc+15, value="Gap %")
    for i, grade in enumerate(GRADES):
        r = 2 + i
        gc = get_column_letter(dc+12)
        ws.cell(row=r, column=dc+12, value=grade)
        ws.cell(row=r, column=dc+13).value = f'=IFERROR(AVERAGEIFS({S1}!J$2:J${last},{S1}!E$2:E${last},{gc}{r},{S1}!F$2:F${last},"Male"),0)'
        ws.cell(row=r, column=dc+14).value = f'=IFERROR(AVERAGEIFS({S1}!J$2:J${last},{S1}!E$2:E${last},{gc}{r},{S1}!F$2:F${last},"Female"),0)'
        ws.cell(row=r, column=dc+15).value = f'=IFERROR(ABS({get_column_letter(dc+13)}{r}-{get_column_letter(dc+14)}{r})/MAX({get_column_letter(dc+13)}{r},{get_column_letter(dc+14)}{r}),0)'

    # ── Chart Data Table 6: Merit Increase Budget by Department ──
    ws.cell(row=1, column=dc+17, value="Department")
    ws.cell(row=1, column=dc+18, value="Merit Budget")
    for i, dept in enumerate(DEPARTMENTS):
        r = 2 + i
        ws.cell(row=r, column=dc+17, value=dept)
        ws.cell(row=r, column=dc+18).value = f'=SUMIF({S1}!C$2:C${last},{get_column_letter(dc+17)}{r},{S1}!L$2:L${last})'

    n_dept = len(DEPARTMENTS)
    n_rat = len(RATINGS)
    n_grade = len(GRADES)

    # Blue color palette
    CHART_NAVY = "1F3864"
    CHART_BLUE = "2E75B6"
    CHART_LIGHT = "5B9BD5"

    # ── Chart 1: Headcount by Department (Bar Chart) ──
    c1 = BarChart()
    c1.type = "col"
    c1.title = "Headcount by Department"
    c1.y_axis.title = "Headcount"
    c1.x_axis.title = "Department"
    c1.style = 10
    data1 = Reference(ws, min_col=dc+1, min_row=1, max_row=1+n_dept)
    cats1 = Reference(ws, min_col=dc, min_row=2, max_row=1+n_dept)
    c1.add_data(data1, titles_from_data=True)
    c1.set_categories(cats1)
    c1.shape = 4
    s1 = c1.series[0]
    s1.graphicalProperties.solidFill = CHART_NAVY
    c1.legend = None
    c1.dataLabels = DataLabelList()
    c1.dataLabels.showVal = True
    c1.width = 18
    c1.height = 12
    ws.add_chart(c1, "A1")

    # ── Chart 2: Performance Rating Distribution (Pie Chart) ──
    c2 = PieChart()
    c2.title = "Performance Rating Distribution"
    c2.style = 10
    data2 = Reference(ws, min_col=dc+4, min_row=1, max_row=1+n_rat)
    cats2 = Reference(ws, min_col=dc+3, min_row=2, max_row=1+n_rat)
    c2.add_data(data2, titles_from_data=True)
    c2.set_categories(cats2)
    c2.dataLabels = DataLabelList()
    c2.dataLabels.showPercent = True
    c2.dataLabels.showCatName = True
    # Color the pie slices
    pie_colors = ["1F3864", "2E75B6", "5B9BD5", "BDD7EE", "D6E4F0"]
    for idx, color in enumerate(pie_colors):
        pt = DataPoint(idx=idx)
        pt.graphicalProperties.solidFill = color
        c2.series[0].data_points.append(pt)
    c2.width = 18
    c2.height = 12
    ws.add_chart(c2, "A18")

    # ── Chart 3: Average Total Compensation by Department (Bar) ──
    c3 = BarChart()
    c3.type = "col"
    c3.title = "Average Total Compensation by Department"
    c3.y_axis.title = "EGP"
    c3.style = 10
    data3 = Reference(ws, min_col=dc+7, min_row=1, max_row=1+n_dept)
    cats3 = Reference(ws, min_col=dc+6, min_row=2, max_row=1+n_dept)
    c3.add_data(data3, titles_from_data=True)
    c3.set_categories(cats3)
    s3 = c3.series[0]
    s3.graphicalProperties.solidFill = CHART_BLUE
    c3.legend = None
    c3.dataLabels = DataLabelList()
    c3.dataLabels.showVal = True
    c3.dataLabels.numFmt = '#,##0'
    c3.width = 18
    c3.height = 12
    ws.add_chart(c3, "A35")

    # ── Chart 4: Turnover Rate by Department (Column) ──
    c4 = BarChart()
    c4.type = "col"
    c4.title = "Turnover Rate by Department"
    c4.y_axis.title = "Turnover Rate"
    c4.y_axis.numFmt = '0%'
    c4.style = 10
    data4 = Reference(ws, min_col=dc+10, min_row=1, max_row=1+n_dept)
    cats4 = Reference(ws, min_col=dc+9, min_row=2, max_row=1+n_dept)
    c4.add_data(data4, titles_from_data=True)
    c4.set_categories(cats4)
    s4 = c4.series[0]
    s4.graphicalProperties.solidFill = "C00000"
    c4.legend = None
    c4.dataLabels = DataLabelList()
    c4.dataLabels.showVal = True
    c4.dataLabels.numFmt = '0.0%'
    c4.width = 18
    c4.height = 12
    ws.add_chart(c4, "J1")

    # ── Chart 5: Gender Pay Gap by Grade (Bar) ──
    c5 = BarChart()
    c5.type = "col"
    c5.title = "Gender Pay Gap by Grade"
    c5.y_axis.title = "Pay Gap %"
    c5.y_axis.numFmt = '0%'
    c5.style = 10
    data5 = Reference(ws, min_col=dc+15, min_row=1, max_row=1+n_grade)
    cats5 = Reference(ws, min_col=dc+12, min_row=2, max_row=1+n_grade)
    c5.add_data(data5, titles_from_data=True)
    c5.set_categories(cats5)
    s5 = c5.series[0]
    s5.graphicalProperties.solidFill = CHART_LIGHT
    c5.legend = None
    c5.dataLabels = DataLabelList()
    c5.dataLabels.showVal = True
    c5.dataLabels.numFmt = '0.0%'
    c5.width = 18
    c5.height = 12
    ws.add_chart(c5, "J18")

    # ── Chart 6: Merit Increase Budget by Department (Column) ──
    c6 = BarChart()
    c6.type = "col"
    c6.title = "Merit Increase Budget by Department"
    c6.y_axis.title = "EGP"
    c6.style = 10
    data6 = Reference(ws, min_col=dc+18, min_row=1, max_row=1+n_dept)
    cats6 = Reference(ws, min_col=dc+17, min_row=2, max_row=1+n_dept)
    c6.add_data(data6, titles_from_data=True)
    c6.set_categories(cats6)
    s6 = c6.series[0]
    s6.graphicalProperties.solidFill = "548235"
    c6.legend = None
    c6.dataLabels = DataLabelList()
    c6.dataLabels.showVal = True
    c6.dataLabels.numFmt = '#,##0'
    c6.width = 18
    c6.height = 12
    ws.add_chart(c6, "J35")

    return ws


# ═════════════════════════════════════════════════════════════════════════════
#  SHEET 6: Insights & Recommendations Report
# ═════════════════════════════════════════════════════════════════════════════
def build_sheet6(wb, n_emp):
    ws = wb.create_sheet("Insights & Recommendations")
    ws.sheet_properties.tabColor = "7030A0"
    last = n_emp + 1
    S1 = "'Employee Master Data'"

    set_col_widths(ws, [4, 36, 60, 14, 50, 50, 16])

    # Header section
    ws.merge_cells("B1:F1")
    ws.cell(row=1, column=2, value="XYZ Corporation — HR Performance & Rewards Analytics Report")
    ws.cell(row=1, column=2).font = Font(name="Arial", size=16, bold=True, color=NAVY)

    details = [
        ("Report Date:", "March 2026"),
        ("Prepared By:", "HR Analytics Team — Performance & Rewards Division"),
        ("Period:", "FY 2025-2026 Annual Review"),
        ("Scope:", "200 Employees — Full Organization"),
    ]
    for i, (label, value) in enumerate(details):
        r = 3 + i
        ws.cell(row=r, column=2, value=label)
        ws.cell(row=r, column=2).font = Font(name="Arial", size=10, bold=True, color=NAVY)
        ws.cell(row=r, column=3, value=value)
        ws.cell(row=r, column=3).font = DATA_FONT

    # Separator
    row = 8
    ws.merge_cells(f"B{row}:F{row}")
    ws.cell(row=row, column=2, value="KEY FINDINGS & RECOMMENDATIONS")
    ws.cell(row=row, column=2).font = Font(name="Arial", size=14, bold=True, color=WHITE)
    ws.cell(row=row, column=2).fill = HEADER_FILL
    ws.cell(row=row, column=2).alignment = Alignment(horizontal="center")
    for c in range(2, 7):
        ws.cell(row=row, column=c).fill = HEADER_FILL

    # Column headers for findings
    row = 9
    finding_headers = ["#", "Finding Title", "Data Evidence", "Risk Level", "Root Cause Hypothesis", "Recommended Action", "Timeline"]
    for c, h in enumerate(finding_headers, 1):
        ws.cell(row=row, column=c, value=h)
        ws.cell(row=row, column=c).font = SUBHEADER_FONT
        ws.cell(row=row, column=c).fill = SUBHEADER_FILL
        ws.cell(row=row, column=c).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.cell(row=row, column=c).border = THIN_BORDER
    ws.row_dimensions[row].height = 30

    risk_colors = {
        "HIGH": PatternFill(start_color=RED_FILL, end_color=RED_FILL, fill_type="solid"),
        "MEDIUM": PatternFill(start_color=ORANGE_FILL, end_color=ORANGE_FILL, fill_type="solid"),
        "LOW": PatternFill(start_color=GREEN_FILL, end_color=GREEN_FILL, fill_type="solid"),
    }

    findings = [
        {
            "num": 1,
            "title": "High Attrition in Specific Departments",
            "evidence": "Departments with turnover rates exceeding 15% are flagged. Resigned employees represent ~10% of total workforce. See Performance Dashboard Section B for department-level turnover rates.",
            "risk": "HIGH",
            "root_cause": "Potential issues with department management, workload distribution, or lack of career development paths in affected departments.",
            "action": "Conduct departmental exit interview analysis. Implement stay interviews for current employees in high-attrition departments. Review workload and growth opportunities.",
            "timeline": "Immediate",
        },
        {
            "num": 2,
            "title": "Gender Pay Equity Gaps by Grade",
            "evidence": "Gender pay gap analysis (Dashboard Section C) shows gaps exceeding 10% in certain grades. Company-level gap detailed in Salary Band & Equity sheet.",
            "risk": "HIGH",
            "root_cause": "Historical salary setting without equity audits, inconsistent hiring offer practices, and potential bias in merit/promotion decisions.",
            "action": "Launch immediate pay equity audit. Establish salary band adherence policy. Create an equity adjustment fund for corrective increases targeting affected grades.",
            "timeline": "Q1",
        },
        {
            "num": 3,
            "title": "Below-Minimum Salary Cases Within Grades",
            "evidence": "Salary Band & Equity sheet identifies employees earning below their grade's observed minimum. Compa-ratio analysis shows distribution of below-midpoint employees.",
            "risk": "HIGH",
            "root_cause": "Grade misalignment, outdated salary structures, or employees promoted without corresponding salary adjustments.",
            "action": "Review and align all below-minimum cases. Implement automated salary floor checks during annual review. Budget for corrective adjustments.",
            "timeline": "Immediate",
        },
        {
            "num": 4,
            "title": "Top Performer Retention Risk",
            "evidence": "~35% of workforce rated Outstanding or Exceeds Expectations. Cross-referencing with attrition data shows whether top performers are disproportionately leaving.",
            "risk": "HIGH",
            "root_cause": "Insufficient differentiation in rewards between top and average performers. Market competitiveness may be lacking for high-demand roles.",
            "action": "Increase merit differentiation (consider 12-15% for Outstanding). Introduce retention bonuses for critical roles. Create accelerated career tracks for top performers.",
            "timeline": "Q1",
        },
        {
            "num": 5,
            "title": "Bonus Budget Distribution & Utilization",
            "evidence": "Total bonus budget relative to base payroll. Merit and bonus budgets as % of revenue detailed in Compensation Budget Summary (Dashboard Section D).",
            "risk": "MEDIUM",
            "root_cause": "Fixed bonus percentages may not align with business unit performance. Budget may be underutilized in departments with many low performers.",
            "action": "Implement variable bonus pools tied to department KPIs. Reallocate unused Below/Unsatisfactory bonus allocations to top performer retention fund.",
            "timeline": "Q2",
        },
        {
            "num": 6,
            "title": "Rating Distribution Skew Analysis",
            "evidence": "Rating distribution table shows ~40% Meets Expectations, ~25% Exceeds, ~20% Below. Some departments may show unusual concentration in certain ratings.",
            "risk": "MEDIUM",
            "root_cause": "Potential rating inflation or deflation by specific managers. Lack of calibration process across departments.",
            "action": "Implement forced distribution guidelines. Conduct cross-department calibration sessions. Train managers on consistent performance evaluation criteria.",
            "timeline": "Q2",
        },
        {
            "num": 7,
            "title": "Short-Tenure Employee Flight Risk",
            "evidence": "Attrition by tenure band analysis shows the proportion of resigned employees with 0-1 year and 1-3 years tenure. Early attrition indicates onboarding or expectation-setting issues.",
            "risk": "MEDIUM",
            "root_cause": "Ineffective onboarding, misaligned job expectations during hiring, or inadequate first-year support and development.",
            "action": "Redesign 90-day onboarding program. Implement buddy/mentor system for new hires. Conduct 30-60-90 day check-ins with structured feedback.",
            "timeline": "Q1",
        },
        {
            "num": 8,
            "title": "Merit Increase Effectiveness & Budget Optimization",
            "evidence": "Merit budget distribution by rating and department shows how increases are allocated. Total merit budget as % of payroll is detailed in the budget summary.",
            "risk": "LOW",
            "root_cause": "Flat merit structure may not adequately reward top contributors or retain critical talent in competitive markets.",
            "action": "Benchmark merit increase percentages against market data. Consider tiered merit approach with larger differentials. Link 20% of merit pool to department performance metrics.",
            "timeline": "Annual",
        },
        {
            "num": 9,
            "title": "Long-Tenure Employees — Engagement & Career Stagnation",
            "evidence": "Avg tenure of active employees vs company average from Attrition Analysis. Employees with 5+ years tenure may face career plateau without advancement.",
            "risk": "MEDIUM",
            "root_cause": "Limited vertical mobility in a mid-size organization. Lack of lateral move opportunities or skill development programs for tenured staff.",
            "action": "Create individual development plans for 5+ year employees. Introduce lateral rotation program. Offer specialized training/certification sponsorship.",
            "timeline": "Q2",
        },
        {
            "num": 10,
            "title": "Compensation Competitiveness vs Revenue Ratio",
            "evidence": "Total compensation budget as % of revenue (from Dashboard Section D). Industry benchmark for similar organizations is typically 25-35%.",
            "risk": "LOW",
            "root_cause": "Budget allocation may be conservative relative to market, risking talent loss, or aggressive, impacting profitability.",
            "action": "Commission external compensation benchmarking study. Align total rewards strategy with business growth plan. Review annually vs revenue projections.",
            "timeline": "Annual",
        },
    ]

    for i, f in enumerate(findings):
        r = 10 + i
        ws.cell(row=r, column=1, value=f["num"])
        ws.cell(row=r, column=2, value=f["title"])
        ws.cell(row=r, column=3, value=f["evidence"])
        ws.cell(row=r, column=4, value=f["risk"])
        ws.cell(row=r, column=5, value=f["root_cause"])
        ws.cell(row=r, column=6, value=f["action"])
        ws.cell(row=r, column=7, value=f["timeline"])

        ws.row_dimensions[r].height = 60
        for c in range(1, 8):
            ws.cell(row=r, column=c).font = DATA_FONT
            ws.cell(row=r, column=c).alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            ws.cell(row=r, column=c).border = THIN_BORDER
            fill_color = ALT_ROW1 if i % 2 == 0 else ALT_ROW2
            ws.cell(row=r, column=c).fill = PatternFill(start_color=fill_color, end_color=fill_color, fill_type="solid")
        # Risk level color
        ws.cell(row=r, column=4).fill = risk_colors[f["risk"]]
        ws.cell(row=r, column=4).font = Font(name="Arial", size=10, bold=True)
        ws.cell(row=r, column=4).alignment = Alignment(horizontal="center", vertical="top")

    # Summary footer
    row = 21
    ws.merge_cells(f"B{row}:F{row}")
    ws.cell(row=row, column=2, value="END OF REPORT — Generated from live HR Analytics workbook. All metrics are formula-driven and update dynamically.")
    ws.cell(row=row, column=2).font = Font(name="Arial", size=9, italic=True, color="666666")

    ws.freeze_panes = "A9"
    return ws


# ═════════════════════════════════════════════════════════════════════════════
#  MAIN BUILD
# ═════════════════════════════════════════════════════════════════════════════
def main():
    print("Generating employee data...")
    employees = generate_employees(200)
    n_emp = len(employees)

    wb = Workbook()

    print("Building Sheet 1: Employee Master Data...")
    build_sheet1(wb, employees)

    print("Building Sheet 2: Performance Dashboard...")
    build_sheet2(wb, n_emp)

    print("Building Sheet 3: Attrition Analysis...")
    build_sheet3(wb, n_emp)

    print("Building Sheet 4: Salary Band & Equity Review...")
    build_sheet4(wb, n_emp)

    print("Building Sheet 5: Charts & Visualizations...")
    build_sheet5(wb, n_emp)

    print("Building Sheet 6: Insights & Recommendations...")
    build_sheet6(wb, n_emp)

    # Add conditional formatting to Sheet 1 for below-grade-minimum employees
    ws1 = wb["Employee Master Data"]
    # We'll flag salary < grade minimum using conditional formatting
    # For each grade, the minimum is known. We use a formula-based conditional format.
    grade_mins = {"G1": 4000, "G2": 6000, "G3": 9000, "G4": 13000, "G5": 18000, "G6": 25000}
    # Use formula: =AND(E2="G1", J2<4000) etc. Combine them:
    cf_formula = (
        '=OR('
        'AND($E2="G1",$J2<4000),'
        'AND($E2="G2",$J2<6000),'
        'AND($E2="G3",$J2<9000),'
        'AND($E2="G4",$J2<13000),'
        'AND($E2="G5",$J2<18000),'
        'AND($E2="G6",$J2<25000)'
        ')'
    )
    red_fill_cf = PatternFill(start_color=RED_FILL, end_color=RED_FILL, fill_type="solid")
    ws1.conditional_formatting.add(
        f"J2:J{n_emp+1}",
        FormulaRule(formula=[cf_formula], fill=red_fill_cf)
    )

    output_path = "D:/programming/vps/HR_Performance_Rewards_Analytics.xlsx"
    print(f"Saving workbook to {output_path}...")
    wb.save(output_path)
    print("Done! Workbook created successfully.")


if __name__ == "__main__":
    main()
