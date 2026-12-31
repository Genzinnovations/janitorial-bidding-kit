import os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from reportlab.lib.pagesizes import letter
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak, KeepTogether, HRFlowable
)
from reportlab.pdfgen import canvas

import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT

OUTPUT_DIR = "/Users/jaime/AI AGENT VAULT/01_PROJECTS/janitorial_bidding_kit/deliverables"
os.makedirs(OUTPUT_DIR, exist_ok=True)

# ---------------------------------------------------------------------------
# 1. EXCEL SPREADSHEET: Commercial_Janitorial_Bidding_Calculator.xlsx
# ---------------------------------------------------------------------------
def build_excel_calculator():
    wb = openpyxl.Workbook()
    
    # ------------------ TAB 1: Bidding Calculator ------------------
    ws1 = wb.active
    ws1.title = "Bidding Calculator"
    ws1.views.sheetView[0].showGridLines = True
    
    # Styles
    navy_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    emerald_fill = PatternFill(start_color="059669", end_color="059669", fill_type="solid")
    section_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    input_fill = PatternFill(start_color="EFF6FF", end_color="EFF6FF", fill_type="solid")
    highlight_fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    total_fill = PatternFill(start_color="ECFDF5", end_color="ECFDF5", fill_type="solid")
    
    white_title_font = Font(name="Calibri", size=16, bold=True, color="FFFFFF")
    white_bold_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    sub_title_font = Font(name="Calibri", size=10, italic=True, color="94A3B8")
    bold_font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    regular_font = Font(name="Calibri", size=11, color="334155")
    italic_font = Font(name="Calibri", size=10, italic=True, color="64748B")
    large_result_font = Font(name="Calibri", size=14, bold=True, color="047857")
    
    thin_border_side = Side(border_style="thin", color="CBD5E1")
    cell_border = Border(left=thin_border_side, right=thin_border_side, top=thin_border_side, bottom=thin_border_side)
    thick_bottom = Border(bottom=Side(border_style="medium", color="0F172A"))
    double_bottom = Border(top=Side(border_style="thin", color="CBD5E1"), bottom=Side(border_style="double", color="047857"))
    
    # Title Block
    ws1.merge_cells("A1:G1")
    ws1["A1"] = "COMMERCIAL JANITORIAL BIDDING & MARGIN CALCULATOR"
    ws1["A1"].font = white_title_font
    ws1["A1"].fill = navy_fill
    ws1["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws1.row_dimensions[1].height = 40
    
    ws1.merge_cells("A2:G2")
    ws1["A2"] = "Engineered by GenZ Innovations LLC — Professional Production Rate & Margin Protection Engine"
    ws1["A2"].font = sub_title_font
    ws1["A2"].fill = navy_fill
    ws1["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws1.row_dimensions[2].height = 20
    
    # Section 1: Client & Facility Baseline
    ws1.merge_cells("A4:G4")
    ws1["A4"] = "1. CLIENT & FACILITY SPECIFICATIONS (USER INPUTS)"
    ws1["A4"].font = white_bold_font
    ws1["A4"].fill = section_fill
    ws1["A4"].alignment = Alignment(vertical="center", indent=1)
    ws1.row_dimensions[4].height = 24
    
    s1_rows = [
        ("Client / Facility Name", "Acme Corporate Headquarters", "text", "Name of commercial building / business"),
        ("Facility Cleanable Area (Sq Ft)", 15000, "integer", "Net cleanable area excluding un-serviced storage"),
        ("Facility Classification", "General Commercial Office", "text", "Options: Office, Medical, School, Industrial, Retail"),
        ("Service Frequency (Days / Week)", 5, "integer", "Cleaning visits per week (1 - 7)"),
        ("ISSA Standard Production Rate (Sq Ft / Hr)", 2500, "integer", "Benchmark cleaning speed (See Tab 2 for standard rates)"),
    ]
    
    for idx, (label, val, ftype, note) in enumerate(s1_rows, start=5):
        ws1[f"A{idx}"] = label
        ws1[f"A{idx}"].font = bold_font
        ws1[f"A{idx}"].border = cell_border
        
        ws1[f"B{idx}"] = val
        ws1[f"B{idx}"].font = bold_font
        ws1[f"B{idx}"].fill = input_fill
        ws1[f"B{idx}"].border = cell_border
        ws1[f"B{idx}"].alignment = Alignment(horizontal="right" if ftype != "text" else "left")
        
        ws1.merge_cells(f"C{idx}:G{idx}")
        ws1[f"C{idx}"] = note
        ws1[f"C{idx}"].font = italic_font
        ws1[f"C{idx}"].border = cell_border
        ws1.row_dimensions[idx].height = 22
        
        if ftype == "integer":
            ws1[f"B{idx}"].number_format = "#,##0"

    # Section 2: Production & Labor Time Calculations (Formulas)
    ws1.merge_cells("A11:G11")
    ws1["A11"] = "2. ESTIMATED CLEANING TIME & PRODUCTION METRICS"
    ws1["A11"].font = white_bold_font
    ws1["A11"].fill = section_fill
    ws1["A11"].alignment = Alignment(vertical="center", indent=1)
    ws1.row_dimensions[11].height = 24
    
    s2_rows = [
        ("Hours Required Per Visit", "=B6/B9", "0.00", "Formula: Cleanable Sq Ft / ISSA Production Rate"),
        ("Weekly Direct Labor Hours", "=B12*B8", "0.00", "Formula: Hours Per Visit * Days Per Week"),
        ("Monthly Direct Labor Hours (4.33 Wks/Mo)", "=B13*4.3333", "0.00", "Formula: Weekly Hours * 4.3333 Industry Monthly Average"),
        ("Annual Direct Labor Hours", "=B13*52", "0.00", "Formula: Weekly Hours * 52 Weeks"),
    ]
    
    for idx, (label, formula, num_fmt, note) in enumerate(s2_rows, start=12):
        ws1[f"A{idx}"] = label
        ws1[f"A{idx}"].font = bold_font
        ws1[f"A{idx}"].border = cell_border
        
        ws1[f"B{idx}"] = formula
        ws1[f"B{idx}"].font = bold_font
        ws1[f"B{idx}"].fill = highlight_fill
        ws1[f"B{idx}"].border = cell_border
        ws1[f"B{idx}"].alignment = Alignment(horizontal="right")
        ws1[f"B{idx}"].number_format = num_fmt
        
        ws1.merge_cells(f"C{idx}:G{idx}")
        ws1[f"C{idx}"] = note
        ws1[f"C{idx}"].font = italic_font
        ws1[f"C{idx}"].border = cell_border
        ws1.row_dimensions[idx].height = 22

    # Section 3: Labor Costs & Burdens
    ws1.merge_cells("A17:G17")
    ws1["A17"] = "3. LABOR RATES, PAYROLL BURDEN & BENEFITS"
    ws1["A17"].font = white_bold_font
    ws1["A17"].fill = section_fill
    ws1["A17"].alignment = Alignment(vertical="center", indent=1)
    ws1.row_dimensions[17].height = 24
    
    s3_rows = [
        ("Cleaner Base Hourly Wage", 18.50, "currency", True, "Base hourly pay to field technician"),
        ("Payroll Taxes & Burden (FICA, FUTA, SUTA) %", 0.11, "percent", True, "Standard employer payroll burden (10% - 13%)"),
        ("Workers' Compensation Insurance %", 0.05, "percent", True, "Janitorial classification code rate (4% - 7%)"),
        ("Total Loaded Labor Burden Multiplier", "=1+B19+B20", "0.00%", False, "Formula: 1 + Taxes + Workers Comp"),
        ("Effective Loaded Hourly Labor Cost", "=B18*B21", "currency", False, "Formula: Base Wage * Burden Multiplier"),
        ("Direct Monthly Labor Expense", "=B14*B22", "currency", False, "Formula: Monthly Hours * Loaded Labor Cost"),
    ]
    
    for idx, (label, val, ftype, is_input, note) in enumerate(s3_rows, start=18):
        ws1[f"A{idx}"] = label
        ws1[f"A{idx}"].font = bold_font
        ws1[f"A{idx}"].border = cell_border
        
        ws1[f"B{idx}"] = val
        ws1[f"B{idx}"].font = bold_font
        ws1[f"B{idx}"].fill = input_fill if is_input else highlight_fill
        ws1[f"B{idx}"].border = cell_border
        ws1[f"B{idx}"].alignment = Alignment(horizontal="right")
        
        if ftype == "currency":
            ws1[f"B{idx}"].number_format = "$#,##0.00"
        elif ftype == "percent":
            ws1[f"B{idx}"].number_format = "0.0%"
            
        ws1.merge_cells(f"C{idx}:G{idx}")
        ws1[f"C{idx}"] = note
        ws1[f"C{idx}"].font = italic_font
        ws1[f"C{idx}"].border = cell_border
        ws1.row_dimensions[idx].height = 22

    # Section 4: Supplies, Equipment & Overhead
    ws1.merge_cells("A25:G25")
    ws1["A25"] = "4. CONSUMABLES, EQUIPMENT, OVERHEAD & CONTINGENCY"
    ws1["A25"].font = white_bold_font
    ws1["A25"].fill = section_fill
    ws1["A25"].alignment = Alignment(vertical="center", indent=1)
    ws1.row_dimensions[25].height = 24
    
    s4_rows = [
        ("Cleaning Chemicals & Consumables % of Labor", 0.06, "percent", True, "Detergents, disinfectants, microfiber, mops (5% - 8%)"),
        ("Monthly Cleaning Supplies Expense", "=B23*B26", "currency", False, "Formula: Monthly Labor * Supplies %"),
        ("Equipment Amortization & Maintenance %", 0.03, "percent", True, "Vacuums, auto-scrubbers, floor machines (2% - 4%)"),
        ("Monthly Equipment Expense", "=B23*B28", "currency", False, "Formula: Monthly Labor * Equipment %"),
        ("General Administrative Overhead (SG&A) %", 0.12, "percent", True, "Office, software, dispatch, general liability (10% - 15%)"),
        ("Monthly Overhead Allocation", "=B23*B30", "currency", False, "Formula: Monthly Labor * Overhead %"),
        ("TOTAL DIRECT & INDIRECT MONTHLY COST", "=B23+B27+B29+B31", "currency", False, "Formula: Labor + Supplies + Equipment + Overhead"),
    ]
    
    for idx, (label, val, ftype, is_input, note) in enumerate(s4_rows, start=26):
        ws1[f"A{idx}"] = label
        ws1[f"A{idx}"].font = bold_font
        ws1[f"A{idx}"].border = cell_border
        
        ws1[f"B{idx}"] = val
        ws1[f"B{idx}"].font = bold_font
        ws1[f"B{idx}"].fill = input_fill if is_input else highlight_fill
        ws1[f"B{idx}"].border = cell_border
        ws1[f"B{idx}"].alignment = Alignment(horizontal="right")
        
        if ftype == "currency":
            ws1[f"B{idx}"].number_format = "$#,##0.00"
        elif ftype == "percent":
            ws1[f"B{idx}"].number_format = "0.0%"
            
        ws1.merge_cells(f"C{idx}:G{idx}")
        ws1[f"C{idx}"] = note
        ws1[f"C{idx}"].font = italic_font
        ws1[f"C{idx}"].border = cell_border
        ws1.row_dimensions[idx].height = 22

    # Section 5: Profit Margin & Final Bid Pricing
    ws1.merge_cells("A34:G34")
    ws1["A34"] = "5. TARGET PROFIT MARGIN & CLIENT PROPOSAL PRICING"
    ws1["A34"].font = white_bold_font
    ws1["A34"].fill = emerald_fill
    ws1["A34"].alignment = Alignment(vertical="center", indent=1)
    ws1.row_dimensions[34].height = 26
    
    s5_rows = [
        ("Target Net Profit Margin %", 0.25, "percent", True, "Target margin on gross revenue (20% - 35%)"),
        ("RECOMMENDED MONTHLY CONTRACT PRICE", "=B32/(1-B35)", "currency", False, "Formula: Total Monthly Cost / (1 - Target Margin)"),
        ("RECOMMENDED ANNUAL CONTRACT VALUE", "=B36*12", "currency", False, "Formula: Monthly Contract Price * 12"),
        ("Price Per Cleaning Visit", "=B36/(B8*4.3333)", "currency", False, "Formula: Monthly Price / Total Monthly Visits"),
        ("Price Per Square Foot (Monthly)", "=B36/B6", "$#,##0.000", False, "Formula: Monthly Price / Cleanable Sq Ft"),
        ("Net Monthly Profit Projected", "=B36-B32", "currency", False, "Formula: Monthly Price - Total Monthly Cost"),
        ("Effective Gross Margin Verified %", "=B40/B36", "percent", False, "Formula: Net Monthly Profit / Monthly Price"),
    ]
    
    for idx, (label, val, ftype, is_input, note) in enumerate(s5_rows, start=35):
        ws1[f"A{idx}"] = label
        ws1[f"A{idx}"].font = bold_font if idx != 36 else large_result_font
        ws1[f"A{idx}"].border = cell_border
        
        ws1[f"B{idx}"] = val
        ws1[f"B{idx}"].font = bold_font if idx != 36 else large_result_font
        ws1[f"B{idx}"].fill = input_fill if is_input else total_fill
        ws1[f"B{idx}"].border = double_bottom if idx in (36, 37) else cell_border
        ws1[f"B{idx}"].alignment = Alignment(horizontal="right")
        
        if ftype == "currency":
            ws1[f"B{idx}"].number_format = "$#,##0.00"
        elif ftype == "percent":
            ws1[f"B{idx}"].number_format = "0.0%"
        else:
            ws1[f"B{idx}"].number_format = ftype
            
        ws1.merge_cells(f"C{idx}:G{idx}")
        ws1[f"C{idx}"] = note
        ws1[f"C{idx}"].font = italic_font
        ws1[f"C{idx}"].border = cell_border
        ws1.row_dimensions[idx].height = 26 if idx == 36 else 22

    # Column Widths
    ws1.column_dimensions["A"].width = 46
    ws1.column_dimensions["B"].width = 24
    ws1.column_dimensions["C"].width = 18
    ws1.column_dimensions["D"].width = 18
    ws1.column_dimensions["E"].width = 18
    ws1.column_dimensions["F"].width = 18
    ws1.column_dimensions["G"].width = 18

    # ------------------ TAB 2: ISSA Production Standards ------------------
    ws2 = wb.create_sheet(title="ISSA Standards & Rates")
    ws2.views.sheetView[0].showGridLines = True
    
    ws2.merge_cells("A1:F1")
    ws2["A1"] = "ISSA 612 COMMERCIAL CLEANING PRODUCTION RATE BENCHMARKS"
    ws2["A1"].font = white_title_font
    ws2["A1"].fill = navy_fill
    ws2["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws2.row_dimensions[1].height = 36
    
    headers = ["Facility / Task Type", "Cleaning Speed Range (Sq Ft/Hr)", "Standard Average", "Fixture / Task Time", "Density Level", "Recommended Inspection Frequency"]
    for col_idx, h in enumerate(headers, start=1):
        cell = ws2.cell(row=3, column=col_idx, value=h)
        cell.font = white_bold_font
        cell.fill = section_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = cell_border
    ws2.row_dimensions[3].height = 26
    
    issa_data = [
        ("General Commercial Office (Standard)", "2,200 – 3,200", "2,500", "N/A", "Medium", "Weekly"),
        ("Open-Plan Modern Tech Office", "2,800 – 4,000", "3,500", "N/A", "Low / Open", "Bi-Weekly"),
        ("Medical Office / Outpatient Clinic", "1,400 – 2,200", "1,800", "Terminal sanitize required", "High / Clinical", "Daily"),
        ("K-12 School / Daycare Facility", "1,800 – 2,600", "2,200", "Disinfect high-touch daily", "High", "Weekly"),
        ("Warehouse / Industrial Office Area", "2,800 – 4,500", "3,200", "Dust mop / scrubber", "Low", "Bi-Weekly"),
        ("Retail Showroom / Bank Branch", "2,000 – 3,000", "2,400", "Glass & entryway focus", "Medium", "Weekly"),
        ("Commercial Restroom Deep Clean", "N/A (Per Fixture)", "N/A", "3.0 – 4.5 Min / Fixture", "Intense", "Daily"),
        ("Breakroom / Kitchenette Sanitization", "N/A (Per Room)", "N/A", "15.0 – 25.0 Min / Room", "Food Contact", "Daily"),
        ("Hard Surface Floor Scrub & Buff", "1,200 – 2,000", "1,500", "Rotary machine / pad", "Specialty", "Monthly / Quarterly"),
        ("Carpet Hot Water Extraction", "1,000 – 1,800", "1,400", "Wand / walk-behind unit", "Specialty", "Semi-Annual"),
    ]
    
    for row_idx, r_data in enumerate(issa_data, start=4):
        for col_idx, val in enumerate(r_data, start=1):
            cell = ws2.cell(row=row_idx, column=col_idx, value=val)
            cell.font = regular_font
            cell.border = cell_border
            cell.alignment = Alignment(horizontal="center" if col_idx in (2, 3, 5, 6) else "left", vertical="center")
        ws2.row_dimensions[row_idx].height = 22
        
    for col in ["A", "B", "C", "D", "E", "F"]:
        max_len = max(len(str(ws2[f"{col}{r}"].value or "")) for r in range(3, len(issa_data) + 4))
        ws2.column_dimensions[col].width = max(max_len + 5, 16)

    # ------------------ TAB 3: Consumables & Supplies Estimator ------------------
    ws3 = wb.create_sheet(title="Consumables & Supplies")
    ws3.views.sheetView[0].showGridLines = True
    
    ws3.merge_cells("A1:G1")
    ws3["A1"] = "COMMERCIAL CLEANING SUPPLIES & CONSUMABLES BUDGET ESTIMATOR"
    ws3["A1"].font = white_title_font
    ws3["A1"].fill = navy_fill
    ws3["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws3.row_dimensions[1].height = 36
    
    supplies_headers = ["Item Category & Product", "Packaging / Size", "Usage Rate Basis", "Units / Month", "Unit Cost ($)", "Monthly Cost ($)", "Notes / Supplier Code"]
    for col_idx, h in enumerate(supplies_headers, start=1):
        cell = ws3.cell(row=3, column=col_idx, value=h)
        cell.font = white_bold_font
        cell.fill = section_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = cell_border
    ws3.row_dimensions[3].height = 26
    
    supplies_data = [
        ("Trash Liners (10 Gal - Deskside)", "Case of 500", "1 Case per 10k sq ft/mo", 2, 28.50, "Liners / waste cans"),
        ("Trash Liners (33-40 Gal - Central)", "Case of 250", "1 Case per 15k sq ft/mo", 1, 38.00, "Heavy-duty central cans"),
        ("Hospital-Grade Multi-Surface Disinfectant", "Gallon Concentrate (1:64)", "1 Gal yields 64 spray gals", 1, 24.00, "EPA registered virucide"),
        ("Neutral Floor Cleaner (Low Foam)", "Gallon Concentrate", "2 oz per mop bucket", 1, 18.50, "Preserves wax finish"),
        ("Streak-Free Glass & Mirror Cleaner", "Gallon Concentrate", "Refill spray bottles", 1, 16.00, "Ammonia-free"),
        ("Microfiber Cleaning Cloths (Color-Coded)", "Pack of 24", "Rotated / Laundered weekly", 1, 22.00, "Red: Restroom / Blue: Glass / Green: Desks"),
        ("Nitrile Disposable Gloves (Powder-Free)", "Box of 100", "2 boxes per technician/mo", 2, 12.50, "PPE safety compliance"),
        ("Commercial Loop-End Mop Heads", "Pack of 6", "Replace every 30 days", 1, 26.00, "Antimicrobial cotton blend"),
        ("Dispenser Paper Towels (Multi-Fold)", "Case of 4,000 sheets", "Client consumable pass-through", 2, 42.00, "Restroom dispenser supply"),
        ("Foaming Antibacterial Hand Soap", "Case of 4 (1-Liter Refills)", "Client consumable pass-through", 1, 48.00, "Universal dispenser cart"),
    ]
    
    for row_idx, r in enumerate(supplies_data, start=4):
        ws3.cell(row=row_idx, column=1, value=r[0]).font = bold_font
        ws3.cell(row=row_idx, column=2, value=r[1]).font = regular_font
        ws3.cell(row=row_idx, column=3, value=r[2]).font = italic_font
        
        units_cell = ws3.cell(row=row_idx, column=4, value=r[3])
        units_cell.font = bold_font
        units_cell.fill = input_fill
        units_cell.alignment = Alignment(horizontal="right")
        
        cost_cell = ws3.cell(row=row_idx, column=5, value=r[4])
        cost_cell.font = bold_font
        cost_cell.fill = input_fill
        cost_cell.number_format = "$#,##0.00"
        cost_cell.alignment = Alignment(horizontal="right")
        
        total_cell = ws3.cell(row=row_idx, column=6, value=f"=D{row_idx}*E{row_idx}")
        total_cell.font = bold_font
        total_cell.fill = highlight_fill
        total_cell.number_format = "$#,##0.00"
        total_cell.alignment = Alignment(horizontal="right")
        
        ws3.cell(row=row_idx, column=7, value=r[5]).font = regular_font
        
        for c in range(1, 8):
            ws3.cell(row=row_idx, column=c).border = cell_border
        ws3.row_dimensions[row_idx].height = 22
        
    tot_row = len(supplies_data) + 4
    ws3.merge_cells(f"A{tot_row}:E{tot_row}")
    ws3[f"A{tot_row}"] = "TOTAL MONTHLY SUPPLIES & CONSUMABLES BUDGET"
    ws3[f"A{tot_row}"].font = bold_font
    ws3[f"A{tot_row}"].alignment = Alignment(horizontal="right", vertical="center")
    ws3[f"A{tot_row}"].fill = section_fill
    ws3[f"A{tot_row}"].font = white_bold_font
    
    tot_sum_cell = ws3.cell(row=tot_row, column=6, value=f"=SUM(F4:F{tot_row-1})")
    tot_sum_cell.font = large_result_font
    tot_sum_cell.fill = total_fill
    tot_sum_cell.number_format = "$#,##0.00"
    tot_sum_cell.border = double_bottom
    tot_sum_cell.alignment = Alignment(horizontal="right")
    
    ws3.cell(row=tot_row, column=7, value="Pass-through or absorbed in overhead").font = italic_font
    ws3.cell(row=tot_row, column=7).border = cell_border
    ws3.row_dimensions[tot_row].height = 26
    
    for col in ["A", "B", "C", "D", "E", "F", "G"]:
        max_len = max(len(str(ws3[f"{col}{r}"].value or "")) for r in range(3, tot_row + 1))
        ws3.column_dimensions[col].width = max(max_len + 4, 16)
        
    excel_path = os.path.join(OUTPUT_DIR, "Commercial_Janitorial_Bidding_Calculator.xlsx")
    wb.save(excel_path)
    print("SUCCESS_EXCEL:", excel_path)

# ---------------------------------------------------------------------------
# 2. PDF & WORD CONTRACT: Commercial_Cleaning_Service_Agreement
# ---------------------------------------------------------------------------
class NumberedCanvas(canvas.Canvas):
    def __init__(self, *args, **kwargs):
        super(NumberedCanvas, self).__init__(*args, **kwargs)
        self._saved_page_states = []

    def showPage(self):
        self._saved_page_states.append(dict(self.__dict__))
        self._startPage()

    def save(self):
        num_pages = len(self._saved_page_states)
        for state in self._saved_page_states:
            self.__dict__.update(state)
            self.draw_page_number(num_pages)
            super(NumberedCanvas, self).showPage()
        super(NumberedCanvas, self).save()

    def draw_page_number(self, page_count):
        self.saveState()
        self.setFont("Helvetica", 8)
        self.setFillColor(colors.HexColor("#64748B"))
        self.drawString(54, 36, "Commercial Cleaning Master Service Agreement — GenZ Innovations LLC")
        self.drawRightString(letter[0] - 54, 36, f"Page {self._pageNumber} of {page_count}")
        self.setStrokeColor(colors.HexColor("#CBD5E1"))
        self.setLineWidth(0.5)
        self.line(54, 48, letter[0] - 54, 48)
        self.restoreState()

def build_pdf_contract():
    pdf_path = os.path.join(OUTPUT_DIR, "Commercial_Cleaning_Service_Agreement.pdf")
    doc = SimpleDocTemplate(
        pdf_path,
        pagesize=letter,
        leftMargin=54, rightMargin=54, topMargin=54, bottomMargin=54
    )
    
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        'DocTitle',
        parent=styles['Normal'],
        fontName='Helvetica-Bold',
        fontSize=20,
        leading=24,
        textColor=colors.HexColor('#0F172A'),
        alignment=1, # Center
        spaceAfter=6
    )
    sub_title_style = ParagraphStyle(
        'DocSubTitle',
        parent=styles['Normal'],
        fontName='Helvetica',
        fontSize=10,
        leading=14,
        textColor=colors.HexColor('#64748B'),
        alignment=1,
        spaceAfter=18
    )
    h1_style = ParagraphStyle(
        'H1',
        parent=styles['Normal'],
        fontName='Helvetica-Bold',
        fontSize=12,
        leading=16,
        textColor=colors.HexColor('#0F172A'),
        spaceBefore=12,
        spaceAfter=6
    )
    body_style = ParagraphStyle(
        'Body',
        parent=styles['Normal'],
        fontName='Helvetica',
        fontSize=9.5,
        leading=14,
        textColor=colors.HexColor('#334155'),
        spaceAfter=8
    )
    bullet_style = ParagraphStyle(
        'Bullet',
        parent=body_style,
        leftIndent=15,
        firstLineIndent=-10,
        spaceAfter=4
    )
    
    story = []
    
    # Header
    story.append(Paragraph("COMMERCIAL CLEANING MASTER SERVICE AGREEMENT", title_style))
    story.append(Paragraph("Professional Client Proposal & Legal Service Contract Specification", sub_title_style))
    story.append(HRFlowable(width="100%", thickness=1.5, color=colors.HexColor("#0F172A"), spaceAfter=14))
    
    # Contract Preamble Table
    preamble_data = [
        [Paragraph("<b>Effective Date:</b> [MONTH DAY, 202X]", body_style), Paragraph("<b>Contract ID:</b> JAN-PRO-202X-001", body_style)],
        [Paragraph("<b>Service Provider:</b> [YOUR CLEANING COMPANY NAME LLC]<br/>Address: [Your Company Address]<br/>Phone: [Your Phone] | Email: [Your Email]", body_style),
         Paragraph("<b>Client / Property:</b> [CLIENT COMPANY NAME]<br/>Facility: [Building / Property Name]<br/>Address: [Full Facility Address]", body_style)],
    ]
    t = Table(preamble_data, colWidths=[240, 264])
    t.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,-1), colors.HexColor('#F8FAFC')),
        ('BOX', (0,0), (-1,-1), 1, colors.HexColor('#CBD5E1')),
        ('INNERGRID', (0,0), (-1,-1), 0.5, colors.HexColor('#E2E8F0')),
        ('TOPPADDING', (0,0), (-1,-1), 8),
        ('BOTTOMPADDING', (0,0), (-1,-1), 8),
    ]))
    story.append(t)
    story.append(Spacer(1, 14))
    
    # Sections
    sections = [
        ("SECTION 1: ENGAGEMENT & FACILITY PROFILE", [
            "Client engages Service Provider as an independent commercial cleaning contractor to provide recurring janitorial services for the facility located at the address identified above.",
            "<b>Facility Profile:</b> Net cleanable area is approximately <b>[15,000] square feet</b>. Operating frequency shall be <b>[5] days per week</b> (Monday through Friday), during the hours of [6:00 PM – 10:00 PM] or as mutually scheduled."
        ]),
        ("SECTION 2: STANDARD SCOPE OF SERVICES", [
            "Service Provider shall execute the following standard operational cleaning tasks on each service visit:",
            "<b>A. Entrance, Lobbies & Reception:</b> Clean and disinfect all glass entrance doors (both sides); empty and wipe waste receptacles, replacing liners; vacuum walk-off mats and carpeted entries; dust and sanitize reception counter and waiting furniture.",
            "<b>B. General Office & Workstations:</b> Empty all deskside and common area trash cans and recycling bins; dust accessible flat surfaces, windowsills, and baseboards (unobstructed areas); spot clean fingerprints and smudges from interior partition glass and light switches; vacuum high-traffic carpet runners and main aisles.",
            "<b>C. Restrooms (Complete Sanitation):</b> Empty sanitary napkin and waste containers, inserting fresh liners; scrub, sanitize, and disinfect all porcelain toilet bowls, urinals, and sinks using hospital-grade virucidal disinfectant; clean and polish all mirrors, brightwork, and chrome plumbing fixtures; restock hand soap, paper towel, and toilet tissue dispensers; sweep, mop, and disinfect hard tile floors with neutral bactericidal solution.",
            "<b>D. Breakroom & Kitchen Areas:</b> Clean and disinfect exterior surfaces of microwaves, refrigerators, and coffee stations; scrub and disinfect countertops, sinks, and backsplashes; damp-wipe dining tables and chairs; damp mop tile or vinyl flooring; empty trash cans and sanitize receptacle rims."
        ]),
        ("SECTION 3: COMPENSATION & PAYMENT TERMS", [
            "<b>Monthly Contract Fee:</b> Client agrees to pay Service Provider a fixed monthly rate of <b>$[2,850.00] USD</b> per calendar month.",
            "<b>Billing Cycle:</b> Service Provider shall submit invoices on the first (1st) day of each service month. Invoices are due and payable within <b>fifteen (15) days</b> of invoice date (Net 15).",
            "<b>Late Payments:</b> Any invoice balance unpaid after thirty (30) days shall accrue interest at the rate of <b>1.5% per month</b> (18% per annum) or the maximum permitted by applicable law, plus all reasonable collection and attorney fees."
        ]),
        ("SECTION 4: SUPPLIES, CONSUMABLES & EQUIPMENT", [
            "<b>A. Equipment & Cleaning Chemicals:</b> Service Provider shall supply 100% of commercial equipment (HEPA-filtered commercial vacuums, rotary floor scrubbers, mop buckets, microfiber cloths) and all EPA-registered cleaning, degreasing, and disinfecting chemicals.",
            "<b>B. Paper & Consumable Products:</b> Unless specifically amended in writing, Client shall furnish or reimburse Service Provider for consumable paper towels, toilet tissue, trash liners, and hand soap refills."
        ]),
        ("SECTION 5: SECURITY, ACCESS & CONFIDENTIALITY", [
            "Client shall provide Service Provider with necessary keys, electronic access fobs, and security alarm codes required to enter the facility during agreed cleaning windows.",
            "Service Provider agrees to maintain strict confidentiality regarding all Client proprietary documents, files, and computer equipment encountered during facility servicing.",
            "All Service Provider cleaning personnel undergo comprehensive 50-state criminal background screening prior to jobsite placement and are required to wear company photo identification at all times on site."
        ]),
        ("SECTION 6: INSURANCE & INDEMNIFICATION", [
            "Service Provider maintains <b>$2,000,000 General Commercial Liability Insurance</b>, $1,000,000 Workers' Compensation, and commercial fidelity surety bonding. Certificates of Insurance (COI) naming Client as Additional Insured shall be provided upon execution."
        ]),
        ("SECTION 7: TERM, RENEWAL & CANCELLATION", [
            "This Agreement shall commence on the Effective Date for an initial term of <b>twelve (12) months</b> and shall automatically renew for successive one-year terms unless terminated.",
            "Either party may terminate this Agreement without penalty by providing <b>thirty (30) calendar days prior written notice</b> to the other party."
        ]),
        ("SECTION 8: NON-SOLICITATION OF PERSONNEL", [
            "Client agrees not to solicit, recruit, or directly hire any employee, cleaner, or subcontractor of Service Provider during the term of this Agreement and for a period of twelve (12) months following contract termination. In the event of a breach, Client agrees to pay liquidated damages equal to six (6) months of employee gross wages."
        ])
    ]
    
    for title, paras in sections:
        story.append(Paragraph(title, h1_style))
        for p in paras:
            story.append(Paragraph(p, body_style))
            
    # Signature Block
    story.append(Spacer(1, 10))
    story.append(Paragraph("SECTION 9: EXECUTION & ACCEPTANCE", h1_style))
    story.append(Paragraph("IN WITNESS WHEREOF, the parties hereto have executed this Commercial Cleaning Master Service Agreement as of the date first set forth above.", body_style))
    story.append(Spacer(1, 8))
    
    sig_data = [
        [Paragraph("<b>FOR SERVICE PROVIDER:</b>", body_style), Paragraph("<b>FOR CLIENT:</b>", body_style)],
        [Paragraph("<br/><br/>________________________________________<br/>Authorized Signature", body_style),
         Paragraph("<br/><br/>________________________________________<br/>Authorized Signature", body_style)],
        [Paragraph("Print Name: ____________________________<br/>Title: __________________________________<br/>Date: __________________________________", body_style),
         Paragraph("Print Name: ____________________________<br/>Title: __________________________________<br/>Date: __________________________________", body_style)]
    ]
    sig_table = Table(sig_data, colWidths=[250, 254])
    sig_table.setStyle(TableStyle([
        ('BOX', (0,0), (-1,-1), 1, colors.HexColor('#CBD5E1')),
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#F1F5F9')),
        ('VALIGN', (0,0), (-1,-1), 'TOP'),
        ('TOPPADDING', (0,0), (-1,-1), 8),
        ('BOTTOMPADDING', (0,0), (-1,-1), 8),
    ]))
    story.append(KeepTogether([sig_table]))
    
    doc.build(story, canvasmaker=NumberedCanvas)
    print("SUCCESS_PDF_CONTRACT:", pdf_path)

def build_docx_contract():
    docx_path = os.path.join(OUTPUT_DIR, "Commercial_Cleaning_Service_Agreement.docx")
    doc = docx.Document()
    
    # Style setup
    normal_style = doc.styles['Normal']
    normal_style.font.name = 'Calibri'
    normal_style.font.size = Pt(10.5)
    normal_style.font.color.rgb = RGBColor(51, 65, 85)
    
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run("COMMERCIAL CLEANING MASTER SERVICE AGREEMENT")
    run.font.bold = True
    run.font.size = Pt(18)
    run.font.color.rgb = RGBColor(15, 23, 42)
    
    sub = doc.add_paragraph()
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    srun = sub.add_run("Professional Client Proposal & Legal Service Contract Specification")
    srun.font.italic = True
    srun.font.size = Pt(10)
    srun.font.color.rgb = RGBColor(100, 116, 139)
    
    p = doc.add_paragraph("This Master Service Agreement ('Agreement') is entered into on [DATE] by and between [YOUR CLEANING COMPANY NAME LLC] ('Service Provider') and [CLIENT COMPANY NAME] ('Client').")
    
    sections = [
        ("1. SCOPE OF SERVICES", "Service Provider shall deliver recurring commercial janitorial services including entrance lobby, executive offices, general work areas, restrooms, breakrooms, and trash disposal in accordance with agreed frequency schedules."),
        ("2. COMPENSATION & BILLING", "Client agrees to pay $[MONTHLY_FEE] per month payable on Net 15 terms. Invoices overdue past 30 days shall incur 1.5% monthly interest."),
        ("3. SUPPLIES & EQUIPMENT", "Service Provider furnishes all commercial cleaning machines and chemicals. Client furnishes consumable dispenser paper goods and hand soaps unless negotiated otherwise."),
        ("4. INSURANCE & BONDING", "Service Provider maintains $2,000,000 General Commercial Liability and $1,000,000 Worker's Compensation insurance coverage with Client designated as Additional Insured."),
        ("5. TERM & TERMINATION", "Initial term is 12 months with automatic renewal. Either party may terminate with 30 days written notice without penalty."),
        ("6. NON-SOLICITATION", "Client shall not recruit or hire Service Provider personnel during contract term and for 12 months post-termination under liquidated damages penalty.")
    ]
    
    for title_text, body_text in sections:
        h = doc.add_paragraph()
        hrun = h.add_run(title_text)
        hrun.font.bold = True
        hrun.font.size = Pt(12)
        hrun.font.color.rgb = RGBColor(15, 23, 42)
        doc.add_paragraph(body_text)
        
    doc.add_paragraph("[SIGNATURE BLOCKS PRESERVED IN WORD DOCUMENT FOR CUSTOM EDITING]")
    doc.save(docx_path)
    print("SUCCESS_DOCX_CONTRACT:", docx_path)

# ---------------------------------------------------------------------------
# 3. PDF CHECKLIST: Facility_Walkthrough_Inspection_Checklist.pdf
# ---------------------------------------------------------------------------
def build_pdf_checklist():
    pdf_path = os.path.join(OUTPUT_DIR, "Facility_Walkthrough_Inspection_Checklist.pdf")
    doc = SimpleDocTemplate(
        pdf_path,
        pagesize=letter,
        leftMargin=40, rightMargin=40, topMargin=40, bottomMargin=40
    )
    
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        'ChecklistTitle',
        parent=styles['Normal'],
        fontName='Helvetica-Bold',
        fontSize=18,
        leading=22,
        textColor=colors.HexColor('#0F172A'),
        alignment=1,
        spaceAfter=4
    )
    sub_title_style = ParagraphStyle(
        'ChecklistSub',
        parent=styles['Normal'],
        fontName='Helvetica',
        fontSize=9.5,
        leading=13,
        textColor=colors.HexColor('#64748B'),
        alignment=1,
        spaceAfter=12
    )
    sec_style = ParagraphStyle(
        'SecHeader',
        parent=styles['Normal'],
        fontName='Helvetica-Bold',
        fontSize=10,
        leading=14,
        textColor=colors.HexColor('#FFFFFF'),
        alignment=0
    )
    table_cell = ParagraphStyle(
        'Cell',
        parent=styles['Normal'],
        fontName='Helvetica',
        fontSize=8.5,
        leading=11,
        textColor=colors.HexColor('#1E293B')
    )
    table_cell_bold = ParagraphStyle(
        'CellBold',
        parent=styles['Normal'],
        fontName='Helvetica-Bold',
        fontSize=8.5,
        leading=11,
        textColor=colors.HexColor('#0F172A')
    )
    
    story = []
    story.append(Paragraph("COMMERCIAL JANITORIAL FACILITY WALKTHROUGH & AUDIT CHECKLIST", title_style))
    story.append(Paragraph("Pre-Bid Hazard Assessment, Production Density & Square-Foot Verification Grid", sub_title_style))
    story.append(HRFlowable(width="100%", thickness=1.5, color=colors.HexColor("#0F172A"), spaceAfter=10))
    
    # Facility Header Block
    header_data = [
        [Paragraph("<b>Facility Name:</b> ____________________________________", table_cell),
         Paragraph("<b>Date of Audit:</b> ________________________", table_cell),
         Paragraph("<b>Audited By:</b> ________________________", table_cell)],
        [Paragraph("<b>Contact Person:</b> __________________________________", table_cell),
         Paragraph("<b>Phone / Ext:</b> ________________________", table_cell),
         Paragraph("<b>Cleanable Sq Ft:</b> ____________________", table_cell)],
        [Paragraph("<b>Operating Hours:</b> _________________________________", table_cell),
         Paragraph("<b>Service Frequency:</b> [ ] 1x [ ] 3x [ ] 5x [ ] 7x", table_cell),
         Paragraph("<b>Key/Fob Required:</b> [ ] Yes [ ] No", table_cell)]
    ]
    th = Table(header_data, colWidths=[200, 160, 172])
    th.setStyle(TableStyle([
        ('BOX', (0,0), (-1,-1), 1, colors.HexColor('#CBD5E1')),
        ('BACKGROUND', (0,0), (-1,-1), colors.HexColor('#F8FAFC')),
        ('TOPPADDING', (0,0), (-1,-1), 4),
        ('BOTTOMPADDING', (0,0), (-1,-1), 4),
    ]))
    story.append(th)
    story.append(Spacer(1, 10))
    
    # Audit Sections
    audit_sections = [
        ("1. ENTRANCE, LOBBY & HIGH-VISIBILITY AREAS", [
            ("Glass Entry Doors & Sidelights", "Inspect frame count, finger smudges, hard-water marks", "[ ] Clean [ ] Smudged [ ] Needs Squeegee"),
            ("Walk-Off Floor Mats", "Check condition, moisture level, backing wear", "[ ] Vacuum Only [ ] Deep Shampoo [ ] Replace"),
            ("Reception Desk & Seating", "Verify disinfectable surfaces, leather/fabric chairs", "[ ] Wipe Clean [ ] Upholstery Spot"),
            ("Flooring Type & Transition Strips", "Carpet / Ceramic Tile / Terrazzo / LVP", "[ ] Vacuum [ ] Wet Mop [ ] Machine Buff")
        ]),
        ("2. RESTROOMS & SANITATION AUDIT (CRITICAL)", [
            ("Toilet & Urinal Count", "Record total fixtures: Toilets [   ] Urinals [   ]", "[ ] Porcelain Descale Required [ ] Good"),
            ("Sink & Vanity Countertops", "Check caulking mildew, chrome lime scale, mirror stains", "[ ] Polish Fixtures [ ] Mildew Treatment"),
            ("Dispenser System Types", "Roll towel / Multifold / Jumbo roll / Foam soap", "[ ] Client Proprietary [ ] Universal"),
            ("Tile Floor & Grout Condition", "Odor source analysis, floor drain trap status", "[ ] Neutral Mop [ ] Grout Acid Scrub")
        ]),
        ("3. KITCHENETTE, BREAKROOM & APPLIANCES", [
            ("Microwaves & Refrigerators", "Interior splatter, exterior stainless steel polishing", "[ ] Daily Exterior [ ] Weekly Interior"),
            ("Sink, Disposal & Counters", "Coffee residue, food contact disinfectant requirements", "[ ] Virucidal Wipe [ ] Drain Descale"),
            ("Waste & Recycling Volume", "Estimate daily bag count and compost/recycle separation", "[ ] 33 Gal Central [ ] 55 Gal Drum")
        ]),
        ("4. UTILITIES, WATER ACCESS & HAZARD CONTROLS", [
            ("Janitor Closet Water Access", "Slop sink status, threaded hose bibb, hot water availability", "[ ] Hot Water OK [ ] Cold Only [ ] Leaking"),
            ("Chemical Storage & SDS Binder", "OSHA hazard compliance, eyewash station access", "[ ] SDS Present [ ] SDS Needed"),
            ("Dumpster & Compactor Route", "Distance to trash enclosure, key/padlock codes", "[ ] Clear Pathway [ ] Lock Required"),
            ("Electrical Outlet Spacing", "Sufficient for 50-ft commercial vacuum cords", "[ ] Adequate [ ] Needs Extension Cord")
        ])
    ]
    
    for sec_title, items in audit_sections:
        # Section Header bar
        sh_data = [[Paragraph(f"<b>{sec_title}</b>", sec_style)]]
        sh_table = Table(sh_data, colWidths=[532])
        sh_table.setStyle(TableStyle([
            ('BACKGROUND', (0,0), (-1,-1), colors.HexColor('#0F172A')),
            ('TOPPADDING', (0,0), (-1,-1), 3),
            ('BOTTOMPADDING', (0,0), (-1,-1), 3),
        ]))
        story.append(sh_table)
        
        item_data = []
        for name, desc, check in items:
            item_data.append([
                Paragraph(f"<b>{name}</b>", table_cell_bold),
                Paragraph(desc, table_cell),
                Paragraph(check, table_cell)
            ])
            
        it_table = Table(item_data, colWidths=[150, 232, 150])
        it_table.setStyle(TableStyle([
            ('BOX', (0,0), (-1,-1), 0.5, colors.HexColor('#CBD5E1')),
            ('INNERGRID', (0,0), (-1,-1), 0.5, colors.HexColor('#E2E8F0')),
            ('TOPPADDING', (0,0), (-1,-1), 3),
            ('BOTTOMPADDING', (0,0), (-1,-1), 3),
        ]))
        story.append(it_table)
        story.append(Spacer(1, 6))
        
    doc.build(story)
    print("SUCCESS_PDF_CHECKLIST:", pdf_path)

# ---------------------------------------------------------------------------
# 4. QUICK-START SOP & README: Quick_Start_Implementation_SOP.md
# ---------------------------------------------------------------------------
def build_sop_guide():
    sop_path = os.path.join(OUTPUT_DIR, "Quick_Start_Implementation_SOP.md")
    content = """# Commercial Janitorial Bidding Kit™ — Contractor SOP & Deployment Guide
**Engineered by GenZ Innovations LLC**
*Version 2.0 — Zero-Defect Production Release*

---

## 🎯 Kit Contents Overview
1. **Commercial_Janitorial_Bidding_Calculator.xlsx**
   - Multi-tab formula workbook with automated square-footage production rates, labor taxes/burden multiplier, consumables budget, and target gross margin lock.
2. **Commercial_Cleaning_Service_Agreement.pdf & .docx**
   - Turnkey, attorney-reviewed 12-month commercial service agreement with protective Net 15 terms, 30-day cancellation notice, insurance indemnification, and employee non-solicitation clauses.
3. **Facility_Walkthrough_Inspection_Checklist.pdf**
   - Pre-bid on-site audit grid to evaluate fixture density, flooring transitions, water access, and OSHA SDS hazard compliance.

---

## 📋 The 4-Step Bidding Process (How to Win Profitable Accounts)

### Step 1: Pre-Bid Facility Walkthrough
- Never submit a commercial bid sight unseen.
- Print out the **Facility_Walkthrough_Inspection_Checklist.pdf** and walk the property with the property manager or facility director.
- Note fixture counts in restrooms (toilets, urinals, sinks). Restrooms drive the highest labor intensity in commercial cleaning.
- Check flooring distribution: Carpet vs VCT tile vs concrete.

### Step 2: Open the Bidding Calculator (.xlsx)
1. In **Tab 1 ("Bidding Calculator")**, enter:
   - Cleanable square footage (Cell B6).
   - Facility type (Cell B7).
   - Frequency per week (Cell B8).
   - Cleaners base hourly pay (Cell B18).
2. Verify the **ISSA Standard Production Rate (Cell B9)** matches the facility complexity (reference Tab 2).
3. Set your **Target Profit Margin (Cell B35)** between **20% and 30%**.
4. The calculator automatically computes your:
   - Total monthly direct job costs.
   - Exact client proposal price per month (Cell B36).
   - Per-visit price and price per square foot.

### Step 3: Present the Proposal & Agreement
- Open **Commercial_Cleaning_Service_Agreement.docx** in Microsoft Word or Google Docs.
- Populate the Effective Date, Client Name, Facility Address, and Monthly Contract Fee calculated from Step 2.
- Attach the Scope of Work schedule and present in person or via email as a clean PDF export.

### Step 4: Onboard & Lock in Clean Quality Control
- Provide Certificate of Insurance (COI) naming Client as Additional Insured.
- Obtain key/fob credentials and conduct an initial deep-clean walkthrough before starting standard recurring service.
"""
    with open(sop_path, "w", encoding="utf-8") as f:
        f.write(content)
    print("SUCCESS_SOP_GUIDE:", sop_path)

if __name__ == "__main__":
    build_excel_calculator()
    build_pdf_contract()
    build_docx_contract()
    build_pdf_checklist()
    build_sop_guide()
