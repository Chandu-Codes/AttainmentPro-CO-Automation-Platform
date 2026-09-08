import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.chart import BarChart, Reference, Series
from openpyxl.chart.series import SeriesLabel
import apps.core.excel_utils

def apply_thin_borders(cell):
    thin_side = Side(style='thin', color='B0B0B0')
    cell.border = Border(top=thin_side, bottom=thin_side, left=thin_side, right=thin_side)

def style_range(sheet, cell_range, font=None, alignment=None, fill=None, border=None):
    """
    Applies styling to a range of cells (useful for merged ranges where openpyxl 
    only styles the top-left cell by default).
    """
    for row in sheet[cell_range]:
        for cell in row:
            if font:
                cell.font = font
            if alignment:
                cell.alignment = alignment
            if fill:
                cell.fill = fill
            if border:
                cell.border = border

def write_excel_report(config, students, output_path, exact_match=True):
    wb = openpyxl.Workbook()
    
    # ----------------------------------------------------
    # SHEET 1: CONSOLIDATED REPORT (59-COLUMN LAYOUT)
    # ----------------------------------------------------
    sheet1 = wb.active
    sheet1.title = "1"
    sheet1.views.sheetView[0].showGridLines = True
    sheet1._formula_values = {}
    cache1 = sheet1._formula_values
    
    N = len(students)
    LAST_ROW = 13 + N
    summary_row = LAST_ROW + 3
    
    # Enable full calculation on load
    wb.calculation.fullCalcOnLoad = True
    
    # Stylings
    font_title = Font(name="Times New Roman", size=12, bold=True)
    font_header_large = Font(name="Times New Roman", size=9, bold=True)
    font_header_small = Font(name="Times New Roman", size=8, bold=True)
    font_header_co = Font(name="Times New Roman", size=9, bold=True)
    font_student_text = Font(name="Calibri", size=11)
    font_student_id = Font(name="Calibri", size=12)
    font_math_text = Font(name="Times New Roman", size=9)
    font_bold_math_text = Font(name="Times New Roman", size=9, bold=True)
    font_red_text = Font(name="Calibri", size=11, color="FF0000")
    
    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_left = Alignment(horizontal="left", vertical="center")
    
    thin_side = Side(style='thin', color='808080')
    border_thin = Border(top=thin_side, bottom=thin_side, left=thin_side, right=thin_side)
    
    medium_side = Side(style='medium', color='000000')
    border_medium = Border(top=medium_side, bottom=medium_side, left=medium_side, right=medium_side)
    
    # Set Metadata rows (1-4)
    sheet1.merge_cells("A1:BG1")
    sheet1["A1"] = config.college_name
    style_range(sheet1, "A1:BG1", font=font_title, alignment=align_center)
    sheet1.row_dimensions[1].height = 20.25
    
    sheet1.merge_cells("A2:BG2")
    sheet1["A2"] = config.college_address
    style_range(sheet1, "A2:BG2", font=Font(name="Times New Roman", size=10), alignment=align_center)
    sheet1.row_dimensions[2].height = 21.0
    
    sheet1.merge_cells("A3:BG3")
    sheet1["A3"] = config.department
    style_range(sheet1, "A3:BG3", font=Font(name="Times New Roman", size=12, bold=True), alignment=align_center)
    sheet1.row_dimensions[3].height = 20.4
    
    sheet1.merge_cells("A4:BG4")
    sheet1["A4"] = config.regulation
    style_range(sheet1, "A4:BG4", font=Font(name="Times New Roman", size=10, bold=True), alignment=align_center)
    sheet1.row_dimensions[4].height = 15.75
    
    # Metadata rows (5-7) matching reference layout
    # Row 5: A5:B5 Course label, E5:H5 Course Name, K5:M5 Student count label, N5 Student Count
    sheet1.merge_cells("A5:B5")
    sheet1["A5"] = "Name of the Course:"
    sheet1["A5"].font = Font(name="Times New Roman", size=11, bold=True)
    sheet1["A5"].alignment = align_left
    
    sheet1.merge_cells("E5:H5")
    sheet1["E5"] = config.course_name
    sheet1["E5"].font = Font(name="Times New Roman", size=11)
    sheet1["E5"].alignment = align_left
    
    sheet1.merge_cells("K5:M5")
    sheet1["K5"] = "Total Number of Students:"
    sheet1["K5"].font = Font(name="Times New Roman", size=11, bold=True)
    sheet1["K5"].alignment = align_left
    
    sheet1["N5"] = int(N)
    sheet1["N5"].font = Font(name="Times New Roman", size=11)
    sheet1["N5"].alignment = align_left
    
    # Row 6: A6:B6 Course code label, E6:H6 Course Code, K6:M6 Academic year label, N6:O6 Academic Year
    sheet1.merge_cells("A6:B6")
    sheet1["A6"] = "Course Code:"
    sheet1["A6"].font = Font(name="Times New Roman", size=11, bold=True)
    sheet1["A6"].alignment = align_left
    
    sheet1.merge_cells("E6:H6")
    sheet1["E6"] = config.course_code
    sheet1["E6"].font = Font(name="Times New Roman", size=11)
    sheet1["E6"].alignment = align_left
    
    sheet1.merge_cells("K6:M6")
    sheet1["K6"] = "Academic Year: "
    sheet1["K6"].font = Font(name="Times New Roman", size=11, bold=True)
    sheet1["K6"].alignment = align_left
    
    sheet1.merge_cells("N6:O6")
    sheet1["N6"] = config.academic_year
    sheet1["N6"].font = Font(name="Times New Roman", size=11)
    sheet1["N6"].alignment = align_left
    
    # Row 7: A7:B7 Year/Sem label, E7:H7 Year/Sem, K7:M7 Faculty label, N7:O7 Faculty Name
    sheet1.merge_cells("A7:B7")
    sheet1["A7"] = "Year & Semester:"
    sheet1["A7"].font = Font(name="Times New Roman", size=11, bold=True)
    sheet1["A7"].alignment = align_left
    
    sheet1.merge_cells("E7:H7")
    sheet1["E7"] = config.year_semester
    sheet1["E7"].font = Font(name="Times New Roman", size=11)
    sheet1["E7"].alignment = align_left
    
    sheet1.row_dimensions[5].height = 15.0
    sheet1.row_dimensions[6].height = 15.0
    sheet1.row_dimensions[7].height = 13.5
    
    # ----------------------------------------------------
    # HEADERS ROW 8 to 12
    # ----------------------------------------------------
    # Row 8 Sections
    sheet1.merge_cells("J8:AG8")
    sheet1["J8"] = "Continuous Internal Evaluation (CIE)"
    style_range(sheet1, "J8:AG8", font=font_header_large, alignment=align_center, border=border_thin)
    
    sheet1.merge_cells("AH8:AM8")
    sheet1["AH8"] = "Semester End Examination (SEE)"
    style_range(sheet1, "AH8:AM8", font=font_header_large, alignment=align_center, border=border_thin)
    
    co_headers = [
        ("AN8:AQ8", "CO1"), ("AR8:AU8", "CO2"), ("AV8:AY8", "CO3"), ("AZ8:BC8", "CO4"), ("BD8:BG8", "CO5")
    ]
    for r_range, co_name in co_headers:
        sheet1.merge_cells(r_range)
        sheet1[r_range.split(":")[0]] = co_name
        style_range(sheet1, r_range, font=font_header_large, alignment=align_center, border=border_thin)
        
    sheet1.row_dimensions[8].height = 15.75
    
    # Merge vertical headers (Row 9 to 12)
    vert_headers = [
        ("A9:A12", "S. No"), ("B9:B12", "Hall Ticket.No"), ("C9:C12", "Student Name"),
        ("D9:D12", "Average of MID I and MID II"), ("E9:E12", "MID I"), ("F9:F12", "MID II"),
        ("G9:G12", "Average of Mids"), ("H9:H12", "Mid marks scaled down to 30 marks"), ("I9:I12", "End Semester"),
        ("U9:U12", "TM"), ("AG9:AG12", "TM"), ("AM9:AM12", "TM")
    ]
    for r_range, val in vert_headers:
        sheet1.merge_cells(r_range)
        top_cell = sheet1[r_range.split(":")[0]]
        top_cell.value = val
        style_range(sheet1, r_range, font=font_header_co, alignment=align_center, border=border_thin)
        
    # Question sub-headers Row 9
    sheet1.merge_cells("J9:T9")
    sheet1["J9"] = "MID I Examination"
    style_range(sheet1, "J9:T9", font=font_header_co, alignment=align_center, border=border_thin)
    
    sheet1.merge_cells("V9:AF9")
    sheet1["V9"] = "MID II Examination"
    style_range(sheet1, "V9:AF9", font=font_header_co, alignment=align_center, border=border_thin)
    
    sheet1.merge_cells("AH9:AL10")
    sheet1["AH9"] = "PART B (70 M)"
    style_range(sheet1, "AH9:AL10", font=font_header_co, alignment=align_center, border=border_thin)
    
    # CO grid sub-headers (Row 9-12)
    co_grids = ["AN", "AO", "AP", "AQ", "AR", "AS", "AT", "AU", "AV", "AW", "AX", "AY", "AZ", "BA", "BB", "BC", "BD", "BE", "BF", "BG"]
    co_grid_labels = {
        "AN": "MID", "AO": "SEE", "AP": "TS", "AQ": "AW",
        "AR": "MID", "AS": "SEE", "AT": "TS", "AU": "AW",
        "AV": "MID", "AW": "SEE", "AX": "TS", "AY": "AW",
        "AZ": "MID", "BA": "SEE", "BB": "TS", "BC": "AW",
        "BD": "MID", "BE": "SEE", "BF": "TS", "BG": "AW",
    }
    for col_let in co_grids:
        r_range = f"{col_let}9:{col_let}12"
        sheet1.merge_cells(r_range)
        sheet1[f"{col_let}9"] = co_grid_labels[col_let]
        style_range(sheet1, r_range, font=font_header_co, alignment=align_center, border=border_thin)
        
    sheet1.row_dimensions[9].height = 18.75
    
    # Row 10 Objective/Subjective/Assignment merges
    row10_merges = [
        ("J10:L10", "Objective (20 M)"), ("M10:Q10", "Subjective (25 M)"), ("R10:T10", "Assignment (5M)  "),
        ("V10:X10", "Objective (20 M)"), ("Y10:AC10", "Subjective (25 M)"), ("AD10:AF10", "Assignment (5M)  ")
    ]
    for r_range, val in row10_merges:
        sheet1.merge_cells(r_range)
        sheet1[r_range.split(":")[0]] = val
        style_range(sheet1, r_range, font=font_header_co, alignment=align_center, border=border_thin)
        
    sheet1.row_dimensions[10].height = 24.0
    
    # Row 11 Question Numbers
    row11_vals = {
        "J": "Q1to 8", "K": "Q9 to 16", "L": "Q17 to 20", "M": "Q1", "N": "Q2", "O": "Q3", "P": "Q4", "Q": "Q5", "R": "1,2", "S": "3,4", "T": 5,
        "V": "Q1to 8", "W": "Q9 to 16", "X": "Q17 to 20", "Y": "Q1", "Z": "Q2", "AA": "Q3", "AB": "Q4", "AC": "Q5", "AD": 1, "AE": "2,3", "AF": "4,5",
        "AH": "Q1", "AI": "Q2", "AJ": "Q3", "AK": "Q4", "AL": "Q5"
    }
    for col_let, val in row11_vals.items():
        cell = sheet1[f"{col_let}11"]
        cell.value = val
        cell.font = font_header_small
        cell.alignment = align_center
        cell.border = border_thin
        
    for c in range(1, 60):
        cell = sheet1.cell(row=11, column=c)
        if not cell.border or cell.border.top is None:
            cell.border = border_thin
            
    sheet1.row_dimensions[11].height = 14.25
    
    # Row 12 CO mapping labels
    row12_vals = {
        "J": "C01", "K": "C02", "L": "C03", "M": "C01", "N": "C01", "O": "C02", "P": "C02", "Q": "C03", "R": "C01", "S": "C02", "T": "C03",
        "V": "C03", "W": "C04", "X": "C05", "Y": "C03", "Z": "C04", "AA": "C04", "AB": "C05", "AC": "C05", "AD": "C03", "AE": "C04", "AF": "C05",
        "AH": "C01", "AI": "C02", "AJ": "C03", "AK": "CO4", "AL": "CO5"
    }
    for col_let, val in row12_vals.items():
        cell = sheet1[f"{col_let}12"]
        cell.value = val
        cell.font = font_header_small
        cell.alignment = align_center
        cell.border = border_thin
        
    for c in range(1, 60):
        cell = sheet1.cell(row=12, column=c)
        if not cell.border or cell.border.top is None:
            cell.border = border_thin
            
    sheet1.row_dimensions[12].height = 19.5
    
    # ----------------------------------------------------
    # ROW 13: MAX MARKS & FORMULAS ROW
    # ----------------------------------------------------
    sheet1["D13"] = 40
    sheet1["D13"].font = font_header_co
    sheet1["D13"].alignment = align_center
    sheet1["D13"].border = border_thin
    
    sheet1["E13"] = 50
    sheet1["E13"].font = font_header_co
    sheet1["E13"].alignment = align_center
    sheet1["E13"].border = border_thin
    
    sheet1["F13"] = 50
    sheet1["F13"].font = font_header_co
    sheet1["F13"].alignment = align_center
    sheet1["F13"].border = border_thin
    
    sheet1["G13"] = "=AVERAGE(E13,F13)"
    sheet1["G13"].font = font_header_co
    sheet1["G13"].alignment = align_center
    sheet1["G13"].border = border_thin
    
    sheet1["H13"] = "=G13*0.6"
    sheet1["H13"].font = font_header_co
    sheet1["H13"].alignment = align_center
    sheet1["H13"].border = border_thin
    
    sheet1["I13"] = 70
    sheet1["I13"].font = font_header_co
    sheet1["I13"].alignment = align_center
    sheet1["I13"].border = border_thin
    
    # J13 to T13 (MID I Q Max)
    mid1_max_vals = [8, 8, 4, 5, 5, 5, 5, 5, 2, 2, 1]
    for idx, val in enumerate(mid1_max_vals):
        col_let = openpyxl.utils.get_column_letter(10 + idx)
        cell = sheet1[f"{col_let}13"]
        cell.value = val
        cell.font = font_header_co
        cell.alignment = align_center
        cell.border = border_thin
        
    sheet1["U13"] = "=J13+K13+L13+M13+N13+O13+P13+Q13+R13+S13+T13"
    sheet1["U13"].font = font_header_co
    sheet1["U13"].alignment = align_center
    sheet1["U13"].border = border_thin
    
    # V13 to AF13 (MID II Q Max)
    mid2_max_vals = [4, 8, 8, 5, 5, 5, 5, 5, 1, 2, 2]
    for idx, val in enumerate(mid2_max_vals):
        col_let = openpyxl.utils.get_column_letter(22 + idx)
        cell = sheet1[f"{col_let}13"]
        cell.value = val
        cell.font = font_header_co
        cell.alignment = align_center
        cell.border = border_thin
        
    sheet1["AG13"] = "=SUM(V13:AF13)"
    sheet1["AG13"].font = font_header_co
    sheet1["AG13"].alignment = align_center
    sheet1["AG13"].border = border_thin
    
    # AH13 to AL13 (SEE Q Max)
    see_max_vals = [14, 14, 14, 14, 14]
    for idx, val in enumerate(see_max_vals):
        col_let = openpyxl.utils.get_column_letter(34 + idx)
        cell = sheet1[f"{col_let}13"]
        cell.value = val
        cell.font = font_header_co
        cell.alignment = align_center
        cell.border = border_thin
        
    sheet1["AM13"] = "=SUM(AH13:AL13)"
    sheet1["AM13"].font = font_header_co
    sheet1["AM13"].alignment = align_center
    sheet1["AM13"].border = border_thin
    
    # Row 13 CO grids formulas & max marks
    row13_co_defs = [
        ("AN", "=J13+M13+N13+R13", "AO", "=AH13", "AP", 100, "AQ", "=IF((AP13>=60),3,IF(AND(AP13<60,AP13>=50),2,IF(AP13<50,1)))"),
        ("AR", "=K13+O13+P13+S13", "AS", "=AI13", "AT", 100, "AU", "=IF((AT13>=60),3,IF(AND(AT13<60,AT13>=50),2,IF(AT13<50,1)))"),
        ("AV", "=L13+Q13+T13+V13+Y13+AD13", "AW", "=AJ13", "AX", 100, "AY", "=IF((AX13>=60),3,IF(AND(AX13<60,AX13>=50),2,IF(AX13<50,1)))"),
        ("AZ", "=W13+Z13+AA13+AE13", "BA", "=AK13", "BB", 100, "BC", "=IF((BB13>=60),3,IF(AND(BB13<60,BB13>=50),2,IF(BB13<50,1)))"),
        ("BD", "=X13+AB13+AC13+AF13", "BE", "=AL13", "BF", 100, "BG", "=IF((BF13>=60),3,IF(AND(BF13<60,BF13>=50),2,IF(BF13<50,1)))"),
    ]
    for c_mid, f_mid, c_see, f_see, c_ts, v_ts, c_aw, f_aw in row13_co_defs:
        sheet1[f"{c_mid}13"] = f_mid
        sheet1[f"{c_see}13"] = f_see
        sheet1[f"{c_ts}13"] = v_ts
        sheet1[f"{c_aw}13"] = f_aw
        for c_let in (c_mid, c_see, c_ts, c_aw):
            sheet1[f"{c_let}13"].font = font_header_co
            sheet1[f"{c_let}13"].alignment = align_center
            sheet1[f"{c_let}13"].border = border_thin
            
    # Cache Row 13 formula values for Protected View
    cache1["G13"] = 50
    cache1["H13"] = 30
    cache1["U13"] = 50
    cache1["AG13"] = 50
    cache1["AM13"] = 70
    cache1["AN13"] = 20
    cache1["AO13"] = 14
    cache1["AQ13"] = 3
    cache1["AR13"] = 20
    cache1["AS13"] = 14
    cache1["AU13"] = 3
    cache1["AV13"] = 20
    cache1["AW13"] = 14
    cache1["AY13"] = 3
    cache1["AZ13"] = 20
    cache1["BA13"] = 14
    cache1["BC13"] = 3
    cache1["BD13"] = 20
    cache1["BE13"] = 14
    cache1["BG13"] = 3
            
    for c in range(1, 60):
        cell = sheet1.cell(row=13, column=c)
        if not cell.border or cell.border.top is None:
            cell.border = border_thin

    # ----------------------------------------------------
    # STUDENT DATA ROWS (14 onwards)
    # ----------------------------------------------------
    co_ts_lists = [[] for _ in range(5)]
    co_aw_lists = [[] for _ in range(5)]
    for idx, s in enumerate(students):
        r = 14 + idx
        
        # Col A: S. No
        sheet1.cell(row=r, column=1, value=s["sno"]).font = font_student_text
        sheet1.cell(row=r, column=1).alignment = align_center
        sheet1.cell(row=r, column=1).border = border_thin
        
        # Col B: Hall Ticket.No
        sheet1.cell(row=r, column=2, value=s["hall_ticket_no"]).font = font_student_id
        sheet1.cell(row=r, column=2).alignment = align_center
        sheet1.cell(row=r, column=2).border = border_thin
        
        # Col C: Student Name
        st_name = s.get("student_name", "")
        sheet1.cell(row=r, column=3, value=st_name if st_name else None).font = font_student_text
        sheet1.cell(row=r, column=3).alignment = align_left if st_name else align_center
        sheet1.cell(row=r, column=3).border = border_thin
        
        # Col D: Average of MID I and MID II (blank)
        sheet1.cell(row=r, column=4, value=None).font = font_student_text
        sheet1.cell(row=r, column=4).alignment = align_center
        sheet1.cell(row=r, column=4).border = border_thin
        
        # Col E: MID I Total
        sheet1.cell(row=r, column=5, value=s["mid1"]).font = font_student_text
        sheet1.cell(row=r, column=5).alignment = align_center
        sheet1.cell(row=r, column=5).border = border_thin
        
        # Col F: MID II Total
        sheet1.cell(row=r, column=6, value=s["mid2"]).font = font_student_text
        sheet1.cell(row=r, column=6).alignment = align_center
        sheet1.cell(row=r, column=6).border = border_thin
        
        # Col G: Average of Mids (Formula: Raw unrounded average)
        sheet1.cell(row=r, column=7, value=f"=AVERAGE(E{r},F{r})").font = font_math_text
        sheet1.cell(row=r, column=7).alignment = align_center
        sheet1.cell(row=r, column=7).border = border_thin
        
        # Col H: Mid marks scaled down to 30 marks (Formula: Raw unrounded scaled)
        sheet1.cell(row=r, column=8, value=f"=G{r}*0.6").font = font_math_text
        sheet1.cell(row=r, column=8).alignment = align_center
        sheet1.cell(row=r, column=8).border = border_thin
        
        # Col I: End Semester
        sheet1.cell(row=r, column=9, value=s["see"]).font = font_student_text
        sheet1.cell(row=r, column=9).alignment = align_center
        sheet1.cell(row=r, column=9).border = border_thin
        
        # Write MID I question marks J to T (Columns 10 to 20)
        for q_idx, q_val in enumerate(s["mid1_q_wise"]):
            col_let = openpyxl.utils.get_column_letter(10 + q_idx)
            cell = sheet1[f"{col_let}{r}"]
            cell.value = q_val
            cell.font = font_math_text
            cell.alignment = align_center
            cell.border = border_thin
            
        # Col U: MID I Total TM Formula
        sheet1.cell(row=r, column=21, value=f"=J{r}+K{r}+L{r}+M{r}+N{r}+O{r}+P{r}+Q{r}+R{r}+S{r}+T{r}").font = font_math_text
        sheet1.cell(row=r, column=21).alignment = align_center
        sheet1.cell(row=r, column=21).border = border_thin
        
        # Write MID II question marks V to AF (Columns 22 to 32)
        for q_idx, q_val in enumerate(s["mid2_q_wise"]):
            col_let = openpyxl.utils.get_column_letter(22 + q_idx)
            cell = sheet1[f"{col_let}{r}"]
            cell.value = q_val
            cell.font = font_math_text
            cell.alignment = align_center
            cell.border = border_thin
            
        # Col AG: MID II Total TM Formula
        sheet1.cell(row=r, column=33, value=f"=SUM(V{r}:AF{r})").font = font_math_text
        sheet1.cell(row=r, column=33).alignment = align_center
        sheet1.cell(row=r, column=33).border = border_thin
        
        # Write SEE Part B marks AH to AL (Columns 34 to 38)
        for q_idx, q_val in enumerate(s["see_q_wise"]):
            col_let = openpyxl.utils.get_column_letter(34 + q_idx)
            cell = sheet1[f"{col_let}{r}"]
            cell.value = q_val
            cell.font = font_math_text
            cell.alignment = align_center
            cell.border = border_thin
            
        # Col AM: SEE Total TM Formula
        sheet1.cell(row=r, column=39, value=f"=SUM(AH{r}:AL{r})").font = font_math_text
        sheet1.cell(row=r, column=39).alignment = align_center
        sheet1.cell(row=r, column=39).border = border_thin
        
        # Write CO grid formulas for student row r
        # CO1 (AN, AO, AP, AQ)
        sheet1[f"AN{r}"] = f"=J{r}+M{r}+N{r}+R{r}"
        sheet1[f"AO{r}"] = f"=AH{r}"
        sheet1[f"AP{r}"] = f"=ROUND((AN{r}/20)*30+(AO{r}/14)*70,0)"
        sheet1[f"AQ{r}"] = f"=IF((AP{r}>=60),3,IF(AND(AP{r}<60,AP{r}>=50),2,IF(AP{r}<50,1)))"
        
        # CO2 (AR, AS, AT, AU)
        sheet1[f"AR{r}"] = f"=K{r}+O{r}+P{r}+S{r}"
        sheet1[f"AS{r}"] = f"=AI{r}"
        sheet1[f"AT{r}"] = f"=ROUND((AR{r}/20)*30+(AS{r}/14)*70,0)"
        sheet1[f"AU{r}"] = f"=IF((AT{r}>=60),3,IF(AND(AT{r}<60,AT{r}>=50),2,IF(AT{r}<50,1)))"
        
        # CO3 (AV, AW, AX, AY)
        sheet1[f"AV{r}"] = f"=L{r}+Q{r}+T{r}+V{r}+Y{r}+AD{r}"
        sheet1[f"AW{r}"] = f"=AJ{r}"
        sheet1[f"AX{r}"] = f"=ROUND((AV{r}/20)*30+(AW{r}/14)*70,0)"
        sheet1[f"AY{r}"] = f"=IF((AX{r}>=60),3,IF(AND(AX{r}<60,AX{r}>=50),2,IF(AX{r}<50,1)))"
        
        # CO4 (AZ, BA, BB, BC)
        sheet1[f"AZ{r}"] = f"=W{r}+Z{r}+AA{r}+AE{r}"
        sheet1[f"BA{r}"] = f"=AK{r}"
        sheet1[f"BB{r}"] = f"=ROUND((AZ{r}/20)*30+(BA{r}/14)*70,0)"
        sheet1[f"BC{r}"] = f"=IF((BB{r}>=60),3,IF(AND(BB{r}<60,BB{r}>=50),2,IF(BB{r}<50,1)))"
        
        # CO5 (BD, BE, BF, BG)
        sheet1[f"BD{r}"] = f"=X{r}+AB{r}+AC{r}+AF{r}"
        sheet1[f"BE{r}"] = f"=AL{r}"
        sheet1[f"BF{r}"] = f"=ROUND((BD{r}/20)*30+(BE{r}/14)*70,0)"
        sheet1[f"BG{r}"] = f"=IF((BF{r}>=60),3,IF(AND(BF{r}<60,BF{r}>=50),2,IF(BF{r}<50,1)))"
        
        # Style CO columns for student row r
        for col_let in co_grids:
            cell = sheet1[f"{col_let}{r}"]
            cell.font = font_bold_math_text if col_let in ("AQ", "AU", "AY", "BC", "BG") else font_math_text
            cell.alignment = align_center
            cell.border = border_thin

        # Populate formula cache for Protected View
        avg_mid = (s["mid1"] + s["mid2"]) / 2.0
        scaled_mid = avg_mid * 0.6
        cache1[f"G{r}"] = avg_mid
        cache1[f"H{r}"] = scaled_mid
        cache1[f"U{r}"] = s["mid1"]
        cache1[f"AG{r}"] = s["mid2"]
        cache1[f"AM{r}"] = s["see"]

        m1 = s["mid1_q_wise"]
        m2 = s["mid2_q_wise"]
        see = s["see_q_wise"]

        co1_mid = m1[0] + m1[3] + m1[4] + m1[8]
        co1_see = see[0]
        co1_ts = int(round((co1_mid / 20.0) * 30.0 + (co1_see / 14.0) * 70.0 + 1e-9))
        co1_aw = 3 if co1_ts >= 60 else (2 if co1_ts >= 50 else 1)

        co2_mid = m1[1] + m1[5] + m1[6] + m1[9]
        co2_see = see[1]
        co2_ts = int(round((co2_mid / 20.0) * 30.0 + (co2_see / 14.0) * 70.0 + 1e-9))
        co2_aw = 3 if co2_ts >= 60 else (2 if co2_ts >= 50 else 1)

        co3_mid = m1[2] + m1[7] + m1[10] + m2[0] + m2[3] + m2[8]
        co3_see = see[2]
        co3_ts = int(round((co3_mid / 20.0) * 30.0 + (co3_see / 14.0) * 70.0 + 1e-9))
        co3_aw = 3 if co3_ts >= 60 else (2 if co3_ts >= 50 else 1)

        co4_mid = m2[1] + m2[4] + m2[5] + m2[9]
        co4_see = see[3]
        co4_ts = int(round((co4_mid / 20.0) * 30.0 + (co4_see / 14.0) * 70.0 + 1e-9))
        co4_aw = 3 if co4_ts >= 60 else (2 if co4_ts >= 50 else 1)

        co5_mid = m2[2] + m2[6] + m2[7] + m2[10]
        co5_see = see[4]
        co5_ts = int(round((co5_mid / 20.0) * 30.0 + (co5_see / 14.0) * 70.0 + 1e-9))
        co5_aw = 3 if co5_ts >= 60 else (2 if co5_ts >= 50 else 1)

        cache1[f"AN{r}"] = co1_mid
        cache1[f"AO{r}"] = co1_see
        cache1[f"AP{r}"] = co1_ts
        cache1[f"AQ{r}"] = co1_aw

        cache1[f"AR{r}"] = co2_mid
        cache1[f"AS{r}"] = co2_see
        cache1[f"AT{r}"] = co2_ts
        cache1[f"AU{r}"] = co2_aw

        cache1[f"AV{r}"] = co3_mid
        cache1[f"AW{r}"] = co3_see
        cache1[f"AX{r}"] = co3_ts
        cache1[f"AY{r}"] = co3_aw

        cache1[f"AZ{r}"] = co4_mid
        cache1[f"BA{r}"] = co4_see
        cache1[f"BB{r}"] = co4_ts
        cache1[f"BC{r}"] = co4_aw

        cache1[f"BD{r}"] = co5_mid
        cache1[f"BE{r}"] = co5_see
        cache1[f"BF{r}"] = co5_ts
        cache1[f"BG{r}"] = co5_aw

        co_ts_lists[0].append(co1_ts)
        co_aw_lists[0].append(co1_aw)
        co_ts_lists[1].append(co2_ts)
        co_aw_lists[1].append(co2_aw)
        co_ts_lists[2].append(co3_ts)
        co_aw_lists[2].append(co3_aw)
        co_ts_lists[3].append(co4_ts)
        co_aw_lists[3].append(co4_aw)
        co_ts_lists[4].append(co5_ts)
        co_aw_lists[4].append(co5_aw)
            
        sheet1.row_dimensions[r].height = 15.6

    # ----------------------------------------------------
    # BOTTOM SUMMARY ROW (LAST_ROW + 3)
    # ----------------------------------------------------
    summary_cols = ["AP", "AQ", "AT", "AU", "AX", "AY", "BB", "BC", "BF", "BG"]
    for col_let in summary_cols:
        cell = sheet1[f"{col_let}{summary_row}"]
        cell.value = f"=SUM({col_let}14:{col_let}{LAST_ROW})/N5"
        cell.font = Font(name="Calibri", size=11, bold=True)
        cell.alignment = align_center
        cell.border = border_thin

    if N > 0:
        cache1[f"AP{summary_row}"] = sum(co_ts_lists[0]) / N
        cache1[f"AQ{summary_row}"] = sum(co_aw_lists[0]) / N
        cache1[f"AT{summary_row}"] = sum(co_ts_lists[1]) / N
        cache1[f"AU{summary_row}"] = sum(co_aw_lists[1]) / N
        cache1[f"AX{summary_row}"] = sum(co_ts_lists[2]) / N
        cache1[f"AY{summary_row}"] = sum(co_aw_lists[2]) / N
        cache1[f"BB{summary_row}"] = sum(co_ts_lists[3]) / N
        cache1[f"BC{summary_row}"] = sum(co_aw_lists[3]) / N
        cache1[f"BF{summary_row}"] = sum(co_ts_lists[4]) / N
        cache1[f"BG{summary_row}"] = sum(co_aw_lists[4]) / N
        
    for c in range(1, 60):
        cell = sheet1.cell(row=summary_row, column=c)
        if not cell.border or cell.border.top is None:
            cell.border = border_thin
            
    # Row summary labels (summary_row + 2)
    summary_labels = [
        ("AP", "AQ", "C01"), ("AT", "AU", "C02"), ("AX", "AY", "C03"), ("BB", "BC", "C04"), ("BF", "BG", "C05")
    ]
    for c1, c2, val in summary_labels:
        sheet1.merge_cells(f"{c1}{summary_row + 2}:{c2}{summary_row + 2}")
        cell = sheet1[f"{c1}{summary_row + 2}"]
        cell.value = val
        style_range(sheet1, f"{c1}{summary_row + 2}:{c2}{summary_row + 2}", font=font_red_text, alignment=align_center, border=border_thin)

    # Column widths based on reference template
    col_widths = {
        "A": 5.6, "B": 13.6, "C": 20.0, "D": 7.1, "E": 8.0, "F": 13.0, "G": 8.6, "H": 8.0, "I": 9.3,
        "J": 8.1, "K": 8.4, "L": 10.7, "M": 4.1, "N": 5.4, "O": 5.0, "P": 4.4, "Q": 6.1, "R": 5.7, "S": 13.0, "T": 5.0,
        "U": 13.0, "V": 6.7, "W": 8.6, "X": 9.7, "Y": 4.6, "Z": 4.4, "AA": 5.3, "AB": 5.0, "AC": 4.6, "AD": 7.0, "AE": 6.9, "AF": 6.4,
        "AG": 5.0, "AH": 6.4, "AI": 6.6, "AJ": 13.0, "AK": 6.3, "AL": 6.1, "AM": 13.0,
        "AN": 13.0, "AO": 13.0, "AP": 6.6, "AQ": 8.3,
        "AR": 6.6, "AS": 6.7, "AT": 5.4, "AU": 4.9,
        "AV": 4.6, "AW": 4.9, "AX": 5.7, "AY": 4.9,
        "AZ": 4.3, "BA": 4.7, "BB": 5.7, "BC": 4.9,
        "BD": 4.7, "BE": 13.0, "BF": 5.7, "BG": 5.6,
    }
    for col_let, width in col_widths.items():
        sheet1.column_dimensions[col_let].width = width

    # ----------------------------------------------------
    # SHEET 2: ATTAINMENT OF CO
    # ----------------------------------------------------
    sheet2 = wb.create_sheet(title="Attainment of CO")
    sheet2.views.sheetView[0].showGridLines = True
    sheet2._formula_values = {}
    cache2 = sheet2._formula_values
    cache2["D4"] = config.academic_year or ""
    cache2["D5"] = config.course_code or ""
    cache2["D6"] = N
    cache2["D7"] = config.course_name or ""
    
    # Title Banners
    sheet2.merge_cells("A1:R1")
    sheet2["A1"] = config.college_name
    style_range(sheet2, "A1:R1", font=Font(name="Times New Roman", size=12, bold=True), alignment=align_center)
    sheet2.row_dimensions[1].height = 20.0
    
    sheet2.merge_cells("A2:R2")
    sheet2["A2"] = config.department
    style_range(sheet2, "A2:R2", font=Font(name="Times New Roman", size=11, bold=True), alignment=align_center)
    sheet2.row_dimensions[2].height = 20.0
    
    sheet2.merge_cells("A3:R3")
    sheet2["A3"] = "Level of Attainment of Course Outcome"
    style_range(sheet2, "A3:R3", font=Font(name="Times New Roman", size=11, bold=True), alignment=align_center)
    sheet2.row_dimensions[3].height = 20.0
    
    # Info Block Rows 4 to 7
    sheet2.merge_cells("B4:C4")
    sheet2["B4"] = "Academic year:"
    sheet2["B4"].font = Font(name="Times New Roman", size=11)
    sheet2["B4"].alignment = align_left
    
    sheet2["D4"] = "='1'!N6"
    sheet2["D4"].font = Font(name="Times New Roman", size=11)
    sheet2["D4"].alignment = align_left
    
    sheet2.merge_cells("J4:L4")
    sheet2["J4"] = config.regulation
    sheet2["J4"].font = Font(name="Times New Roman", size=11)
    sheet2["J4"].alignment = align_left
    
    sheet2.merge_cells("B5:C5")
    sheet2["B5"] = "Course code:"
    sheet2["B5"].font = Font(name="Times New Roman", size=11)
    sheet2["B5"].alignment = align_left
    
    sheet2["D5"] = "='1'!E6"
    sheet2["D5"].font = Font(name="Times New Roman", size=11)
    sheet2["D5"].alignment = align_left
    
    sheet2.merge_cells("B6:C6")
    sheet2["B6"] = "Student Strength:"
    sheet2["B6"].font = Font(name="Times New Roman", size=11)
    sheet2["B6"].alignment = align_left
    
    sheet2["D6"] = "='1'!N5"
    sheet2["D6"].font = Font(name="Times New Roman", size=11)
    sheet2["D6"].alignment = align_left
    
    sheet2.merge_cells("J6:L6")
    sheet2["J6"] = "Faculty Name      :"
    sheet2["J6"].font = Font(name="Times New Roman", size=11)
    sheet2["J6"].alignment = align_left
    
    if config.faculty_name:
        sheet2["M6"] = config.faculty_name
        sheet2["M6"].font = Font(name="Times New Roman", size=11)
        sheet2["M6"].alignment = align_left
    
    sheet2.merge_cells("B7:C7")
    sheet2["B7"] = "Name of the Course:  "
    sheet2["B7"].font = Font(name="Times New Roman", size=11)
    sheet2["B7"].alignment = align_left
    
    sheet2["D7"] = "='1'!E5"
    sheet2["D7"].font = Font(name="Times New Roman", size=11)
    sheet2["D7"].alignment = align_left
    
    # Table Header rows 8 to 10
    sheet2.merge_cells("B8:B10")
    sheet2["B8"] = "Course Outcomes"
    style_range(sheet2, "B8:B10", font=Font(name="Cambria", size=11, bold=True), alignment=align_center, border=border_thin)
    
    sheet2.merge_cells("C8:N8")
    sheet2["C8"] = "Attainment Level of COs"
    style_range(sheet2, "C8:N8", font=Font(name="Cambria", size=11, bold=True), alignment=align_center, border=border_thin)
    
    sheet2.merge_cells("C9:F9")
    sheet2["C9"] = "Level 1"
    style_range(sheet2, "C9:F9", font=Font(name="Cambria", size=11, bold=True), alignment=align_center, border=border_thin)
    
    sheet2.merge_cells("G9:J9")
    sheet2["G9"] = "Level 2"
    style_range(sheet2, "G9:J9", font=Font(name="Cambria", size=11, bold=True), alignment=align_center, border=border_thin)
    
    sheet2.merge_cells("K9:N9")
    sheet2["K9"] = "Level 3"
    style_range(sheet2, "K9:N9", font=Font(name="Cambria", size=11, bold=True), alignment=align_center, border=border_thin)
    
    sheet2.merge_cells("C10:D10")
    sheet2["C10"] = "Count"
    style_range(sheet2, "C10:D10", font=Font(name="Cambria", size=11, bold=True), alignment=align_center, border=border_thin)
    
    sheet2.merge_cells("E10:F10")
    sheet2["E10"] = "%"
    style_range(sheet2, "E10:F10", font=Font(name="Cambria", size=11, bold=True), alignment=align_center, border=border_thin)
    
    sheet2.merge_cells("G10:H10")
    sheet2["G10"] = "Count"
    style_range(sheet2, "G10:H10", font=Font(name="Cambria", size=11, bold=True), alignment=align_center, border=border_thin)
    
    sheet2.merge_cells("I10:J10")
    sheet2["I10"] = "%"
    style_range(sheet2, "I10:J10", font=Font(name="Cambria", size=11, bold=True), alignment=align_center, border=border_thin)
    
    sheet2.merge_cells("K10:L10")
    sheet2["K10"] = "Count"
    style_range(sheet2, "K10:L10", font=Font(name="Cambria", size=11, bold=True), alignment=align_center, border=border_thin)
    
    sheet2.merge_cells("M10:N10")
    sheet2["M10"] = "%"
    style_range(sheet2, "M10:N10", font=Font(name="Cambria", size=11, bold=True), alignment=align_center, border=border_thin)
    
    # Table Rows 11 to 15 (CO1 to CO5)
    # Col Letters in sheet 1 for AQ, AU, AY, BC, BG
    attainment_col_letters = ["AQ", "AU", "AY", "BC", "BG"]
    for co_idx in range(1, 6):
        r = 10 + co_idx
        sheet2.cell(row=r, column=2, value=f"CO {co_idx}").font = Font(name="Cambria", size=11)
        sheet2.cell(row=r, column=2).alignment = align_center
        sheet2.cell(row=r, column=2).border = border_thin
        
        c_let = attainment_col_letters[co_idx - 1]
        
        # Merges for Count and Percentage
        sheet2.merge_cells(f"C{r}:D{r}")
        sheet2.merge_cells(f"E{r}:F{r}")
        sheet2.merge_cells(f"G{r}:H{r}")
        sheet2.merge_cells(f"I{r}:J{r}")
        sheet2.merge_cells(f"K{r}:L{r}")
        sheet2.merge_cells(f"M{r}:N{r}")
        
        # COUNTIF formulas: strictly 1 for Level 1, 2 for Level 2, 3 for Level 3
        sheet2[f"C{r}"] = f"=COUNTIF('1'!{c_let}14:{c_let}{LAST_ROW},1)"
        sheet2[f"G{r}"] = f"=COUNTIF('1'!{c_let}14:{c_let}{LAST_ROW},2)"
        sheet2[f"K{r}"] = f"=COUNTIF('1'!{c_let}14:{c_let}{LAST_ROW},3)"
        
        sheet2[f"E{r}"] = f"=(C{r}/D6)*100"
        sheet2[f"I{r}"] = f"=(G{r}/D6)*100"
        sheet2[f"M{r}"] = f"=(K{r}/D6)*100"

        # Populate formula cache for Sheet 2 level counts
        levels = co_aw_lists[co_idx - 1]
        c1 = levels.count(1)
        c2 = levels.count(2)
        c3 = levels.count(3)
        p1 = (c1 / N) * 100.0 if N > 0 else 0.0
        p2 = (c2 / N) * 100.0 if N > 0 else 0.0
        p3 = (c3 / N) * 100.0 if N > 0 else 0.0

        cache2[f"C{r}"] = c1
        cache2[f"D{r}"] = c1
        cache2[f"E{r}"] = p1
        cache2[f"F{r}"] = p1
        cache2[f"G{r}"] = c2
        cache2[f"H{r}"] = c2
        cache2[f"I{r}"] = p2
        cache2[f"J{r}"] = p2
        cache2[f"K{r}"] = c3
        cache2[f"L{r}"] = c3
        cache2[f"M{r}"] = p3
        cache2[f"N{r}"] = p3
        
        style_range(sheet2, f"C{r}:N{r}", font=Font(name="Cambria", size=11), alignment=align_center, border=border_thin)

    # ----------------------------------------------------
    # EMBEDDED COLUMN CHART starting at B17
    # ----------------------------------------------------
    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.grouping = "clustered"
    chart.overlap = 0
    
    # Series References
    data_lvl1 = Reference(sheet2, min_col=5, min_row=11, max_row=15) # Col E (%)
    data_lvl2 = Reference(sheet2, min_col=9, min_row=11, max_row=15) # Col I (%)
    data_lvl3 = Reference(sheet2, min_col=13, min_row=11, max_row=15) # Col M (%)
    cats = Reference(sheet2, min_col=2, min_row=11, max_row=15) # Col B (CO 1..5)
    
    chart.add_data(data_lvl1, titles_from_data=False)
    chart.add_data(data_lvl2, titles_from_data=False)
    chart.add_data(data_lvl3, titles_from_data=False)
    chart.set_categories(cats)
    chart.series[0].title = SeriesLabel(v="Level 1")
    chart.series[1].title = SeriesLabel(v="Level 2")
    chart.series[2].title = SeriesLabel(v="Level 3")
    
    chart.series[0].graphicalProperties.solidFill = "4F81BD"
    chart.series[1].graphicalProperties.solidFill = "C0504D"
    chart.series[2].graphicalProperties.solidFill = "9BBB59"
    
    chart.legend.position = "r"
    chart.legend.overlay = False
    chart.width = 15
    chart.height = 7.5
    sheet2.add_chart(chart, "B17")

    # ----------------------------------------------------
    # PO MAPPING MATRIX (Row 36 to 43)
    # ----------------------------------------------------
    sheet2.merge_cells("A36:A37")
    sheet2["A36"] = "Name of the course"
    style_range(sheet2, "A36:A37", font=Font(name="Times New Roman", size=11, bold=True), alignment=align_center, border=border_thin)
    
    sheet2.merge_cells("B36:B37")
    sheet2["B36"] = "CO'S"
    style_range(sheet2, "B36:B37", font=Font(name="Times New Roman", size=11, bold=True), alignment=align_center, border=border_thin)
    
    sheet2.merge_cells("C36:C37")
    sheet2["C36"] = "Attained values"
    style_range(sheet2, "C36:C37", font=Font(name="Times New Roman", size=11, bold=True), alignment=align_center, border=border_thin)
    
    sheet2.merge_cells("D36:R36")
    sheet2["D36"] = "Contribution to Program Outcomes"
    style_range(sheet2, "D36:R36", font=Font(name="Times New Roman", size=11, bold=True), alignment=align_center, border=border_thin)
    
    po_labels = ["PO-1", "PO-2", "PO-3", "PO-4", "PO-5", "PO-6", "PO-7", "PO-8", "PO-9", "PO-10", "PO-11", "PO-12", "PSO-1", "PSO-2", "PSO-3"]
    for col_idx, label in enumerate(po_labels):
        col_let = openpyxl.utils.get_column_letter(4 + col_idx) # Col D is 4
        cell = sheet2[f"{col_let}37"]
        cell.value = label
        cell.font = Font(name="Times New Roman", size=9, bold=True)
        cell.alignment = align_center
        cell.border = border_thin
        
    sheet2.merge_cells("A38:A42")
    sheet2["A38"] = "=D7"
    style_range(sheet2, "A38:A42", font=Font(name="Times New Roman", size=11), alignment=align_center, border=border_thin)
    cache2["A38"] = config.course_name
    
    mapping = config.co_po_mapping or {}
    for co_idx in range(1, 6):
        r = 37 + co_idx
        sheet2.cell(row=r, column=2, value=f"CO{co_idx}").font = Font(name="Times New Roman", size=11)
        sheet2.cell(row=r, column=2).alignment = align_center
        sheet2.cell(row=r, column=2).border = border_thin
        
        # Link to Sheet 1 average attainment level in summary_row (AQ, AU, AY, BC, BG)
        c_summary = attainment_col_letters[co_idx - 1]
        sheet2.cell(row=r, column=3, value=f"='1'!{c_summary}{summary_row}").font = Font(name="Times New Roman", size=11)
        sheet2.cell(row=r, column=3).alignment = align_center
        sheet2.cell(row=r, column=3).border = border_thin
        avg_co = sum(co_aw_lists[co_idx - 1]) / N if N > 0 else 0.0
        cache2[f"C{r}"] = avg_co
        
        co_map = mapping.get(f"CO{co_idx}", {})
        for col_idx, label in enumerate(po_labels):
            col_let = openpyxl.utils.get_column_letter(4 + col_idx)
            val = co_map.get(label)
            cell = sheet2[f"{col_let}{r}"]
            if val is not None and str(val).strip() != "" and str(val).lower() != "none":
                try:
                    cell.value = int(val)
                except ValueError:
                    cell.value = float(val)
            else:
                cell.value = None
            cell.font = Font(name="Times New Roman", size=10)
            cell.alignment = align_center
            cell.border = border_medium
            
    # Attainment values row 43
    sheet2.merge_cells("A43:C43")
    sheet2["A43"] = "Attainment Values"
    style_range(sheet2, "A43:C43", font=Font(name="Times New Roman", size=11, bold=True), alignment=align_center, border=border_thin)
    
    for col_idx, label in enumerate(po_labels):
        col_let = openpyxl.utils.get_column_letter(4 + col_idx)
        cell = sheet2[f"{col_let}43"]
        cell.value = f"=IF(SUM({col_let}38:{col_let}42)=0,0,(SUM(C38*{col_let}38)+(C39*{col_let}39)+(C40*{col_let}40)+(C41*{col_let}41)+(C42*{col_let}42))/SUM({col_let}38:{col_let}42))"
        cell.font = Font(name="Times New Roman", size=11, bold=True)
        cell.alignment = align_center
        cell.border = border_thin

        numerator = 0.0
        denominator = 0.0
        for co_idx in range(1, 6):
            co_key = f"CO{co_idx}"
            co_map = mapping.get(co_key, {})
            w = co_map.get(label)
            if w is not None and str(w).strip() != "" and str(w).lower() != "none":
                try:
                    w_val = float(w)
                    avg_co = sum(co_aw_lists[co_idx - 1]) / N if N > 0 else 0.0
                    numerator += avg_co * w_val
                    denominator += w_val
                except (ValueError, TypeError):
                    pass
        po_att = (numerator / denominator) if denominator > 0 else 0.0
        cache2[f"{col_let}43"] = po_att
        
    for c in range(1, 19):
        cell = sheet2.cell(row=43, column=c)
        if not cell.border or cell.border.top is None:
            cell.border = border_thin
            
    # Sheet 2 Column Widths
    for col in range(1, 19):
        letter = openpyxl.utils.get_column_letter(col)
        if letter == 'A':
            sheet2.column_dimensions[letter].width = 25
        elif letter == 'B':
            sheet2.column_dimensions[letter].width = 15
        elif letter == 'C':
            sheet2.column_dimensions[letter].width = 12
        else:
            sheet2.column_dimensions[letter].width = 9

    wb.save(output_path)
    wb.close()
