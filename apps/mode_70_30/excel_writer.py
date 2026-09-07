import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.chart import BarChart, Reference, Series
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.fill import PatternFillProperties, ColorChoice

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
    # SHEET 1: CONSOLIDATED REPORT
    # ----------------------------------------------------
    sheet1 = wb.active
    sheet1.title = "1"
    sheet1.views.sheetView[0].showGridLines = True
    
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
    sheet1.merge_cells("A1:BE1")
    sheet1["A1"] = config.college_name
    style_range(sheet1, "A1:BE1", font=font_title, alignment=align_center)
    sheet1.row_dimensions[1].height = 20.25
    
    sheet1.merge_cells("A2:BE2")
    sheet1["A2"] = config.college_address
    style_range(sheet1, "A2:BE2", font=Font(name="Times New Roman", size=10), alignment=align_center)
    sheet1.row_dimensions[2].height = 21.0
    
    sheet1.merge_cells("A3:BE3")
    sheet1["A3"] = config.department
    style_range(sheet1, "A3:BE3", font=Font(name="Times New Roman", size=12, bold=True), alignment=align_center)
    sheet1.row_dimensions[3].height = 20.4
    
    sheet1.merge_cells("A4:BE4")
    sheet1["A4"] = config.regulation
    style_range(sheet1, "A4:BE4", font=Font(name="Times New Roman", size=10, bold=True), alignment=align_center)
    sheet1.row_dimensions[4].height = 15.75
    
    # Metadata rows (5-7)
    # Tuple format: (left_label_start, left_label_end, left_value_start, left_value_end, label_text, label_value, right_label_start, right_label_end, right_value_start, right_value_end, right_label_text, right_label_value)
    metadata = [
        ("A5", "B5", "C5", "F5", "Name of the Course:", config.course_name, "I5", "K5", "L5", "L5", "Total Number of Students:", str(N)),
        ("A6", "B6", "C6", "F6", "Course Code:", config.course_code, "I6", "K6", "L6", "M6", "Academic Year: ", config.academic_year),
        ("A7", "B7", "C7", "F7", "Year & Semester:", config.year_semester, "I7", "K7", "L7", "M7", "Faculty Name:", config.faculty_name)
    ]
    
    for m in metadata:
        # Course detail - left side
        sheet1.merge_cells(f"{m[0]}:{m[1]}")
        sheet1[m[0]] = m[4]
        sheet1[m[0]].font = Font(name="Times New Roman", size=11, bold=True)
        sheet1[m[0]].alignment = align_left
        
        sheet1.merge_cells(f"{m[2]}:{m[3]}")
        sheet1[m[2]] = m[5]
        sheet1[m[2]].font = Font(name="Times New Roman", size=11)
        sheet1[m[2]].alignment = align_left
        
        # Student count or academic year - right side
        if m[6]:
            sheet1.merge_cells(f"{m[6]}:{m[7]}")
            sheet1[m[6]] = m[10]
            sheet1[m[6]].font = Font(name="Times New Roman", size=11, bold=True)
            sheet1[m[6]].alignment = align_left
            
            if m[8] == "L5":
                # For L5 (student count), don't merge - just set the value
                sheet1[m[8]] = int(m[11])
                sheet1[m[8]].font = Font(name="Times New Roman", size=11)
                sheet1[m[8]].alignment = align_left
            else:
                # For L6 and L7, merge the range and set the value
                sheet1.merge_cells(f"{m[8]}:{m[9]}")
                sheet1[m[8]] = m[11]
                sheet1[m[8]].font = Font(name="Times New Roman", size=11)
                sheet1[m[8]].alignment = align_left

    sheet1.row_dimensions[5].height = 15.0
    sheet1.row_dimensions[6].height = 15.0
    sheet1.row_dimensions[7].height = 13.5
    
    # ----------------------------------------------------
    # HEADERS ROW 8 to 12
    # ----------------------------------------------------
    sheet1.merge_cells("H8:AE8")
    sheet1["H8"] = "Continuous Internal Evaluation (CIE)"
    style_range(sheet1, "H8:AE8", font=font_header_large, alignment=align_center, border=border_thin)
    
    sheet1.merge_cells("AF8:AK8")
    sheet1["AF8"] = "Semester End Examination (SEE)"
    style_range(sheet1, "AF8:AK8", font=font_header_large, alignment=align_center, border=border_thin)
    
    co_headers = [
        ("AL8:AO8", "CO1"), ("AP8:AS8", "CO2"), ("AT8:AW8", "CO3"), ("AX8:BA8", "CO4"), ("BB8:BE8", "CO5")
    ]
    for r_range, co_name in co_headers:
        sheet1.merge_cells(r_range)
        sheet1[r_range.split(":")[0]] = co_name
        style_range(sheet1, r_range, font=font_header_large, alignment=align_center, border=border_thin)
        
    sheet1.row_dimensions[8].height = 15.75
    
    # Merge vertical headers (Row 9 to 12)
    vert_headers = [
        ("A9:A12", "S. No"), ("B9:B12", "Hall Ticket.No"), ("C9:C12", "MID I"), ("D9:D12", "MID II"),
        ("E9:E12", "Average of Mids"), ("F9:F12", "Mid marks scaled down to 30 marks"), ("G9:G12", "End Semester"),
        ("S9:S12", "TM"), ("AE9:AE12", "TM"), ("AK9:AK12", "TM")
    ]
    for r_range, val in vert_headers:
        sheet1.merge_cells(r_range)
        top_cell = sheet1[r_range.split(":")[0]]
        top_cell.value = val
        style_range(sheet1, r_range, font=font_header_co, alignment=align_center, border=border_thin)
        
    # Question sub-headers Row 9
    sheet1.merge_cells("H9:R9")
    sheet1["H9"] = "MID I Examination"
    style_range(sheet1, "H9:R9", font=font_header_co, alignment=align_center, border=border_thin)
    
    sheet1.merge_cells("T9:AD9")
    sheet1["T9"] = "MID II Examination"
    style_range(sheet1, "T9:AD9", font=font_header_co, alignment=align_center, border=border_thin)
    
    sheet1.merge_cells("AF9:AJ10")
    sheet1["AF9"] = "PART B (70 M)"
    style_range(sheet1, "AF9:AJ10", font=font_header_co, alignment=align_center, border=border_thin)
    
    # CO grid sub-headers (Row 9-12)
    co_grids = ["AL", "AM", "AN", "AO", "AP", "AQ", "AR", "AS", "AT", "AU", "AV", "AW", "AX", "AY", "AZ", "BA", "BB", "BC", "BD", "BE"]
    co_grid_labels = {
        "AL": "MID", "AM": "SEE", "AN": "TS", "AO": "AW",
        "AP": "MID", "AQ": "SEE", "AR": "TS", "AS": "AW",
        "AT": "MID", "AU": "SEE", "AV": "TS", "AW": "AW",
        "AX": "MID", "AY": "SEE", "AZ": "TS", "BA": "AW",
        "BB": "MID", "BC": "SEE", "BD": "TS", "BE": "AW",
    }
    for col_let in co_grids:
        r_range = f"{col_let}9:{col_let}12"
        sheet1.merge_cells(r_range)
        sheet1[f"{col_let}9"] = co_grid_labels[col_let]
        style_range(sheet1, r_range, font=font_header_co, alignment=align_center, border=border_thin)
        
    sheet1.row_dimensions[9].height = 18.75
    
    # Row 10 Objective/Subjective/Assignment merges
    row10_merges = [
        ("H10:J10", "Objective (20 M)"), ("K10:O10", "Subjective (25 M)"), ("P10:R10", "Assignment (5M)"),
        ("T10:V10", "Objective (20 M)"), ("W10:AA10", "Subjective (25 M)"), ("AB10:AD10", "Assignment (5M)")
    ]
    for r_range, val in row10_merges:
        sheet1.merge_cells(r_range)
        sheet1[r_range.split(":")[0]] = val
        style_range(sheet1, r_range, font=font_header_co, alignment=align_center, border=border_thin)
        
    sheet1.row_dimensions[10].height = 24.0
    
    # Row 11 Question Numbers
    row11_vals = {
        "H": "Q1to 8", "I": "Q9 to 16", "J": "Q17 to 20", "K": "Q1", "L": "Q2", "M": "Q3", "N": "Q4", "O": "Q5", "P": "1,2", "Q": "3,4", "R": "5",
        "T": "Q1to 8", "U": "Q9 to 16", "V": "Q17 to 20", "W": "Q1", "X": "Q2", "Y": "Q3", "Z": "Q4", "AA": "Q5", "AB": "1", "AC": "2,3", "AD": "4,5",
        "AF": "Q1", "AG": "Q2", "AH": "Q3", "AI": "Q4", "AJ": "Q5"
    }
    for col_let, val in row11_vals.items():
        cell = sheet1[f"{col_let}11"]
        cell.value = val
        cell.font = font_header_small
        cell.alignment = align_center
        cell.border = border_thin
        
    # Apply thin borders to missing cells in Row 11
    for c in range(1, 58):
        cell = sheet1.cell(row=11, column=c)
        if not cell.border or cell.border.top is None:
            cell.border = border_thin
            
    sheet1.row_dimensions[11].height = 14.25
    
    # Row 12 CO mapping labels
    row12_vals = {
        "H": "C01", "I": "C02", "J": "C03", "K": "C01", "L": "C01", "M": "C02", "N": "C02", "O": "C03", "P": "C01", "Q": "C02", "R": "C03",
        "T": "C03", "U": "C04", "V": "C05", "W": "C03", "X": "C04", "Y": "C04", "Z": "C05", "AA": "C05", "AB": "C03", "AC": "C04", "AD": "C05",
        "AF": "C01", "AG": "C02", "AH": "C03", "AI": "CO4", "AJ": "CO5"
    }
    for col_let, val in row12_vals.items():
        cell = sheet1[f"{col_let}12"]
        cell.value = val
        cell.font = font_header_small
        cell.alignment = align_center
        cell.border = border_thin
        
    for c in range(1, 58):
        cell = sheet1.cell(row=12, column=c)
        if not cell.border or cell.border.top is None:
            cell.border = border_thin
            
    sheet1.row_dimensions[12].height = 19.5
    
    # ----------------------------------------------------
    # ROW 13: MAX MARKS ROW
    # ----------------------------------------------------
    sheet1["C13"] = 50
    sheet1["C13"].font = font_header_co
    sheet1["C13"].alignment = align_center
    sheet1["C13"].border = border_thin
    
    sheet1["D13"] = 50
    sheet1["D13"].font = font_header_co
    sheet1["D13"].alignment = align_center
    sheet1["D13"].border = border_thin
    
    sheet1["E13"] = "=ROUND(AVERAGE(C13,D13),0)"
    sheet1["E13"].font = font_header_co
    sheet1["E13"].alignment = align_center
    sheet1["E13"].border = border_thin
    
    sheet1["F13"] = "=ROUND(E13*0.6,0)"
    sheet1["F13"].font = font_header_co
    sheet1["F13"].alignment = align_center
    sheet1["F13"].border = border_thin
    
    sheet1["G13"] = 70
    sheet1["G13"].font = font_header_co
    sheet1["G13"].alignment = align_center
    sheet1["G13"].border = border_thin
    
    # H13 to R13
    mid1_max_vals = [8, 8, 4, 5, 5, 5, 5, 5, 2, 2, 1]
    for idx, val in enumerate(mid1_max_vals):
        col_let = openpyxl.utils.get_column_letter(8 + idx)
        cell = sheet1[f"{col_let}13"]
        cell.value = val
        cell.font = font_header_co
        cell.alignment = align_center
        cell.border = border_thin
        
    sheet1["S13"] = "=H13+I13+J13+K13+L13+M13+N13+O13+P13+Q13+R13"
    sheet1["S13"].font = font_header_co
    sheet1["S13"].alignment = align_center
    sheet1["S13"].border = border_thin
    
    # T13 to AD13
    mid2_max_vals = [4, 8, 8, 5, 5, 5, 5, 5, 1, 2, 2]
    for idx, val in enumerate(mid2_max_vals):
        col_let = openpyxl.utils.get_column_letter(20 + idx)
        cell = sheet1[f"{col_let}13"]
        cell.value = val
        cell.font = font_header_co
        cell.alignment = align_center
        cell.border = border_thin
        
    sheet1["AE13"] = "=SUM(T13:AD13)"
    sheet1["AE13"].font = font_header_co
    sheet1["AE13"].alignment = align_center
    sheet1["AE13"].border = border_thin
    
    # AF13 to AJ13
    see_max_vals = [14, 14, 14, 14, 14]
    for idx, val in enumerate(see_max_vals):
        col_let = openpyxl.utils.get_column_letter(32 + idx)
        cell = sheet1[f"{col_let}13"]
        cell.value = val
        cell.font = font_header_co
        cell.alignment = align_center
        cell.border = border_thin
        
    sheet1["AK13"] = "=SUM(AF13:AJ13)"
    sheet1["AK13"].font = font_header_co
    sheet1["AK13"].alignment = align_center
    sheet1["AK13"].border = border_thin
    
    # Row 13 CO grids formulas
    sheet1["AL13"] = "=H13+K13+L13+P13"
    sheet1["AM13"] = "=AF13"
    sheet1["AN13"] = 100
    sheet1["AO13"] = "=IF((AN13>=60),3,IF(AND(AN13<60,AN13>=50),2,IF(AN13<50,1)))"
    
    sheet1["AP13"] = "=I13+M13+N13+Q13"
    sheet1["AQ13"] = "=AG13"
    sheet1["AR13"] = 100
    sheet1["AS13"] = "=IF((AR13>=60),3,IF(AND(AR13<60,AR13>=50),2,IF(AR13<50,1)))"
    
    sheet1["AT13"] = "=J13+O13+R13+T13+W13+AB13"
    sheet1["AU13"] = "=AH13"
    sheet1["AV13"] = 100
    sheet1["AW13"] = "=IF((AV13>=60),3,IF(AND(AV13<60,AV13>=50),2,IF(AV13<50,1)))"
    
    sheet1["AX13"] = "=U13+X13+Y13+AC13"
    sheet1["AY13"] = "=AI13"
    sheet1["AZ13"] = 100
    sheet1["BA13"] = "=IF((AZ13>=60),3,IF(AND(AZ13<60,AZ13>=50),2,IF(AZ13<50,1)))"
    
    sheet1["BB13"] = "=V13+Z13+AA13+AD13"
    sheet1["BC13"] = "=AJ13"
    sheet1["BD13"] = 100
    sheet1["BE13"] = "=IF((BD13>=60),3,IF(AND(BD13<60,BD13>=50),2,IF(BD13<50,1)))"
    
    for col_let in co_grids:
        sheet1[f"{col_let}13"].font = font_header_co
        sheet1[f"{col_let}13"].alignment = align_center
        sheet1[f"{col_let}13"].border = border_thin
        
    for c in range(1, 58):
        cell = sheet1.cell(row=13, column=c)
        if not cell.border or cell.border.top is None:
            cell.border = border_thin
            
    # ----------------------------------------------------
    # STUDENT DATA ROWS (14 onwards)
    # ----------------------------------------------------
    for idx, s in enumerate(students):
        r = 14 + idx
        
        sheet1.cell(row=r, column=1, value=s["sno"]).font = font_student_text
        sheet1.cell(row=r, column=1).alignment = align_center
        sheet1.cell(row=r, column=1).border = border_thin
        
        sheet1.cell(row=r, column=2, value=s["hall_ticket_no"]).font = font_student_id
        sheet1.cell(row=r, column=2).alignment = align_center
        sheet1.cell(row=r, column=2).border = border_thin
        
        sheet1.cell(row=r, column=3, value=s["mid1"]).font = font_student_text
        sheet1.cell(row=r, column=3).alignment = align_center
        sheet1.cell(row=r, column=3).border = border_thin
        
        sheet1.cell(row=r, column=4, value=s["mid2"]).font = font_student_text
        sheet1.cell(row=r, column=4).alignment = align_center
        sheet1.cell(row=r, column=4).border = border_thin
        
        # Formulas for Scale/Averages
        sheet1.cell(row=r, column=5, value=f"=ROUND(AVERAGE(C{r},D{r}),0)").font = font_math_text
        sheet1.cell(row=r, column=5).alignment = align_center
        sheet1.cell(row=r, column=5).border = border_thin
        
        sheet1.cell(row=r, column=6, value=f"=ROUND(E{r}*0.6,0)").font = font_math_text
        sheet1.cell(row=r, column=6).alignment = align_center
        sheet1.cell(row=r, column=6).border = border_thin
        
        sheet1.cell(row=r, column=7, value=s["see"]).font = font_student_text
        sheet1.cell(row=r, column=7).alignment = align_center
        sheet1.cell(row=r, column=7).border = border_thin
        
        # Write distributed marks H to R
        for q_idx, q_val in enumerate(s["mid1_q_wise"]):
            col_let = openpyxl.utils.get_column_letter(8 + q_idx)
            cell = sheet1[f"{col_let}{r}"]
            cell.value = q_val
            cell.font = font_math_text
            cell.alignment = align_center
            cell.border = border_thin
            
        sheet1.cell(row=r, column=19, value=f"=H{r}+I{r}+J{r}+K{r}+L{r}+M{r}+N{r}+O{r}+P{r}+Q{r}+R{r}").font = font_math_text
        sheet1.cell(row=r, column=19).alignment = align_center
        sheet1.cell(row=r, column=19).border = border_thin
        
        # Write distributed marks T to AD
        for q_idx, q_val in enumerate(s["mid2_q_wise"]):
            col_let = openpyxl.utils.get_column_letter(20 + q_idx)
            cell = sheet1[f"{col_let}{r}"]
            cell.value = q_val
            cell.font = font_math_text
            cell.alignment = align_center
            cell.border = border_thin
            
        sheet1.cell(row=r, column=31, value=f"=SUM(T{r}:AD{r})").font = font_math_text
        sheet1.cell(row=r, column=31).alignment = align_center
        sheet1.cell(row=r, column=31).border = border_thin
        
        # Write distributed marks AF to AJ
        for q_idx, q_val in enumerate(s["see_q_wise"]):
            col_let = openpyxl.utils.get_column_letter(32 + q_idx)
            cell = sheet1[f"{col_let}{r}"]
            cell.value = q_val
            cell.font = font_math_text
            cell.alignment = align_center
            cell.border = border_thin
            
        sheet1.cell(row=r, column=37, value=f"=SUM(AF{r}:AJ{r})").font = font_math_text
        sheet1.cell(row=r, column=37).alignment = align_center
        sheet1.cell(row=r, column=37).border = border_thin
        
        # Write CO grid formulas for student row r
        sheet1[f"AL{r}"] = f"=H{r}+K{r}+L{r}+P{r}"
        sheet1[f"AM{r}"] = f"=AF{r}"
        sheet1[f"AN{r}"] = f"=ROUND((AL{r}/20)*30+(AM{r}/14)*70,0)"
        sheet1[f"AO{r}"] = f"=IF((AN{r}>=60),3,IF(AND(AN{r}<60,AN{r}>=50),2,IF(AN{r}<50,1)))"
        
        sheet1[f"AP{r}"] = f"=I{r}+M{r}+N{r}+Q{r}"
        sheet1[f"AQ{r}"] = f"=AG{r}"
        sheet1[f"AR{r}"] = f"=ROUND((AP{r}/20)*30+(AQ{r}/14)*70,0)"
        sheet1[f"AS{r}"] = f"=IF((AR{r}>=60),3,IF(AND(AR{r}<60,AR{r}>=50),2,IF(AR{r}<50,1)))"
        
        sheet1[f"AT{r}"] = f"=J{r}+O{r}+R{r}+T{r}+W{r}+AB{r}"
        sheet1[f"AU{r}"] = f"=AH{r}"
        sheet1[f"AV{r}"] = f"=ROUND((AT{r}/20)*30+(AU{r}/14)*70,0)"
        sheet1[f"AW{r}"] = f"=IF((AV{r}>=60),3,IF(AND(AV{r}<60,AV{r}>=50),2,IF(AV{r}<50,1)))"
        
        sheet1[f"AX{r}"] = f"=U{r}+X{r}+Y{r}+AC{r}"
        sheet1[f"AY{r}"] = f"=AI{r}"
        sheet1[f"AZ{r}"] = f"=ROUND((AX{r}/20)*30+(AY{r}/14)*70,0)"
        sheet1[f"BA{r}"] = f"=IF((AZ{r}>=60),3,IF(AND(AZ{r}<60,AZ{r}>=50),2,IF(AZ{r}<50,1)))"
        
        sheet1[f"BB{r}"] = f"=V{r}+Z{r}+AA{r}+AD{r}"
        sheet1[f"BC{r}"] = f"=AJ{r}"
        sheet1[f"BD{r}"] = f"=ROUND((BB{r}/20)*30+(BC{r}/14)*70,0)"
        sheet1[f"BE{r}"] = f"=IF((BD{r}>=60),3,IF(AND(BD{r}<60,BD{r}>=50),2,IF(BD{r}<50,1)))"
        
        # Style CO columns for student row r
        for col_let in co_grids:
            cell = sheet1[f"{col_let}{r}"]
            cell.font = font_bold_math_text if col_let in ("AO", "AS", "AW", "BA", "BE") else font_math_text
            cell.alignment = align_center
            cell.border = border_thin
            
        sheet1.row_dimensions[r].height = 15.6

    # ----------------------------------------------------
    # BOTTOM SUMMARY ROW (LAST_ROW + 3)
    # ----------------------------------------------------
    summary_cols = ["AN", "AO", "AR", "AS", "AV", "AW", "AZ", "BA", "BD", "BE"]
    for col_let in summary_cols:
        cell = sheet1[f"{col_let}{summary_row}"]
        cell.value = f"=SUM({col_let}14:{col_let}{LAST_ROW})/L5"
        cell.font = Font(name="Calibri", size=11, bold=True)
        cell.alignment = align_center
        cell.border = border_thin
        
    for c in range(1, 58):
        cell = sheet1.cell(row=summary_row, column=c)
        if not cell.border or cell.border.top is None:
            cell.border = border_thin
            
    # Row summary labels (summary_row + 2)
    # Merges: AN280:AO280 -> C01, etc.
    summary_labels = [
        ("AN", "AO", "C01"), ("AR", "AS", "C02"), ("AV", "AW", "C03"), ("AZ", "BA", "C04"), ("BD", "BE", "C05")
    ]
    for c1, c2, val in summary_labels:
        sheet1.merge_cells(f"{c1}{summary_row + 2}:{c2}{summary_row + 2}")
        cell = sheet1[f"{c1}{summary_row + 2}"]
        cell.value = val
        style_range(sheet1, f"{c1}{summary_row + 2}:{c2}{summary_row + 2}", font=font_red_text, alignment=align_center, border=border_thin)

    # Apply column widths dynamically based on inspected sizes
    col_widths = {
        "A": 5.5, "B": 32.0, "C": 8.0, "D": 13.0, "E": 8.5, "F": 8.0, "G": 9.3,
        "H": 8.1, "I": 8.4, "J": 10.6, "K": 4.1, "L": 5.4, "M": 5.0, "N": 4.4, "O": 5.0, "P": 5.0, "Q": 5.0, "R": 5.0,
        "S": 13.0, "T": 4.1, "U": 8.1, "V": 8.1, "W": 5.0, "X": 5.0, "Y": 5.0, "Z": 5.0, "AA": 5.0, "AB": 5.0, "AC": 5.0, "AD": 5.0,
        "AE": 5.0, "AF": 6.4, "AG": 6.4, "AH": 6.4, "AI": 6.4, "AJ": 6.4, "AK": 13.0,
        "AL": 13.0, "AM": 8.0, "AN": 6.5, "AO": 8.3,
        "AP": 13.0, "AQ": 8.0, "AR": 6.5, "AS": 8.3,
        "AT": 13.0, "AU": 8.0, "AV": 6.5, "AW": 8.3,
        "AX": 13.0, "AY": 8.0, "AZ": 6.5, "BA": 8.3,
        "BB": 13.0, "BC": 8.0, "BD": 6.5, "BE": 8.3,
    }
    for col_let, width in col_widths.items():
        sheet1.column_dimensions[col_let].width = width

    # ----------------------------------------------------
    # SHEET 2: ATTAINMENT OF CO
    # ----------------------------------------------------
    sheet2 = wb.create_sheet(title="Attainment of CO")
    sheet2.views.sheetView[0].showGridLines = True
    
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
    
    sheet2["D4"] = "='1'!L6"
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
    
    sheet2["D5"] = "='1'!C6"
    sheet2["D5"].font = Font(name="Times New Roman", size=11)
    sheet2["D5"].alignment = align_left
    
    sheet2.merge_cells("B6:C6")
    sheet2["B6"] = "Student Strength:"
    sheet2["B6"].font = Font(name="Times New Roman", size=11)
    sheet2["B6"].alignment = align_left
    
    sheet2["D6"] = "='1'!L5"
    sheet2["D6"].font = Font(name="Times New Roman", size=11)
    sheet2["D6"].alignment = align_left
    
    sheet2.merge_cells("J6:L6")
    sheet2["J6"] = "Faculty Name      :"
    sheet2["J6"].font = Font(name="Times New Roman", size=11)
    sheet2["J6"].alignment = align_left
    
    sheet2["M6"] = config.faculty_name
    sheet2["M6"].font = Font(name="Times New Roman", size=11)
    sheet2["M6"].alignment = align_left
    
    sheet2.merge_cells("B7:C7")
    sheet2["B7"] = "Name of the Course:  "
    sheet2["B7"].font = Font(name="Times New Roman", size=11)
    sheet2["B7"].alignment = align_left
    
    sheet2["D7"] = "='1'!C5"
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
    
    # Table Rows 11 to 15
    for co_idx in range(1, 6):
        r = 10 + co_idx
        sheet2.cell(row=r, column=2, value=f"CO {co_idx}").font = Font(name="Cambria", size=11)
        sheet2.cell(row=r, column=2).alignment = align_center
        sheet2.cell(row=r, column=2).border = border_thin
        
        # Col Letters in sheet 1 for AO, AS, AW, BA, BE
        col_letters = ["AO", "AS", "AW", "BA", "BE"]
        c_let = col_letters[co_idx - 1]
        
        # Merges for Count and Percentage
        sheet2.merge_cells(f"C{r}:D{r}")
        sheet2.merge_cells(f"E{r}:F{r}")
        sheet2.merge_cells(f"G{r}:H{r}")
        sheet2.merge_cells(f"I{r}:J{r}")
        sheet2.merge_cells(f"K{r}:L{r}")
        sheet2.merge_cells(f"M{r}:N{r}")
        
        # Dynamic COUNTIF for attainment levels
        sheet2[f"C{r}"] = f"=COUNTIF('1'!{c_let}14:{c_let}{LAST_ROW},1)"
        sheet2[f"G{r}"] = f"=COUNTIF('1'!{c_let}14:{c_let}{LAST_ROW},2)"
            
        sheet2[f"K{r}"] = f"=COUNTIF('1'!{c_let}14:{c_let}{LAST_ROW},3)"
        
        sheet2[f"E{r}"] = f"=(C{r}/D6)*100"
        sheet2[f"I{r}"] = f"=(G{r}/D6)*100"
        sheet2[f"M{r}"] = f"=(K{r}/D6)*100"
        
        # Style range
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
    data_lvl1 = Reference(sheet2, min_col=5, min_row=11, max_row=15) # Col E
    data_lvl2 = Reference(sheet2, min_col=9, min_row=11, max_row=15) # Col I
    data_lvl3 = Reference(sheet2, min_col=13, min_row=11, max_row=15) # Col M
    cats = Reference(sheet2, min_col=2, min_row=11, max_row=15) # Col B
    
    # Add data to chart
    chart.add_data(data_lvl1, titles_from_data=False)
    chart.add_data(data_lvl2, titles_from_data=False)
    chart.add_data(data_lvl3, titles_from_data=False)
    chart.set_categories(cats)
    from openpyxl.chart.series import SeriesLabel
    chart.series[0].title = SeriesLabel(v="Level 1")
    chart.series[1].title = SeriesLabel(v="Level 2")
    chart.series[2].title = SeriesLabel(v="Level 3")
    
    # Colors
    chart.series[0].graphicalProperties.solidFill = "4F81BD" # Steel Blue
    chart.series[1].graphicalProperties.solidFill = "C0504D" # Brick Red
    chart.series[2].graphicalProperties.solidFill = "9BBB59" # Olive Green
    
    # Position legend on the right and disable overlay to prevent overlapping the plot area
    chart.legend.position = "r"
    chart.legend.overlay = False
    
    chart.width = 15
    chart.height = 7.5
    
    sheet2.add_chart(chart, "B17")

    # ----------------------------------------------------
    # PO MAPPING MATRIX (Row 36 to 43)
    # ----------------------------------------------------
    # Headers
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
        
    # Table rows 38 to 42 (CO1 to CO5)
    sheet2.merge_cells("A38:A42")
    sheet2["A38"] = "=D7"
    style_range(sheet2, "A38:A42", font=Font(name="Times New Roman", size=11), alignment=align_center, border=border_thin)
    
    summary_cols_sheet1 = ["AO", "AS", "AW", "BA", "BE"]
    
    for co_idx in range(1, 6):
        r = 37 + co_idx
        sheet2.cell(row=r, column=2, value=f"CO{co_idx}").font = Font(name="Times New Roman", size=11)
        sheet2.cell(row=r, column=2).alignment = align_center
        sheet2.cell(row=r, column=2).border = border_thin
        
        sheet2.cell(row=r, column=3, value=f"='1'!{summary_cols_sheet1[co_idx - 1]}{summary_row}").font = Font(name="Times New Roman", size=11)
        sheet2.cell(row=r, column=3).alignment = align_center
        sheet2.cell(row=r, column=3).border = border_thin
        
        # PO mapping contribution values
        co_map = config.po_mapping.get(f"CO{co_idx}", {})
        for col_idx, label in enumerate(po_labels):
            col_let = openpyxl.utils.get_column_letter(4 + col_idx)
            val = co_map.get(label)
            cell = sheet2[f"{col_let}{r}"]
            if val is not None and val != "":
                cell.value = int(val)
            else:
                cell.value = None
            cell.font = Font(name="Times New Roman", size=10)
            cell.alignment = align_center
            cell.border = border_medium  # Thick border on mapping items!
            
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
        
    for c in range(1, 19):
        cell = sheet2.cell(row=43, column=c)
        if not cell.border or cell.border.top is None:
            cell.border = border_thin
            
    # Set sheet 2 column widths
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

    # Save
    wb.save(output_path)
    wb.close()
