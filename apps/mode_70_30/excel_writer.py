import re
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.chart import BarChart, Reference, Series
from openpyxl.chart.series import SeriesLabel
from openpyxl.utils import column_index_from_string, get_column_letter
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

    has_student_names = any(bool(str(s.get("student_name") or "").strip()) for s in students)
    # Remove duplicate "Average of MID I and MID II" (base col 4) always,
    # and omit "Student Name" (base col 3) unless names are provided in input.
    max_table_col = 58 if has_student_names else 57
    last_col_letter = get_column_letter(max_table_col)

    def _col_idx(base_idx):
        if base_idx <= 2:
            return base_idx
        if base_idx == 3:
            return 3 if has_student_names else 3
        # base_idx >= 5 shifts by -1 (no col 4) or -2 (no col 3 & no col 4)
        return base_idx - 1 if has_student_names else base_idx - 2

    def _col_let(base_letter):
        idx = column_index_from_string(base_letter)
        return get_column_letter(_col_idx(idx))

    def _shift_coord(coord):
        m = re.match(r'^([A-Z]+)(\d+)$', coord)
        if not m:
            return coord
        return f"{_col_let(m.group(1))}{m.group(2)}"

    def _rng(base_rng):
        return ':'.join(_shift_coord(p) for p in base_rng.split(':'))

    def _f(formula_str):
        return re.sub(r'(?<!\$)\b([A-Z]{1,2})(\d+)\b', lambda m: f"{_col_let(m.group(1))}{m.group(2)}", formula_str)

    # Enable full calculation on load
    wb.calculation.fullCalcOnLoad = True

    college_name = config.college_name or "MALLA REDDY ENGINEERING COLLEGE (AUTONOMOUS)"
    college_address = config.college_address or "Maisammaguda, Dhulappally (via), Kompally (PO), Secunderabad -500100"
    department = config.department or "Department of Computer Science and Engineering"
    regulation = config.regulation or "MR20 Regulations"

    # Stylings
    font_title = Font(name="Times New Roman", size=16, bold=True)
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

    # Set Metadata rows (1-4) matching ProgrammingforProblemSolving-1.xlsx
    sheet1.merge_cells(f"A1:{last_col_letter}1")
    sheet1["A1"] = college_name
    style_range(sheet1, f"A1:{last_col_letter}1", font=font_title, alignment=align_center)
    sheet1.row_dimensions[1].height = 20.25

    sheet1.merge_cells(f"A2:{last_col_letter}2")
    sheet1["A2"] = college_address
    style_range(sheet1, f"A2:{last_col_letter}2", font=Font(name="Times New Roman", size=16), alignment=align_center)
    sheet1.row_dimensions[2].height = 21.0

    sheet1.merge_cells(f"A3:{last_col_letter}3")
    sheet1["A3"] = department
    style_range(sheet1, f"A3:{last_col_letter}3", font=Font(name="Times New Roman", size=16, bold=True), alignment=align_center)
    sheet1.row_dimensions[3].height = 20.4

    sheet1.merge_cells(f"A4:{last_col_letter}4")
    sheet1["A4"] = regulation
    style_range(sheet1, f"A4:{last_col_letter}4", font=Font(name="Times New Roman", size=16), alignment=align_center)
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
    cie_rng = _rng("J8:AG8")
    sheet1.merge_cells(cie_rng)
    sheet1[cie_rng.split(":")[0]] = "Continuous Internal Evaluation (CIE)"
    style_range(sheet1, cie_rng, font=font_header_large, alignment=align_center, border=border_thin)

    see_rng = _rng("AH8:AM8")
    sheet1.merge_cells(see_rng)
    sheet1[see_rng.split(":")[0]] = "Semester End Examination (SEE)"
    style_range(sheet1, see_rng, font=font_header_large, alignment=align_center, border=border_thin)

    co_headers = [
        ("AN8:AQ8", "CO1"), ("AR8:AU8", "CO2"), ("AV8:AY8", "CO3"), ("AZ8:BC8", "CO4"), ("BD8:BG8", "CO5")
    ]
    for base_r_range, co_name in co_headers:
        r_range = _rng(base_r_range)
        sheet1.merge_cells(r_range)
        sheet1[r_range.split(":")[0]] = co_name
        style_range(sheet1, r_range, font=font_header_large, alignment=align_center, border=border_thin)

    sheet1.row_dimensions[8].height = 15.75

    # Merge vertical headers (Row 9 to 12)
    vert_headers = [
        ("A9:A12", "S. No"), ("B9:B12", "Hall Ticket.No"),
    ]
    if has_student_names:
        vert_headers.append(("C9:C12", "Student Name"))
    vert_headers.extend([
        ("E9:E12", "MID I"), ("F9:F12", "MID II"),
        ("G9:G12", "Average of Mids"), ("H9:H12", "Mid marks scaled down to 30 marks"), ("I9:I12", "End Semester"),
        ("U9:U12", "TM"), ("AG9:AG12", "TM"), ("AM9:AM12", "TM")
    ])
    for base_r_range, val in vert_headers:
        r_range = _rng(base_r_range)
        sheet1.merge_cells(r_range)
        top_cell = sheet1[r_range.split(":")[0]]
        top_cell.value = val
        style_range(sheet1, r_range, font=font_header_co, alignment=align_center, border=border_thin)

    # Question sub-headers Row 9
    mid1_hdr_rng = _rng("J9:T9")
    sheet1.merge_cells(mid1_hdr_rng)
    sheet1[mid1_hdr_rng.split(":")[0]] = "MID I Examination"
    style_range(sheet1, mid1_hdr_rng, font=font_header_co, alignment=align_center, border=border_thin)

    mid2_hdr_rng = _rng("V9:AF9")
    sheet1.merge_cells(mid2_hdr_rng)
    sheet1[mid2_hdr_rng.split(":")[0]] = "MID II Examination"
    style_range(sheet1, mid2_hdr_rng, font=font_header_co, alignment=align_center, border=border_thin)

    partb_hdr_rng = _rng("AH9:AL10")
    sheet1.merge_cells(partb_hdr_rng)
    sheet1[partb_hdr_rng.split(":")[0]] = "PART B (70 M)"
    style_range(sheet1, partb_hdr_rng, font=font_header_co, alignment=align_center, border=border_thin)

    # CO grid sub-headers (Row 9-12)
    base_co_grids = ["AN", "AO", "AP", "AQ", "AR", "AS", "AT", "AU", "AV", "AW", "AX", "AY", "AZ", "BA", "BB", "BC", "BD", "BE", "BF", "BG"]
    co_grid_labels = {
        "AN": "MID", "AO": "SEE", "AP": "TS", "AQ": "AW",
        "AR": "MID", "AS": "SEE", "AT": "TS", "AU": "AW",
        "AV": "MID", "AW": "SEE", "AX": "TS", "AY": "AW",
        "AZ": "MID", "BA": "SEE", "BB": "TS", "BC": "AW",
        "BD": "MID", "BE": "SEE", "BF": "TS", "BG": "AW",
    }
    co_grids = [_col_let(c) for c in base_co_grids]
    aw_cols_actual = {_col_let(c) for c in ("AQ", "AU", "AY", "BC", "BG")}
    for base_col_let in base_co_grids:
        col_let = _col_let(base_col_let)
        r_range = f"{col_let}9:{col_let}12"
        sheet1.merge_cells(r_range)
        sheet1[f"{col_let}9"] = co_grid_labels[base_col_let]
        style_range(sheet1, r_range, font=font_header_co, alignment=align_center, border=border_thin)

    sheet1.row_dimensions[9].height = 18.75

    # Row 10 Objective/Subjective/Assignment merges
    row10_merges = [
        ("J10:L10", "Objective (20 M)"), ("M10:Q10", "Subjective (25 M)"), ("R10:T10", "Assignment (5M)  "),
        ("V10:X10", "Objective (20 M)"), ("Y10:AC10", "Subjective (25 M)"), ("AD10:AF10", "Assignment (5M)  ")
    ]
    for base_r_range, val in row10_merges:
        r_range = _rng(base_r_range)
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
    for base_col_let, val in row11_vals.items():
        col_let = _col_let(base_col_let)
        cell = sheet1[f"{col_let}11"]
        cell.value = val
        cell.font = font_header_small
        cell.alignment = align_center
        cell.border = border_thin

    for c in range(1, max_table_col + 1):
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
    for base_col_let, val in row12_vals.items():
        col_let = _col_let(base_col_let)
        cell = sheet1[f"{col_let}12"]
        cell.value = val
        cell.font = font_header_small
        cell.alignment = align_center
        cell.border = border_thin

    for c in range(1, max_table_col + 1):
        cell = sheet1.cell(row=12, column=c)
        if not cell.border or cell.border.top is None:
            cell.border = border_thin

    sheet1.row_dimensions[12].height = 19.5

    # ----------------------------------------------------
    # ROW 13: MAX MARKS & FORMULAS ROW
    # ----------------------------------------------------
    for base_coord, val_or_f in [
        ("E13", 50),
        ("F13", 50),
        ("G13", _f("=AVERAGE(E13,F13)")),
        ("H13", _f("=G13*0.6")),
        ("I13", 70),
    ]:
        coord = _shift_coord(base_coord)
        sheet1[coord] = val_or_f
        sheet1[coord].font = font_header_co
        sheet1[coord].alignment = align_center
        sheet1[coord].border = border_thin

    # J13 to T13 (MID I Q Max)
    mid1_max_vals = [8, 8, 4, 5, 5, 5, 5, 5, 2, 2, 1]
    for idx, val in enumerate(mid1_max_vals):
        col_let = get_column_letter(_col_idx(10 + idx))
        cell = sheet1[f"{col_let}13"]
        cell.value = val
        cell.font = font_header_co
        cell.alignment = align_center
        cell.border = border_thin

    u13 = _shift_coord("U13")
    sheet1[u13] = _f("=J13+K13+L13+M13+N13+O13+P13+Q13+R13+S13+T13")
    sheet1[u13].font = font_header_co
    sheet1[u13].alignment = align_center
    sheet1[u13].border = border_thin

    # V13 to AF13 (MID II Q Max)
    mid2_max_vals = [4, 8, 8, 5, 5, 5, 5, 5, 1, 2, 2]
    for idx, val in enumerate(mid2_max_vals):
        col_let = get_column_letter(_col_idx(22 + idx))
        cell = sheet1[f"{col_let}13"]
        cell.value = val
        cell.font = font_header_co
        cell.alignment = align_center
        cell.border = border_thin

    ag13 = _shift_coord("AG13")
    sheet1[ag13] = _f("=SUM(V13:AF13)")
    sheet1[ag13].font = font_header_co
    sheet1[ag13].alignment = align_center
    sheet1[ag13].border = border_thin

    # AH13 to AL13 (SEE Q Max)
    see_max_vals = [14, 14, 14, 14, 14]
    for idx, val in enumerate(see_max_vals):
        col_let = get_column_letter(_col_idx(34 + idx))
        cell = sheet1[f"{col_let}13"]
        cell.value = val
        cell.font = font_header_co
        cell.alignment = align_center
        cell.border = border_thin

    am13 = _shift_coord("AM13")
    sheet1[am13] = _f("=SUM(AH13:AL13)")
    sheet1[am13].font = font_header_co
    sheet1[am13].alignment = align_center
    sheet1[am13].border = border_thin

    # Row 13 CO grids formulas & max marks
    row13_co_defs = [
        ("AN", "=J13+M13+N13+R13", "AO", "=AH13", "AP", 100, "AQ", "=IF((AP13>=60),3,IF(AND(AP13<60,AP13>=50),2,IF(AP13<50,1)))"),
        ("AR", "=K13+O13+P13+S13", "AS", "=AI13", "AT", 100, "AU", "=IF((AT13>=60),3,IF(AND(AT13<60,AT13>=50),2,IF(AT13<50,1)))"),
        ("AV", "=L13+Q13+T13+V13+Y13+AD13", "AW", "=AJ13", "AX", 100, "AY", "=IF((AX13>=60),3,IF(AND(AX13<60,AX13>=50),2,IF(AX13<50,1)))"),
        ("AZ", "=W13+Z13+AA13+AE13", "BA", "=AK13", "BB", 100, "BC", "=IF((BB13>=60),3,IF(AND(BB13<60,BB13>=50),2,IF(BB13<50,1)))"),
        ("BD", "=X13+AB13+AC13+AF13", "BE", "=AL13", "BF", 100, "BG", "=IF((BF13>=60),3,IF(AND(BF13<60,BF13>=50),2,IF(BF13<50,1)))"),
    ]
    for bc_mid, f_mid, bc_see, f_see, bc_ts, v_ts, bc_aw, f_aw in row13_co_defs:
        c_mid = _col_let(bc_mid)
        c_see = _col_let(bc_see)
        c_ts = _col_let(bc_ts)
        c_aw = _col_let(bc_aw)
        sheet1[f"{c_mid}13"] = _f(f_mid)
        sheet1[f"{c_see}13"] = _f(f_see)
        sheet1[f"{c_ts}13"] = v_ts
        sheet1[f"{c_aw}13"] = _f(f_aw)
        for c_let in (c_mid, c_see, c_ts, c_aw):
            sheet1[f"{c_let}13"].font = font_header_co
            sheet1[f"{c_let}13"].alignment = align_center
            sheet1[f"{c_let}13"].border = border_thin

    # Cache Row 13 formula values for Protected View
    for base_coord, cached_val in [
        ("G13", 50), ("H13", 30), ("U13", 50), ("AG13", 50), ("AM13", 70),
        ("AN13", 20), ("AO13", 14), ("AQ13", 3),
        ("AR13", 20), ("AS13", 14), ("AU13", 3),
        ("AV13", 20), ("AW13", 14), ("AY13", 3),
        ("AZ13", 20), ("BA13", 14), ("BC13", 3),
        ("BD13", 20), ("BE13", 14), ("BG13", 3),
    ]:
        cache1[_shift_coord(base_coord)] = cached_val

    for c in range(1, max_table_col + 1):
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

        # Col C: Student Name (only if present)
        if has_student_names:
            st_name = s.get("student_name", "")
            sheet1.cell(row=r, column=3, value=st_name if st_name else None).font = font_student_text
            sheet1.cell(row=r, column=3).alignment = align_left if st_name else align_center
            sheet1.cell(row=r, column=3).border = border_thin

        # MID I Total
        c_mid1 = _col_idx(5)
        sheet1.cell(row=r, column=c_mid1, value=s["mid1"]).font = font_student_text
        sheet1.cell(row=r, column=c_mid1).alignment = align_center
        sheet1.cell(row=r, column=c_mid1).border = border_thin

        # MID II Total
        c_mid2 = _col_idx(6)
        sheet1.cell(row=r, column=c_mid2, value=s["mid2"]).font = font_student_text
        sheet1.cell(row=r, column=c_mid2).alignment = align_center
        sheet1.cell(row=r, column=c_mid2).border = border_thin

        # Average of Mids (kept ONCE cleanly)
        c_avg = _col_idx(7)
        cell_avg = sheet1.cell(row=r, column=c_avg, value=_f(f"=AVERAGE(E{r},F{r})"))
        cell_avg.font = font_math_text
        cell_avg.alignment = align_center
        cell_avg.border = border_thin
        cell_avg.number_format = '0'

        # Mid marks scaled down to 30 marks
        c_scaled = _col_idx(8)
        cell_scaled = sheet1.cell(row=r, column=c_scaled, value=_f(f"=G{r}*0.6"))
        cell_scaled.font = font_math_text
        cell_scaled.alignment = align_center
        cell_scaled.border = border_thin
        cell_scaled.number_format = '0'

        # End Semester
        c_see = _col_idx(9)
        sheet1.cell(row=r, column=c_see, value=s["see"]).font = font_student_text
        sheet1.cell(row=r, column=c_see).alignment = align_center
        sheet1.cell(row=r, column=c_see).border = border_thin

        # Write MID I question marks (base cols 10 to 20, J to T)
        for q_idx, q_val in enumerate(s["mid1_q_wise"]):
            col_let = get_column_letter(_col_idx(10 + q_idx))
            cell = sheet1[f"{col_let}{r}"]
            cell.value = q_val
            cell.font = font_math_text
            cell.alignment = align_center
            cell.border = border_thin

        # MID I Total TM Formula (base col 21, U)
        c_u = _col_idx(21)
        sheet1.cell(row=r, column=c_u, value=_f(f"=J{r}+K{r}+L{r}+M{r}+N{r}+O{r}+P{r}+Q{r}+R{r}+S{r}+T{r}")).font = font_math_text
        sheet1.cell(row=r, column=c_u).alignment = align_center
        sheet1.cell(row=r, column=c_u).border = border_thin

        # Write MID II question marks (base cols 22 to 32, V to AF)
        for q_idx, q_val in enumerate(s["mid2_q_wise"]):
            col_let = get_column_letter(_col_idx(22 + q_idx))
            cell = sheet1[f"{col_let}{r}"]
            cell.value = q_val
            cell.font = font_math_text
            cell.alignment = align_center
            cell.border = border_thin

        # MID II Total TM Formula (base col 33, AG)
        c_ag = _col_idx(33)
        sheet1.cell(row=r, column=c_ag, value=_f(f"=SUM(V{r}:AF{r})")).font = font_math_text
        sheet1.cell(row=r, column=c_ag).alignment = align_center
        sheet1.cell(row=r, column=c_ag).border = border_thin

        # Write SEE Part B marks (base cols 34 to 38, AH to AL)
        for q_idx, q_val in enumerate(s["see_q_wise"]):
            col_let = get_column_letter(_col_idx(34 + q_idx))
            cell = sheet1[f"{col_let}{r}"]
            cell.value = q_val
            cell.font = font_math_text
            cell.alignment = align_center
            cell.border = border_thin

        # SEE Total TM Formula (base col 39, AM)
        c_am = _col_idx(39)
        sheet1.cell(row=r, column=c_am, value=_f(f"=SUM(AH{r}:AL{r})")).font = font_math_text
        sheet1.cell(row=r, column=c_am).alignment = align_center
        sheet1.cell(row=r, column=c_am).border = border_thin

        # Write CO grid formulas for student row r
        # CO1 (AN, AO, AP, AQ)
        sheet1[_shift_coord(f"AN{r}")] = _f(f"=J{r}+M{r}+N{r}+R{r}")
        sheet1[_shift_coord(f"AO{r}")] = _f(f"=AH{r}")
        sheet1[_shift_coord(f"AP{r}")] = _f(f"=ROUND((AN{r}/20)*30+(AO{r}/14)*70,0)")
        sheet1[_shift_coord(f"AQ{r}")] = _f(f"=IF((AP{r}>=60),3,IF(AND(AP{r}<60,AP{r}>=50),2,IF(AP{r}<50,1)))")

        # CO2 (AR, AS, AT, AU)
        sheet1[_shift_coord(f"AR{r}")] = _f(f"=K{r}+O{r}+P{r}+S{r}")
        sheet1[_shift_coord(f"AS{r}")] = _f(f"=AI{r}")
        sheet1[_shift_coord(f"AT{r}")] = _f(f"=ROUND((AR{r}/20)*30+(AS{r}/14)*70,0)")
        sheet1[_shift_coord(f"AU{r}")] = _f(f"=IF((AT{r}>=60),3,IF(AND(AT{r}<60,AT{r}>=50),2,IF(AT{r}<50,1)))")

        # CO3 (AV, AW, AX, AY)
        sheet1[_shift_coord(f"AV{r}")] = _f(f"=L{r}+Q{r}+T{r}+V{r}+Y{r}+AD{r}")
        sheet1[_shift_coord(f"AW{r}")] = _f(f"=AJ{r}")
        sheet1[_shift_coord(f"AX{r}")] = _f(f"=ROUND((AV{r}/20)*30+(AW{r}/14)*70,0)")
        sheet1[_shift_coord(f"AY{r}")] = _f(f"=IF((AX{r}>=60),3,IF(AND(AX{r}<60,AX{r}>=50),2,IF(AX{r}<50,1)))")

        # CO4 (AZ, BA, BB, BC)
        sheet1[_shift_coord(f"AZ{r}")] = _f(f"=W{r}+Z{r}+AA{r}+AE{r}")
        sheet1[_shift_coord(f"BA{r}")] = _f(f"=AK{r}")
        sheet1[_shift_coord(f"BB{r}")] = _f(f"=ROUND((AZ{r}/20)*30+(BA{r}/14)*70,0)")
        sheet1[_shift_coord(f"BC{r}")] = _f(f"=IF((BB{r}>=60),3,IF(AND(BB{r}<60,BB{r}>=50),2,IF(BB{r}<50,1)))")

        # CO5 (BD, BE, BF, BG)
        sheet1[_shift_coord(f"BD{r}")] = _f(f"=X{r}+AB{r}+AC{r}+AF{r}")
        sheet1[_shift_coord(f"BE{r}")] = _f(f"=AL{r}")
        sheet1[_shift_coord(f"BF{r}")] = _f(f"=ROUND((BD{r}/20)*30+(BE{r}/14)*70,0)")
        sheet1[_shift_coord(f"BG{r}")] = _f(f"=IF((BF{r}>=60),3,IF(AND(BF{r}<60,BF{r}>=50),2,IF(BF{r}<50,1)))")

        # Style CO columns for student row r
        for col_let in co_grids:
            cell = sheet1[f"{col_let}{r}"]
            cell.font = font_bold_math_text if col_let in aw_cols_actual else font_math_text
            cell.alignment = align_center
            cell.border = border_thin
            cell.number_format = '0'

        # Populate formula cache for Protected View
        avg_mid = (s["mid1"] + s["mid2"]) / 2.0
        scaled_mid = avg_mid * 0.6
        cache1[_shift_coord(f"G{r}")] = avg_mid
        cache1[_shift_coord(f"H{r}")] = scaled_mid
        cache1[_shift_coord(f"U{r}")] = s["mid1"]
        cache1[_shift_coord(f"AG{r}")] = s["mid2"]
        cache1[_shift_coord(f"AM{r}")] = s["see"]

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

        cache1[_shift_coord(f"AN{r}")] = co1_mid
        cache1[_shift_coord(f"AO{r}")] = co1_see
        cache1[_shift_coord(f"AP{r}")] = co1_ts
        cache1[_shift_coord(f"AQ{r}")] = co1_aw

        cache1[_shift_coord(f"AR{r}")] = co2_mid
        cache1[_shift_coord(f"AS{r}")] = co2_see
        cache1[_shift_coord(f"AT{r}")] = co2_ts
        cache1[_shift_coord(f"AU{r}")] = co2_aw

        cache1[_shift_coord(f"AV{r}")] = co3_mid
        cache1[_shift_coord(f"AW{r}")] = co3_see
        cache1[_shift_coord(f"AX{r}")] = co3_ts
        cache1[_shift_coord(f"AY{r}")] = co3_aw

        cache1[_shift_coord(f"AZ{r}")] = co4_mid
        cache1[_shift_coord(f"BA{r}")] = co4_see
        cache1[_shift_coord(f"BB{r}")] = co4_ts
        cache1[_shift_coord(f"BC{r}")] = co4_aw

        cache1[_shift_coord(f"BD{r}")] = co5_mid
        cache1[_shift_coord(f"BE{r}")] = co5_see
        cache1[_shift_coord(f"BF{r}")] = co5_ts
        cache1[_shift_coord(f"BG{r}")] = co5_aw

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
    base_summary_cols = ["AP", "AQ", "AT", "AU", "AX", "AY", "BB", "BC", "BF", "BG"]
    for base_col_let in base_summary_cols:
        col_let = _col_let(base_col_let)
        cell = sheet1[f"{col_let}{summary_row}"]
        cell.value = f"=SUM({col_let}14:{col_let}{LAST_ROW})/N5"
        cell.font = Font(name="Calibri", size=11, bold=True)
        cell.alignment = align_center
        cell.border = border_thin
        cell.number_format = '0.00' if col_let in aw_cols_actual else '0.00'

    if N > 0:
        for co_i, (bc_ts, bc_aw) in enumerate([("AP", "AQ"), ("AT", "AU"), ("AX", "AY"), ("BB", "BC"), ("BF", "BG")]):
            cache1[_shift_coord(f"{bc_ts}{summary_row}")] = sum(co_ts_lists[co_i]) / N
            cache1[_shift_coord(f"{bc_aw}{summary_row}")] = sum(co_aw_lists[co_i]) / N

    for c in range(1, max_table_col + 1):
        cell = sheet1.cell(row=summary_row, column=c)
        if not cell.border or cell.border.top is None:
            cell.border = border_thin

    # Row summary labels (summary_row + 2)
    summary_labels = [
        ("AP", "AQ", "C01"), ("AT", "AU", "C02"), ("AX", "AY", "C03"), ("BB", "BC", "C04"), ("BF", "BG", "C05")
    ]
    for bc1, bc2, val in summary_labels:
        c1, c2 = _col_let(bc1), _col_let(bc2)
        sheet1.merge_cells(f"{c1}{summary_row + 2}:{c2}{summary_row + 2}")
        cell = sheet1[f"{c1}{summary_row + 2}"]
        cell.value = val
        style_range(sheet1, f"{c1}{summary_row + 2}:{c2}{summary_row + 2}", font=font_red_text, alignment=align_center, border=border_thin)

    # Column widths based on reference template
    base_col_widths = {
        "A": 5.6, "B": 13.6, "C": 20.0, "E": 8.0, "F": 10.0, "G": 9.5, "H": 11.0, "I": 9.5,
        "J": 8.1, "K": 8.4, "L": 10.7, "M": 4.5, "N": 5.4, "O": 5.0, "P": 4.5, "Q": 6.1, "R": 5.7, "S": 6.5, "T": 5.0,
        "U": 6.5, "V": 6.7, "W": 8.6, "X": 9.7, "Y": 4.6, "Z": 4.5, "AA": 5.3, "AB": 5.0, "AC": 4.6, "AD": 7.0, "AE": 6.9, "AF": 6.4,
        "AG": 6.5, "AH": 6.4, "AI": 6.6, "AJ": 6.6, "AK": 6.3, "AL": 6.1, "AM": 6.5,
        "AN": 6.5, "AO": 6.5, "AP": 6.6, "AQ": 8.3,
        "AR": 6.6, "AS": 6.7, "AT": 5.8, "AU": 5.8,
        "AV": 5.8, "AW": 5.8, "AX": 5.8, "AY": 5.8,
        "AZ": 5.8, "BA": 5.8, "BB": 5.8, "BC": 5.8,
        "BD": 5.8, "BE": 6.5, "BF": 5.8, "BG": 5.8,
    }
    for base_col_let, width in base_col_widths.items():
        if base_col_let == "C" and not has_student_names:
            continue
        sheet1.column_dimensions[_col_let(base_col_let)].width = width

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
    sheet2["A1"] = college_name
    style_range(sheet2, "A1:R1", font=Font(name="Times New Roman", size=12, bold=True), alignment=align_center)
    sheet2.row_dimensions[1].height = 20.0

    sheet2.merge_cells("A2:R2")
    sheet2["A2"] = department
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
    sheet2["J4"] = regulation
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
    attainment_col_letters = [_col_let(c) for c in ["AQ", "AU", "AY", "BC", "BG"]]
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

        sheet2[f"E{r}"].number_format = '0.0'
        sheet2[f"I{r}"].number_format = '0.0'
        sheet2[f"M{r}"].number_format = '0.0'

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

    data_lvl1 = Reference(sheet2, min_col=5, min_row=11, max_row=15)
    data_lvl2 = Reference(sheet2, min_col=9, min_row=11, max_row=15)
    data_lvl3 = Reference(sheet2, min_col=13, min_row=11, max_row=15)
    cats = Reference(sheet2, min_col=2, min_row=11, max_row=15)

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
        col_let = get_column_letter(4 + col_idx)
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

        c_summary = attainment_col_letters[co_idx - 1]
        c_att = sheet2.cell(row=r, column=3, value=f"='1'!{c_summary}{summary_row}")
        c_att.font = Font(name="Times New Roman", size=11)
        c_att.alignment = align_center
        c_att.border = border_thin
        c_att.number_format = '0.00'
        avg_co = sum(co_aw_lists[co_idx - 1]) / N if N > 0 else 0.0
        cache2[f"C{r}"] = avg_co

        co_map = mapping.get(f"CO{co_idx}", {})
        for col_idx, label in enumerate(po_labels):
            col_let = get_column_letter(4 + col_idx)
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
        col_let = get_column_letter(4 + col_idx)
        cell = sheet2[f"{col_let}43"]
        cell.value = f"=IF(SUM({col_let}38:{col_let}42)=0,0,(SUM(C38*{col_let}38)+(C39*{col_let}39)+(C40*{col_let}40)+(C41*{col_let}41)+(C42*{col_let}42))/SUM({col_let}38:{col_let}42))"
        cell.font = Font(name="Times New Roman", size=11, bold=True)
        cell.alignment = align_center
        cell.border = border_thin
        cell.number_format = '0.00'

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
        letter = get_column_letter(col)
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
