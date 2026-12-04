import re
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.chart import BarChart, Reference, Series
from openpyxl.chart.series import SeriesLabel
from openpyxl.utils import column_index_from_string, get_column_letter
import apps.core.excel_utils
from .calc_engine import (
    MID1_Q_MAX,
    MID2_Q_MAX,
    PPT_Q_MAX,
    SEE_Q_MAX,
    compute_student_co_components
)


def apply_thin_borders(cell):
    thin_side = Side(style='thin', color='808080')
    cell.border = Border(top=thin_side, bottom=thin_side, left=thin_side, right=thin_side)


def style_range(sheet, cell_range, font=None, alignment=None, fill=None, border=None):
    """Applies styling to all cells in a range (essential for merged ranges)."""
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


def write_excel_report_50_50(config, students, output_path, exact_match=True):
    """
    Generates the institutional 50-50 Attainment Excel workbook (MR25 Regulations)
    matching MR25-ATTAINMENT-(50-50).xlsx with:
      - Sheet '1': 71-column detailed evaluation layout with live Excel formulas
      - Sheet 'Attainment of CO': summary table, clustered BarChart, and PO/PSO mapping matrix
      - Pre-cached formula values in openpyxl for Microsoft Excel Protected View compatibility
    """
    wb = openpyxl.Workbook()

    # Enable full calculation on load
    wb.calculation.fullCalcOnLoad = True

    # -------------------------------------------------------------------------
    # SHEET 1: 71-COLUMN CONSOLIDATED REPORT
    # -------------------------------------------------------------------------
    sheet1 = wb.active
    sheet1.title = "1"
    sheet1.views.sheetView[0].showGridLines = True
    sheet1._formula_values = {}
    cache1 = sheet1._formula_values

    N = len(students)
    LAST_ROW = 13 + N
    summary_row = LAST_ROW + 3

    has_student_names = any(bool(str(s.get('student_name') or s.get('name') or '').strip()) for s in students)
    max_table_col = 71 if has_student_names else 70

    def _col_idx(base_idx):
        if has_student_names or base_idx < 4:
            return base_idx
        return base_idx - 1

    def _col_let(base_letter):
        if has_student_names:
            return base_letter
        idx = column_index_from_string(base_letter)
        return get_column_letter(_col_idx(idx))

    def _shift_coord(coord):
        if has_student_names:
            return coord
        m = re.match(r'^([A-Z]+)(\d+)$', coord)
        if not m:
            return coord
        return f"{_col_let(m.group(1))}{m.group(2)}"

    def _rng(base_rng):
        if has_student_names:
            return base_rng
        parts = base_rng.split(':')
        return ':'.join(_shift_coord(p) for p in parts)

    def _f(formula_str):
        if has_student_names:
            return formula_str
        return re.sub(r'(?<!\$)\b([A-Z]{1,2})(\d+)\b', lambda m: f"{_col_let(m.group(1))}{m.group(2)}", formula_str)

    # Common Stylings
    font_title = Font(name="Times New Roman", size=11, bold=True)
    font_address = Font(name="Times New Roman", size=10)
    font_dept = Font(name="Times New Roman", size=11, bold=True)
    font_meta_bold = Font(name="Times New Roman", size=11, bold=True)
    font_meta_norm = Font(name="Times New Roman", size=11)
    font_header_sm = Font(name="Times New Roman", size=8, bold=True)
    font_header_md = Font(name="Times New Roman", size=9, bold=True)
    font_data = Font(name="Times New Roman", size=9)
    font_data_bold = Font(name="Times New Roman", size=9, bold=True)

    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_left = Alignment(horizontal="left", vertical="center")

    thin_side = Side(style='thin', color='808080')
    border_thin = Border(top=thin_side, bottom=thin_side, left=thin_side, right=thin_side)

    # 1. Metadata rows (1-4)
    sheet1.merge_cells("A1:AB1")
    sheet1["A1"] = config.college_name or "MALLA REDDY (MR) DEEMED TO BE UNIVERSITY"
    style_range(sheet1, "A1:AB1", font=font_title, alignment=align_center)
    sheet1.row_dimensions[1].height = 20.25

    sheet1.merge_cells("A2:AB2")
    sheet1["A2"] = config.college_address or "Maisammaguda, Dhulappally (via), Kompally (PO), Secunderabad -500100"
    style_range(sheet1, "A2:AB2", font=font_address, alignment=align_center)
    sheet1.row_dimensions[2].height = 20.25

    sheet1.merge_cells("A3:AB3")
    sheet1["A3"] = config.department or "Department of Computer Science and Engineering"
    style_range(sheet1, "A3:AB3", font=font_dept, alignment=align_center)
    sheet1.row_dimensions[3].height = 20.25

    sheet1.merge_cells("A4:AB4")
    sheet1["A4"] = config.regulation or "MR25 Regulations"
    style_range(sheet1, "A4:AB4", font=font_title, alignment=align_center)
    sheet1.row_dimensions[4].height = 15.75

    # 2. Metadata rows (5-7)
    sheet1.merge_cells("A5:B5")
    sheet1["A5"] = "Name of the Course:"
    style_range(sheet1, "A5:B5", font=font_meta_bold, alignment=align_left)
    sheet1.merge_cells("C5:F5")
    sheet1["C5"] = config.course_name
    style_range(sheet1, "C5:F5", font=font_meta_norm, alignment=align_left)
    sheet1.merge_cells("L5:N5")
    sheet1["L5"] = "Total Number of Students:"
    style_range(sheet1, "L5:N5", font=font_meta_bold, alignment=align_left)
    sheet1.merge_cells("O5:R5")
    sheet1["O5"] = f"=COUNTA(B14:B{LAST_ROW})"
    cache1["O5"] = N
    style_range(sheet1, "O5:R5", font=font_meta_norm, alignment=align_left)
    sheet1.row_dimensions[5].height = 15.0

    sheet1.merge_cells("A6:B6")
    sheet1["A6"] = "Course Code:"
    style_range(sheet1, "A6:B6", font=font_meta_bold, alignment=align_left)
    sheet1.merge_cells("C6:F6")
    sheet1["C6"] = config.course_code
    style_range(sheet1, "C6:F6", font=font_meta_norm, alignment=align_left)
    sheet1.merge_cells("L6:N6")
    sheet1["L6"] = "Academic Year:"
    style_range(sheet1, "L6:N6", font=font_meta_bold, alignment=align_left)
    sheet1.merge_cells("O6:R6")
    sheet1["O6"] = config.academic_year
    style_range(sheet1, "O6:R6", font=font_meta_norm, alignment=align_left)
    sheet1.row_dimensions[6].height = 15.0

    sheet1.merge_cells("A7:B7")
    sheet1["A7"] = "Year & Semester:"
    style_range(sheet1, "A7:B7", font=font_meta_bold, alignment=align_left)
    sheet1.merge_cells("C7:F7")
    sheet1["C7"] = config.year_semester
    style_range(sheet1, "C7:F7", font=font_meta_norm, alignment=align_left)
    sheet1.merge_cells("L7:N7")
    sheet1["L7"] = "Faculty Name:"
    style_range(sheet1, "L7:N7", font=font_meta_bold, alignment=align_left)
    sheet1.merge_cells("O7:R7")
    sheet1["O7"] = config.faculty_name
    style_range(sheet1, "O7:R7", font=font_meta_norm, alignment=align_left)
    sheet1.row_dimensions[7].height = 13.5

    # 3. Header Row 8
    sheet1.row_dimensions[8].height = 15.75
    cie_rng = _rng("K8:AN8")
    sheet1.merge_cells(cie_rng)
    sheet1[cie_rng.split(':')[0]] = "Continuous Internal Evaluation (CIE)"
    style_range(sheet1, cie_rng, font=font_header_sm, alignment=align_center, border=border_thin)

    see_rng = _rng("AO8:AT8")
    sheet1.merge_cells(see_rng)
    sheet1[see_rng.split(':')[0]] = "Semester End Examination (SEE)"
    style_range(sheet1, see_rng, font=font_header_sm, alignment=align_center, border=border_thin)

    co_ranges_r8 = [
        ("AU8:AY8", "CO1"),
        ("AZ8:BD8", "CO2"),
        ("BE8:BI8", "CO3"),
        ("BJ8:BN8", "CO4"),
        ("BO8:BS8", "CO5"),
    ]
    for base_rng, label in co_ranges_r8:
        rng = _rng(base_rng)
        sheet1.merge_cells(rng)
        sheet1[rng.split(':')[0]] = label
        style_range(sheet1, rng, font=font_header_sm, alignment=align_center, border=border_thin)

    # 4. Header Row 9
    sheet1.row_dimensions[9].height = 18.75
    col_headers_r9 = [
        ("A9:A12", "S. No"),
        ("B9:B12", "Hall Ticket.No"),
    ]
    if has_student_names:
        col_headers_r9.append(("C9:C12", "Student Name"))
    col_headers_r9.extend([
        ("D9:D12", "Average of MID I and MID II"),
        ("E9:E12", "MID I"),
        ("F9:F12", "MID II"),
        ("G9:G12", "Average of Mids"),
        ("H9:H12", "PPT"),
        ("I9:I12", "Total Mid Marks"),
        ("J9:J12", "End Semester"),
        ("K9:U9", "MID I Examination"),
        ("V9:V12", "TM"),
        ("W9:AG9", "MID II Examination"),
        ("AH9:AH12", "TM"),
        ("AI9:AM11", "PPT (10 M)"),
        ("AN9:AN12", "TM"),
        ("AO9:AS10", "PART A (50 M)"),
        ("AT9:AT12", "TM"),
    ])
    for base_rng, label in col_headers_r9:
        rng = _rng(base_rng)
        sheet1.merge_cells(rng)
        sheet1[rng.split(':')[0]] = label
        style_range(sheet1, rng, font=font_header_sm, alignment=align_center, border=border_thin)

    # CO subheaders in rows 9-12 for AU to BS
    co_sub_cols = [
        ("AU", "MID"), ("AV", "PPT"), ("AW", "SEE"), ("AX", "TS"), ("AY", "AW"),
        ("AZ", "MID"), ("BA", "PPT"), ("BB", "SEE"), ("BC", "TS"), ("BD", "AW"),
        ("BE", "MID"), ("BF", "PPT"), ("BG", "SEE"), ("BH", "TS"), ("BI", "AW"),
        ("BJ", "MID"), ("BK", "PPT"), ("BL", "SEE"), ("BM", "TS"), ("BN", "AW"),
        ("BO", "MID"), ("BP", "PPT"), ("BQ", "SEE"), ("BR", "TS"), ("BS", "AW"),
    ]
    for base_col_l, label in co_sub_cols:
        col_l = _col_let(base_col_l)
        rng = f"{col_l}9:{col_l}12"
        sheet1.merge_cells(rng)
        sheet1[f"{col_l}9"] = label
        style_range(sheet1, rng, font=font_header_sm, alignment=align_center, border=border_thin)

    # 5. Header Row 10
    sheet1.row_dimensions[10].height = 24.0
    r10_merges = [
        ("K10:M10", "Formative Assessment (10 M)"),
        ("N10:R10", "Subjective (25 M)"),
        ("S10:U10", "Assignment (5M)  "),
        ("W10:Y10", "Formative Assessment (10 M)"),
        ("Z10:AD10", "Subjective (25 M)"),
        ("AE10:AG10", "Assignment (5M)  "),
    ]
    for base_rng, label in r10_merges:
        rng = _rng(base_rng)
        sheet1.merge_cells(rng)
        sheet1[rng.split(':')[0]] = label
        style_range(sheet1, rng, font=font_header_sm, alignment=align_center, border=border_thin)

    # 6. Header Row 11
    sheet1.row_dimensions[11].height = 14.25
    r11_headers = {
        "K11": "FA 1&2", "L11": "FA 3&4", "M11": "FA 5",
        "N11": "Q1", "O11": "Q2", "P11": "Q3", "Q11": "Q4", "R11": "Q5",
        "S11": "1,2", "T11": "3,4", "U11": "5",
        "W11": "FA 6", "X11": "FA 7&8", "Y11": "FA 9&10",
        "Z11": "Q1", "AA11": "Q2", "AB11": "Q3", "AC11": "Q4", "AD11": "Q5",
        "AE11": "1", "AF11": "2,3", "AG11": "4,5",
        "AO11": "Q1 OR Q2", "AP11": "Q3 OR Q4", "AQ11": "Q5 OR Q6", "AR11": "Q7 OR Q8", "AS11": "Q9 OR Q10"
    }
    for base_cell_id, label in r11_headers.items():
        cell_id = _shift_coord(base_cell_id)
        sheet1[cell_id] = label
        sheet1[cell_id].font = font_header_sm
        sheet1[cell_id].alignment = align_center
        apply_thin_borders(sheet1[cell_id])

    # 7. Header Row 12
    sheet1.row_dimensions[12].height = 19.5
    r12_headers = {
        "K12": "CO1", "L12": "CO2", "M12": "CO3",
        "N12": "CO1", "O12": "CO1", "P12": "CO2", "Q12": "CO2", "R12": "CO3",
        "S12": "CO1", "T12": "CO2", "U12": "CO3",
        "W12": "CO3", "X12": "CO4", "Y12": "CO5",
        "Z12": "CO3", "AA12": "CO4", "AB12": "CO4", "AC12": "CO5", "AD12": "CO5",
        "AE12": "CO3", "AF12": "CO4", "AG12": "CO5",
        "AI12": "CO1", "AJ12": "CO2", "AK12": "CO3", "AL12": "CO4", "AM12": "CO5",
        "AO12": "CO1", "AP12": "CO2", "AQ12": "CO3", "AR12": "CO4", "AS12": "CO5"
    }
    for base_cell_id, label in r12_headers.items():
        cell_id = _shift_coord(base_cell_id)
        sheet1[cell_id] = label
        sheet1[cell_id].font = font_header_sm
        sheet1[cell_id].alignment = align_center
        apply_thin_borders(sheet1[cell_id])

    # 8. Max Marks Row 13
    sheet1.row_dimensions[13].height = 15.0
    sheet1[_shift_coord("D13")] = 40
    sheet1[_shift_coord("E13")] = 40
    sheet1[_shift_coord("F13")] = 40
    sheet1[_shift_coord("G13")] = _f("=ROUND(AVERAGE(E13,F13),0)")
    cache1[_shift_coord("G13")] = 40
    sheet1[_shift_coord("H13")] = 10
    sheet1[_shift_coord("I13")] = _f("=G13+H13")
    cache1[_shift_coord("I13")] = 50
    sheet1[_shift_coord("J13")] = 50

    for idx, m_val in enumerate(MID1_Q_MAX):
        c_l = get_column_letter(_col_idx(11 + idx))
        sheet1[f"{c_l}13"] = m_val

    sheet1[_shift_coord("V13")] = _f("=SUM(K13:U13)")
    cache1[_shift_coord("V13")] = 40

    for idx, m_val in enumerate(MID2_Q_MAX):
        c_l = get_column_letter(_col_idx(23 + idx))
        sheet1[f"{c_l}13"] = m_val

    sheet1[_shift_coord("AH13")] = _f("=SUM(W13:AG13)")
    cache1[_shift_coord("AH13")] = 40

    for idx, m_val in enumerate(PPT_Q_MAX):
        c_l = get_column_letter(_col_idx(35 + idx))
        sheet1[f"{c_l}13"] = m_val

    sheet1[_shift_coord("AN13")] = _f("=SUM(AI13:AM13)")
    cache1[_shift_coord("AN13")] = 10

    for idx, m_val in enumerate(SEE_Q_MAX):
        c_l = get_column_letter(_col_idx(41 + idx))
        sheet1[f"{c_l}13"] = m_val

    sheet1[_shift_coord("AT13")] = _f("=SUM(AO13:AS13)")
    cache1[_shift_coord("AT13")] = 50

    # Row 13 CO Max values & formulas
    co_r13_formulas = [
        ("AU13", "=K13+N13+O13+S13", 16),
        ("AV13", "=AI13", 2),
        ("AW13", "=AO13", 10),
        ("AX13", "=ROUND((AU13/16)*40+(AV13/2)*10+(AW13/10)*50,0)", 100),
        ("AY13", "=IF(AX13>=60,3,IF(AX13>=50,2,1))", 3),

        ("AZ13", "=L13+P13+Q13+T13", 16),
        ("BA13", "=AJ13", 2),
        ("BB13", "=AP13", 10),
        ("BC13", "=ROUND((AZ13/16)*40+(BA13/2)*10+(BB13/10)*50,0)", 100),
        ("BD13", "=IF(BC13>=60,3,IF(BC13>=50,2,1))", 3),

        ("BE13", "=M13+R13+U13+W13+Z13+AE13", 16),
        ("BF13", "=AK13", 2),
        ("BG13", "=AQ13", 10),
        ("BH13", "=ROUND((BE13/16)*40+(BF13/2)*10+(BG13/10)*50,0)", 100),
        ("BI13", "=IF(BH13>=60,3,IF(BH13>=50,2,1))", 3),

        ("BJ13", "=X13+AA13+AB13+AF13", 16),
        ("BK13", "=AL13", 2),
        ("BL13", "=AR13", 10),
        ("BM13", "=ROUND((BJ13/16)*40+(BK13/2)*10+(BL13/10)*50,0)", 100),
        ("BN13", "=IF(BM13>=60,3,IF(BM13>=50,2,1))", 3),

        ("BO13", "=Y13+AC13+AD13+AG13", 16),
        ("BP13", "=AM13", 2),
        ("BQ13", "=AS13", 10),
        ("BR13", "=ROUND((BO13/16)*40+(BP13/2)*10+(BQ13/10)*50,0)", 100),
        ("BS13", "=IF(BR13>=60,3,IF(BR13>=50,2,1))", 3),
    ]
    for base_cell_id, formula_str, val in co_r13_formulas:
        cell_id = _shift_coord(base_cell_id)
        sheet1[cell_id] = _f(formula_str)
        cache1[cell_id] = val

    for c in range(1, max_table_col + 1):
        cell = sheet1.cell(13, c)
        cell.font = font_header_md
        cell.alignment = align_center
        apply_thin_borders(cell)

    # 9. Student Data Rows (Rows 14 to 13 + N)
    for idx, s in enumerate(students):
        r = 14 + idx
        sheet1.row_dimensions[r].height = 15.75

        sheet1.cell(r, 1, idx + 1).alignment = align_center
        sheet1.cell(r, 2, s['hall_ticket_no']).alignment = align_center
        if has_student_names:
            sheet1.cell(r, 3, s.get('student_name') or s.get('name') or '').alignment = align_left

        sheet1.cell(r, _col_idx(4), _f(f"=G{r}")).alignment = align_center
        sheet1.cell(r, _col_idx(5), _f(f"=V{r}")).alignment = align_center
        sheet1.cell(r, _col_idx(6), _f(f"=AH{r}")).alignment = align_center
        sheet1.cell(r, _col_idx(7), _f(f"=ROUND(AVERAGE(E{r},F{r}),0)")).alignment = align_center
        sheet1.cell(r, _col_idx(8), _f(f"=AN{r}")).alignment = align_center
        sheet1.cell(r, _col_idx(9), _f(f"=G{r}+H{r}")).alignment = align_center
        sheet1.cell(r, _col_idx(10), _f(f"=AT{r}")).alignment = align_center

        m1_q = s['mid1_q_wise']
        m2_q = s['mid2_q_wise']
        ppt_q = s['ppt_q_wise']
        see_q = s['see_q_wise']

        # MID I question cells (base cols 11 to 21, K to U)
        for q_i, q_val in enumerate(m1_q):
            sheet1.cell(r, _col_idx(11 + q_i), q_val).alignment = align_center
        sheet1.cell(r, _col_idx(22), _f(f"=SUM(K{r}:U{r})")).alignment = align_center

        # MID II question cells (base cols 23 to 33, W to AG)
        for q_i, q_val in enumerate(m2_q):
            sheet1.cell(r, _col_idx(23 + q_i), q_val).alignment = align_center
        sheet1.cell(r, _col_idx(34), _f(f"=SUM(W{r}:AG{r})")).alignment = align_center

        # PPT cells (base cols 35 to 39, AI to AM)
        for q_i, q_val in enumerate(ppt_q):
            sheet1.cell(r, _col_idx(35 + q_i), q_val).alignment = align_center
        sheet1.cell(r, _col_idx(40), _f(f"=SUM(AI{r}:AM{r})")).alignment = align_center

        # SEE cells (base cols 41 to 45, AO to AS)
        for q_i, q_val in enumerate(see_q):
            sheet1.cell(r, _col_idx(41 + q_i), q_val).alignment = align_center
        sheet1.cell(r, _col_idx(46), _f(f"=SUM(AO{r}:AS{r})")).alignment = align_center

        # CO1 cells (base cols 47 to 51, AU to AY)
        sheet1.cell(r, _col_idx(47), _f(f"=K{r}+N{r}+O{r}+S{r}")).alignment = align_center
        sheet1.cell(r, _col_idx(48), _f(f"=AI{r}")).alignment = align_center
        sheet1.cell(r, _col_idx(49), _f(f"=AO{r}")).alignment = align_center
        sheet1.cell(r, _col_idx(50), _f(f"=ROUND((AU{r}/16)*40+(AV{r}/2)*10+(AW{r}/10)*50,0)")).alignment = align_center
        sheet1.cell(r, _col_idx(51), _f(f"=IF(AX{r}>=60,3,IF(AX{r}>=50,2,1))")).alignment = align_center

        # CO2 cells (base cols 52 to 56, AZ to BD)
        sheet1.cell(r, _col_idx(52), _f(f"=L{r}+P{r}+Q{r}+T{r}")).alignment = align_center
        sheet1.cell(r, _col_idx(53), _f(f"=AJ{r}")).alignment = align_center
        sheet1.cell(r, _col_idx(54), _f(f"=AP{r}")).alignment = align_center
        sheet1.cell(r, _col_idx(55), _f(f"=ROUND((AZ{r}/16)*40+(BA{r}/2)*10+(BB{r}/10)*50,0)")).alignment = align_center
        sheet1.cell(r, _col_idx(56), _f(f"=IF(BC{r}>=60,3,IF(BC{r}>=50,2,1))")).alignment = align_center

        # CO3 cells (base cols 57 to 61, BE to BI)
        sheet1.cell(r, _col_idx(57), _f(f"=M{r}+R{r}+U{r}+W{r}+Z{r}+AE{r}")).alignment = align_center
        sheet1.cell(r, _col_idx(58), _f(f"=AK{r}")).alignment = align_center
        sheet1.cell(r, _col_idx(59), _f(f"=AQ{r}")).alignment = align_center
        sheet1.cell(r, _col_idx(60), _f(f"=ROUND((BE{r}/16)*40+(BF{r}/2)*10+(BG{r}/10)*50,0)")).alignment = align_center
        sheet1.cell(r, _col_idx(61), _f(f"=IF(BH{r}>=60,3,IF(BH{r}>=50,2,1))")).alignment = align_center

        # CO4 cells (base cols 62 to 66, BJ to BN)
        sheet1.cell(r, _col_idx(62), _f(f"=X{r}+AA{r}+AB{r}+AF{r}")).alignment = align_center
        sheet1.cell(r, _col_idx(63), _f(f"=AL{r}")).alignment = align_center
        sheet1.cell(r, _col_idx(64), _f(f"=AR{r}")).alignment = align_center
        sheet1.cell(r, _col_idx(65), _f(f"=ROUND((BJ{r}/16)*40+(BK{r}/2)*10+(BL{r}/10)*50,0)")).alignment = align_center
        sheet1.cell(r, _col_idx(66), _f(f"=IF(BM{r}>=60,3,IF(BM{r}>=50,2,1))")).alignment = align_center

        # CO5 cells (base cols 67 to 71, BO to BS)
        sheet1.cell(r, _col_idx(67), _f(f"=Y{r}+AC{r}+AD{r}+AG{r}")).alignment = align_center
        sheet1.cell(r, _col_idx(68), _f(f"=AM{r}")).alignment = align_center
        sheet1.cell(r, _col_idx(69), _f(f"=AS{r}")).alignment = align_center
        sheet1.cell(r, _col_idx(70), _f(f"=ROUND((BO{r}/16)*40+(BP{r}/2)*10+(BQ{r}/10)*50,0)")).alignment = align_center
        sheet1.cell(r, _col_idx(71), _f(f"=IF(BR{r}>=60,3,IF(BR{r}>=50,2,1))")).alignment = align_center

        # Apply fonts and borders
        for c in range(1, max_table_col + 1):
            cell = sheet1.cell(r, c)
            cell.font = font_data
            apply_thin_borders(cell)

        # Cache calculated formula values for Protected View
        m1_tot = sum(m1_q)
        m2_tot = sum(m2_q)
        ppt_tot = sum(ppt_q)
        see_tot = sum(see_q)
        avg_mids = int(round((m1_tot + m2_tot) / 2.0))
        tot_mids = avg_mids + ppt_tot

        cache1[_shift_coord(f"D{r}")] = avg_mids
        cache1[_shift_coord(f"E{r}")] = m1_tot
        cache1[_shift_coord(f"F{r}")] = m2_tot
        cache1[_shift_coord(f"G{r}")] = avg_mids
        cache1[_shift_coord(f"H{r}")] = ppt_tot
        cache1[_shift_coord(f"I{r}")] = tot_mids
        cache1[_shift_coord(f"J{r}")] = see_tot

        cache1[_shift_coord(f"V{r}")] = m1_tot
        cache1[_shift_coord(f"AH{r}")] = m2_tot
        cache1[_shift_coord(f"AN{r}")] = ppt_tot
        cache1[_shift_coord(f"AT{r}")] = see_tot

        co_res = compute_student_co_components(m1_q, m2_q, ppt_q, see_q)
        cache1[_shift_coord(f"AU{r}")] = co_res['mids'][0]
        cache1[_shift_coord(f"AV{r}")] = co_res['ppts'][0]
        cache1[_shift_coord(f"AW{r}")] = co_res['sees'][0]
        cache1[_shift_coord(f"AX{r}")] = co_res['ts'][0]
        cache1[_shift_coord(f"AY{r}")] = co_res['aw'][0]

        cache1[_shift_coord(f"AZ{r}")] = co_res['mids'][1]
        cache1[_shift_coord(f"BA{r}")] = co_res['ppts'][1]
        cache1[_shift_coord(f"BB{r}")] = co_res['sees'][1]
        cache1[_shift_coord(f"BC{r}")] = co_res['ts'][1]
        cache1[_shift_coord(f"BD{r}")] = co_res['aw'][1]

        cache1[_shift_coord(f"BE{r}")] = co_res['mids'][2]
        cache1[_shift_coord(f"BF{r}")] = co_res['ppts'][2]
        cache1[_shift_coord(f"BG{r}")] = co_res['sees'][2]
        cache1[_shift_coord(f"BH{r}")] = co_res['ts'][2]
        cache1[_shift_coord(f"BI{r}")] = co_res['aw'][2]

        cache1[_shift_coord(f"BJ{r}")] = co_res['mids'][3]
        cache1[_shift_coord(f"BK{r}")] = co_res['ppts'][3]
        cache1[_shift_coord(f"BL{r}")] = co_res['sees'][3]
        cache1[_shift_coord(f"BM{r}")] = co_res['ts'][3]
        cache1[_shift_coord(f"BN{r}")] = co_res['aw'][3]

        cache1[_shift_coord(f"BO{r}")] = co_res['mids'][4]
        cache1[_shift_coord(f"BP{r}")] = co_res['ppts'][4]
        cache1[_shift_coord(f"BQ{r}")] = co_res['sees'][4]
        cache1[_shift_coord(f"BR{r}")] = co_res['ts'][4]
        cache1[_shift_coord(f"BS{r}")] = co_res['aw'][4]

    # 10. Summary Row (Course Average)
    sheet1.row_dimensions[summary_row].height = 15.0
    if has_student_names:
        sheet1.cell(summary_row, 3, "Course average (score / level)").font = font_data_bold
        sheet1.cell(summary_row, 3).alignment = align_left
    else:
        sheet1.merge_cells(f"A{summary_row}:B{summary_row}")
        sheet1[f"A{summary_row}"] = "Course average (score / level)"
        style_range(sheet1, f"A{summary_row}:B{summary_row}", font=font_data_bold, alignment=align_left)

    co_summary_cols = [
        (_col_let("AX"), _col_let("AY"), 0),
        (_col_let("BC"), _col_let("BD"), 1),
        (_col_let("BH"), _col_let("BI"), 2),
        (_col_let("BM"), _col_let("BN"), 3),
        (_col_let("BR"), _col_let("BS"), 4),
    ]
    for ts_col, aw_col, co_idx in co_summary_cols:
        sheet1[f"{ts_col}{summary_row}"] = f"=SUM({ts_col}14:{ts_col}{LAST_ROW})/$O$5"
        sheet1[f"{aw_col}{summary_row}"] = f"=SUM({aw_col}14:{aw_col}{LAST_ROW})/$O$5"

        sheet1[f"{ts_col}{summary_row}"].font = font_data_bold
        sheet1[f"{aw_col}{summary_row}"].font = font_data_bold
        sheet1[f"{ts_col}{summary_row}"].alignment = align_center
        sheet1[f"{aw_col}{summary_row}"].alignment = align_center

        apply_thin_borders(sheet1[f"{ts_col}{summary_row}"])
        apply_thin_borders(sheet1[f"{aw_col}{summary_row}"])

        # Number format: 2 decimals
        sheet1[f"{ts_col}{summary_row}"].number_format = '0.00'
        sheet1[f"{aw_col}{summary_row}"].number_format = '0.00'

        # Compute and cache average values
        tot_ts = sum(cache1.get(f"{ts_col}{r}", 0) for r in range(14, LAST_ROW + 1))
        tot_aw = sum(cache1.get(f"{aw_col}{r}", 1) for r in range(14, LAST_ROW + 1))
        cache1[f"{ts_col}{summary_row}"] = round(tot_ts / N, 2) if N else 0.0
        cache1[f"{aw_col}{summary_row}"] = round(tot_aw / N, 2) if N else 0.0

    # 11. Merged CO Labels Row (summary_row + 2)
    labels_row = summary_row + 2
    sheet1.row_dimensions[labels_row].height = 15.0
    for ts_col, aw_col, co_idx in co_summary_cols:
        rng = f"{ts_col}{labels_row}:{aw_col}{labels_row}"
        sheet1.merge_cells(rng)
        sheet1[f"{ts_col}{labels_row}"] = f"CO{co_idx + 1}"
        style_range(sheet1, rng, font=font_header_md, alignment=align_center, border=border_thin)

    # 12. Note Row (summary_row + 4)
    note_row = summary_row + 4
    sheet1.row_dimensions[note_row].height = 15.0
    sheet1[f"A{note_row}"] = (
        "Note: CO score (out of 100) = CIE 50 [Mid marks of the CO /16 x 40 + PPT /2 x 10] + "
        "SEE 50 [Part A question of the CO /10 x 50].  Level 3: score >= 60, Level 2: 50-59, Level 1: < 50."
    )
    sheet1[f"A{note_row}"].font = Font(name="Times New Roman", size=9, italic=True)

    # Column Widths on Sheet 1
    col_widths = {
        'A': 6.0, 'B': 14.0, 'C': 24.0, 'D': 8.5, 'E': 13.0, 'F': 13.0, 'G': 8.5, 'H': 13.0,
        'I': 13.0, 'J': 9.5, 'K': 8.5, 'L': 13.0, 'M': 10.5, 'N': 8.5, 'O': 13.0, 'P': 13.0,
        'Q': 13.0, 'R': 13.0, 'S': 13.0, 'T': 13.0, 'U': 13.0, 'V': 13.0, 'W': 13.0, 'X': 8.5,
        'Y': 9.5, 'Z': 8.5, 'AA': 13.0, 'AB': 13.0, 'AC': 13.0, 'AD': 13.0, 'AE': 13.0, 'AF': 13.0,
        'AG': 13.0, 'AH': 13.0, 'AI': 13.0, 'AJ': 13.0, 'AK': 13.0, 'AL': 13.0, 'AM': 13.0,
        'AN': 13.0, 'AO': 10.5, 'AP': 13.0, 'AQ': 13.0, 'AR': 13.0, 'AS': 13.0, 'AT': 8.5,
        'AU': 13.0, 'AV': 13.0, 'AW': 13.0, 'AX': 13.0, 'AY': 13.0, 'AZ': 13.0, 'BA': 13.0,
        'BB': 13.0, 'BC': 13.0, 'BD': 13.0, 'BE': 13.0, 'BF': 13.0, 'BG': 13.0, 'BH': 13.0,
        'BI': 13.0, 'BJ': 13.0, 'BK': 13.0, 'BL': 13.0, 'BM': 13.0, 'BN': 13.0, 'BO': 13.0,
        'BP': 13.0, 'BQ': 13.0, 'BR': 13.0, 'BS': 13.0
    }
    for base_col_l, w in col_widths.items():
        if not has_student_names and base_col_l == 'C':
            continue
        actual_col_l = _col_let(base_col_l)
        actual_w = 10.5 if (not has_student_names and base_col_l == 'D') else w
        sheet1.column_dimensions[actual_col_l].width = actual_w

    # -------------------------------------------------------------------------
    # SHEET 2: ATTAINMENT OF CO & PO MAPPING MATRIX
    # -------------------------------------------------------------------------
    sheet2 = wb.create_sheet(title="Attainment of CO")
    sheet2.views.sheetView[0].showGridLines = True
    sheet2._formula_values = {}
    cache2 = sheet2._formula_values

    # Sheet 2 Header rows 1 to 6
    sheet2.merge_cells("A1:R1")
    sheet2["A1"] = config.college_name or "MALLA REDDY (MR) DEEMED TO BE UNIVERSITY"
    style_range(sheet2, "A1:R1", font=font_title, alignment=align_center)
    sheet2.row_dimensions[1].height = 16.5

    sheet2.merge_cells("A2:R2")
    sheet2["A2"] = config.department or "Department of Computer Science and Engineering"
    style_range(sheet2, "A2:R2", font=font_dept, alignment=align_center)
    sheet2.row_dimensions[2].height = 16.5

    sheet2.merge_cells("A3:R3")
    sheet2["A3"] = "Level of Attainment of Course Outcome"
    style_range(sheet2, "A3:R3", font=font_title, alignment=align_center)
    sheet2.row_dimensions[3].height = 20.25

    sheet2.merge_cells("B4:C4")
    sheet2["B4"] = "Academic year:"
    style_range(sheet2, "B4:C4", font=font_meta_bold, alignment=align_left)
    sheet2.merge_cells("D4:F4")
    sheet2["D4"] = "='1'!O6"
    cache2["D4"] = config.academic_year
    style_range(sheet2, "D4:F4", font=font_meta_norm, alignment=align_left)
    sheet2.merge_cells("J4:M4")
    sheet2["J4"] = config.regulation or "MR25 Regulations"
    style_range(sheet2, "J4:M4", font=font_meta_bold, alignment=align_left)
    sheet2.row_dimensions[4].height = 15.0

    sheet2.merge_cells("B5:C5")
    sheet2["B5"] = "Course code:"
    style_range(sheet2, "B5:C5", font=font_meta_bold, alignment=align_left)
    sheet2.merge_cells("D5:F5")
    sheet2["D5"] = "='1'!C6"
    cache2["D5"] = config.course_code
    style_range(sheet2, "D5:F5", font=font_meta_norm, alignment=align_left)
    sheet2.merge_cells("J5:M5")
    sheet2["J5"] = "Name of the Course:"
    style_range(sheet2, "J5:M5", font=font_meta_bold, alignment=align_left)
    sheet2.merge_cells("N5:R5")
    sheet2["N5"] = "='1'!C5"
    cache2["N5"] = config.course_name
    style_range(sheet2, "N5:R5", font=font_meta_norm, alignment=align_left)
    sheet2.row_dimensions[5].height = 15.0

    sheet2.merge_cells("B6:C6")
    sheet2["B6"] = "Student Strength:"
    style_range(sheet2, "B6:C6", font=font_meta_bold, alignment=align_left)
    sheet2.merge_cells("D6:F6")
    sheet2["D6"] = "='1'!O5"
    cache2["D6"] = N
    style_range(sheet2, "D6:F6", font=font_meta_norm, alignment=align_left)
    sheet2.merge_cells("J6:M6")
    sheet2["J6"] = "Faculty Name:"
    style_range(sheet2, "J6:M6", font=font_meta_bold, alignment=align_left)
    sheet2.merge_cells("N6:R6")
    sheet2["N6"] = "='1'!O7"
    cache2["N6"] = config.faculty_name
    style_range(sheet2, "N6:R6", font=font_meta_norm, alignment=align_left)
    sheet2.row_dimensions[6].height = 15.0

    # Table Header Rows (8-10)
    sheet2.merge_cells("B8:B10")
    sheet2["B8"] = "Course Outcomes"
    style_range(sheet2, "B8:B10", font=font_header_md, alignment=align_center, border=border_thin)

    sheet2.merge_cells("C8:N8")
    sheet2["C8"] = "Attainment Level of COs"
    style_range(sheet2, "C8:N8", font=font_header_md, alignment=align_center, border=border_thin)

    sheet2.merge_cells("C9:F9")
    sheet2["C9"] = "Level 1"
    style_range(sheet2, "C9:F9", font=font_header_md, alignment=align_center, border=border_thin)

    sheet2.merge_cells("G9:J9")
    sheet2["G9"] = "Level 2"
    style_range(sheet2, "G9:J9", font=font_header_md, alignment=align_center, border=border_thin)

    sheet2.merge_cells("K9:N9")
    sheet2["K9"] = "Level 3"
    style_range(sheet2, "K9:N9", font=font_header_md, alignment=align_center, border=border_thin)

    sheet2.merge_cells("C10:D10")
    sheet2["C10"] = "Count"
    style_range(sheet2, "C10:D10", font=font_header_md, alignment=align_center, border=border_thin)

    sheet2.merge_cells("E10:F10")
    sheet2["E10"] = "%"
    style_range(sheet2, "E10:F10", font=font_header_md, alignment=align_center, border=border_thin)

    sheet2.merge_cells("G10:H10")
    sheet2["G10"] = "Count"
    style_range(sheet2, "G10:H10", font=font_header_md, alignment=align_center, border=border_thin)

    sheet2.merge_cells("I10:J10")
    sheet2["I10"] = "%"
    style_range(sheet2, "I10:J10", font=font_header_md, alignment=align_center, border=border_thin)

    sheet2.merge_cells("K10:L10")
    sheet2["K10"] = "Count"
    style_range(sheet2, "K10:L10", font=font_header_md, alignment=align_center, border=border_thin)

    sheet2.merge_cells("M10:N10")
    sheet2["M10"] = "%"
    style_range(sheet2, "M10:N10", font=font_header_md, alignment=align_center, border=border_thin)

    sheet2.row_dimensions[8].height = 17.25
    sheet2.row_dimensions[9].height = 17.25
    sheet2.row_dimensions[10].height = 17.25

    # Rows 11-15: CO 1 to CO 5 COUNTIF and % formulas
    co_sheet1_aw_cols = [_col_let(c) for c in ["AY", "BD", "BI", "BN", "BS"]]
    for idx, aw_col in enumerate(co_sheet1_aw_cols):
        r = 11 + idx
        sheet2.row_dimensions[r].height = 17.25
        sheet2.cell(r, 2, f"CO {idx + 1}").alignment = align_center
        sheet2.cell(r, 2).font = font_data_bold
        apply_thin_borders(sheet2.cell(r, 2))

        # Level 1 Count & %
        sheet2.merge_cells(f"C{r}:D{r}")
        sheet2[f"C{r}"] = f"=COUNTIF('1'!{aw_col}14:{aw_col}{LAST_ROW},1)"
        style_range(sheet2, f"C{r}:D{r}", font=font_data, alignment=align_center, border=border_thin)

        sheet2.merge_cells(f"E{r}:F{r}")
        sheet2[f"E{r}"] = f"=(C{r}/D6)*100"
        sheet2[f"E{r}"].number_format = '0.00'
        style_range(sheet2, f"E{r}:F{r}", font=font_data, alignment=align_center, border=border_thin)

        # Level 2 Count & %
        sheet2.merge_cells(f"G{r}:H{r}")
        sheet2[f"G{r}"] = f"=COUNTIF('1'!{aw_col}14:{aw_col}{LAST_ROW},2)"
        style_range(sheet2, f"G{r}:H{r}", font=font_data, alignment=align_center, border=border_thin)

        sheet2.merge_cells(f"I{r}:J{r}")
        sheet2[f"I{r}"] = f"=(G{r}/D6)*100"
        sheet2[f"I{r}"].number_format = '0.00'
        style_range(sheet2, f"I{r}:J{r}", font=font_data, alignment=align_center, border=border_thin)

        # Level 3 Count & %
        sheet2.merge_cells(f"K{r}:L{r}")
        sheet2[f"K{r}"] = f"=COUNTIF('1'!{aw_col}14:{aw_col}{LAST_ROW},3)"
        style_range(sheet2, f"K{r}:L{r}", font=font_data, alignment=align_center, border=border_thin)

        sheet2.merge_cells(f"M{r}:N{r}")
        sheet2[f"M{r}"] = f"=(K{r}/D6)*100"
        sheet2[f"M{r}"].number_format = '0.00'
        style_range(sheet2, f"M{r}:N{r}", font=font_data, alignment=align_center, border=border_thin)

        # Calculate exact counts and percentages for cache
        aw_vals = [cache1.get(f"{aw_col}{sr}", 1) for sr in range(14, LAST_ROW + 1)]
        c1 = aw_vals.count(1)
        c2 = aw_vals.count(2)
        c3 = aw_vals.count(3)

        cache2[f"C{r}"] = c1
        cache2[f"E{r}"] = round((c1 / N) * 100, 2) if N else 0.0
        cache2[f"G{r}"] = c2
        cache2[f"I{r}"] = round((c2 / N) * 100, 2) if N else 0.0
        cache2[f"K{r}"] = c3
        cache2[f"M{r}"] = round((c3 / N) * 100, 2) if N else 0.0

    # 13. Clustered Column Bar Chart on Sheet 2
    chart = BarChart()
    chart.type = "col"
    chart.grouping = "clustered"
    chart.title = None
    chart.width = 15
    chart.height = 7.5
    chart.x_axis.title = None
    chart.y_axis.title = None

    # Categories: CO1 to CO5 in B11:B15
    cats = Reference(sheet2, min_col=2, min_row=11, max_row=15)
    chart.set_categories(cats)

    # Series for Level 1 %, Level 2 %, Level 3 %
    s1_ref = Reference(sheet2, min_col=5, min_row=11, max_row=15)
    s1 = Series(s1_ref, title="Level 1")
    s2_ref = Reference(sheet2, min_col=9, min_row=11, max_row=15)
    s2 = Series(s2_ref, title="Level 2")
    s3_ref = Reference(sheet2, min_col=13, min_row=11, max_row=15)
    s3 = Series(s3_ref, title="Level 3")

    chart.append(s1)
    chart.append(s2)
    chart.append(s3)
    sheet2.add_chart(chart, "B17")

    # 14. PO & PSO Mapping Matrix (Rows 36 to 43)
    sheet2.row_dimensions[36].height = 15.0
    sheet2.row_dimensions[37].height = 15.0
    sheet2.merge_cells("A36:A37")
    sheet2["A36"] = "Name of the course"
    style_range(sheet2, "A36:A37", font=font_header_md, alignment=align_center, border=border_thin)

    sheet2.merge_cells("B36:B37")
    sheet2["B36"] = "CO'S"
    style_range(sheet2, "B36:B37", font=font_header_md, alignment=align_center, border=border_thin)

    sheet2.merge_cells("C36:C37")
    sheet2["C36"] = "Attained values"
    style_range(sheet2, "C36:C37", font=font_header_md, alignment=align_center, border=border_thin)

    sheet2.merge_cells("D36:R36")
    sheet2["D36"] = "Contribution to Program Outcomes"
    style_range(sheet2, "D36:R36", font=font_header_md, alignment=align_center, border=border_thin)

    po_cols = ["PO-1", "PO-2", "PO-3", "PO-4", "PO-5", "PO-6", "PO-7", "PO-8", "PO-9", "PO-10", "PO-11", "PO-12", "PSO-1", "PSO-2", "PSO-3"]
    for idx, p_label in enumerate(po_cols):
        c = 4 + idx
        cell = sheet2.cell(37, c, p_label)
        cell.font = font_header_md
        cell.alignment = align_center
        apply_thin_borders(cell)

    sheet2.merge_cells("A38:A42")
    sheet2["A38"] = "='1'!C5"
    cache2["A38"] = config.course_name
    style_range(sheet2, "A38:A42", font=font_data_bold, alignment=align_center, border=border_thin)

    po_weights_map = config.co_po_mapping or {}
    co_sheet1_avg_cols = [_col_let(c) for c in ["AY", "BD", "BI", "BN", "BS"]]

    for idx, aw_col in enumerate(co_sheet1_avg_cols):
        r = 38 + idx
        sheet2.row_dimensions[r].height = 15.0
        co_key = f"CO{idx + 1}"

        sheet2.cell(r, 2, co_key).font = font_data_bold
        sheet2.cell(r, 2).alignment = align_center
        apply_thin_borders(sheet2.cell(r, 2))

        # Attained values from Sheet 1 row 275
        sheet2.cell(r, 3, f"='1'!{aw_col}{summary_row}").font = font_data_bold
        sheet2.cell(r, 3).alignment = align_center
        sheet2.cell(r, 3).number_format = '0.00'
        apply_thin_borders(sheet2.cell(r, 3))
        cache2[f"C{r}"] = cache1.get(f"{aw_col}{summary_row}", 2.50)

        # Weights per PO (normalized lookup supports both 'PO-1' and 'PO1')
        def _norm_po_key(k):
            return str(k).upper().replace('-', '').replace(' ', '').replace('_', '')

        row_map = po_weights_map.get(co_key, {})
        norm_row_map = {_norm_po_key(k): v for k, v in row_map.items()}
        for p_idx, p_label in enumerate(po_cols):
            c = 4 + p_idx
            w_val = norm_row_map.get(_norm_po_key(p_label))
            if w_val is not None and str(w_val).strip() != "" and str(w_val).lower() != "none":
                try: w_val = int(w_val)
                except:
                    try: w_val = float(w_val)
                    except: w_val = None
            else:
                w_val = None

            cell = sheet2.cell(r, c, w_val)
            cell.font = font_data
            cell.alignment = align_center
            apply_thin_borders(cell)

    # Row 43: Attainment Values
    sheet2.row_dimensions[43].height = 15.0
    sheet2.merge_cells("A43:C43")
    sheet2["A43"] = "Attainment Values"
    style_range(sheet2, "A43:C43", font=font_header_md, alignment=align_center, border=border_thin)

    for p_idx, p_label in enumerate(po_cols):
        col_letter = openpyxl.utils.get_column_letter(4 + p_idx)
        # Formula: =IF(SUM(D38:D42)=0,0,(SUM(C38*D38)+(C39*D39)+(C40*D40)+(C41*D41)+(C42*D42))/SUM(D38:D42))
        f_str = f"=IF(SUM({col_letter}38:{col_letter}42)=0,0,(SUM(C38*{col_letter}38)+(C39*{col_letter}39)+(C40*{col_letter}40)+(C41*{col_letter}41)+(C42*{col_letter}42))/SUM({col_letter}38:{col_letter}42))"
        cell = sheet2.cell(43, 4 + p_idx, f_str)
        cell.font = font_header_md
        cell.alignment = align_center
        cell.number_format = '0.00'
        apply_thin_borders(cell)

        # Cache calculated weighted average
        numerator = 0.0
        denominator = 0.0
        for co_i in range(5):
            r = 38 + co_i
            attained = cache2.get(f"C{r}", 0.0)
            weight = sheet2.cell(r, 4 + p_idx).value
            if weight is not None and isinstance(weight, (int, float)):
                numerator += attained * weight
                denominator += weight
        cache2[f"{col_letter}43"] = round(numerator / denominator, 2) if denominator > 0 else 0.0

    wb.save(output_path)
    wb.close()
    return output_path
