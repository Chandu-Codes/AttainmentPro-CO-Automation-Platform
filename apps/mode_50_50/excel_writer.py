import re
from copy import copy
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.chart import BarChart, Reference, Series
from openpyxl.chart.series import SeriesLabel
from openpyxl.utils import column_index_from_string, get_column_letter
import apps.core.excel_utils
from apps.core.excel_utils import compile_cell_styles, excel_round, parse_absent_status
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
    # Clean layout without duplicate 'Average of MID I and MID II' (base Col D):
    # 70 cols (A..BR) when Student Name is present, 69 cols (A..BQ) when omitted.
    max_table_col = 70 if has_student_names else 69

    def _col_idx(base_idx):
        if base_idx < 4:
            return base_idx
        shift = 1 if has_student_names else 2
        if base_idx >= 5:
            return base_idx - shift
        return base_idx - (0 if has_student_names else 1)

    def _col_let(base_letter):
        idx = column_index_from_string(base_letter)
        return get_column_letter(_col_idx(idx))

    def _shift_coord(coord):
        m = re.match(r'^([A-Z]+)(\d+)$', coord)
        if not m:
            return coord
        return f"{_col_let(m.group(1))}{m.group(2)}"

    def _rng(base_rng):
        parts = base_rng.split(':')
        return ':'.join(_shift_coord(p) for p in parts)

    def _f(formula_str):
        return re.sub(r'(?<!\$)\b([A-Z]{1,2})(\d+)\b', lambda m: f"{_col_let(m.group(1))}{m.group(2)}", formula_str)

    # Common Stylings
    font_title = Font(name="Times New Roman", size=16, bold=True)
    font_address = Font(name="Times New Roman", size=13)
    font_dept = Font(name="Times New Roman", size=14, bold=True)
    font_regulation = Font(name="Times New Roman", size=13, bold=True)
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

    # 1. Metadata rows (1-4): Centered across full sheet width A..last_col
    r1_rng = _rng("A1:BS1")
    r2_rng = _rng("A2:BS2")
    r3_rng = _rng("A3:BS3")
    r4_rng = _rng("A4:BS4")

    sheet1.merge_cells(r1_rng)
    sheet1["A1"] = config.college_name or "MALLA REDDY (MR) DEEMED TO BE UNIVERSITY"
    style_range(sheet1, r1_rng, font=font_title, alignment=align_center)
    sheet1.row_dimensions[1].height = 25.5

    sheet1.merge_cells(r2_rng)
    sheet1["A2"] = config.college_address or "Maisammaguda, Dhulappally (via), Kompally (PO), Secunderabad -500100"
    style_range(sheet1, r2_rng, font=font_address, alignment=align_center)
    sheet1.row_dimensions[2].height = 21.0

    sheet1.merge_cells(r3_rng)
    sheet1["A3"] = config.department or "Department of Computer Science and Engineering"
    style_range(sheet1, r3_rng, font=font_dept, alignment=align_center)
    sheet1.row_dimensions[3].height = 22.0

    sheet1.merge_cells(r4_rng)
    sheet1["A4"] = config.regulation or "MR25 Regulations"
    style_range(sheet1, r4_rng, font=font_regulation, alignment=align_center)
    sheet1.row_dimensions[4].height = 19.5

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

    # 9. Student Data Rows (Rows 14 to 13 + N) - precompiled styles & hoisted coordinates
    _compiled = compile_cell_styles(wb, {
        'center': {'font': font_data, 'alignment': align_center, 'border': border_thin},
        'left': {'font': font_data, 'alignment': align_left, 'border': border_thin},
    })
    st_center = _compiled['center']
    st_left = _compiled['left']

    c5, c6, c7, c8, c9, c10 = (_col_idx(i) for i in range(5, 11))
    m1_cols = [_col_idx(11 + i) for i in range(11)]
    c22 = _col_idx(22)
    m2_cols = [_col_idx(23 + i) for i in range(11)]
    c34 = _col_idx(34)
    ppt_cols = [_col_idx(35 + i) for i in range(5)]
    c40 = _col_idx(40)
    see_cols = [_col_idx(41 + i) for i in range(5)]
    c46 = _col_idx(46)
    co_col_groups = [tuple(_col_idx(47 + co_i * 5 + j) for j in range(5)) for co_i in range(5)]

    l_E, l_F, l_G, l_H = _col_let("E"), _col_let("F"), _col_let("G"), _col_let("H")
    l_K, l_L, l_M, l_N, l_O, l_P, l_Q, l_R, l_S, l_T, l_U = (_col_let(x) for x in ("K","L","M","N","O","P","Q","R","S","T","U"))
    l_V, l_W, l_X, l_Y, l_Z = (_col_let(x) for x in ("V","W","X","Y","Z"))
    l_AA, l_AB, l_AC, l_AD, l_AE, l_AF, l_AG, l_AH = (_col_let(x) for x in ("AA","AB","AC","AD","AE","AF","AG","AH"))
    l_AI, l_AJ, l_AK, l_AL, l_AM, l_AN = (_col_let(x) for x in ("AI","AJ","AK","AL","AM","AN"))
    l_AO, l_AP, l_AQ, l_AR, l_AS, l_AT = (_col_let(x) for x in ("AO","AP","AQ","AR","AS","AT"))
    l_AU, l_AV, l_AW, l_AX, l_AY = (_col_let(x) for x in ("AU","AV","AW","AX","AY"))
    l_AZ, l_BA, l_BB, l_BC, l_BD = (_col_let(x) for x in ("AZ","BA","BB","BC","BD"))
    l_BE, l_BF, l_BG, l_BH, l_BI = (_col_let(x) for x in ("BE","BF","BG","BH","BI"))
    l_BJ, l_BK, l_BL, l_BM, l_BN = (_col_let(x) for x in ("BJ","BK","BL","BM","BN"))
    l_BO, l_BP, l_BQ, l_BR, l_BS = (_col_let(x) for x in ("BO","BP","BQ","BR","BS"))
    l_I, l_J = _col_let("I"), _col_let("J")

    def _put(row_num, col_num, val, style_arr):
        cell = sheet1.cell(row_num, col_num, val)
        cell._style = style_arr

    sheet1.sheet_format.defaultRowHeight = 15.75
    sheet1.sheet_format.customHeight = True
    for idx, s in enumerate(students):
        r = 14 + idx

        _put(r, 1, idx + 1, st_center)
        _put(r, 2, s['hall_ticket_no'], st_center)
        if has_student_names:
            _put(r, 3, s.get('student_name') or s.get('name') or '', st_left)

        m1_flag = parse_absent_status(s.get('mid1_raw'))
        m2_flag = parse_absent_status(s.get('mid2_raw'))
        ppt_flag = parse_absent_status(s.get('ppt_raw'))
        see_flag = parse_absent_status(s.get('see_raw'))

        _put(r, c5, m1_flag if m1_flag else f"={l_V}{r}", st_center)
        _put(r, c6, m2_flag if m2_flag else f"={l_AH}{r}", st_center)
        avg_f = (
            f"=ROUND(SUM({l_E}{r},{l_F}{r})/2,0)"
            if (m1_flag or m2_flag)
            else f"=ROUND(AVERAGE({l_E}{r},{l_F}{r}),0)"
        )
        _put(r, c7, avg_f, st_center)
        _put(r, c8, ppt_flag if ppt_flag else f"={l_AN}{r}", st_center)
        tot_int_f = f"=SUM({l_G}{r},{l_H}{r})" if ppt_flag else f"={l_G}{r}+{l_H}{r}"
        _put(r, c9, tot_int_f, st_center)
        _put(r, c10, see_flag if see_flag else f"={l_AT}{r}", st_center)

        m1_q = s['mid1_q_wise']
        m2_q = s['mid2_q_wise']
        ppt_q = s['ppt_q_wise']
        see_q = s['see_q_wise']

        for c_q, q_val in zip(m1_cols, m1_q):
            _put(r, c_q, q_val, st_center)
        _put(r, c22, f"=SUM({l_K}{r}:{l_U}{r})", st_center)

        for c_q, q_val in zip(m2_cols, m2_q):
            _put(r, c_q, q_val, st_center)
        _put(r, c34, f"=SUM({l_W}{r}:{l_AG}{r})", st_center)

        for c_q, q_val in zip(ppt_cols, ppt_q):
            _put(r, c_q, q_val, st_center)
        _put(r, c40, f"=SUM({l_AI}{r}:{l_AM}{r})", st_center)

        for c_q, q_val in zip(see_cols, see_q):
            _put(r, c_q, q_val, st_center)
        _put(r, c46, f"=SUM({l_AO}{r}:{l_AS}{r})", st_center)

        co_formulas = [
            (f"={l_K}{r}+{l_N}{r}+{l_O}{r}+{l_S}{r}", f"={l_AI}{r}", f"={l_AO}{r}", f"=ROUND(({l_AU}{r}/16)*40+({l_AV}{r}/2)*10+({l_AW}{r}/10)*50,0)", f"=IF({l_AX}{r}>=60,3,IF({l_AX}{r}>=50,2,1))"),
            (f"={l_L}{r}+{l_P}{r}+{l_Q}{r}+{l_T}{r}", f"={l_AJ}{r}", f"={l_AP}{r}", f"=ROUND(({l_AZ}{r}/16)*40+({l_BA}{r}/2)*10+({l_BB}{r}/10)*50,0)", f"=IF({l_BC}{r}>=60,3,IF({l_BC}{r}>=50,2,1))"),
            (f"={l_M}{r}+{l_R}{r}+{l_U}{r}+{l_W}{r}+{l_Z}{r}+{l_AE}{r}", f"={l_AK}{r}", f"={l_AQ}{r}", f"=ROUND(({l_BE}{r}/16)*40+({l_BF}{r}/2)*10+({l_BG}{r}/10)*50,0)", f"=IF({l_BH}{r}>=60,3,IF({l_BH}{r}>=50,2,1))"),
            (f"={l_X}{r}+{l_AA}{r}+{l_AB}{r}+{l_AF}{r}", f"={l_AL}{r}", f"={l_AR}{r}", f"=ROUND(({l_BJ}{r}/16)*40+({l_BK}{r}/2)*10+({l_BL}{r}/10)*50,0)", f"=IF({l_BM}{r}>=60,3,IF({l_BM}{r}>=50,2,1))"),
            (f"={l_Y}{r}+{l_AC}{r}+{l_AD}{r}+{l_AG}{r}", f"={l_AM}{r}", f"={l_AS}{r}", f"=ROUND(({l_BO}{r}/16)*40+({l_BP}{r}/2)*10+({l_BQ}{r}/10)*50,0)", f"=IF({l_BR}{r}>=60,3,IF({l_BR}{r}>=50,2,1))"),
        ]
        for cols_grp, f_grp in zip(co_col_groups, co_formulas):
            for c_target, f_str in zip(cols_grp, f_grp):
                _put(r, c_target, f_str, st_center)

        m1_tot = sum(m1_q)
        m2_tot = sum(m2_q)
        ppt_tot = sum(ppt_q)
        see_tot = sum(see_q)
        avg_mids = excel_round((m1_tot + m2_tot) / 2.0, 0)
        tot_mids = avg_mids + ppt_tot

        cache1[f"{l_E}{r}"] = m1_tot
        cache1[f"{l_F}{r}"] = m2_tot
        cache1[f"{l_G}{r}"] = avg_mids
        cache1[f"{l_H}{r}"] = ppt_tot
        cache1[f"{l_I}{r}"] = tot_mids
        cache1[f"{l_J}{r}"] = see_tot

        cache1[f"{l_V}{r}"] = m1_tot
        cache1[f"{l_AH}{r}"] = m2_tot
        cache1[f"{l_AN}{r}"] = ppt_tot
        cache1[f"{l_AT}{r}"] = see_tot

        co_res = compute_student_co_components(m1_q, m2_q, ppt_q, see_q)
        cache1[f"{l_AU}{r}"] = co_res['mids'][0]
        cache1[f"{l_AV}{r}"] = co_res['ppts'][0]
        cache1[f"{l_AW}{r}"] = co_res['sees'][0]
        cache1[f"{l_AX}{r}"] = co_res['ts'][0]
        cache1[f"{l_AY}{r}"] = co_res['aw'][0]

        cache1[f"{l_AZ}{r}"] = co_res['mids'][1]
        cache1[f"{l_BA}{r}"] = co_res['ppts'][1]
        cache1[f"{l_BB}{r}"] = co_res['sees'][1]
        cache1[f"{l_BC}{r}"] = co_res['ts'][1]
        cache1[f"{l_BD}{r}"] = co_res['aw'][1]

        cache1[f"{l_BE}{r}"] = co_res['mids'][2]
        cache1[f"{l_BF}{r}"] = co_res['ppts'][2]
        cache1[f"{l_BG}{r}"] = co_res['sees'][2]
        cache1[f"{l_BH}{r}"] = co_res['ts'][2]
        cache1[f"{l_BI}{r}"] = co_res['aw'][2]

        cache1[f"{l_BJ}{r}"] = co_res['mids'][3]
        cache1[f"{l_BK}{r}"] = co_res['ppts'][3]
        cache1[f"{l_BL}{r}"] = co_res['sees'][3]
        cache1[f"{l_BM}{r}"] = co_res['ts'][3]
        cache1[f"{l_BN}{r}"] = co_res['aw'][3]

        cache1[f"{l_BO}{r}"] = co_res['mids'][4]
        cache1[f"{l_BP}{r}"] = co_res['ppts'][4]
        cache1[f"{l_BQ}{r}"] = co_res['sees'][4]
        cache1[f"{l_BR}{r}"] = co_res['ts'][4]
        cache1[f"{l_BS}{r}"] = co_res['aw'][4]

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
        'A': 6.0, 'B': 14.0, 'C': 24.0, 'E': 9.0, 'F': 9.0, 'G': 11.5, 'H': 8.5,
        'I': 11.5, 'J': 11.5, 'K': 7.5, 'L': 8.5, 'M': 7.5, 'N': 7.0, 'O': 7.0, 'P': 7.0,
        'Q': 7.0, 'R': 7.0, 'S': 7.5, 'T': 7.5, 'U': 7.0, 'V': 7.5, 'W': 7.5, 'X': 8.0,
        'Y': 8.5, 'Z': 7.0, 'AA': 7.0, 'AB': 7.0, 'AC': 7.0, 'AD': 7.0, 'AE': 7.0, 'AF': 7.0,
        'AG': 7.0, 'AH': 7.5, 'AI': 7.0, 'AJ': 7.0, 'AK': 7.0, 'AL': 7.0, 'AM': 7.0,
        'AN': 7.5, 'AO': 9.5, 'AP': 9.5, 'AQ': 9.5, 'AR': 9.5, 'AS': 9.5, 'AT': 7.5,
        'AU': 7.5, 'AV': 7.5, 'AW': 7.5, 'AX': 8.5, 'AY': 7.0, 'AZ': 7.5, 'BA': 7.5,
        'BB': 7.5, 'BC': 8.5, 'BD': 7.0, 'BE': 7.5, 'BF': 7.5, 'BG': 7.5, 'BH': 8.5,
        'BI': 7.0, 'BJ': 7.5, 'BK': 7.5, 'BL': 7.5, 'BM': 8.5, 'BN': 7.0, 'BO': 7.5,
        'BP': 7.5, 'BQ': 7.5, 'BR': 8.5, 'BS': 7.0
    }
    for base_col_l, w in col_widths.items():
        if not has_student_names and base_col_l == 'C':
            continue
        actual_col_l = _col_let(base_col_l)
        sheet1.column_dimensions[actual_col_l].width = w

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
    style_range(sheet2, "A1:R1", font=Font(name="Times New Roman", size=15, bold=True), alignment=align_center)
    sheet2.row_dimensions[1].height = 22.0

    sheet2.merge_cells("A2:R2")
    sheet2["A2"] = config.department or "Department of Computer Science and Engineering"
    style_range(sheet2, "A2:R2", font=Font(name="Times New Roman", size=13, bold=True), alignment=align_center)
    sheet2.row_dimensions[2].height = 19.5

    sheet2.merge_cells("A3:R3")
    sheet2["A3"] = "Level of Attainment of Course Outcome"
    style_range(sheet2, "A3:R3", font=Font(name="Times New Roman", size=13, bold=True), alignment=align_center)
    sheet2.row_dimensions[3].height = 21.0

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

    # 13. Clustered Column Bar Chart on Sheet 2 (matching MR25-ATTAINMENT-50-50)
    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.grouping = "clustered"
    chart.overlap = 0
    chart.title = None
    chart.width = 18.5
    chart.height = 7.5
    chart.x_axis.title = "Course Outcomes"
    chart.x_axis.tickLblPos = "nextTo"
    chart.x_axis.delete = False
    chart.y_axis.title = "% of Attainment"
    chart.y_axis.tickLblPos = "nextTo"
    chart.y_axis.delete = False
    chart.y_axis.number_format = "0.00"
    chart.y_axis.scaling.min = 0

    # Categories: CO1 to CO5 in B11:B15
    cats = Reference(sheet2, min_col=2, min_row=11, max_row=15)
    chart.set_categories(cats)

    # Series for Level 1 %, Level 2 %, Level 3 %
    s1_ref = Reference(sheet2, min_col=5, min_row=11, max_row=15)
    s1 = Series(s1_ref, title="Level 1")
    s1.graphicalProperties.solidFill = "4F81BD"
    s2_ref = Reference(sheet2, min_col=9, min_row=11, max_row=15)
    s2 = Series(s2_ref, title="Level 2")
    s2.graphicalProperties.solidFill = "C0504D"
    s3_ref = Reference(sheet2, min_col=13, min_row=11, max_row=15)
    s3 = Series(s3_ref, title="Level 3")
    s3.graphicalProperties.solidFill = "9BBB59"

    chart.append(s1)
    chart.append(s2)
    chart.append(s3)
    chart.legend.position = "r"
    chart.legend.overlay = False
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
