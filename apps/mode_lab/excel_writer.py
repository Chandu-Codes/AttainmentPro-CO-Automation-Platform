import re
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.chart import BarChart, Reference, Series
from openpyxl.utils import column_index_from_string, get_column_letter
import apps.core.excel_utils
from apps.core.excel_utils import compile_cell_styles, norm_po_key, parse_absent_status
from apps.mode_lab.calc_engine import decompose_student_lab


def _style_range(sheet, cell_range, font=None, alignment=None, fill=None, border=None):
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


def write_output_excel(students, config, output_path):
    """
    Constructs the complete institutional 2-sheet Lab CO-PO Attainment Excel workbook
    matching Actual Sheets/Lab Actual Sheet.xlsx (48-col SHEET1 without Name,
    or 49-col SHEET1 with optional Student Name, plus Sheet2 Levels, BarChart & PO Matrix).
    """
    wb = openpyxl.Workbook()
    cache1 = {}
    cache2 = {}

    ws1 = wb.active
    ws1.title = "SHEET1"
    ws1.views.sheetView[0].showGridLines = True
    ws1.sheet_format.defaultRowHeight = 16.0
    ws1._formula_values = cache1

    ws2 = wb.create_sheet(title="Sheet2")
    ws2.views.sheetView[0].showGridLines = True
    ws2.sheet_format.defaultRowHeight = 18.0
    ws2._formula_values = cache2

    has_student_names = any(bool(str(s.get('name') or '').strip()) for s in students)
    shift = 1 if has_student_names else 0
    total_s1_cols = 48 + shift

    # Column mapping helper: base A..AV (1..48), shifted by +1 for C+ when optional Name is present
    def _c(base_letter):
        idx = column_index_from_string(base_letter)
        if idx >= 3:
            idx += shift
        return get_column_letter(idx)

    L = {
        'A': 'A', 'B': 'B',
        'C': _c('C'), 'D': _c('D'), 'E': _c('E'), 'F': _c('F'), 'G': _c('G'),
        'H': _c('H'), 'I': _c('I'), 'J': _c('J'), 'K': _c('K'), 'L': _c('L'),
        'M': _c('M'), 'N': _c('N'), 'O': _c('O'), 'P': _c('P'), 'Q': _c('Q'),
        'R': _c('R'), 'S': _c('S'), 'T': _c('T'), 'U': _c('U'), 'V': _c('V'),
        'W': _c('W'), 'X': _c('X'), 'Y': _c('Y'), 'Z': _c('Z'),
        'AA': _c('AA'), 'AB': _c('AB'), 'AC': _c('AC'), 'AD': _c('AD'),
        'AE': _c('AE'), 'AF': _c('AF'), 'AG': _c('AG'), 'AH': _c('AH'),
        'AI': _c('AI'), 'AJ': _c('AJ'), 'AK': _c('AK'), 'AL': _c('AL'),
        'AM': _c('AM'), 'AN': _c('AN'), 'AO': _c('AO'), 'AP': _c('AP'),
        'AQ': _c('AQ'), 'AR': _c('AR'), 'AS': _c('AS'), 'AT': _c('AT'),
        'AU': _c('AU'), 'AV': _c('AV'),
    }
    last_s1_col_let = L['AV']

    # Styles
    thin_side = Side(style='thin', color='000000')
    border_thin = Border(top=thin_side, bottom=thin_side, left=thin_side, right=thin_side)

    font_title = Font(name="Times New Roman", size=14, bold=True)
    font_sub = Font(name="Times New Roman", size=11, bold=True)
    font_bold = Font(name="Times New Roman", size=10, bold=True)
    font_data = Font(name="Calibri", size=10)
    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_left = Alignment(horizontal="left", vertical="center")

    fill_hdr = PatternFill(start_color="DCE6F1", end_color="DCE6F1", fill_type="solid")
    fill_co = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    fill_aw = PatternFill(start_color="EBF1DE", end_color="EBF1DE", fill_type="solid")

    college_name = (config.college_name or "MALLA REDDY ENGINEERING COLLEGE (AUTONOMOUS)").strip()
    dept_name = (config.department or "Department of Computer Science and Engineering").strip()
    if not dept_name.lower().startswith("department") and not dept_name.lower().startswith("dept"):
        dept_name = f"Department of {dept_name}"
    branch_short = dept_name.replace("Department of ", "").replace("department of ", "").strip()
    course_name = (config.course_name or "Lab Course").strip()
    course_code = (config.course_code or "").strip()
    acad_year = (config.academic_year or getattr(config, 'year_admitted', '') or "2025-2026").strip()
    year_sem = (config.year_semester or getattr(config, 'class_name', '') or "II Year I Sem").strip()
    faculty_name = (config.faculty_name or "").strip()

    # =========================================================================
    # SHEET1: Rows 1-7 Banners & Metadata (matching Actual Sheets/Lab Actual Sheet.xlsx)
    # =========================================================================
    ws1.row_dimensions[1].height = 24
    ws1.row_dimensions[2].height = 20
    ws1.row_dimensions[3].height = 20

    ws1.merge_cells(f"A1:{last_s1_col_let}1")
    ws1["A1"] = college_name
    _style_range(ws1, f"A1:{last_s1_col_let}1", font=font_title, alignment=align_center)

    ws1.merge_cells(f"A2:{last_s1_col_let}2")
    ws1["A2"] = f"    {dept_name}"
    _style_range(ws1, f"A2:{last_s1_col_let}2", font=font_sub, alignment=align_center)

    ws1.merge_cells(f"A3:{last_s1_col_let}3")
    ws1["A3"] = "Course Outcome and Program Outcome: Attainment"
    _style_range(ws1, f"A3:{last_s1_col_let}3", font=font_sub, alignment=align_center)

    ws1["A4"] = "Name of the faculty : "
    ws1["A4"].font = font_bold
    ws1.merge_cells(f"{L['C']}4:{L['J']}4")
    ws1[f"{L['C']}4"] = faculty_name
    _style_range(ws1, f"{L['C']}4:{L['J']}4", font=font_bold, alignment=align_left)

    ws1[f"{L['AG']}4"] = "Academic Year"
    ws1[f"{L['AG']}4"].font = font_bold
    ws1[f"{L['AM']}4"] = ":"
    ws1.merge_cells(f"{L['AN']}4:{L['AQ']}4")
    ws1[f"{L['AN']}4"] = acad_year
    _style_range(ws1, f"{L['AN']}4:{L['AQ']}4", font=font_bold, alignment=align_left)

    ws1["A5"] = "Branch:"
    ws1["A5"].font = font_bold
    ws1.merge_cells(f"{L['C']}5:{L['J']}5")
    ws1[f"{L['C']}5"] = branch_short
    _style_range(ws1, f"{L['C']}5:{L['J']}5", font=font_bold, alignment=align_left)

    ws1["A6"] = "Subject Name: "
    ws1["A6"].font = font_bold
    ws1.merge_cells(f"{L['C']}6:{L['J']}6")
    ws1[f"{L['C']}6"] = course_name
    _style_range(ws1, f"{L['C']}6:{L['J']}6", font=font_bold, alignment=align_left)

    ws1[f"{L['AG']}6"] = "Year and Semester"
    ws1[f"{L['AG']}6"].font = font_bold
    ws1[f"{L['AM']}6"] = ":"
    ws1.merge_cells(f"{L['AN']}6:{L['AQ']}6")
    ws1[f"{L['AN']}6"] = year_sem
    _style_range(ws1, f"{L['AN']}6:{L['AQ']}6", font=font_bold, alignment=align_left)

    ws1["A7"] = "Subject Code: "
    ws1["A7"].font = font_bold
    ws1.merge_cells(f"{L['C']}7:{L['J']}7")
    ws1[f"{L['C']}7"] = course_code
    _style_range(ws1, f"{L['C']}7:{L['J']}7", font=font_bold, alignment=align_left)

    # =========================================================================
    # SHEET1: Rows 8-10 Headers
    # =========================================================================
    ws1.row_dimensions[8].height = 20
    ws1.row_dimensions[9].height = 30
    ws1.row_dimensions[10].height = 18

    base_vertical_headers = [
        ("A", "S. No"),
        ("B", "H. No."),
        ("C", "Internal"),
        ("D", "External"),
        ("E", "Internal I"),
        ("F", "Internal II"),
        ("G", "Internal I Rescale"),
        ("H", "Internal II Rescale"),
        ("I", "Total Marks"),
        ("J", "External Marks"),
    ]
    if has_student_names:
        ws1.merge_cells("C8:C10")
        ws1["C8"] = "Student Name"
        _style_range(ws1, "C8:C10", font=font_bold, alignment=align_center, fill=fill_hdr, border=border_thin)

    for base_let, title in base_vertical_headers:
        cl = L[base_let]
        ws1.merge_cells(f"{cl}8:{cl}10")
        ws1[f"{cl}8"] = title
        _style_range(ws1, f"{cl}8:{cl}10", font=font_bold, alignment=align_center, fill=fill_hdr, border=border_thin)

    # Mid - I (K:N), Mid - II (O:R)
    for start_b, end_b, title in [("K", "N", "Mid - I"), ("O", "R", "Mid - II")]:
        ws1.merge_cells(f"{L[start_b]}8:{L[end_b]}8")
        ws1[f"{L[start_b]}8"] = title
        _style_range(ws1, f"{L[start_b]}8:{L[end_b]}8", font=font_bold, alignment=align_center, fill=fill_hdr, border=border_thin)

    mid_sub_cols = [
        ("K", "Day to Day Evaluation", 20), ("L", "Lab Marks", 20), ("M", "Viva Voice", 10), ("N", "Total", 50),
        ("O", "Day to Day Evaluation", 20), ("P", "Lab Marks", 20), ("Q", "Viva Voice", 10), ("R", "Total", 50),
    ]
    for b_let, lbl, mx in mid_sub_cols:
        cl = L[b_let]
        ws1[f"{cl}9"] = lbl
        ws1[f"{cl}10"] = mx
        ws1[f"{cl}9"].font = font_bold; ws1[f"{cl}9"].alignment = align_center; ws1[f"{cl}9"].fill = fill_hdr; ws1[f"{cl}9"].border = border_thin
        ws1[f"{cl}10"].font = font_bold; ws1[f"{cl}10"].alignment = align_center; ws1[f"{cl}10"].fill = fill_hdr; ws1[f"{cl}10"].border = border_thin

    # Internals (S:W), Externals (X:AB)
    ws1.merge_cells(f"{L['S']}8:{L['W']}8"); ws1[f"{L['S']}8"] = "Internals"
    _style_range(ws1, f"{L['S']}8:{L['W']}8", font=font_bold, alignment=align_center, fill=fill_hdr, border=border_thin)
    ws1.merge_cells(f"{L['X']}8:{L['AB']}8"); ws1[f"{L['X']}8"] = "Externals"
    _style_range(ws1, f"{L['X']}8:{L['AB']}8", font=font_bold, alignment=align_center, fill=fill_hdr, border=border_thin)

    for idx, b_let in enumerate(["S", "T", "U", "V", "W"]):
        cl = L[b_let]
        ws1[f"{cl}9"] = f"CO{idx+1}"; ws1[f"{cl}10"] = 20
        ws1[f"{cl}9"].font = font_bold; ws1[f"{cl}9"].alignment = align_center; ws1[f"{cl}9"].fill = fill_co; ws1[f"{cl}9"].border = border_thin
        ws1[f"{cl}10"].font = font_bold; ws1[f"{cl}10"].alignment = align_center; ws1[f"{cl}10"].fill = fill_co; ws1[f"{cl}10"].border = border_thin

    for idx, b_let in enumerate(["X", "Y", "Z", "AA", "AB"]):
        cl = L[b_let]
        ws1[f"{cl}9"] = f"CO{idx+1}"; ws1[f"{cl}10"] = 14
        ws1[f"{cl}9"].font = font_bold; ws1[f"{cl}9"].alignment = align_center; ws1[f"{cl}9"].fill = fill_co; ws1[f"{cl}9"].border = border_thin
        ws1[f"{cl}10"].font = font_bold; ws1[f"{cl}10"].alignment = align_center; ws1[f"{cl}10"].fill = fill_co; ws1[f"{cl}10"].border = border_thin

    # Total (AC:AV) -> CO1..CO5 (M, T, P, AW)
    ws1.merge_cells(f"{L['AC']}8:{L['AV']}8"); ws1[f"{L['AC']}8"] = "Total"
    _style_range(ws1, f"{L['AC']}8:{L['AV']}8", font=font_bold, alignment=align_center, fill=fill_hdr, border=border_thin)

    co_col_groups = [
        ("CO1", "AC", "AD", "AE", "AF"),
        ("CO2", "AG", "AH", "AI", "AJ"),
        ("CO3", "AK", "AL", "AM", "AN"),
        ("CO4", "AO", "AP", "AQ", "AR"),
        ("CO5", "AS", "AT", "AU", "AV"),
    ]
    for co_label, bm, bt, bp, baw in co_col_groups:
        ws1.merge_cells(f"{L[bm]}9:{L[baw]}9")
        ws1[f"{L[bm]}9"] = co_label
        _style_range(ws1, f"{L[bm]}9:{L[baw]}9", font=font_bold, alignment=align_center, fill=fill_co, border=border_thin)
        for sub_b, sub_txt in [(bm, "M"), (bt, "T"), (bp, "P"), (baw, "AW")]:
            cl = L[sub_b]
            ws1[f"{cl}10"] = sub_txt
            ws1[f"{cl}10"].font = font_bold
            ws1[f"{cl}10"].alignment = align_center
            ws1[f"{cl}10"].fill = fill_aw if sub_b == baw else fill_co
            ws1[f"{cl}10"].border = border_thin

    # =========================================================================
    # SHEET1: Student Rows (Row 11 to 10 + N) with Live Excel Formulas
    # =========================================================================
    styles = compile_cell_styles(wb, {
        'center': {'font': font_data, 'alignment': align_center, 'border': border_thin},
        'left': {'font': font_data, 'alignment': align_left, 'border': border_thin},
        'round0': {'font': font_data, 'alignment': align_center, 'border': border_thin, 'number_format': '0'},
        'aw': {'font': Font(name="Calibri", size=10, bold=True), 'alignment': align_center, 'border': border_thin, 'fill': fill_aw},
        'summary': {'font': font_bold, 'alignment': align_center, 'border': border_thin, 'number_format': '0.00'},
    })
    st_center = styles['center']
    st_left = styles['left']
    st_round0 = styles['round0']
    st_aw = styles['aw']

    col_idx_map = {k: column_index_from_string(v) for k, v in L.items()}

    def _put(row_num, base_let, val, st):
        cell = ws1.cell(row=row_num, column=col_idx_map[base_let], value=val)
        cell._style = st
        return cell

    start_row = 11
    n_students = len(students)
    co_aw_lists = [[] for _ in range(5)]
    co_p_lists = [[] for _ in range(5)]

    for idx, s in enumerate(students):
        r = start_row + idx
        comp = s.get('lab_comp') or decompose_student_lab(s, idx=idx)

        _put(r, 'A', s.get('s_no', idx + 1), st_center)
        _put(r, 'B', s.get('reg_no', ''), st_center)
        if has_student_names:
            c_name = ws1.cell(row=r, column=3, value=s.get('name', ''))
            c_name._style = st_left

        int_flag = parse_absent_status(s.get('int_display'))
        int_disp = int_flag if int_flag else s.get('int_display', comp['int_40'])
        ext_disp = s.get('ext_display', comp['grade'])

        _put(r, 'C', int_disp, st_center)
        _put(r, 'D', ext_disp, st_center)
        _put(r, 'E', comp['e_int1'], st_center)
        f_f = f"=2*N({L['C']}{r})-{L['E']}{r}" if int_flag else f"=2*{L['C']}{r}-{L['E']}{r}"
        _put(r, 'F', f_f, st_center)
        cache1[f"{L['F']}{r}"] = comp['f_int2']
        _put(r, 'G', f"=({L['E']}{r}*(5/3))", st_round0)
        cache1[f"{L['G']}{r}"] = comp['g_rescaled']
        _put(r, 'H', f"=({L['F']}{r}*(5/3))", st_round0)
        cache1[f"{L['H']}{r}"] = comp['h_rescaled']
        _put(r, 'I', comp['total_marks'], st_center)
        f_j = f"=IF(N({L['I']}{r})-N({L['C']}{r})>0,N({L['I']}{r})-N({L['C']}{r}),0)" if int_flag else f"=IF({L['I']}{r}-{L['C']}{r}>0,{L['I']}{r}-{L['C']}{r},0)"
        _put(r, 'J', f_j, st_center)
        cache1[f"{L['J']}{r}"] = comp['ext_60']

        # Mid - I & Mid - II Breakdown (deterministic + formula Viva/Total)
        _put(r, 'K', comp['k'], st_center)
        _put(r, 'L', comp['l'], st_center)
        _put(r, 'M', f"=IF({L['G']}{r}-{L['K']}{r}-{L['L']}{r}>0,{L['G']}{r}-{L['K']}{r}-{L['L']}{r},0)", st_round0)
        cache1[f"{L['M']}{r}"] = comp['m']
        _put(r, 'N', f"=SUM({L['K']}{r}:{L['M']}{r})", st_round0)
        cache1[f"{L['N']}{r}"] = comp['n']

        _put(r, 'O', comp['o'], st_center)
        _put(r, 'P', comp['p'], st_center)
        _put(r, 'Q', f"=IF({L['H']}{r}-{L['O']}{r}-{L['P']}{r}>0,{L['H']}{r}-{L['O']}{r}-{L['P']}{r},0)", st_round0)
        cache1[f"{L['Q']}{r}"] = comp['q']
        _put(r, 'R', f"=SUM({L['O']}{r}:{L['Q']}{r})", st_round0)
        cache1[f"{L['R']}{r}"] = comp['r']

        # Internals S..W
        _put(r, 'S', f"=ROUNDUP(({L['K']}{r}*0.25)+({L['L']}{r}*0.25)+({L['O']}{r}*0.25)+({L['P']}{r}*0.25),0)", st_center)
        _put(r, 'T', f"=ROUNDUP(({L['K']}{r}*0.25)+({L['L']}{r}*0.25)+({L['O']}{r}*0.25)+({L['P']}{r}*0.25),0)", st_center)
        _put(r, 'U', f"=ROUNDDOWN(({L['K']}{r}*0.25)+({L['L']}{r}*0.25)+({L['O']}{r}*0.25)+({L['P']}{r}*0.25),0)", st_center)
        _put(r, 'V', f"=ROUNDUP(({L['K']}{r}*0.25)+({L['L']}{r}*0.25)+({L['O']}{r}*0.25)+({L['P']}{r}*0.25),0)", st_center)
        _put(r, 'W', f"={L['M']}{r}+{L['Q']}{r}+ROUNDUP(({L['K']}{r}*0.2)+({L['O']}{r}*0.2),0)", st_round0)
        for i, b_let in enumerate(["S", "T", "U", "V", "W"]):
            cache1[f"{L[b_let]}{r}"] = comp['internals'][i]

        # Externals X..AB
        for i, b_let in enumerate(["X", "Y", "Z", "AA", "AB"]):
            _put(r, b_let, f"=IF({L['J']}{r}<=0,0,ROUNDUP({L['J']}{r}*0.2,0))", st_center)
            cache1[f"{L[b_let]}{r}"] = comp['externals'][i]

        # CO1..CO5 M, T, P, AW (with fixed >=70 / >=60 and AP/AT references)
        co_specs = [
            ('S', 'X', 'AC', 'AD', 'AE', 'AF', f"={L['S']}{r}*0.5", 80, 70),
            ('T', 'Y', 'AG', 'AH', 'AI', 'AJ', f"=ROUNDUP(({L['T']}{r}*0.5),0)", 80, 70),
            ('U', 'Z', 'AK', 'AL', 'AM', 'AN', f"=ROUNDUP(({L['U']}{r}*0.5),0)", 80, 70),
            ('V', 'AA', 'AO', 'AP', 'AQ', 'AR', f"=ROUNDUP(({L['V']}{r}*0.5),0)", 70, 60),
            ('W', 'AB', 'AS', 'AT', 'AU', 'AV', f"=ROUNDUP(({L['W']}{r}*0.5),0)", 60, 50),
        ]
        for ci, (bi, bx, bm, bt, bp, baw, f_m, t3, t2) in enumerate(co_specs):
            _put(r, bm, f_m, st_center)
            _put(r, bt, f"=ROUND(({L[bm]}{r}*0.5)+({L[bx]}{r}*0.5),0)", st_center)
            _put(r, bp, f"=ROUNDUP(({L[bt]}{r}/11*100),0)", st_center)
            _put(r, baw, f"=IF(({L[bp]}{r}>={t3}),3,IF(({L[bp]}{r}>={t2}),2,1))", st_aw)

            cache1[f"{L[bm]}{r}"] = comp['co_m'][ci]
            cache1[f"{L[bt]}{r}"] = comp['co_t'][ci]
            cache1[f"{L[bp]}{r}"] = comp['co_p'][ci]
            cache1[f"{L[baw]}{r}"] = comp['co_aw'][ci]
            co_aw_lists[ci].append(comp['co_aw'][ci])
            co_p_lists[ci].append(comp['co_p'][ci])

    # Bottom Summary Row (Row last_row + 2)
    last_row = start_row + n_students - 1 if n_students > 0 else start_row
    avg_row = last_row + 2
    st_summary = styles['summary']

    sum_targets = [
        ('AE', co_p_lists[0]), ('AF', co_aw_lists[0]),
        ('AI', co_p_lists[1]), ('AJ', co_aw_lists[1]),
        ('AM', co_p_lists[2]), ('AN', co_aw_lists[2]),
        ('AQ', co_p_lists[3]), ('AR', co_aw_lists[3]),
        ('AU', co_p_lists[4]), ('AV', co_aw_lists[4]),
    ]
    for b_let, vals in sum_targets:
        cl = L[b_let]
        _put(avg_row, b_let, f"=SUM({cl}{start_row}:{cl}{last_row})/Sheet2!$D$6", st_summary)
        cache1[f"{cl}{avg_row}"] = (sum(vals) / n_students) if n_students > 0 else 0.0

    # Column widths on SHEET1
    ws1.column_dimensions['A'].width = 6.5
    ws1.column_dimensions['B'].width = 14
    if has_student_names:
        ws1.column_dimensions['C'].width = 24
    for base_let in ("C", "D", "E", "F", "G", "H", "I", "J"):
        ws1.column_dimensions[L[base_let]].width = 9.5
    for idx in range(column_index_from_string(L['K']), total_s1_cols + 1):
        ws1.column_dimensions[get_column_letter(idx)].width = 6.2

    # =========================================================================
    # SHEET2: Institutional CO-PO Attainment Summary & Chart
    # =========================================================================
    ws2.row_dimensions[1].height = 22
    ws2.row_dimensions[2].height = 18
    ws2.row_dimensions[3].height = 18

    ws2.merge_cells("A1:R1"); ws2["A1"] = college_name
    _style_range(ws2, "A1:R1", font=font_title, alignment=align_center)
    ws2.merge_cells("A2:R2"); ws2["A2"] = dept_name
    _style_range(ws2, "A2:R2", font=font_sub, alignment=align_center)
    ws2.merge_cells("A3:R3"); ws2["A3"] = "Level of Attainment of Course Outcome"
    _style_range(ws2, "A3:R3", font=font_sub, alignment=align_center)

    # Metadata Rows 4-7
    ws2.merge_cells("B4:C4"); ws2["B4"] = "Academic year : "; ws2["B4"].font = font_bold
    ws2.merge_cells("D4:G4"); ws2["D4"] = f"=SHEET1!{L['AN']}4"; ws2["D4"].font = font_bold; cache2["D4"] = acad_year
    ws2.merge_cells("J4:L4"); ws2["J4"] = branch_short; ws2["J4"].font = font_bold

    ws2.merge_cells("B5:C5"); ws2["B5"] = "Subject Code: "; ws2["B5"].font = font_bold
    ws2["D5"] = f"=SHEET1!{L['C']}7"; ws2["D5"].font = font_bold; cache2["D5"] = course_code

    ws2.merge_cells("B6:C6"); ws2["B6"] = "Student Strength:"; ws2["B6"].font = font_bold
    ws2["D6"] = n_students; ws2["D6"].font = font_bold; ws2["D6"].alignment = align_center
    ws2.merge_cells("J6:L6"); ws2["J6"] = "Faculty Name      :"; ws2["J6"].font = font_bold
    ws2.merge_cells("M6:P6"); ws2["M6"] = f"=SHEET1!{L['C']}4"; ws2["M6"].font = font_bold; cache2["M6"] = faculty_name

    ws2.merge_cells("B7:C7"); ws2["B7"] = "Subject Name: "; ws2["B7"].font = font_bold
    ws2.merge_cells("D7:G7"); ws2["D7"] = f"=SHEET1!{L['C']}6"; ws2["D7"].font = font_bold; cache2["D7"] = course_name

    # Attainment Level Table (Rows 8-15)
    ws2.merge_cells("B8:B10"); ws2["B8"] = "Course Outcomes"
    _style_range(ws2, "B8:B10", font=font_bold, alignment=align_center, fill=fill_hdr, border=border_thin)
    ws2.merge_cells("C8:N8"); ws2["C8"] = "Attainment Level of COs"
    _style_range(ws2, "C8:N8", font=font_bold, alignment=align_center, fill=fill_hdr, border=border_thin)

    for s_col, e_col, lbl in [("C", "F", "Level 1"), ("G", "J", "Level 2"), ("K", "N", "Level 3")]:
        ws2.merge_cells(f"{s_col}9:{e_col}9"); ws2[f"{s_col}9"] = lbl
        _style_range(ws2, f"{s_col}9:{e_col}9", font=font_bold, alignment=align_center, fill=fill_co, border=border_thin)

    for c_col, p_col in [("C", "E"), ("G", "I"), ("K", "M")]:
        c_end = get_column_letter(column_index_from_string(c_col) + 1)
        p_end = get_column_letter(column_index_from_string(p_col) + 1)
        ws2.merge_cells(f"{c_col}10:{c_end}10"); ws2[f"{c_col}10"] = "Count"
        ws2.merge_cells(f"{p_col}10:{p_end}10"); ws2[f"{p_col}10"] = "%"
        _style_range(ws2, f"{c_col}10:{p_end}10", font=font_bold, alignment=align_center, fill=fill_co, border=border_thin)

    aw_col_bases = ["AF", "AJ", "AN", "AR", "AV"]
    for idx in range(5):
        r = 11 + idx
        aw_let = L[aw_col_bases[idx]]
        ws2[f"B{r}"] = f"CO {idx+1}"
        ws2[f"B{r}"].font = font_bold; ws2[f"B{r}"].alignment = align_center; ws2[f"B{r}"].border = border_thin

        for c_col, p_col in [("C", "E"), ("G", "I"), ("K", "M")]:
            c_end = get_column_letter(column_index_from_string(c_col) + 1)
            p_end = get_column_letter(column_index_from_string(p_col) + 1)
            ws2.merge_cells(f"{c_col}{r}:{c_end}{r}")
            ws2.merge_cells(f"{p_col}{r}:{p_end}{r}")

        ws2[f"C{r}"] = f"=COUNTIF(SHEET1!{aw_let}{start_row}:{aw_let}{last_row},1)"
        ws2[f"E{r}"] = f"=(C{r}/D6)*100"
        ws2[f"G{r}"] = f"=COUNTIF(SHEET1!{aw_let}{start_row}:{aw_let}{last_row},2)"
        ws2[f"I{r}"] = f"=(G{r}/D6)*100"
        ws2[f"K{r}"] = f"=COUNTIF(SHEET1!{aw_let}{start_row}:{aw_let}{last_row},3)"
        ws2[f"M{r}"] = f"=(K{r}/D6)*100"
        for pf in ("E", "I", "M"):
            ws2[f"{pf}{r}"].number_format = "0.00"
        _style_range(ws2, f"C{r}:N{r}", font=font_data, alignment=align_center, border=border_thin)

        lvls = co_aw_lists[idx]
        c1, c2, c3 = lvls.count(1), lvls.count(2), lvls.count(3)
        p1 = (c1 / n_students) * 100.0 if n_students else 0.0
        p2 = (c2 / n_students) * 100.0 if n_students else 0.0
        p3 = (c3 / n_students) * 100.0 if n_students else 0.0
        cache2[f"C{r}"] = cache2[f"D{r}"] = c1
        cache2[f"E{r}"] = cache2[f"F{r}"] = p1
        cache2[f"G{r}"] = cache2[f"H{r}"] = c2
        cache2[f"I{r}"] = cache2[f"J{r}"] = p2
        cache2[f"K{r}"] = cache2[f"L{r}"] = c3
        cache2[f"M{r}"] = cache2[f"N{r}"] = p3

    # Chart at B17
    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.grouping = "clustered"
    chart.overlap = 0
    chart.title = None
    chart.width = 18.5
    chart.height = 7.5
    chart.x_axis.tickLblPos = "nextTo"
    chart.x_axis.delete = False
    chart.y_axis.tickLblPos = "nextTo"
    chart.y_axis.delete = False
    chart.y_axis.number_format = "0.0"
    chart.y_axis.scaling.min = 0

    cats = Reference(ws2, min_col=2, min_row=11, max_row=15)
    chart.set_categories(cats)
    s1 = Series(Reference(ws2, min_col=5, min_row=11, max_row=15), title="Level 1")
    s1.graphicalProperties.solidFill = "4F81BD"
    s2 = Series(Reference(ws2, min_col=9, min_row=11, max_row=15), title="Level 2")
    s2.graphicalProperties.solidFill = "C0504D"
    s3 = Series(Reference(ws2, min_col=13, min_row=11, max_row=15), title="Level 3")
    s3.graphicalProperties.solidFill = "9BBB59"
    chart.append(s1); chart.append(s2); chart.append(s3)
    chart.legend.position = "b"
    chart.legend.overlay = False
    ws2.add_chart(chart, "B17")

    # =========================================================================
    # SHEET2: CO-PO Attainment Matrix (Rows 36-49)
    # =========================================================================
    ws2.merge_cells("A36:R36"); ws2["A36"] = "CO PO Attainment"
    _style_range(ws2, "A36:R36", font=font_sub, alignment=align_center, fill=fill_hdr, border=border_thin)

    ws2.merge_cells("A38:A39"); ws2["A38"] = "Name of the course"
    _style_range(ws2, "A38:A39", font=font_bold, alignment=align_center, fill=fill_co, border=border_thin)
    ws2.merge_cells("B38:B39"); ws2["B38"] = "CO'S"
    _style_range(ws2, "B38:B39", font=font_bold, alignment=align_center, fill=fill_co, border=border_thin)
    ws2.merge_cells("C38:C39"); ws2["C38"] = "Attained values"
    _style_range(ws2, "C38:C39", font=font_bold, alignment=align_center, fill=fill_co, border=border_thin)
    ws2.merge_cells("D38:R38"); ws2["D38"] = "Contribution to Program Outcomes"
    _style_range(ws2, "D38:R38", font=font_bold, alignment=align_center, fill=fill_co, border=border_thin)

    po_labels = ["PO-1", "PO-2", "PO-3", "PO-4", "PO-5", "PO-6", "PO-7", "PO-8", "PO-9", "PO-10", "PO-11", "PO-12", "PSO-1", "PSO-2", "PSO-3"]
    for idx, lbl in enumerate(po_labels):
        col_let = get_column_letter(4 + idx)
        ws2[f"{col_let}39"] = lbl
        ws2[f"{col_let}39"].font = font_bold; ws2[f"{col_let}39"].alignment = align_center; ws2[f"{col_let}39"].border = border_thin

    ws2.merge_cells("A40:A44"); ws2["A40"] = f"=SHEET1!{L['C']}6"; cache2["A40"] = course_name
    _style_range(ws2, "A40:A44", font=font_bold, alignment=align_center, border=border_thin)

    mapping = config.co_po_mapping or {}
    co_avgs = []
    for idx in range(5):
        r = 40 + idx
        co_key = f"CO{idx+1}"
        aw_let = L[aw_col_bases[idx]]
        ws2[f"B{r}"] = co_key
        ws2[f"B{r}"].font = font_bold; ws2[f"B{r}"].alignment = align_center; ws2[f"B{r}"].border = border_thin

        ws2[f"C{r}"] = f"=SHEET1!{aw_let}{avg_row}"
        ws2[f"C{r}"].font = font_data; ws2[f"C{r}"].alignment = align_center; ws2[f"C{r}"].border = border_thin
        ws2[f"C{r}"].number_format = "0.00"
        avg_val = (sum(co_aw_lists[idx]) / n_students) if n_students > 0 else 0.0
        cache2[f"C{r}"] = avg_val
        co_avgs.append(avg_val)

        co_map = mapping.get(co_key, {})
        n_map = {norm_po_key(k): v for k, v in co_map.items()}
        for j, lbl in enumerate(po_labels):
            col_let = get_column_letter(4 + j)
            w = n_map.get(norm_po_key(lbl))
            cell = ws2[f"{col_let}{r}"]
            if w is not None and str(w).strip() not in ("", "None"):
                try:
                    fw = float(w)
                    cell.value = int(fw) if fw.is_integer() else fw
                except (ValueError, TypeError):
                    cell.value = None
            else:
                cell.value = None
            cell.font = font_data; cell.alignment = align_center; cell.border = border_thin

    # Rows 47-49: PO Attainment Summary
    ws2.merge_cells("B47:C47"); ws2["B47"] = "Name of the course"
    _style_range(ws2, "B47:C47", font=font_bold, alignment=align_center, fill=fill_co, border=border_thin)
    ws2.merge_cells("B48:C49"); ws2["B48"] = "=A40"; cache2["B48"] = course_name
    _style_range(ws2, "B48:C49", font=font_bold, alignment=align_center, border=border_thin)

    for j, lbl in enumerate(po_labels):
        col_let = get_column_letter(4 + j)
        ws2[f"{col_let}47"] = lbl
        ws2[f"{col_let}47"].font = font_bold; ws2[f"{col_let}47"].alignment = align_center; ws2[f"{col_let}47"].fill = fill_co; ws2[f"{col_let}47"].border = border_thin

        ws2[f"{col_let}48"] = f"=(C40*{col_let}40)+(C41*{col_let}41)+(C42*{col_let}42)+(C43*{col_let}43)+(C44*{col_let}44)"
        ws2[f"{col_let}48"].font = font_data; ws2[f"{col_let}48"].alignment = align_center; ws2[f"{col_let}48"].border = border_thin; ws2[f"{col_let}48"].number_format = "0.00"

        ws2[f"{col_let}49"] = f"=IF(SUM({col_let}40:{col_let}44)=0,0,{col_let}48/SUM({col_let}40:{col_let}44))"
        ws2[f"{col_let}49"].font = font_bold; ws2[f"{col_let}49"].alignment = align_center; ws2[f"{col_let}49"].fill = fill_aw; ws2[f"{col_let}49"].border = border_thin; ws2[f"{col_let}49"].number_format = "0.00"

        num = 0.0
        den = 0.0
        for ci in range(5):
            w = ws2[f"{col_let}{40+ci}"].value
            if w is not None:
                num += co_avgs[ci] * float(w)
                den += float(w)
        cache2[f"{col_let}48"] = num
        cache2[f"{col_let}49"] = (num / den) if den > 0 else 0.0

    # Sheet2 column widths
    ws2.column_dimensions['A'].width = 20
    ws2.column_dimensions['B'].width = 16
    ws2.column_dimensions['C'].width = 14
    for col_i in range(4, 19):
        ws2.column_dimensions[get_column_letter(col_i)].width = 7.5

    wb.save(output_path)
