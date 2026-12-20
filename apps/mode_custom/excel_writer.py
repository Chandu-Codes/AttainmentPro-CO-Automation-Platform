"""
Institutional Excel Report Writer for Custom Dynamic Attainment (1-100%).

Generates a 57/58-column institutional workbook matching mode_70_30's exact
column structure, multi-level headers, question breakdowns, and Sheet 2
'Attainment of CO' (BarChart + 5x15 PO/PSO Matrix), while dynamically
parameterizing:
  - Internal / External weightage split (0-100% / 100-0%)
  - Raw MID I / MID II / SEE maximum marks and question allocations
  - Level 3 / Level 2 cutoff thresholds
  - Direct / Indirect (Course End Survey) combination ratio
  - Optional Student Name omission (58 cols when present, 57 cols when absent)
"""

import re
from copy import copy
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.chart import BarChart, Reference, Series
from openpyxl.chart.series import SeriesLabel
from openpyxl.utils import column_index_from_string, get_column_letter
import apps.core.excel_utils  # noqa: F401 - activates _formula_values writer hook
from apps.core.excel_utils import safe_eval_math, compile_cell_styles, parse_absent_status

from .calc_engine import (
    compute_student_co_from_questions,
    distribute_to_cos,
    excel_round,
)


def _apply_thin_borders(cell):
    thin_side = Side(style="thin", color="808080")
    cell.border = Border(top=thin_side, bottom=thin_side, left=thin_side, right=thin_side)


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


def _fmt_num(val):
    if isinstance(val, (int, float)) and float(val).is_integer():
        return int(val)
    return round(float(val), 2)


def write_excel_report_custom(config, students, rules, output_path):
    """Generates the institutional 57/58-col workbook for Custom Dynamic Attainment."""
    wb = openpyxl.Workbook()
    wb.calculation.fullCalcOnLoad = True

    # ----------------------------------------------------
    # SHEET 1: CONSOLIDATED REPORT (57/58-COLUMN LAYOUT)
    # ----------------------------------------------------
    sheet1 = wb.active
    sheet1.title = "1"
    sheet1.views.sheetView[0].showGridLines = True
    sheet1._formula_values = {}
    cache1 = sheet1._formula_values

    n_students = len(students)
    last_row = 13 + n_students
    summary_row = last_row + 3

    has_student_names = any(bool(str(s.get("student_name") or "").strip()) for s in students)
    # Always omit duplicate col 4 ('Average of MID I and MID II'),
    # and omit col 3 ('Student Name') when no names exist in the input.
    max_table_col = 58 if has_student_names else 57
    last_col_letter = get_column_letter(max_table_col)

    def _col_idx(base_idx):
        if base_idx <= 2:
            return base_idx
        if base_idx == 3:
            return 3
        return base_idx - 1 if has_student_names else base_idx - 2

    def _col_let(base_letter):
        return get_column_letter(_col_idx(column_index_from_string(base_letter)))

    def _shift_coord(coord):
        m = re.match(r"^([A-Z]+)(\d+)$", coord)
        if not m:
            return coord
        return f"{_col_let(m.group(1))}{m.group(2)}"

    def _rng(base_rng):
        return ":".join(_shift_coord(p) for p in base_rng.split(":"))

    def _f(formula_str):
        return re.sub(r"(?<!\$)\b([A-Z]{1,2})(\d+)\b", lambda m: f"{_col_let(m.group(1))}{m.group(2)}", formula_str)

    int_w = int(rules["internal_weight"])
    ext_w = int(rules["external_weight"])
    int_max = _fmt_num(rules["internal_max"])
    ext_max = _fmt_num(rules["external_max"])
    dir_w = int(rules["direct_weight"])
    ind_w = int(rules["indirect_weight"])
    l3 = _fmt_num(rules["l3_cutoff"])
    l2 = _fmt_num(rules["l2_cutoff"])
    mid1_q_max = [_fmt_num(x) for x in rules["mid1_q_max"]]
    mid2_q_max = [_fmt_num(x) for x in rules["mid2_q_max"]]
    see_q_max = [_fmt_num(x) for x in rules["co_max_external"]]

    college_name = config.college_name or "MALLA REDDY ENGINEERING COLLEGE (AUTONOMOUS)"
    college_address = getattr(config, "college_address", "") or "Maisammaguda, Dhulappally (via), Kompally (PO), Secunderabad -500100"
    department = config.department or "Department of Computer Science and Engineering"
    regulation = config.regulation or f"{int_w}-{ext_w} Custom OBE Regulations"

    # Stylings (matching mode_70_30)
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
    align_left = Alignment(horizontal="left", vertical="center", wrap_text=True)

    thin_side = Side(style="thin", color="808080")
    border_thin = Border(top=thin_side, bottom=thin_side, left=thin_side, right=thin_side)
    medium_side = Side(style="medium", color="000000")
    border_medium = Border(top=medium_side, bottom=medium_side, left=medium_side, right=medium_side)
    fill_formula_box = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")

    # 1. Banner Rows 1-4
    sheet1.merge_cells(f"A1:{last_col_letter}1")
    sheet1["A1"] = college_name
    _style_range(sheet1, f"A1:{last_col_letter}1", font=font_title, alignment=align_center)
    sheet1.row_dimensions[1].height = 20.25

    sheet1.merge_cells(f"A2:{last_col_letter}2")
    sheet1["A2"] = college_address
    _style_range(sheet1, f"A2:{last_col_letter}2", font=Font(name="Times New Roman", size=16), alignment=align_center)
    sheet1.row_dimensions[2].height = 21.0

    sheet1.merge_cells(f"A3:{last_col_letter}3")
    sheet1["A3"] = department
    _style_range(sheet1, f"A3:{last_col_letter}3", font=Font(name="Times New Roman", size=16, bold=True), alignment=align_center)
    sheet1.row_dimensions[3].height = 20.4

    sheet1.merge_cells(f"A4:{last_col_letter}4")
    sheet1["A4"] = f"{regulation} ({int_w}-{ext_w} Attainment Model)"
    _style_range(sheet1, f"A4:{last_col_letter}4", font=Font(name="Times New Roman", size=14, bold=True), alignment=align_center)
    sheet1.row_dimensions[4].height = 18.0

    # 2. Course Details (Rows 5-7, matching mode_70_30 exact metadata coords) + Formulas Box (Q5:AI7)
    sheet1.merge_cells("A5:B5")
    sheet1["A5"] = "Name of the Course:"
    sheet1["A5"].font = Font(name="Times New Roman", size=11, bold=True)
    sheet1["A5"].alignment = align_left

    sheet1.merge_cells("E5:H5")
    sheet1["E5"] = config.course_name or "Course"
    sheet1["E5"].font = Font(name="Times New Roman", size=11)
    sheet1["E5"].alignment = align_left

    sheet1.merge_cells("K5:M5")
    sheet1["K5"] = "Total Number of Students:"
    sheet1["K5"].font = Font(name="Times New Roman", size=11, bold=True)
    sheet1["K5"].alignment = align_left

    sheet1["N5"] = int(n_students)
    sheet1["N5"].font = Font(name="Times New Roman", size=11, bold=True)
    sheet1["N5"].alignment = align_left

    sheet1.merge_cells("A6:B6")
    sheet1["A6"] = "Course Code:"
    sheet1["A6"].font = Font(name="Times New Roman", size=11, bold=True)
    sheet1["A6"].alignment = align_left

    sheet1.merge_cells("E6:H6")
    sheet1["E6"] = config.course_code or ""
    sheet1["E6"].font = Font(name="Times New Roman", size=11)
    sheet1["E6"].alignment = align_left

    sheet1.merge_cells("K6:M6")
    sheet1["K6"] = "Academic Year: "
    sheet1["K6"].font = Font(name="Times New Roman", size=11, bold=True)
    sheet1["K6"].alignment = align_left

    sheet1.merge_cells("N6:O6")
    sheet1["N6"] = config.academic_year or ""
    sheet1["N6"].font = Font(name="Times New Roman", size=11)
    sheet1["N6"].alignment = align_left

    sheet1.merge_cells("A7:B7")
    sheet1["A7"] = "Year & Semester:"
    sheet1["A7"].font = Font(name="Times New Roman", size=11, bold=True)
    sheet1["A7"].alignment = align_left

    sheet1.merge_cells("E7:H7")
    sheet1["E7"] = config.year_semester or ""
    sheet1["E7"].font = Font(name="Times New Roman", size=11)
    sheet1["E7"].alignment = align_left

    sheet1.merge_cells("K7:M7")
    sheet1["K7"] = "Faculty Name:"
    sheet1["K7"].font = Font(name="Times New Roman", size=11, bold=True)
    sheet1["K7"].alignment = align_left

    sheet1.merge_cells("N7:O7")
    sheet1["N7"] = config.faculty_name or ""
    sheet1["N7"].font = Font(name="Times New Roman", size=11)
    sheet1["N7"].alignment = align_left

    # Formulas Reference Card aligned beside Course Details in Q5:AM7
    sheet1.merge_cells("Q5:S7")
    sheet1["Q5"] = "FORMULAS:"
    _style_range(sheet1, "Q5:S7", font=Font(name="Times New Roman", size=10, bold=True), alignment=align_center, fill=fill_formula_box, border=border_thin)

    sheet1.merge_cells("T5:AM5")
    sheet1["T5"] = f"Total Scaled Score (TS) = ROUND((MID_CO / MID_CO_Max) x {int_w} + (SEE_CO / SEE_CO_Max) x {ext_w}, 0)"
    _style_range(sheet1, "T5:AM5", font=Font(name="Times New Roman", size=9, bold=True, color="1D4ED8"), alignment=align_left, fill=fill_formula_box, border=border_thin)

    sheet1.merge_cells("T6:AM6")
    sheet1["T6"] = f"Attainment Level (AW): Level 3 >= {l3}%, Level 2 >= {l2}% & < {l3}%, Level 1 < {l2}%"
    _style_range(sheet1, "T6:AM6", font=Font(name="Times New Roman", size=9), alignment=align_left, fill=fill_formula_box, border=border_thin)

    sheet1.merge_cells("T7:AM7")
    sheet1["T7"] = f"Configured Weights: Internal = {int_w}% (Max {int_max}) | External = {ext_w}% (Max {ext_max}) | Direct {dir_w}% : Survey {ind_w}%"
    _style_range(sheet1, "T7:AM7", font=Font(name="Times New Roman", size=9), alignment=align_left, fill=fill_formula_box, border=border_thin)

    sheet1.row_dimensions[5].height = 16.0
    sheet1.row_dimensions[6].height = 16.0
    sheet1.row_dimensions[7].height = 16.0

    # 3. Header Rows 8-12 (EXACT institutional 57/58-col layout)
    cie_rng = _rng("J8:AG8")
    sheet1.merge_cells(cie_rng)
    sheet1[cie_rng.split(":")[0]] = "Continuous Internal Evaluation (CIE)"
    _style_range(sheet1, cie_rng, font=font_header_large, alignment=align_center, border=border_thin)

    see_rng = _rng("AH8:AM8")
    sheet1.merge_cells(see_rng)
    sheet1[see_rng.split(":")[0]] = "Semester End Examination (SEE)"
    _style_range(sheet1, see_rng, font=font_header_large, alignment=align_center, border=border_thin)

    for base_r_range, co_name in [
        ("AN8:AQ8", "CO1"), ("AR8:AU8", "CO2"), ("AV8:AY8", "CO3"), ("AZ8:BC8", "CO4"), ("BD8:BG8", "CO5")
    ]:
        r_range = _rng(base_r_range)
        sheet1.merge_cells(r_range)
        sheet1[r_range.split(":")[0]] = co_name
        _style_range(sheet1, r_range, font=font_header_large, alignment=align_center, border=border_thin)

    sheet1.row_dimensions[8].height = 15.75

    vert_headers = [
        ("A9:A12", "S. No"),
        ("B9:B12", "Hall Ticket.No"),
    ]
    if has_student_names:
        vert_headers.append(("C9:C12", "Student Name"))
    vert_headers.extend([
        ("E9:E12", "MID I"),
        ("F9:F12", "MID II"),
        ("G9:G12", "Average of Mids"),
        ("H9:H12", f"Mid marks scaled down to {int_w} marks"),
        ("I9:I12", "End Semester"),
        ("U9:U12", "TM"),
        ("AG9:AG12", "TM"),
        ("AM9:AM12", "TM"),
    ])
    for base_r_range, val in vert_headers:
        r_range = _rng(base_r_range)
        sheet1.merge_cells(r_range)
        sheet1[r_range.split(":")[0]].value = val
        _style_range(sheet1, r_range, font=font_header_co, alignment=align_center, border=border_thin)

    mid1_hdr_rng = _rng("J9:T9")
    sheet1.merge_cells(mid1_hdr_rng)
    sheet1[mid1_hdr_rng.split(":")[0]] = f"MID I Examination ({int_max} M)"
    _style_range(sheet1, mid1_hdr_rng, font=font_header_co, alignment=align_center, border=border_thin)

    mid2_hdr_rng = _rng("V9:AF9")
    sheet1.merge_cells(mid2_hdr_rng)
    sheet1[mid2_hdr_rng.split(":")[0]] = f"MID II Examination ({int_max} M)"
    _style_range(sheet1, mid2_hdr_rng, font=font_header_co, alignment=align_center, border=border_thin)

    partb_hdr_rng = _rng("AH9:AL10")
    sheet1.merge_cells(partb_hdr_rng)
    sheet1[partb_hdr_rng.split(":")[0]] = f"PART B ({ext_max} M)"
    _style_range(sheet1, partb_hdr_rng, font=font_header_co, alignment=align_center, border=border_thin)

    base_co_grids = [
        "AN", "AO", "AP", "AQ",
        "AR", "AS", "AT", "AU",
        "AV", "AW", "AX", "AY",
        "AZ", "BA", "BB", "BC",
        "BD", "BE", "BF", "BG",
    ]
    co_grid_labels = {}
    for idx, c in enumerate(base_co_grids):
        co_grid_labels[c] = ["MID", "SEE", "TS", "AW"][idx % 4]

    co_grids = [_col_let(c) for c in base_co_grids]
    aw_cols_actual = {_col_let(c) for c in ("AQ", "AU", "AY", "BC", "BG")}

    for base_col_let in base_co_grids:
        col_let = _col_let(base_col_let)
        r_range = f"{col_let}9:{col_let}12"
        sheet1.merge_cells(r_range)
        sheet1[f"{col_let}9"] = co_grid_labels[base_col_let]
        _style_range(sheet1, r_range, font=font_header_co, alignment=align_center, border=border_thin)

    sheet1.row_dimensions[9].height = 18.75

    # Row 10 Objective/Subjective/Assignment subheaders proportional to int_max
    obj_max = _fmt_num(sum(mid1_q_max[0:3]))
    subj_max = _fmt_num(sum(mid1_q_max[3:8]))
    ass_max = _fmt_num(sum(mid1_q_max[8:11]))
    obj2_max = _fmt_num(sum(mid2_q_max[0:3]))
    subj2_max = _fmt_num(sum(mid2_q_max[3:8]))
    ass2_max = _fmt_num(sum(mid2_q_max[8:11]))

    for base_r_range, val in [
        ("J10:L10", f"Objective ({obj_max} M)"),
        ("M10:Q10", f"Subjective ({subj_max} M)"),
        ("R10:T10", f"Assignment ({ass_max} M)"),
        ("V10:X10", f"Objective ({obj2_max} M)"),
        ("Y10:AC10", f"Subjective ({subj2_max} M)"),
        ("AD10:AF10", f"Assignment ({ass2_max} M)"),
    ]:
        r_range = _rng(base_r_range)
        sheet1.merge_cells(r_range)
        sheet1[r_range.split(":")[0]] = val
        _style_range(sheet1, r_range, font=font_header_co, alignment=align_center, border=border_thin)

    sheet1.row_dimensions[10].height = 24.0

    row11_vals = {
        "J": "Q1to 8", "K": "Q9 to 16", "L": "Q17 to 20", "M": "Q1", "N": "Q2", "O": "Q3", "P": "Q4", "Q": "Q5", "R": "1,2", "S": "3,4", "T": 5,
        "V": "Q1to 8", "W": "Q9 to 16", "X": "Q17 to 20", "Y": "Q1", "Z": "Q2", "AA": "Q3", "AB": "Q4", "AC": "Q5", "AD": 1, "AE": "2,3", "AF": "4,5",
        "AH": "Q1", "AI": "Q2", "AJ": "Q3", "AK": "Q4", "AL": "Q5",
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

    row12_vals = {
        "J": "CO1", "K": "CO2", "L": "CO3", "M": "CO1", "N": "CO1", "O": "CO2", "P": "CO2", "Q": "CO3", "R": "CO1", "S": "CO2", "T": "CO3",
        "V": "CO3", "W": "CO4", "X": "CO5", "Y": "CO3", "Z": "CO4", "AA": "CO4", "AB": "CO5", "AC": "CO5", "AD": "CO3", "AE": "CO4", "AF": "CO5",
        "AH": "CO1", "AI": "CO2", "AJ": "CO3", "AK": "CO4", "AL": "CO5",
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

    # 4. Row 13: Max Marks & Formulas
    e_let = _col_let("E")
    f_let = _col_let("F")
    g_let = _col_let("G")
    h_let = _col_let("H")
    i_let = _col_let("I")

    scale_expr_13 = f"={g_let}13*({int_w}/{int_max})" if (int_w > 0 and int_max > 0) else 0
    for coord, val_or_f in [
        (f"{e_let}13", int_max),
        (f"{f_let}13", int_max),
        (f"{g_let}13", f"=AVERAGE({e_let}13,{f_let}13)"),
        (f"{h_let}13", scale_expr_13),
        (f"{i_let}13", ext_max),
    ]:
        sheet1[coord] = val_or_f
        sheet1[coord].font = font_header_co
        sheet1[coord].alignment = align_center
        sheet1[coord].border = border_thin

    cache1[f"{g_let}13"] = int_max
    cache1[f"{h_let}13"] = int_w if int_max > 0 else 0

    for idx, val in enumerate(mid1_q_max):
        col_let = get_column_letter(_col_idx(10 + idx))
        cell = sheet1[f"{col_let}13"]
        cell.value = val
        cell.font = font_header_co
        cell.alignment = align_center
        cell.border = border_thin

    u_let = _col_let("U")
    j_t_terms = "+".join(f"{get_column_letter(_col_idx(10 + k))}13" for k in range(11))
    sheet1[f"{u_let}13"] = f"={j_t_terms}"
    sheet1[f"{u_let}13"].font = font_header_co
    sheet1[f"{u_let}13"].alignment = align_center
    sheet1[f"{u_let}13"].border = border_thin
    cache1[f"{u_let}13"] = int_max

    for idx, val in enumerate(mid2_q_max):
        col_let = get_column_letter(_col_idx(22 + idx))
        cell = sheet1[f"{col_let}13"]
        cell.value = val
        cell.font = font_header_co
        cell.alignment = align_center
        cell.border = border_thin

    v_let = _col_let("V")
    af_let = _col_let("AF")
    ag_let = _col_let("AG")
    sheet1[f"{ag_let}13"] = f"=SUM({v_let}13:{af_let}13)"
    sheet1[f"{ag_let}13"].font = font_header_co
    sheet1[f"{ag_let}13"].alignment = align_center
    sheet1[f"{ag_let}13"].border = border_thin
    cache1[f"{ag_let}13"] = int_max

    for idx, val in enumerate(see_q_max):
        col_let = get_column_letter(_col_idx(34 + idx))
        cell = sheet1[f"{col_let}13"]
        cell.value = val
        cell.font = font_header_co
        cell.alignment = align_center
        cell.border = border_thin

    ah_let = _col_let("AH")
    al_let = _col_let("AL")
    am_let = _col_let("AM")
    sheet1[f"{am_let}13"] = f"=SUM({ah_let}13:{al_let}13)"
    sheet1[f"{am_let}13"].font = font_header_co
    sheet1[f"{am_let}13"].alignment = align_center
    sheet1[f"{am_let}13"].border = border_thin
    cache1[f"{am_let}13"] = ext_max

    co_max_int = rules["co_max_internal"]
    row13_co_defs = [
        ("AN", "=J13+M13+N13+R13", "AO", "=AH13", "AP", 100, "AQ"),
        ("AR", "=K13+O13+P13+S13", "AS", "=AI13", "AT", 100, "AU"),
        ("AV", "=L13+Q13+T13+V13+Y13+AD13", "AW", "=AJ13", "AX", 100, "AY"),
        ("AZ", "=W13+Z13+AA13+AE13", "BA", "=AK13", "BB", 100, "BC"),
        ("BD", "=X13+AB13+AC13+AF13", "BE", "=AL13", "BF", 100, "BG"),
    ]
    for co_i, (bc_mid, f_mid, bc_see, f_see, bc_ts, v_ts, bc_aw) in enumerate(row13_co_defs):
        c_mid = _col_let(bc_mid)
        c_see = _col_let(bc_see)
        c_ts = _col_let(bc_ts)
        c_aw = _col_let(bc_aw)
        sheet1[f"{c_mid}13"] = _f(f_mid)
        sheet1[f"{c_see}13"] = _f(f_see)
        sheet1[f"{c_ts}13"] = v_ts
        sheet1[f"{c_aw}13"] = f"=IF(({c_ts}13>={l3}),3,IF(AND({c_ts}13<{l3},{c_ts}13>={l2}),2,IF({c_ts}13<{l2},1)))"
        for cl in (c_mid, c_see, c_ts, c_aw):
            sheet1[f"{cl}13"].font = font_header_co
            sheet1[f"{cl}13"].alignment = align_center
            sheet1[f"{cl}13"].border = border_thin
        cache1[f"{c_mid}13"] = _fmt_num(co_max_int[co_i])
        cache1[f"{c_see}13"] = _fmt_num(see_q_max[co_i])
        cache1[f"{c_aw}13"] = 3

    for c in range(1, max_table_col + 1):
        cell = sheet1.cell(row=13, column=c)
        if not cell.border or cell.border.top is None:
            cell.border = border_thin

    # 5. Student Data Rows (14 .. 13 + N) - precompiled styles & hoisted coordinates
    _compiled = compile_cell_styles(wb, {
        'stu': {'font': font_student_text, 'alignment': align_center, 'border': border_thin},
        'stu_left': {'font': font_student_text, 'alignment': align_left, 'border': border_thin},
        'id': {'font': font_student_id, 'alignment': align_center, 'border': border_thin},
        'math': {'font': font_math_text, 'alignment': align_center, 'border': border_thin},
        'math_dec': {'font': font_math_text, 'alignment': align_center, 'border': border_thin, 'number_format': '0.##'},
        'math_int': {'font': font_math_text, 'alignment': align_center, 'border': border_thin, 'number_format': '0'},
        'aw': {'font': font_bold_math_text, 'alignment': align_center, 'border': border_thin, 'number_format': '0'},
    })
    st_stu = _compiled['stu']
    st_stu_left = _compiled['stu_left']
    st_id = _compiled['id']
    st_math = _compiled['math']
    st_math_dec = _compiled['math_dec']
    st_math_int = _compiled['math_int']
    st_aw = _compiled['aw']

    c_mid1, c_mid2, c_avg, c_scaled, c_see_idx = (_col_idx(i) for i in (5, 6, 7, 8, 9))
    m1_cols = [_col_idx(10 + i) for i in range(11)]
    c_u = _col_idx(21)
    m2_cols = [_col_idx(22 + i) for i in range(11)]
    c_ag = _col_idx(33)
    see_cols = [_col_idx(34 + i) for i in range(5)]
    c_am = _col_idx(39)

    L = {x: _col_let(x) for x in (
        "E","F","G","H","I","J","K","L","M","N","O","P","Q","R","S","T","U","V","W","X","Y","Z",
        "AA","AB","AC","AD","AE","AF","AG","AH","AI","AJ","AK","AL","AM",
        "AN","AO","AP","AQ","AR","AS","AT","AU","AV","AW","AX","AY","AZ","BA","BB","BC","BD","BE","BF","BG"
    )}
    co_groups = []
    for co_i, (bc_mid, bc_see, bc_ts, bc_aw) in enumerate([
        ("AN", "AO", "AP", "AQ"), ("AR", "AS", "AT", "AU"), ("AV", "AW", "AX", "AY"),
        ("AZ", "BA", "BB", "BC"), ("BD", "BE", "BF", "BG"),
    ]):
        c_mid, c_see, c_ts, c_aw = L[bc_mid], L[bc_see], L[bc_ts], L[bc_aw]
        idx_mid = column_index_from_string(c_mid)
        co_groups.append((
            co_i, c_mid, c_see, c_ts, c_aw,
            idx_mid, idx_mid + 1, idx_mid + 2, idx_mid + 3,
            int_w > 0 and float(co_max_int[co_i]) > 0,
            ext_w > 0 and float(see_q_max[co_i]) > 0,
        ))

    def _put(row_n, col_n, val, st):
        cell = sheet1.cell(row=row_n, column=col_n, value=val)
        cell._style = st

    sheet1.sheet_format.defaultRowHeight = 15.6
    sheet1.sheet_format.customHeight = True
    co_ts_lists = [[] for _ in range(5)]
    co_aw_lists = [[] for _ in range(5)]

    for idx, s in enumerate(students):
        r = 14 + idx

        m1_q = s.get("mid1_q_wise") or distribute_to_cos(s.get("mid1", 0), rules["mid1_q_max"])
        m2_q = s.get("mid2_q_wise") or distribute_to_cos(s.get("mid2", 0), rules["mid2_q_max"])
        see_q = s.get("see_q_wise") or distribute_to_cos(s.get("see", 0), rules["co_max_external"])

        co_res = compute_student_co_from_questions(m1_q, m2_q, see_q, rules)

        _put(r, 1, s.get("sno", idx + 1), st_stu)
        _put(r, 2, s.get("hall_ticket", ""), st_id)

        if has_student_names:
            st_name = s.get("student_name", "")
            _put(r, 3, st_name if st_name else None, st_stu_left if st_name else st_stu)

        m1_flag = parse_absent_status(s.get("mid1_raw"))
        m2_flag = parse_absent_status(s.get("mid2_raw"))
        see_flag = parse_absent_status(s.get("see_raw"))
        m1_disp = m1_flag if m1_flag else s.get("mid1", 0)
        m2_disp = m2_flag if m2_flag else s.get("mid2", 0)
        see_disp = see_flag if see_flag else s.get("see", 0)

        _put(r, c_mid1, m1_disp, st_stu)
        _put(r, c_mid2, m2_disp, st_stu)
        avg_f = f"=SUM({L['E']}{r},{L['F']}{r})/2" if (m1_flag or m2_flag) else f"=AVERAGE({L['E']}{r},{L['F']}{r})"
        _put(r, c_avg, avg_f, st_math_dec)
        scaled_f = f"={L['G']}{r}*({int_w}/{int_max})" if (int_w > 0 and int_max > 0) else 0
        _put(r, c_scaled, scaled_f, st_math_dec)
        _put(r, c_see_idx, see_disp, st_stu)

        avg_mid = (float(s.get("mid1", 0)) + float(s.get("mid2", 0))) / 2.0
        cache1[f"{L['G']}{r}"] = round(avg_mid, 2)
        cache1[f"{L['H']}{r}"] = round(avg_mid * (int_w / float(int_max)), 2) if (int_w > 0 and int_max > 0) else 0

        for c_q, q_val in zip(m1_cols, m1_q):
            _put(r, c_q, q_val, st_math)
        _put(r, c_u, f"={L['J']}{r}+{L['K']}{r}+{L['L']}{r}+{L['M']}{r}+{L['N']}{r}+{L['O']}{r}+{L['P']}{r}+{L['Q']}{r}+{L['R']}{r}+{L['S']}{r}+{L['T']}{r}", st_math)
        cache1[f"{L['U']}{r}"] = _fmt_num(sum(m1_q))

        for c_q, q_val in zip(m2_cols, m2_q):
            _put(r, c_q, q_val, st_math)
        _put(r, c_ag, f"=SUM({L['V']}{r}:{L['AF']}{r})", st_math)
        cache1[f"{L['AG']}{r}"] = _fmt_num(sum(m2_q))

        for c_q, q_val in zip(see_cols, see_q):
            _put(r, c_q, q_val, st_math)
        _put(r, c_am, f"=SUM({L['AH']}{r}:{L['AL']}{r})", st_math)
        cache1[f"{L['AM']}{r}"] = _fmt_num(sum(see_q))

        mid_see_exprs = [
            (f"={L['J']}{r}+{L['M']}{r}+{L['N']}{r}+{L['R']}{r}", f"={L['AH']}{r}"),
            (f"={L['K']}{r}+{L['O']}{r}+{L['P']}{r}+{L['S']}{r}", f"={L['AI']}{r}"),
            (f"={L['L']}{r}+{L['Q']}{r}+{L['T']}{r}+{L['V']}{r}+{L['Y']}{r}+{L['AD']}{r}", f"={L['AJ']}{r}"),
            (f"={L['W']}{r}+{L['Z']}{r}+{L['AA']}{r}+{L['AE']}{r}", f"={L['AK']}{r}"),
            (f"={L['X']}{r}+{L['AB']}{r}+{L['AC']}{r}+{L['AF']}{r}", f"={L['AL']}{r}"),
        ]

        for co_i, c_mid, c_see, c_ts, c_aw, im, ise, its, iaw, has_int_t, has_ext_t in co_groups:
            f_mid_s, f_see_s = mid_see_exprs[co_i]
            _put(r, im, f_mid_s, st_math_int)
            _put(r, ise, f_see_s, st_math_int)

            ts_terms = []
            if has_int_t:
                ts_terms.append(f"({c_mid}{r}/{c_mid}$13)*{int_w}")
            if has_ext_t:
                ts_terms.append(f"({c_see}{r}/{c_see}$13)*{ext_w}")
            ts_expr = "+".join(ts_terms) if ts_terms else "0"
            _put(r, its, f"=ROUND({ts_expr},0)", st_math_int)
            _put(r, iaw, f"=IF(({c_ts}{r}>={l3}),3,IF(AND({c_ts}{r}<{l3},{c_ts}{r}>={l2}),2,IF({c_ts}{r}<{l2},1)))", st_aw)

            cache1[f"{c_mid}{r}"] = co_res["co_mids"][co_i]
            cache1[f"{c_see}{r}"] = co_res["co_sees"][co_i]
            cache1[f"{c_ts}{r}"] = co_res["ts"][co_i]
            cache1[f"{c_aw}{r}"] = co_res["aw"][co_i]

            co_ts_lists[co_i].append(co_res["ts"][co_i])
            co_aw_lists[co_i].append(co_res["aw"][co_i])

    # 6. Bottom Summary Rows (Course Average, CO Labels, Course End Survey, Overall CO Attainment)
    avg_lbl_end = _col_let("AM")
    sheet1.merge_cells(f"A{summary_row}:{avg_lbl_end}{summary_row}")
    sheet1[f"A{summary_row}"] = "Direct CO Attainment Average (Score / Level)"
    _style_range(sheet1, f"A{summary_row}:{avg_lbl_end}{summary_row}", font=Font(name="Calibri", size=11, bold=True), alignment=align_left, border=border_thin)

    base_summary_pairs = [("AP", "AQ"), ("AT", "AU"), ("AX", "AY"), ("BB", "BC"), ("BF", "BG")]
    for co_i, (bc_ts, bc_aw) in enumerate(base_summary_pairs):
        ts_let = _col_let(bc_ts)
        aw_let = _col_let(bc_aw)
        for col_let, lst in [(ts_let, co_ts_lists[co_i]), (aw_let, co_aw_lists[co_i])]:
            cell = sheet1[f"{col_let}{summary_row}"]
            cell.value = f"=SUM({col_let}14:{col_let}{last_row})/N5"
            cell.font = Font(name="Calibri", size=11, bold=True)
            cell.alignment = align_center
            cell.border = border_thin
            cell.number_format = "0.00"
            cache1[f"{col_let}{summary_row}"] = round(sum(lst) / n_students, 2) if n_students > 0 else 0.0

    for c in range(1, max_table_col + 1):
        cell = sheet1.cell(row=summary_row, column=c)
        if not cell.border or cell.border.top is None:
            cell.border = border_thin

    # CO Labels Row (summary_row + 2)
    for co_i, (bc_ts, bc_aw) in enumerate(base_summary_pairs):
        c1, c2 = _col_let(bc_ts), _col_let(bc_aw)
        sheet1.merge_cells(f"{c1}{summary_row + 2}:{c2}{summary_row + 2}")
        sheet1[f"{c1}{summary_row + 2}"] = f"CO{co_i + 1}"
        _style_range(sheet1, f"{c1}{summary_row + 2}:{c2}{summary_row + 2}", font=font_red_text, alignment=align_center, border=border_thin)

    # Course End Survey Row (summary_row + 4) & Overall Direct+Indirect Row (summary_row + 6)
    survey_row = summary_row + 4
    overall_row = summary_row + 6

    sheet1.merge_cells(f"A{survey_row}:{avg_lbl_end}{survey_row}")
    sheet1[f"A{survey_row}"] = "Course End Survey (Indirect Attainment)"
    _style_range(sheet1, f"A{survey_row}:{avg_lbl_end}{survey_row}", font=Font(name="Calibri", size=11, bold=True), alignment=align_left, border=border_thin)

    sheet1.merge_cells(f"A{overall_row}:{avg_lbl_end}{overall_row}")
    sheet1[f"A{overall_row}"] = f"Overall CO Attainment ({dir_w}% Direct + {ind_w}% Indirect)"
    _style_range(sheet1, f"A{overall_row}:{avg_lbl_end}{overall_row}", font=Font(name="Calibri", size=11, bold=True), alignment=align_left, border=border_thin)

    survey_fields = [config.survey_co1, config.survey_co2, config.survey_co3, config.survey_co4, config.survey_co5]
    for co_i, ((_, bc_aw), sv_raw) in enumerate(zip(base_summary_pairs, survey_fields)):
        aw_let = _col_let(bc_aw)
        sv_clean = str(sv_raw or "").strip().lstrip("=").strip()
        try:
            sv_num = round(safe_eval_math(sv_clean), 2) if sv_clean else 2.8
        except Exception:
            sv_num = 2.8

        sv_cell = sheet1[f"{aw_let}{survey_row}"]
        sv_cell.value = f"={sv_clean}" if sv_clean else sv_num
        sv_cell.font = Font(name="Calibri", size=11)
        sv_cell.alignment = align_center
        sv_cell.border = border_thin
        sv_cell.number_format = "0.00"
        cache1[f"{aw_let}{survey_row}"] = sv_num

        ov_cell = sheet1[f"{aw_let}{overall_row}"]
        ov_cell.value = f"=({dir_w}/100)*{aw_let}{summary_row}+({ind_w}/100)*{aw_let}{survey_row}"
        ov_cell.font = Font(name="Calibri", size=11, bold=True)
        ov_cell.alignment = align_center
        ov_cell.border = border_thin
        ov_cell.number_format = "0.00"

        dir_avg = cache1.get(f"{aw_let}{summary_row}", 0.0)
        cache1[f"{aw_let}{overall_row}"] = round((dir_w / 100.0) * dir_avg + (ind_w / 100.0) * sv_num, 2)

    # Column Widths matching mode_70_30 template
    base_col_widths = {
        "A": 5.6, "B": 13.6, "C": 20.0, "E": 8.0, "F": 10.0, "G": 9.5, "H": 12.0, "I": 10.0,
        "J": 8.1, "K": 8.4, "L": 10.7, "M": 4.8, "N": 5.4, "O": 5.0, "P": 4.8, "Q": 6.1, "R": 5.7, "S": 6.5, "T": 5.0,
        "U": 6.5, "V": 6.7, "W": 8.6, "X": 9.7, "Y": 4.8, "Z": 4.8, "AA": 5.3, "AB": 5.0, "AC": 4.8, "AD": 7.0, "AE": 6.9, "AF": 6.4,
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
    # SHEET 2: ATTAINMENT OF CO (Matching mode_70_30)
    # ----------------------------------------------------
    sheet2 = wb.create_sheet(title="Attainment of CO")
    sheet2.views.sheetView[0].showGridLines = True
    sheet2._formula_values = {}
    cache2 = sheet2._formula_values
    cache2["D4"] = config.academic_year or ""
    cache2["D5"] = config.course_code or ""
    cache2["D6"] = n_students
    cache2["D7"] = config.course_name or ""

    sheet2.merge_cells("A1:R1")
    sheet2["A1"] = college_name
    _style_range(sheet2, "A1:R1", font=Font(name="Times New Roman", size=12, bold=True), alignment=align_center)
    sheet2.row_dimensions[1].height = 20.0

    sheet2.merge_cells("A2:R2")
    sheet2["A2"] = department
    _style_range(sheet2, "A2:R2", font=Font(name="Times New Roman", size=11, bold=True), alignment=align_center)
    sheet2.row_dimensions[2].height = 20.0

    sheet2.merge_cells("A3:R3")
    sheet2["A3"] = f"Level of Attainment of Course Outcome ({int_w}-{ext_w} Custom Model)"
    _style_range(sheet2, "A3:R3", font=Font(name="Times New Roman", size=11, bold=True), alignment=align_center)
    sheet2.row_dimensions[3].height = 20.0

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

    # CO Distribution Table Header rows 8-10
    sheet2.merge_cells("B8:B10")
    sheet2["B8"] = "Course Outcomes"
    _style_range(sheet2, "B8:B10", font=Font(name="Cambria", size=11, bold=True), alignment=align_center, border=border_thin)

    sheet2.merge_cells("C8:N8")
    sheet2["C8"] = f"Attainment Level of COs (L3>={l3}%, L2>={l2}%, L1<{l2}%)"
    _style_range(sheet2, "C8:N8", font=Font(name="Cambria", size=11, bold=True), alignment=align_center, border=border_thin)

    for rng, txt in [("C9:F9", "Level 1"), ("G9:J9", "Level 2"), ("K9:N9", "Level 3")]:
        sheet2.merge_cells(rng)
        sheet2[rng.split(":")[0]] = txt
        _style_range(sheet2, rng, font=Font(name="Cambria", size=11, bold=True), alignment=align_center, border=border_thin)

    for rng, txt in [
        ("C10:D10", "Count"), ("E10:F10", "%"),
        ("G10:H10", "Count"), ("I10:J10", "%"),
        ("K10:L10", "Count"), ("M10:N10", "%"),
    ]:
        sheet2.merge_cells(rng)
        sheet2[rng.split(":")[0]] = txt
        _style_range(sheet2, rng, font=Font(name="Cambria", size=11, bold=True), alignment=align_center, border=border_thin)

    attainment_col_letters = [_col_let(c) for c in ["AQ", "AU", "AY", "BC", "BG"]]
    for co_idx in range(1, 6):
        r = 10 + co_idx
        sheet2.cell(row=r, column=2, value=f"CO{co_idx}").font = Font(name="Cambria", size=11, bold=True)
        sheet2.cell(row=r, column=2).alignment = align_center
        sheet2.cell(row=r, column=2).border = border_thin

        c_let = attainment_col_letters[co_idx - 1]
        sheet2.merge_cells(f"C{r}:D{r}")
        sheet2.merge_cells(f"E{r}:F{r}")
        sheet2.merge_cells(f"G{r}:H{r}")
        sheet2.merge_cells(f"I{r}:J{r}")
        sheet2.merge_cells(f"K{r}:L{r}")
        sheet2.merge_cells(f"M{r}:N{r}")

        sheet2[f"C{r}"] = f"=COUNTIF('1'!{c_let}14:{c_let}{last_row},1)"
        sheet2[f"G{r}"] = f"=COUNTIF('1'!{c_let}14:{c_let}{last_row},2)"
        sheet2[f"K{r}"] = f"=COUNTIF('1'!{c_let}14:{c_let}{last_row},3)"

        sheet2[f"E{r}"] = f"=(C{r}/D6)*100"
        sheet2[f"I{r}"] = f"=(G{r}/D6)*100"
        sheet2[f"M{r}"] = f"=(K{r}/D6)*100"
        sheet2[f"E{r}"].number_format = "0.0"
        sheet2[f"I{r}"].number_format = "0.0"
        sheet2[f"M{r}"].number_format = "0.0"

        levels = co_aw_lists[co_idx - 1]
        c1, c2, c3 = levels.count(1), levels.count(2), levels.count(3)
        p1 = (c1 / n_students) * 100.0 if n_students > 0 else 0.0
        p2 = (c2 / n_students) * 100.0 if n_students > 0 else 0.0
        p3 = (c3 / n_students) * 100.0 if n_students > 0 else 0.0

        cache2[f"C{r}"] = cache2[f"D{r}"] = c1
        cache2[f"E{r}"] = cache2[f"F{r}"] = p1
        cache2[f"G{r}"] = cache2[f"H{r}"] = c2
        cache2[f"I{r}"] = cache2[f"J{r}"] = p2
        cache2[f"K{r}"] = cache2[f"L{r}"] = c3
        cache2[f"M{r}"] = cache2[f"N{r}"] = p3

        _style_range(sheet2, f"C{r}:N{r}", font=Font(name="Cambria", size=11), alignment=align_center, border=border_thin)

    # Embedded Clustered Column Chart at B17
    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.grouping = "clustered"
    chart.overlap = 0
    chart.add_data(Reference(sheet2, min_col=5, min_row=11, max_row=15), titles_from_data=False)
    chart.add_data(Reference(sheet2, min_col=9, min_row=11, max_row=15), titles_from_data=False)
    chart.add_data(Reference(sheet2, min_col=13, min_row=11, max_row=15), titles_from_data=False)
    chart.set_categories(Reference(sheet2, min_col=2, min_row=11, max_row=15))
    chart.series[0].title = SeriesLabel(v="Level 1")
    chart.series[1].title = SeriesLabel(v="Level 2")
    chart.series[2].title = SeriesLabel(v="Level 3")
    chart.series[0].graphicalProperties.solidFill = "4F81BD"
    chart.series[1].graphicalProperties.solidFill = "C0504D"
    chart.series[2].graphicalProperties.solidFill = "9BBB59"
    chart.x_axis.tickLblPos = "nextTo"
    chart.x_axis.delete = False
    chart.x_axis.title = None
    chart.y_axis.tickLblPos = "nextTo"
    chart.y_axis.delete = False
    chart.y_axis.number_format = "0.0"
    chart.y_axis.scaling.min = 0
    chart.y_axis.title = None
    chart.legend.position = "r"
    chart.legend.overlay = False
    chart.width = 21
    chart.height = 7.5
    sheet2.add_chart(chart, "B17")

    # PO Mapping Matrix (Rows 36-43)
    sheet2.merge_cells("A36:A37")
    sheet2["A36"] = "Name of the course"
    _style_range(sheet2, "A36:A37", font=Font(name="Times New Roman", size=11, bold=True), alignment=align_center, border=border_thin)

    sheet2.merge_cells("B36:B37")
    sheet2["B36"] = "CO'S"
    _style_range(sheet2, "B36:B37", font=Font(name="Times New Roman", size=11, bold=True), alignment=align_center, border=border_thin)

    sheet2.merge_cells("C36:C37")
    sheet2["C36"] = "Attained values"
    _style_range(sheet2, "C36:C37", font=Font(name="Times New Roman", size=11, bold=True), alignment=align_center, border=border_thin)

    sheet2.merge_cells("D36:R36")
    sheet2["D36"] = "Contribution to Program Outcomes"
    _style_range(sheet2, "D36:R36", font=Font(name="Times New Roman", size=11, bold=True), alignment=align_center, border=border_thin)

    po_labels = [
        "PO-1", "PO-2", "PO-3", "PO-4", "PO-5", "PO-6",
        "PO-7", "PO-8", "PO-9", "PO-10", "PO-11", "PO-12",
        "PSO-1", "PSO-2", "PSO-3",
    ]
    for col_idx, label in enumerate(po_labels):
        col_let = get_column_letter(4 + col_idx)
        cell = sheet2[f"{col_let}37"]
        cell.value = label
        cell.font = Font(name="Times New Roman", size=9, bold=True)
        cell.alignment = align_center
        cell.border = border_thin

    sheet2.merge_cells("A38:A42")
    sheet2["A38"] = "=D7"
    _style_range(sheet2, "A38:A42", font=Font(name="Times New Roman", size=11), alignment=align_center, border=border_thin)
    cache2["A38"] = config.course_name or ""

    def _norm_po_key(k):
        return str(k).upper().replace("-", "").replace(" ", "").replace("_", "")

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
        c_att.number_format = "0.00"
        avg_co = sum(co_aw_lists[co_idx - 1]) / n_students if n_students > 0 else 0.0
        cache2[f"C{r}"] = avg_co

        row_map = mapping.get(f"CO{co_idx}", {})
        norm_row_map = {_norm_po_key(k): v for k, v in row_map.items()}
        for col_idx, label in enumerate(po_labels):
            col_let = get_column_letter(4 + col_idx)
            val = norm_row_map.get(_norm_po_key(label))
            cell = sheet2[f"{col_let}{r}"]
            if val is not None and str(val).strip() != "" and str(val).lower() != "none":
                try:
                    w_num = float(val)
                    cell.value = int(w_num) if w_num.is_integer() else w_num
                except (ValueError, TypeError):
                    cell.value = None
            else:
                cell.value = None
            cell.font = Font(name="Times New Roman", size=10)
            cell.alignment = align_center
            cell.border = border_medium

    sheet2.merge_cells("A43:C43")
    sheet2["A43"] = "Attainment Values"
    _style_range(sheet2, "A43:C43", font=Font(name="Times New Roman", size=11, bold=True), alignment=align_center, border=border_thin)

    for col_idx, label in enumerate(po_labels):
        col_let = get_column_letter(4 + col_idx)
        cell = sheet2[f"{col_let}43"]
        cell.value = f"=IF(SUM({col_let}38:{col_let}42)=0,0,(SUM(C38*{col_let}38)+(C39*{col_let}39)+(C40*{col_let}40)+(C41*{col_let}41)+(C42*{col_let}42))/SUM({col_let}38:{col_let}42))"
        cell.font = Font(name="Times New Roman", size=11, bold=True)
        cell.alignment = align_center
        cell.border = border_thin
        cell.number_format = "0.00"

        numerator = 0.0
        denominator = 0.0
        for co_idx in range(1, 6):
            row_map = mapping.get(f"CO{co_idx}", {})
            norm_row_map = {_norm_po_key(k): v for k, v in row_map.items()}
            w = norm_row_map.get(_norm_po_key(label))
            if w is not None and str(w).strip() != "" and str(w).lower() != "none":
                try:
                    w_val = float(w)
                    avg_co = sum(co_aw_lists[co_idx - 1]) / n_students if n_students > 0 else 0.0
                    numerator += avg_co * w_val
                    denominator += w_val
                except (ValueError, TypeError):
                    pass
        cache2[f"{col_let}43"] = (numerator / denominator) if denominator > 0 else 0.0

    for c in range(1, 19):
        cell = sheet2.cell(row=43, column=c)
        if not cell.border or cell.border.top is None:
            cell.border = border_thin

    for col in range(1, 19):
        letter = get_column_letter(col)
        if letter == "A":
            sheet2.column_dimensions[letter].width = 25
        elif letter == "B":
            sheet2.column_dimensions[letter].width = 15
        elif letter == "C":
            sheet2.column_dimensions[letter].width = 12
        else:
            sheet2.column_dimensions[letter].width = 9

    wb.save(output_path)
    wb.close()
    return output_path
