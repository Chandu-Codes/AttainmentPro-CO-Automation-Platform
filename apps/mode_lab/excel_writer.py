import re
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.chart import BarChart, Reference, Series
from openpyxl.utils import column_index_from_string, get_column_letter
import apps.core.excel_utils
from apps.mode_lab.calc_engine import excel_round, safe_eval_survey

def get_thin_border():
    thin = Side(border_style="thin", color="000000")
    return Border(left=thin, right=thin, top=thin, bottom=thin)

def get_medium_bottom_border():
    thin = Side(border_style="thin", color="000000")
    medium = Side(border_style="medium", color="000000")
    return Border(left=thin, right=thin, top=thin, bottom=medium)

def get_medium_border_row():
    # Medium border top/bottom for summary cells
    thin = Side(border_style="thin", color="000000")
    medium = Side(border_style="medium", color="000000")
    return Border(left=thin, right=thin, top=medium, bottom=medium)

def write_output_excel(students, config, output_path):
    wb = openpyxl.Workbook()

    has_student_names = any(bool(str(s.get('name') or '').strip()) for s in students)
    max_table_col = 19 if has_student_names else 18

    def _col_idx(base_idx):
        if has_student_names or base_idx < 4:
            return base_idx
        return base_idx - 1

    def _col_let(base_letter):
        if has_student_names:
            return base_letter
        return get_column_letter(_col_idx(column_index_from_string(base_letter)))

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
        return ':'.join(_shift_coord(p) for p in base_rng.split(':'))

    def _f(formula_str):
        if has_student_names:
            return formula_str
        return re.sub(r'(?<!\$)\b([A-Z]{1,2})(\d+)\b', lambda m: f"{_col_let(m.group(1))}{m.group(2)}", formula_str)

    # ----------------------------------------------------
    # SHEET 1: Student Marks and CO Attainment Details
    # ----------------------------------------------------
    ws1 = wb.active
    ws1.title = "1"
    
    # Set Grid lines to True
    ws1.views.sheetView[0].showGridLines = True
    ws1._formula_values = {}
    cache1 = ws1._formula_values
    
    # 1. Page Merges & Banners
    college_name = config.college_name or "MALLA REDDY ENGINEERING COLLEGE  (Autonomous)"
    dept_name = config.department or "B.Tech. - EEE"
    ws1.merge_cells(_rng("A1:S1"))
    ws1.merge_cells(_rng("A2:S2"))
    ws1["A1"] = college_name
    ws1["A2"] = dept_name
    
    ws1["A1"].font = Font(name="Times New Roman", size=12, bold=True)
    ws1["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws1["A2"].font = Font(name="Times New Roman", size=12, bold=True)
    ws1["A2"].alignment = Alignment(horizontal="center", vertical="center")
    
    # 2. Metadata Rows 3 to 6
    c_val_rng_3 = "C3" if has_student_names else "C3:E3"
    c_val_rng_4 = "C4" if has_student_names else "C4:E4"
    c_val_rng_5 = "C5" if has_student_names else "C5:E5"
    c_val_rng_6 = "C6" if has_student_names else "C6:E6"
    metadata = [
        ("A3:B3", "Year Admitted :", c_val_rng_3, config.year_admitted, _rng("N3:O3"), "Faculty Name :", _rng("P3:Q3"), config.faculty_name),
        ("A4:B4", "Course Code :", c_val_rng_4, config.course_code, _shift_coord("O4"), "Class : ", _rng("P4:R4"), config.class_name),
        ("A5:B5", "Course Name :", c_val_rng_5, config.course_name, _shift_coord("O5"), "Strength: ", _rng("P5:Q5"), float(len(students))),
        ("A6:B6", "Academic Year :", c_val_rng_6, config.academic_year, _rng("N6:O6"), "Regulations :", _rng("P6:Q6"), config.regulation),
    ]
    
    for m1_range, m1_val, c1_coord, c1_val, m2_range, m2_val, c2_range, c2_val in metadata:
        ws1.merge_cells(m1_range)
        ws1[m1_range.split(":")[0]] = m1_val
        if ":" in c1_coord:
            ws1.merge_cells(c1_coord)
        ws1[c1_coord.split(":")[0]] = c1_val

        if ":" in m2_range:
            ws1.merge_cells(m2_range)
        ws1[m2_range.split(":")[0]] = m2_val
        if ":" in c2_range:
            ws1.merge_cells(c2_range)
        ws1[c2_range.split(":")[0]] = c2_val
            
    # Apply Font & Alignment to metadata
    right_lbl_cols = {1, _col_idx(14), _col_idx(15)}
    for r in range(3, 7):
        for c in range(1, max_table_col + 1):
            cell = ws1.cell(row=r, column=c)
            cell.font = Font(name="Times New Roman", size=11, bold=False)
            if c in right_lbl_cols:
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")
                
    # Empty merged row 7 bottom line separator
    ws1.merge_cells(_rng("A7:N7"))
    thin_bottom = Border(bottom=Side(style="thin", color="000000"))
    for c in range(1, max_table_col + 1):
        ws1.cell(row=7, column=c).border = thin_bottom
        
    # 3. Table Headers Row 8
    headers = ["Sl. No.", "Reg. No."]
    if has_student_names:
        headers.append("Name")
    headers.extend([
        "Int (40)", "Viva  (10)",
        "Dat to Day  (10)", "Int (10)", "Lab Project  (10)", "End sem Exam     (60)",
        "CO 1", "AW", "CO 2", "AW", "CO 3", "AW", "CO 4", "AW", "CO 5", "AW"
    ])
    
    for idx, h in enumerate(headers):
        cell = ws1.cell(row=8, column=idx+1)
        cell.value = h
        cell.font = Font(name="Times New Roman", size=10, bold=False)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = get_thin_border()
        
    # 4. Populate Student Data starting from Row 9
    N = len(students)
    student_tot_marks = []
    student_levels = []
    for idx, s in enumerate(students):
        r = 9 + idx
        ws1.cell(row=r, column=1, value=float(idx+1)) # Sl. No.
        ws1.cell(row=r, column=2, value=s['reg_no'])
        if has_student_names:
            ws1.cell(row=r, column=3, value=s.get('name', ''))
        ws1.cell(row=r, column=_col_idx(4), value=s['int_40'])
        ws1.cell(row=r, column=_col_idx(5), value=_f(f"=ROUND(D{r}/4,0)"))
        ws1.cell(row=r, column=_col_idx(6), value=_f(f"=ROUND(D{r}/4,0)"))
        ws1.cell(row=r, column=_col_idx(7), value=_f(f"=ROUND(D{r}/4,0)"))
        ws1.cell(row=r, column=_col_idx(8), value=_f(f"=ROUND(D{r}/4,0)"))
        ws1.cell(row=r, column=_col_idx(9), value=s['end_sem_60'])
        
        # Inject dynamic Excel Formulas for CO Marks and Attainment Levels (AW)
        ws1.cell(row=r, column=_col_idx(10), value=_f(f"=ROUND((E{r}+F{r}+G{r}+H{r}+I{r}),0)"))
        ws1.cell(row=r, column=_col_idx(11), value=_f(f"=IF((J{r}>=80),3,IF(AND(J{r}<80,J{r}>=60),2,IF(J{r}<60,1)))"))
        
        ws1.cell(row=r, column=_col_idx(12), value=_f(f"=ROUND((E{r}+F{r}+G{r}+H{r}+I{r}),0)"))
        ws1.cell(row=r, column=_col_idx(13), value=_f(f"=IF((L{r}>=80),3,IF(AND(L{r}<80,L{r}>=60),2,IF(L{r}<60,1)))"))
        
        ws1.cell(row=r, column=_col_idx(14), value=_f(f"=ROUND((E{r}+F{r}+G{r}+H{r}+I{r}),0)"))
        ws1.cell(row=r, column=_col_idx(15), value=_f(f"=IF((N{r}>=80),3,IF(AND(N{r}<80,N{r}>=60),2,IF(N{r}<60,1)))"))
        
        ws1.cell(row=r, column=_col_idx(16), value=_f(f"=ROUND((E{r}+F{r}+G{r}+H{r}+I{r}),0)"))
        ws1.cell(row=r, column=_col_idx(17), value=_f(f"=IF((P{r}>=80),3,IF(AND(P{r}<80,P{r}>=60),2,IF(P{r}<60,1)))"))
        
        ws1.cell(row=r, column=_col_idx(18), value=_f(f"=ROUND((E{r}+F{r}+G{r}+H{r}+I{r}),0)"))
        ws1.cell(row=r, column=_col_idx(19), value=_f(f"=IF((R{r}>=80),3,IF(AND(R{r}<80,R{r}>=60),2,IF(R{r}<60,1)))"))

        # Formula caching for Protected View (Excel half-away-from-zero ROUND parity)
        div4 = excel_round(s['int_40'] / 4.0)
        for base_c in ("E", "F", "G", "H"):
            cache1[_shift_coord(f"{base_c}{r}")] = div4

        tot_mark = excel_round(div4 * 4 + s['end_sem_60'])
        lvl = 3 if tot_mark >= 80 else (2 if tot_mark >= 60 else 1)
        student_tot_marks.append(tot_mark)
        student_levels.append(lvl)

        for mark_c, lvl_c in [("J", "K"), ("L", "M"), ("N", "O"), ("P", "Q"), ("R", "S")]:
            cache1[_shift_coord(f"{mark_c}{r}")] = tot_mark
            cache1[_shift_coord(f"{lvl_c}{r}")] = lvl
        
        # Stylize student rows
        for c in range(1, max_table_col + 1):
            cell = ws1.cell(row=r, column=c)
            cell.font = Font(name="Times New Roman", size=10)
            cell.border = get_thin_border()
            if has_student_names and c == 3:
                cell.alignment = Alignment(horizontal="left", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="center", vertical="center")
                
    # 5. Summary Averages & Attainments
    r_direct = 11 + N # Row 77 for 66 students
    strength_ref = _shift_coord("P5")
    
    # Direct Attainments calculations in row 11 + N
    for base_col_idx, base_col_letter in [(10, "J"), (11, "K"), (12, "L"), (13, "M"), (14, "N"), (15, "O"), (16, "P"), (17, "Q"), (18, "R"), (19, "S")]:
        col_idx = _col_idx(base_col_idx)
        col_letter = _col_let(base_col_letter)
        cell = ws1.cell(row=r_direct, column=col_idx)
        cell.value = f"=SUM({col_letter}9:{col_letter}{8+N})/{strength_ref}"
        cell.font = Font(name="Times New Roman", size=10, bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.number_format = '0.00'
        cell.border = get_thin_border()

    avg_marks = round(sum(student_tot_marks) / N, 2) if N > 0 else 0.0
    avg_levels = round(sum(student_levels) / N, 2) if N > 0 else 0.0
    for base_col_let in ["J", "L", "N", "P", "R"]:
        cache1[_shift_coord(f"{base_col_let}{r_direct}")] = avg_marks
    for base_col_let in ["K", "M", "O", "Q", "S"]:
        cache1[_shift_coord(f"{base_col_let}{r_direct}")] = avg_levels
        
    r_survey = 15 + N # Row 81 for 66 students
    
    # Write Course End Survey title
    ws1.merge_cells(start_row=r_survey, start_column=_col_idx(5), end_row=r_survey, end_column=_col_idx(8))
    survey_lbl = ws1.cell(row=r_survey, column=_col_idx(5))
    survey_lbl.value = "Course End Survey"
    survey_lbl.font = Font(name="Times New Roman", size=10, bold=True)
    survey_lbl.alignment = Alignment(horizontal="center", vertical="center")
    
    # Write survey formulas from DB configuration to shifted columns K, M, O, Q, S
    def _clean_survey_formula(expr):
        cleaned = str(expr or '0').strip().lstrip('=').strip()
        return f"={cleaned or '0'}"

    survey_data = config.survey_inputs or {}
    aw_base_indices = [11, 13, 15, 17, 19]
    aw_base_letters = ["K", "M", "O", "Q", "S"]
    for idx_co, (b_col, b_let) in enumerate(zip(aw_base_indices, aw_base_letters), start=1):
        expr = survey_data.get(f"CO{idx_co}", getattr(config, f"survey_co{idx_co}", "0"))
        cell = ws1.cell(row=r_survey, column=_col_idx(b_col), value=_clean_survey_formula(expr))
        cell.font = Font(name="Times New Roman", size=10, bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.number_format = '0.00'
        cache1[_shift_coord(f"{b_let}{r_survey}")] = safe_eval_survey(expr)

    s_vals = [cache1[_shift_coord(f"{b_let}{r_survey}")] for b_let in aw_base_letters]
        
    r_attain = 17 + N # Row 83 for 66 students
    
    # Combined Attainment (80% Direct + 20% Indirect)
    ws1.merge_cells(start_row=r_attain, start_column=_col_idx(3), end_row=r_attain, end_column=_col_idx(8))
    attain_lbl = ws1.cell(row=r_attain, column=_col_idx(3))
    attain_lbl.value = "CO ATTAINMENT (80% DIRECT AND 20% INDIRECT)"
    attain_lbl.font = Font(name="Times New Roman", size=10, bold=True)
    attain_lbl.alignment = Alignment(horizontal="center", vertical="center")
    
    # Formulas for final combined scores: e.g. =0.8*K77+0.2*K81
    final_cos = []
    for b_col, b_let, s_val in zip(aw_base_indices, aw_base_letters, s_vals):
        s_let = _col_let(b_let)
        cell = ws1.cell(row=r_attain, column=_col_idx(b_col), value=f"=0.8*{s_let}{r_direct}+0.2*{s_let}{r_survey}")
        cell.font = Font(name="Times New Roman", size=10, bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.number_format = '0.00'
        final_v = 0.8 * avg_levels + 0.2 * s_val
        final_cos.append(final_v)
        cache1[f"{s_let}{r_attain}"] = round(final_v, 2)
        
    # Signature block at 20 + N (Row 86)
    r_sigs = 20 + N
    ws1.cell(row=r_sigs, column=_col_idx(3) if has_student_names else 2, value="Coordinator").font = Font(name="Times New Roman", size=11, bold=True)
    ws1.cell(row=r_sigs, column=_col_idx(18), value="HOD").font = Font(name="Times New Roman", size=11, bold=True)
    
    # Set column widths for Sheet 1
    widths = {
        'A': 8, 'B': 15, 'C': 35, 'D': 10, 'E': 10, 'F': 12, 'G': 10, 'H': 12, 'I': 15,
        'J': 10, 'K': 8, 'L': 10, 'M': 8, 'N': 10, 'O': 8, 'P': 10, 'Q': 8, 'R': 10, 'S': 8
    }
    for base_col_let, w in widths.items():
        if not has_student_names and base_col_let == 'C':
            continue
        actual_let = _col_let(base_col_let)
        actual_w = 12 if (not has_student_names and base_col_let == 'D') else w
        ws1.column_dimensions[actual_let].width = actual_w

    # ----------------------------------------------------
    # SHEET 2: Assessment Table & Graph
    # ----------------------------------------------------
    ws2 = wb.create_sheet(title="Assessment Table & Graph")
    ws2.views.sheetView[0].showGridLines = True
    ws2._formula_values = {}
    cache2 = ws2._formula_values
    cache2["E4"] = config.academic_year or ""
    cache2["L4"] = config.faculty_name or ""
    cache2["E5"] = config.course_code or ""
    cache2["L5"] = config.course_name or ""
    cache2["E6"] = float(N)
    
    # Banners rows 1 to 3
    ws2.merge_cells("A1:S1")
    ws2.merge_cells("A2:S2")
    ws2.merge_cells("A3:R3")
    
    ws2["A1"] = college_name
    ws2["A2"] = dept_name
    ws2["A3"] = "Level of Attainment of Course Outcome"
    
    ws2["A1"].font = Font(name="Times New Roman", size=12, bold=True)
    ws2["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws2["A2"].font = Font(name="Times New Roman", size=12, bold=True)
    ws2["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws2["A3"].font = Font(name="Cambria", size=11, bold=True)
    ws2["A3"].alignment = Alignment(horizontal="center", vertical="center")
    
    # Metadata block rows 4-6 referencing Sheet 1
    ws2.merge_cells("B4:D4")
    ws2["B4"] = "Academic Year :"
    ws2.merge_cells("E4:F4")
    ws2["E4"] = "='1'!C3"
    ws2.merge_cells("H4:K4")
    ws2["H4"] = "Faculty Name"
    ws2.merge_cells("L4:N4")
    ws2["L4"] = f"='1'!{_shift_coord('P3')}"
    
    ws2.merge_cells("B5:D5")
    ws2["B5"] = "Course code :"
    ws2["E5"] = "='1'!C4"
    ws2.merge_cells("H5:K5")
    ws2["H5"] = "Course Name:"
    ws2.merge_cells("L5:N5")
    ws2["L5"] = "='1'!C5"
    
    ws2.merge_cells("B6:D6")
    ws2["B6"] = "Student Strength :"
    ws2["E6"] = f"='1'!{_shift_coord('P5')}"
    ws2.merge_cells("H6:K6")
    ws2["H6"] = "Regulation"
    ws2.merge_cells("L6:N6")
    ws2["L6"] = config.regulation or "MR22"
    
    # Apply Font to sheet 2 metadata rows
    for r in range(4, 7):
        for c in range(1, 20):
            cell = ws2.cell(row=r, column=c)
            cell.font = Font(name="Times New Roman", size=10)
            if c in [2, 8]: # labels
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")
    
    # 6. Attainment Counts Grid (Rows 8-15)
    ws2.merge_cells("C8:E10")
    ws2["C8"] = "Course Outcomes"
    ws2.merge_cells("F8:K8")
    ws2["F8"] = "Attainment of COs"
    
    ws2.merge_cells("F9:G9")
    ws2["F9"] = "Level 3"
    ws2.merge_cells("H9:I9")
    ws2["H9"] = "Level 2"
    ws2.merge_cells("J9:K9")
    ws2["J9"] = "Level 1"
    
    ws2["F10"] = "Number"
    ws2["G10"] = "%"
    ws2["H10"] = "Number"
    ws2["I10"] = "%"
    ws2["J10"] = "Number"
    ws2["K10"] = "%"
    
    # Style grid headers
    for r in range(8, 11):
        for c in range(3, 12):
            cell = ws2.cell(row=r, column=c)
            cell.font = Font(name="Cambria", size=10, bold=(r == 8 and c == 6))
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = get_thin_border()
            
    # Inject CO1 to CO5 counts & percentages
    # Map sheet 1 columns to outcomes: J (CO1), L (CO2), N (CO3), P (CO4), R (CO5) shifted if unnamed
    co_mappings = [
        ("CO 1", _col_let("J")),
        ("CO 2", _col_let("L")),
        ("CO 3", _col_let("N")),
        ("CO 4", _col_let("P")),
        ("CO 5", _col_let("R")),
    ]
    
    c3 = sum(1 for m in student_tot_marks if m >= 80)
    c2 = sum(1 for m in student_tot_marks if 60 <= m < 80)
    c1 = sum(1 for m in student_tot_marks if m < 60)
    p3 = round((c3 / N) * 100.0, 1) if N > 0 else 0.0
    p2 = round((c2 / N) * 100.0, 1) if N > 0 else 0.0
    p1 = round((c1 / N) * 100.0, 1) if N > 0 else 0.0

    for idx, (co_lbl, col_let) in enumerate(co_mappings):
        r = 11 + idx
        ws2.merge_cells(start_row=r, start_column=3, end_row=r, end_column=5)
        ws2.cell(row=r, column=3, value=co_lbl)
        
        ws2.cell(row=r, column=6, value=f"=COUNTIF('1'!{col_let}9:{col_let}{8+N}, \">=80\")")
        ws2.cell(row=r, column=7, value=f"=(F{r}/E6)*100").number_format = '0.0'
        ws2.cell(row=r, column=8, value=f"=COUNTIF('1'!{col_let}9:{col_let}{8+N}, \">=60\")-COUNTIF('1'!{col_let}9:{col_let}{8+N}, \">=80\")")
        ws2.cell(row=r, column=9, value=f"=(H{r}/E6)*100").number_format = '0.0'
        ws2.cell(row=r, column=10, value=f"=COUNTIF('1'!{col_let}9:{col_let}{8+N}, \"<60\")")
        ws2.cell(row=r, column=11, value=f"=(J{r}/E6)*100").number_format = '0.0'

        cache2[f"F{r}"] = c3
        cache2[f"G{r}"] = p3
        cache2[f"H{r}"] = c2
        cache2[f"I{r}"] = p2
        cache2[f"J{r}"] = c1
        cache2[f"K{r}"] = p1
        
        for c in range(3, 12):
            cell = ws2.cell(row=r, column=c)
            cell.font = Font(name="Cambria", size=10)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = get_thin_border()

    # 7. Inject Level Distribution BarChart at Row 17 (Cell D17)
    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.width = 16
    chart.height = 6.8
    
    chart.legend.position = "r"
    chart.legend.overlay = False
    
    for col_idx, title in [(7, "Level 3"), (9, "Level 2"), (11, "Level 1")]:
        ref = Reference(ws2, min_col=col_idx, min_row=11, max_row=15)
        series = Series(ref, title=title)
        chart.series.append(series)
        
    cats = Reference(ws2, min_col=3, min_row=11, max_row=15)
    chart.set_categories(cats)
    
    ws2.add_chart(chart, "D17")
    
    # 8. PO-Mapping Matrix (Rows 32-40)
    ws2.merge_cells("A32:A33")
    ws2["A32"] = "Name of the course"
    ws2.merge_cells("B32:B33")
    ws2["B32"] = "CO'S"
    ws2.merge_cells("C32:C33")
    ws2["C32"] = "Attained values"
    ws2.merge_cells("D32:R32")
    ws2["D32"] = "Contribution to Program Outcomes"
    
    po_headers = [
        "PO-1", "PO-2", "PO-3", "PO-4", "PO-5", "PO-6", "PO-7", "PO-8", "PO-9", "PO-10", "PO-11", "PO-12", "PSO-1", "PSO-2", "PSO-3"
    ]
    for idx, ph in enumerate(po_headers):
        ws2.cell(row=33, column=4+idx, value=ph)
        
    for r in [32, 33]:
        for c in range(1, 19):
            cell = ws2.cell(row=r, column=c)
            cell.font = Font(name="Times New Roman", size=10, bold=True)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = get_thin_border()
            
    # Rows 34 to 38: Mapped weights for CO1 to CO5
    ws2.merge_cells("A34:A38")
    ws2["A34"] = f"{config.course_name} ({config.course_code})"
    
    weights_dict = config.co_po_mapping or {}
    co_list = ["CO1", "CO2", "CO3", "CO4", "CO5"]

    def _norm_po_key(k):
        return str(k).upper().replace('-', '').replace(' ', '').replace('_', '')
    
    for idx, co_key in enumerate(co_list):
        r = 34 + idx
        co_label = f"CO{idx+1}"
        ws2.cell(row=r, column=2, value=co_label)
        
        sheet1_col = _col_let(["K", "M", "O", "Q", "S"][idx])
        c3_cell = ws2.cell(row=r, column=3, value=f"='1'!{sheet1_col}{r_attain}")
        c3_cell.number_format = '0.00'
        cache2[f"C{r}"] = round(final_cos[idx], 2)
        
        row_weights = weights_dict.get(co_key, {})
        norm_row_weights = {_norm_po_key(k): v for k, v in row_weights.items()}
        for w_idx, ph in enumerate(po_headers):
            val = norm_row_weights.get(_norm_po_key(ph), None)
            num_v = None
            if val is not None and str(val).strip() != "" and str(val).lower() != "none":
                try:
                    num_v = float(val)
                except (ValueError, TypeError):
                    num_v = None
            ws2.cell(row=r, column=4+w_idx, value=num_v)
            
        for c in range(1, 19):
            cell = ws2.cell(row=r, column=c)
            cell.font = Font(name="Times New Roman", size=10)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = get_thin_border()
            
    # Row 39 (Attainment Values):
    ws2.merge_cells("A39:C39")
    ws2["A39"] = "Attainment Values"
    ws2["A39"].font = Font(name="Times New Roman", size=10, bold=True)
    ws2["A39"].alignment = Alignment(horizontal="center", vertical="center")
    ws2["A39"].border = get_medium_border_row()
    
    for c_idx in range(4, 19):
        col_let = get_column_letter(c_idx)
        cell = ws2.cell(row=39, column=c_idx)
        cell.value = f"=IF(SUM({col_let}34:{col_let}38)=0,0,(SUM(C34*{col_let}34)+(C35*{col_let}35)+(C36*{col_let}36)+(C37*{col_let}37)+(C38*{col_let}38))/SUM({col_let}34:{col_let}38))"
        cell.font = Font(name="Times New Roman", size=10, bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.number_format = '0.00'
        cell.border = get_medium_border_row()

        ph = po_headers[c_idx - 4]
        norm_ph = _norm_po_key(ph)
        numerator = 0.0
        denominator = 0.0
        for idx, co_key in enumerate(co_list):
            row_map = weights_dict.get(co_key, {})
            norm_map = {_norm_po_key(k): v for k, v in row_map.items()}
            w_val = norm_map.get(norm_ph, None)
            if w_val is not None and str(w_val).strip() != "" and str(w_val).lower() != "none":
                try:
                    w = float(w_val)
                    numerator += final_cos[idx] * w
                    denominator += w
                except (ValueError, TypeError):
                    pass
        po_att = round(numerator / denominator, 2) if denominator > 0 else 0.0
        cache2[f"{col_let}39"] = po_att
        
    # Row 42 (Signatures)
    ws2.cell(row=42, column=2, value="Coordinator").font = Font(name="Times New Roman", size=11, bold=True)
    ws2.cell(row=42, column=16, value="HOD").font = Font(name="Times New Roman", size=11, bold=True)

    # Set column widths for Sheet 2
    ws2.column_dimensions['A'].width = 25
    ws2.column_dimensions['B'].width = 10
    ws2.column_dimensions['C'].width = 15
    for c_idx in range(4, 19):
        ws2.column_dimensions[get_column_letter(c_idx)].width = 8
        
    # Save Workbook
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.save(output_path)
