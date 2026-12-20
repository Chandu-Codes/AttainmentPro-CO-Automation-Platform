import re
from apps.core.excel_utils import load_workbook_safe, excel_round, norm_po_key
from apps.core.excel_utils import load_workbook_safe, excel_round, norm_po_key, parse_absent_status


GRADE_TOTAL_MAP = {
    'O': 88,
    'S': 88,
    'A+': 75,
    'A': 65,
    'B+': 57,
    'B': 52,
    'C': 47,
    'P': 42,
}


def safe_float(val):
    if val is None:
        return 0.0
    val_str = str(val).strip().upper()
    if val_str in ['AB', 'ABS', 'ABSENT', 'A', 'NONE', 'N/A', 'NA', '-', 'MP', 'MALPRACTICE', '']:
        return 0.0
    try:
        return float(val)
    except ValueError:
        return 0.0


def score_to_grade(int_40, ext_60):
    """Map numeric INT(0..40) + EXT(0..60) to standard institutional grade."""
    total = float(int_40) + float(ext_60)
    if ext_60 <= 0 and int_40 <= 0:
        return 'AB'
    if total >= 80:
        return 'O'
    if total >= 70:
        return 'A+'
    if total >= 60:
        return 'A'
    if total >= 55:
        return 'B+'
    if total >= 50:
        return 'B'
    if total >= 45:
        return 'C'
    if total >= 40:
        return 'P'
    return 'F'


def grade_to_ext60(grade_str, int_40):
    """Map an external letter grade ('O', 'A+', ..., 'F', 'AB') to a valid ext_60 (0..60)."""
    g = str(grade_str or '').strip().upper()
    if g in ('AB', 'ABS', 'ABSENT', 'MP', 'MALPRACTICE', 'F', 'FAIL', ''):
        return 0.0
    target_total = GRADE_TOTAL_MAP.get(g)
    if target_total is None:
        return 0.0
    ext = max(0.0, min(60.0, float(target_total) - float(int_40)))
    # Ensure Grade O yields total >= 80 if possible
    if g in ('O', 'S') and (float(int_40) + ext) < 80:
        ext = min(60.0, max(ext, 80.0 - float(int_40)))
    return ext


def _norm_header(val):
    if val is None:
        return '', ''
    s = str(val).strip().lower()
    s_no_paren = re.sub(r'\([^)]*\)', '', s)
    s_clean = s_no_paren.replace('.', ' ').replace('_', ' ').replace('-', ' ').replace(':', ' ')
    return ' '.join(s_clean.split()), s


def _detect_lab_sheet(wb):
    """Find the worksheet and header row containing Lab attainment marks."""
    ordered = []
    seen = set()
    for preferred in ('SHEET1', 'Sheet1', '1'):
        if preferred in wb.sheetnames and preferred not in seen:
            ordered.append(wb[preferred])
            seen.add(preferred)
    if wb.active and wb.active.title not in seen:
        ordered.append(wb.active)
        seen.add(wb.active.title)
    for ws in wb.worksheets:
        if ws.title not in seen:
            ordered.append(ws)
            seen.add(ws.title)

    for ws in ordered:
        for r in range(1, min(25, ws.max_row + 1)):
            col_map = {}
            for c in range(1, min(55, ws.max_column + 1)):
                raw_val = ws.cell(r, c).value
                if raw_val is None:
                    continue
                h_norm, h_raw = _norm_header(raw_val)
                if not h_norm:
                    continue
                h_compact = h_norm.replace(' ', '')

                if 's_no' not in col_map and h_compact in ('slno', 'sno', 'srno', 'serialno', 'serial'):
                    col_map['s_no'] = c
                elif 'reg_no' not in col_map and (
                    h_compact in ('regno', 'hallticketno', 'hallticket', 'rollno', 'roll', 'htno', 'hno', 'pinno', 'studentid')
                    or any(k in h_compact for k in ('regno', 'hallticket', 'rollno', 'htno', 'pinno'))
                ):
                    col_map['reg_no'] = c
                elif 'name' not in col_map and (
                    h_norm in ('name', 'student name', 'name of the student', 'candidate name')
                    or 'student name' in h_norm
                ):
                    col_map['name'] = c
                elif 'viva' in h_norm and 'viva_10' not in col_map and c <= 12:
                    col_map['viva_10'] = c
                elif ('day to day' in h_norm or 'dat to day' in h_norm) and 'day_to_day_10' not in col_map and c <= 12:
                    col_map['day_to_day_10'] = c
                elif 'project' in h_norm and 'lab_project_10' not in col_map and c <= 12:
                    col_map['lab_project_10'] = c
                elif '10' in h_raw and 'int' in h_norm and 'int_10' not in col_map and c <= 12:
                    col_map['int_10'] = c
                elif 'total_marks' not in col_map and h_compact in ('totalmarks', 'totalscore'):
                    col_map['total_marks'] = c
                elif 'ext_marks_col' not in col_map and h_compact == 'externalmarks':
                    col_map['ext_marks_col'] = c
                elif 'int_40' not in col_map and (
                    h_compact in ('int', 'intmarks', 'intmark', 'internal', 'internalmarks', 'internalmark', 'internalscore', 'cie', 'ciemarks', 'totalinternal')
                    or ('int' in h_norm and '40' in h_raw)
                ):
                    col_map['int_40'] = c
                elif 'end_sem_60' not in col_map and any(k in h_compact for k in ('endsem', 'endsemester', 'ext', 'external', 'see', 'grade')):
                    col_map['end_sem_60'] = c

            has_id = 'reg_no' in col_map
            has_marks = ('int_40' in col_map and ('end_sem_60' in col_map or 'ext_marks_col' in col_map or 'total_marks' in col_map)) or (
                all(k in col_map for k in ('viva_10', 'day_to_day_10', 'int_10', 'lab_project_10')) and 'end_sem_60' in col_map
            )
            if has_id and has_marks:
                return ws, r, col_map
    return None, None, None


def _extract_po_mapping_from_wb(wb):
    """Attempt to extract PO/PSO mapping from Sheet2 or Sheet 2 if present in workbook."""
    target_ws = None
    for sname in ('Sheet2', 'Sheet 2', 'Assessment Table & Graph', 'CO-PO'):
        if sname in wb.sheetnames:
            target_ws = wb[sname]
            break
    if target_ws is None and len(wb.worksheets) >= 2:
        target_ws = wb.worksheets[1]
    if target_ws is None:
        return None

    for hr in range(30, min(target_ws.max_row + 1, 50)):
        po_cols = {}
        for c in range(1, min(25, target_ws.max_column + 1)):
            val = str(target_ws.cell(hr, c).value or '').strip()
            nk = norm_po_key(val)
            if nk.startswith(('PO', 'PSO')) and any(ch.isdigit() for ch in nk):
                po_cols[c] = val
        if len(po_cols) >= 10:
            extracted = {}
            for cr in range(hr + 1, min(target_ws.max_row + 1, hr + 8)):
                co_cell = str(target_ws.cell(cr, 2).value or '').strip().upper().replace(' ', '')
                if co_cell in ('CO1', 'CO2', 'CO3', 'CO4', 'CO5'):
                    row_map = {}
                    for col_idx, label in po_cols.items():
                        w = target_ws.cell(cr, col_idx).value
                        if w is not None and str(w).strip() not in ('', 'None', '-'):
                            try:
                                row_map[label] = int(float(w)) if float(w).is_integer() else float(w)
                            except (ValueError, TypeError):
                                row_map[label] = None
                        else:
                            row_map[label] = None
                    extracted[co_cell] = row_map
            if len(extracted) == 5:
                return extracted
    return None


def parse_lab_input_excel(file_path):
    """
    Parses Lab input Excel sheets cleanly:
    - Accepts Raw (Roll No, INT, EXT), Grade inputs (Internal, External Grade O..F),
      or existing 48-col SHEET1 workbooks.
    - Respects optional Name column (omits Name from output when absent/blank).
    """
    wb = load_workbook_safe(file_path, data_only=True)
    sheet, header_row, col_map = _detect_lab_sheet(wb)

    if sheet is None:
        sheet = wb.active
        header_row = 1
        col_map = {'s_no': 1, 'reg_no': 2, 'name': 3, 'int_40': 4, 'end_sem_60': 5}

    # Extract optional institutional metadata strictly above header row
    metadata = {}
    for mr in range(1, header_row):
        for mc in range(1, min(48, sheet.max_column + 1)):
            mval = str(sheet.cell(mr, mc).value or '').strip()
            if not mval:
                continue
            mclean = mval.lower().replace(' ', '').replace(':', '').replace('.', '')
            if 'coursename' in mclean or 'subjectname' in mclean:
                for off in range(1, 5):
                    v = sheet.cell(mr, mc + off).value
                    if v and str(v).strip() not in (':', '-'):
                        metadata['course_name'] = str(v).strip()
                        break
            elif 'coursecode' in mclean or 'subjectcode' in mclean:
                for off in range(1, 5):
                    v = sheet.cell(mr, mc + off).value
                    if v and str(v).strip() not in (':', '-'):
                        metadata['course_code'] = str(v).strip()
                        break
            elif 'academicyear' in mclean:
                for off in range(1, 8):
                    v = sheet.cell(mr, mc + off).value
                    if v and str(v).strip() not in (':', '-'):
                        metadata['academic_year'] = str(v).strip()
                        break
            elif 'nameofthefaculty' in mclean or 'facultyname' in mclean:
                for off in range(1, 5):
                    v = sheet.cell(mr, mc + off).value
                    if v and str(v).strip() not in (':', '-'):
                        metadata['faculty_name'] = str(v).strip()
                        break
            elif 'yearandsemester' in mclean or 'year&sem' in mclean:
                for off in range(1, 8):
                    v = sheet.cell(mr, mc + off).value
                    if v and str(v).strip() not in (':', '-'):
                        metadata['year_semester'] = str(v).strip()
                        break

    co_po_mapping = _extract_po_mapping_from_wb(wb)

    students = []
    skip_words = (
        'regno', 'rollno', 'hallticketno', 'hallticket', 'hno', 'sno',
        'total', 'average', 'courseaverage', 'courseendsurvey',
        'coattainment', 'coordinator', 'hod', 'principal',
    )

    for r in range(header_row + 1, sheet.max_row + 1):
        s_no_cell = sheet.cell(row=r, column=col_map['s_no']).value if 's_no' in col_map else (len(students) + 1)
        reg_no_cell = sheet.cell(row=r, column=col_map['reg_no']).value if 'reg_no' in col_map else None
        name_cell = sheet.cell(row=r, column=col_map['name']).value if 'name' in col_map else None

        reg_str = str(reg_no_cell).strip() if reg_no_cell is not None else ''
        name_str = str(name_cell).strip() if name_cell is not None else ''

        if not reg_str and not name_str:
            continue
        reg_compact = reg_str.lower().replace(' ', '').replace('.', '')
        if not reg_str or reg_compact in skip_words or not re.search(r'\d', reg_str):
            continue

        if 'int_40' in col_map:
            int_40_val = max(0.0, min(safe_float(sheet.cell(row=r, column=col_map['int_40']).value), 40.0))
            raw_int_cell = sheet.cell(row=r, column=col_map['int_40']).value
            int_flag = parse_absent_status(raw_int_cell)
            int_40_val = max(0.0, min(safe_float(raw_int_cell), 40.0))
            if int_40_val.is_integer():
                int_40_val = int(int_40_val)
            int_display = int_flag if int_flag else int_40_val
            comp_val = excel_round(int_40_val / 4.0)
            viva_10 = safe_float(sheet.cell(row=r, column=col_map['viva_10']).value) if 'viva_10' in col_map else comp_val
            d2d_10 = safe_float(sheet.cell(row=r, column=col_map['day_to_day_10']).value) if 'day_to_day_10' in col_map else comp_val
            int_10 = safe_float(sheet.cell(row=r, column=col_map['int_10']).value) if 'int_10' in col_map else comp_val
            proj_10 = safe_float(sheet.cell(row=r, column=col_map['lab_project_10']).value) if 'lab_project_10' in col_map else comp_val
        else:
            viva_10 = safe_float(sheet.cell(row=r, column=col_map['viva_10']).value)
            d2d_10 = safe_float(sheet.cell(row=r, column=col_map['day_to_day_10']).value)
            int_10 = safe_float(sheet.cell(row=r, column=col_map['int_10']).value)
            proj_10 = safe_float(sheet.cell(row=r, column=col_map['lab_project_10']).value)
            int_40_val = viva_10 + d2d_10 + int_10 + proj_10
            int_display = int(int_40_val) if float(int_40_val).is_integer() else int_40_val

        raw_ext_cell = sheet.cell(row=r, column=col_map['end_sem_60']).value if 'end_sem_60' in col_map else None
        ext_flag = parse_absent_status(raw_ext_cell, allow_single_a=False)
        raw_ext_str = str(raw_ext_cell).strip().upper() if raw_ext_cell is not None else ''
        raw_tot_val = safe_float(sheet.cell(row=r, column=col_map['total_marks']).value) if 'total_marks' in col_map else 0.0
        raw_ext_marks_col = safe_float(sheet.cell(row=r, column=col_map['ext_marks_col']).value) if 'ext_marks_col' in col_map else None

        grade_str = ''
        if raw_ext_str in GRADE_TOTAL_MAP or raw_ext_str in ('F', 'FAIL', 'AB', 'ABS', 'ABSENT', 'MP', 'MALPRACTICE'):
            grade_str = raw_ext_str
            grade_str = ext_flag if ext_flag else raw_ext_str
            if raw_ext_marks_col is not None and raw_ext_marks_col > 0:
                end_sem_60_val = max(0.0, min(raw_ext_marks_col, 60.0))
            elif raw_tot_val > 0 and raw_tot_val >= float(int_40_val):
                end_sem_60_val = max(0.0, min(60.0, raw_tot_val - float(int_40_val)))
            else:
                end_sem_60_val = grade_to_ext60(grade_str, int_40_val)
        elif raw_ext_marks_col is not None and 'end_sem_60' not in col_map:
            end_sem_60_val = max(0.0, min(raw_ext_marks_col, 60.0))
        else:
            end_sem_60_val = max(0.0, min(safe_float(raw_ext_cell), 60.0)) if raw_ext_cell is not None else 0.0

        if isinstance(end_sem_60_val, float) and end_sem_60_val.is_integer():
            end_sem_60_val = int(end_sem_60_val)

        if ext_flag:
            ext_display = ext_flag
            grade_str = ext_flag
        elif raw_ext_cell is None or str(raw_ext_cell).strip() == '':
            ext_display = 0
            grade_str = '0'
        elif grade_str:
            ext_display = grade_str
        else:
            grade_str = score_to_grade(int_40_val, end_sem_60_val)
            ext_display = grade_str

        students.append({
            's_no': len(students) + 1,
            'reg_no': reg_str,
            'name': name_str,
            'int_40': int_40_val,
            'int_display': int_display,
            'grade': grade_str,
            'ext_display': ext_display,
            'viva_10': viva_10,
            'day_to_day_10': d2d_10,
            'int_10': int_10,
            'lab_project_10': proj_10,
            'end_sem_60': end_sem_60_val,
        })

    wb.close()
    if len(students) == 0:
        raise ValueError(
            "No student records could be parsed from the Lab input sheet. "
            "Please verify columns ('Roll No' / 'H. No.', 'Internal', and 'External')."
        )

    has_student_names = any(bool(s.get('name')) for s in students)
    return students, {
        'has_student_names': has_student_names,
        'metadata': metadata,
        'co_po_mapping': co_po_mapping,
        'sheet_name': sheet.title,
        'header_row': header_row,
    }


def read_input_excel(file_path):
    """Parses the Lab input Excel sheet and returns list of student dictionaries."""
    students, _ = parse_lab_input_excel(file_path)
    return students
