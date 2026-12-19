import math
import re
import openpyxl
from apps.core.excel_utils import load_workbook_safe


def excel_round(val):
    """Excel-compatible half-away-from-zero integer rounding."""
    if val is None:
        return 0
    if val >= 0:
        return int(math.floor(float(val) + 0.5))
    return int(math.ceil(float(val) - 0.5))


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


def _norm_header(val):
    if val is None:
        return ''
    s = str(val).strip().lower()
    s_no_paren = re.sub(r'\([^)]*\)', '', s)
    s_clean = s_no_paren.replace('.', ' ').replace('_', ' ').replace('-', ' ').replace(':', ' ')
    return ' '.join(s_clean.split()), s


def _detect_lab_sheet(wb):
    """Find the worksheet and header row containing Lab attainment marks."""
    for ws in wb.worksheets:
        for r in range(1, min(25, ws.max_row + 1)):
            col_map = {}
            for c in range(1, min(25, ws.max_column + 1)):
                raw_val = ws.cell(r, c).value
                if raw_val is None:
                    continue
                h_norm, h_raw = _norm_header(raw_val)
                if not h_norm:
                    continue

                if 's_no' not in col_map and h_norm in ('sl no', 's no', 'sno', 'serial no', 'serial'):
                    col_map['s_no'] = c
                elif 'reg_no' not in col_map and any(k in h_norm for k in ('reg no', 'hall ticket', 'roll no', 'htno', 'ht no', 'h no', 'pin no')):
                    col_map['reg_no'] = c
                elif 'name' not in col_map and (h_norm in ('name', 'student name', 'name of the student', 'candidate name') or 'student name' in h_norm):
                    col_map['name'] = c
                elif 'viva' in h_norm and 'viva_10' not in col_map:
                    col_map['viva_10'] = c
                elif ('day to day' in h_norm or 'dat to day' in h_norm) and 'day_to_day_10' not in col_map:
                    col_map['day_to_day_10'] = c
                elif 'project' in h_norm and 'lab_project_10' not in col_map:
                    col_map['lab_project_10'] = c
                elif '10' in h_raw and 'int' in h_norm and 'int_10' not in col_map:
                    col_map['int_10'] = c
                elif 'int_40' not in col_map and (h_norm in ('int', 'internal', 'internal marks', 'cie') or ('int' in h_norm and '40' in h_raw)):
                    col_map['int_40'] = c
                elif 'end_sem_60' not in col_map and any(k in h_norm for k in ('end sem', 'end semester', 'ext', 'external', 'see')):
                    col_map['end_sem_60'] = c

            has_id = 'reg_no' in col_map
            has_marks = ('int_40' in col_map and 'end_sem_60' in col_map) or (
                all(k in col_map for k in ('viva_10', 'day_to_day_10', 'int_10', 'lab_project_10')) and 'end_sem_60' in col_map
            )
            if has_id and has_marks:
                return ws, r, col_map
    return None, None, None


def parse_lab_input_excel(file_path):
    """
    Parses the Lab input Excel sheet robustly with dynamic header & sheet detection.
    Supports optional Name column (omits Name from output when absent/blank).
    Returns:
        tuple: (students_list, info_dict)
    """
    wb = load_workbook_safe(file_path, data_only=True)
    sheet, header_row, col_map = _detect_lab_sheet(wb)

    if sheet is None:
        # Backward-compatible positional fallback only if sheet has data in expected cols
        sheet = wb.active
        header_row = 1
        col_map = {'s_no': 1, 'reg_no': 2, 'name': 3, 'int_40': 4, 'end_sem_60': 5}

    # Extract optional metadata strictly above header row
    metadata = {}
    for mr in range(1, header_row):
        for mc in range(1, min(20, sheet.max_column + 1)):
            mval = str(sheet.cell(mr, mc).value or '').strip()
            if not mval:
                continue
            mclean = mval.lower().replace(' ', '').replace(':', '').replace('.', '')
            if 'coursename' in mclean or 'subjectname' in mclean:
                v = sheet.cell(mr, mc + 1).value or sheet.cell(mr, mc + 2).value
                if v:
                    metadata['course_name'] = str(v).strip()
            elif 'coursecode' in mclean or 'subjectcode' in mclean:
                v = sheet.cell(mr, mc + 1).value or sheet.cell(mr, mc + 2).value
                if v:
                    metadata['course_code'] = str(v).strip()
            elif 'academicyear' in mclean:
                v = sheet.cell(mr, mc + 1).value or sheet.cell(mr, mc + 2).value
                if v:
                    metadata['academic_year'] = str(v).strip()

    students = []
    for r in range(header_row + 1, sheet.max_row + 1):
        s_no_cell = sheet.cell(row=r, column=col_map['s_no']).value if 's_no' in col_map else (len(students) + 1)
        reg_no_cell = sheet.cell(row=r, column=col_map['reg_no']).value if 'reg_no' in col_map else None
        name_cell = sheet.cell(row=r, column=col_map['name']).value if 'name' in col_map else None

        reg_str = str(reg_no_cell).strip() if reg_no_cell is not None else ''
        name_str = str(name_cell).strip() if name_cell is not None else ''

        if not reg_str and not name_str:
            continue
        if reg_str.lower() in ('reg. no.', 'reg no', 'roll no', 'hall ticket.no', 'total', 'average', 'course average'):
            continue

        if 'int_40' in col_map:
            int_40_val = safe_float(sheet.cell(row=r, column=col_map['int_40']).value)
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

        end_sem_60_val = safe_float(sheet.cell(row=r, column=col_map['end_sem_60']).value) if 'end_sem_60' in col_map else 0.0

        students.append({
            's_no': s_no_cell if s_no_cell is not None else (len(students) + 1),
            'reg_no': reg_str,
            'name': name_str,
            'int_40': int_40_val,
            'viva_10': viva_10,
            'day_to_day_10': d2d_10,
            'int_10': int_10,
            'lab_project_10': proj_10,
            'end_sem_60': end_sem_60_val,
        })

    wb.close()
    has_student_names = any(bool(s.get('name')) for s in students)
    return students, {
        'has_student_names': has_student_names,
        'metadata': metadata,
        'sheet_name': sheet.title,
        'header_row': header_row,
    }


def read_input_excel(file_path):
    """Parses the Lab input Excel sheet and returns list of student dictionaries."""
    students, _ = parse_lab_input_excel(file_path)
    return students
