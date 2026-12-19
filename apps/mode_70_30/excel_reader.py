import openpyxl
import re
import logging
from apps.core.excel_utils import load_workbook_safe

logger = logging.getLogger(__name__)

def clean_mark(value):
    """
    Cleans raw mark value from excel sheet.
    Converts absent/malpractice indicators ('AB', 'A', 'MP', '-', None, '') to 0.
    Otherwise converts to integer.
    """
    if value is None:
        return 0
    val_str = str(value).strip().upper()
    if val_str in ('AB', 'A', 'ABSENT', 'ABS', '', 'NONE', '-', 'NA', 'N/A', 'MP', 'MALPRACTICE'):
        return 0
    try:
        return int(round(float(value)))
    except (ValueError, TypeError):
        return 0


def _normalize_header(val):
    if val is None:
        return ''
    s = str(val).strip().lower()
    s = re.sub(r'\([^)]*\)', '', s)
    return s.replace(' ', '').replace('.', '').replace('-', '').replace('_', '').replace(':', '')


def parse_input_book(filepath):
    """
    Parses the raw input Excel file for 70-30 mode.
    Supports both:
    1. Full institutional workbooks with question-level columns (MID I, MID II, SEE Part B)
    2. Simple summary-only workbooks with columns: S. No, Hall Ticket / Roll No, [Optional: Student Name], MID I, MID II, End Semester.
    
    Returns a dictionary with parsed students, metadata, has_student_names, and audit logs.
    """
    wb = load_workbook_safe(filepath, data_only=True)
    sheet = wb['1'] if '1' in wb.sheetnames else wb.active

    # ----------------------------------------------------
    # 1. Locate Student Table Header Row
    # ----------------------------------------------------
    header_row_idx = 1
    for r in range(1, min(20, sheet.max_row + 1)):
        row_vals = [str(sheet.cell(r, c).value or '').strip() for c in range(1, min(sheet.max_column + 1, 65))]
        for val in row_vals:
            v_clean = _normalize_header(val)
            if 'hallticket' in v_clean or 'rollno' in v_clean or v_clean in ('roll', 'htno', 'regno', 'registrationno'):
                header_row_idx = r
                break
        if header_row_idx > 1:
            break

    # ----------------------------------------------------
    # 2. Extract Workbook Metadata (Strictly Above Header Row)
    # ----------------------------------------------------
    metadata = {}
    for r in range(1, header_row_idx):
        for c in range(1, min(25, sheet.max_column + 1)):
            val = str(sheet.cell(r, c).value or '').strip()
            if not val:
                continue
            val_clean = val.lower().replace(' ', '').replace(':', '').replace('.', '')
            if 'nameofthecourse' in val_clean or 'coursename' in val_clean:
                v = sheet.cell(r, c + 1).value or sheet.cell(r, c + 4).value
                if v: metadata['course_name'] = str(v).strip()
            elif 'coursecode' in val_clean:
                v = sheet.cell(r, c + 1).value or sheet.cell(r, c + 4).value
                if v: metadata['course_code'] = str(v).strip()
            elif 'year&semester' in val_clean or 'yearandsemester' in val_clean or 'yearsemester' in val_clean:
                v = sheet.cell(r, c + 1).value or sheet.cell(r, c + 4).value
                if v: metadata['year_semester'] = str(v).strip()
            elif 'academicyear' in val_clean:
                v = sheet.cell(r, c + 1).value or sheet.cell(r, c + 3).value
                if v: metadata['academic_year'] = str(v).strip()
            elif 'totalnumberofstudents' in val_clean or 'studentstrength' in val_clean:
                v = sheet.cell(r, c + 1).value or sheet.cell(r, c + 3).value
                if v:
                    try: metadata['total_students'] = int(v)
                    except: pass
            elif 'facultyname' in val_clean:
                v = sheet.cell(r, c + 1).value or sheet.cell(r, c + 3).value
                if v: metadata['faculty_name'] = str(v).strip()
            elif 'regulations' in val_clean:
                metadata['regulation'] = val
            elif 'department' in val_clean and r <= 4:
                metadata['department'] = val
            elif ('college' in val_clean or 'university' in val_clean) and r <= 3:
                metadata['college_name'] = val
            elif r == 2 and c == 1 and ('secunderabad' in val_clean or 'maisammaguda' in val_clean or 'kompally' in val_clean):
                metadata['college_address'] = val

    # Extract additional metadata & PO/PSO mapping from 'Attainment of CO' sheet if present
    co_po_mapping = None
    if 'Attainment of CO' in wb.sheetnames:
        ws_co = wb['Attainment of CO']
        fac_val = ws_co['M6'].value
        if fac_val and not metadata.get('faculty_name'):
            metadata['faculty_name'] = str(fac_val).strip()
        reg_val = ws_co['J4'].value
        if reg_val and not metadata.get('regulation'):
            metadata['regulation'] = str(reg_val).strip()

        # Extract PO/PSO contribution weights from rows 37 to 42
        po_labels = []
        for c in range(4, 19):
            val = ws_co.cell(37, c).value
            if val:
                po_labels.append((c, str(val).strip()))

        if po_labels:
            extracted_map = {}
            for r in range(38, 43):
                co_label = ws_co.cell(r, 2).value
                if co_label:
                    co_key = str(co_label).strip().replace(' ', '').upper()
                    row_map = {}
                    for c_idx, label in po_labels:
                        w = ws_co.cell(r, c_idx).value
                        if w is not None and str(w).strip() != '':
                            try:
                                row_map[label] = int(w)
                            except ValueError:
                                try:
                                    row_map[label] = float(w)
                                except ValueError:
                                    row_map[label] = None
                        else:
                            row_map[label] = None
                    extracted_map[co_key] = row_map
            if len(extracted_map) == 5:
                co_po_mapping = extracted_map

    # ----------------------------------------------------
    # 2b. Map Student Table Header Column Indexes
    # ----------------------------------------------------
    headers = {}
    for c in range(1, sheet.max_column + 1):
        v = sheet.cell(header_row_idx, c).value
        if v:
            headers[_normalize_header(v)] = c

    col_htno = None
    col_name = None
    col_mid1 = None
    col_mid2 = None
    col_see = None

    for h, idx in headers.items():
        if h in ('hallticketno', 'rollno', 'hallticket', 'htno', 'roll', 'regno', 'registrationno'):
            col_htno = idx
        elif h in ('studentname', 'name', 'nameofthestudent', 'student', 'candidatename'):
            col_name = idx
        elif h in ('midi', 'mid1', 'midterm1', 'midtermi', 'internal1'):
            col_mid1 = idx
        elif h in ('midii', 'mid2', 'midterm2', 'midtermii', 'internal2'):
            col_mid2 = idx
        elif h in ('endsemester', 'see', 'endsem', 'semesterend', 'endexam', 'external', 'ext'):
            col_see = idx

    if col_htno is None:
        col_htno = headers.get('hallticketno', headers.get('rollno', headers.get('hallticket', 2)))
    if col_mid1 is None:
        col_mid1 = 5 if 5 in headers.values() else 3
    if col_mid2 is None:
        col_mid2 = 6 if 6 in headers.values() else 4
    if col_see is None:
        col_see = 9 if 9 in headers.values() else 5

    # ----------------------------------------------------
    # 3. Detect Question-Wise Columns
    # ----------------------------------------------------
    mid1_start, mid2_start, see_start = None, None, None
    for r in range(1, 15):
        for c in range(1, sheet.max_column + 1):
            v = str(sheet.cell(r, c).value or '').strip().lower().replace(' ', '')
            if 'midii' in v and 'exam' in v:
                mid2_start = c
            elif 'midi' in v and 'exam' in v:
                mid1_start = c
            elif 'partb' in v:
                see_start = c

    has_question_marks = (mid1_start is not None and mid2_start is not None and see_start is not None)

    # ----------------------------------------------------
    # 4. Extract Student Rows & Marks
    # ----------------------------------------------------
    students = []
    audit_logs = []

    for r in range(header_row_idx + 1, sheet.max_row + 1):
        v_htno = sheet.cell(r, col_htno).value
        if v_htno is None:
            continue
        ht_str = str(v_htno).strip()
        if not ht_str or any(kw in ht_str.lower() for kw in ['total', 'average', 's.no', 'roll', 'hall', 'none', 'c01', 'co1', 'co2', 'co3', 'co4', 'co5']):
            continue
        # Ensure it contains a digit (valid student ID format like 20J41A0501)
        if not re.search(r'\d', ht_str):
            continue

        st_name = str(sheet.cell(r, col_name).value or '').strip() if col_name else ''

        if has_question_marks:
            m1_q = [clean_mark(sheet.cell(r, mid1_start + i).value) for i in range(11)]
            m2_q = [clean_mark(sheet.cell(r, mid2_start + i).value) for i in range(11)]
            see_q = [clean_mark(sheet.cell(r, see_start + i).value) for i in range(5)]

            m1_tot = sum(m1_q)
            m2_tot = sum(m2_q)
            see_tot = sum(see_q)

            sum_m1 = clean_mark(sheet.cell(r, col_mid1).value) if col_mid1 else m1_tot
            sum_m2 = clean_mark(sheet.cell(r, col_mid2).value) if col_mid2 else m2_tot
            sum_see = clean_mark(sheet.cell(r, col_see).value) if col_see else see_tot

            # Reconciliation: Question-level marks are authoritative ground truth
            if sum_m1 != m1_tot:
                audit_logs.append({
                    'student': ht_str,
                    'exam': 'MID-I',
                    'summary_value': sum_m1,
                    'question_sum': m1_tot,
                    'status': 'RECONCILED_TO_QUESTION_SUM',
                    'message': f"Student {ht_str} MID-I summary cell was {sum_m1}, but question marks sum to {m1_tot}. Authoritative question marks sum {m1_tot} used."
                })
            if sum_m2 != m2_tot:
                audit_logs.append({
                    'student': ht_str,
                    'exam': 'MID-II',
                    'summary_value': sum_m2,
                    'question_sum': m2_tot,
                    'status': 'RECONCILED_TO_QUESTION_SUM',
                    'message': f"Student {ht_str} MID-II summary cell was {sum_m2}, but question marks sum to {m2_tot}. Authoritative question marks sum {m2_tot} used."
                })
            if sum_see != see_tot:
                audit_logs.append({
                    'student': ht_str,
                    'exam': 'SEE',
                    'summary_value': sum_see,
                    'question_sum': see_tot,
                    'status': 'RECONCILED_TO_QUESTION_SUM',
                    'message': f"Student {ht_str} SEE summary cell was {sum_see}, but question marks sum to {see_tot}. Authoritative question marks sum {see_tot} used."
                })

            students.append({
                'sno': len(students) + 1,
                'hall_ticket_no': ht_str,
                'student_name': st_name,
                'mid1': m1_tot,
                'mid2': m2_tot,
                'see': see_tot,
                'mid1_raw': m1_tot,
                'mid2_raw': m2_tot,
                'see_raw': see_tot,
                'mid1_q_wise': m1_q,
                'mid2_q_wise': m2_q,
                'see_q_wise': see_q,
            })
        else:
            mid1_raw = sheet.cell(r, col_mid1).value
            mid2_raw = sheet.cell(r, col_mid2).value
            see_raw = sheet.cell(r, col_see).value

            students.append({
                'sno': len(students) + 1,
                'hall_ticket_no': ht_str,
                'student_name': st_name,
                'mid1': clean_mark(mid1_raw),
                'mid2': clean_mark(mid2_raw),
                'see': clean_mark(see_raw),
                'mid1_raw': mid1_raw if mid1_raw is not None else "AB",
                'mid2_raw': mid2_raw if mid2_raw is not None else "AB",
                'see_raw': see_raw if see_raw is not None else "AB",
                'mid1_q_wise': None,
                'mid2_q_wise': None,
                'see_q_wise': None,
            })

    if len(students) == 0:
        raise ValueError("No student records could be parsed from the 70-30 input sheet. Please check headers ('Hall Ticket.No', 'MID I', 'MID II', 'End Semester').")

    has_student_names = any(bool(str(s.get('student_name') or '').strip()) for s in students)

    return {
        'students': students,
        'student_strength': len(students),
        'metadata': metadata,
        'has_question_marks': has_question_marks,
        'has_student_names': has_student_names,
        'co_po_mapping': co_po_mapping,
        'audit_logs': audit_logs,
    }
