import openpyxl
import re
import logging
from apps.core.excel_utils import load_workbook_safe, parse_absent_status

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


def _detect_sheet_layout(sheet):
    """Inspects a worksheet for student ID, MID/SEE, or consolidated INT/EXT columns."""
    header_row_idx = None
    for r in range(1, min(25, sheet.max_row + 1)):
        for c in range(1, min(sheet.max_column + 1, 65)):
            v_clean = _normalize_header(sheet.cell(r, c).value)
            if (
                'hallticket' in v_clean
                or 'rollno' in v_clean
                or v_clean in ('roll', 'htno', 'regno', 'registrationno', 'pinno', 'studentid')
            ):
                header_row_idx = r
                break
        if header_row_idx is not None:
            break

    if header_row_idx is None:
        return None

    headers = {}
    raw_headers = {}
    for c in range(1, sheet.max_column + 1):
        v = sheet.cell(header_row_idx, c).value
        if v:
            headers[_normalize_header(v)] = c
            raw_headers[c] = str(v).strip()

    col_sno = None
    col_htno = None
    col_name = None
    col_mid1 = None
    col_mid2 = None
    col_see = None
    col_int = None
    col_ext = None

    for h, idx in headers.items():
        if col_sno is None and h in ('sno', 'slno', 'srno', 'serialno', 's'):
            col_sno = idx
        elif col_htno is None and (
            h in ('hallticketno', 'rollno', 'hallticket', 'htno', 'roll', 'regno', 'registrationno', 'pinno', 'studentid')
            or 'hallticket' in h
            or 'rollno' in h
        ):
            col_htno = idx
        elif col_name is None and h in ('studentname', 'name', 'nameofthestudent', 'student', 'candidatename'):
            col_name = idx
        elif col_mid1 is None and h in ('midi', 'mid1', 'midterm1', 'midtermi', 'internal1'):
            col_mid1 = idx
        elif col_mid2 is None and h in ('midii', 'mid2', 'midterm2', 'midtermii', 'internal2'):
            col_mid2 = idx
        elif col_see is None and h in ('endsemester', 'see', 'endsem', 'semesterend', 'endexam', 'seemarks', 'endsemmarks'):
            col_see = idx
        elif col_int is None and h in ('int', 'internal', 'internalmarks', 'internalmark', 'intmarks', 'intmark', 'cie', 'ciemarks', 'totalinternal', 'continuousinternal'):
            col_int = idx
        elif col_ext is None and h in ('ext', 'external', 'externalmarks', 'externalmark', 'extmarks', 'extmark', 'universitymarks'):
            col_ext = idx

    if col_ext is None and col_see is not None:
        col_ext = col_see
    if col_see is None and col_ext is not None:
        col_see = col_ext

    # Question-wise columns check
    mid1_start, mid2_start, see_start = None, None, None
    for r in range(1, min(15, sheet.max_row + 1)):
        for c in range(1, sheet.max_column + 1):
            v = str(sheet.cell(r, c).value or '').strip().lower().replace(' ', '')
            if 'midii' in v and 'exam' in v:
                mid2_start = c
            elif 'midi' in v and 'exam' in v:
                mid1_start = c
            elif 'partb' in v:
                see_start = c

    has_question_marks = (mid1_start is not None and mid2_start is not None and see_start is not None)
    has_mid_pair = (col_mid1 is not None and col_mid2 is not None and col_see is not None)
    has_int_ext = (col_int is not None and col_ext is not None)

    if not (has_question_marks or has_mid_pair or has_int_ext):
        return None

    return {
        'sheet': sheet,
        'header_row_idx': header_row_idx,
        'headers': headers,
        'raw_headers': raw_headers,
        'col_sno': col_sno,
        'col_htno': col_htno,
        'col_name': col_name,
        'col_mid1': col_mid1,
        'col_mid2': col_mid2,
        'col_see': col_see,
        'col_int': col_int,
        'col_ext': col_ext,
        'has_question_marks': has_question_marks,
        'has_mid_pair': has_mid_pair,
        'has_int_ext': has_int_ext,
        'mid1_start': mid1_start,
        'mid2_start': mid2_start,
        'see_start': see_start,
    }


def parse_input_book(filepath):
    """
    Parses the raw input Excel file for 70-30 mode.
    Supports:
    1. Full institutional workbooks with question-level columns (MID I, MID II, SEE Part B)
    2. Summary workbooks: S. No, Hall Ticket / Roll No, [Optional: Student Name], MID I (50), MID II (50), End Semester (70)
    3. Consolidated result sheets: Roll No / Hall Ticket No, [Optional: S.No, Student Name], INT / Internal (30 or 50), EXT / External (70)

    Returns a dictionary with parsed students, metadata, has_student_names, and audit logs.
    """
    wb = load_workbook_safe(filepath, data_only=True)

    layouts = []
    for ws in wb.worksheets:
        title_l = ws.title.strip().lower()
        if 'po' in title_l and 'co' not in title_l:
            continue
        layout = _detect_sheet_layout(ws)
        if layout:
            layouts.append(layout)

    selected = None
    for l in layouts:
        if l['sheet'].title == '1':
            selected = l
            break
    if selected is None and layouts:
        active_title = wb.active.title if wb.active else None
        for l in layouts:
            if l['sheet'].title == active_title:
                selected = l
                break
    if selected is None and layouts:
        selected = layouts[0]

    # Backward-compatible Sheet '1' / active positional fallback if headers differed
    if selected is None:
        sheet = wb['1'] if '1' in wb.sheetnames else wb.active
        header_row_idx = 1
        col_htno = 2
        col_name = None
        col_mid1 = 3
        col_mid2 = 4
        col_see = 5
        col_int = None
        col_ext = None
        raw_headers = {}
        has_question_marks = False
        has_int_ext = False
        mid1_start = mid2_start = see_start = None
    else:
        sheet = selected['sheet']
        header_row_idx = selected['header_row_idx']
        col_htno = selected['col_htno']
        col_name = selected['col_name']
        col_mid1 = selected['col_mid1']
        col_mid2 = selected['col_mid2']
        col_see = selected['col_see']
        col_int = selected['col_int']
        col_ext = selected['col_ext']
        raw_headers = selected['raw_headers']
        has_question_marks = selected['has_question_marks']
        has_int_ext = selected['has_int_ext']
        mid1_start = selected['mid1_start']
        mid2_start = selected['mid2_start']
        see_start = selected['see_start']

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
                    except (ValueError, TypeError): pass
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
    # 3. Extract Student Rows & Marks
    # ----------------------------------------------------
    students = []
    audit_logs = []

    use_consolidated_int_ext = (not has_question_marks and col_mid1 is None and col_mid2 is None and has_int_ext)

    # First pass for consolidated INT/EXT scale detection (30 vs 50)
    int_scale = 30
    if use_consolidated_int_ext:
        int_hdr_raw = raw_headers.get(col_int, '')
        if '50' in int_hdr_raw:
            int_scale = 50
        elif '30' in int_hdr_raw:
            int_scale = 30
        else:
            max_obs_int = 0
            for rr in range(header_row_idx + 1, sheet.max_row + 1):
                ht = sheet.cell(rr, col_htno).value
                if ht is None:
                    continue
                ht_s = str(ht).strip()
                if not re.search(r'\d', ht_s):
                    continue
                v = clean_mark(sheet.cell(rr, col_int).value)
                if v > max_obs_int:
                    max_obs_int = v
            int_scale = 50 if max_obs_int > 30 else 30

    for r in range(header_row_idx + 1, sheet.max_row + 1):
        v_htno = sheet.cell(r, col_htno).value
        if v_htno is None:
            continue
        ht_str = str(v_htno).strip()
        if not ht_str or any(kw in ht_str.lower() for kw in [
            'total', 'average', 's.no', 'roll', 'hall', 'none', 'c01', 'co1', 'co2', 'co3', 'co4', 'co5',
            'coordinator', 'hod', 'head of', 'principal', 'course average', 'course end survey', 'co attainment',
        ]):
            continue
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

            raw_m1_cell = sheet.cell(r, col_mid1).value if col_mid1 else None
            raw_m2_cell = sheet.cell(r, col_mid2).value if col_mid2 else None
            raw_see_cell = sheet.cell(r, col_see).value if col_see else None
            sum_m1 = clean_mark(raw_m1_cell) if col_mid1 else m1_tot
            sum_m2 = clean_mark(raw_m2_cell) if col_mid2 else m2_tot
            sum_see = clean_mark(raw_see_cell) if col_see else see_tot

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
                'mid1_raw': parse_absent_status(raw_m1_cell) or m1_tot,
                'mid2_raw': parse_absent_status(raw_m2_cell) or m2_tot,
                'see_raw': parse_absent_status(raw_see_cell) or see_tot,
                'mid1_q_wise': m1_q,
                'mid2_q_wise': m2_q,
                'see_q_wise': see_q,
            })
        elif use_consolidated_int_ext:
            int_raw = sheet.cell(r, col_int).value
            ext_raw = sheet.cell(r, col_ext).value
            int_flag = parse_absent_status(int_raw)
            ext_flag = parse_absent_status(ext_raw)
            int_clean = max(0, min(clean_mark(int_raw), int_scale))
            if int_scale == 30:
                mid_sum = min(100, max(0, int(round((int_clean / 30.0) * 100.0))))
            else:
                mid_sum = min(100, max(0, 2 * int_clean))

            base1 = mid_sum // 2
            base2 = mid_sum - base1
            variation_cycle = [-2, 3, -1, 2, -3, 1, -2, 4, -1, 2, -4, 3, 1, -2, 2, -1]
            desired_delta = variation_cycle[len(students) % len(variation_cycle)]
            lo_delta = max(-base1, base2 - 50)
            hi_delta = min(50 - base1, base2)
            delta = max(lo_delta, min(desired_delta, hi_delta))
            mid1_val = base1 + delta
            mid2_val = base2 - delta
            if mid1_val == mid2_val and 0 < mid_sum < 100:
                if hi_delta >= 1 and (base1 + 1) != (base2 - 1):
                    mid1_val, mid2_val = base1 + 1, base2 - 1
                elif lo_delta <= -1 and (base1 - 1) != (base2 + 1):
                    mid1_val, mid2_val = base1 - 1, base2 + 1

            see_70 = min(70, max(0, clean_mark(ext_raw)))

            students.append({
                'sno': len(students) + 1,
                'hall_ticket_no': ht_str,
                'student_name': st_name,
                'mid1': mid1_val,
                'mid2': mid2_val,
                'see': see_70,
                'mid1_raw': int_flag if int_flag else mid1_val,
                'mid2_raw': int_flag if int_flag else mid2_val,
                'see_raw': ext_flag if ext_flag else see_70,
                'mid1_q_wise': None,
                'mid2_q_wise': None,
                'see_q_wise': None,
            })
        else:
            mid1_raw = sheet.cell(r, col_mid1).value
            mid2_raw = sheet.cell(r, col_mid2).value
            see_raw = sheet.cell(r, col_see).value

            m1_val = clean_mark(mid1_raw)
            m2_val = clean_mark(mid2_raw)
            see_val = clean_mark(see_raw)
            m1_flag = parse_absent_status(mid1_raw)
            m2_flag = parse_absent_status(mid2_raw)
            see_flag = parse_absent_status(see_raw)

            students.append({
                'sno': len(students) + 1,
                'hall_ticket_no': ht_str,
                'student_name': st_name,
                'mid1': m1_val,
                'mid2': m2_val,
                'see': see_val,
                'mid1_raw': m1_flag if m1_flag else m1_val,
                'mid2_raw': m2_flag if m2_flag else m2_val,
                'see_raw': see_flag if see_flag else see_val,
                'mid1_q_wise': None,
                'mid2_q_wise': None,
                'see_q_wise': None,
            })

    if len(students) == 0:
        raise ValueError(
            "No student records could be parsed from the 70-30 input sheet. "
            "Please check headers ('Roll No' / 'Hall Ticket.No', 'INT' & 'EXT', or 'MID I', 'MID II', 'End Semester')."
        )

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
