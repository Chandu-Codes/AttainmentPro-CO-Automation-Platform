import openpyxl
import re
import logging
from .calc_engine import (
    distribute_mid1,
    distribute_mid2,
    distribute_ppt,
    distribute_see,
    compute_student_co_components
)

logger = logging.getLogger(__name__)


def clean_mark(value):
    """
    Cleans raw mark value from Excel cell.
    Converts absent indicators ('AB', 'A', 'ABS', 'MP', '', None) to 0.
    Otherwise parses float/int safely.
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


def parse_input_book_50_50(filepath, target_course_code=None, target_course_name=None):
    """
    Parses an uploaded Excel file for 50-50 Mode (MR25 Regulations).
    Supports:
      1. Full institutional MR25 workbooks with full question breakdowns
         (MID I: cols K-U, MID II: cols W-AG, PPT: cols AI-AM, SEE: cols AO-AS).
      2. Summary marks sheets with columns:
         S. No, Hall Ticket / Roll No, Student Name, MID I (40), MID II (40), PPT (10), End Semester (50).
      3. Consolidated university marks ledgers / regular result sheets with columns:
         S.No, Roll No, INT (50), EXT (50), Total (100) or multi-course ledgers.

    Returns a structured dictionary with students, metadata, co_po_mapping, and audit logs.
    """
    wb = openpyxl.load_workbook(filepath, data_only=True)
    
    # ----------------------------------------------------
    # Select appropriate sheet
    # ----------------------------------------------------
    if '1' in wb.sheetnames:
        sheet = wb['1']
    else:
        selected_sheet = None
        for sname in wb.sheetnames:
            ws = wb[sname]
            has_roll = False
            for r in range(1, min(15, ws.max_row + 1)):
                for c in range(1, min(25, ws.max_column + 1)):
                    cv = str(ws.cell(r, c).value or '').strip().lower().replace(' ', '').replace('.', '').replace('-', '')
                    if 'rollno' in cv or 'hallticket' in cv or cv == 'roll':
                        has_roll = True
                        break
                if has_roll:
                    break
            if has_roll:
                if target_course_code:
                    sheet_text = ""
                    for r in range(1, min(25, ws.max_row + 1)):
                        for c in range(1, min(15, ws.max_column + 1)):
                            sheet_text += " " + str(ws.cell(r, c).value or '')
                    if target_course_code.upper() in sheet_text.upper():
                        selected_sheet = ws
                        break
                if selected_sheet is None:
                    selected_sheet = ws
        sheet = selected_sheet or wb.active

    # ----------------------------------------------------
    # 1. Extract Metadata from Top Rows (Rows 1 to 10)
    # ----------------------------------------------------
    metadata = {}
    for r in range(1, min(12, sheet.max_row + 1)):
        for c in range(1, min(25, sheet.max_column + 1)):
            val = str(sheet.cell(r, c).value or '').strip()
            val_clean = val.lower().replace(' ', '').replace(':', '').replace('.', '')
            if 'nameofthecourse' in val_clean or 'coursename' in val_clean:
                v = sheet.cell(r, c + 1).value or sheet.cell(r, c + 2).value or sheet.cell(r, c + 3).value
                if v: metadata['course_name'] = str(v).strip()
            elif 'coursecode' in val_clean:
                v = sheet.cell(r, c + 1).value or sheet.cell(r, c + 2).value or sheet.cell(r, c + 3).value
                if v: metadata['course_code'] = str(v).strip()
            elif 'year&semester' in val_clean or 'yearandsemester' in val_clean or 'yearsemester' in val_clean:
                v = sheet.cell(r, c + 1).value or sheet.cell(r, c + 2).value or sheet.cell(r, c + 3).value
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
            elif ('university' in val_clean or 'college' in val_clean or 'deemed' in val_clean) and r <= 3:
                metadata['college_name'] = val

    # Extract PO/PSO mapping from 'Attainment of CO' sheet if present
    co_po_mapping = None
    if 'Attainment of CO' in wb.sheetnames:
        ws_co = wb['Attainment of CO']
        fac_val = ws_co['N6'].value or ws_co['M6'].value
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
                        if w is not None and str(w).strip() != '' and str(w).lower() != 'none':
                            try:
                                row_map[label] = int(w)
                            except (ValueError, TypeError):
                                try: row_map[label] = float(w)
                                except: row_map[label] = None
                        else:
                            row_map[label] = None
                    extracted_map[co_key] = row_map
            if len(extracted_map) == 5:
                co_po_mapping = extracted_map

    # ----------------------------------------------------
    # 2. Locate Student Table Header Row & Column Indexes
    # ----------------------------------------------------
    header_row_idx = 1
    for r in range(1, 15):
        row_vals = [str(sheet.cell(r, c).value or '').strip() for c in range(1, min(sheet.max_column + 1, 40))]
        for val in row_vals:
            v_clean = val.lower().replace(' ', '').replace('.', '').replace('-', '')
            if 'hallticket' in v_clean or 'rollno' in v_clean:
                header_row_idx = r
                break
        if header_row_idx > 1:
            break

    headers = {}
    for c in range(1, sheet.max_column + 1):
        v = sheet.cell(header_row_idx, c).value
        if v:
            headers[str(v).strip().lower().replace(' ', '').replace('.', '').replace('-', '')] = c

    col_htno = None
    col_name = None
    col_code = None
    col_course = None
    col_mid1 = None
    col_mid2 = None
    col_ppt = None
    col_see = None
    col_int = None
    col_ext = None

    for h, idx in headers.items():
        if h in ('hallticketno', 'rollno', 'hallticket', 'htno', 'roll', 'regno', 'registrationno'):
            col_htno = idx
        elif h in ('studentname', 'name', 'nameofthestudent', 'student'):
            col_name = idx
        elif h in ('coursecode', 'subcode', 'subjectcode', 'papercode'):
            col_code = idx
        elif h in ('coursename', 'subname', 'subjectname', 'subject', 'course'):
            col_course = idx
        elif h in ('midi', 'mid1', 'midterm1', 'midtermi', 'midexam1', 'midiexam'):
            col_mid1 = idx
        elif h in ('midii', 'mid2', 'midterm2', 'midtermii', 'midexam2', 'midiiexam'):
            col_mid2 = idx
        elif h in ('ppt', 'pptviva', 'viva', 'assignment'):
            col_ppt = idx
        elif h in ('endsemester', 'see', 'endsem', 'semesterend', 'endexam', 'parta'):
            col_see = idx
        elif h in ('int', 'internal', 'cie', 'totalinternal', 'continuousinternal'):
            col_int = idx
        elif h in ('ext', 'external'):
            col_ext = idx

    if col_htno is None:
        col_htno = headers.get('hallticketno', headers.get('rollno', headers.get('hallticket', 2)))

    # Fallback to column 10 if col_see is not mapped and standard summary sheet
    if col_see is None and 'endsemester' not in headers:
        col_see = headers.get('see', headers.get('endsem'))

    has_int_ext = (col_int is not None and (col_ext is not None or col_see is not None))
    if has_int_ext and col_ext is None:
        col_ext = col_see

    # ----------------------------------------------------
    # 3. Detect Question-Wise Columns (MID I, MID II, PPT, SEE)
    # ----------------------------------------------------
    mid1_start = None
    mid2_start = None
    ppt_start = None
    see_start = None

    for r in range(1, 14):
        for c in range(1, sheet.max_column + 1):
            v = str(sheet.cell(r, c).value or '').strip().lower().replace(' ', '')
            if 'midii' in v and 'exam' in v:
                mid2_start = c
            elif 'midi' in v and 'exam' in v:
                mid1_start = c
            elif 'ppt(' in v or v == 'ppt(10m)':
                ppt_start = c
            elif 'parta' in v or 'parta(50m)' in v:
                see_start = c

    # Fallback to standard MR25 column positions if not explicitly labeled
    if mid1_start is None and sheet.max_column >= 46:
        # Check cell K13 (col 11) == 4 and AO13 (col 41) == 10
        if sheet.cell(13, 11).value in (4, '4') and sheet.cell(13, 41).value in (10, '10'):
            mid1_start = 11
            mid2_start = 23
            ppt_start = 35
            see_start = 41

    has_question_marks = (
        mid1_start is not None and
        mid2_start is not None and
        ppt_start is not None and
        see_start is not None
    )

    # ----------------------------------------------------
    # 4. Extract Student Rows & Marks
    # ----------------------------------------------------
    students = []
    audit_logs = []
    start_data_row = 14 if has_question_marks else header_row_idx + 1
    selected_course_code = None

    for r in range(start_data_row, sheet.max_row + 1):
        # Multi-course filtering if sheet has course code column
        if col_code:
            row_code = str(sheet.cell(r, col_code).value or '').strip()
            row_course = str(sheet.cell(r, col_course).value or '').strip() if col_course else ''

            if target_course_code:
                if row_code.upper() != target_course_code.strip().upper():
                    continue
            elif target_course_name:
                if target_course_name.strip().upper() not in row_course.upper():
                    continue
            else:
                if selected_course_code is None and row_code:
                    selected_course_code = row_code.upper()
                    if not metadata.get('course_code'):
                        metadata['course_code'] = row_code
                    if row_course and not metadata.get('course_name'):
                        metadata['course_name'] = row_course
                if row_code.upper() != selected_course_code:
                    continue

        v_htno = sheet.cell(r, col_htno).value
        v_name = sheet.cell(r, col_name).value if col_name else ''
        if v_htno is None and not v_name:
            continue
        ht_str = str(v_htno or '').strip()
        if not ht_str or any(kw in ht_str.lower() for kw in ['total', 'average', 's.no', 'roll', 'hall', 'none', 'co1', 'co2', 'co3', 'co4', 'co5', 'course average']):
            continue
        # Ensure it contains a digit (valid student identifier)
        if not re.search(r'\d', ht_str):
            continue

        st_name = str(sheet.cell(r, col_name).value or '').strip() if col_name else ''

        if has_question_marks:
            m1_q = [clean_mark(sheet.cell(r, mid1_start + i).value) for i in range(11)]
            m2_q = [clean_mark(sheet.cell(r, mid2_start + i).value) for i in range(11)]
            ppt_q = [clean_mark(sheet.cell(r, ppt_start + i).value) for i in range(5)]
            see_q = [clean_mark(sheet.cell(r, see_start + i).value) for i in range(5)]

            m1_tot = sum(m1_q)
            m2_tot = sum(m2_q)
            ppt_tot = sum(ppt_q)
            see_tot = sum(see_q)

            sum_m1 = clean_mark(sheet.cell(r, col_mid1).value) if col_mid1 else m1_tot
            sum_m2 = clean_mark(sheet.cell(r, col_mid2).value) if col_mid2 else m2_tot
            sum_ppt = clean_mark(sheet.cell(r, col_ppt).value) if col_ppt else ppt_tot
            sum_see = clean_mark(sheet.cell(r, col_see).value) if col_see else see_tot

            # Reconciliation: Question marks are authoritative ground truth
            if sum_m1 != m1_tot and sum_m1 > 0:
                audit_logs.append({
                    'student': ht_str,
                    'exam': 'MID-I',
                    'summary_value': sum_m1,
                    'question_sum': m1_tot,
                    'status': 'RECONCILED_TO_QUESTION_SUM',
                    'message': f"Student {ht_str} MID-I summary cell was {sum_m1}, but question marks sum to {m1_tot}. Authoritative question marks sum {m1_tot} used."
                })
            if sum_m2 != m2_tot and sum_m2 > 0:
                audit_logs.append({
                    'student': ht_str,
                    'exam': 'MID-II',
                    'summary_value': sum_m2,
                    'question_sum': m2_tot,
                    'status': 'RECONCILED_TO_QUESTION_SUM',
                    'message': f"Student {ht_str} MID-II summary cell was {sum_m2}, but question marks sum to {m2_tot}. Authoritative question marks sum {m2_tot} used."
                })
            if sum_see != see_tot and sum_see > 0:
                audit_logs.append({
                    'student': ht_str,
                    'exam': 'SEE',
                    'summary_value': sum_see,
                    'question_sum': see_tot,
                    'status': 'RECONCILED_TO_QUESTION_SUM',
                    'message': f"Student {ht_str} SEE summary cell was {sum_see}, but question marks sum to {see_tot}. Authoritative question marks sum {see_tot} used."
                })

            co_comp = compute_student_co_components(m1_q, m2_q, ppt_q, see_q)

            students.append({
                'sno': len(students) + 1,
                'hall_ticket_no': ht_str,
                'student_name': st_name,
                'mid1': m1_tot,
                'mid2': m2_tot,
                'ppt': ppt_tot,
                'see': see_tot,
                'mid1_raw': m1_tot,
                'mid2_raw': m2_tot,
                'ppt_raw': ppt_tot,
                'see_raw': see_tot,
                'mid1_q_wise': m1_q,
                'mid2_q_wise': m2_q,
                'ppt_q_wise': ppt_q,
                'see_q_wise': see_q,
                'co_mids': co_comp['mids'],
                'co_ppts': co_comp['ppts'],
                'co_sees': co_comp['sees'],
                'ts_list': co_comp['ts'],
                'aw_list': co_comp['aw'],
                'co1_ts': co_comp['ts'][0],
                'co2_ts': co_comp['ts'][1],
                'co3_ts': co_comp['ts'][2],
                'co4_ts': co_comp['ts'][3],
                'co5_ts': co_comp['ts'][4],
            })
        elif has_int_ext:
            int_raw = sheet.cell(r, col_int).value
            ext_raw = sheet.cell(r, col_ext).value

            int_val = clean_mark(int_raw)
            see_val = clean_mark(ext_raw)

            # Clamp to max 50 for MR25 Autonomous regulations
            int_val = max(0, min(int_val, 50))
            see_val = max(0, min(see_val, 50))

            # Decompose 50M Internal into 40M MID and 10M PPT
            mid_val = int(round((int_val / 50.0) * 40.0))
            ppt_val = max(0, int_val - mid_val)

            m1_val = mid_val
            m2_val = mid_val

            m1_q = distribute_mid1(m1_val)
            m2_q = distribute_mid2(m2_val)
            ppt_q = distribute_ppt(ppt_val)
            see_q = distribute_see(see_val)

            co_comp = compute_student_co_components(m1_q, m2_q, ppt_q, see_q)

            int_str = str(int_raw or '').strip().upper()
            ext_str = str(ext_raw or '').strip().upper()
            is_int_ab = int_str in ('AB', 'MP', 'ABSENT', 'MALPRACTICE')
            is_ext_ab = ext_str in ('AB', 'MP', 'ABSENT', 'MALPRACTICE')

            students.append({
                'sno': len(students) + 1,
                'hall_ticket_no': ht_str,
                'student_name': st_name,
                'mid1': m1_val,
                'mid2': m2_val,
                'ppt': ppt_val,
                'see': see_val,
                'mid1_raw': int_raw if is_int_ab else m1_val,
                'mid2_raw': int_raw if is_int_ab else m2_val,
                'ppt_raw': int_raw if is_int_ab else ppt_val,
                'see_raw': ext_raw if is_ext_ab else see_val,
                'mid1_q_wise': m1_q,
                'mid2_q_wise': m2_q,
                'ppt_q_wise': ppt_q,
                'see_q_wise': see_q,
                'co_mids': co_comp['mids'],
                'co_ppts': co_comp['ppts'],
                'co_sees': co_comp['sees'],
                'ts_list': co_comp['ts'],
                'aw_list': co_comp['aw'],
                'co1_ts': co_comp['ts'][0],
                'co2_ts': co_comp['ts'][1],
                'co3_ts': co_comp['ts'][2],
                'co4_ts': co_comp['ts'][3],
                'co5_ts': co_comp['ts'][4],
            })
        else:
            mid1_raw = sheet.cell(r, col_mid1).value if col_mid1 else 0
            mid2_raw = sheet.cell(r, col_mid2).value if col_mid2 else 0
            ppt_raw = sheet.cell(r, col_ppt).value if col_ppt else 10
            see_raw = sheet.cell(r, col_see).value if col_see else 0

            m1_val = clean_mark(mid1_raw)
            m2_val = clean_mark(mid2_raw)
            ppt_val = clean_mark(ppt_raw) if ppt_raw is not None else 10
            see_val = clean_mark(see_raw)

            m1_q = distribute_mid1(m1_val)
            m2_q = distribute_mid2(m2_val)
            ppt_q = distribute_ppt(ppt_val)
            see_q = distribute_see(see_val)

            co_comp = compute_student_co_components(m1_q, m2_q, ppt_q, see_q)

            students.append({
                'sno': len(students) + 1,
                'hall_ticket_no': ht_str,
                'student_name': st_name,
                'mid1': m1_val,
                'mid2': m2_val,
                'ppt': ppt_val,
                'see': see_val,
                'mid1_raw': mid1_raw if mid1_raw is not None else "AB",
                'mid2_raw': mid2_raw if mid2_raw is not None else "AB",
                'ppt_raw': ppt_raw if ppt_raw is not None else 10,
                'see_raw': see_raw if see_raw is not None else "AB",
                'mid1_q_wise': m1_q,
                'mid2_q_wise': m2_q,
                'ppt_q_wise': ppt_q,
                'see_q_wise': see_q,
                'co_mids': co_comp['mids'],
                'co_ppts': co_comp['ppts'],
                'co_sees': co_comp['sees'],
                'ts_list': co_comp['ts'],
                'aw_list': co_comp['aw'],
                'co1_ts': co_comp['ts'][0],
                'co2_ts': co_comp['ts'][1],
                'co3_ts': co_comp['ts'][2],
                'co4_ts': co_comp['ts'][3],
                'co5_ts': co_comp['ts'][4],
            })

    if len(students) == 0:
        raise ValueError(
            "No student records could be parsed from the 50-50 input sheet. "
            "Please ensure headers include 'Roll No', 'INT' & 'EXT' (or 'MID I', 'MID II', 'PPT', and 'End Semester')."
        )

    return {
        'students': students,
        'student_strength': len(students),
        'metadata': metadata,
        'has_question_marks': has_question_marks,
        'co_po_mapping': co_po_mapping,
        'audit_logs': audit_logs,
    }
