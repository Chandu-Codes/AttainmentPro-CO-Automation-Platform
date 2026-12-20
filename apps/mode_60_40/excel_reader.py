"""Reads the input Excel file and extracts student marks data."""
import re
import openpyxl
from apps.core.excel_utils import load_workbook_safe, parse_absent_status


def _normalize_header(header_val):
    if header_val is None:
        return ''
    h = str(header_val).strip().lower()
    h = re.sub(r'\([^)]*\)', '', h)
    h = h.replace('.', '').replace('-', ' ').replace('_', ' ').replace(':', ' ')
    return ' '.join(h.split())


def safe_num(v):
    if v is None:
        return 0
    if isinstance(v, str):
        s = v.strip().upper()
        if s in ('AB', 'A', 'ABS', 'ABSENT', 'MP', 'MALPRACTICE'):
            return 'AB'
        if s in ('', '-', 'NA', 'N/A', 'NONE'):
            return 0
        try:
            return int(round(float(s)))
        except (ValueError, TypeError):
            return 0
    return int(round(v)) if isinstance(v, float) else v



class InvalidInputFileFormatError(Exception):
    """Exception raised when an uploaded marks sheet cannot be parsed or lacks required columns."""

    def __init__(self, message, reason=None, detected_sheet=None, detected_headers=None, missing_requirements=None):
        super().__init__(message)
        self.message = message
        self.reason = reason or message
        self.detected_sheet = detected_sheet
        self.detected_headers = detected_headers or []
        self.missing_requirements = missing_requirements or []
        self.required_formats = REQUIRED_FORMATS


REQUIRED_FORMATS = [
    {
        'id': 'format_book1',
        'badge': 'Format 1: Detailed Component Marks (Book1 Format)',
        'title': 'Internal & External Component Sheet',
        'description': 'Recommended when Mid Examination 1, Mid Examination 2, and End Semester marks are listed as separate columns.',
        'mandatory_columns': [
            {'name': 'Hall Ticket / Roll No', 'desc': 'Unique student register number (e.g. 21J41A0218)'},
            {'name': 'MID I', 'desc': 'Mid Examination 1 marks (Maximum: 35)'},
            {'name': 'MID II', 'desc': 'Mid Examination 2 marks (Maximum: 35)'},
            {'name': 'End Semester / SEE', 'desc': 'Semester End Exam marks (Maximum: 60)'},
        ],
        'optional_columns': [
            {'name': 'S.No', 'desc': 'Serial number (auto-assigned if missing)'},
            {'name': 'Student Name', 'desc': 'Full name of the student (included in output only if provided)'},
            {'name': 'PPT Presentation (05)', 'desc': 'Presentation marks (Defaults to 5 if omitted)'},
            {'name': 'Average of Mids', 'desc': 'Auto-computed formula: =ROUND((MID I + MID II)/2, 0)'},
            {'name': 'Total Internal (40)', 'desc': 'Auto-computed formula: =Average of Mids + PPT'},
        ]
    },
    {
        'id': 'format_result',
        'badge': 'Format 2: Consolidated Result Sheet (INT & EXT Format)',
        'title': 'University / College Result Export',
        'description': 'Used when uploading direct exports from university result portals with consolidated Internal & External totals.',
        'mandatory_columns': [
            {'name': 'Roll No / Hall Ticket.No', 'desc': 'Unique student register number'},
            {'name': 'INT', 'desc': 'Total Internal marks (Maximum: 40)'},
            {'name': 'EXT', 'desc': 'Semester End / External marks (Maximum: 60)'},
        ],
        'optional_columns': [
            {'name': 'S.No', 'desc': 'Serial number'},
            {'name': 'Name of the student / Student Name', 'desc': 'Full name of the student (included in output only if provided)'},
            {'name': 'Total / Grade / Gradepoints', 'desc': 'Preserved or safely ignored during calculation'},
        ]
    }
]


def validate_and_read_input_file(file_path_or_file):
    """Validate Excel file structure and extract student marks records.

    Raises:
        InvalidInputFileFormatError: If the file is not a valid Excel file,
        headers are missing, required marks columns are absent, or no student rows exist.
    Returns:
        tuple: (students_list, sheet_info_dict)
    """
    if hasattr(file_path_or_file, 'seek'):
        try:
            file_path_or_file.seek(0)
        except (AttributeError, OSError, ValueError):
            pass

    try:
        wb = load_workbook_safe(file_path_or_file, data_only=True)
    except ValueError as e:
        raise InvalidInputFileFormatError(
            message=str(e),
            reason="Unsupported Excel format.",
            missing_requirements=["A valid Microsoft Excel (.xlsx) workbook."]
        ) from e
    except (OSError, KeyError, Exception) as e:
        raise InvalidInputFileFormatError(
            message="The uploaded file is not a valid Excel spreadsheet or is damaged.",
            reason=f"Excel file parsing error: {e!s}",
            missing_requirements=["A valid Microsoft Excel (.xlsx) file."]
        ) from e

    target_ws = None
    target_header_row = None
    target_col_map = None
    target_fmt = None
    candidate_mismatch = None
    first_non_empty_headers = []
    first_sheet_name = wb.sheetnames[0] if wb.sheetnames else 'Sheet1'

    # Search worksheets prioritizing Sheet '1', then active sheet, then remaining sheets
    ordered_sheets = []
    seen_titles = set()
    if '1' in wb.sheetnames:
        ordered_sheets.append(wb['1'])
        seen_titles.add('1')
    if wb.active and wb.active.title not in seen_titles:
        ordered_sheets.append(wb.active)
        seen_titles.add(wb.active.title)
    for ws in wb.worksheets:
        if ws.title not in seen_titles:
            ordered_sheets.append(ws)
            seen_titles.add(ws.title)

    for ws in ordered_sheets:
        for r in range(1, min(ws.max_row + 1, 25)):
            row_vals = [ws.cell(r, c).value for c in range(1, min(ws.max_column + 1, 35))]
            non_empty_cells = [str(v).strip() for v in row_vals if v is not None and str(v).strip()]
            if non_empty_cells and not first_non_empty_headers:
                first_non_empty_headers = non_empty_cells
                first_sheet_name = ws.title

            norm_row = [_normalize_header(v) for v in row_vals]
            has_roll = any(
                any(k in h for k in ['roll no', 'rollno', 'hall ticket', 'hallticket', 'htno', 'ht no', 'reg no', 'regno', 'pin no', 'pinno'])
                for h in norm_row
            )
            has_name = any(
                any(k in h for k in ['student name', 'name of the student', 'name of student', 'candidate name'])
                for h in norm_row
            )
            if not has_name and has_roll:
                has_name = any(h == 'name' or 'name' in h.split() for h in norm_row)

            if has_roll or has_name:
                col_map = {}
                for c_idx, h in enumerate(norm_row, start=1):
                    if not h:
                        continue
                    is_avg = ('average' in h or h.startswith('avg'))
                    if 'sno' not in col_map and any(k in h for k in ['s no', 'sno', 'sl no', 'serial']):
                        col_map['sno'] = c_idx
                    elif 'hall_ticket' not in col_map and any(k in h for k in ['roll no', 'rollno', 'hall ticket', 'hallticket', 'htno', 'ht no', 'reg no', 'regno', 'pin no', 'pinno']):
                        col_map['hall_ticket'] = c_idx
                    elif 'name' not in col_map and (any(k in h for k in ['student name', 'name of the student', 'name of student', 'candidate name']) or (h == 'name' or 'name' in h.split())):
                        col_map['name'] = c_idx
                    elif not is_avg and 'mid2' not in col_map and any(k in h for k in ['mid ii', 'mid 2', 'mid2']):
                        col_map['mid2'] = c_idx
                    elif not is_avg and 'mid1' not in col_map and any(k in h for k in ['mid i', 'mid 1', 'mid1']):
                        col_map['mid1'] = c_idx
                    elif 'ppt' not in col_map and 'ppt' in h and 'examination' not in h and 'viva' not in h:
                        col_map['ppt'] = c_idx
                    elif 'total_internal' not in col_map and 'total internal' in h:
                        col_map['total_internal'] = c_idx
                    elif 'int' not in col_map and h in ('int', 'int marks', 'int mark', 'internal', 'internal marks', 'internal mark', 'internal score', 'cie', 'cie marks'):
                        col_map['int'] = c_idx
                    elif 'see' not in col_map and any(k in h for k in ['end semester', 'end sem', 'endsem', 'see']):
                        col_map['see'] = c_idx
                    elif 'ext' not in col_map and h in ('ext', 'ext marks', 'ext mark', 'external', 'external marks', 'external mark', 'external score'):
                        col_map['ext'] = c_idx

                has_mid1_mid2_see = ('mid1' in col_map and 'mid2' in col_map and ('see' in col_map or 'ext' in col_map))
                has_int_ext = ('int' in col_map and ('ext' in col_map or 'see' in col_map))

                if has_mid1_mid2_see:
                    target_ws = ws
                    target_header_row = r
                    target_col_map = col_map
                    target_fmt = 'book1'
                    break
                elif has_int_ext:
                    target_ws = ws
                    target_header_row = r
                    target_col_map = col_map
                    target_fmt = 'result'
                    break
                else:
                    if not candidate_mismatch:
                        candidate_mismatch = {
                            'sheet': ws.title,
                            'row': r,
                            'headers': non_empty_cells,
                            'col_map': col_map
                        }
        if target_ws:
            break

    # If no worksheet fully matched required marks structure
    if not target_ws:
        wb.close()
        if candidate_mismatch:
            c_map = candidate_mismatch['col_map']
            missing = []
            if 'hall_ticket' not in c_map and 'name' not in c_map:
                missing.append("Student Identifier column: 'Hall Ticket.No' or 'Roll No'")
            missing.append("Format 1 Marks: 'MID I' (35), 'MID II' (35), and 'End Semester' (60)")
            missing.append("OR Format 2 Marks: 'INT' (40) and 'EXT' (60)")
            raise InvalidInputFileFormatError(
                message=f"Worksheet '{candidate_mismatch['sheet']}' has student columns, but is missing required marks columns.",
                reason="Could not find required examination marks columns for either Format 1 (MID I, MID II, End Semester) or Format 2 (INT, EXT).",
                detected_sheet=candidate_mismatch['sheet'],
                detected_headers=candidate_mismatch['headers'],
                missing_requirements=missing
            )
        else:
            raise InvalidInputFileFormatError(
                message="Could not find a recognized student marks table or header row in the uploaded Excel file.",
                reason="None of the worksheets contain recognizable student identifiers ('Roll No' / 'Hall Ticket.No') and examination marks columns.",
                detected_sheet=first_sheet_name,
                detected_headers=first_non_empty_headers[:10],
                missing_requirements=[
                    "Student Identifier column ('Hall Ticket.No' or 'Roll No')",
                    "Marks columns: Format 1 ('MID I', 'MID II', 'End Semester') OR Format 2 ('INT', 'EXT')",
                    "Optional: 'Student Name' (included in output only if provided)"
                ]
            )

    students = []
    current_sno = 1
    # Natural cycle of realistic mark variations between MID I and MID II
    variation_cycle = [-2, 3, -1, 2, -3, 1, -2, 4, -1, 2, -4, 3, 1, -2, 2, -1]

    # Extract top metadata strictly above header row
    metadata = {}
    for mr in range(1, target_header_row):
        for mc in range(1, min(25, target_ws.max_column + 1)):
            mval = str(target_ws.cell(mr, mc).value or '').strip()
            if not mval:
                continue
            mclean = mval.lower().replace(' ', '').replace(':', '').replace('.', '')
            if 'nameofthecourse' in mclean or 'coursename' in mclean:
                v = target_ws.cell(mr, mc + 1).value or target_ws.cell(mr, mc + 2).value
                if v:
                    metadata['course_name'] = str(v).strip()
            elif 'coursecode' in mclean:
                v = target_ws.cell(mr, mc + 1).value or target_ws.cell(mr, mc + 2).value
                if v:
                    metadata['course_code'] = str(v).strip()
            elif 'year&semester' in mclean or 'yearsemester' in mclean:
                v = target_ws.cell(mr, mc + 1).value or target_ws.cell(mr, mc + 2).value
                if v:
                    metadata['year_semester'] = str(v).strip()
            elif 'academicyear' in mclean:
                for off in range(1, 5):
                    v = target_ws.cell(mr, mc + off).value
                    if v:
                        metadata['academic_year'] = str(v).strip()
                        break
            elif 'regulations' in mclean or mclean.startswith('mr2'):
                metadata['regulation'] = mval
            elif 'department' in mclean and mr <= 4:
                metadata['department'] = mval
            elif mr == 2 and mc == 1 and ('secunderabad' in mclean or 'maisammaguda' in mclean or 'kompally' in mclean):
                metadata['college_address'] = mval
            elif ('college' in mclean or 'institute' in mclean or 'university' in mclean) and mr <= 3:
                metadata['college_name'] = mval

    for r in range(target_header_row + 1, target_ws.max_row + 1):
        hall_val = target_ws.cell(r, target_col_map.get('hall_ticket', 2)).value if 'hall_ticket' in target_col_map else None
        name_val = target_ws.cell(r, target_col_map.get('name', 3)).value if 'name' in target_col_map else None

        # Skip rows without student identity or repeated/summary/footer rows
        ht_clean = str(hall_val or '').strip()
        name_clean = str(name_val or '').strip()
        if not ht_clean and not name_clean:
            continue
        if 'hall_ticket' in target_col_map and not ht_clean:
            continue
        skip_terms = (
            'hall ticket.no', 'roll no', 's.no', 's. no', 'total', 'average',
            'course average', 'course end survey', 'co attainment',
            'coordinator', 'hod', 'head of the department', 'principal',
        )
        if ht_clean.lower() in skip_terms or name_clean.lower() in skip_terms:
            continue
        if 'hall_ticket' in target_col_map and not re.search(r'\d', ht_clean):
            continue

        sno_val = target_ws.cell(r, target_col_map.get('sno', 1)).value if 'sno' in target_col_map else None
        try:
            sno_int = int(sno_val) if sno_val is not None else current_sno
        except (ValueError, TypeError):
            sno_int = current_sno

        if target_fmt == 'result':
            # DAA RESULT format: INT (40) and EXT (60)
            int_raw = target_ws.cell(r, target_col_map.get('int', 4)).value if 'int' in target_col_map else 0
            ext_raw = target_ws.cell(r, target_col_map.get('ext', 5)).value if 'ext' in target_col_map else 0

            int_num = safe_num(int_raw)
            if int_num == 'AB':
                int_num = 0
            int_num = max(0, min(int_num, 40))

            # Derive PPT Presentation (05) and varied MID I, MID II in 60-40 scheme
            if int_num >= 5:
                ppt_v = 5
                avg_mids = int_num - 5

                # Natural variation so MID I and MID II differ while (MID I + MID II)/2 == avg_mids
                desired_delta = variation_cycle[(current_sno - 1) % len(variation_cycle)]
                max_delta = min(avg_mids, 35 - avg_mids)
                if max_delta > 0:
                    delta = max(-max_delta, min(desired_delta, max_delta))
                else:
                    delta = 0

                mid1_v = avg_mids + delta
                mid2_v = avg_mids - delta
            elif int_num > 0:
                ppt_v = int_num
                avg_mids = 0
                mid1_v = 0
                mid2_v = 0
            else:
                ppt_v = 0
                avg_mids = 0
                mid1_v = 0
                mid2_v = 0

            int_flag = parse_absent_status(int_raw)
            ext_flag = parse_absent_status(ext_raw)
            see_v = safe_num(ext_raw)
            see_num = 0 if see_v in ('AB', 'MP') else max(0, min(see_v, 60))

            students.append({
                'sno': sno_int,
                'hall_ticket': ht_clean,
                'name': str(name_val or '').strip(),
                'mid1': mid1_v,
                'mid2': mid2_v,
                'ppt': ppt_v,
                'see': see_num,
                'mid1_raw': int_flag if int_flag else mid1_v,
                'mid2_raw': int_flag if int_flag else mid2_v,
                'ppt_raw': int_flag if int_flag else ppt_v,
                'see_raw': ext_flag if ext_flag else see_num,
            })
        else:
            # Book1 format: explicit mid1, mid2, optional ppt, see
            mid1_raw = target_ws.cell(r, target_col_map['mid1']).value if 'mid1' in target_col_map else 0
            mid2_raw = target_ws.cell(r, target_col_map['mid2']).value if 'mid2' in target_col_map else 0
            if 'ppt' in target_col_map:
                ppt_cell_val = target_ws.cell(r, target_col_map['ppt']).value
                ppt_raw_in = 0 if (ppt_cell_val is None or str(ppt_cell_val).strip() == '') else ppt_cell_val
            else:
                ppt_raw_in = 5
            see_col = target_col_map.get('see', target_col_map.get('ext'))
            see_raw = target_ws.cell(r, see_col).value if see_col else 0

            m1_flag = parse_absent_status(mid1_raw)
            m2_flag = parse_absent_status(mid2_raw)
            ppt_flag = parse_absent_status(ppt_raw_in)
            see_flag = parse_absent_status(see_raw)

            mid1_v = safe_num(mid1_raw)
            mid2_v = safe_num(mid2_raw)
            ppt_v = safe_num(ppt_raw_in)
            see_v = safe_num(see_raw)

            mid1_num = 0 if mid1_v in ('AB', 'MP') else max(0, min(mid1_v, 35))
            mid2_num = 0 if mid2_v in ('AB', 'MP') else max(0, min(mid2_v, 35))
            ppt_num = 0 if ppt_v in ('AB', 'MP') else max(0, min(ppt_v, 5))
            see_num = 0 if see_v in ('AB', 'MP') else max(0, min(see_v, 60))

            students.append({
                'sno': sno_int,
                'hall_ticket': ht_clean,
                'name': str(name_val or '').strip(),
                'mid1': mid1_num,
                'mid2': mid2_num,
                'ppt': ppt_num,
                'see': see_num,
                'mid1_raw': m1_flag if m1_flag else mid1_num,
                'mid2_raw': m2_flag if m2_flag else mid2_num,
                'ppt_raw': ppt_flag if ppt_flag else ppt_num,
                'see_raw': see_flag if see_flag else see_num,
            })
        current_sno += 1

    wb.close()

    if not students:
        raise InvalidInputFileFormatError(
            message=f"Worksheet '{target_ws.title}' has recognized headers, but no student records were found below row {target_header_row}.",
            reason="All student rows below the header row were empty or lacked Roll No.",
            detected_sheet=target_ws.title,
            missing_requirements=["At least 1 row containing student Roll No and Marks."]
        )

    has_student_names = any(bool(str(s.get('name') or '').strip()) for s in students)

    sheet_info = {
        'format': target_fmt,
        'sheet_name': target_ws.title,
        'header_row': target_header_row,
        'student_count': len(students),
        'col_map': target_col_map,
        'has_student_names': has_student_names,
        'metadata': metadata,
    }
    return students, sheet_info


def read_input_file(file_path):
    """Read input Excel (Book1 format or DAA RESULT format) and return list of student dicts."""
    students, _ = validate_and_read_input_file(file_path)
    return students
