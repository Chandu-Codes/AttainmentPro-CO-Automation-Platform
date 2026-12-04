"""Excel report generator - creates the output workbook matching institutional format."""
import re
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import column_index_from_string, get_column_letter
import apps.core.excel_utils

# Shared style constants
THIN = Side(style='thin')
ALL_BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FONT_HEADER = Font(name='Times New Roman', size=14, bold=True)
FONT_SUB = Font(name='Times New Roman', size=11, bold=True)
FONT_CELL = Font(name='Times New Roman', size=11)
FONT_SMALL = Font(name='Times New Roman', size=10, bold=True)
FONT_SM_NORM = Font(name='Times New Roman', size=9)
CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)
LEFT = Alignment(horizontal='left', vertical='center', wrap_text=True)

def _apply_border_range(ws, min_row, max_row, min_col, max_col):
    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            ws.cell(row=r, column=c).border = ALL_BORDER

def _merge_and_set(ws, cell_range, value, font=FONT_SUB, alignment=CENTER):
    ws.merge_cells(cell_range)
    top_left = cell_range.split(':')[0]
    cell = ws[top_left]
    cell.value = value
    cell.font = font
    cell.alignment = alignment

def _col_idx(base_idx, has_student_names=True):
    if has_student_names or base_idx < 4:
        return base_idx
    return base_idx - 1


def _col_let(base_letter, has_student_names=True):
    if has_student_names:
        return base_letter
    idx = column_index_from_string(base_letter)
    return get_column_letter(_col_idx(idx, False))


def _shift_coord(coord, has_student_names=True):
    if has_student_names:
        return coord
    m = re.match(r'^([A-Z]+)(\d+)$', coord)
    if not m:
        return coord
    return f"{_col_let(m.group(1), False)}{m.group(2)}"


def _rng(base_rng, has_student_names=True):
    if has_student_names:
        return base_rng
    return ':'.join(_shift_coord(p, False) for p in base_rng.split(':'))


def _f(formula_str, has_student_names=True):
    if has_student_names:
        return formula_str
    return re.sub(r'(?<!\$)\b([A-Z]{1,2})(\d+)\b', lambda m: f"{_col_let(m.group(1), False)}{m.group(2)}", formula_str)


def build_sheet1_headers(ws, config, has_student_names=True):
    """Build the institutional header rows 1-13 on Sheet '1' matching AC Machines format exactly."""
    max_table_col = 69 if has_student_names else 68

    ws.row_dimensions[1].height = 20.25
    for r in [2, 3, 4]:
        ws.row_dimensions[r].height = 15.75
    ws.row_dimensions[5].height = 14.4
    ws.row_dimensions[6].height = 14.4
    ws.row_dimensions[7].height = 13.5
    ws.row_dimensions[8].height = 15.75
    ws.row_dimensions[9].height = 18.75
    ws.row_dimensions[10].height = 24.0
    ws.row_dimensions[11].height = 14.25
    ws.row_dimensions[12].height = 9.75
    ws.row_dimensions[13].height = 14.4

    col_widths = {
        'A': 5.56, 'B': 13.56, 'C': 37.11, 'D': 8.0, 'E': 13.0, 'F': 13.0, 'G': 8.56, 'H': 8.0, 'I': 9.33,
        'J': 8.11, 'K': 8.44, 'L': 10.0, 'M': 5.0, 'N': 5.44, 'O': 5.0, 'P': 4.44, 'Q': 6.11, 'R': 5.66,
        'S': 13.0, 'T': 5.0, 'U': 13.0, 'V': 6.66, 'W': 8.56, 'X': 9.66, 'Y': 4.56, 'Z': 4.44, 'AA': 5.33,
        'AB': 5.0, 'AC': 4.56, 'AD': 7.0, 'AE': 6.89, 'AF': 6.44, 'AG': 5.0, 'AH': 13.0, 'AI': 13.0,
        'AJ': 13.0, 'AK': 6.11, 'AL': 5.89, 'AM': 6.44, 'AN': 6.56, 'AO': 13.0, 'AP': 6.33, 'AQ': 6.11,
        'AR': 13.0, 'AS': 13.0, 'AT': 13.0, 'AU': 13.0, 'AV': 13.0, 'AW': 13.0, 'AX': 13.0, 'AY': 13.0,
        'AZ': 6.56, 'BA': 6.66, 'BB': 6.56, 'BC': 6.66, 'BD': 6.44, 'BE': 4.89, 'BF': 4.56, 'BG': 4.89,
        'BH': 6.0, 'BI': 5.0, 'BJ': 13.0, 'BK': 4.66, 'BL': 6.0, 'BM': 4.89, 'BN': 4.66, 'BO': 13.0,
        'BP': 6.0, 'BQ': 5.56
    }
    for letter, w in col_widths.items():
        if not has_student_names and letter == 'C':
            continue
        actual_letter = _col_let(letter, has_student_names)
        actual_w = 10.5 if (not has_student_names and letter == 'D') else w
        ws.column_dimensions[actual_letter].width = actual_w

    # Header Rows 1 to 4 (No borders around empty cells, clean text)
    college_name = config.college_name or 'MALLA REDDY ENGINEERING COLLEGE (AUTONOMOUS)'
    college_addr = getattr(config, 'college_address', '') or 'Maisammaguda, Dhulappally (via), Kompally (PO), Secunderabad -500100'
    _merge_and_set(ws, _rng('A1:BQ1', has_student_names), college_name, FONT_HEADER)
    _merge_and_set(ws, _rng('A2:BQ2', has_student_names), college_addr, Font(name='Times New Roman', size=11))
    _merge_and_set(ws, _rng('A3:BQ3', has_student_names), config.department or 'Department of Electrical and Electronics Engineering', FONT_SUB)
    _merge_and_set(ws, _rng('A4:BQ4', has_student_names), config.regulation or 'MR22 Regulations', FONT_SUB)

    # Metadata Rows 5 to 7 (keep E5:H6 and I5:I6 in exact fixed columns; merge C:D if unnamed)
    _merge_and_set(ws, 'A5:B5', 'Name of the Course:', FONT_SUB, LEFT)
    if has_student_names:
        ws['C5'] = config.course_name
        ws['C5'].font = FONT_SUB
        ws['C5'].alignment = LEFT
        ws['C5'].border = ALL_BORDER
    else:
        _merge_and_set(ws, 'C5:D5', config.course_name, FONT_SUB, LEFT)
        _apply_border_range(ws, 5, 5, 3, 4)

    _merge_and_set(ws, 'E5:H5', 'Total Number of Students:', FONT_SUB, LEFT)
    ws['I5'] = config.total_students
    ws['I5'].font = FONT_SUB
    ws['I5'].alignment = CENTER
    ws['I5'].border = ALL_BORDER

    _merge_and_set(ws, 'A6:B6', 'Course Code:', FONT_SUB, LEFT)
    if has_student_names:
        ws['C6'] = config.course_code
        ws['C6'].font = FONT_SUB
        ws['C6'].alignment = LEFT
        ws['C6'].border = ALL_BORDER
    else:
        _merge_and_set(ws, 'C6:D6', config.course_code, FONT_SUB, LEFT)
        _apply_border_range(ws, 6, 6, 3, 4)

    _merge_and_set(ws, 'E6:H6', 'Academic Year: ', FONT_SUB, LEFT)
    ws['I6'] = config.academic_year
    ws['I6'].font = FONT_SUB
    ws['I6'].alignment = CENTER
    ws['I6'].border = ALL_BORDER

    _merge_and_set(ws, 'A7:B7', 'Year & Semester:', FONT_SUB, LEFT)
    if has_student_names:
        ws['C7'] = config.year_semester
        ws['C7'].font = FONT_SUB
        ws['C7'].alignment = LEFT
        ws['C7'].border = ALL_BORDER
    else:
        _merge_and_set(ws, 'C7:D7', config.year_semester, FONT_SUB, LEFT)
        _apply_border_range(ws, 7, 7, 3, 4)

    # Apply borders to merged label ranges (A5:B5, E5:H5, A6:B6, E6:H6, A7:B7)
    _apply_border_range(ws, 5, 5, 1, 2)  # A5:B5
    _apply_border_range(ws, 5, 5, 5, 8)  # E5:H5
    _apply_border_range(ws, 6, 6, 1, 2)  # A6:B6
    _apply_border_range(ws, 6, 6, 5, 8)  # E6:H6
    _apply_border_range(ws, 7, 7, 1, 2)  # A7:B7

    # Section Headers (Row 8)
    _merge_and_set(ws, _rng('J8:AG8', has_student_names), 'Continuous Internal Evaluation (CIE)', FONT_SMALL)
    _merge_and_set(ws, _rng('AH8:AR8', has_student_names), 'Semester End Examination (SEE)', FONT_SMALL)
    _merge_and_set(ws, _rng('AX8:BA8', has_student_names), 'CO1', FONT_SMALL)
    _merge_and_set(ws, _rng('BB8:BE8', has_student_names), 'CO2', FONT_SMALL)
    _merge_and_set(ws, _rng('BF8:BI8', has_student_names), 'CO3', FONT_SMALL)
    _merge_and_set(ws, _rng('BJ8:BM8', has_student_names), 'CO4', FONT_SMALL)
    _merge_and_set(ws, _rng('BN8:BQ8', has_student_names), 'CO5', FONT_SMALL)

    # Column group headers (Rows 9-12)
    headers_9_12 = [
        ('A', 'S. No'), ('B', 'Hall Ticket.No'),
    ]
    if has_student_names:
        headers_9_12.append(('C', 'Student Name'))
    headers_9_12.extend([
        ('D', 'MID I'), ('E', 'MID II'), ('F', 'Average of Mids'),
        ('G', 'PPT Presentation (05)'), ('H', 'Total Internal (40)'), ('I', 'End Semester (60)')
    ])
    for base_col, label in headers_9_12:
        col = _col_let(base_col, has_student_names)
        _merge_and_set(ws, f'{col}9:{col}12', label, FONT_SMALL)

    # Sub-headers CIE (Rows 9-10)
    _merge_and_set(ws, _rng('J9:T9', has_student_names), 'MID I Examination (35)', FONT_SMALL)
    _merge_and_set(ws, _rng('U9:U12', has_student_names), 'TM', FONT_SMALL)
    _merge_and_set(ws, _rng('J10:L10', has_student_names), 'Objective (10 M)', FONT_SMALL)
    _merge_and_set(ws, _rng('M10:Q10', has_student_names), 'Subjective (20 M)', FONT_SMALL)
    _merge_and_set(ws, _rng('R10:T10', has_student_names), 'Assignment (5M)  ', FONT_SMALL)

    _merge_and_set(ws, _rng('V9:AF9', has_student_names), 'MID II Examination (35)', FONT_SMALL)
    _merge_and_set(ws, _rng('AG9:AG12', has_student_names), 'TM', FONT_SMALL)
    _merge_and_set(ws, _rng('V10:X10', has_student_names), 'Objective (10 M)', FONT_SMALL)
    _merge_and_set(ws, _rng('Y10:AC10', has_student_names), 'Subjective (20 M)', FONT_SMALL)
    _merge_and_set(ws, _rng('AD10:AF10', has_student_names), 'Assignment (5M)  ', FONT_SMALL)

    # Sub-headers SEE (Rows 9-10)
    _merge_and_set(ws, _rng('AH9:AL10', has_student_names), 'PART A (10 M)', FONT_SMALL)
    _merge_and_set(ws, _rng('AM9:AQ10', has_student_names), 'PART B (50 M)', FONT_SMALL)
    _merge_and_set(ws, _rng('AR9:AR12', has_student_names), 'TM', FONT_SMALL)
    _merge_and_set(ws, _rng('AS9:AW10', has_student_names), 'PPT Viva (05)', FONT_SMALL)

    # Sub-headers COs (Rows 9-12)
    co_cols = ['AX', 'AY', 'AZ', 'BA', 'BB', 'BC', 'BD', 'BE', 'BF', 'BG', 'BH', 'BI', 'BJ', 'BK', 'BL', 'BM', 'BN', 'BO', 'BP', 'BQ']
    labels = ['MID', 'SEE', 'TS', 'AW'] * 5
    for base_col, label in zip(co_cols, labels):
        col = _col_let(base_col, has_student_names)
        _merge_and_set(ws, f'{col}9:{col}12', label, FONT_SMALL)

    # Row 11 & 12 Question & CO Labels
    q_labels_11 = {
        'J': 'Q1to 8', 'K': 'Q9 to 16', 'L': 'Q17 to 20', 'M': 'Q1', 'N': 'Q2', 'O': 'Q3', 'P': 'Q4', 'Q': 'Q5', 'R': '1,2', 'S': '3,4', 'T': 5,
        'V': 'Q1to 4', 'W': 'Q5 to 12', 'X': 'Q13 to 20', 'Y': 'Q1', 'Z': 'Q2', 'AA': 'Q3', 'AB': 'Q4', 'AC': 'Q5', 'AD': 1, 'AE': '2,3', 'AF': '4,5',
        'AH': 'Q1,2', 'AI': 'Q3,4', 'AJ': 'Q5,6', 'AK': 'Q7,8', 'AL': 'Q9,10',
        'AM': 'Q11', 'AN': 'Q12', 'AO': 'Q13', 'AP': 'Q14', 'AQ': 'Q15',
    }
    for base_col, val in q_labels_11.items():
        col = _col_let(base_col, has_student_names)
        cell = ws[f'{col}11']
        cell.value = val
        cell.font = FONT_SMALL
        cell.alignment = CENTER

    # PPT Viva CO headers merged AS11:AS12, etc.
    for base_col, co_name in [('AS', 'C01'), ('AT', 'C02'), ('AU', 'C03'), ('AV', 'C04'), ('AW', 'C05')]:
        col_l = _col_let(base_col, has_student_names)
        _merge_and_set(ws, f'{col_l}11:{col_l}12', co_name, FONT_SMALL)

    co_labels_12 = {
        'J': 'C01', 'K': 'C02', 'L': 'C03', 'M': 'C01', 'N': 'C01', 'O': 'C02', 'P': 'C02', 'Q': 'C03', 'R': 'C01', 'S': 'C02', 'T': 'C03',
        'V': 'C03', 'W': 'C04', 'X': 'C05', 'Y': 'C03', 'Z': 'C04', 'AA': 'C04', 'AB': 'C05', 'AC': 'C05', 'AD': 'C03', 'AE': 'C04', 'AF': 'C05',
        'AH': 'C01', 'AI': 'C02', 'AJ': 'C03', 'AK': 'CO4', 'AL': 'CO5',
        'AM': 'C01', 'AN': 'C02', 'AO': 'C03', 'AP': 'CO4', 'AQ': 'CO5',
    }
    for base_col, val in co_labels_12.items():
        col = _col_let(base_col, has_student_names)
        cell = ws[f'{col}12']
        cell.value = val
        cell.font = FONT_SMALL
        cell.alignment = CENTER

    # Row 13 Max marks
    max_marks_13 = {
        'D': 35, 'E': 35, 'F': 35, 'G': 5, 'H': 40, 'I': 60,
        'J': 4, 'K': 4, 'L': 2, 'M': 4, 'N': 4, 'O': 4, 'P': 4, 'Q': 4, 'R': 2, 'S': 2, 'T': 1,
        'U': '=J13+K13+L13+M13+N13+O13+P13+Q13+R13+S13+T13',
        'V': 2, 'W': 4, 'X': 4, 'Y': 4, 'Z': 4, 'AA': 4, 'AB': 4, 'AC': 4, 'AD': 1, 'AE': 2, 'AF': 2,
        'AG': '=SUM(V13:AF13)',
        'AH': 2, 'AI': 2, 'AJ': 2, 'AK': 2, 'AL': 2,
        'AM': 10, 'AN': 10, 'AO': 10, 'AP': 10, 'AQ': 10,
        'AR': 60,
        'AS': 1, 'AT': 1, 'AU': 1, 'AV': 1, 'AW': 1,
        'AX': 15, 'AY': 12, 'AZ': 100, 'BA': '=IF((AZ13>=60),3,IF(AND(AZ13<60,AZ13>=50),2,IF(AZ13<50,1)))',
        'BB': 15, 'BC': 12, 'BD': 100, 'BE': '=IF((BD13>=60),3,IF(AND(BD13<60,BD13>=50),2,IF(BD13<50,1)))',
        'BF': 15, 'BG': 12, 'BH': 100, 'BI': '=IF((BH13>=60),3,IF(AND(BH13<60,BH13>=50),2,IF(BH13<50,1)))',
        'BJ': 15, 'BK': 12, 'BL': 100, 'BM': '=IF((BL13>=60),3,IF(AND(BL13<60,BL13>=50),2,IF(BL13<50,1)))',
        'BN': 15, 'BO': 12, 'BP': 100, 'BQ': '=IF((BP13>=60),3,IF(AND(BP13<60,BP13>=50),2,IF(BP13<50,1)))',
    }
    for base_col, val in max_marks_13.items():
        col = _col_let(base_col, has_student_names)
        cell = ws[f'{col}13']
        cell.value = _f(val, has_student_names) if isinstance(val, str) and val.startswith('=') else val
        cell.font = FONT_SMALL
        cell.alignment = CENTER

    # Cache row 13 formula values for Protected View
    cache = getattr(ws, '_formula_values', None)
    if cache is not None:
        cache[_shift_coord('U13', has_student_names)] = 35
        cache[_shift_coord('AG13', has_student_names)] = 35
        cache[_shift_coord('BA13', has_student_names)] = 3
        cache[_shift_coord('BE13', has_student_names)] = 3
        cache[_shift_coord('BI13', has_student_names)] = 3
        cache[_shift_coord('BM13', has_student_names)] = 3
        cache[_shift_coord('BQ13', has_student_names)] = 3

    # Apply borders across the full table headers (Rows 8 to 13, Cols 1 to max_table_col)
    _apply_border_range(ws, 8, 13, 1, max_table_col)

