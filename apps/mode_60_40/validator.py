"""Independent Validation Engine for CO Attainment Excel Workbooks.

Performs rigorous cell-by-cell mathematical, structural, and formula validation
across generated reports, checking component totals, CO attainments, PO/PSO mappings,
and summary calculations.
"""
import openpyxl
from openpyxl.utils import get_column_letter
from .excel_writer import _col_idx, _col_let, _f, _shift_coord


def validate_workbook(excel_path, input_file=None, expected_students=None):
    """Validate a generated CO Attainment Excel workbook.

    Returns:
        dict: Complete validation metrics, status per check, cell counts, and issues list.
    """
    wb = openpyxl.load_workbook(excel_path, data_only=False)
    wb_val = openpyxl.load_workbook(excel_path, data_only=True)

    ws1 = wb['1']
    ws1_v = wb_val['1']

    has_sheet2 = 'Attainment of CO' in wb.sheetnames
    ws2 = wb['Attainment of CO'] if has_sheet2 else None
    ws2_v = wb_val['Attainment of CO'] if has_sheet2 else None

    # Detect student data range
    first_data_row = 14
    student_rows = []
    r = first_data_row
    while True:
        sno = ws1.cell(row=r, column=1).value
        htno = ws1.cell(row=r, column=2).value
        if sno is None and htno is None:
            break
        student_rows.append(r)
        r += 1

    num_students = len(student_rows)

    cells_checked = 0
    formula_errors = 0
    mismatches = []
    warnings = []

    error_tokens = ['#REF!', '#VALUE!', '#DIV/0!', '#N/A', '#NAME?']

    # Scan for formula errors across all cells in both sheets
    for ws in [ws1_v, ws2_v]:
        if not ws:
            continue
        for row in ws.iter_rows(values_only=False):
            for cell in row:
                cells_checked += 1
                if cell.value is not None and any(tok in str(cell.value) for tok in error_tokens):
                    formula_errors += 1
                    mismatches.append({
                        'cell': f'{ws.title}!{cell.coordinate}',
                        'issue': f'Formula error token detected: {cell.value}',
                        'type': 'FORMULA_ERROR'
                    })

    has_student_names = (str(ws1['C9'].value or '').strip().lower() == 'student name')

    # Read row 13 max marks
    mid1_maxes = [ws1.cell(row=13, column=_col_idx(c, has_student_names)).value or 4 for c in range(10, 21)]
    mid2_maxes = [ws1.cell(row=13, column=_col_idx(c, has_student_names)).value or 4 for c in range(22, 33)]
    see_maxes = [ws1.cell(row=13, column=_col_idx(c, has_student_names)).value or 2 for c in range(34, 44)]

    # 1. MID I Component Checks: SUM(J:T) == U == D
    mid1_pass = True
    u_col = _col_let('U', has_student_names)
    d_col = _col_let('D', has_student_names)
    for r in student_rows:
        u_val = ws1_v[f'{u_col}{r}'].value or 0
        d_val = ws1_v[f'{d_col}{r}'].value or 0
        comp_vals = [ws1_v.cell(row=r, column=_col_idx(c, has_student_names)).value or 0 for c in range(10, 21)]
        comp_sum = sum(comp_vals)

        # Check sum matches U and D
        if comp_sum != u_val or u_val != d_val:
            mid1_pass = False
            mismatches.append({
                'cell': f'{u_col}{r}',
                'expected': u_val,
                'actual': comp_sum,
                'issue': f'MID I component sum ({comp_sum}) != {u_col} ({u_val}) or {d_col} ({d_val})',
                'type': 'CALCULATION_ERROR'
            })

        # Check bounds
        for i, (v, mx) in enumerate(zip(comp_vals, mid1_maxes)):
            if v < 0 or v > mx:
                mid1_pass = False
                col_l = get_column_letter(_col_idx(10 + i, has_student_names))
                mismatches.append({
                    'cell': f'{col_l}{r}',
                    'expected': f'0..{mx}',
                    'actual': v,
                    'issue': f'MID I component mark {v} out of bounds (0..{mx})',
                    'type': 'CALCULATION_ERROR'
                })

    # 2. MID II Component Checks: SUM(V:AF) == AG == E
    mid2_pass = True
    ag_col = _col_let('AG', has_student_names)
    e_col = _col_let('E', has_student_names)
    for r in student_rows:
        ag_val = ws1_v[f'{ag_col}{r}'].value or 0
        e_val = ws1_v[f'{e_col}{r}'].value or 0
        comp_vals = [ws1_v.cell(row=r, column=_col_idx(c, has_student_names)).value or 0 for c in range(22, 33)]
        comp_sum = sum(comp_vals)

        if comp_sum != ag_val or ag_val != e_val:
            mid2_pass = False
            mismatches.append({
                'cell': f'{ag_col}{r}',
                'expected': ag_val,
                'actual': comp_sum,
                'issue': f'MID II component sum ({comp_sum}) != {ag_col} ({ag_val}) or {e_col} ({e_val})',
                'type': 'CALCULATION_ERROR'
            })

        for i, (v, mx) in enumerate(zip(comp_vals, mid2_maxes)):
            if v < 0 or v > mx:
                mid2_pass = False
                col_l = get_column_letter(_col_idx(22 + i, has_student_names))
                mismatches.append({
                    'cell': f'{col_l}{r}',
                    'expected': f'0..{mx}',
                    'actual': v,
                    'issue': f'MID II component mark {v} out of bounds (0..{mx})',
                    'type': 'CALCULATION_ERROR'
                })

    # 3. SEE Component Checks: SUM(AH:AQ) == AR == I (or 0 if AB)
    see_pass = True
    ar_col = _col_let('AR', has_student_names)
    i_col_idx = _col_idx(9, has_student_names)
    for r in student_rows:
        ar_val = ws1_v[f'{ar_col}{r}'].value or 0
        i_raw = ws1.cell(row=r, column=i_col_idx).value
        comp_vals = [ws1_v.cell(row=r, column=_col_idx(c, has_student_names)).value or 0 for c in range(34, 44)]
        comp_sum = sum(comp_vals)

        expected_see = 0 if (isinstance(i_raw, str) and i_raw.strip().upper() == 'AB') else (int(i_raw) if i_raw is not None else 0)

        if comp_sum != ar_val or ar_val != expected_see:
            see_pass = False
            mismatches.append({
                'cell': f'{ar_col}{r}',
                'expected': expected_see,
                'actual': comp_sum,
                'issue': f'SEE component sum ({comp_sum}) != {ar_col} ({ar_val}) or expected ({expected_see})',
                'type': 'CALCULATION_ERROR'
            })

        for i, (v, mx) in enumerate(zip(comp_vals, see_maxes)):
            if v < 0 or v > mx:
                see_pass = False
                col_l = get_column_letter(_col_idx(34 + i, has_student_names))
                mismatches.append({
                    'cell': f'{col_l}{r}',
                    'expected': f'0..{mx}',
                    'actual': v,
                    'issue': f'SEE component mark {v} out of bounds (0..{mx})',
                    'type': 'CALCULATION_ERROR'
                })

    # 4. Average Calculations: F == ROUND((D+E)/2, 0)
    avg_pass = True
    f_col = _col_let('F', has_student_names)
    for r in student_rows:
        formula = str(ws1[f'{f_col}{r}'].value)
        expected_f = _f(f'=ROUND((D{r}+E{r})/2,0)', has_student_names)
        if formula.replace(' ', '') != expected_f:
            avg_pass = False
            mismatches.append({
                'cell': f'{f_col}{r}',
                'expected': expected_f,
                'actual': formula,
                'issue': 'Average of Mids formula mismatch',
                'type': 'FORMULA_ERROR'
            })

    # 5. Internal Calculations: H == F + G
    int_pass = True
    h_col = _col_let('H', has_student_names)
    for r in student_rows:
        formula = str(ws1[f'{h_col}{r}'].value)
        expected_h = _f(f'=F{r}+G{r}', has_student_names)
        if formula.replace(' ', '') != expected_h:
            int_pass = False
            mismatches.append({
                'cell': f'{h_col}{r}',
                'expected': expected_h,
                'actual': formula,
                'issue': 'Total Internal formula mismatch',
                'type': 'FORMULA_ERROR'
            })

    # 6. CO Calculations: AX, AY, AZ, BA, BB, etc.
    co_pass = True
    co_cols = [
        (_col_let('AX', has_student_names), _col_let('AY', has_student_names), _col_let('AZ', has_student_names), _col_let('BA', has_student_names)),
        (_col_let('BB', has_student_names), _col_let('BC', has_student_names), _col_let('BD', has_student_names), _col_let('BE', has_student_names)),
        (_col_let('BF', has_student_names), _col_let('BG', has_student_names), _col_let('BH', has_student_names), _col_let('BI', has_student_names)),
        (_col_let('BJ', has_student_names), _col_let('BK', has_student_names), _col_let('BL', has_student_names), _col_let('BM', has_student_names)),
        (_col_let('BN', has_student_names), _col_let('BO', has_student_names), _col_let('BP', has_student_names), _col_let('BQ', has_student_names)),
    ]
    for r in student_rows:
        for mid_c, see_c, ts_c, aw_c in co_cols:
            ts_f = str(ws1[f'{ts_c}{r}'].value).replace(' ', '')
            expected_ts = f'=ROUND(({mid_c}{r}/15)*40+({see_c}{r}/12)*60,0)'
            if ts_f != expected_ts:
                co_pass = False
                mismatches.append({
                    'cell': f'{ts_c}{r}',
                    'expected': expected_ts,
                    'actual': ts_f,
                    'type': 'FORMULA_ERROR'
                })
            aw_f = str(ws1[f'{aw_c}{r}'].value).replace(' ', '')
            expected_aw = f'=IF(({ts_c}{r}>=60),3,IF(AND({ts_c}{r}<60,{ts_c}{r}>=50),2,IF({ts_c}{r}<50,1)))'
            if aw_f != expected_aw:
                co_pass = False
                mismatches.append({
                    'cell': f'{aw_c}{r}',
                    'expected': expected_aw,
                    'actual': aw_f,
                    'type': 'FORMULA_ERROR'
                })

    # 7. CO Attainment Level Counts in Sheet 2
    co_att_pass = True
    shifted_aw_cols = [_col_let(c, has_student_names) for c in ['BA', 'BE', 'BI', 'BM', 'BQ']]
    if ws2:
        for i in range(5):
            r = 11 + i
            c_f = str(ws2[f'C{r}'].value)
            g_f = str(ws2[f'G{r}'].value)
            k_f = str(ws2[f'K{r}'].value)
            aw_col = shifted_aw_cols[i]
            expected_c = f"=COUNTIF('1'!{aw_col}14:{aw_col}{14 + num_students - 1},1)"
            expected_g = f"=COUNTIF('1'!{aw_col}14:{aw_col}{14 + num_students - 1},2)"
            expected_k = f"=COUNTIF('1'!{aw_col}14:{aw_col}{14 + num_students - 1},3)"
            if c_f != expected_c or g_f != expected_g or k_f != expected_k:
                co_att_pass = False
                mismatches.append({
                    'cell': f'C{r}',
                    'expected': expected_c,
                    'actual': c_f,
                    'type': 'FORMULA_ERROR'
                })

    # 8. PO/PSO Mapping in Sheet 2
    po_pass = True
    pso_pass = True
    if ws2:
        po_labels = [ws2.cell(row=37, column=c).value for c in range(4, 19)]
        # Ensure PO-1 to PO-12 in D to O
        if po_labels[:12] != [f'PO-{i}' for i in range(1, 13)]:
            po_pass = False
        # Ensure PSO-1 to PSO-3 in P to R
        if po_labels[12:15] != [f'PSO-{i}' for i in range(1, 4)]:
            pso_pass = False

    # 9. Summary Calculations (Average, Survey, 80-20 Attainment, Row 43)
    summary_pass = True
    avg_row = 14 + num_students + 4
    att_row = avg_row + 4
    for aw_col in shifted_aw_cols:
        att_f = str(ws1[f'{aw_col}{att_row}'].value).replace(' ', '')
        expected_att = f'=0.8*{aw_col}{avg_row}+0.2*{aw_col}{avg_row + 2}'
        if att_f != expected_att:
            summary_pass = False

    if ws2:
        # Check Row 43 formulas
        for c in range(4, 19):
            col_l = get_column_letter(c)
            f_val = str(ws2[f'{col_l}43'].value).replace(' ', '')
            expected_r43 = f'=IF(SUM({col_l}38:{col_l}42)=0,0,(SUM(C38*{col_l}38)+(C39*{col_l}39)+(C40*{col_l}40)+(C41*{col_l}41)+(C42*{col_l}42))/SUM({col_l}38:{col_l}42))'
            if f_val != expected_r43:
                summary_pass = False

    overall_pass = all([
        mid1_pass, mid2_pass, see_pass, avg_pass, int_pass,
        co_pass, co_att_pass, po_pass, pso_pass, summary_pass,
        formula_errors == 0
    ])

    return {
        'input_file': input_file or 'N/A',
        'generated_file': excel_path,
        'students_processed': num_students,
        'cos_processed': 5,
        'pos_processed': 12,
        'psos_processed': 3,
        'mid1_pass': mid1_pass,
        'mid2_pass': mid2_pass,
        'see_pass': see_pass,
        'avg_pass': avg_pass,
        'int_pass': int_pass,
        'co_pass': co_pass,
        'co_att_pass': co_att_pass,
        'po_pass': po_pass,
        'pso_pass': pso_pass,
        'summary_pass': summary_pass,
        'formula_errors': formula_errors,
        'total_cells_checked': cells_checked,
        'total_mismatches': len(mismatches),
        'critical_errors': len(mismatches),
        'warnings': len(warnings),
        'overall_pass': overall_pass,
        'mismatches': mismatches,
    }


def generate_validation_report_text(val_dict):
    """Format the validation metrics into the user's required report format."""
    def p_f(b):
        return 'PASS' if b else 'FAIL'

    report = f"""==================================================
EXCEL CALCULATION VALIDATION REPORT
==================================================

Input file:
{val_dict['input_file']}
Generated file:
{val_dict['generated_file']}

Students processed:
{val_dict['students_processed']}
COs processed:
{val_dict['cos_processed']}
POs processed:
{val_dict['pos_processed']}
PSOs processed:
{val_dict['psos_processed']}

MID I component checks:
{p_f(val_dict['mid1_pass'])}

MID II component checks:
{p_f(val_dict['mid2_pass'])}

SEE component checks:
{p_f(val_dict['see_pass'])}

Average calculations:
{p_f(val_dict['avg_pass'])}

Internal calculations:
{p_f(val_dict['int_pass'])}

CO calculations:
{p_f(val_dict['co_pass'])}

CO attainment:
{p_f(val_dict['co_att_pass'])}

PO mapping:
{p_f(val_dict['po_pass'])}

PSO mapping:
{p_f(val_dict['pso_pass'])}

Summary calculations:
{p_f(val_dict['summary_pass'])}

Excel formula errors:
{val_dict['formula_errors']}

Total cells checked:
{val_dict['total_cells_checked']}

Total mismatches:
{val_dict['total_mismatches']}

Critical errors:
{val_dict['critical_errors']}

Warnings:
{val_dict['warnings']}

Overall status:
{p_f(val_dict['overall_pass'])}
=================================================="""
    return report
