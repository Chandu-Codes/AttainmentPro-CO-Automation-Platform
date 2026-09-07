"""Main report generator - orchestrates reading, calculating, and writing."""
import os
from xml.etree.ElementTree import Element, SubElement

import openpyxl.worksheet._writer as _openpyxl_writer
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.data_source import AxDataSource, StrRef
from openpyxl.chart.series import SeriesLabel
from openpyxl.compat import safe_string
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

from .excel_reader import read_input_file
from .excel_writer import (
    CENTER,
    FONT_CELL,
    FONT_SM_NORM,
    FONT_SUB,
    LEFT,
    _apply_border_range,
    _merge_and_set,
    build_sheet1_headers,
)

# Patch openpyxl cell writer so that formula cells retain their pre-calculated values
# in the XML <v> tag, making all data visible in Excel Protected View without enabling editing.
_orig_write_cell = _openpyxl_writer.write_cell
_g = _orig_write_cell.__globals__
_set_attributes = _g['_set_attributes']
_whitespace = _g['whitespace']
_ArrayFormula = _g['ArrayFormula']
_DataTableFormula = _g['DataTableFormula']
_CellRichText = _g['CellRichText']


def _cached_write_cell(xf, worksheet, cell, styled=None):
    value, attributes = _set_attributes(cell, styled)
    el = Element('c', attributes)
    if value is None or value == '':
        xf.write(el)
        return

    if cell.data_type == 'f':
        attrib = {}
        if isinstance(value, _ArrayFormula):
            attrib = dict(value)
            value = value.text
        elif isinstance(value, _DataTableFormula):
            attrib = dict(value)
            value = None

        formula = SubElement(el, 'f', attrib)
        if value is not None and not attrib.get('t') == 'dataTable':
            formula.text = value[1:]
            formula_cache = getattr(worksheet, '_formula_values', {})
            value = formula_cache.get(cell.coordinate, None)

        if isinstance(value, str):
            el.set('t', 'str')

    if cell.data_type == 's':
        if isinstance(value, _CellRichText):
            el.append(value.to_tree())
        else:
            inline_string = Element('is')
            text = Element('t')
            text.text = value
            _whitespace(text)
            inline_string.append(text)
            el.append(inline_string)
    else:
        cell_content = SubElement(el, 'v')
        if value is not None:
            cell_content.text = safe_string(value)

    xf.write(el)


_openpyxl_writer.write_cell = _cached_write_cell
_openpyxl_writer.etree_write_cell = _cached_write_cell


def _write_student_row(ws, r, student, co_vals=None):
    """Write a single student data row to Sheet 1 using pure Excel formulas matching AC Machines format."""
    if co_vals is None:
        from .calc_engine import compute_co_values
        co_vals = compute_co_values(student)

    see_raw = student.get('see_raw', student['see'])
    see_display = see_raw if isinstance(see_raw, str) and str(see_raw).strip().upper() == 'AB' else student['see']

    ws.cell(row=r, column=1, value=student['sno']).font = FONT_CELL
    ws.cell(row=r, column=1).alignment = CENTER
    ws.cell(row=r, column=2, value=student['hall_ticket']).font = FONT_CELL
    ws.cell(row=r, column=2).alignment = CENTER
    ws.cell(row=r, column=3, value=student['name']).font = FONT_CELL
    ws.cell(row=r, column=3).alignment = LEFT

    # Col D=MID I, E=MID II
    ws.cell(row=r, column=4, value=student['mid1']).font = FONT_CELL
    ws.cell(row=r, column=4).alignment = CENTER
    ws.cell(row=r, column=5, value=student['mid2']).font = FONT_CELL
    ws.cell(row=r, column=5).alignment = CENTER

    # Col F=Average of Mids: =ROUND((D14+E14)/2,0)
    ws.cell(row=r, column=6, value=f'=ROUND((D{r}+E{r})/2,0)').font = FONT_CELL
    ws.cell(row=r, column=6).alignment = CENTER

    # Col G=PPT Presentation (05)
    ws.cell(row=r, column=7, value=student['ppt']).font = FONT_CELL
    ws.cell(row=r, column=7).alignment = CENTER

    # Col H=Total Internal (40): =F14+G14
    ws.cell(row=r, column=8, value=f'=F{r}+G{r}').font = FONT_CELL
    ws.cell(row=r, column=8).alignment = CENTER

    # Col I=End Semester (60)
    ws.cell(row=r, column=9, value=see_display).font = FONT_CELL
    ws.cell(row=r, column=9).alignment = CENTER

    # TM columns for formula logic
    # U (col 21) = MID I Total, AG (col 33) = MID II Total, AR (col 44) = End Sem Total
    ws.cell(row=r, column=21, value=student['mid1']).font = FONT_SM_NORM
    ws.cell(row=r, column=21).alignment = CENTER
    ws.cell(row=r, column=33, value=student['mid2']).font = FONT_SM_NORM
    ws.cell(row=r, column=33).alignment = CENTER
    see_num = 0 if (isinstance(see_raw, str) and str(see_raw).strip().upper() == 'AB') else student['see']
    ws.cell(row=r, column=44, value=see_num).font = FONT_SM_NORM
    ws.cell(row=r, column=44).alignment = CENTER

    # Derive component totals and question multipliers dynamically from row 13 (Max Marks row)
    mid1_maxes = [ws.cell(row=13, column=c).value for c in range(10, 21)]
    mid2_maxes = [ws.cell(row=13, column=c).value for c in range(22, 33)]
    see_maxes = [ws.cell(row=13, column=c).value for c in range(34, 44)]

    from .calc_engine import reconcile_marks

    # MID I distribution (cols J to T = cols 10 to 20)
    mid1_alloc = reconcile_marks(student['mid1'], mid1_maxes)
    for i, val in enumerate(mid1_alloc):
        col = 10 + i
        ws.cell(row=r, column=col, value=val).font = FONT_SM_NORM
        ws.cell(row=r, column=col).alignment = CENTER

    # MID II distribution (cols V to AF = cols 22 to 32)
    mid2_alloc = reconcile_marks(student['mid2'], mid2_maxes)
    for i, val in enumerate(mid2_alloc):
        col = 22 + i
        ws.cell(row=r, column=col, value=val).font = FONT_SM_NORM
        ws.cell(row=r, column=col).alignment = CENTER

    # SEE distribution (cols AH to AQ = cols 34 to 43)
    see_alloc = reconcile_marks(see_num, see_maxes)
    for i, val in enumerate(see_alloc):
        col = 34 + i
        ws.cell(row=r, column=col, value=val).font = FONT_SM_NORM
        ws.cell(row=r, column=col).alignment = CENTER

    # PPT Viva distribution (cols AS to AW = cols 45 to 49)
    for i in range(5):
        col = 45 + i
        ws.cell(row=r, column=col, value=f'=ROUND(G{r}/5,0)').font = FONT_SM_NORM
        ws.cell(row=r, column=col).alignment = CENTER

    # CO1 (AX, AY, AZ, BA -> cols 50 to 53)
    # MID: J + M + N + R + AS (cols 10, 13, 14, 18, 45)
    # SEE: AH + AM (cols 34, 39)
    ws.cell(row=r, column=50, value=f'=J{r}+M{r}+N{r}+R{r}+AS{r}').font = FONT_CELL  # AX (MID)
    ws.cell(row=r, column=51, value=f'=AH{r}+AM{r}').font = FONT_CELL  # AY (SEE)
    ws.cell(row=r, column=52, value=f'=ROUND((AX{r}/15)*40+(AY{r}/12)*60,0)').font = FONT_CELL  # AZ (TS)
    ws.cell(row=r, column=53, value=f'=IF((AZ{r}>=60),3,IF(AND(AZ{r}<60,AZ{r}>=50),2,IF(AZ{r}<50,1)))').font = Font(name='Times New Roman', size=11, bold=True)  # BA (AW)
    for col in range(50, 54):
        ws.cell(row=r, column=col).alignment = CENTER

    # CO2 (BB, BC, BD, BE -> cols 54 to 57)
    # MID: K + O + P + S + AT (cols 11, 15, 16, 19, 46)
    # SEE: AI + AN (cols 35, 40)
    ws.cell(row=r, column=54, value=f'=K{r}+O{r}+P{r}+S{r}+AT{r}').font = FONT_CELL  # BB (MID)
    ws.cell(row=r, column=55, value=f'=AI{r}+AN{r}').font = FONT_CELL  # BC (SEE)
    ws.cell(row=r, column=56, value=f'=ROUND((BB{r}/15)*40+(BC{r}/12)*60,0)').font = FONT_CELL  # BD (TS)
    ws.cell(row=r, column=57, value=f'=IF((BD{r}>=60),3,IF(AND(BD{r}<60,BD{r}>=50),2,IF(BD{r}<50,1)))').font = Font(name='Times New Roman', size=11, bold=True)  # BE (AW)
    for col in range(54, 58):
        ws.cell(row=r, column=col).alignment = CENTER

    # CO3 (BF, BG, BH, BI -> cols 58 to 61)
    # MID: L + Q + T + V + Y + AD + AU (cols 12, 17, 20, 22, 25, 30, 47)
    # SEE: AJ + AO (cols 36, 41)
    ws.cell(row=r, column=58, value=f'=L{r}+Q{r}+T{r}+V{r}+Y{r}+AD{r}+AU{r}').font = FONT_CELL  # BF (MID)
    ws.cell(row=r, column=59, value=f'=AJ{r}+AO{r}').font = FONT_CELL  # BG (SEE)
    ws.cell(row=r, column=60, value=f'=ROUND((BF{r}/15)*40+(BG{r}/12)*60,0)').font = FONT_CELL  # BH (TS)
    ws.cell(row=r, column=61, value=f'=IF((BH{r}>=60),3,IF(AND(BH{r}<60,BH{r}>=50),2,IF(BH{r}<50,1)))').font = Font(name='Times New Roman', size=11, bold=True)  # BI (AW)
    for col in range(58, 62):
        ws.cell(row=r, column=col).alignment = CENTER

    # CO4 (BJ, BK, BL, BM -> cols 62 to 65)
    # MID: W + Z + AA + AE + AV (cols 23, 26, 27, 31, 48)
    # SEE: AK + AP (cols 37, 42)
    ws.cell(row=r, column=62, value=f'=W{r}+Z{r}+AA{r}+AE{r}+AV{r}').font = FONT_CELL  # BJ (MID)
    ws.cell(row=r, column=63, value=f'=AK{r}+AP{r}').font = FONT_CELL  # BK (SEE)
    ws.cell(row=r, column=64, value=f'=ROUND((BJ{r}/15)*40+(BK{r}/12)*60,0)').font = FONT_CELL  # BL (TS)
    ws.cell(row=r, column=65, value=f'=IF((BL{r}>=60),3,IF(AND(BL{r}<60,BL{r}>=50),2,IF(BL{r}<50,1)))').font = Font(name='Times New Roman', size=11, bold=True)  # BM (AW)
    for col in range(62, 66):
        ws.cell(row=r, column=col).alignment = CENTER

    # CO5 (BN, BO, BP, BQ -> cols 66 to 69)
    # MID: X + AB + AC + AF + AW (cols 24, 28, 29, 32, 49)
    # SEE: AL + AQ (cols 38, 43)
    ws.cell(row=r, column=66, value=f'=X{r}+AB{r}+AC{r}+AF{r}+AW{r}').font = FONT_CELL  # BN (MID)
    ws.cell(row=r, column=67, value=f'=AL{r}+AQ{r}').font = FONT_CELL  # BO (SEE)
    ws.cell(row=r, column=68, value=f'=ROUND((BN{r}/15)*40+(BO{r}/12)*60,0)').font = FONT_CELL  # BP (TS)
    ws.cell(row=r, column=69, value=f'=IF((BP{r}>=60),3,IF(AND(BP{r}<60,BP{r}>=50),2,IF(BP{r}<50,1)))').font = Font(name='Times New Roman', size=11, bold=True)  # BQ (AW)
    for col in range(66, 70):
        ws.cell(row=r, column=col).alignment = CENTER

    # Populate formula cache so values appear immediately in Protected View
    cache = getattr(ws, '_formula_values', None)
    if cache is not None:
        cache[f'F{r}'] = co_vals['avg_mids']
        cache[f'H{r}'] = co_vals['total_internal']
        for i, col_l in enumerate(['AS', 'AT', 'AU', 'AV', 'AW']):
            cache[f'{col_l}{r}'] = co_vals['ppt_dist'][i]

        cache[f'AX{r}'] = co_vals['co1_mid']
        cache[f'AY{r}'] = co_vals['co1_see']
        cache[f'AZ{r}'] = co_vals['co1_ts']
        cache[f'BA{r}'] = co_vals['co1_aw']

        cache[f'BB{r}'] = co_vals['co2_mid']
        cache[f'BC{r}'] = co_vals['co2_see']
        cache[f'BD{r}'] = co_vals['co2_ts']
        cache[f'BE{r}'] = co_vals['co2_aw']

        cache[f'BF{r}'] = co_vals['co3_mid']
        cache[f'BG{r}'] = co_vals['co3_see']
        cache[f'BH{r}'] = co_vals['co3_ts']
        cache[f'BI{r}'] = co_vals['co3_aw']

        cache[f'BJ{r}'] = co_vals['co4_mid']
        cache[f'BK{r}'] = co_vals['co4_see']
        cache[f'BL{r}'] = co_vals['co4_ts']
        cache[f'BM{r}'] = co_vals['co4_aw']

        cache[f'BN{r}'] = co_vals['co5_mid']
        cache[f'BO{r}'] = co_vals['co5_see']
        cache[f'BP{r}'] = co_vals['co5_ts']
        cache[f'BQ{r}'] = co_vals['co5_aw']

    ws.row_dimensions[r].height = 15.75
    _apply_border_range(ws, r, r, 1, 69)


def _write_summary_rows(ws, first_data_row, last_data_row, config, summary=None, survey_values=None):
    """Write summary/aggregate rows after student data matching AC Machines format exactly."""
    summary_row = last_data_row + 4
    for col_l, label in [('AZ', 'C01'), ('BD', 'C02'), ('BH', 'C03'), ('BL', 'C04'), ('BP', 'C05')]:
        end_col = get_column_letter(ws[col_l + '1'].column + 1)
        _merge_and_set(ws, f'{col_l}{summary_row}:{end_col}{summary_row}', label, FONT_SUB)

    avg_row = summary_row + 1
    fd = first_data_row
    ld = last_data_row

    # Averages (divided by I5 which holds the total student strength)
    for ts_col, aw_col in [('AZ', 'BA'), ('BD', 'BE'), ('BH', 'BI'), ('BL', 'BM'), ('BP', 'BQ')]:
        ws[f'{ts_col}{avg_row}'] = f'=SUM({ts_col}{fd}:{ts_col}{ld})/I5'
        ws[f'{ts_col}{avg_row}'].font = FONT_CELL
        ws[f'{ts_col}{avg_row}'].alignment = CENTER
        ws[f'{aw_col}{avg_row}'] = f'=SUM({aw_col}{fd}:{aw_col}{ld})/I5'
        ws[f'{aw_col}{avg_row}'].font = FONT_CELL
        ws[f'{aw_col}{avg_row}'].alignment = CENTER

    # Course End Survey row
    survey_row = avg_row + 2
    _merge_and_set(ws, f'AP{survey_row}:AX{survey_row}', 'Course End Survey', FONT_SUB, CENTER)

    ws[f'BA{survey_row}'] = f'={config.survey_co1}'
    ws[f'BE{survey_row}'] = f'={config.survey_co2}'
    ws[f'BI{survey_row}'] = f'={config.survey_co3}'
    ws[f'BM{survey_row}'] = f'={config.survey_co4}'
    ws[f'BQ{survey_row}'] = f'={config.survey_co5}'
    for cl in ['BA', 'BE', 'BI', 'BM', 'BQ']:
        ws[f'{cl}{survey_row}'].font = FONT_CELL
        ws[f'{cl}{survey_row}'].alignment = CENTER

    # CO ATTAINMENT (80% DIRECT AND 20% INDIRECT)
    att_row = survey_row + 2
    _merge_and_set(ws, f'AJ{att_row}:AX{att_row}', 'CO ATTAINMENT (80% DIRECT AND 20% INDIRECT)', FONT_SUB, CENTER)

    ws[f'BA{att_row}'] = f'=0.8*BA{avg_row}+0.2*BA{survey_row}'
    ws[f'BE{att_row}'] = f'=0.8*BE{avg_row}+0.2*BE{survey_row}'
    ws[f'BI{att_row}'] = f'=0.8*BI{avg_row}+0.2*BI{survey_row}'
    ws[f'BM{att_row}'] = f'=0.8*BM{avg_row}+0.2*BM{survey_row}'
    ws[f'BQ{att_row}'] = f'=0.8*BQ{avg_row}+0.2*BQ{survey_row}'
    for cl in ['BA', 'BE', 'BI', 'BM', 'BQ']:
        ws[f'{cl}{att_row}'].font = FONT_CELL
        ws[f'{cl}{att_row}'].alignment = CENTER

    # Populate summary formula cache for Protected View
    cache = getattr(ws, '_formula_values', None)
    if cache is not None and summary and survey_values:
        for co, ts_col, aw_col in [('co1', 'AZ', 'BA'), ('co2', 'BD', 'BE'), ('co3', 'BH', 'BI'), ('co4', 'BL', 'BM'), ('co5', 'BP', 'BQ')]:
            cache[f'{ts_col}{avg_row}'] = summary.get(f'{co}_ts_avg', 0)
            cache[f'{aw_col}{avg_row}'] = summary.get(f'{co}_aw_avg', 0)
            cache[f'{aw_col}{survey_row}'] = survey_values.get(co, 0)
            cache[f'{aw_col}{att_row}'] = summary.get(f'{co}_final', 0)

    sig_row = att_row + 4
    ws[f'C{sig_row}'] = 'Coordinator'
    ws[f'C{sig_row}'].font = FONT_SUB
    ws[f'AE{sig_row}'] = 'Coordinator'
    ws[f'AE{sig_row}'].font = FONT_SUB
    ws[f'BO{sig_row}'] = 'HOD'
    ws[f'BO{sig_row}'].font = FONT_SUB

    return avg_row, survey_row, att_row


def _norm_po_key(k):
    """Normalize PO/PSO keys for robust matrix lookup (e.g. 'PO-1', 'PO 1', 'PO1' -> 'PO1')."""
    return str(k).upper().replace('-', '').replace(' ', '').replace('_', '')


def _build_sheet2(wb, ws1_name, config, first_data_row, last_data_row, att_row, summary=None):
    """Build the 'Attainment of CO' sheet with native Excel formulas."""
    ws = wb.create_sheet('Attainment of CO')
    ws._formula_values = {}
    cache = ws._formula_values

    _merge_and_set(ws, 'A1:R1', 'MALLA REDDY ENGINEERING COLLEGE (AUTONOMOUS)', Font(name='Times New Roman', size=14, bold=True))
    _merge_and_set(ws, 'A2:R2', config.department, Font(name='Times New Roman', size=11))
    _merge_and_set(ws, 'A3:R3', 'Level of Attainment of Course Outcome', FONT_SUB)

    _merge_and_set(ws, 'B4:C4', 'Academic year:', FONT_SUB, LEFT)
    ws['D4'] = f"='{ws1_name}'!I6"
    ws['D4'].font = FONT_CELL
    _merge_and_set(ws, 'J4:M4', ' Regulation :', FONT_SUB, LEFT)
    reg = config.regulation.replace(' Regulations', '').strip() if config.regulation else 'MR 22'
    if reg.upper() == 'MR22':
        reg = 'MR 22'
    ws['N4'] = reg
    ws['N4'].font = FONT_CELL

    # Cache metadata formulas
    cache['D4'] = config.academic_year
    cache['N4'] = reg

    _merge_and_set(ws, 'B5:C5', 'Course code:', FONT_SUB, LEFT)
    ws['D5'] = f"='{ws1_name}'!C6"
    ws['D5'].font = FONT_CELL
    cache['D5'] = config.course_code

    _merge_and_set(ws, 'J5:M5', 'Name of the Course :', FONT_SUB, LEFT)
    ws['N5'] = f"='{ws1_name}'!C5"
    ws['N5'].font = FONT_CELL
    cache['N5'] = config.course_name

    _merge_and_set(ws, 'B6:C6', 'Student Strength:', FONT_SUB, LEFT)
    ws['D6'] = f"='{ws1_name}'!I5"
    ws['D6'].font = FONT_CELL
    cache['D6'] = config.total_students

    _merge_and_set(ws, 'J6:M6', 'Faculty Name :', FONT_SUB, LEFT)
    _merge_and_set(ws, 'N6:P6', config.faculty_name, FONT_CELL, LEFT)

    _merge_and_set(ws, 'A8:B10', 'Course Outcomes', FONT_SUB)
    _merge_and_set(ws, 'C8:N8', 'Attainment Level of COs', FONT_SUB)
    _merge_and_set(ws, 'C9:F9', 'Level 1', FONT_SUB)
    _merge_and_set(ws, 'G9:J9', 'Level 2', FONT_SUB)
    _merge_and_set(ws, 'K9:N9', 'Level 3', FONT_SUB)

    for col_pair in [('C', 'D'), ('G', 'H'), ('K', 'L')]:
        _merge_and_set(ws, f'{col_pair[0]}10:{col_pair[1]}10', 'Count', FONT_SUB)
    for col_pair in [('E', 'F'), ('I', 'J'), ('M', 'N')]:
        _merge_and_set(ws, f'{col_pair[0]}10:{col_pair[1]}10', '%', FONT_SUB)

    fd = first_data_row
    ld = last_data_row
    aw_cols = ['BA', 'BE', 'BI', 'BM', 'BQ']

    for i, co_label in enumerate(['CO 1', 'CO 2', 'CO 3', 'CO 4', 'CO 5']):
        r = 11 + i
        aw_col = aw_cols[i]
        _merge_and_set(ws, f'A{r}:B{r}', co_label, FONT_SUB)

        _merge_and_set(ws, f'C{r}:D{r}', f"=COUNTIF('{ws1_name}'!{aw_col}{fd}:{aw_col}{ld},1)", FONT_CELL)
        _merge_and_set(ws, f'E{r}:F{r}', f'=(C{r}/D6)*100', FONT_CELL)

        _merge_and_set(ws, f'G{r}:H{r}', f"=COUNTIF('{ws1_name}'!{aw_col}{fd}:{aw_col}{ld},2)", FONT_CELL)
        _merge_and_set(ws, f'I{r}:J{r}', f'=(G{r}/D6)*100', FONT_CELL)

        _merge_and_set(ws, f'K{r}:L{r}', f"=COUNTIF('{ws1_name}'!{aw_col}{fd}:{aw_col}{ld},3)", FONT_CELL)
        _merge_and_set(ws, f'M{r}:N{r}', f'=(K{r}/D6)*100', FONT_CELL)

        if summary:
            co_key = f'co{i+1}'
            cache[f'C{r}'] = summary.get(f'{co_key}_l1_count', 0)
            cache[f'E{r}'] = summary.get(f'{co_key}_l1_pct', 0)
            cache[f'G{r}'] = summary.get(f'{co_key}_l2_count', 0)
            cache[f'I{r}'] = summary.get(f'{co_key}_l2_pct', 0)
            cache[f'K{r}'] = summary.get(f'{co_key}_l3_count', 0)
            cache[f'M{r}'] = summary.get(f'{co_key}_l3_pct', 0)

    _apply_border_range(ws, 8, 15, 1, 14)

    # Generate Chart
    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = None  # No redundant title inside chart; prevents collision with legend & top table

    cats = Reference(ws, min_col=1, min_row=11, max_row=15)
    data1 = Reference(ws, min_col=5, min_row=11, max_row=15)
    data2 = Reference(ws, min_col=9, min_row=11, max_row=15)
    data3 = Reference(ws, min_col=13, min_row=11, max_row=15)

    chart.add_data(data1, titles_from_data=False)
    chart.add_data(data2, titles_from_data=False)
    chart.add_data(data3, titles_from_data=False)

    chart.set_categories(cats)

    # Use StrRef so Excel explicitly renders string labels ("CO 1", "CO 2", etc.) along X-axis
    cat_formula = f"'{ws.title}'!$A$11:$A$15"
    for s in chart.series:
        s.cat = AxDataSource(strRef=StrRef(f=cat_formula))

    # Explicit series titles for Level 1, Level 2, Level 3
    chart.series[0].title = SeriesLabel(v='Level 1')
    chart.series[1].title = SeriesLabel(v='Level 2')
    chart.series[2].title = SeriesLabel(v='Level 3')

    # Position legend cleanly at top with no title collision
    chart.legend.legendPos = "t"
    chart.legend.overlay = False

    # X-axis label positioning directly next to axis; no overlapping axis titles
    chart.x_axis.tickLblPos = "nextTo"
    chart.x_axis.delete = False
    chart.x_axis.title = None

    # Y-axis numeric labels (0.0, 10.0, 20.0, etc.) matching reference image
    chart.y_axis.tickLblPos = "nextTo"
    chart.y_axis.delete = False
    chart.y_axis.number_format = "0.0"
    chart.y_axis.scaling.min = 0
    chart.y_axis.title = None

    # Rounded border styling matching institutional format
    chart.roundedCorners = True

    # Proportional dimensions: width 19 cm (cols B-M), height 7.5 cm (rows 18-33, safely ends before row 35/36)
    chart.width = 19
    chart.height = 7.5

    ws.add_chart(chart, "B18")

    # CO-PO Mapping
    _merge_and_set(ws, 'A36:A37', 'Name of the course', FONT_SUB)
    _merge_and_set(ws, 'B36:B37', "CO'S", FONT_SUB)
    _merge_and_set(ws, 'C36:C37', 'Attained values', FONT_SUB)
    _merge_and_set(ws, 'D36:R36', 'Contribution to Program Outcomes', FONT_SUB)

    po_labels = ['PO-1', 'PO-2', 'PO-3', 'PO-4', 'PO-5', 'PO-6', 'PO-7', 'PO-8', 'PO-9', 'PO-10', 'PO-11', 'PO-12', 'PSO-1', 'PSO-2', 'PSO-3']
    for i, lbl in enumerate(po_labels):
        col = 4 + i
        ws.cell(row=37, column=col, value=lbl).font = Font(name='Times New Roman', size=10, bold=True)
        ws.cell(row=37, column=col).alignment = CENTER

    _merge_and_set(ws, 'A38:A42', "=N5", FONT_CELL)
    cache['A38'] = config.course_name
    default_mapping = config.co_po_mapping or config.get_default_co_po_mapping()

    for i in range(5):
        r = 38 + i
        ws.cell(row=r, column=2, value=f'CO{i+1}').font = FONT_CELL
        ws.cell(row=r, column=2).alignment = CENTER
        ws.cell(row=r, column=3, value=f"='{ws1_name}'!{aw_cols[i]}{att_row}").font = FONT_CELL
        ws.cell(row=r, column=3).alignment = CENTER
        if summary:
            cache[f'C{r}'] = summary.get(f'co{i+1}_final', 0)

        co_key = f'CO{i+1}'
        co_mapping = default_mapping.get(co_key, {})
        norm_map = {_norm_po_key(k): v for k, v in co_mapping.items()}

        for j, lbl in enumerate(po_labels):
            val = norm_map.get(_norm_po_key(lbl), None)
            if val is not None and val != '':
                ws.cell(row=r, column=4+j, value=val).font = FONT_CELL
                ws.cell(row=r, column=4+j).alignment = CENTER

    po_attainments = {}
    _merge_and_set(ws, 'A43:C43', 'Attainment Values', FONT_SUB)
    for j in range(len(po_labels)):
        col = 4 + j
        col_l = get_column_letter(col)
        ws.cell(row=43, column=col, value=f'=IF(SUM({col_l}38:{col_l}42)=0,0,(SUM(C38*{col_l}38)+(C39*{col_l}39)+(C40*{col_l}40)+(C41*{col_l}41)+(C42*{col_l}42))/SUM({col_l}38:{col_l}42))').font = FONT_CELL
        ws.cell(row=43, column=col).alignment = CENTER

        po_att = 0.0
        if summary:
            col_vals = []
            for i in range(5):
                co_k = f'CO{i+1}'
                co_m = default_mapping.get(co_k, {})
                n_map = {_norm_po_key(k): v for k, v in co_m.items()}
                v = n_map.get(_norm_po_key(po_labels[j]), None)
                try:
                    col_vals.append(float(v) if v is not None and v != '' else 0.0)
                except (ValueError, TypeError):
                    col_vals.append(0.0)
            sum_weights = sum(col_vals)
            if sum_weights == 0:
                po_att = 0.0
            else:
                weighted_sum = sum(summary.get(f'co{i+1}_final', 0) * col_vals[i] for i in range(5))
                po_att = round(weighted_sum / sum_weights, 2)
            cache[f'{col_l}43'] = po_att
        po_attainments[po_labels[j]] = po_att

    _apply_border_range(ws, 36, 43, 1, 3 + len(po_labels))
    ws['B46'] = 'Coordinator'
    ws['B46'].font = FONT_SUB
    ws['P46'] = 'HOD'
    ws['P46'].font = FONT_SUB

    ws.column_dimensions['A'].width = 12
    ws.column_dimensions['B'].width = 8
    ws.column_dimensions['C'].width = 14
    for col_i in range(4, 19):
        ws.column_dimensions[get_column_letter(col_i)].width = 7

    return po_attainments


def generate_report(input_file_path, config, output_path):
    """Generate the complete CO Attainment Excel report and preserve formulas."""
    students = read_input_file(input_file_path)

    # Sync total_students with actual number of extracted students
    if config.total_students != len(students):
        config.total_students = len(students)
        try:
            config.save(update_fields=['total_students'])
        except (ValueError, AttributeError, OSError):
            pass

    # Pre-calculate student CO values and summary for formula caching in Protected View
    from .calc_engine import compute_co_values, compute_summary

    all_co_data = [compute_co_values(s) for s in students]

    def safe_eval_survey(s):
        try:
            return float(eval(str(s).strip()))
        except (SyntaxError, ZeroDivisionError, TypeError, ValueError, NameError):
            return 0.0

    survey_values = {
        'co1': safe_eval_survey(config.survey_co1),
        'co2': safe_eval_survey(config.survey_co2),
        'co3': safe_eval_survey(config.survey_co3),
        'co4': safe_eval_survey(config.survey_co4),
        'co5': safe_eval_survey(config.survey_co5),
    }

    summary = compute_summary(all_co_data, len(students), survey_values)

    wb = Workbook()
    ws = wb.active
    ws.title = '1'
    ws._formula_values = {}

    build_sheet1_headers(ws, config)

    first_data_row = 14
    for idx, student in enumerate(students):
        row_num = first_data_row + idx
        _write_student_row(ws, row_num, student, co_vals=all_co_data[idx])

    last_data_row = first_data_row + len(students) - 1
    _avg_row, _survey_row, att_row = _write_summary_rows(ws, first_data_row, last_data_row, config, summary=summary, survey_values=survey_values)
    po_attainments = _build_sheet2(wb, '1', config, first_data_row, last_data_row, att_row, summary=summary)

    # Formula Preservation settings
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True

    dir_name = os.path.dirname(output_path)
    if dir_name:
        os.makedirs(dir_name, exist_ok=True)
    wb.save(output_path)
    wb.close()

    # Automatic Post-Generation Validation
    from .validator import validate_workbook
    val_metrics = validate_workbook(output_path, input_file=input_file_path)

    return {
        'student_count': len(students),
        'co1_attainment': summary.get('co1_final', 0.0),
        'co2_attainment': summary.get('co2_final', 0.0),
        'co3_attainment': summary.get('co3_final', 0.0),
        'co4_attainment': summary.get('co4_final', 0.0),
        'co5_attainment': summary.get('co5_final', 0.0),
        'po_attainments': po_attainments,
        'validation': val_metrics,
    }


def generate_60_40_report(config_id, uploaded_file_id):
    """Unified pipeline orchestrator for 60-40 mode."""
    from apps.core.models import CourseConfig, UploadedFile, GeneratedReport, sanitize_filename
    from django.conf import settings

    config = CourseConfig.objects.get(pk=config_id)
    up_file = UploadedFile.objects.get(pk=uploaded_file_id)

    subject_label = sanitize_filename(config.course_name) or sanitize_filename(config.course_code) or "Subject"
    subject_slug = subject_label.replace(" ", "_")
    output_filename = f"{subject_slug}_{up_file.id}.xlsx"
    media_dir = os.path.join(settings.MEDIA_ROOT, 'reports')
    os.makedirs(media_dir, exist_ok=True)
    output_path = os.path.join(media_dir, output_filename)

    res = generate_report(up_file.file.path, config, output_path)

    up_file.student_count = res['student_count']
    up_file.status = 'completed'
    up_file.save(update_fields=['student_count', 'status'])

    rel_path = os.path.join('reports', output_filename)
    report, created = GeneratedReport.objects.update_or_create(
        uploaded_file=up_file,
        defaults={
            'attainment_type': '60_40',
            'course_config': config,
            'file': rel_path,
            'filename': f"{subject_label}.xlsx",
            'co_attainments': {
                'CO1': res['co1_attainment'],
                'CO2': res['co2_attainment'],
                'CO3': res['co3_attainment'],
                'CO4': res['co4_attainment'],
                'CO5': res['co5_attainment'],
            },
            'po_attainments': res.get('po_attainments', {}),
        }
    )
    return report
