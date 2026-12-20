"""Common Excel utilities, cell caching patch, AST math evaluator, and formatting helpers."""
import ast
from decimal import Decimal, ROUND_HALF_UP
import operator
import re
from copy import copy
from xml.etree.ElementTree import Element, SubElement
import openpyxl
import openpyxl.worksheet._writer as _openpyxl_writer
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.compat import safe_string

# -------------------------------------------------------------------------
# OpenPyXL Protected View Formula Value Caching Patch
# -------------------------------------------------------------------------
_orig_write_cell = _openpyxl_writer.write_cell
_g = _orig_write_cell.__globals__
_set_attributes = _g['_set_attributes']
_whitespace = _g['whitespace']
_ArrayFormula = _g['ArrayFormula']
_DataTableFormula = _g['DataTableFormula']
_CellRichText = _g['CellRichText']

def _fast_escape_cdata(text):
    if "&" in text:
        text = text.replace("&", "&amp;")
    if "<" in text:
        text = text.replace("<", "&lt;")
    if ">" in text:
        text = text.replace(">", "&gt;")
    return text


def _cached_write_cell(xf, worksheet, cell, styled=None):
    write = getattr(xf, '_file', None)
    if write is not None:
        val = cell._value
        dt = cell.data_type
        if dt != 'd' and cell.hyperlink is None and not isinstance(val, (_ArrayFormula, _DataTableFormula, _CellRichText)):
            coord = cell.coordinate
            if styled:
                style_cache = getattr(worksheet.parent, '_style_id_cache', None)
                entry = style_cache.get(id(cell._style)) if style_cache else None
                sid = entry[0] if entry is not None else cell.style_id
                s_attr = f' s="{sid}"'
            else:
                s_attr = ''
            if val is None or val == '':
                if dt == 's':
                    write(f'<c r="{coord}"{s_attr} t="inlineStr" />')
                elif dt != 'f':
                    write(f'<c r="{coord}"{s_attr} t="{dt}" />')
                else:
                    write(f'<c r="{coord}"{s_attr} />')
                return
            if dt == 'n' and (type(val) is int or type(val) is float):
                if type(val) is int and -999999999999999 <= val <= 999999999999999:
                    v_str = str(val)
                else:
                    v_str = safe_string(val)
                write(f'<c r="{coord}"{s_attr} t="n"><v>{v_str}</v></c>')
                return
            if dt == 's' and isinstance(val, str):
                txt = _fast_escape_cdata(val) if ('&' in val or '<' in val or '>' in val) else val
                stripped = val.strip()
                ws_attr = ' xml:space="preserve"' if (stripped and val != stripped) else ''
                write(f'<c r="{coord}"{s_attr} t="inlineStr"><is><t{ws_attr}>{txt}</t></is></c>')
                return
            if dt == 'f' and isinstance(val, str):
                f_txt = val[1:]
                if '&' in f_txt or '<' in f_txt or '>' in f_txt:
                    f_txt = _fast_escape_cdata(f_txt)
                formula_cache = getattr(worksheet, '_formula_values', None)
                cached = formula_cache.get(coord) if formula_cache else None
                if isinstance(cached, str):
                    c_txt = _fast_escape_cdata(cached) if ('&' in cached or '<' in cached or '>' in cached) else cached
                    write(f'<c r="{coord}"{s_attr} t="str"><f>{f_txt}</f><v>{c_txt}</v></c>')
                elif cached is not None:
                    v_str = str(cached) if (type(cached) is int and -999999999999999 <= cached <= 999999999999999) else safe_string(cached)
                    write(f'<c r="{coord}"{s_attr}><f>{f_txt}</f><v>{v_str}</v></c>')
                else:
                    write(f'<c r="{coord}"{s_attr}><f>{f_txt}</f><v /></c>')
                return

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

# Apply patch to openpyxl cell writer
_openpyxl_writer.write_cell = _cached_write_cell
_openpyxl_writer.etree_write_cell = _cached_write_cell

# -------------------------------------------------------------------------
# Formatting & Border Utilities
# -------------------------------------------------------------------------
THIN_SIDE = Side(style='thin', color='808080')
BORDER_THIN = Border(top=THIN_SIDE, bottom=THIN_SIDE, left=THIN_SIDE, right=THIN_SIDE)

MEDIUM_SIDE = Side(style='medium', color='000000')
BORDER_MEDIUM = Border(top=MEDIUM_SIDE, bottom=MEDIUM_SIDE, left=MEDIUM_SIDE, right=MEDIUM_SIDE)

ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_LEFT = Alignment(horizontal="left", vertical="center")
ALIGN_RIGHT = Alignment(horizontal="right", vertical="center")

def style_range(sheet, cell_range, font=None, alignment=None, fill=None, border=None):
    """Applies styling to all cells in a range (essential for merged ranges)."""
    for row in sheet[cell_range]:
        for cell in row:
            if font:
                cell.font = font
            if alignment:
                cell.alignment = alignment
            if fill:
                cell.fill = fill
            if border:
                cell.border = border

def apply_border_range(ws, min_row, max_row, min_col, max_col, border=BORDER_THIN):
    """Applies border to a block of cells."""
    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            ws.cell(row=r, column=c).border = border


def compile_cell_styles(wb, specs):
    """
    Pre-compiles OpenPyXL StyleArray objects on `wb` so bulk cell loops can
    assign `cell._style = compiled[key]` without triggering millions of
    Serialisable hashing and IndexedList equality checks.
    """
    scratch = wb.create_sheet('__style_scratch')
    compiled = {}
    style_cache = getattr(wb, '_style_id_cache', None)
    if style_cache is None:
        style_cache = {}
        wb._style_id_cache = style_cache
    for row_i, (key, spec) in enumerate(specs.items(), start=1):
        cell = scratch.cell(row_i, 1)
        if spec.get('font') is not None:
            cell.font = spec['font']
        if spec.get('alignment') is not None:
            cell.alignment = spec['alignment']
        if spec.get('border') is not None:
            cell.border = spec['border']
        if spec.get('fill') is not None:
            cell.fill = spec['fill']
        if spec.get('number_format') is not None:
            cell.number_format = spec['number_format']
        arr = copy(cell._style)
        sid = wb._cell_styles.add(arr)
        style_cache[id(arr)] = (sid, arr)
        compiled[key] = arr
    wb.remove(scratch)
    return compiled

_SAFE_BINOPS = {
    ast.Add: operator.add,
    ast.Sub: operator.sub,
    ast.Mult: operator.mul,
    ast.Div: operator.truediv,
}

_SAFE_UNARYOPS = {
    ast.UAdd: operator.pos,
    ast.USub: operator.neg,
}


def _eval_ast_node(node):
    if isinstance(node, ast.Expression):
        return _eval_ast_node(node.body)
    if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)):
        return float(node.value)
    if isinstance(node, ast.BinOp) and type(node.op) in _SAFE_BINOPS:
        left = _eval_ast_node(node.left)
        right = _eval_ast_node(node.right)
        if type(node.op) is ast.Div and right == 0:
            raise ZeroDivisionError("Division by zero in survey formula")
        return _SAFE_BINOPS[type(node.op)](left, right)
    if isinstance(node, ast.UnaryOp) and type(node.op) in _SAFE_UNARYOPS:
        return _SAFE_UNARYOPS[type(node.op)](_eval_ast_node(node.operand))
    raise ValueError("Unsupported operation in math expression")


def safe_eval_math(formula_str):
    """Safely evaluate basic algebraic mathematical strings via AST (blocks pow/code execution)."""
    if not formula_str:
        return 0.0
    s = str(formula_str).replace('=', '').strip()
    if not s or len(s) > 300:
        return 0.0
    try:
        tree = ast.parse(s, mode='eval')
        return float(_eval_ast_node(tree))
    except Exception:
        return 0.0


from openpyxl.utils.cell import coordinate_to_tuple


class _FastCell:
    __slots__ = ('value',)

    def __init__(self, value=None):
        self.value = value


_EMPTY_FAST_CELL = _FastCell(None)


class _FastWorksheet:
    """Lightweight read-only worksheet proxy backed by pre-trimmed row tuples."""

    def __init__(self, title, rows):
        self.title = title
        self._rows = rows
        self.max_row = len(rows)
        self.max_column = max((len(r) for r in rows), default=0)

    def cell(self, row, column=None, value=None):
        if row < 1 or column is None or column < 1 or row > self.max_row:
            return _EMPTY_FAST_CELL
        r_vals = self._rows[row - 1]
        if column > len(r_vals):
            return _EMPTY_FAST_CELL
        val = r_vals[column - 1]
        return _EMPTY_FAST_CELL if val is None else _FastCell(val)

    def __getitem__(self, key):
        r, c = coordinate_to_tuple(key)
        return self.cell(r, c)


class _FastWorkbook:
    """Fast streaming workbook proxy that skips phantom trailing blank rows."""

    def __init__(self, wb_ro):
        self.sheetnames = list(wb_ro.sheetnames)
        active_title = wb_ro.active.title if wb_ro.active else (self.sheetnames[0] if self.sheetnames else None)
        self._sheets_by_name = {}
        self.worksheets = []

        for sname in self.sheetnames:
            ws_ro = wb_ro[sname]
            if hasattr(ws_ro, 'reset_dimensions'):
                ws_ro.reset_dimensions()

            trimmed_rows = []
            seen_non_empty = False
            empty_streak = 0
            pending_empties = []

            for raw_row in ws_ro.iter_rows(values_only=True):
                # Find last non-None cell in row
                last_non_empty = -1
                has_val = False
                for idx, val in enumerate(raw_row):
                    if val is not None and (not isinstance(val, str) or val.strip() != ''):
                        last_non_empty = idx
                        has_val = True

                if has_val:
                    if pending_empties:
                        trimmed_rows.extend(pending_empties)
                        pending_empties.clear()
                    trimmed_rows.append(tuple(raw_row[: last_non_empty + 1]))
                    seen_non_empty = True
                    empty_streak = 0
                else:
                    if not seen_non_empty:
                        trimmed_rows.append(())
                    else:
                        empty_streak += 1
                        pending_empties.append(())
                        if empty_streak >= 100:
                            break

            # Trim leading empty placeholder rows ONLY? Keep row indices exact!
            # pending_empties at EOF are intentionally discarded so trailing 1M blank rows don't exist.
            fast_ws = _FastWorksheet(sname, trimmed_rows)
            self._sheets_by_name[sname] = fast_ws
            self.worksheets.append(fast_ws)

        self.active = self._sheets_by_name.get(active_title) or (self.worksheets[0] if self.worksheets else None)

    def __getitem__(self, name):
        return self._sheets_by_name[name]

    def close(self):
        return None


def load_workbook_safe(filepath_or_file, data_only=True):
    """
    Load an .xlsx workbook safely via fast read_only streaming while rejecting
    legacy binary '.xls' files and truncating phantom trailing empty rows.
    """
    is_xls_name = isinstance(filepath_or_file, str) and filepath_or_file.lower().endswith('.xls')
    if is_xls_name:
        raise ValueError(
            "Legacy binary '.xls' format is not supported directly. "
            "Please open the workbook in Microsoft Excel and 'Save As' '.xlsx' before uploading."
        )
    if isinstance(filepath_or_file, str):
        with open(filepath_or_file, 'rb') as fh:
            magic = fh.read(4)
        if magic == b'\xd0\xcf\x11\xe0':
            raise ValueError(
                "Legacy binary '.xls' format detected. Please convert and save the file as '.xlsx' before uploading."
            )
    elif hasattr(filepath_or_file, 'seek'):
        try:
            filepath_or_file.seek(0)
        except (AttributeError, OSError, ValueError):
            pass

    wb_ro = openpyxl.load_workbook(filepath_or_file, read_only=True, data_only=data_only)
    try:
        return _FastWorkbook(wb_ro)
    finally:
        wb_ro.close()


def excel_round(val, digits=0):
    """Exact Excel ROUND(val, digits) using standard half-away-from-zero rounding."""
    if val is None:
        return 0 if digits == 0 else 0.0
    d = Decimal(str(float(val)))
    if digits <= 0:
        q = Decimal('1')
        res = int(d.quantize(q, rounding=ROUND_HALF_UP))
        return res
    q = Decimal('1.' + '0' * digits)
    return float(d.quantize(q, rounding=ROUND_HALF_UP))


def norm_po_key(label):
    """Normalize PO/PSO keys across 'PO-1', 'PO1', 'PO 1', 'PSO-1', 'PSO1' variants."""
    s = str(label or '').strip().upper().replace('-', '').replace(' ', '')
    return re.sub(r'^([A-Z]+)0+(\d+)$', r'\1\2', s)


def parse_absent_status(val, allow_single_a=True):
    """Return 'AB' or 'MP' when an input cell indicates absent/malpractice; None otherwise."""
    if val is None:
        return None
    s = str(val).strip().upper()
    abs_tokens = ('AB', 'A', 'ABS', 'ABSENT') if allow_single_a else ('AB', 'ABS', 'ABSENT')
    if s in abs_tokens:
        return 'AB'
    if s in ('MP', 'MALPRACTICE'):
        return 'MP'
    return None
