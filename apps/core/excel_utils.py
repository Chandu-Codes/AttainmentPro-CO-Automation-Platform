"""Common Excel utilities, cell caching patch, AST math evaluator, and formatting helpers."""
import ast
import operator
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


def load_workbook_safe(filepath_or_file, data_only=True):
    """Load an .xlsx workbook via OpenPyXL with explicit error guidance for legacy .xls binaries."""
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
    return openpyxl.load_workbook(filepath_or_file, data_only=data_only)
