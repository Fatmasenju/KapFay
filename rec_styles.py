# -*- coding: utf-8 -*-
"""Mise en forme commune (reprend la charte des tableaux de référence)."""
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.formatting.rule import FormulaRule
import pandas as pd, numpy as np

F = 'Calibri'
NAVY = '1F3864'
GREY = '595959'
TOT = PatternFill('solid', fgColor='D9E1F2')
LAB = PatternFill('solid', fgColor='EDEDED')
CLI = PatternFill('solid', fgColor='E7E6E6')
INP = PatternFill('solid', fgColor='FFF2CC')
HEAD = PatternFill('solid', fgColor=NAVY)
thin = Side(style='thin', color='BFBFBF')
BORD = Border(left=thin, right=thin, top=thin, bottom=thin)
NUM = '#,##0;[Red]\\-#,##0;"-"'
PCT = '0.0%;[Red]\\-0.0%;"-"'
DATE = 'dd/mm/yyyy'
RANK_COL = {1: '92D050', 2: '9BC2E6', 3: 'F8CBAD', 4: 'E6B8B7'}


def q(sheet):
    return "'" + sheet.replace("'", "''") + "'"


def rng(sheet, col, r1, r2):
    """Plage absolue vers une autre feuille ; r2 >= r1 garanti."""
    return f"{q(sheet)}!${col}${r1}:${col}${max(r2, r1)}"


def title(ws, text, sub=None, row=2, col=2):
    c = ws.cell(row, col, text)
    c.font = Font(name=F, size=16, bold=True, color=NAVY)
    ws.row_dimensions[row].height = 21
    if sub:
        s = ws.cell(row + 1, col, sub)
        s.font = Font(name=F, size=10, italic=True, color=GREY)
    ws.sheet_view.showGridLines = False
    ws.column_dimensions['A'].width = 2


def section(ws, row, text, col=2):
    c = ws.cell(row, col, text)
    c.font = Font(name=F, size=12, bold=True, color=NAVY)


def note(ws, row, text, col=2):
    c = ws.cell(row, col, text)
    c.font = Font(name=F, size=9, italic=True, color=GREY)


def header(ws, row, col, labels, height=36):
    for j, v in enumerate(labels):
        c = ws.cell(row, col + j, v)
        c.font = Font(name=F, size=10, bold=True, color='FFFFFF')
        c.fill = HEAD
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border = BORD
    ws.row_dimensions[row].height = height


def _clean(v):
    if v is None:
        return None
    if isinstance(v, (float, np.floating)) and np.isnan(v):
        return None
    if isinstance(v, pd.Timestamp):
        return None if pd.isna(v) else v.to_pydatetime()
    if v is pd.NaT:
        return None
    if isinstance(v, np.integer):
        return int(v)
    if isinstance(v, np.floating):
        return float(v)
    return v


def put(ws, row, col, v, fmt=None, bold=False, fill=None, wrap=False, center=False, italic=False, color=None, size=10, border=True):
    c = ws.cell(row, col, _clean(v))
    c.font = Font(name=F, size=size, bold=bold, italic=italic, color=color)
    if fmt == 'num':
        c.number_format = NUM
    elif fmt == 'pct':
        c.number_format = PCT
    elif fmt == 'date':
        c.number_format = DATE
    elif fmt == 'int':
        c.number_format = '0'
    elif fmt:
        c.number_format = fmt
    if fill is not None:
        c.fill = fill
    if border:
        c.border = BORD
    if wrap or center:
        c.alignment = Alignment(wrap_text=wrap, horizontal='center' if center else None, vertical='top' if wrap else None)
    return c


def row_vals(ws, row, col, vals, fmts=None, **kw):
    for j, v in enumerate(vals):
        put(ws, row, col + j, v, (fmts[j] if fmts else None), **kw)


def widths(ws, d):
    for k, w in d.items():
        ws.column_dimensions[k].width = w


def rank_colors(ws, ref_range, key_cell_expr):
    """Colore une plage selon le classement 1..4 (ex. key_cell_expr = '$P7')."""
    for k, col in RANK_COL.items():
        ws.conditional_formatting.add(ref_range, FormulaRule(formula=[f'{key_cell_expr}={k}'], fill=PatternFill('solid', fgColor=col, bgColor=col)))


def m(x):
    """Montant en millions, format français (12,3 M)."""
    return f"{x / 1e6:,.1f} M".replace(',', ' ').replace('.', ',')


def p(x):
    return f"{x * 100:,.1f} %".replace('.', ',') if x == x else '–'


def nb(x):
    return f"{int(round(x)):,}".replace(',', ' ')


def total_ref(ws, row, first, last, cols, extra=None, fin=None, pct=()):
    """Ligne TOTAL au format des tableaux de référence : =SUBTOTAL(9,X{first}:X{last}) (suit les filtres)."""
    from openpyxl.utils import get_column_letter as _L, column_index_from_string as _I
    fin = fin or max([_I(c) for c in cols] + [_I(c) for c in (extra or {})])
    for c in range(2, fin + 1):
        put(ws, row, c, None, bold=True, fill=TOT)
    put(ws, row, 2, 'TOTAL', bold=True, fill=TOT)
    for c in cols:
        put(ws, row, _I(c), f'=SUBTOTAL(9,{c}{first}:{c}{last})', 'num', bold=True, fill=TOT)
    for c, f in (extra or {}).items():
        put(ws, row, _I(c), f, 'pct' if c in pct else 'num', bold=True, fill=TOT)
