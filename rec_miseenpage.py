# -*- coding: utf-8 -*-
"""Reprend exactement la mise en page des fichiers de référence (largeurs de colonnes, volets figés, zoom, quadrillage)."""
import json, os

from kapfay_chemins import ICI as _ICI
_F = os.path.join(_ICI, 'recouvrement', 'mise_en_page_hai.json')
try:
    with open(_F, encoding='utf-8') as h:
        _L = json.load(h)
except Exception:
    _L = {}


def appliquer(wb, modele):
    """modele : 'Rapport.xlsx', 'Flux.xlsx' ou 'KPI.xlsx'."""
    for ws in wb.worksheets:
        lay = _L.get(f'{ws.title}|{modele}')
        if not lay:
            continue
        for k in list(ws.column_dimensions.keys()):
            del ws.column_dimensions[k]
        for k, w in lay.get('widths', {}).items():
            ws.column_dimensions[k].width = w
        ws.freeze_panes = lay.get('freeze')
        ws.sheet_view.zoomScale = lay.get('zoom')
        ws.sheet_view.showGridLines = bool(lay.get('grid'))
