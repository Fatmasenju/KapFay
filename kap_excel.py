# -*- coding: utf-8 -*-
"""Charte Excel commune : celle des tableaux de référence (modèle de Hai).

Calibri 10, titres bleu marine, en-têtes bleu marine texte blanc, totaux bleu clair, bordures grises fines.
harmoniser(wb) remet une feuille produite par un module à cette charte, sans toucher aux valeurs ni aux formules.
"""
from openpyxl.styles import Alignment, Font, PatternFill

NAVY = '1F3864'
TOTAL = 'D9E1F2'
GRIS = '595959'
# couleurs d'en-tête « maison » des modules -> bleu marine
ENTETES = {'135565', '1B6F84', '102E38', 'DDEBF7', 'BDD7EE', '9BC2E6'}
# fonds clairs de total / info -> bleu clair de la charte
CLAIRS = {'EEF2F7', 'E8EEF2', 'E7EDF4', 'F2F2F2'}
# titres colorés -> bleu marine
TITRES = {'102E38', '135565', '1D2733', '44505E'}
GRIS_TXT = {'6B7685', '8A94A0', '5F6B76', '8A99A8'}


def _rgb(c):
    try:
        v = c.rgb if c is not None else None
        return v[-6:].upper() if isinstance(v, str) else None
    except Exception:
        return None


def harmoniser(wb, feuilles=None, police='Calibri', taille=10, cellules=None):
    """Met les feuilles (toutes par défaut) à la charte. cellules : [(feuille, ligne, colonne)] à traiter en plus."""
    cibles = [wb[n] for n in feuilles] if feuilles else wb.worksheets
    for ws in cibles:
        for row in ws.iter_rows():
            for c in row:
                _cellule(c, police, taille)
    for nom, r, col in cellules or []:
        _cellule(wb[nom].cell(r, col), police, taille)


def _cellule(c, police, taille):
    f = c.font
    fond = _rgb(c.fill.fgColor) if c.fill is not None and c.fill.fill_type == 'solid' else None
    coul = _rgb(f.color) if f is not None and f.color is not None else None
    sz = f.sz if f is not None and f.sz else None
    entete = fond in ENTETES
    if entete:
        c.fill = PatternFill('solid', fgColor=NAVY)
        coul, gras = 'FFFFFF', True
        c.alignment = Alignment(horizontal=c.alignment.horizontal or 'center', vertical='center', wrap_text=True)
    else:
        gras = bool(f.b) if f is not None else False
        if fond in CLAIRS:
            c.fill = PatternFill('solid', fgColor=TOTAL)
        elif fond == 'FFFBEA':
            c.fill = PatternFill('solid', fgColor='FFF2CC')   # cases à remplir, comme le modèle
        if coul in TITRES:
            coul = NAVY
        elif coul in GRIS_TXT:
            coul = GRIS
    if sz is None or sz == 11:
        sz = taille
    elif sz >= 13:
        sz = 14 if sz < 16 else 16
        coul = NAVY if coul in (None, '000000') else coul
        gras = True
    c.font = Font(name=police, size=sz, bold=gras, italic=bool(f.i) if f is not None else False,
                  color=coul, underline=f.u if f is not None else None)
