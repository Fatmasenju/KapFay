# -*- coding: utf-8 -*-
"""Recopie la mise en forme des fichiers de référence, cellule par cellule, sur les fichiers générés.

Chaque ligne générée est rapprochée d'une ligne « modèle » du fichier de référence (titre, section, en-tête de tableau,
ligne de données, ligne total, ligne client / facture des fiches…) et en reprend le style colonne par colonne :
police, couleur, remplissage, format des nombres, alignement, bordures, hauteur de ligne, fusions."""
import copy, os, re
from openpyxl import load_workbook

from kapfay_chemins import ICI, CODE  # ICI = dossier de travail (données), CODE = fichiers de l'application
MODELES = {'Rapport.xlsx': 'modele_rapport.xlsx', 'Flux.xlsx': 'modele_flux.xlsx', 'KPI.xlsx': 'modele_kpi.xlsx'}
_cache = {}
# zones à mise en page fixe : copie cellule à cellule (même position que dans le modèle)
FIXES = {('Rapport.xlsx', '0. Synthèse'): 41, ('Rapport.xlsx', 'Fiche - '): 17, ('Rapport.xlsx', 'Top 10 clients'): 999,
         ('Rapport.xlsx', '1. Par responsable'): 999, ('KPI.xlsx', '0. Synthèse KPI'): 34, ('Flux.xlsx', '0. Synthèse'): 33,
         ('Flux.xlsx', '1. Par responsable'): 999}


def _fixe(modele, titre):
    for (m, t), n in FIXES.items():
        if m == modele and titre.startswith(t):
            return n
    return 0


def _norm(v):
    if v is None:
        return ''
    s = str(v)
    if s.startswith('='):
        return '='
    s = re.sub(r'\d{2}/\d{2}(/\d{4})?', 'D', s)
    s = re.sub(r'\d[\d  .,]*', 'N', s)
    return re.sub(r'\s+', ' ', s).strip().lower()


def _fill(c):
    if c.fill is None or not c.fill.fill_type:
        return ''
    v = c.fill.fgColor.rgb
    return v[-6:] if isinstance(v, str) else ''


def _kind(ws, r, mc):
    b = ws.cell(r, 2)
    vals = [ws.cell(r, c).value for c in range(1, mc + 1)]
    n = sum(v is not None for v in vals)
    if n == 0:
        return 'vide'
    heads = sum(1 for c in range(1, mc + 1) if _fill(ws.cell(r, c)) == '1F3864')
    if heads >= 2:
        return 'entete'
    if r == 2:
        return 'titre'
    if r == 3:
        return 'soustitre'
    f = b.font
    if n == 1 and b.value is not None and f is not None and f.sz and f.sz >= 11.5:
        return 'section'
    if n == 1 and b.value is not None and f is not None and f.i:
        return 'note'
    txt = ' '.join(_norm(v) for v in vals[:4] if v is not None)
    if re.search(r'\btotal\b', txt) or _fill(b) == 'D9E1F2' or _fill(ws.cell(r, 3)) == 'D9E1F2':
        return 'total'
    return 'donnee'


def _cle(ws, r):
    for c in (2, 3):
        v = ws.cell(r, c).value
        if v not in (None, ''):
            return _norm(v)
    return ''


def _plan(ws):
    """Liste des lignes : (ligne, type, clé du bloc, sous-type)."""
    out, bloc = [], None
    mc = min(ws.max_column, 26)
    for r in range(1, ws.max_row + 1):
        k = _kind(ws, r, mc)
        if k == 'entete':
            bloc = tuple(_norm(ws.cell(r, c).value) for c in range(1, mc + 1))
        elif k in ('section', 'titre', 'soustitre'):
            bloc = None
        sous = ''
        if k == 'donnee':
            fb = _fill(ws.cell(r, 4)) or _fill(ws.cell(r, 3))
            if fb in ('EDEDED', 'E7E6E6'):
                sous = 'client'
            elif ws.row_dimensions[r].outlineLevel:
                sous = 'detail'
        out.append((r, k, bloc, sous))
    return out


def _sim(a, b):
    if a is None or b is None:
        return 0
    return sum(1 for x, y in zip(a, b) if x and x == y)


_DEF = None
_STY = {}


def _styles(src):
    k = id(src)
    v = _STY.get(k)
    if v is None:
        v = (copy.copy(src.font), copy.copy(src.fill), copy.copy(src.border), copy.copy(src.alignment), src.number_format)
        _STY[k] = v
    return v


_ARR = {}


def _copier(src, dst):
    k = (id(dst.parent.parent), id(src))
    arr = _ARR.get(k)
    if arr is not None:
        dst._style = copy.copy(arr)
        return
    f, fi, b, a, n = _styles(src)
    dst.font = f
    dst.fill = fi
    dst.border = b
    dst.alignment = a
    dst.number_format = n
    _ARR[k] = copy.copy(dst._style)


def _reset(dst):
    from openpyxl.styles import Font, PatternFill, Border, Alignment
    global _DEF
    if _DEF is None:
        _DEF = (Font(name='Calibri', size=11), PatternFill(), Border(), Alignment())
    dst.font, dst.fill, dst.border, dst.alignment = _DEF
    dst.number_format = 'General'


def appliquer(wb, modele):
    nom = MODELES.get(modele)
    chemin = os.path.join(ICI, 'recouvrement', 'modeles_hai', nom) if nom else None
    if not chemin or not os.path.exists(chemin):
        return
    if chemin not in _cache:
        _cache[chemin] = load_workbook(chemin)
    H = _cache[chemin]
    _ARR.clear()
    for ws in wb.worksheets:
        if ws.title not in H.sheetnames:
            continue
        hs = H[ws.title]
        if ws.title.startswith('Fiche - ') and not any(c.value for c in hs[21]):
            continue
        hp = _plan(hs)
        par_texte = {}
        for r, k, bl, s in hp:
            par_texte.setdefault((_cle(hs, r), k), r)
        entetes = [(r, bl) for r, k, bl, s in hp if k == 'entete']
        lignes_bloc, idx_bloc = {}, {}
        for r, k, bl, s in hp:
            if bl is not None and k in ('donnee', 'total'):
                lignes_bloc.setdefault(bl, []).append((r, k, s))
                idx_bloc.setdefault((bl, k, s, _cle(hs, r)), r)
        best_hb = {}
        valeurs = {}
        fills = {}
        hmc = min(hs.max_column, 26)
        wmc = max(ws.max_column, 2)
        for r, k, bl, s_ in hp:
            if k != 'donnee':
                continue
            for c in range(2, hmc + 1):
                v = hs.cell(r, c).value
                if isinstance(v, str) and v and not v.startswith('=') and not re.match(r'^[A-Z]{1,4}[-\d]', v):
                    valeurs.setdefault((c, _norm(v)), r)
                    fills.setdefault(c, set()).add(_fill(hs.cell(r, c)))
        cols_val = {c for c, f in fills.items() if len(f) > 1}
        fixe = _fixe(modele, ws.title)
        merges_h = {}
        for m in hs.merged_cells.ranges:
            merges_h.setdefault(m.min_row, []).append((m.min_col, m.max_col))
        for r, k, bl, s in _plan(ws):
            src_r = None
            if r <= fixe:
                src_r = r
            elif k in ('titre', 'soustitre'):
                src_r = r
            elif k in ('section', 'note'):
                src_r = par_texte.get((_cle(ws, r), k)) or next((x for x, kk, _, _ in hp if kk == k), None)
            elif k == 'entete':
                best = max(entetes, key=lambda e: _sim(e[1], bl), default=None)
                if best and _sim(best[1], bl) > 0:
                    src_r = best[0]
            elif k in ('donnee', 'total'):
                if bl not in best_hb:
                    cands = [e for e in entetes if _sim(e[1], bl) > 0] if bl is not None else []
                    hb_ = max(cands, key=lambda e: _sim(e[1], bl))[1] if cands else None
                    rows = lignes_bloc.get(hb_, [])
                    defaut = {}
                    for x in rows:
                        defaut.setdefault((x[1], x[2]), x[0])
                        defaut.setdefault((x[1], None), x[0])
                        defaut.setdefault((None, None), x[0])
                    best_hb[bl] = (hb_, defaut)
                hb, defaut = best_hb[bl]
                if hb is not None and defaut:
                    src_r = (idx_bloc.get((hb, k, s, _cle(ws, r))) or defaut.get((k, s)) or defaut.get((k, None))
                             or defaut.get((None, None)))
                else:
                    src_r = par_texte.get((_cle(ws, r), k))
            if not src_r:
                continue
            for c in range(1, wmc + 1):
                d = ws.cell(r, c)
                sc = hs.cell(src_r, c)
                if d.value is None and sc.value is None and not sc.has_style:
                    continue
                if c in cols_val and isinstance(d.value, str) and (c, _norm(d.value)) in valeurs:
                    sc = hs.cell(valeurs[(c, _norm(d.value))], c)
                if sc.has_style:
                    _copier(sc, d)
                elif d.has_style:
                    _reset(d)
            h = hs.row_dimensions[src_r].height
            if h:
                ws.row_dimensions[r].height = h
            for c1, c2 in merges_h.get(src_r, []):
                if k in ('donnee', 'note', 'section') and c2 > c1:
                    try:
                        ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)
                    except Exception:
                        pass
