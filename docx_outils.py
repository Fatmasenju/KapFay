# -*- coding: utf-8 -*-
"""Fonctions utilitaires Word : remplacement de texte sans casser la mise en forme,
acceptation des modifications suivies, remplissage du tableau des factures."""
import copy
import re

from docx.oxml.ns import qn

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
XML_SPACE = '{http://www.w3.org/XML/1998/namespace}space'


# ---------------------------------------------------------------- parcours
def _parts(doc):
    vus, parts = set(), []
    for p in [doc.part] + [h.part for s in doc.sections
                           for h in (s.header, s.first_page_header, s.even_page_header,
                                     s.footer, s.first_page_footer, s.even_page_footer)]:
        if id(p) not in vus:
            vus.add(id(p))
            parts.append(p)
    return parts


def tous_paragraphes(doc):
    """Tous les éléments <w:p> du document, en-têtes et pieds compris."""
    for part in _parts(doc):
        for p in part.element.iter(W + 'p'):
            yield p


def texte_p(p_el):
    return ''.join(t.text or '' for t in p_el.iter(W + 't'))


# ---------------------------------------------------------------- modifs suivies
def accepter_modifications(doc):
    for part in _parts(doc):
        root = part.element
        for tag in ('del', 'moveFrom'):
            for el in list(root.iter(W + tag)):
                el.getparent().remove(el)
        for tag in ('ins', 'moveTo'):
            for el in list(root.iter(W + tag)):
                parent = el.getparent()
                i = parent.index(el)
                for ch in list(el):
                    parent.insert(i, ch)
                    i += 1
                parent.remove(el)
        for tag in ('rPrChange', 'pPrChange', 'sectPrChange', 'tblPrChange', 'trPrChange',
                    'tcPrChange', 'numberingChange', 'commentRangeStart', 'commentRangeEnd',
                    'moveFromRangeStart', 'moveFromRangeEnd', 'moveToRangeStart', 'moveToRangeEnd'):
            for el in list(root.iter(W + tag)):
                el.getparent().remove(el)
        for ref in list(root.iter(W + 'commentReference')):
            run = ref.getparent()
            run.getparent().remove(run)
    return doc


# ---------------------------------------------------------------- remplacement
def remplacer_dans_p(p_el, motif, remplacement, flags=0):
    """Remplace une expression régulière dans un paragraphe, même si le texte est
    réparti sur plusieurs « runs ». La mise en forme du premier caractère trouvé
    est conservée. Renvoie le nombre de remplacements."""
    ts = [t for t in p_el.iter(W + 't')]
    if not ts:
        return 0
    n = 0
    while True:
        textes = [t.text or '' for t in ts]
        plein = ''.join(textes)
        m = re.search(motif, plein, flags)
        if not m or m.start() == m.end():
            return n
        rep = m.expand(remplacement) if isinstance(remplacement, str) else remplacement(m)
        debut, fin = m.start(), m.end()
        pos = 0
        premier = True
        for t, tx in zip(ts, textes):
            a, b = pos, pos + len(tx)
            pos = b
            if b <= debut or a >= fin:
                continue
            s = max(debut, a) - a
            e = min(fin, b) - a
            if premier:
                t.text = tx[:s] + rep + tx[e:]
                premier = False
            else:
                t.text = tx[:s] + tx[e:]
            t.set(XML_SPACE, 'preserve')
        n += 1
        if n > 50:
            return n


def remplacer_partout(doc, motif, remplacement, flags=0):
    n = 0
    for p in tous_paragraphes(doc):
        n += remplacer_dans_p(p, motif, remplacement, flags)
    return n


def remplir_balises(doc, valeurs):
    """Remplace {{BALISE}} par sa valeur partout dans le document."""
    def rep(m):
        cle = m.group(1).strip().upper()
        return str(valeurs.get(cle, m.group(0)))
    for p in tous_paragraphes(doc):
        if '{' in texte_p(p):
            remplacer_dans_p(p, r'\{\{\s*([A-Za-z0-9_]+)\s*\}\}', rep)


# ---------------------------------------------------------------- tableau factures
def trouver_tableau_factures(doc):
    for t in doc.tables:
        if t.rows and 'facture' in t.rows[0].cells[0].text.lower():
            return t
    return None


def _ecrire_cellule(cell, texte, gras=None, align=None):
    p = cell.paragraphs[0]
    for extra in cell.paragraphs[1:]:
        extra._p.getparent().remove(extra._p)
    runs = p.runs
    if runs:
        runs[0].text = texte
        for r in runs[1:]:
            r._r.getparent().remove(r._r)
        run = runs[0]
    else:
        run = p.add_run(texte)
    if gras is not None:
        run.bold = gras
    if align is not None:
        p.alignment = align


def _largeurs(t, largeurs_cm):
    from docx.shared import Cm
    from docx.oxml import OxmlElement
    tbl = t._tbl
    grid = tbl.tblGrid
    cols = grid.findall(qn('w:gridCol'))
    for gc, w in zip(cols, largeurs_cm):
        gc.set(qn('w:w'), str(int(Cm(w).twips)))
    tblPr = tbl.tblPr
    lay = tblPr.find(qn('w:tblLayout'))
    if lay is None:
        lay = OxmlElement('w:tblLayout')
        tblPr.append(lay)
    lay.set(qn('w:type'), 'fixed')
    tw = tblPr.find(qn('w:tblW'))
    if tw is None:
        tw = OxmlElement('w:tblW')
        tblPr.append(tw)
    tw.set(qn('w:type'), 'dxa')
    tw.set(qn('w:w'), str(int(Cm(sum(largeurs_cm)).twips)))
    for row in t.rows:
        for cell, w in zip(row.cells, largeurs_cm):
            cell.width = Cm(w)


def _ecrire(cell, texte, gras=False, align=None, taille=9):
    from docx.shared import Pt
    _ecrire_cellule(cell, texte, gras=gras, align=align)
    for r in cell.paragraphs[0].runs:
        r.font.size = Pt(taille)
        r.italic = False
    pf = cell.paragraphs[0].paragraph_format
    pf.space_before = Pt(1)
    pf.space_after = Pt(1)
    pf.first_line_indent = Pt(0)
    pf.left_indent = Pt(0)
    pf.right_indent = Pt(0)


def remplir_tableau(doc, lignes, total, largeurs_cm=None):
    """lignes : liste de tuples (n°, date, nature, ttc, réglé, solde) déjà formatés."""
    from docx.enum.text import WD_ALIGN_PARAGRAPH as AL
    from docx.shared import Pt
    t = trouver_tableau_factures(doc)
    if t is None:
        return False
    nbcol = len(t.rows[0].cells)
    if largeurs_cm is None:
        largeurs_cm = (2.7, 1.9, 4.6, 2.1, 2.0, 2.1, 1.6) if nbcol >= 7 else (3.1, 2.0, 5.6, 2.3, 2.1, 2.3)
    modele = copy.deepcopy(t.rows[1]._tr) if len(t.rows) > 1 else copy.deepcopy(t.rows[0]._tr)
    for row in list(t.rows)[1:]:
        row._tr.getparent().remove(row._tr)
    aligns = [AL.LEFT, AL.CENTER, AL.LEFT, AL.RIGHT, AL.RIGHT, AL.RIGHT, AL.CENTER]
    for ligne in lignes:
        t._tbl.append(copy.deepcopy(modele))
        row = t.rows[-1]
        for i, val in enumerate(ligne[:len(row.cells)]):
            _ecrire(row.cells[i], val, align=aligns[min(i, 6)])
    t._tbl.append(copy.deepcopy(modele))
    row = t.rows[-1]
    for i, val in zip((3, 4, 5), total):
        _ecrire(row.cells[i], val, gras=True, align=AL.RIGHT)
    if nbcol >= 7:
        _ecrire(row.cells[6], '', gras=True)
    fus = row.cells[0].merge(row.cells[2])
    _ecrire(fus, 'TOTAL', gras=True, align=AL.RIGHT)
    _largeurs(t, largeurs_cm)
    for c in t.rows[0].cells:   # en-tête : même neutralisation du retrait
        for p in c.paragraphs:
            p.paragraph_format.first_line_indent = Pt(0)
    # en-tête répété si le tableau passe sur plusieurs pages
    from docx.oxml import OxmlElement
    trPr = t.rows[0]._tr.get_or_add_trPr()
    if trPr.find(qn('w:tblHeader')) is None:
        trPr.append(OxmlElement('w:tblHeader'))
    return True


def inserer_paragraphe_apres(p_el, texte):
    """Copie le paragraphe p_el (mise en forme comprise) juste après lui, avec un autre texte."""
    nouveau = copy.deepcopy(p_el)
    ts = list(nouveau.iter(W + 't'))
    for t in ts[1:]:
        t.text = ''
    if ts:
        ts[0].text = texte
        ts[0].set(XML_SPACE, 'preserve')
    p_el.addnext(nouveau)
    return nouveau
