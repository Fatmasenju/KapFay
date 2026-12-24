# -*- coding: utf-8 -*-
"""Contrôle des rapports PV AGO / AGE pour le Juridique.

Le rapport PV (page PV AGO / AGE) rattache un droit d'enregistrement à un dossier seulement quand il est saisi sur la pièce du PV.
Ce module relit les rapports « PV_AGO_…_Juridique_….xlsx » et « PV_AGE_…_Juridique_….xlsx » et les compare à :
- la caisse (entrées / sorties « Debours Clients ») ;
- les débours Guindy (règlements DEB-…, libellés « PV AGO », « D.E », « droit d'enregistrement »…) ;
- les NH et lignes de prestations (PV d'AG Mixte et factures PV absentes du rapport).

Il produit une copie contrôlée de chaque rapport :
- statuts corrigés quand la preuve est sûre (ou confirmée par l'utilisatrice), colonne « Contrôle KapFay » ;
- onglet « Contrôle caisse et débours » (toutes les remarques et leurs preuves) ;
- onglet « Dossiers absents » (PV facturés ou en NH qui ne sont pas dans le rapport).
Les corrections confirmées sont gardées dans recouvrement/pv_corrections.json et réappliquées à chaque contrôle.
Le rapport d'origine n'est jamais modifié.
"""
import copy
import datetime as dt
import json
import logging
import os
import re

import pandas as pd
from flask import redirect, request, send_file, url_for

from kapfay_chemins import ICI, CODE  # ICI = dossier de travail (données), CODE = fichiers de l'application
REC = os.path.join(ICI, 'recouvrement')
CORR = os.path.join(REC, 'pv_corrections.json')
SORTIE = os.path.join(REC, 'sorties', 'PV contrôlés')
DEPOT = os.path.join(REC, 'pv_controle')

ST = {  # (honoraires payés, droit payé, droit versé) -> statut, comme la page PV
    (False, False, False): 'Rien reçu : en attente de paiement',
    (False, False, True): 'Droit avancé par KAP : à réclamer au client',
    (False, True, False): 'Droit reçu : honoraires KAP en attente',
    (False, True, True): 'Enregistrement lancé – honoraires KAP à réclamer',
    (True, False, False): "Honoraires reçus : attendre le droit d'enregistrement",
    (True, False, True): 'Droit avancé par KAP : à réclamer au client',
    (True, True, False): 'Dossier complet : PV à enregistrer',
    (True, True, True): 'Enregistrement lancé : droit versé aux impôts',
}
EXCLURE = r'CONTRAT|BAIL|LOCATION|TITRE|ATTESTATION|PRESTATION|SEJOUR|S[EÉ]JOUR|QUITUS|TIMBRE|RADIATION|STATUT|CESSION|MONNAIE|RENDU|CONVENTION|RECTIF|COMPL[EÉ]MENT|NON IDENTIF'
PV_REF = r'\bPV\b|PV\s|AGO|\bAGE\b|AGM|MIXTE|D\.\s?E\b|\dD\.?E\b|DROITS? D.?ENREG'
LIB_PV = r"assembl|proc[eè]s.verb|\bPV\b|\bAG[OEM]\b|mixte"
MIXTE = r'mixte|\bAGM\b'


# ======================================================================= lecture
def _sa(s):
    import unicodedata
    return unicodedata.normalize('NFKD', str(s)).encode('ascii', 'ignore').decode().upper()


def rapports_trouves():
    """Les derniers rapports Juridique AGO et AGE (Téléchargements, dépôt KapFay) : {'AGO': chemin, 'AGE': chemin}."""
    h = os.path.expanduser('~')
    dossiers = [DEPOT, os.path.join(h, 'Downloads'), os.path.join(h, 'Téléchargements'), os.path.join(h, 'Downloads', '03 PV AGO - Juridique')]
    best = {}
    for d in dossiers:
        try:
            noms = os.listdir(d)
        except OSError:
            continue
        for n in noms:
            u = _sa(n)
            if n.startswith('~$') or not u.endswith('.XLSX') or 'CONTROL' in u or 'POINTAGE' in u:
                continue
            m = re.match(r'PV_(AGO|AGE)_\d{4}_JURIDIQUE', u)
            if not m:
                continue
            p = os.path.join(d, n)
            if m.group(1) not in best or os.path.getmtime(p) > os.path.getmtime(best[m.group(1)]):
                best[m.group(1)] = p
    return best


def lire_rapport(path, typ):
    import openpyxl
    wb = openpyxl.load_workbook(path)
    lignes = []
    for ws in wb.worksheets:
        hdr = [c.value for c in ws[16]] if ws.max_row >= 16 else []
        if 'N° document' not in hdr or 'Où en est le dossier' not in hdr:
            continue
        ix = {k: hdr.index(k) for k in hdr if k}
        for r in range(17, ws.max_row + 1):
            v = [ws.cell(r, j + 1).value for j in range(len(hdr))]
            if not v[ix['Client']] and not v[ix['N° document']]:
                continue
            lignes.append({'type': typ, 'onglet': ws.title, 'precedent': not ws.title.startswith('PV'), 'row': r,
                           'client': str(v[ix['Client']] or '').strip(), 'cc': str(v[ix['Code client']] or '').strip(),
                           'doc': str(v[ix['N° document']] or '').strip(), 'date': v[ix['Date']],
                           'hon': v[ix['Honoraires KAP payés par le client']] == 'Payé',
                           'droit_txt': v[ix["Droit d'enreg. payé par le client"]],
                           'droit': v[ix["Droit d'enreg. payé par le client"]] == 'Payé',
                           'verse': str(v[ix['Droit versé aux impôts le (par KAP)']] or '').strip(),
                           'statut': v[ix['Où en est le dossier']], 'cols': ix})
    return lignes


def _ext(fichiers, k):
    import rec_moteur as M
    f = fichiers.get(k)
    if not f or not os.path.isfile(f):
        return None
    d = M.lire(f, header=4).dropna(how='all')
    d.columns = [str(c).strip() for c in d.columns]
    return d


def _mt(s):
    return pd.to_numeric(s.astype(str).str.replace(r'[\s \xa0]', '', regex=True).str.replace(',', '.'), errors='coerce').fillna(0)


def preuves(fichiers):
    """Paiements de droit par les clients et versements aux impôts par KAP, par client."""
    import rec_moteur as M
    reg = _ext(fichiers, 'reglements')
    cai = _ext(fichiers, 'caisse')
    pay, sor = [], []
    deja = set()
    if reg is not None:
        reg['d'] = M._dates(reg['Date'])
        reg['cc'] = reg['Code Client'].astype(str).str.strip()
        reg['ref'] = reg['Réference'].astype(str).map(_sa)
        deja = set(reg['Numéro de pièce'].astype(str).str.strip())
        deb = reg[reg['Code'].astype(str).str.startswith('DEB') & reg.ref.str.contains(PV_REF) & ~reg.ref.str.contains(EXCLURE)]
        for _, x in deb.iterrows():
            mt = float(x['Montant'] or 0)
            if mt < 30000:
                continue
            pay.append({'cc': x.cc, 'date': x.d, 'montant': mt, 'piece': f"{x['Code']} ({x['Numéro de pièce']})", 'lib': str(x['Réference']),
                        'types': _types(x.ref, mt)})
    if cai is not None:
        cai['d'] = M._dates(cai['DATE'])
        cai['cc'] = cai['Code Client'].astype(str).str.strip()
        cai['mt'] = _mt(cai['MONTANT TTC'])
        cai['desc'] = cai['Description'].fillna('').astype(str)
        db = cai[cai['MOTIF'].astype(str).str.contains('ebours', na=False)]
        # entrées caisse pas encore passées en débours dans Guindy (ex. « En attente »)
        for _, x in db[db['Type'].astype(str).str.upper().str.startswith('ENTR')].iterrows():
            if str(x['Code']).strip() in deja or x.mt < 50000 or re.search(EXCLURE, _sa(x.desc)):
                continue
            if x.desc.strip() and not re.search(PV_REF, _sa(x.desc)):
                continue
            pay.append({'cc': x.cc, 'date': x.d, 'montant': float(x.mt), 'piece': f"{x['Code']} (entrée caisse, {x['Etat']})",
                        'lib': x.desc or 'Débours client', 'types': _types(_sa(x.desc), x.mt)})
        for _, x in db[db['Type'].astype(str).str.upper() == 'SORTIE'].iterrows():
            u = _sa(x.desc)
            if x.mt < 30000 or (('RENDU' in u or 'RETOUR' in u) and not re.search(PV_REF, u)):
                continue
            sor.append({'cc': x.cc, 'date': x.d, 'montant': float(x.mt), 'piece': str(x['Code']), 'lib': x.desc, 'caisse': str(x['CAISSE']),
                        'types': _premier(u), 'pv': bool(re.search(PV_REF, u))})
    return pay, sor


def _premier(u):
    """Type cité en premier (« PV AGE payé avec la monnaie de l'AGO » = AGE)."""
    t = _types(u, 0)
    if len(t) == 2:
        return ['AGO'] if _sa(u).find('AGO') < re.search(r'\bAGE\b|PV AGE', _sa(u)).start() else ['AGE']
    return t


def _proche(d, verse, jours=60):
    try:
        v = pd.Timestamp(dt.datetime.strptime(verse, '%d/%m/%Y'))
        return abs((v - pd.Timestamp(d)).days) <= jours
    except Exception:
        return False


def _annee(lib):
    m = re.search(r'20(2\d)', str(lib))
    return 2000 + int(m.group(1)) if m else None


def _types(u, mt):
    u = _sa(u)
    a, e = 'AGO' in u, bool(re.search(r'\bAGE\b|PV AGE', u))
    if 'AGM' in u or 'MIXTE' in u:
        return ['AGM']
    if a and e:
        return ['AGO', 'AGE']
    return ['AGO'] if a else ['AGE'] if e else ['?']


# ======================================================================= contrôle
def controler(lignes, pay, sor, corrections):
    """Remarques : [{doc, cc, client, type, certitude, avant, apres, hon, droit, verse, preuve, regle}]."""
    rem = []
    par_cc = {}
    for l in lignes:
        par_cc.setdefault(l['cc'], []).append(l)
    P = pd.DataFrame(pay)
    S = pd.DataFrame(sor)
    fr = lambda d: d.strftime('%d/%m/%Y') if pd.notna(d) else ''
    for cc, L in par_cc.items():
        p = P[P.cc == cc] if len(P) else P
        s = S[S.cc == cc] if len(S) else S
        etat = {l['doc'] + l['onglet']: dict(hon=l['hon'], droit=l['droit'], verse=l['verse']) for l in L}
        # --- A. droit payé par le client mais non rattaché au dossier
        pool = {'AGO': [], 'AGE': [], '?': []}
        for _, x in (p.sort_values('date').iterrows() if len(p) else []):
            for t in x.types:
                pool.setdefault(t if t in pool else '?', []).append(x)
        for t in ('AGO', 'AGE'):
            Lt = [l for l in L if l['type'] == t]
            if not Lt:
                continue
            payes = sum(1 for l in Lt if l['droit'])
            dispo = pool[t][payes:] if len(pool[t]) > payes else []
            restants = [l for l in Lt if not l['droit']]
            if not dispo and pool['?'] and restants:
                dispo = [pool['?'].pop(0)]
            for x in dispo:
                if not restants:
                    break
                an = _annee(x.lib)
                vieux = an is not None and an < dt.date.today().year
                # préférence : l'exercice cité dans le libellé, puis les dossiers où KAP a déjà avancé le droit, puis le plus ancien
                restants.sort(key=lambda l: (l['precedent'] != vieux, not l['verse'], str(l['date'])))
                l = restants.pop(0)
                seul = len(restants) == 0 and len([k for k in Lt if not k['droit']]) == 1
                explicite = t in x.types
                if l['precedent'] and any(not k['precedent'] for k in Lt):
                    cert = 'À vérifier'
                elif seul and explicite and 60000 <= x.montant <= 200000 and x.montant != 60000:
                    cert = 'Sûr'
                elif seul or (l['verse'] and _proche(x.date, l['verse'])):
                    cert = 'Probable'
                else:
                    cert = 'À vérifier'
                e = etat[l['doc'] + l['onglet']]
                e['droit'] = True
                rem.append(_rem(l, cert, 'Droit payé par le client', e,
                                f"Paiement du droit : {x.piece} du {fr(x.date)}, {x.montant:,.0f} F « {x.lib} »".replace(',', ' ')))
        # --- B. droit déjà versé aux impôts mais pas de date dans le rapport
        verses = {l['verse'] for l in L if l['verse']}
        libres = [dict(x) for _, x in (s.sort_values('date').iterrows() if len(s) else []) if fr(x.date) not in verses]
        for l in sorted(L, key=lambda l: (l['precedent'], str(l['date']))):
            e = etat[l['doc'] + l['onglet']]
            if e['verse'] or not e['droit'] or not libres:
                continue
            d0 = pd.Timestamp(l['date']) if l['date'] is not None and not l['precedent'] else None
            cand = [x for x in libres if ((x['pv'] and (l['type'] in x['types'] or '?' in x['types'] or 'AGM' in x['types']))
                                          or (70000 <= x['montant'] <= 90000 and not (x['pv'] and set(x['types']) & {'AGO', 'AGE'} and l['type'] not in x['types'])))
                    and (d0 is None or pd.isna(d0) or x['date'] >= d0 - pd.Timedelta(days=120))]
            if not cand:
                continue
            x = cand[0]
            libres = [y for y in libres if y is not x]
            cert = 'Sûr' if x['pv'] and (l['type'] in x['types']) else 'Probable' if (x['pv'] or abs(x['montant'] - 80000) <= 1000) else 'À vérifier'
            e['verse'] = fr(x['date'])
            rem.append(_rem(l, cert, 'Droit déjà versé aux impôts', e,
                            f"Sortie caisse {x['piece']} du {fr(x['date'])}, {x['montant']:,.0f} F ({x['caisse']}){' « ' + x['lib'] + ' »' if x['lib'] else ''}".replace(',', ' ')))
    # --- une seule remarque par dossier (contrôles A et B fusionnés, certitude la plus faible)
    ordre = ['Sûr', 'Probable', 'À vérifier']
    fus = {}
    for r in rem:
        k = (r['doc'], r['onglet'], r['type'])
        if k in fus:
            f = fus[k]
            f['certitude'] = max(f['certitude'], r['certitude'], key=ordre.index)
            f['regle'] += ' + ' + r['regle'].lower()
            f['preuve'] += ' ; ' + r['preuve']
            f.update(apres=r['apres'], hon=r['hon'], droit=r['droit'], verse=r['verse'])
        else:
            fus[k] = dict(r)
    rem = list(fus.values())
    # --- corrections confirmées par l'utilisatrice
    cles = {(r['doc'], r['type']) for r in rem}
    for l in lignes:
        c = corrections.get(l['doc'])
        if not c or c.get('type') not in (None, l['type']):
            continue
        e = dict(hon=c.get('hon', l['hon']), droit=c.get('droit', l['droit']), verse=c.get('verse', l['verse']))
        rem = [r for r in rem if not (r['doc'] == l['doc'] and r['type'] == l['type'])]
        rem.append(_rem(l, 'Confirmé', 'Correction confirmée', e, c.get('note', '')))
    return rem


def _rem(l, cert, regle, e, preuve):
    apres = ST[(bool(e['hon']), bool(e['droit']), bool(e['verse']))]
    return {'doc': l['doc'], 'cc': l['cc'], 'client': l['client'], 'type': l['type'], 'onglet': l['onglet'], 'row': l['row'],
            'precedent': l['precedent'], 'certitude': cert, 'regle': regle, 'avant': l['statut'], 'apres': apres,
            'hon': bool(e['hon']), 'droit': bool(e['droit']), 'verse': e['verse'] or '', 'preuve': preuve}


def absents(lignes, fichiers, pay, sor):
    """PV facturés / en NH / en devis (AG Mixte) qui ne sont pas dans le rapport."""
    import rec_moteur as M
    docs = {l['doc'] for l in lignes}
    clients_rap = {l['cc'] for l in lignes}
    out = []
    P = pd.DataFrame(pay)
    S = pd.DataFrame(sor)
    debut = pd.Timestamp(dt.date.today().year, 1, 1)
    for k, col_code in (('nh', 'Code'), ('lignes', 'Code'), ('devis', 'Code')):
        d = _ext(fichiers, k)
        if d is None or 'Libellé' not in d:
            continue
        d['d'] = M._dates(d['Date'])
        d['cc'] = d['Code Client'].astype(str).str.strip()
        d = d[d['Libellé'].astype(str).str.contains(LIB_PV, case=False, regex=True) & (d.d >= debut)]
        d = d[~d[col_code].astype(str).str.strip().isin(docs) & ~d[col_code].astype(str).str.startswith('FACT-AVR')]
        mt_col = 'TOTAL TTC' if 'TOTAL TTC' in d else 'Montant TTC' if 'Montant TTC' in d else None
        for code, g in d.groupby(d[col_code].astype(str).str.strip()):
            x = g.iloc[0]
            lib = str(x['Libellé'])
            mixte = bool(re.search(MIXTE, lib, re.I))
            if not mixte and x.cc in clients_rap and k != 'nh':
                continue   # client déjà suivi dans le rapport avec un autre document : pas une absence
            av = _avoir(fichiers, code)
            if av:
                continue
            note = []
            if len(P):
                for _, y in P[(P.cc == x.cc) & (P.date >= x.d - pd.Timedelta(days=60))].iterrows():
                    note.append(f"droit payé : {y.piece} du {y.date:%d/%m/%Y} ({y.montant:,.0f} F)".replace(',', ' '))
            if len(S):
                for _, y in S[(S.cc == x.cc) & (S.date >= x.d - pd.Timedelta(days=30))].iterrows():
                    note.append(f"versé : {y.piece} du {y.date:%d/%m/%Y} ({y.montant:,.0f} F)".replace(',', ' '))
            etat = str(x.get('État Paiement', x.get('Etat Paiement', '')) or '')
            out.append({'cc': x.cc, 'client': str(x['Client']).strip(), 'doc': code, 'date': x.d, 'libelle': lib,
                        'nature': 'AG Mixte' if mixte else 'PV', 'source': {'nh': 'Note d\'honoraires', 'lignes': 'Facture', 'devis': 'Devis'}[k],
                        'montant': float(x[mt_col]) if mt_col else None, 'etat': etat, 'traces': ' ; '.join(note[:4])})
    return sorted(out, key=lambda a: (a['nature'] != 'AG Mixte', a['client']))


_AVR = {}


def _avoir(fichiers, code):
    """La facture est-elle annulée par un avoir ?"""
    f = fichiers.get('factures')
    if not f:
        return False
    k = (f, os.path.getmtime(f))
    if _AVR.get('k') != k:
        d = _ext(fichiers, 'factures')
        s = set()
        if d is not None and 'Code Avoir' in d:
            s = set(d[d['Code Avoir'].astype(str).str.startswith('FACT-AVR')]['Code'].astype(str).str.strip())
        _AVR.update(k=k, s=s)
    return code in _AVR['s']


# ======================================================================= écriture
def ecrire(path_src, typ, rem, abs_, dest):
    """Copie contrôlée du rapport : statuts corrigés (Sûr / Confirmé), colonne « Contrôle KapFay », 2 onglets."""
    import openpyxl
    from openpyxl.comments import Comment
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    wb = openpyxl.load_workbook(path_src)
    jaune = PatternFill('solid', fgColor='FFF2CC')
    vert = PatternFill('solid', fgColor='E2EFDA')
    orange = PatternFill('solid', fgColor='FCE4D6')
    R = [r for r in rem if r['type'] == typ]
    appliquees = 0
    ajout = []
    police = (wb.worksheets[0]['A1'].font.name if wb.worksheets and wb.worksheets[0]['A1'].font else None) or 'Calibri'
    for ws in wb.worksheets:
        hdr = [c.value for c in ws[16]] if ws.max_row >= 16 else []
        if 'Où en est le dossier' not in hdr:
            continue
        ix = {k: hdr.index(k) + 1 for k in hdr if k}
        cc = len([h for h in hdr if h]) + 1
        while ws.cell(16, cc).value not in (None, 'Contrôle caisse / débours', 'Contrôle KapFay'):
            cc += 1
        h = ws.cell(16, cc, 'Contrôle caisse / débours')
        ajout.append((ws.title, 16, cc))
        src = ws.cell(16, ix['Où en est le dossier'])
        h.font, h.fill, h.border, h.alignment = copy.copy(src.font), copy.copy(src.fill), copy.copy(src.border), copy.copy(src.alignment)
        ws.column_dimensions[openpyxl.utils.get_column_letter(cc)].width = 60
        for r in [x for x in R if x['onglet'] == ws.title]:
            row = r['row']
            applique = r['certitude'] in ('Sûr', 'Confirmé')
            if applique:
                appliquees += 1
                vals = {'Honoraires KAP payés par le client': 'Payé' if r['hon'] else 'Non payé',
                        "Droit d'enreg. payé par le client": 'Payé' if r['droit'] else 'Non payé',
                        'Droit versé aux impôts le (par KAP)': r['verse'] or None, 'Où en est le dossier': r['apres']}
                for k, v in vals.items():
                    c = ws.cell(row, ix[k])
                    if str(c.value or '') != str(v or ''):
                        c.value = v
                        c.fill = vert
                txt = f"Corrigé – avant : {r['avant']}. {r['preuve']}"
            else:
                txt = f"{r['certitude']} – {r['regle'].lower()}, statut attendu : {r['apres']}. {r['preuve']}"
            c = ws.cell(row, cc, txt)
            ajout.append((ws.title, row, cc))
            c.fill = vert if applique else (jaune if r['certitude'] == 'Probable' else orange)
            c.alignment = Alignment(wrap_text=True, vertical='top')
    gras = Font(bold=True)
    bleu = PatternFill('solid', fgColor='DDEBF7')
    fin = Side(style='thin', color='BFBFBF')
    bord = Border(left=fin, right=fin, top=fin, bottom=fin)

    def onglet(titre, intro, cols, lignes, larg):
        if titre in wb.sheetnames:
            del wb[titre]
        W = wb.create_sheet(titre)
        W['A1'] = titre
        W['A1'].font = Font(bold=True, size=14)
        W['A2'] = intro
        W['A2'].font = Font(italic=True, color='595959')
        for j, t in enumerate(cols, 1):
            c = W.cell(4, j, t)
            c.font, c.fill, c.border = gras, bleu, bord
            c.alignment = Alignment(wrap_text=True, vertical='center')
        for i, v in enumerate(lignes, 5):
            for j, x in enumerate(v, 1):
                c = W.cell(i, j, x)
                c.border = bord
                c.alignment = Alignment(wrap_text=True, vertical='top')
                if isinstance(x, (dt.date, dt.datetime)):
                    c.number_format = 'DD/MM/YYYY'
                if isinstance(x, float):
                    c.number_format = '#,##0'
            f = {'Sûr': vert, 'Confirmé': vert, 'Probable': jaune, 'À vérifier': orange}.get(v[0])
            if f:
                W.cell(i, 1).fill = f
        for j, w in enumerate(larg, 1):
            W.column_dimensions[openpyxl.utils.get_column_letter(j)].width = w
        W.freeze_panes = 'A5'
        if lignes:
            W.auto_filter.ref = f"A4:{openpyxl.utils.get_column_letter(len(cols))}{len(lignes) + 4}"
        return W, len(lignes)

    onglet('Contrôle caisse et débours',
           "Statuts comparés à la caisse (entrées / sorties « Debours Clients ») et aux débours Guindy. Sûr et Confirmé : corrigés dans le rapport "
           "(cases vertes). Probable et À vérifier : non modifiés, à contrôler.",
           ['Certitude', 'Onglet', 'Client', 'Code client', 'N° document', 'Contrôle', 'Statut du rapport', 'Statut après contrôle', 'Preuve', 'Corrigé dans le rapport'],
           [[r['certitude'], r['onglet'], r['client'], r['cc'], r['doc'], r['regle'], r['avant'], r['apres'], r['preuve'],
             'Oui' if r['certitude'] in ('Sûr', 'Confirmé') else 'Non'] for r in sorted(R, key=lambda r: (['Confirmé', 'Sûr', 'Probable', 'À vérifier'].index(r['certitude']), r['client']))],
           (11, 16, 30, 10, 18, 24, 34, 34, 70, 11))
    W = wb['Contrôle caisse et débours']
    n = max(W.max_row, 5)
    W['L4'], W['M4'] = 'Certitude', 'Nombre'
    for j in (12, 13):
        W.cell(4, j).font, W.cell(4, j).fill, W.cell(4, j).border = gras, bleu, bord
    for i, k in enumerate(['Confirmé', 'Sûr', 'Probable', 'À vérifier'], 5):
        W.cell(i, 12, k).border = bord
        W.cell(i, 13, f'=COUNTIF($A$5:$A${n},L{i})').border = bord
    W.cell(9, 12, 'Total').font = gras
    W.cell(9, 13, '=SUM(M5:M8)').font = gras
    for j in (12, 13):
        W.cell(9, j).fill, W.cell(9, j).border = PatternFill('solid', fgColor='EEF2F7'), bord
    W.column_dimensions['K'].width = 3
    W.column_dimensions['L'].width = 12
    A = [a for a in abs_ if typ == 'AGO' or a['nature'] != 'AG Mixte'] if typ == 'AGO' else []
    if typ == 'AGO':
        onglet('Dossiers absents',
               "PV d'assemblée (AG Mixte, AGO) facturés, en note d'honoraires ou en devis cette année, mais absents du rapport. Les AG Mixte "
               "(AGO + AGE en une assemblée) ne sont pas suivies par le rapport.",
               ['Nature', 'Client', 'Code client', 'Document', 'Source', 'Date', 'Libellé', 'Montant TTC', 'État', 'Traces caisse / débours'],
               [[a['nature'], a['client'], a['cc'], a['doc'], a['source'], a['date'].to_pydatetime() if pd.notna(a['date']) else None, a['libelle'],
                 a['montant'], a['etat'], a['traces']] for a in A],
               (11, 30, 10, 18, 16, 11, 45, 12, 12, 60))
    for ws in wb.worksheets:
        if ws.title.startswith('PV') or ws.title.startswith('Exercice'):
            if isinstance(ws['A2'].value, str):
                ws['A2'] = ws['A2'].value + f" Contrôlé le {dt.date.today():%d/%m/%Y} avec la caisse et les débours : {sum(1 for r in R if r['onglet'] == ws.title and r['certitude'] in ('Sûr', 'Confirmé'))} statut(s) corrigé(s)."
    import kap_excel
    nouvelles = [n for n in ('Contrôle caisse et débours', 'Dossiers absents') if n in wb.sheetnames]
    kap_excel.harmoniser(wb)   # tout le classeur à la charte des tableaux de référence (Calibri 10)
    for n in nouvelles:
        wb[n].sheet_view.showGridLines = False
    os.makedirs(os.path.dirname(dest), exist_ok=True)
    wb.save(dest)
    return appliquees


# ======================================================================= corrections confirmées
def charger_corr():
    try:
        with open(CORR, encoding='utf-8') as h:
            return json.load(h)
    except Exception:
        return {}


def sauver_corr(c):
    os.makedirs(REC, exist_ok=True)
    with open(CORR, 'w', encoding='utf-8') as h:
        json.dump(c, h, ensure_ascii=False, indent=1)


def tout(fichiers):
    rp = rapports_trouves()
    lignes = []
    for t, p in rp.items():
        lignes += lire_rapport(p, t)
    pay, sor = preuves(fichiers)
    rem = controler(lignes, pay, sor, charger_corr())
    abs_ = absents(lignes, fichiers, pay, sor)
    return rp, lignes, rem, abs_


# ======================================================================= page
PAGE = r"""{% extends 'base' %}{% block contenu %}
<style>.pc-b{background:#fff;border:1px solid var(--bord);border-radius:10px;padding:14px 18px;margin-bottom:16px}.pc-b h3{margin:0 0 6px;font-size:16px}
.cert{display:inline-block;border-radius:9px;padding:1px 8px;font-size:11.5px;font-weight:600}.c-Sûr,.c-Confirmé{background:#e2efda;color:#2e6b1f}.c-Probable{background:#fff2cc;color:#7a5a00}.c-Àvérifier{background:#fce4d6;color:#9c3d00}
.pc-b td{vertical-align:top}.pc-b td.pr{font-size:12.5px;color:#44505e;max-width:420px}</style>
<h2>Contrôle des PV AGO / AGE</h2>
<p class="sous">Relit les rapports PV pour le Juridique et les compare à la caisse et aux débours Guindy. Les statuts sûrs sont corrigés dans une copie du rapport, avec un onglet de contrôle. Le rapport d'origine n'est pas modifié.</p>
{% if msg %}<div class="msg">{{ msg }}</div>{% endif %}{% if err %}<div class="err">{{ err }}</div>{% endif %}
<div class="pc-b"><h3>Rapports contrôlés</h3>
{% for t in ['AGO','AGE'] %}<div>{{ t }} : {% if rp.get(t) %}<b>{{ rp[t]|basename }}</b> <span class="petit">({{ dates[t] }})</span>{% else %}<span class="alerte">aucun rapport trouvé</span>{% endif %}</div>{% endfor %}
<p class="petit">KapFay prend le dernier « PV_AGO_…_Juridique_….xlsx » et « PV_AGE_…_Juridique_….xlsx » de Téléchargements, ou celui déposé ici.</p>
<div class="barre">
 {% if rp %}<form method="post" action="{{ url_for('pv_controle_generer') }}" style="margin:0"><button type="submit">⬇️ Générer les rapports contrôlés</button></form>{% endif %}
 <form method="post" action="{{ url_for('pv_controle_deposer') }}" enctype="multipart/form-data" style="margin:0">
  <label class="btn sec" style="cursor:pointer">📥 Déposer un rapport PV<input type="file" name="f" multiple accept=".xlsx" style="display:none" onchange="this.form.submit()"></label></form>
</div>
{% if sortis %}<p>Derniers rapports contrôlés : {% for s in sortis %}<a href="{{ url_for('pv_controle_fichier', nom=s) }}">{{ s }}</a>{{ ' · ' if not loop.last }}{% endfor %}</p>{% endif %}
</div>
{% if rem is not none %}
<div class="pc-b"><h3>Statuts à corriger ({{ rem|length }})</h3>
<p class="petit">Sûr / Confirmé : corrigé automatiquement. Probable / À vérifier : pas modifié tant que vous ne cliquez pas sur « Confirmer ».</p>
<table><thead><tr><th>Certitude</th><th>Client</th><th>PV</th><th>Document</th><th>Rapport</th><th>Après contrôle</th><th>Preuve</th><th></th></tr></thead><tbody>
{% for r in rem %}<tr><td><span class="cert c-{{ r.certitude|replace(' ','') }}">{{ r.certitude }}</span></td><td><a href="/client/{{ r.cc }}">{{ r.client }}</a><div class="petit">{{ r.cc }}</div></td>
<td>{{ r.type }}{{ ' (exercice précédent)' if r.precedent }}</td><td>{{ r.doc }}</td><td class="petit">{{ r.avant }}</td><td><b>{{ r.apres }}</b></td><td class="pr">{{ r.preuve }}</td>
<td>{% if r.certitude in ['Probable','À vérifier'] %}<form method="post" action="{{ url_for('pv_controle_confirmer') }}"><input type="hidden" name="doc" value="{{ r.doc }}"><input type="hidden" name="type" value="{{ r.type }}">
<input type="hidden" name="hon" value="{{ 1 if r.hon }}"><input type="hidden" name="droit" value="{{ 1 if r.droit }}"><input type="hidden" name="verse" value="{{ r.verse }}"><input type="hidden" name="note" value="{{ r.preuve }}">
<button class="sec" type="submit">Confirmer</button></form>{% elif r.certitude == 'Confirmé' %}<form method="post" action="{{ url_for('pv_controle_annuler') }}"><input type="hidden" name="doc" value="{{ r.doc }}"><button class="sec" type="submit">Annuler</button></form>{% endif %}</td></tr>{% endfor %}
</tbody></table></div>
<div class="pc-b"><h3>Dossiers absents du rapport ({{ abs_|length }})</h3>
<p class="petit">PV facturés, en NH ou en devis cette année qui ne figurent pas dans le rapport, dont les AG Mixte (non suivies par le rapport PV).</p>
<table><thead><tr><th>Nature</th><th>Client</th><th>Document</th><th>Date</th><th>Libellé</th><th class="num">Montant</th><th>État</th><th>Traces caisse / débours</th></tr></thead><tbody>
{% for a in abs_ %}<tr><td>{{ a.nature }}</td><td><a href="/client/{{ a.cc }}">{{ a.client }}</a></td><td>{{ a.doc }}<div class="petit">{{ a.source }}</div></td><td>{{ a.date.strftime('%d/%m/%Y') if a.date == a.date }}</td>
<td class="petit">{{ a.libelle }}</td><td class="num">{{ a.montant|fcfa if a.montant }}</td><td>{{ a.etat }}</td><td class="pr">{{ a.traces }}</td></tr>{% endfor %}</tbody></table></div>
{% endif %}
<div class="pc-b"><h3>Ajouter une correction</h3>
<p class="petit">Quand vous savez mieux que Guindy (ex. : le Juridique confirme un paiement). Elle sera appliquée à chaque contrôle.</p>
<form method="post" action="{{ url_for('pv_controle_confirmer') }}" class="barre" style="border:0;padding:0">
 <input type="text" name="doc" placeholder="N° document (ex. FACT-KE-12734-25)" required style="width:230px">
 <select name="type"><option value="">AGO ou AGE</option><option>AGO</option><option>AGE</option></select>
 <label class="petit"><input type="checkbox" name="hon" value="1"> honoraires payés</label>
 <label class="petit"><input type="checkbox" name="droit" value="1"> droit payé par le client</label>
 <label class="petit">versé aux impôts le</label><input type="text" name="verse" placeholder="jj/mm/aaaa" style="width:110px">
 <input type="text" name="note" placeholder="Explication (ex. : paiement du 09/12 = PV AGM 2026)" style="flex:1;min-width:240px">
 <button type="submit">Enregistrer</button>
</form></div>
{% endblock %}"""


def installer(app, rendre, m, ETAT):
    app.jinja_loader.mapping['pv_controle'] = PAGE
    app.jinja_env.filters.setdefault('basename', os.path.basename)
    app.jinja_env.globals['pv_controle_actif'] = True

    def fichiers():
        f = m.fichiers_donnees(ETAT.get('cfg') or m.charger_config())
        return {k: v for k, v in f.items() if isinstance(v, str)}

    def sortis():
        try:
            return sorted([n for n in os.listdir(SORTIE) if n.endswith('.xlsx')], key=lambda n: os.path.getmtime(os.path.join(SORTIE, n)), reverse=True)[:2]
        except OSError:
            return []

    @app.route('/pv/controle')
    def pv_controle():
        err = request.args.get('err')
        rp, rem, abs_ = {}, None, []
        try:
            rp, lignes, rem, abs_ = tout(fichiers())
            rem = sorted(rem, key=lambda r: (['Confirmé', 'Sûr', 'Probable', 'À vérifier'].index(r['certitude']), r['client']))
        except Exception as e:
            logging.exception('Contrôle PV')
            err = err or f"Contrôle impossible : {e}"
        dates = {t: dt.datetime.fromtimestamp(os.path.getmtime(p)).strftime('%d/%m/%Y %Hh%M') for t, p in rp.items()}
        return rendre('pv_controle', titre='Contrôle PV', page='pv_controle', rp=rp, dates=dates, rem=rem, abs_=abs_, sortis=sortis(),
                      msg=request.args.get('msg'), err=err)

    @app.route('/pv/controle/deposer', methods=['POST'])
    def pv_controle_deposer():
        os.makedirs(DEPOT, exist_ok=True)
        n = 0
        for f in request.files.getlist('f'):
            if f and f.filename and re.match(r'PV_(AGO|AGE)_\d{4}_JURIDIQUE', _sa(os.path.basename(f.filename))):
                f.save(os.path.join(DEPOT, os.path.basename(f.filename)))
                n += 1
        if not n:
            return redirect(url_for('pv_controle', err="Déposez un fichier « PV_AGO_2026_Juridique_….xlsx » ou « PV_AGE_2026_Juridique_….xlsx »."))
        return redirect(url_for('pv_controle', msg=f'{n} rapport(s) déposé(s).'))

    @app.route('/pv/controle/generer', methods=['POST'])
    def pv_controle_generer():
        try:
            rp, lignes, rem, abs_ = tout(fichiers())
            noms, nb = [], 0
            for t, p in rp.items():
                b = os.path.splitext(os.path.basename(p))[0]
                dest = os.path.join(SORTIE, f"{b} - contrôlé.xlsx")
                nb += ecrire(p, t, rem, abs_, dest)
                noms.append(os.path.basename(dest))
        except PermissionError:
            return redirect(url_for('pv_controle', err="Un rapport contrôlé est ouvert dans Excel : fermez-le puis recommencez."))
        except Exception as e:
            logging.exception('Contrôle PV : écriture')
            return redirect(url_for('pv_controle', err=f"Écriture impossible : {e}"))
        return redirect(url_for('pv_controle', msg=f"{len(noms)} rapport(s) contrôlé(s), {nb} statut(s) corrigé(s). Fichiers dans recouvrement\\sorties\\PV contrôlés."))

    @app.route('/pv/controle/fichier/<path:nom>')
    def pv_controle_fichier(nom):
        p = os.path.join(SORTIE, os.path.basename(nom))
        if not os.path.isfile(p):
            return redirect(url_for('pv_controle', err='Fichier introuvable.'))
        return send_file(p, as_attachment=True, download_name=os.path.basename(p))

    @app.route('/pv/controle/confirmer', methods=['POST'])
    def pv_controle_confirmer():
        f = request.form
        doc = f.get('doc', '').strip().upper()
        if not doc:
            return redirect(url_for('pv_controle'))
        c = charger_corr()
        c[doc] = {'type': f.get('type') or None, 'hon': bool(f.get('hon')), 'droit': bool(f.get('droit')), 'verse': f.get('verse', '').strip(),
                  'note': f.get('note', '').strip(), 'le': dt.datetime.now().isoformat(timespec='minutes')}
        sauver_corr(c)
        return redirect(url_for('pv_controle', msg=f'Correction enregistrée pour {doc}. Cliquez sur « Générer les rapports contrôlés ».'))

    @app.route('/pv/controle/annuler', methods=['POST'])
    def pv_controle_annuler():
        c = charger_corr()
        c.pop(request.form.get('doc', ''), None)
        sauver_corr(c)
        return redirect(url_for('pv_controle', msg='Correction retirée.'))
