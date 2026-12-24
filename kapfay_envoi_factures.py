# -*- coding: utf-8 -*-
"""Envoi des factures du mois : quels clients n'ont pas reçu leur facture mensuelle.

Sources (dossier donnees/) :
- l'extract Guindy « detailtransactionmails » (une ligne par facture et par adresse e-mail) ;
- l'extract des factures (date de la facturation du mois, montants, modalité) ;
- la Répartition des paramètres de recouvrement (PIC, statut du client).

Quatre listes :
1. Facture non reçue : aucune adresse du client ne l'a reçue (adresse rejetée, pas d'e-mail…).
2. Adresse à corriger : reçue sur une adresse, mais une autre adresse est en échec.
3. Facture non envoyée : facture de la facturation du mois absente de l'extract des mails.
4. Pas facturé ce mois-ci : client facturé en mensuel le mois d'avant, sans facture mensuelle ce mois-ci.
"""
import datetime as dt
import io
import logging
import os
import re
import unicodedata

import pandas as pd
from flask import redirect, request, send_file, url_for

from kapfay_chemins import ICI, CODE  # ICI = dossier de travail (données), CODE = fichiers de l'application
DONNEES = os.path.join(ICI, 'donnees')
REC = os.path.join(ICI, 'recouvrement')
MOIS = ['janvier', 'février', 'mars', 'avril', 'mai', 'juin', 'juillet', 'août', 'septembre', 'octobre', 'novembre', 'décembre']
_C = {}


def _sa(s):
    return unicodedata.normalize('NFKD', str(s)).encode('ascii', 'ignore').decode().lower()


def est_extract_mails(nom):
    n = re.sub(r'^[0-9a-f]{8}-', '', _sa(os.path.basename(nom)))
    if ' - ' in n:
        return False   # rapport produit par KapFay, pas un extract Guindy
    n = re.sub(r'[ _-]+', '', n)
    return n.startswith('detailtransactionmail') and re.search(r'\.xls[xm]?$', n) and not n.startswith('~$')


def _date_fichier(path):
    try:
        d = pd.read_excel(path, header=None, nrows=4, usecols=[0])
        for v in d[0].tolist():
            m = re.search(r'(\d{2})-(\d{2})-(\d{4})', str(v))
            if m:
                return dt.date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
    except Exception:
        pass
    return dt.date.fromtimestamp(os.path.getmtime(path))


def extracts_mails():
    """Tous les extracts de mails du dossier donnees, du plus récent au plus ancien : [(chemin, date)]."""
    try:
        noms = os.listdir(DONNEES)
    except OSError:
        return []
    out = []
    for n in noms:
        p = os.path.join(DONNEES, n)
        if os.path.isfile(p) and est_extract_mails(n):
            k = (p, os.path.getmtime(p))
            if k not in _C:
                _C[k] = _date_fichier(p)
            out.append((p, _C[k]))
    return sorted(out, key=lambda x: (x[1], os.path.getmtime(x[0])), reverse=True)


def lire_mails(path):
    d = pd.read_excel(path, header=4, dtype=str)
    d.columns = [str(c).strip() for c in d.columns]
    d = d.dropna(subset=['Facture'])
    for c in ('Code Client', 'Client', 'Contact', 'Email', 'Facture', 'Mail Envoyé', 'Mail Reçu', 'Statut'):
        d[c] = d[c].fillna('').astype(str).str.strip() if c in d else ''
    return d


def motif(statut, envoye, email):
    """Le statut technique de Guindy en mots simples."""
    s = _sa(statut)
    if not email:
        return "Pas d'adresse e-mail dans Guindy"
    if envoye != 'Oui':
        return 'Mail non parti'
    if 'bounce' in s:
        return 'Adresse rejetée (n\'existe plus ou mal écrite)'
    if 'mx info' in s or 'ptr record' in s:
        return 'Domaine de l\'adresse introuvable (faute de frappe ?)'
    if 'junkmail' in s or 'spam' in s or 'rbl' in s:
        return 'Bloqué comme spam par le serveur du client'
    if 'timeout' in s or 'dial' in s:
        return 'Serveur du client injoignable'
    if 'inconnu' in s:
        return 'Statut inconnu (à vérifier)'
    return statut or 'Non reçu'


def analyser(f_mails, f_factures, f_params=None):
    import rec_moteur as M
    m = lire_mails(f_mails)
    fac = M.lire(f_factures, header=4).dropna(how='all')
    fac.columns = [str(c).strip() for c in fac.columns]
    fac['Code'] = fac['Code'].astype(str).str.strip()
    fac['cc'] = fac['Code Client'].astype(str).str.strip()
    fac['d'] = M._dates(fac['Date'])
    fac['mod'] = fac.get('Modalité De Facturation', pd.Series('', index=fac.index)).astype(str).str.strip()
    fac['ttc'] = pd.to_numeric(fac['Montant'], errors='coerce').fillna(0) - pd.to_numeric(fac.get('Réduction', 0), errors='coerce').fillna(0)
    fac = fac[fac.Code.str.startswith('FACT-') & ~fac.Code.str.startswith('FACT-AVR')]
    infos = fac.set_index('Code')

    # PIC et statut client
    pic, statut = {}, {}
    try:
        prm = M.Params(f_params or os.path.join(REC, 'parametres_recouvrement.xlsx'))
        pic = prm.rep['Responsable (PIC)'].to_dict()
        statut = prm.rep['Statut client'].to_dict()
    except Exception:
        logging.exception('Envoi des factures : paramètres')
    P = lambda cc: pic.get(cc) or 'NON AFFECTÉ'

    # date de la facturation du mois = date la plus fréquente des factures de l'extract des mails
    dts = fac[fac.Code.isin(set(m.Facture))].d
    if dts.empty:
        raise ValueError("Les factures de l'extract des mails ne sont pas dans l'extract des factures : déposez un extract des factures plus récent.")
    run = dts.mode().iloc[0]
    res = {'run': run.date(), 'mois': f"{MOIS[run.month - 1]} {run.year}", 'fichier': os.path.basename(f_mails),
           'date_mails': _date_fichier(f_mails), 'date_factures': fac.d.max().date()}

    def ligne(cc, client, fa):
        x = infos.loc[fa] if fa in infos.index else None
        if isinstance(x, pd.DataFrame):
            x = x.iloc[0]
        return {'cc': cc, 'client': client, 'pic': P(cc), 'statut': statut.get(cc, 'Actif'), 'facture': fa,
                'montant': float(x.ttc) if x is not None else None, 'modalite': (x['mod'] if x is not None else '')}

    # 1 et 2 : par facture, adresses reçues / en échec
    non_recues, a_corriger = [], []
    for fa, g in m.groupby('Facture', sort=False):
        ok = g[g['Mail Reçu'] == 'Oui']
        ko = g[g['Mail Reçu'] != 'Oui']
        if ko.empty:
            continue
        cc, client = g['Code Client'].iloc[0], g['Client'].iloc[0]
        l = ligne(cc, client, fa)
        l['echecs'] = [{'email': r.Email or '—', 'motif': motif(r.Statut, r['Mail Envoyé'], r.Email)} for _, r in ko.iterrows()]
        l['recues'] = [r.Email for _, r in ok.iterrows()]
        (a_corriger if not ok.empty else non_recues).append(l)

    # 3 : factures de la facturation du mois absentes de l'extract des mails
    du_run = fac[(fac.d == run) & ~fac.Code.isin(set(m.Facture))]
    non_envoyees = []
    for _, x in du_run.iterrows():
        l = ligne(x.cc, str(x.Client).strip(), x.Code)
        non_envoyees.append(l)

    # 4 : clients mensuels facturés le mois précédent, sans facture mensuelle ce mois-ci
    mens = fac[fac['mod'].str.lower() == 'mensuel']
    mois = mens.d.dt.to_period('M')
    p_run = run.to_period('M')
    avant = mens[mois == p_run - 1]
    ce_mois = set(mens[mois == p_run].cc)
    pas_factures, termines = [], 0
    for cc, g in avant.groupby('cc'):
        if cc in ce_mois:
            continue
        st = statut.get(cc, 'Actif')
        if _sa(st).startswith('terminat'):
            termines += 1
            continue
        x = g.sort_values('d').iloc[-1]
        pas_factures.append({'cc': cc, 'client': str(x.Client).strip(), 'pic': P(cc), 'statut': st, 'facture': x.Code,
                             'montant': float(x.ttc), 'date': x.d.date(), 'modalite': 'Mensuel'})

    lignes_ko = []
    for _, x in m[m['Mail Reçu'] != 'Oui'].iterrows():
        lignes_ko.append({'cc': x['Code Client'], 'client': x['Client'], 'contact': x['Contact'], 'email': x['Email'], 'tel': x.get('Téléphone', ''),
                          'facture': x['Facture'], 'envoye': x['Mail Envoyé'], 'recu': x['Mail Reçu'], 'statut': x['Statut'],
                          'motif': motif(x['Statut'], x['Mail Envoyé'], x['Email']), 'pic': P(x['Code Client'])})
    m['_pic'] = m['Code Client'].map(P)
    stats = []
    for p_, g in m.groupby('_pic'):
        fr_ = g.groupby('Facture')['Mail Reçu'].apply(lambda s_: (s_ == 'Oui').any())
        stats.append({'pic': p_, 'envoyes': int((g['Mail Envoyé'] == 'Oui').sum()), 'recus': int((g['Mail Reçu'] == 'Oui').sum()),
                      'non_recus': int((g['Mail Reçu'] != 'Oui').sum()), 'factures': int(len(fr_)), 'factures_ko': int((~fr_).sum())})
    ent = fac.drop_duplicates('cc', keep='last').set_index('cc')['Entité'].astype(str).str.strip().to_dict() if 'Entité' in fac else {}
    nomcl = fac.drop_duplicates('cc', keep='last').set_index('cc')['Client'].astype(str).str.strip().to_dict()
    repartition = [(cc, ent.get(cc, ''), nomcl.get(cc, ''), p_, statut.get(cc, 'Actif')) for cc, p_ in sorted(pic.items())]
    res.update(chemin=f_mails, lignes_ko=lignes_ko, stats=sorted(stats, key=lambda x: x['pic']), repartition=repartition,
               pic_de={cc: P(cc) for cc in set(m['Code Client'])},
               factures_par_pic={x['pic']: x['factures'] for x in stats}, pics_tous=sorted(set(m['_pic'])),
               n_mails=int((m['Mail Envoyé'] == 'Oui').sum()), n_mails_recus=int((m['Mail Reçu'] == 'Oui').sum()),
               n_mails_ko=int((m['Mail Reçu'] != 'Oui').sum()))
    tri = lambda L: sorted(L, key=lambda l: (l['pic'], l['client']))
    res.update(non_recues=tri(non_recues), a_corriger=tri(a_corriger), non_envoyees=tri(non_envoyees), pas_factures=tri(pas_factures),
               termines=termines, n_factures=int(m.Facture.nunique()), n_clients=int(m['Code Client'].nunique()),
               n_recues=int(m.groupby('Facture')['Mail Reçu'].apply(lambda s: (s == 'Oui').any()).sum()),
               mois_avant=f"{MOIS[(p_run - 1).month - 1]} {(p_run - 1).year}")
    res['pics'] = sorted({l['pic'] for k in ('non_recues', 'a_corriger', 'non_envoyees', 'pas_factures') for l in res[k]})
    return res


def excel(res, pic=''):
    """Le rapport du mois, au format du fichier de suivi du cabinet (novembre) :
    Synthèse · Detail Transaction Mails (+ PIC FINANCE en XLOOKUP) · Mails à renvoyer · Non reçus · Non envoyées · Pas facturés · Repartition."""
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter as L
    gras, entete_fill = Font(bold=True), PatternFill('solid', fgColor='DDEBF7')
    fin = Side(style='thin', color='BFBFBF')
    bord = Border(left=fin, right=fin, top=fin, bottom=fin)

    def entete(ws, row, cols):
        for j, t in enumerate(cols, 1):
            c = ws.cell(row, j, t)
            c.font, c.fill, c.border = gras, entete_fill, bord
            c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    src = openpyxl.load_workbook(res['chemin'], data_only=True).worksheets[0]
    wb = openpyxl.Workbook()
    Y = wb.active
    Y.title = 'Synthèse'

    # ---- Detail Transaction Mails : l'extract tel quel + PIC FINANCE (XLOOKUP sur Repartition, comme d'habitude)
    D = wb.create_sheet('Detail Transaction Mails')
    D['A1'] = src['A1'].value or 'Detail Transaction Mails'
    D['A1'].font = Font(bold=True, size=14)
    D['A3'] = src['A3'].value
    ncol = 10
    for j in range(1, ncol + 1):
        D.cell(5, j, src.cell(5, j).value)
    D.cell(5, ncol + 1, 'PIC FINANCE')
    entete(D, 5, [D.cell(5, j).value for j in range(1, ncol + 2)])
    r = 6
    for row in src.iter_rows(min_row=6, max_col=ncol, values_only=True):
        if not any(v not in (None, '') for v in row):
            continue
        cc = str(row[0] or '').strip()
        if pic and res['pic_de'].get(cc, 'NON AFFECTÉ') != pic:
            continue
        for j, v in enumerate(row, 1):
            D.cell(r, j, v)
        D.cell(r, ncol + 1, f'=_xlfn.XLOOKUP(A{r},Repartition!$A:$A,Repartition!$D:$D,"NON AFFECTÉ")')
        r += 1
    dern = r - 1
    for col, w in zip('ABCDEFGHIJK', (12, 45, 18, 34, 12, 18, 12, 11, 26, 9, 14)):
        D.column_dimensions[col].width = w
    D.auto_filter.ref = f'A5:K{max(dern, 5)}'
    D.freeze_panes = 'A6'
    rouge = PatternFill('solid', fgColor='FCE4E4')
    for rr in range(6, dern + 1):
        if D.cell(rr, 8).value != 'Oui':
            for j in range(1, ncol + 2):
                D.cell(rr, j).fill = rouge

    # ---- Synthèse : mails envoyés / reçus / non reçus par PIC (formules sur l'onglet Detail)
    Y['A1'] = f"ENVOI DES FACTURES DE {res['mois'].upper()} PAR MAIL"
    Y['A1'].font = Font(bold=True, size=14)
    Y['A2'] = (f"Facturation du {res['run']:%d/%m/%Y} · extract Guindy « Detail Transaction Mails » du {res['date_mails']:%d/%m/%Y}"
               + (f' · {pic}' if pic else ''))
    Y['A2'].font = Font(italic=True, color='595959')
    cols = ['PIC FINANCE', 'Mails envoyés', 'Mails reçus', 'Mails non reçus', '% reçus', 'Factures', 'Factures non reçues', 'Adresses à corriger']
    entete(Y, 4, cols)
    pics = [pic] if pic else res['pics_tous']
    rng = lambda c: f"'Detail Transaction Mails'!${c}$6:${c}${max(dern, 6)}"
    for i, p_ in enumerate(pics):
        rr = 5 + i
        Y.cell(rr, 1, p_)
        Y.cell(rr, 2, f'=COUNTIFS({rng("K")},$A{rr},{rng("G")},"Oui")')
        Y.cell(rr, 3, f'=COUNTIFS({rng("K")},$A{rr},{rng("H")},"Oui")')
        Y.cell(rr, 4, f'=COUNTIFS({rng("K")},$A{rr},{rng("H")},"<>Oui")')
        Y.cell(rr, 5, f'=IF(B{rr}+D{rr}=0,"",C{rr}/(C{rr}+D{rr}))')
        Y.cell(rr, 6, res['factures_par_pic'].get(p_, 0))
        Y.cell(rr, 7, f"=COUNTIFS('Mails à renvoyer'!$B:$B,$A{rr},'Mails à renvoyer'!$F:$F,\"NON\")")
        Y.cell(rr, 8, f"=COUNTIFS('Mails à renvoyer'!$B:$B,$A{rr},'Mails à renvoyer'!$F:$F,\"Oui\")")
    tr = 5 + len(pics)
    Y.cell(tr, 1, 'Total général')
    for j in (2, 3, 4, 6, 7, 8):
        Y.cell(tr, j, f'=SUM({L(j)}5:{L(j)}{tr - 1})')
    Y.cell(tr, 5, f'=IF(C{tr}+D{tr}=0,"",C{tr}/(C{tr}+D{tr}))')
    for rr in range(5, tr + 1):
        for j in range(1, 9):
            c = Y.cell(rr, j)
            c.border = bord
            if rr == tr:
                c.font, c.fill = gras, entete_fill
        Y.cell(rr, 5).number_format = '0.0%'
    Y.cell(tr + 2, 1, "Mails = une ligne par adresse e-mail. Une facture est « non reçue » quand aucune adresse du client ne l'a reçue ; "
                      "« adresse à corriger » quand elle est arrivée sur une adresse mais qu'une autre est en échec.").font = Font(italic=True, size=9, color='595959')
    for col, w in zip('ABCDEFGH', (18, 14, 13, 15, 10, 11, 15, 15)):
        Y.column_dimensions[col].width = w

    # ---- Mails à renvoyer (comme le tableau croisé : Client / PIC FINANCE / Email)
    R = wb.create_sheet('Mails à renvoyer')
    R['A1'] = f"MAILS À RENVOYER - FACTURES DE {res['mois'].upper()}"
    R['A1'].font = Font(bold=True, size=14)
    R['A2'] = "Une ligne par adresse en échec. NON = le client n'a reçu la facture sur aucune adresse."
    R['A2'].font = Font(italic=True, color='595959')
    entete(R, 3, ['Client', 'PIC FINANCE', 'Email', 'Motif', 'Facture', 'Reçue sur une autre adresse ?', 'Nouvelle adresse (à remplir)', 'Renvoyée le'])
    rr = 4
    L_ = sorted([l for l in res['non_recues'] + res['a_corriger'] if not pic or l['pic'] == pic], key=lambda l: l['client'])
    for l in L_:
        for k, e in enumerate(l['echecs']):
            vals = [l['client'] if k == 0 else None, l['pic'] if k == 0 else None, e['email'], e['motif'], l['facture'] if k == 0 else None,
                    ('Oui' if l['recues'] else 'NON') if k == 0 else None, None, None]
            for j, v in enumerate(vals, 1):
                c = R.cell(rr, j, v)
                c.border = bord
            if k == 0 and not l['recues']:
                R.cell(rr, 6).font = Font(bold=True, color='C00000')
            rr += 1
    R.cell(rr, 1, 'Total général').font = gras
    R.cell(rr, 2, f'=COUNTA(A4:A{max(rr - 1, 4)})').font = gras
    R.cell(rr, 3, 'client(s)').font = gras
    for col, w in zip('ABCDEFGH', (40, 14, 36, 40, 18, 14, 30, 12)):
        R.column_dimensions[col].width = w
    R.freeze_panes = 'A4'

    # ---- Non reçus (lignes de l'extract en échec, avec PIC)
    N = wb.create_sheet('Non reçus')
    entete(N, 2, ['Code Client', 'Client', 'Contact', 'Email', 'Téléphone', 'Facture', 'Mail Envoyé', 'Mail Reçu', 'Statut', 'Motif', 'PIC FINANCE'])
    rr = 3
    for x in res['lignes_ko']:
        if pic and x['pic'] != pic:
            continue
        for j, v in enumerate([x['cc'], x['client'], x['contact'], x['email'], x['tel'], x['facture'], x['envoye'], x['recu'], x['statut'], x['motif'], x['pic']], 1):
            N.cell(rr, j, v).border = bord
        rr += 1
    for col, w in zip('ABCDEFGHIJK', (12, 38, 16, 34, 12, 18, 11, 10, 30, 38, 13)):
        N.column_dimensions[col].width = w
    N.auto_filter.ref = f'A2:K{max(rr - 1, 2)}'
    N.freeze_panes = 'A3'

    # ---- Factures non envoyées / clients pas facturés
    for titre, k, cols_, champs in (
            ('Non envoyées', 'non_envoyees', ['Code Client', 'Client', 'Facture', 'Modalité', 'Montant TTC', 'PIC FINANCE', 'Envoyée le (à remplir)'],
             ('cc', 'client', 'facture', 'modalite', 'montant', 'pic', None)),
            ('Pas facturés', 'pas_factures', ['Code Client', 'Client', 'Statut client', 'Dernière facture mensuelle', 'Date', 'Montant TTC', 'PIC FINANCE', 'Explication (à remplir)'],
             ('cc', 'client', 'statut', 'facture', 'date', 'montant', 'pic', None))):
        W = wb.create_sheet(titre)
        W['A1'] = (f"Factures du {res['run']:%d/%m/%Y} absentes de l'extract des mails" if k == 'non_envoyees' else
                   f"Clients facturés en mensuel en {res['mois_avant']}, sans facture mensuelle en {res['mois']}")
        W['A1'].font = Font(bold=True, size=12)
        entete(W, 3, cols_)
        rr = 4
        for l in res[k]:
            if pic and l['pic'] != pic:
                continue
            for j, ch in enumerate(champs, 1):
                v = l.get(ch) if ch else None
                if isinstance(v, dt.date):
                    v = dt.datetime.combine(v, dt.time())
                c = W.cell(rr, j, v)
                c.border = bord
                if isinstance(v, float):
                    c.number_format = '#,##0'
                if isinstance(v, dt.datetime):
                    c.number_format = 'DD/MM/YYYY'
            rr += 1
        jm = champs.index('montant') + 1
        W.cell(rr, 1, 'Total').font = gras
        W.cell(rr, 2, f'=COUNTA(B4:B{max(rr - 1, 4)})').font = gras
        c = W.cell(rr, jm, f'=SUBTOTAL(9,{L(jm)}4:{L(jm)}{max(rr - 1, 4)})')
        c.font, c.number_format = gras, '#,##0'
        for j in range(1, len(cols_) + 1):
            W.cell(rr, j).fill = PatternFill('solid', fgColor='EEF2F7')
            W.cell(rr, j).border = bord
        W.auto_filter.ref = f'A3:{L(len(cols_))}{max(rr - 1, 3)}'
        W.freeze_panes = 'A4'
        for j, w in enumerate((12, 40, 16, 20, 13, 14, 14, 36), 1):
            W.column_dimensions[L(j)].width = w

    # ---- Repartition (pour le XLOOKUP)
    P = wb.create_sheet('Repartition')
    entete(P, 1, ['Code', 'Entité', 'Nom', 'Personne en Charge', 'Statut client'])
    for i, x in enumerate(res['repartition'], 2):
        for j, v in enumerate(x, 1):
            P.cell(i, j, v)
    for col, w in zip('ABCDE', (10, 15, 50, 20, 15)):
        P.column_dimensions[col].width = w
    P.auto_filter.ref = f'A1:E{max(len(res["repartition"]) + 1, 1)}'
    import kap_excel
    kap_excel.harmoniser(wb)
    for ws in (Y, R, N):
        ws.sheet_view.showGridLines = False
    b = io.BytesIO()
    wb.save(b)
    b.seek(0)
    return b

# ======================================================================= rappel mensuel et clôture
def _factures_run(f_factures):
    """Dernière facturation mensuelle de l'extract des factures : (date, set des factures). En cache."""
    import rec_moteur as M
    k = ('run', f_factures, os.path.getmtime(f_factures))
    if k not in _C:
        fac = M.lire(f_factures, header=4).dropna(how='all')
        fac.columns = [str(c).strip() for c in fac.columns]
        fac['d'] = M._dates(fac['Date'])
        fac['Code'] = fac['Code'].astype(str).str.strip()
        mens = fac[fac.get('Modalité De Facturation', pd.Series('', index=fac.index)).astype(str).str.strip().str.lower() == 'mensuel']
        n = mens.groupby('d').size()
        n = n[n >= 50]
        if n.empty:
            _C[k] = (None, set())
        else:
            d = n.index.max()
            _C[k] = (d.date(), set(fac[fac.d == d].Code))
    return _C[k]


def _factures_du_mail(p):
    k = ('fa', p, os.path.getmtime(p))
    if k not in _C:
        try:
            _C[k] = set(lire_mails(p).Facture)
        except Exception:
            _C[k] = set()
    return _C[k]


def extract_pour_run(f_factures, annee=None, mois=None):
    """L'extract des mails qui couvre la facturation mensuelle demandée (par défaut la dernière). Renvoie (chemin, date_run)."""
    import rec_moteur as M
    if annee is None:
        d, codes = _factures_run(f_factures)
    else:
        fac = M.lire(f_factures, header=4).dropna(how='all')
        fac.columns = [str(c).strip() for c in fac.columns]
        fac['d'] = M._dates(fac['Date'])
        g = fac[(fac.d.dt.year == annee) & (fac.d.dt.month == mois)].groupby('d').size()
        g = g[g >= 50]
        if g.empty:
            return None, None
        d = g.index.max()
        codes = set(fac[fac.d == d]['Code'].astype(str).str.strip())
        d = d.date()
    if not d:
        return None, None
    for p, _ in extracts_mails():
        fa = _factures_du_mail(p)
        if fa and len(fa & codes) >= 0.5 * len(fa):
            return p, d
    return None, d


def rappel(f_factures):
    """Les factures du mois sont générées mais aucun extract des mails ne les couvre : {mois, date}."""
    if not f_factures or not os.path.isfile(f_factures):
        return None
    p, d = extract_pour_run(f_factures)
    if p or not d:
        return None
    return {'mois': f"{MOIS[d.month - 1]} {d.year}", 'date': d}


def rapport_cloture(f_factures, annee, mois, dossier, f_params=None):
    """Pour la clôture du mois : écrit « Envoi des factures par mail - <mois>.xlsx ». Renvoie (nom, résumé) ou (None, message)."""
    p, d = extract_pour_run(f_factures, annee, mois)
    lib = f"{MOIS[mois - 1]} {annee}"
    if not d:
        return None, f"Pas de facturation mensuelle trouvée en {lib} dans l'extract des factures."
    if not p:
        return None, (f"Rapport d'envoi des factures de {lib} non inclus : déposez l'extract Guindy « Detail Transaction Mails » "
                      f"de la facturation du {d:%d/%m/%Y} dans Données, puis refaites la préparation.")
    r = analyser(p, f_factures, f_params)
    nom = f"Envoi des factures par mail - {r['mois']}.xlsx"
    with open(os.path.join(dossier, nom), 'wb') as h:
        h.write(excel(r).read())
    return nom, {k: len(r[k]) for k in ('non_recues', 'a_corriger', 'non_envoyees', 'pas_factures')}


BANDEAU = r"""{% set rp = envoi_factures_rappel() if (kf_peut is not defined or kf_peut('/envoi-factures')) else none %}{% if rp %}<div style="display:flex;gap:10px;align-items:center;background:#fff;border:1px solid #f3d9a8;border-left:5px solid #ef8f00;border-radius:8px;padding:10px 14px;margin-bottom:14px">
<b>📬 Les factures de {{ rp.mois }} sont générées</b><span class="petit">Déposez l'extract Guindy « Detail Transaction Mails » pour voir quels clients ne les ont pas reçues.</span>
<a class="btn" style="margin-left:auto" href="/envoi-factures">Déposer</a></div>{% endif %}"""


# ======================================================================= page
PAGE = r"""{% extends 'base' %}{% block contenu %}
<style>
.ef-cartes{display:grid;grid-template-columns:repeat(auto-fit,minmax(190px,1fr));gap:12px;margin:14px 0}
.ef-carte{background:#fff;border:1px solid var(--bord);border-radius:10px;padding:12px 14px;border-top:4px solid #cfd8e3;text-decoration:none;color:inherit}
.ef-carte b{display:block;font-size:24px}.ef-carte span{color:var(--gris);font-size:12.5px}
.ef-carte.rouge{border-top-color:#c62828}.ef-carte.orange{border-top-color:#ef8f00}.ef-carte.bleu{border-top-color:#1b6f84}.ef-carte.gris{border-top-color:#8a99a8}
.ef-bloc{background:#fff;border:1px solid var(--bord);border-radius:10px;padding:14px 18px;margin-bottom:16px}
.ef-bloc h3{margin:0 0 4px;font-size:16px}.ef-bloc p.petit{margin:0 0 10px}
.ef-bloc table{width:100%}.ef-bloc td:nth-child(3){white-space:nowrap}.ef-bloc td{vertical-align:top}
.ef-mail{font-size:12.5px;line-height:1.5}.ef-mail .ko{color:#b3261e}.ef-mail .okm{color:#2e7d32}
.ef-vide{color:var(--gris);font-style:italic;padding:6px 0}
</style>
<h2>📬 Envoi des factures{% if r %} de {{ r.mois }}{% endif %}</h2>
<p class="sous">Quels clients n'ont pas reçu leur facture mensuelle, d'après l'extract Guindy « Detail Transaction Mails » et l'extract des factures.</p>
{% if msg %}<div class="msg">{{ msg }}</div>{% endif %}{% if err %}<div class="err" style="white-space:pre-wrap">{{ err }}</div>{% endif %}
<form method="post" action="{{ url_for('envoi_factures_deposer') }}" enctype="multipart/form-data" class="barre">
 {% if fichiers %}<label class="petit">Extract des mails</label>
 <select name="f" onchange="location='{{ url_for('envoi_factures') }}?f='+encodeURIComponent(this.value)+'&pic={{ pic }}'">
 {% for p, d in fichiers %}<option value="{{ p|basename }}" {{ 'selected' if p|basename == choisi }}>{{ d.strftime('%d/%m/%Y') }} – {{ p|basename }}</option>{% endfor %}</select>{% endif %}
 <label class="btn sec" style="cursor:pointer">📥 Déposer un extract des mails<input type="file" name="fichier" accept=".xlsx,.xls" style="display:none" onchange="this.form.submit()"></label>
 {% if r %}<label class="petit">Recouvreuse</label><select onchange="location='{{ url_for('envoi_factures') }}?f={{ choisi|urlencode }}&pic='+encodeURIComponent(this.value)">
  <option value="">Toutes</option>{% for p in r.pics %}<option {{ 'selected' if p == pic }}>{{ p }}</option>{% endfor %}</select>
 <a class="btn" href="{{ url_for('envoi_factures_excel', f=choisi, pic=pic) }}">⬇️ Rapport Excel du mois</a>{% endif %}
</form>
{% if not fichiers %}<div class="ef-bloc"><b>Aucun extract des mails dans le dossier Données.</b>
<p class="petit">Dans Guindy, exportez « Detail Transaction Mails » après l'envoi des factures du mois, puis déposez le fichier ici (bouton ci-dessus) ou dans le dossier Données.</p></div>{% endif %}
{% if r %}
<p class="petit">Facturation du {{ r.run.strftime('%d/%m/%Y') }} · extract des mails du {{ r.date_mails.strftime('%d/%m/%Y') }} ({{ r.n_factures }} factures, {{ r.n_clients }} clients, {{ r.n_recues }} reçues)
 · extract des factures du {{ r.date_factures.strftime('%d/%m/%Y') }}</p>
{% set f = filtre %}
<div class="ef-bloc"><h3>📨 Mails envoyés, reçus et non reçus</h3>
<p class="petit">Une ligne de l'extract = une adresse e-mail. {{ r.n_mails }} mails envoyés, {{ r.n_mails_recus }} reçus, {{ r.n_mails_ko }} non reçus.</p>
<table style="width:auto"><thead><tr><th>Recouvreuse</th><th class="num">Mails envoyés</th><th class="num">Reçus</th><th class="num">Non reçus</th><th class="num">% reçus</th><th class="num">Factures</th><th class="num">Factures non reçues</th></tr></thead><tbody>
{% for x in r.stats if not pic or x.pic == pic %}<tr><td>{{ x.pic }}</td><td class="num">{{ x.envoyes }}</td><td class="num">{{ x.recus }}</td><td class="num">{{ x.non_recus }}</td>
<td class="num">{{ '%.1f'|format(100 * x.recus / (x.recus + x.non_recus)) if x.recus + x.non_recus else '–' }} %</td><td class="num">{{ x.factures }}</td><td class="num">{{ x.factures_ko }}</td></tr>{% endfor %}
</tbody></table></div>
<div class="ef-cartes">
 <a class="ef-carte rouge" href="#non_recues"><b>{{ f(r.non_recues)|length }}</b><span>facture(s) non reçue(s) : aucune adresse ne l'a reçue</span></a>
 <a class="ef-carte orange" href="#a_corriger"><b>{{ f(r.a_corriger)|length }}</b><span>reçue(s), mais une adresse est à corriger</span></a>
 <a class="ef-carte bleu" href="#non_envoyees"><b>{{ f(r.non_envoyees)|length }}</b><span>facture(s) du {{ r.run.strftime('%d/%m') }} jamais envoyée(s) par mail</span></a>
 <a class="ef-carte gris" href="#pas_factures"><b>{{ f(r.pas_factures)|length }}</b><span>client(s) facturé(s) en {{ r.mois_avant.split(' ')[0] }}, pas en {{ r.mois.split(' ')[0] }}</span></a>
</div>
{% macro table_mails(L) %}{% if L %}<table><thead><tr><th>Recouvreuse</th><th>Client</th><th>Facture</th><th class="num">Montant</th><th>Adresse(s) en échec</th><th>A bien reçu</th></tr></thead><tbody>
{% for l in L %}<tr><td>{{ l.pic }}</td><td><a href="/client/{{ l.cc }}">{{ l.client }}</a><div class="petit">{{ l.cc }}{% if l.statut != 'Actif' %} · {{ l.statut }}{% endif %}</div></td><td>{{ l.facture }}</td>
<td class="num">{{ l.montant|fcfa if l.montant is not none }}</td>
<td class="ef-mail">{% for e in l.echecs %}<div><span class="ko">✗ {{ e.email }}</span><br><span class="petit">{{ e.motif }}</span></div>{% endfor %}</td>
<td class="ef-mail">{% for e in l.recues %}<div class="okm">✓ {{ e }}</div>{% else %}<span class="petit">—</span>{% endfor %}</td></tr>{% endfor %}
</tbody></table>{% else %}<div class="ef-vide">Aucune.</div>{% endif %}{% endmacro %}
<div class="ef-bloc" id="non_recues"><h3>❌ Factures non reçues</h3><p class="petit">Le client n'a reçu sa facture sur aucune adresse : à renvoyer à une adresse corrigée (ou à remettre en main propre).</p>{{ table_mails(f(r.non_recues)) }}</div>
<div class="ef-bloc" id="a_corriger"><h3>⚠️ Adresses à corriger</h3><p class="petit">La facture est arrivée sur au moins une adresse, mais une autre adresse du client est en échec : à corriger dans Guindy pour les prochains envois.</p>{{ table_mails(f(r.a_corriger)) }}</div>
<div class="ef-bloc" id="non_envoyees"><h3>📭 Factures jamais envoyées par mail</h3><p class="petit">Factures datées du {{ r.run.strftime('%d/%m/%Y') }} (facturation du mois) absentes de l'extract des mails.</p>
{% set L = f(r.non_envoyees) %}{% if L %}<table><thead><tr><th>Recouvreuse</th><th>Client</th><th>Facture</th><th>Modalité</th><th class="num">Montant</th></tr></thead><tbody>
{% for l in L %}<tr><td>{{ l.pic }}</td><td><a href="/client/{{ l.cc }}">{{ l.client }}</a><div class="petit">{{ l.cc }}</div></td><td>{{ l.facture }}</td><td>{{ l.modalite if l.modalite != '--' else '—' }}</td><td class="num">{{ l.montant|fcfa }}</td></tr>{% endfor %}
</tbody></table>{% else %}<div class="ef-vide">Aucune : toutes les factures du {{ r.run.strftime('%d/%m') }} sont parties.</div>{% endif %}</div>
<div class="ef-bloc" id="pas_factures"><h3>🔎 Clients mensuels sans facture en {{ r.mois.split(' ')[0] }}</h3>
<p class="petit">Facturés en mensuel en {{ r.mois_avant }}, mais aucune facture mensuelle en {{ r.mois }} : oubli de facturation, suspension ou fin de mission ? À vérifier.
{% if r.termines %}({{ r.termines }} client(s) « Terminated » dans la Répartition ne sont pas listés.){% endif %}</p>
{% set L = f(r.pas_factures) %}{% if L %}<table><thead><tr><th>Recouvreuse</th><th>Client</th><th>Statut</th><th>Dernière facture mensuelle</th><th class="num">Montant</th></tr></thead><tbody>
{% for l in L %}<tr><td>{{ l.pic }}</td><td><a href="/client/{{ l.cc }}">{{ l.client }}</a><div class="petit">{{ l.cc }}</div></td><td>{{ l.statut }}</td><td>{{ l.facture }} <span class="petit">du {{ l.date.strftime('%d/%m/%Y') }}</span></td><td class="num">{{ l.montant|fcfa }}</td></tr>{% endfor %}
</tbody></table>{% else %}<div class="ef-vide">Aucun.</div>{% endif %}</div>
{% endif %}
{% endblock %}"""


def installer(app, rendre, m, ETAT):
    app.jinja_loader.mapping['envoi_factures'] = PAGE
    app.jinja_env.globals['envoi_factures_actif'] = True
    app.jinja_loader.mapping['envoi_factures_bandeau'] = BANDEAU

    def _rappel():
        try:
            return rappel(factures())
        except Exception:
            logging.exception('Envoi des factures : rappel')
            return None
    app.jinja_env.globals['envoi_factures_rappel'] = _rappel
    app.jinja_env.filters.setdefault('basename', os.path.basename)

    def factures():
        f = m.fichiers_donnees(ETAT.get('cfg') or m.charger_config())
        return f.get('factures')

    def choisir(nom):
        fs = extracts_mails()
        for p, d in fs:
            if os.path.basename(p) == nom:
                return p, fs
        return (fs[0][0] if fs else None), fs

    def calcul(f_mails):
        ff = factures()
        if not ff:
            raise ValueError("Il manque l'extract des factures dans le dossier Données.")
        pp = os.path.join(REC, 'parametres_recouvrement.xlsx')
        k = tuple((p, os.path.getmtime(p)) for p in (f_mails, ff, pp) if os.path.exists(p))
        if _C.get('cle') != k:
            _C['res'] = analyser(f_mails, ff, pp)
            _C['cle'] = k
        return _C['res']

    @app.route('/envoi-factures')
    def envoi_factures():
        p, fs = choisir(request.args.get('f', ''))
        pic = request.args.get('pic', '')
        r, err = None, request.args.get('err')
        if p:
            try:
                r = calcul(p)
            except Exception as e:
                logging.exception('Envoi des factures')
                err = str(e)
        filtre = (lambda L: [l for l in L if l['pic'] == pic]) if pic else (lambda L: L)
        return rendre('envoi_factures', titre='Envoi des factures', page='envoi_factures', r=r, fichiers=fs,
                      choisi=os.path.basename(p) if p else '', pic=pic, filtre=filtre, msg=request.args.get('msg'), err=err)

    @app.route('/envoi-factures/deposer', methods=['POST'])
    def envoi_factures_deposer():
        f = request.files.get('fichier')
        if not f or not f.filename:
            return redirect(url_for('envoi_factures'))
        nom = os.path.basename(f.filename)
        if not est_extract_mails(nom):
            return redirect(url_for('envoi_factures', err="Ce fichier n'est pas un extract « detailtransactionmails » de Guindy."))
        os.makedirs(DONNEES, exist_ok=True)
        dst = os.path.join(DONNEES, nom)
        if os.path.exists(dst):
            b, e = os.path.splitext(nom)
            dst = os.path.join(DONNEES, f"{b} ({dt.datetime.now():%Y-%m-%d %Hh%M}){e}")
        f.save(dst)
        return redirect(url_for('envoi_factures', f=os.path.basename(dst), msg='Extract des mails déposé dans Données.'))

    @app.route('/envoi-factures/excel')
    def envoi_factures_excel():
        p, _ = choisir(request.args.get('f', ''))
        pic = request.args.get('pic', '')
        try:
            r = calcul(p)
        except Exception as e:
            return redirect(url_for('envoi_factures', err=str(e)))
        nom = f"Envoi des factures par mail - {r['mois']}{' - ' + pic if pic else ''}.xlsx"
        return send_file(excel(r, pic), as_attachment=True, download_name=nom,
                         mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
