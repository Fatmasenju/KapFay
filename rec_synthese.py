# -*- coding: utf-8 -*-
"""Un seul fichier « tout en un » pour le suivi au quotidien : tableau de bord, clients, relances."""
import pandas as pd, numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font
from rec_styles import *
from rec_moteur import CATS, PICS, TRANCHES, NA, fmt_d, clients


def ecrire(path, r, E=None, synth_niv=None):
    R, S, prm, rel = r['_R'], r['_S'], r['_prm'], r.get('_rel') or {}
    P = R['P']
    DD, TD = fmt_d(R['debut']), fmt_d(R['T'])
    wb = Workbook()
    ws = wb.active
    ws.title = 'Tableau de bord'
    title(ws, f'RECOUVREMENT KAP - TABLEAU DE BORD AU {TD}', f'Période du {DD} au {TD} · objectif fixé sur le stock du {DD} · montants en XOF · hors KAP CONSEIL')
    row = 5
    # 1. classement
    section(ws, row, '1. Classement des recouvreuses (KPI)'); row += 1
    header(ws, row, 2, ['Classement', 'Recouvreuse', 'Objectif ajusté', 'Recouvré', 'Taux KPI', 'Part du recouvré', 'RANK'], 30); row += 1
    for k in sorted(r['kpi'], key=lambda x: x['classement']):
        row_vals(ws, row, 2, [k['classement'], k['pic'], k['objectif'], k['recouvre'], k['taux'], k['ratio'], k['rank']],
                 ['int', None, 'num', 'num', 'pct', 'pct', 'pct'])
        ws.cell(row, 2).fill = PatternFill('solid', fgColor=RANK_COL.get(k['classement'], 'FFFFFF'))
        ws.cell(row, 3).font = Font(name=F, size=10, bold=True)
        row += 1
    tobj = sum(k['objectif'] for k in r['kpi']); trec = sum(k['recouvre'] for k in r['kpi'])
    row_vals(ws, row, 2, ['', 'TOTAL', tobj, trec, trec / tobj if tobj else None, 1, ''], [None, None, 'num', 'num', 'pct', 'pct', None], bold=True, fill=TOT)
    row += 3
    # 2. flux par recouvreuse
    section(ws, row, f'2. Mouvement du dû du {DD} au {TD}'); row += 1
    cols = PICS + ([NA] if (P.pic == NA).any() else [])
    header(ws, row, 2, ['Rubrique'] + cols + ['TOTAL'], 22); row += 1
    lignes = [(f'Dû au {DD}', 'du0', 1), ('(+) Nouvelle facturation', 'nouv', 1), ('(−) Encaissé', 'enc', -1), ('(−) Avoirs', 'avoir', -1),
              ('(−) Paiements antérieurs / avances', 'p_ant', -1), ('(−) Révisions, suppressions, arrondis', None, -1), (f'(=) Dû au {TD}', 'fin', 1)]
    for lab, col, sg in lignes:
        vals = []
        for p_ in cols:
            x = P[P.pic == p_]
            v = (x.revision + x.supp + x.arrondi).sum() if col is None else x[col].sum()
            vals.append(sg * float(v))
        row_vals(ws, row, 2, [lab] + vals + [sum(vals)], [None] + ['num'] * (len(cols) + 1), bold=lab.startswith('(='), fill=TOT if lab.startswith('(=') else None)
        row += 1
    enc = P.groupby('pic').enc.sum(); base = P.groupby('pic').du0.sum() + P.groupby('pic').nouv.sum()
    row_vals(ws, row, 2, ['Taux de recouvrement (encaissé / (dû début + nouvelle fact.))'] + [float(enc.get(p_, 0) / base.get(p_, np.nan)) if base.get(p_, 0) else None for p_ in cols]
             + [float(P.enc.sum() / (P.du0.sum() + P.nouv.sum()))], [None] + ['pct'] * (len(cols) + 1), italic=True)
    row += 3
    # 3. dû actuel par catégorie
    C = clients(S)
    section(ws, row, f'3. Dû au {TD} par recouvreuse et catégorie de risque'); row += 1
    header(ws, row, 2, ['Recouvreuse', 'Nb clients'] + CATS + ['Dû total', 'dont > 90 j', '% > 90 j'], 30); row += 1
    for p_ in cols:
        x = C[C.pic == p_]
        v = [p_, len(x)] + [float(x[x.categorie == c].du.sum()) for c in CATS] + [float(x.du.sum()), float(x['91+ j'].sum()), float(x['91+ j'].sum() / x.du.sum()) if x.du.sum() else None]
        row_vals(ws, row, 2, v, [None, 'int'] + ['num'] * 6 + ['pct']); row += 1
    v = ['TOTAL', len(C)] + [float(C[C.categorie == c].du.sum()) for c in CATS] + [float(C.du.sum()), float(C['91+ j'].sum()), float(C['91+ j'].sum() / C.du.sum()) if C.du.sum() else None]
    row_vals(ws, row, 2, v, [None, 'int'] + ['num'] * 6 + ['pct'], bold=True, fill=TOT)
    row += 3
    # 4. efficacité des relances
    if E is not None and synth_niv is not None and len(E):
        section(ws, row, '4. Efficacité des relances (paiements reçus dans les 30 jours après le courrier)'); row += 1
        header(ws, row, 2, ['Courrier', 'Courriers', '% clients ayant payé', 'Délai médian (j)', 'Montant relancé', 'Encaissé sous 30 j', 'Taux', 'Payé les 30 j avant'], 30); row += 1
        for x in synth_niv.to_dict('records'):
            row_vals(ws, row, 2, [f"Courrier {x['Niveau']}" if x['Niveau'] != 'Tous' else 'TOUS', x['Courriers (fenêtre écoulée)'], x['% ayant payé'],
                                  x['Délai médian du 1er paiement (j)'], x['Montant relancé'], x['Encaissé sous 30 j'], x['Taux de recouvrement'],
                                  x['Payé les 30 j AVANT le courrier']], [None, 'int', 'pct', '0', 'num', 'num', 'pct', 'num'],
                     bold=x['Niveau'] == 'Tous', fill=TOT if x['Niveau'] == 'Tous' else None)
            row += 1
        row += 1
        header(ws, row, 2, ['Recouvreuse', 'Courriers', '% clients ayant payé', 'Délai médian (j)', 'Montant relancé', 'Encaissé sous 30 j', 'Taux'], 30); row += 1
        c = E[E.recul >= 30]
        for p_, g in c.groupby('pic'):
            row_vals(ws, row, 2, [p_, len(g), (g.p30 > 0).mean(), g[g.delai <= 30].delai.median(), g.du.sum(), g.p30.sum(),
                                  g.p30.clip(upper=g.du.where(g.du > 0, np.inf)).sum() / g.du.sum() if g.du.sum() else None], [None, 'int', 'pct', '0', 'num', 'num', 'pct'])
            row += 1
        note(ws, row, "Corrélation et non preuve : un client peut aussi avoir payé suite à un appel. Date d'envoi vide = date de préparation.")
    widths(ws, {'B': 46, 'C': 14, 'D': 15, 'E': 15, 'F': 15, 'G': 15, 'H': 15, 'I': 15, 'J': 15, 'K': 12})
    # ---------------- Clients
    w2 = wb.create_sheet('Clients')
    title(w2, f'CLIENTS - SITUATION AU {TD}', f'Un client par ligne : dû au {DD}, encaissé dans la période, dû actuel, relances. Filtre par recouvreuse avec la flèche.')
    g = P.groupby('cc').agg(client=('client', 'first'), pic=('pic', 'first'), du0=('du0', 'sum'), nouv=('nouv', 'sum'), enc=('enc', 'sum'),
                            fin=('fin', 'sum'), dernier=('dernier', 'max'))
    g['categ'] = g.index.map(C.categorie).fillna('—')
    g['p90'] = g.index.map(C['91+ j']).fillna(0)
    g['rel'] = g.index.map(rel.get('texte', {})).fillna('')
    g = g[(g.du0 + g.nouv + g.enc + g.fin) != 0].sort_values(['pic', 'fin'], ascending=[True, False])
    header(w2, 5, 2, ['Code client', 'Client', 'Recouvreuse', 'Catégorie actuelle', f'Dû au {DD}', 'Nouvelle facturation', 'Encaissé période',
                      f'Dû au {TD}', 'dont > 90 j', 'Dernier paiement', 'Relances de la période'], 36)
    for i, (cc, x) in enumerate(g.iterrows()):
        row_vals(w2, 6 + i, 2, [cc, x.client, x.pic, x.categ, x.du0, x.nouv, x.enc, x.fin, x.p90, x.dernier, x.rel],
                 [None, None, None, None, 'num', 'num', 'num', 'num', 'num', 'date', None])
    widths(w2, {'B': 10, 'C': 38, 'D': 12, 'E': 13, 'F': 13, 'G': 13, 'H': 13, 'I': 13, 'J': 12, 'K': 12, 'L': 34})
    w2.freeze_panes = 'D6'
    w2.auto_filter.ref = f'B5:L{5 + max(len(g), 1)}'
    # ---------------- Relances
    if E is not None and len(E):
        w3 = wb.create_sheet('Relances')
        title(w3, 'COURRIERS DE RELANCE ET PAIEMENTS QUI ONT SUIVI', 'Une ligne par courrier du fichier de suivi · en gris : courrier de moins de 30 jours')
        header(w3, 5, 2, ['Date', 'Code client', 'Client', 'Recouvreuse', 'Courrier', 'Dû à la date', 'Payé 30 j avant', 'Payé sous 15 j', 'Payé sous 30 j',
                          'Payé sous 45 j', '1er paiement (j)', 'Retour / commentaire'], 30)
        for i, x in enumerate(E.sort_values('date', ascending=False).itertuples()):
            row_vals(w3, 6 + i, 2, [x.date, x.cc, x.nom, x.pic, x.niveau, x.du, x.avant30, x.p15, x.p30, x.p45, x.delai, x.retour],
                     ['date', None, None, None, 'int', 'num', 'num', 'num', 'num', 'num', '0', None], color='808080' if x.recul < 30 else None)
        widths(w3, {'B': 11, 'C': 10, 'D': 34, 'E': 12, 'F': 9, 'G': 13, 'H': 13, 'I': 13, 'J': 13, 'K': 13, 'L': 11, 'M': 40})
        w3.freeze_panes = 'E6'
        w3.auto_filter.ref = f'B5:M{5 + len(E)}'
    wb.save(path)
    return path
