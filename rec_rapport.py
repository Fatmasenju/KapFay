# -*- coding: utf-8 -*-
"""Rapport de recouvrement (situation des créances à une date) – même structure que le rapport de référence."""
import pandas as pd, numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter as L
from rec_styles import *
from rec_moteur import CATS, TRANCHES, PICS, NA, fmt_d, clients

S0, S1, S2, S3, S4, S5, S6, S7, S8, S9, SK = ('0. Synthèse', '1. Par responsable', '2. Par client', '3. Détail factures',
    '4. Détail prestations', '5. Dû par type', '6. Dû par période', '7. Clients C et D', '8. Recouvrements', '9. Anomalies', 'KAP CONSEIL (à part)')


def situation_actuelle(code, S, prm):
    D = S['docs']
    if code in S['pieces'].index:
        return 'Paiement partiel (reste dû)'
    conv = D[D.nh_liee == code]
    if len(conv):
        st = conv.etat.iloc[0]
        return f"NH convertie en facture {', '.join(conv.code)} ({'payée' if st == 'Payé' else st.lower()})"
    if code in D.index:
        x = D.loc[code]
        if x.annulee:
            return 'Annulé / avoir'
        if x.etat == 'Payé':
            return 'Payé'
        if x.etat == 'Partiellement payé':
            return f'Soldé (reliquat < {int(prm.seuil)} XOF)'
        if x.conseil:
            return 'KAP CONSEIL (suivi à part)'
        return x.etat
    return "Introuvable dans l'export"


def ecrire(path, S, prm, prev, prev_date, sources, relances=None, genere=None, periode=None):
    T = S['T']
    o = S['pieces'].copy()
    Lg = S['lignes'].copy()
    C = clients(S)
    types = prm.types
    TD = fmt_d(T)
    PD = fmt_d(prev_date) if prev_date is not None else None
    # ---------- comparaison avec le rapport précédent
    if prev is not None:
        pv = prev['Reste dû (XOF)']
        prev_cli = prev.groupby('Code client')['Reste dû (XOF)'].sum()
        prev_pic = prev.groupby('Code client')['Responsable (PIC)'].first()
        prev_nb = prev.groupby('Code client').size()
        C['du_prev'] = C.index.map(prev_cli).fillna(0)
        rec = []
        for code, du_p in pv.items():
            du_n = float(o.restant.get(code, 0))
            if du_n < du_p - 0.5:
                cc = prev.at[code, 'Code client']
                rec.append(dict(code=code, cc=cc, client=prev.at[code, 'Client'], pic=prm.pic(cc) if prm.pic(cc) != NA else prev.at[code, 'Responsable (PIC)'],
                                du_p=float(du_p), du_n=du_n, sit=situation_actuelle(code, S, prm)))
        REC = pd.DataFrame(rec)
        sold = prev_cli[(prev_cli > 0) & ~prev_cli.index.isin(C.index)]
        SOLD = pd.DataFrame({'cc': sold.index, 'du': sold.values})
        if len(SOLD):
            SOLD['client'] = SOLD.cc.map(prev.groupby('Code client')['Client'].first())
            SOLD['pic'] = SOLD.cc.map(lambda c: prm.pic(c) if prm.pic(c) != NA else prev_pic.get(c, NA))
            SOLD['nb'] = SOLD.cc.map(prev_nb)
        new = o.index.difference(prev.index)
        gone = prev.index.difference(o.index)
        both = o.index.intersection(prev.index)
        diff = o.loc[both, 'restant'] - pv.loc[both]
        mv = dict(n_prev=len(prev), m_prev=float(pv.sum()), n_new=len(new), m_new=float(o.loc[new, 'restant'].sum()),
                  n_gone=len(gone), m_gone=-float(pv.loc[gone].sum()), n_part=int((diff.abs() > 0.5).sum()), m_part=float(diff.sum()))
    else:
        C['du_prev'] = 0.0
        REC = pd.DataFrame(columns=['code', 'cc', 'client', 'pic', 'du_p', 'du_n', 'sit'])
        SOLD = pd.DataFrame(columns=['cc', 'client', 'pic', 'nb', 'du'])
        mv = None
    pics_present = [p for p in PICS + [NA] if p in set(C.pic) or p in PICS]
    pic_order = sorted(pics_present, key=lambda p: -C[C.pic == p].du.sum())
    if NA in pic_order and not (C.pic == NA).any():
        pic_order.remove(NA)
    # ---------- tailles / adresses
    n3 = len(o); a3, b3 = 6, 5 + max(len(o), 1)
    n4 = len(Lg); a4, b4 = 6, 5 + max(n4, 1)
    a2, b2 = 6, 5 + max(len(C), 1)
    a8, b8 = 7, 6 + max(len(REC), 1)
    r3 = lambda col: rng(S3, col, a3, b3)
    r4 = lambda col: rng(S4, col, a4, b4)
    r2 = lambda col: rng(S2, col, a2, b2)
    r8 = lambda col: rng(S8, col, a8, b8)
    ntyp = len(types)
    t_tot = 29 + ntyp
    pic_tot = 29 + len(pic_order)
    prow = max(t_tot, pic_tot) + 3
    rate_cell = {c: f"'{S0}'!$D${prow + 3 + i}" for i, c in enumerate(CATS)}
    wb = Workbook()
    ws0 = wb.active
    ws0.title = S0
    fiches = {p: wb.create_sheet(f'Fiche - {p}') for p in pic_order if p != NA}
    ws10 = wb.create_sheet('Top 10 clients')
    ws1, ws2, ws3, ws4, ws5, ws6, ws7, ws8, ws9, wsk = [wb.create_sheet(n) for n in (S1, S2, S3, S4, S5, S6, S7, S8, S9, SK)]

    # ================= 3. Détail factures
    title(ws3, "DÉTAIL DES FACTURES ET NOTES D'HONORAIRES DUES", f"Situation au {TD} - une ligne par facture / note d'honoraires (fusion factures + notehonoraires). Utiliser les filtres.")
    h3 = ['Catégorie client', 'Code client', 'Client', 'Responsable (PIC)', 'Statut client', 'Source', 'N° facture', "Note d'honoraires liée",
          'Entité', 'Date facture', 'Jours de retard', "Tranche d'ancienneté", 'Type(s) de service', 'Libellé(s)', 'Montant TTC', 'Réduction',
          'Déjà payé', 'Reste dû (XOF)', 'État paiement']
    header(ws3, 5, 2, h3)
    o['_c'] = o.categorie.map(lambda c: -CATS.index(c))
    o = o.sort_values(['_c', 'pic', 'cc', 'date'])
    fm3 = [None] * 9 + ['date', 'int', None, None, None, 'num', 'num', 'num', 'num', None]
    for i, (code, x) in enumerate(o.iterrows()):
        row_vals(ws3, 6 + i, 2, [x.categorie, x.cc, x.client, x.pic, x.statut, x.source, code, x.nh_liee, x.entite, x.date, x.jours,
                                 x.tranche, x.types, x.libelles, x.ttc, x.reduc, x.deja, x.restant, x.etat], fm3)
    widths(ws3, {'B': 13, 'C': 10, 'D': 34, 'E': 12, 'F': 10, 'G': 15, 'H': 17, 'I': 15, 'J': 14, 'K': 11, 'L': 9, 'M': 10, 'N': 22, 'O': 45,
                 'P': 12, 'Q': 10, 'R': 12, 'S': 13, 'T': 16})
    ws3.freeze_panes = 'E6'
    ws3.auto_filter.ref = f'B5:T{b3}'
    total_ref(ws3, b3 + 1, 6, b3, ['P', 'Q', 'R', 'S'], fin=20)

    # ================= 4. Détail prestations
    title(ws4, 'DÉTAIL DES PRESTATIONS DUES', f"Situation au {TD} - une ligne par prestation (fusion prestationventeservices + prestationnotehonoraires, colonnes alignées). Le reste dû de chaque facture est ventilé sur ses lignes au prorata du TTC.")
    h4 = ['Source', 'N° facture', "Note d'honoraires liée", 'Date facture', 'Période (AAAA-MM)', 'Entité', 'Code client', 'Client',
          'Responsable (PIC)', 'Catégorie client', 'Libellé', 'Type de service', 'Total HT', 'TVA', 'Total TTC', 'État paiement',
          'Reste dû facture', 'Dû ligne (XOF)', 'Jours de retard', "Tranche d'ancienneté"]
    header(ws4, 5, 2, h4)
    Lg = Lg.join(o[['source', 'nh_liee', 'date', 'entite', 'cc', 'client', 'pic', 'categorie', 'etat', 'restant', 'jours', 'tranche', '_c']], on='code')
    Lg = Lg.sort_values(['pic', 'cc', 'date', 'code'])
    fm4 = [None, None, None, 'date', None, None, None, None, None, None, None, None, 'num', 'num', 'num', None, 'num', 'num', 'int', None]
    for i, x in enumerate(Lg.itertuples()):
        row_vals(ws4, 6 + i, 2, [x.source, x.code, x.nh_liee, x.date, x.date.strftime('%Y-%m') if pd.notna(x.date) else '', x.entite, x.cc,
                                 x.client, x.pic, x.categorie, x.libelle, x.type, x.ht, x.tva, x.ttc, x.etat, x.restant, x.du, x.jours, x.tranche], fm4)
    widths(ws4, {'B': 10, 'C': 17, 'D': 15, 'E': 11, 'F': 10, 'G': 14, 'H': 10, 'I': 32, 'J': 12, 'K': 12, 'L': 45, 'M': 13, 'N': 11, 'O': 10,
                 'P': 11, 'Q': 15, 'R': 12, 'S': 12, 'T': 9, 'U': 10})
    ws4.freeze_panes = 'D6'
    ws4.auto_filter.ref = f'B5:U{b4}'
    total_ref(ws4, b4 + 1, 6, b4, ['N', 'O', 'P', 'S'], fin=21)

    # ================= 2. Par client
    title(ws2, 'SYNTHÈSE DES CRÉANCES PAR CLIENT', f"{len(C)} clients débiteurs au {TD} - triés par montant dû décroissant" + (f" - comparaison avec le rapport du {PD}" if PD else ''))
    h2 = ['Code client', 'Client', 'Responsable (PIC)', 'Statut client', 'Nb factures dues', 'Facture la plus ancienne', 'Jours de retard max',
          'Catégorie', 'Dû total (XOF)'] + [f'Dû {t}' for t in TRANCHES] + [f'Dû au {PD}' if PD else 'Dû rapport précédent', 'Variation (XOF)', 'Remarques']
    header(ws2, 5, 2, h2)
    for i, (cc, x) in enumerate(C.iterrows()):
        r = 6 + i
        rem = []
        if prev is not None and x.du_prev == 0:
            rem.append('Nouveau débiteur')
        if x.statut != 'Actif':
            rem.append(f'Client {x.statut.lower()}')
        vals = [cc, x.client, x.pic, x.statut, f'=COUNTIFS({r3("C")},B{r})', x.plus_ancienne, x.jours, x.categorie, f'=SUMIFS({r3("S")},{r3("C")},B{r})']
        vals += [f'=SUMIFS({r3("S")},{r3("C")},$B{r},{r3("M")},"{t}")' for t in TRANCHES]
        vals += [x.du_prev, f'=J{r}-O{r}', '; '.join(rem)]
        row_vals(ws2, r, 2, vals, [None, None, None, None, 'int', 'date', 'int', None, 'num', 'num', 'num', 'num', 'num', 'num', 'num', None])
    widths(ws2, {'B': 10, 'C': 40, 'D': 12, 'E': 11, 'F': 9, 'G': 12, 'H': 9, 'I': 12, 'J': 13, 'K': 12, 'L': 11, 'M': 11, 'N': 12, 'O': 13, 'P': 12, 'Q': 26})
    ws2.freeze_panes = 'D6'
    ws2.auto_filter.ref = f'B5:P{b2}'
    total_ref(ws2, b2 + 1, 6, b2, ['F', 'J', 'K', 'L', 'M', 'N', 'O', 'P'], fin=17)

    # ================= 8. Recouvrements
    title(ws8, 'RECOUVREMENTS DEPUIS LE DERNIER RAPPORT', (f"Factures dues au {PD} dont le reste dû a diminué au {TD} (paiement total, partiel ou annulation)" if PD else 'Aucun rapport précédent trouvé.'))
    section(ws8, 5, '1. Factures réglées ou réduites')
    header(ws8, 6, 2, ['N° facture', 'Code client', 'Client', 'Responsable (PIC)', f'Dû au {PD or "rapport précédent"}', f'Dû au {TD}', 'Montant recouvré (XOF)', 'Situation actuelle'])
    if len(REC):
        REC['_p'] = REC.pic.map(lambda p: pic_order.index(p) if p in pic_order else 99)
        REC = REC.sort_values(['_p', 'du_p'], ascending=[True, False])
    for i, x in enumerate(REC.itertuples()):
        r = 7 + i
        row_vals(ws8, r, 2, [x.code, x.cc, x.client, x.pic, x.du_p, x.du_n, x.du_p - x.du_n, x.sit], [None, None, None, None, 'num', 'num', 'num', None])
    tr = 7 + len(REC)
    row_vals(ws8, tr, 2, ['TOTAL', '', '', '', f'=SUM(F7:F{tr - 1})', f'=SUM(G7:G{tr - 1})', f'=SUM(H7:H{tr - 1})', ''],
             [None, None, None, None, 'num', 'num', 'num', None], bold=True, fill=TOT)
    r0 = tr + 3
    section(ws8, r0, f'2. Clients ayant soldé toute leur dette ({len(SOLD)})')
    header(ws8, r0 + 1, 2, ['Code client', 'Client', 'Responsable (PIC)', f'Nb factures dues au {PD or "-"}', f'Dû au {PD or "-"}'])
    for i, x in enumerate(SOLD.sort_values('du', ascending=False).itertuples() if len(SOLD) else []):
        row_vals(ws8, r0 + 2 + i, 2, [x.cc, x.client, x.pic, x.nb, x.du], [None, None, None, 'int', 'num'])
    ts = r0 + 2 + len(SOLD)
    row_vals(ws8, ts, 2, ['TOTAL', '', '', f'=SUM(E{r0 + 2}:E{ts - 1})', f'=SUM(F{r0 + 2}:F{ts - 1})'], [None, None, None, 'int', 'num'], bold=True, fill=TOT)
    widths(ws8, {'B': 17, 'C': 11, 'D': 38, 'E': 13, 'F': 14, 'G': 14, 'H': 14, 'I': 42})
    ws8.freeze_panes = 'C7'
    b8 = max(tr - 1, 7)
    r8 = lambda col: rng(S8, col, 7, b8)

    # ================= 1. Par responsable
    title(ws1, 'SYNTHÈSE DES CRÉANCES PAR RESPONSABLE (PIC)', f"Situation au {TD} - triée par montant dû décroissant" + (f" - comparaison avec le {PD}" if PD else ''))
    section(ws1, 5, '1. Clients et montants dus par catégorie de risque')
    h1 = ['Responsable (PIC)'] + [f'Nb clients {c[0]}' for c in CATS] + ['Nb clients débiteurs', 'Nb factures dues'] + [f'Dû {c}' for c in CATS] + \
         ['Dû total (XOF)', 'Objectif de recouvrement (XOF)', f'Dû au {PD or "rapport précédent"}', 'Variation (XOF)', 'Variation (%)', 'Recouvré depuis le rapport précédent (XOF)']
    header(ws1, 6, 2, h1, 48)
    pic_rows = {}
    for i, p in enumerate(pic_order):
        r = 7 + i
        pic_rows[p] = r
        v = [p] + [f'=COUNTIFS({r2("D")},$B{r},{r2("I")},"{c}")' for c in CATS] + [f'=SUM(C{r}:F{r})', f'=COUNTIFS({r3("E")},$B{r})']
        v += [f'=SUMIFS({r2("J")},{r2("D")},$B{r},{r2("I")},"{c}")' for c in CATS]
        v += [f'=SUM(I{r}:L{r})', f'=I{r}*{rate_cell[CATS[0]]}+J{r}*{rate_cell[CATS[1]]}+K{r}*{rate_cell[CATS[2]]}+L{r}*{rate_cell[CATS[3]]}',
              float(C[C.pic == p].du_prev.sum()) + (float(SOLD[SOLD.pic == p].du.sum()) if len(SOLD) else 0), f'=M{r}-O{r}', f'=IF(O{r}=0,"",P{r}/O{r})',
              f'=SUMIFS({r8("H")},{r8("E")},$B{r})']
        row_vals(ws1, r, 2, v, [None] + ['int'] * 6 + ['num'] * 8 + ['pct', 'num'])
        ws1.cell(r, 2).font = Font(name=F, size=10, bold=True)
    t1 = 7 + len(pic_order)
    v = ['TOTAL'] + [f'=SUM({L(j)}7:{L(j)}{t1 - 1})' for j in range(3, 17)] + [f'=IF(O{t1}=0,"",P{t1}/O{t1})', f'=SUM(R7:R{t1 - 1})']
    row_vals(ws1, t1, 2, v, [None] + ['int'] * 6 + ['num'] * 8 + ['pct', 'num'], bold=True, fill=TOT)
    s2r = t1 + 3
    section(ws1, s2r, "2. Ancienneté des factures dues par responsable")
    header(ws1, s2r + 1, 2, ['Responsable (PIC)'] + [f'Nb factures {t}' for t in TRANCHES] + [f'Dû {t}' for t in TRANCHES] + ['Dû total (XOF)', '% dû > 90 j'])
    for i, p in enumerate(pic_order):
        r = s2r + 2 + i
        v = [p] + [f'=COUNTIFS({r3("E")},$B{r},{r3("M")},"{t}")' for t in TRANCHES] + [f'=SUMIFS({r3("S")},{r3("E")},$B{r},{r3("M")},"{t}")' for t in TRANCHES]
        v += [f'=SUM(G{r}:J{r})', f'=IF(K{r}=0,"",J{r}/K{r})']
        row_vals(ws1, r, 2, v, [None] + ['int'] * 4 + ['num'] * 5 + ['pct'])
    t2 = s2r + 2 + len(pic_order)
    row_vals(ws1, t2, 2, ['TOTAL'] + [f'=SUM({L(j)}{s2r + 2}:{L(j)}{t2 - 1})' for j in range(3, 12)] + [f'=IF(K{t2}=0,"",J{t2}/K{t2})'],
             [None] + ['int'] * 4 + ['num'] * 5 + ['pct'], bold=True, fill=TOT)
    s3r = t2 + 3
    section(ws1, s3r, '3. Montant dû par responsable et type de service (dû ventilé par ligne de prestation)')
    header(ws1, s3r + 1, 2, ['Responsable (PIC)'] + types + ['Total (XOF)'])
    for i, p in enumerate(pic_order):
        r = s3r + 2 + i
        v = [p] + [f'=SUMIFS({r4("S")},{r4("J")},$B{r},{r4("M")},"{t}")' for t in types] + [f'=SUM(C{r}:{L(2 + ntyp)}{r})']
        row_vals(ws1, r, 2, v, [None] + ['num'] * (ntyp + 1))
    t3 = s3r + 2 + len(pic_order)
    row_vals(ws1, t3, 2, ['TOTAL'] + [f'=SUM({L(j)}{s3r + 2}:{L(j)}{t3 - 1})' for j in range(3, 4 + ntyp)], [None] + ['num'] * (ntyp + 1), bold=True, fill=TOT)
    widths(ws1, {L(j): 13 for j in range(3, 19)})
    ws1.column_dimensions['B'].width = 18

    # ================= 0. Synthèse
    title(ws0, 'RAPPORT DE RECOUVREMENT - CRÉANCES CLIENTS', f'KAP Expertise - situation au {TD}')
    for c, t in (('B5', 'CHIFFRES CLÉS'), ('F5', 'RÉPARTITION PAR CATÉGORIE DE RISQUE'), ('F13', 'ANCIENNETÉ DES FACTURES DUES'),
                 ('B27', 'DÛ PAR TYPE DE SERVICE'), ('F27', 'DÛ PAR RESPONSABLE (PIC)')):
        ws0[c] = t
        ws0[c].font = Font(name=F, size=12, bold=True, color=NAVY)
    kc = [('Montant total dû (XOF)', f'=SUM({r3("S")})', 'num'), ("Nombre de factures / notes d'honoraires dues", f'=COUNTA({r3("H")})', 'int'),
          ('   dont factures', f'=COUNTIFS({r3("G")},"Facture")', 'int'), ("   dont notes d'honoraires", f'=COUNTIFS({r3("G")},"Note d\'honoraires")', 'int'),
          ('Nombre de clients débiteurs', f'=COUNTA({r2("B")})', 'int'),
          (f'Montant dû au {PD} (rapport précédent)' if PD else 'Montant dû au rapport précédent', mv['m_prev'] if mv else 0, 'num'),
          ('Variation (XOF)', '=D6-D11', 'num'), ('Variation (%)', '=IF(D11=0,"",D12/D11)', 'pct'),
          ('Clients ayant soldé depuis le rapport précédent', len(SOLD), 'int'),
          (f"Factures 'Partiellement payé' < {int(prm.seuil)} XOF exclues", S['petits'], 'int')]
    for i, (a, b, f_) in enumerate(kc):
        put(ws0, 6 + i, 2, a, fill=LAB, bold=(i == 0))
        put(ws0, 6 + i, 3, None, fill=LAB)
        put(ws0, 6 + i, 4, b, f_, bold=(i == 0))
    header(ws0, 6, 6, ['Catégorie', 'Nb clients', 'Dû (XOF)', '% du dû', 'Objectif (XOF)'], 20)
    for i, c in enumerate(CATS):
        r = 7 + i
        row_vals(ws0, r, 6, [c, f'=COUNTIFS({r2("I")},F{r})', f'=SUMIFS({r2("J")},{r2("I")},F{r})', f'=IF($H$11=0,"",H{r}/$H$11)',
                             f'=H{r}*D{prow + 3 + i}'], [None, 'int', 'num', 'pct', 'num'])
    row_vals(ws0, 11, 6, ['TOTAL', '=SUM(G7:G10)', '=SUM(H7:H10)', '=IF($H$11=0,"",H11/$H$11)', '=SUM(J7:J10)'], [None, 'int', 'num', 'pct', 'num'], bold=True, fill=TOT)
    header(ws0, 14, 6, ['Tranche', 'Nb factures', 'Dû (XOF)', '% du dû'], 20)
    for i, t in enumerate(TRANCHES):
        r = 15 + i
        row_vals(ws0, r, 6, [t, f'=COUNTIFS({r3("M")},F{r})', f'=SUMIFS({r3("S")},{r3("M")},F{r})', f'=IF($H$19=0,"",H{r}/$H$19)'], [None, 'int', 'num', 'pct'])
    row_vals(ws0, 19, 6, ['TOTAL', '=SUM(G15:G18)', '=SUM(H15:H18)', '=IF($H$19=0,"",H19/$H$19)'], [None, 'int', 'num', 'pct'], bold=True, fill=TOT)
    ws0['B17'] = f'MOUVEMENTS DEPUIS LE {PD}' if PD else 'MOUVEMENTS DEPUIS LE RAPPORT PRÉCÉDENT'
    ws0['B17'].font = Font(name=F, size=12, bold=True, color=NAVY)
    header(ws0, 18, 2, ['Mouvement', 'Nb factures', 'Montant (XOF)'], 20)
    if mv:
        mrows = [(f'Dû au {PD}', mv['n_prev'], mv['m_prev']), ("(+) Nouvelles factures / notes d'honoraires dues", mv['n_new'], mv['m_new']),
                 ('(−) Factures soldées ou annulées', mv['n_gone'], mv['m_gone']), ('(±) Paiements partiels sur factures existantes', mv['n_part'], mv['m_part'])]
    else:
        mrows = [('Dû au rapport précédent', 0, 0), ("(+) Nouvelles factures / notes d'honoraires dues", len(o), float(o.restant.sum())),
                 ('(−) Factures soldées ou annulées', 0, 0), ('(±) Paiements partiels sur factures existantes', 0, 0)]
    for i, (a, b, c) in enumerate(mrows):
        row_vals(ws0, 19 + i, 2, [a, b, c], [None, 'int', 'num'])
    row_vals(ws0, 23, 2, [f'(=) Dû au {TD}', f'=COUNTA({r3("H")})', '=SUM(D19:D22)'], [None, 'int', 'num'], bold=True, fill=TOT)
    row_vals(ws0, 24, 2, ['Contrôle (mouvements = montant total dû)', '', '=IF(ABS(D23-D6)<1,"OK","ÉCART")'], None)
    header(ws0, 28, 2, ['Type de service', 'Dû (XOF)', '% du dû'], 20)
    for i, t in enumerate(types):
        r = 29 + i
        row_vals(ws0, r, 2, [t, f'=SUMIFS({r4("S")},{r4("M")},B{r})', f'=IF($C${t_tot}=0,"",C{r}/$C${t_tot})'], [None, 'num', 'pct'])
    row_vals(ws0, t_tot, 2, ['TOTAL', f'=SUM(C29:C{t_tot - 1})', f'=IF(C{t_tot}=0,"",C{t_tot}/C{t_tot})'], [None, 'num', 'pct'], bold=True, fill=TOT)
    header(ws0, 28, 6, ['Responsable (PIC)', 'Nb clients', 'Dû (XOF)', 'Variation (XOF)', 'Objectif (XOF)', 'Recouvré depuis le rapport précédent (XOF)'], 36)
    for i, p in enumerate(pic_order):
        r, s = 29 + i, pic_rows[p]
        row_vals(ws0, r, 6, [f"='{S1}'!B{s}", f"='{S1}'!G{s}", f"='{S1}'!M{s}", f"='{S1}'!P{s}", f"='{S1}'!N{s}", f"='{S1}'!R{s}"], [None, 'int', 'num', 'num', 'num', 'num'])
    row_vals(ws0, pic_tot, 6, ['TOTAL'] + [f'=SUM({L(j)}29:{L(j)}{pic_tot - 1})' for j in range(7, 12)], [None, 'int', 'num', 'num', 'num', 'num'], bold=True, fill=TOT)
    section(ws0, prow, 'RÈGLES ET PARAMÈTRES')
    header(ws0, prow + 1, 2, ['Paramètre', '', 'Valeur'], 20)
    par = [(f"Seuil 'Partiellement payé' considéré soldé (XOF)", prm.seuil, 'num')] + [(f'Objectif de recouvrement catégorie {c}', prm.taux_cat[c], 'pct') for c in CATS]
    for i, (a, b, f_) in enumerate(par):
        put(ws0, prow + 2 + i, 2, a, fill=LAB)
        put(ws0, prow + 2 + i, 3, None, fill=LAB)
        put(ws0, prow + 2 + i, 4, b, f_)
    rr = prow + 8
    section(ws0, rr, 'Règles de calcul')
    regles = [('Factures retenues', f"État paiement = 'Non payé' ou 'Partiellement payé' et reste dû > 0 (factures + notes d'honoraires) ; reste dû < {int(prm.seuil)} XOF sur une facture partiellement payée = soldée."),
              ('Montant dû', "Colonne 'Restant' de l'export factures ; pour les NH : total TTC moins les paiements (ou soldes NH si l'export est fourni)."),
              ('Jours de retard', f'Date du rapport ({TD}) moins date de la facture.'),
              ('Catégorie client', 'Selon la facture la plus ancienne : A ≤ 45 j, B 46-60 j, C 61-90 j, D > 90 j.'),
              ('Type de service', "Selon le libellé de chaque ligne de prestation (onglets 'Types de service' et 'Mots-clés' des paramètres)."),
              ('Ventilation par type', 'Reste dû de la facture × TTC de la ligne / TTC total de la facture (la dernière ligne reçoit l\'arrondi).'),
              ('Responsable (PIC)', "Onglet 'Répartition' des paramètres ; client absent = NON AFFECTÉ."),
              ('Hors périmètre', f"Factures de l'entité KAP CONSEIL exclues du recouvrement KAP : voir l'onglet '{SK}' - en charge : {prm.conseil_resp}.")]
    for i, (a, b) in enumerate(regles):
        put(ws0, rr + 1 + i, 2, a, bold=True, fill=LAB)
        ws0.merge_cells(start_row=rr + 1 + i, start_column=3, end_row=rr + 1 + i, end_column=11)
        put(ws0, rr + 1 + i, 3, b, wrap=True)
    sr = rr + len(regles) + 2
    section(ws0, sr, 'Sources')
    src = [(k, v) for k, v in sources] + ([('Comparaison', f'rapport du {PD}')] if PD else []) + [('Généré le', genere or pd.Timestamp.now().strftime('%d/%m/%Y %H:%M'))]
    for i, (a, b) in enumerate(src):
        put(ws0, sr + 1 + i, 2, a, bold=True, fill=LAB)
        put(ws0, sr + 1 + i, 3, b)
    cr = sr + len(src) + 2
    section(ws0, cr, 'Contrôles')
    ctl = [('Total dû factures = total dû ventilé par prestation', f'=IF(ABS(SUM({r3("S")})-SUM({r4("S")}))<1,"OK","ÉCART : "&TEXT(SUM({r3("S")})-SUM({r4("S")}),"# ##0"))'),
           ('Total dû par client = total dû factures', f'=IF(ABS(SUM({r2("J")})-SUM({r3("S")}))<1,"OK","ÉCART")'),
           ("Nombre d'anomalies (voir onglet 9)", len(S['anomalies']))]
    for i, (a, b) in enumerate(ctl):
        put(ws0, cr + 1 + i, 2, a, fill=LAB)
        put(ws0, cr + 1 + i, 3, None, fill=LAB)
        put(ws0, cr + 1 + i, 4, b, bold=True)
    widths(ws0, {'B': 44, 'C': 12, 'D': 16, 'E': 3, 'F': 20, 'G': 11, 'H': 15, 'I': 14, 'J': 15, 'K': 18})

    # ================= Fiches par responsable
    _dates = []
    rel = relances if isinstance(relances, dict) and ('tout' in relances or 'texte' in relances) else {'texte': relances or {}}
    _txt = rel.get('texte') or {}
    _tout = rel.get('tout')
    _der = {}
    if _tout is not None and len(_tout):
        for cc_, g_ in _tout.groupby('cc'):
            g_ = g_.sort_values('date')
            _der[cc_] = (g_.date.iloc[-1], int(g_.niveau.iloc[-1]))

    def contact(cc_):
        """(date du dernier contact, commentaire) d'après le suivi des relances."""
        d_ = _der.get(cc_)
        if cc_ in _txt:
            return (d_[0] if d_ else None), 'Relances sur la période : ' + _txt[cc_]
        if d_:
            return d_[0], f'Dernière relance : N{d_[1]} le {d_[0]:%d/%m/%Y}'
        return None, None
    # ---- encaissé sur la période, rattaché aux pièces encore dues ; pièces soldées sur la période à part
    enc_p = {}
    sold_p = []
    DD = S.get('docs')
    TLA = S.get('types_all')

    def _tl(cle, cands, col):
        if TLA is None:
            return ''
        v = [TLA.at[c, col] for c in cands if c in TLA.index]
        return (' + ' if col == 'types' else ' | ').join(dict.fromkeys(v)) if v else ''
    if periode is not None and len(periode):
        for cle, y in periode[periode.enc.round(0) != 0].iterrows():
            cands = [cle] + [c.strip() for c in str(y.n_actuel or '').split(',') if c.strip()]
            cible = next((c for c in cands if c in o.index), None)
            if cible is not None:
                enc_p[cible] = enc_p.get(cible, 0.0) + float(y.enc)
                continue
            d_ = DD.loc[cle] if DD is not None and cle in DD.index else None
            pic_ = prm.pic(y.cc) if prm.pic(y.cc) != NA else (y.pic0 if isinstance(y.pic0, str) else NA)
            sold_p.append(dict(code=cle, cc=y.cc, client=y.client, pic=pic_, cat=y.cat0 if y.cat0 in CATS else '',
                               nh=(d_.nh_liee if d_ is not None and isinstance(d_.nh_liee, str) else ''),
                               date=y.date, types=_tl(cle, cands, 'types'), libelles=_tl(cle, cands, 'libs'),
                               ttc=float(d_.ttc) if d_ is not None else float(y.du0 + y.nouv), enc=float(y.enc)))
    SP = pd.DataFrame(sold_p, columns=['code', 'cc', 'client', 'pic', 'cat', 'nh', 'date', 'types', 'libelles', 'ttc', 'enc'])
    deb_txt = prm.debut.strftime('%d/%m/%Y')
    for p, ws in fiches.items():
        title(ws, f'PORTEFEUILLE DE CRÉANCES - {p}', f"Situation au {TD}. Une ligne grise par client (cliquer sur + à gauche pour voir les factures). Priorité D → A puis montant dû décroissant. Compléter les colonnes jaunes après chaque relance. « Déjà payé » = montant encaissé depuis le {deb_txt} (factures soldées sur la période incluses, reste dû 0).")
        header(ws, 5, 2, ['Catégorie', 'Nb clients', 'Nb factures', 'Dû (XOF)', 'Objectif (XOF)'], 30)
        header(ws, 5, 8, ['Type de service', 'Dû (XOF)'], 30)
        header(ws, 5, 11, ['Ancienneté', 'Nb factures', 'Dû (XOF)'], 30)
        header(ws, 5, 15, ['Comparaison', 'XOF'], 30)
        for i, c in enumerate(CATS):
            r = 6 + i
            row_vals(ws, r, 2, [c, f'=COUNTIFS({r2("D")},"{p}",{r2("I")},B{r})', f'=COUNTIFS({r3("E")},"{p}",{r3("B")},B{r})',
                                f'=SUMIFS({r2("J")},{r2("D")},"{p}",{r2("I")},B{r})', f'=E{r}*{rate_cell[c]}'], [None, 'int', 'int', 'num', 'num'])
        row_vals(ws, 10, 2, ['TOTAL', '=SUM(C6:C9)', '=SUM(D6:D9)', '=SUM(E6:E9)', '=SUM(F6:F9)'], [None, 'int', 'int', 'num', 'num'], bold=True, fill=TOT)
        for i, t in enumerate(types):
            row_vals(ws, 6 + i, 8, [t, f'=SUMIFS({r4("S")},{r4("J")},"{p}",{r4("M")},H{6 + i})'], [None, 'num'])
        row_vals(ws, 6 + ntyp, 8, ['TOTAL', f'=SUM(I6:I{5 + ntyp})'], [None, 'num'], bold=True, fill=TOT)
        for i, t in enumerate(TRANCHES):
            row_vals(ws, 6 + i, 11, [t, f'=COUNTIFS({r3("E")},"{p}",{r3("M")},K{6 + i})', f'=SUMIFS({r3("S")},{r3("E")},"{p}",{r3("M")},K{6 + i})'], [None, 'int', 'num'])
        row_vals(ws, 10, 11, ['TOTAL', '=SUM(L6:L9)', '=SUM(M6:M9)'], [None, 'int', 'num'], bold=True, fill=TOT)
        cmp_ = [(f'Dû au {PD or "rapport précédent"}', float(C[C.pic == p].du_prev.sum()) + (float(SOLD[SOLD.pic == p].du.sum()) if len(SOLD) else 0)),
                (f'Dû au {TD}', '=E10'), ('Variation', '=P7-P6'), ('Clients soldés depuis', int((SOLD.pic == p).sum()) if len(SOLD) else 0),
                ('Montant recouvré depuis', f'=SUMIFS({r8("H")},{r8("E")},"{p}")')]
        for i, (a, b) in enumerate(cmp_):
            row_vals(ws, 6 + i, 15, [a, b], [None, 'int' if i == 3 else 'num'])
        lr = max(8 + ntyp, 13)
        section(ws, lr, 'LISTE DES CLIENTS ET FACTURES DUES')
        hf = ['Catégorie', 'Code client', 'Client', 'Statut client', 'N° facture', "Note d'honoraires liée", 'Date facture', 'Jours de retard', 'Tranche',
              'Type(s) de service', 'Libellé(s)', 'Montant TTC', 'Déjà payé', 'Reste dû (XOF)', 'Date dernier contact',
              'Promesse de paiement (date)', 'Commentaire / résultat de la relance']
        header(ws, lr + 1, 2, hf, 36)
        r = lr + 2
        cp = C[C.pic == p].copy()
        cp['_c'] = cp.categorie.map(lambda c: -CATS.index(c))
        first = r
        sp_p = SP[SP.pic == p]
        liste = [(cc, x) for cc, x in cp.sort_values(['_c', 'du'], ascending=[True, False]).iterrows()]
        soldes = sp_p[~sp_p.cc.isin(cp.index)]
        for cc, g in soldes.groupby('cc', sort=False):
            liste.append((cc, pd.Series(dict(categorie=(g.cat.iloc[0] or ''), client=g.client.iloc[0], statut='Soldé sur la période',
                                             plus_ancienne=g.date.min(), jours=None))))
        liste = liste[:len(cp)] + sorted(liste[len(cp):], key=lambda t: -float(SP[SP.cc == t[0]].enc.sum()))
        for cc, x in liste:
            pc = o[o.cc == cc][['nh_liee', 'date', 'jours', 'tranche', 'types', 'libelles', 'ttc', 'restant']].copy()
            pc['enc'] = [enc_p.get(c, 0.0) for c in pc.index]
            s_ = sp_p[sp_p.cc == cc]
            if len(s_):
                ex_ = pd.DataFrame(dict(nh_liee=s_.nh.values, date=s_.date.values, jours=None, tranche='Soldée', types=s_.types.values,
                                        libelles=s_.libelles.values, ttc=s_.ttc.values, restant=0.0, enc=s_.enc.values), index=s_.code.values)
                pc = pd.concat([pc, ex_])
            pc = pc.sort_values('date')
            pc['types'] = pc.types.fillna('').astype(str)
            n = len(pc)
            row_vals(ws, r, 2, [x.categorie, cc, x.client, x.statut, f'{n} facture(s)', '', x.plus_ancienne, x.jours, '',
                                ' + '.join(t for t in dict.fromkeys(' + '.join(pc.types).split(' + ')) if t), '',
                                f'=SUM(M{r + 1}:M{r + n})', f'=SUM(N{r + 1}:N{r + n})', f'=SUM(O{r + 1}:O{r + n})'],
                     [None, None, None, None, None, None, 'date', 'int', None, None, None, 'num', 'num', 'num'], bold=True, fill=CLI)
            for j in (16, 17, 18):
                put(ws, r, j, None, fill=INP)
            dc_, cm_ = contact(cc)
            ws.cell(r, 16).value = dc_.to_pydatetime() if dc_ is not None else None
            _dates.append(ws.cell(r, 16))
            ws.cell(r, 18).value = cm_
            ws.cell(r, 16).number_format = DATE
            ws.cell(r, 17).number_format = DATE
            for k, (code, y) in enumerate(pc.iterrows()):
                rr_ = r + 1 + k
                row_vals(ws, rr_, 3, [cc, '', '', code, y.nh_liee if isinstance(y.nh_liee, str) else '', y.date,
                                      y.jours if pd.notna(y.jours) else None, y.tranche, y.types, y.libelles, y.ttc, y.enc, y.restant],
                         [None, None, None, None, None, 'date', 'int', None, None, None, 'num', 'num', 'num'], size=9)
                ws.row_dimensions[rr_].outlineLevel = 1
            r += n + 1
        last_ = max(r - 1, first)
        put(ws, r, 2, 'TOTAL', bold=True, fill=TOT)
        for j_ in range(3, 19):
            put(ws, r, j_, None, bold=True, fill=TOT)
        for col_ in ('M', 'N', 'O'):
            put(ws, r, ord(col_) - 64, f'=SUMIFS({col_}{first}:{col_}{last_},F{first}:F{last_},"*facture*")', 'num', bold=True, fill=TOT)
        ws.sheet_properties.outlinePr.summaryBelow = False
        ws.auto_filter.ref = f'B{lr + 1}:R{max(r - 1, lr + 1)}'
        widths(ws, {'B': 13, 'C': 10, 'D': 34, 'E': 11, 'F': 17, 'G': 14, 'H': 15, 'I': 9, 'J': 10, 'K': 20, 'L': 34, 'M': 12, 'N': 12, 'O': 13,
                    'P': 22, 'Q': 13, 'R': 13, 'S': 40})
        ws.freeze_panes = ws.cell(lr + 2, 5)

    # ================= Top 10
    ws = ws10
    title(ws, 'TOP 10 CLIENTS - CRÉANCES', f"Situation au {TD} - montants recalculés par formules à partir de l'onglet '3. Détail factures'")
    section(ws, 4, '1. Les 10 clients ayant le plus grand montant dû')
    header(ws, 5, 2, ['Rang', 'Code client', 'Client', 'Responsable (PIC)', 'Statut', 'Catégorie', 'Nb factures dues', 'Jours de retard max', 'Dû total (XOF)',
                      'dont > 90 j (XOF)', '% du dû total', '% cumulé', 'Commentaire / résultat de la relance'])
    top = C.head(10)
    for i, (cc, x) in enumerate(top.iterrows()):
        r = 6 + i
        row_vals(ws, r, 2, [i + 1, cc, x.client, x.pic, x.statut, x.categorie, f'=COUNTIFS({r3("C")},C{r})', f'=_xlfn.MAXIFS({r3("L")},{r3("C")},C{r})',
                            f'=SUMIFS({r3("S")},{r3("C")},C{r})', f'=SUMIFS({r3("S")},{r3("C")},C{r},{r3("L")},">90")', f'=IF($J$17=0,"",J{r}/$J$17)',
                            f'=SUM($L$6:L{r})', ''], [None, None, None, None, None, None, 'int', 'int', 'num', 'num', 'pct', 'pct', None])
        put(ws, r, 14, contact(cc)[1], fill=INP)
    row_vals(ws, 16, 2, ['', 'Total Top 10', '', '', '', '', '=SUM(H6:H15)', '', '=SUM(J6:J15)', '=SUM(K6:K15)', '=IF($J$17=0,"",J16/$J$17)', '', ''],
             [None] * 6 + ['int', None, 'num', 'num', 'pct', None, None], bold=True, fill=TOT)
    row_vals(ws, 17, 2, ['', 'Total dû - tous clients', '', '', '', '', '', '', f'=SUM({r3("S")})', '', '', '', ''], [None] * 8 + ['num'] + [None] * 4, bold=True)
    section(ws, 19, '2. Les 10 clients ayant le plus de factures en retard de paiement (> 45 jours)')
    header(ws, 20, 2, ['Rang', 'Code client', 'Client', 'Responsable (PIC)', 'Statut', 'Catégorie', 'Nb factures en retard (> 45 j)', 'dont > 90 j',
                       'Montant en retard (XOF)', 'Nb factures dues (total)', 'Dû total (XOF)', 'Jours de retard max', 'Commentaire / résultat de la relance'])
    late = o[o.jours > 45].groupby('cc').agg(n=('code', 'size'), m=('restant', 'sum')).sort_values(['n', 'm'], ascending=False).head(10)
    for i, (cc, y) in enumerate(late.iterrows()):
        r = 21 + i
        x = C.loc[cc]
        row_vals(ws, r, 2, [i + 1, cc, x.client, x.pic, x.statut, x.categorie, f'=COUNTIFS({r3("C")},C{r},{r3("L")},">45")', f'=COUNTIFS({r3("C")},C{r},{r3("L")},">90")',
                            f'=SUMIFS({r3("S")},{r3("C")},C{r},{r3("L")},">45")', f'=COUNTIFS({r3("C")},C{r})', f'=SUMIFS({r3("S")},{r3("C")},C{r})',
                            f'=_xlfn.MAXIFS({r3("L")},{r3("C")},C{r})', ''], [None] * 6 + ['int', 'int', 'num', 'int', 'num', 'int', None])
        put(ws, r, 14, contact(cc)[1], fill=INP)
    row_vals(ws, 31, 2, ['', 'Total Top 10', '', '', '', '', '=SUM(H21:H30)', '=SUM(I21:I30)', '=SUM(J21:J30)', '=SUM(K21:K30)', '=SUM(L21:L30)', '', ''],
             [None] * 6 + ['int', 'int', 'num', 'int', 'num', None, None], bold=True, fill=TOT)
    section(ws, 33, '3. Répartition des clients du Top 10 par responsable')
    header(ws, 34, 3, ['Responsable (PIC)', 'Clients Top 10 montant', 'Dû Top 10 montant (XOF)', 'Clients Top 10 retard', 'Factures en retard (Top 10)'])
    for i, p in enumerate(sorted(pic_order)):
        r = 35 + i
        row_vals(ws, r, 3, [p, f'=COUNTIFS($E$6:$E$15,C{r})', f'=SUMIFS($J$6:$J$15,$E$6:$E$15,C{r})', f'=COUNTIFS($E$21:$E$30,C{r})', f'=SUMIFS($H$21:$H$30,$E$21:$E$30,C{r})'],
                 [None, 'int', 'num', 'int', 'int'])
    widths(ws, {'B': 6, 'C': 11, 'D': 38, 'E': 13, 'F': 10, 'G': 12, 'H': 11, 'I': 11, 'J': 14, 'K': 14, 'L': 10, 'M': 10, 'N': 40})

    # ================= 5. Dû par type
    title(ws5, 'MONTANT DÛ PAR CLIENT ET TYPE DE SERVICE', f'Situation au {TD} - dû ventilé par ligne de prestation - trié par montant dû décroissant')
    header(ws5, 5, 2, ['Code client', 'Client', 'Responsable (PIC)', 'Catégorie', 'Jours de retard max'] + types + ['Total dû (XOF)'])
    for i, (cc, x) in enumerate(C.iterrows()):
        r = 6 + i
        v = [cc, x.client, x.pic, x.categorie, x.jours] + [f'=SUMIFS({r4("S")},{r4("H")},$B{r},{r4("M")},"{t}")' for t in types] + [f'=SUM(G{r}:{L(6 + ntyp)}{r})']
        row_vals(ws5, r, 2, v, [None, None, None, None, 'int'] + ['num'] * (ntyp + 1))
    t5 = 6 + len(C)
    total_ref(ws5, t5, 6, t5 - 1, [L(j) for j in range(7, 8 + ntyp)], fin=7 + ntyp)
    widths(ws5, {'B': 10, 'C': 38, 'D': 12, 'E': 12, 'F': 9, **{L(j): 12 for j in range(7, 8 + ntyp)}})
    ws5.freeze_panes = 'D6'
    ws5.auto_filter.ref = f'B5:{L(7 + ntyp)}{t5 - 1}'

    # ================= 6. Dû par période
    title(ws6, 'MONTANT DÛ PAR PÉRIODE DE FACTURATION ET TYPE DE SERVICE', f'Situation au {TD}')
    header(ws6, 5, 2, ['Période (AAAA-MM)'] + types + ['Total dû (XOF)', 'Nb factures'])
    per = o.date.dt.strftime('%Y-%m')
    for i, pr in enumerate(sorted(per.dropna().unique())):
        r = 6 + i
        v = [pr] + [f'=SUMIFS({r4("S")},{r4("F")},$B{r},{r4("M")},"{t}")' for t in types] + [f'=SUM(C{r}:{L(2 + ntyp)}{r})', int((per == pr).sum())]
        row_vals(ws6, r, 2, v, [None] + ['num'] * (ntyp + 1) + ['int'])
    t6 = 6 + per.nunique()
    row_vals(ws6, t6, 2, ['TOTAL'] + [f'=SUM({L(j)}6:{L(j)}{t6 - 1})' for j in range(3, 5 + ntyp)], [None] + ['num'] * (ntyp + 1) + ['int'], bold=True, fill=TOT)
    widths(ws6, {'B': 14, **{L(j): 12 for j in range(3, 5 + ntyp)}})

    # ================= 7. Clients C et D
    cd = C[C.categorie.isin(CATS[2:])].copy()
    cd['_c'] = cd.categorie.map(lambda c: -CATS.index(c))
    cd = cd.sort_values(['_c', 'du'], ascending=[True, False])
    title(ws7, 'CLIENTS À RISQUE ÉLEVÉ ET CRITIQUE (CATÉGORIES C ET D)', f'Situation au {TD} - {len(cd)} clients dont la facture la plus ancienne a plus de 60 jours')
    header(ws7, 5, 2, ['Catégorie', 'Code client', 'Client', 'Responsable (PIC)', 'Statut client', 'Nb factures dues', 'Facture la plus ancienne',
                       'Jours de retard max', 'Dû total (XOF)', f'Dû au {PD or "rapport précédent"}', 'Variation (XOF)', 'Action / Décision'])
    for i, (cc, x) in enumerate(cd.iterrows()):
        r = 6 + i
        row_vals(ws7, r, 2, [x.categorie, cc, x.client, x.pic, x.statut, int(x.nb), x.plus_ancienne, x.jours,
                             float(x.du), x.du_prev, f'=J{r}-K{r}', ''], [None] * 5 + ['int', 'date', 'int', 'num', 'num', 'num', None])
        put(ws7, r, 13, None, fill=INP)
    widths(ws7, {'B': 13, 'C': 10, 'D': 38, 'E': 12, 'F': 11, 'G': 9, 'H': 12, 'I': 9, 'J': 13, 'K': 13, 'L': 12, 'M': 40})
    ws7.freeze_panes = 'E6'
    ws7.auto_filter.ref = f'B5:M{max(6, 5 + len(cd))}'
    total_ref(ws7, 6 + len(cd), 6, 5 + len(cd), ['J', 'K', 'L'], fin=13)

    # ================= 9. Anomalies
    title(ws9, 'ANOMALIES ET POINTS À VÉRIFIER', "Corriger dans parametres_recouvrement.xlsx (onglets 'Types de service' / 'Répartition') puis relancer le script.")
    header(ws9, 5, 2, ["Type d'anomalie", 'Référence', 'Détail / action'], 20)
    an = S['anomalies'] or [('Aucune anomalie détectée', '', '')]
    for i, a in enumerate(an):
        row_vals(ws9, 6 + i, 2, list(a))
    widths(ws9, {'B': 32, 'C': 40, 'D': 90})

    # ================= KAP CONSEIL
    k = S['conseil'].sort_values(['cc', 'date'])
    title(wsk, 'CRÉANCES KAP CONSEIL - SUIVI À PART', f"Situation au {TD}. Factures de l'entité KAP CONSEIL : non incluses dans le recouvrement KAP ni réparties aux collaborateurs. En charge : {prm.conseil_resp}. Compléter les colonnes jaunes après chaque relance.")
    header(wsk, 5, 2, ['Code client', 'Client', 'En charge', 'N° facture', 'Date facture', 'Jours de retard', 'Tranche', 'Libellé(s)', 'Montant TTC', 'Déjà payé',
                       'Reste dû (XOF)', 'Date dernier contact', 'Promesse de paiement (date)', 'Commentaire / résultat de la relance'])
    LL = S['lignes'] if False else None
    for i, (code, x) in enumerate(k.iterrows()):
        r = 6 + i
        dc_, cm_ = contact(x.cc)
        _dates.append(wsk.cell(r, 13))
        row_vals(wsk, r, 2, [x.cc, x.client, prm.conseil_resp, code, x.date, x.jours, x.tranche, x.libelles, x.ttc, x.deja, x.restant,
                             dc_.to_pydatetime() if dc_ is not None else None, None, cm_],
                 [None, None, None, None, 'date', 'int', None, None, 'num', 'num', 'num', 'date', 'date', None])
        for j in (13, 14, 15):
            wsk.cell(r, j).fill = INP
    tk = 6 + len(k)
    total_ref(wsk, tk, 6, tk - 1, ['J', 'K', 'L'], fin=15)
    wsk.auto_filter.ref = f'B5:O{tk - 1}'
    widths(wsk, {'B': 10, 'C': 34, 'D': 13, 'E': 17, 'F': 11, 'G': 9, 'H': 9, 'I': 30, 'J': 12, 'K': 12, 'L': 13, 'M': 13, 'N': 13, 'O': 40})
    from rec_clone import appliquer as cloner
    cloner(wb, 'Rapport.xlsx')
    from rec_miseenpage import appliquer
    appliquer(wb, 'Rapport.xlsx')
    for c_ in _dates:
        if c_.value is not None:
            c_.number_format = 'dd/mm/yyyy'
    wb.calculation.fullCalcOnLoad = True
    wb.save(path)
    return dict(C=C, REC=REC, SOLD=SOLD, mv=mv)
