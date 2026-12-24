# -*- coding: utf-8 -*-
"""Rapport de flux de recouvrement sur la période (tableau de passage du dû)."""
import pandas as pd, numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter as L
from rec_styles import *
from rec_moteur import CATS, TRANCHES, PICS, NA, fmt_d, semaines, jours_ouvres

F0, F1, F2, F3, F4, F5 = ('0. Synthèse', '1. Par responsable', '2. Par client', '3. Détail par facture', '4. Encaissements', '5. Mouvements hors caisse')


def ecrire(path, R, prm, du_rapport, nb_rapport, nom_rapport, nom_ouverture, sources, relances=None):
    P = R['P'].copy()
    E = R['E'].copy()
    deb, T = R['debut'], R['T']
    DD, TD = fmt_d(deb), fmt_d(T)
    D0 = fmt_d(deb - pd.Timedelta(days=0))
    d0, dT = deb.strftime('%d/%m'), T.strftime('%d/%m')
    lab0 = f'Dû au {d0}'
    labT = f'Dû au {dT}'
    weeks = semaines(deb, T)
    E['sem'] = E.d.map(lambda d: next((w[0] for w in weeks if w[1] <= d <= w[2]), ''))
    E['clé'] = np.where(E.piece != E.cle, E.cle, '')
    rel = relances or {}
    NV = f'Nouvelle (après {d0})'
    P['tr0'] = P.tr0.replace('Nouvelle', NV)
    P['cat0'] = P.cat0.where(P.cat0 != 'Nouvelle', None)
    E['tr0'] = E.tr0.replace('Nouvelle', NV)
    pics = [p for p in PICS] + ([NA] if (P.pic == NA).any() else [])
    wb = Workbook()
    ws0 = wb.active
    ws0.title = F0
    ws1, ws2, ws3, ws4, ws5 = [wb.create_sheet(n) for n in (F1, F2, F3, F4, F5)]

    # ================= 3. Détail par facture
    P['_o'] = (~P.ouverture).astype(int)
    P = P.sort_values(['cc', 'date']).copy()
    title(ws3, f"TABLEAU DE PASSAGE PAR FACTURE / NOTE D'HONORAIRES - {DD} → {TD}", f"Dû {d0} = rapport du {d0} (hors KAP CONSEIL) · Encaissé = {R.get('source_paiements', 'règlements')} (date de paiement {d0}-{dT}) · Dû {dT} = rapport du {dT} · Avoir : encaissé 0, dû fin = 0")
    h3 = ['N° facture / NH', 'N° actuel (si NH convertie)', 'Code client', 'Client', 'Responsable (PIC)', 'Société', 'Date facture', f'Catégorie client {d0}',
          f'Tranche au {d0}', 'Mouvement', lab0, 'Nouvelle facturation', 'Encaissé période', 'Avoir', 'Paiement antérieur saisi', 'Révision de montant',
          "Supprimée de l'export", 'Arrondi', labT, 'Contrôle (doit = 0)', 'Dernier encaissement']
    header(ws3, 5, 2, h3, 48)
    fm = [None] * 6 + ['date', None, None, None] + ['num'] * 10 + ['date']
    for i, (k, x) in enumerate(P.iterrows()):
        r = 6 + i
        row_vals(ws3, r, 2, [k, x.n_actuel, x.cc, x.client, x.pic, x.entite, x.date, x.cat0, x.tr0, x.mvt, x.du0, x.nouv, x.enc, x.avoir, x.p_ant,
                             x.revision, x.supp, x.arrondi, x.fin, f'=L{r}+M{r}-N{r}-O{r}-P{r}-Q{r}-R{r}-S{r}-T{r}', x.dernier], fm)
    a3, b3 = 6, 5 + max(len(P), 1)
    r3 = lambda c: rng(F3, c, a3, b3)
    widths(ws3, {'B': 17, 'C': 17, 'D': 10, 'E': 32, 'F': 12, 'G': 14, 'H': 11, 'I': 13, 'J': 11, 'K': 26, **{L(j): 12 for j in range(12, 22)}, 'V': 12})
    ws3.freeze_panes = 'F6'
    ws3.auto_filter.ref = f'B5:V{b3}'
    total_ref(ws3, b3 + 1, 6, b3, [L(j) for j in range(12, 22)], fin=22)

    # ================= 4. Encaissements
    title(ws4, f'DÉTAIL DES ENCAISSEMENTS DU {DD} AU {TD}', f"Source : {R.get('source_paiements', 'règlements')} - une ligne par paiement · Caisse / banque : rapprochement avec l'export des règlements (facture + date + montant)")
    h4 = ['Date paiement', 'Semaine', 'N° facture / NH payée', "Clé suivi (NH d'origine)", 'Code client', 'Client', 'Responsable (PIC)', 'Société',
          'Type de paiement', 'Canal', 'Caisse / Banque', 'N° règlement', 'Référence du paiement', f'Tranche au {d0}', 'Montant encaissé (XOF)']
    header(ws4, 5, 2, h4)
    for i, x in enumerate(E.itertuples()):
        row_vals(ws4, 6 + i, 2, [x.d, x.sem, x.piece, x.clé, x.cc, x.client, x.pic, x.societe, x.type, x.canal, x.cb, x.reg, x.ref, x.tr0, x.montant],
                 ['date'] + [None] * 13 + ['num'])
    a4, b4 = 6, 5 + max(len(E), 1)
    r4 = lambda c: rng(F4, c, a4, b4)
    widths(ws4, {'B': 11, 'C': 16, 'D': 17, 'E': 15, 'F': 10, 'G': 32, 'H': 12, 'I': 14, 'J': 11, 'K': 12, 'L': 18, 'M': 15, 'N': 40, 'O': 12, 'P': 13})
    ws4.freeze_panes = 'C6'
    ws4.auto_filter.ref = f'B5:P{b4}'
    total_ref(ws4, b4 + 1, 6, b4, ['P'], fin=16)

    # ================= 2. Par client
    g = P.groupby('cc').agg(client=('client', 'first'), pic=('pic', 'first'), du0=('du0', 'sum'), enc=('enc', 'sum'), dernier=('dernier', 'max'))
    g = g.sort_values(['enc', 'du0'], ascending=False)
    title(ws2, f'FLUX DE RECOUVREMENT PAR CLIENT - {DD} → {TD}', "Formules SUMIFS sur l'onglet 3 · trié par montant encaissé décroissant")
    h2 = ['Code client', 'Client', 'Responsable (PIC)', lab0, 'Nouvelle facturation', 'Encaissé période', 'Avoirs', 'Autres ajustements', labT,
          'Variation du dû', 'Taux de recouvrement', 'Nb paiements', 'Dernier paiement']
    header(ws2, 5, 2, h2)
    for i, (cc, x) in enumerate(g.iterrows()):
        r = 6 + i
        sm = lambda c: f'SUMIFS({r3(c)},{r3("D")},$B{r})'
        row_vals(ws2, r, 2, [cc, x.client, x.pic, '=' + sm('L'), '=' + sm('M'), '=' + sm('N'), '=' + sm('O'),
                             f'={sm("P")}+{sm("Q")}+{sm("R")}+{sm("S")}', '=' + sm('T'), f'=J{r}-E{r}', f'=IF(E{r}+F{r}=0,"",G{r}/(E{r}+F{r}))',
                             f'=COUNTIFS({r4("F")},$B{r})', f'=IF(M{r}=0,"",_xlfn.MAXIFS({r4("B")},{r4("F")},$B{r}))'], [None, None, None] + ['num'] * 7 + ['pct', 'int', 'date'])
    t2 = 6 + len(g)
    total_ref(ws2, t2, 6, t2 - 1, ['E', 'F', 'G', 'H', 'I', 'J', 'K', 'M'], {'L': f'=IF(E{t2}+F{t2}=0,"",G{t2}/(E{t2}+F{t2}))'}, fin=14, pct=('L',))
    widths(ws2, {'B': 10, 'C': 36, 'D': 12, **{L(j): 13 for j in range(5, 12)}, 'L': 11, 'M': 10, 'N': 12, 'O': 34})
    ws2.freeze_panes = 'D6'
    ws2.auto_filter.ref = f'B5:N{t2 - 1}'

    # ================= 1. Par responsable
    title(ws1, f'FLUX DE RECOUVREMENT PAR RESPONSABLE (PIC) - {DD} → {TD}',
          f"PIC = répartition en vigueur au {dT} (paramètres - Répartition) appliquée aussi au dû du {d0} · Objectif = dû {d0} par tranche × objectif paramètres")
    h1 = ['Responsable (PIC)', f'Nb clients au {d0}', lab0, 'Nouvelle facturation', 'Encaissé période', f'dont sur dû {d0}', 'dont sur nouvelles factures',
          'Avoirs', 'Autres ajustements', labT, 'Variation du dû', f'Taux de recouvrement (Encaissé / (Dû {d0} + Nouv.))', f'Taux sur dû {d0}',
          'Objectif indicatif (XOF)', 'Atteinte objectif', 'Nb paiements', 'Part des encaissements']
    header(ws1, 5, 2, h1, 60)
    obj = {p: sum(P[(P.pic == p) & P.ouverture & (P.tr0 == t)].du0.sum() * prm.taux_tr[t] for t in TRANCHES) for p in pics}
    ncl = {p: P[(P.pic == p) & (P.du0 > 0)].cc.nunique() for p in pics}
    t1 = 6 + len(pics)
    for i, p in enumerate(pics):
        r = 6 + i
        s = lambda c, extra='': f'SUMIFS({r3(c)},{r3("F")},$B{r}{extra})'
        row_vals(ws1, r, 2, [p, ncl[p], '=' + s('L'), '=' + s('M'), '=' + s('N'), '=' + s('N', f',{r3("L")},">0"'), f'=F{r}-G{r}', '=' + s('O'),
                             f'={s("P")}+{s("Q")}+{s("R")}+{s("S")}', '=' + s('T'), f'=K{r}-D{r}', f'=IF(D{r}+E{r}=0,"",F{r}/(D{r}+E{r}))',
                             f'=IF(D{r}=0,"",G{r}/D{r})', '=' + '+'.join(f'{s("L", f",{r3(chr(74))},{chr(34)}{t}{chr(34)}")}*{prm.taux_tr[t]:g}' for t in TRANCHES), f'=IF(O{r}=0,"",G{r}/O{r})', f'=COUNTIFS({r4("H")},$B{r})', f'=IF($F${t1}=0,"",F{r}/$F${t1})'],
                 [None, 'int'] + ['num'] * 10 + ['pct', 'pct', 'num', 'pct', 'int', 'pct'])
        ws1.cell(r, 2).font = Font(name=F, size=10, bold=True)
    row_vals(ws1, t1, 2, ['TOTAL'] + [f'=SUM({L(j)}6:{L(j)}{t1 - 1})' for j in range(3, 13)] +
             [f'=IF(D{t1}+E{t1}=0,"",F{t1}/(D{t1}+E{t1}))', f'=IF(D{t1}=0,"",G{t1}/D{t1})', f'=SUM(O6:O{t1 - 1})', f'=IF(O{t1}=0,"",G{t1}/O{t1})',
              f'=SUM(Q6:Q{t1 - 1})', f'=SUM(R6:R{t1 - 1})'], [None, 'int'] + ['num'] * 10 + ['pct', 'pct', 'num', 'pct', 'int', 'pct'], bold=True, fill=TOT)
    wr = t1 + 2
    section(ws1, wr, 'Encaissements par semaine et par responsable (XOF)')
    header(ws1, wr + 1, 2, ['Responsable (PIC)'] + [w[0] for w in weeks] + ['Total'], 30)
    for i, p in enumerate(pics):
        r = wr + 2 + i
        v = [p] + [f'=SUMIFS({r4("P")},{r4("H")},$B{r},{r4("C")},{L(3 + j)}${wr + 1})' for j, w in enumerate(weeks)] + [f'=SUM(C{r}:{L(2 + len(weeks))}{r})']
        row_vals(ws1, r, 2, v, [None] + ['num'] * (len(weeks) + 1))
    tw = wr + 2 + len(pics)
    row_vals(ws1, tw, 2, ['TOTAL'] + [f'=SUM({L(j)}{wr + 2}:{L(j)}{tw - 1})' for j in range(3, 4 + len(weeks))], [None] + ['num'] * (len(weeks) + 1), bold=True, fill=TOT)
    widths(ws1, {'B': 18, **{L(j): 13 for j in range(3, 19)}})
    pic_row = {p: 6 + i for i, p in enumerate(pics)}

    # ================= 5. Mouvements hors caisse
    title(ws5, 'MOUVEMENTS NON MONÉTAIRES DE LA PÉRIODE (réduisent le dû sans encaissement dans la période)',
          f"Avoirs · paiements datés avant le {d0} mais saisis après le rapport du {d0} · révisions de montant · factures/NH disparues de l'export · arrondis")
    header(ws5, 5, 2, ['Nature', 'N° facture / NH', 'N° actuel', 'Code client', 'Client', 'Responsable (PIC)', lab0, 'Nouvelle facturation', 'Encaissé période',
                       "Montant de l'ajustement", labT, 'Commentaire'])
    com = {'avoir': ('Avoir', 'Facture annulée par avoir : encaissé = 0, dû fin de période = 0'),
           'p_ant': (f'Paiement antérieur au {d0}', f"Paiement daté avant le {d0} (saisi après le rapport du {d0}) ou avance déjà reçue - non compté dans les encaissements de la période"),
           'revision': ('Montant révisé', 'Montant de la facture / NH modifié dans Guindy'),
           'supp': ("Supprimée de l'export", "Pièce absente de l'export : à confirmer avec la comptabilité (suppression / annulation)"),
           'arrondi': ('Arrondi', f'Écart de 1 XOF / reliquat < {int(prm.seuil)} XOF')}
    r = 6
    for col, (nat, cm) in com.items():
        for k, x in P[P[col].abs() >= 0.5].iterrows():
            row_vals(ws5, r, 2, [nat, k, x.n_actuel, x.cc, x.client, x.pic, x.du0, x.nouv, x.enc, x[col], x.fin, cm], [None] * 6 + ['num'] * 5 + [None])
            r += 1
    t5 = r
    total_ref(ws5, t5, 6, t5 - 1, ['H', 'I', 'J', 'K', 'L'], fin=13)
    ws5.auto_filter.ref = f'B5:M{t5 - 1}'
    widths(ws5, {'B': 26, 'C': 17, 'D': 17, 'E': 11, 'F': 32, 'G': 12, 'H': 13, 'I': 13, 'J': 13, 'K': 14, 'L': 13, 'M': 60})

    # ================= 0. Synthèse
    title(ws0, 'RAPPORT DE FLUX DE TRÉSORERIE - RECOUVREMENT DES CRÉANCES', f'KAP Expertise - période du {DD} au {TD} (hors KAP CONSEIL) · tous les montants sont en XOF')
    section(ws0, 4, '1. TABLEAU DE PASSAGE DU DÛ CLIENTS')
    header(ws0, 5, 2, ['Rubrique', 'Montant (XOF)', 'Nb factures / NH', 'Commentaire'], 20)
    cnt = lambda c, crit='">0"': f'=COUNTIFS({r3(c)},{crit})'
    kc = R.get('conseil_ouverture')
    tp = [(f'Dû au {DD} (solde d\'ouverture)', f'=SUM({r3("L")})', cnt('L'), f"Rapport recouvrement {d0} - hors " + (f"{kc[0]} factures KAP CONSEIL ({nb(kc[1])})" if kc else 'KAP CONSEIL')),
          ('+ Nouvelle facturation de la période', f'=SUM({r3("M")})', cnt('M'), f'Factures / NH non présentes au {d0} (net des paiements antérieurs)'),
          ('− Encaissements de la période', f'=-SUM({r3("N")})', f'=COUNT({r4("P")})', f'Paiements datés du {d0} au {dT} (nb = nb de paiements)'),
          ('− Avoirs (encaissé 0, dû ramené à 0)', f'=-SUM({r3("O")})', cnt('O'), 'Factures annulées par avoir'),
          (f'− Paiements antérieurs au {d0} saisis tardivement', f'=-SUM({r3("P")})', cnt('P'), f'Paiements datés avant le {d0} (ou avances déjà reçues), non encore saisis lors du rapport du {d0}'),
          ('− Révisions de montant', f'=-SUM({r3("Q")})', cnt('Q'), 'Montant facture / NH modifié'),
          ("− Factures / NH disparues de l'export", f'=-SUM({r3("R")})', cnt('R'), 'À confirmer avec la comptabilité (suppression / annulation)'),
          ('− Arrondis', f'=-SUM({r3("S")})', cnt('S', '"<>0"'), f'Écarts < {int(prm.seuil)} XOF / reliquats')]
    for i, (a, b, c, d) in enumerate(tp):
        row_vals(ws0, 6 + i, 2, [a, b, c, d], [None, 'num', 'int', None])
    row_vals(ws0, 14, 2, [f'Dû au {TD} calculé (passage)', '=SUM(C6:C13)', '', ''], [None, 'num', None, None], bold=True, fill=TOT)
    row_vals(ws0, 15, 2, [f'Dû au {TD} - rapport recouvrement {dT}', f'=SUM({r3("T")})', cnt('T'), f'{nom_rapport} ({nb_rapport} factures / NH)'], [None, 'num', 'int', None])
    row_vals(ws0, 16, 2, ['Écart de contrôle (doit être 0)', '=C14-C15', '', '=IF(ABS(C16)<1,"OK - le passage est équilibré","À VÉRIFIER")'], [None, 'num', None, None], bold=True)
    section(ws0, 18, '2. INDICATEURS CLÉS')
    header(ws0, 19, 2, ['Indicateur', 'Valeur', '', 'Lecture'], 20)
    jo = jours_ouvres(deb, T, feries=False)   # comme NETWORKDAYS dans le classeur de Hai
    tot = f"'{F1}'!"
    r2_ = lambda c: rng(F2, c, 6, t2 - 1)
    nwd = f'NETWORKDAYS(DATE({deb.year},{deb.month},{deb.day}),DATE({T.year},{T.month},{T.day}))'
    ind = [('Encaissements de la période (XOF)', '=-C8', 'num', f'Total des paiements datés du {d0} au {dT}'),
           (f'  dont sur créances au {d0}', f'=SUMIFS({r3("N")},{r3("L")},">0")', 'num', "Recouvrement du stock d'ouverture"),
           ('  dont sur factures émises dans la période', '=C20-C21', 'num', "Factures payées dans la période d'émission"),
           ('Taux de recouvrement global', '=IF(C6+C7=0,"",C20/(C6+C7))', 'pct', f'Encaissements / (Dû {d0} + nouvelle facturation)'),
           (f'Taux de recouvrement du stock au {d0}', '=IF(C6=0,"",C21/C6)', 'pct', f'Encaissements sur créances d\'ouverture / Dû {d0}'),
           ('Réduction nette du dû', '=IF(C6=0,"",(C6-C15)/C6)', 'pct', f'(Dû {d0} − Dû {dT}) / Dû {d0} - inclut nouvelle facturation, avoirs et ajustements'),
           ('Encaissement moyen par jour ouvré', f'=C20/{nwd}', 'num', f'{jo} jours ouvrés (lun.-ven.) du {d0} au {dT}'),
           ('Nombre de paiements reçus', f'=COUNT({r4("P")})', 'int', 'Lignes de paiement'),
           ('Nombre de clients ayant payé', f'=SUMPRODUCT(({r2_("G")}>0)*1)', 'int', 'Clients avec au moins un encaissement'),
           (f'Clients soldés au {dT} (dû {d0} > 0, dû {dT} = 0)', f'=SUMPRODUCT(({r2_("E")}>0)*({r2_("J")}<0.5))', 'int', 'Clients sortis du portefeuille débiteur'),
           ('Paiement moyen (XOF)', '=IF(C27=0,"",C20/C27)', 'num', ''),
           ('Objectif indicatif de recouvrement (XOF)', f'={tot}O{t1}', 'num', f'Dû {d0} par tranche × objectif paramètres'),
           ("Atteinte de l'objectif", '=IF(C31=0,"",C21/C31)', 'pct', f'Encaissé sur stock {d0} / objectif')]
    for i, (a, b, f_, c) in enumerate(ind):
        row_vals(ws0, 20 + i, 2, [a, b, '', c], [None, f_, None, None])
    s3 = 20 + len(ind) + 1
    section(ws0, s3, '3. ENCAISSEMENTS PAR RESPONSABLE')
    header(ws0, s3 + 1, 2, ['Responsable (PIC)', 'Encaissé période', lab0, labT, 'Taux de recouvrement', 'Part des encaissements'], 30)
    for i, p in enumerate(pics + ['TOTAL']):
        r, s = s3 + 2 + i, (pic_row[p] if p != 'TOTAL' else t1)
        row_vals(ws0, r, 2, [p, f"={tot}F{s}", f"={tot}D{s}", f"={tot}K{s}", f"={tot}M{s}", f"={tot}R{s}"], [None, 'num', 'num', 'num', 'pct', 'pct'],
                 bold=(p == 'TOTAL'), fill=TOT if p == 'TOTAL' else None)
    s4 = s3 + 2 + len(pics) + 2
    section(ws0, s4, '4. ENCAISSEMENTS PAR CANAL ET PAR CAISSE / BANQUE')
    header(ws0, s4 + 1, 2, ['Canal', 'Montant', 'Nb', '%'], 20)
    header(ws0, s4 + 1, 7, ['Caisse / Banque', 'Montant', 'Nb', '%'], 20)
    can = E.groupby('canal').montant.sum().sort_values(ascending=False).index.tolist()
    cbs = E.groupby('cb').montant.sum().sort_values(ascending=False).index.tolist()
    rt = s4 + 2 + len(can)
    rt2 = s4 + 2 + len(cbs)
    for i, c in enumerate(can):
        r = s4 + 2 + i
        row_vals(ws0, r, 2, [c, f'=SUMIFS({r4("P")},{r4("K")},B{r})', f'=COUNTIFS({r4("K")},B{r})', f'=IF($C${rt}=0,"",C{r}/$C${rt})'], [None, 'num', 'int', 'pct'])
    row_vals(ws0, rt, 2, ['TOTAL', f'=SUM(C{s4 + 2}:C{rt - 1})', f'=SUM(D{s4 + 2}:D{rt - 1})', f'=SUM(E{s4 + 2}:E{rt - 1})'], [None, 'num', 'int', 'pct'], bold=True, fill=TOT)
    for i, c in enumerate(cbs):
        r = s4 + 2 + i
        row_vals(ws0, r, 7, [c, f'=SUMIFS({r4("P")},{r4("L")},G{r})', f'=COUNTIFS({r4("L")},G{r})', f'=IF($H${rt2}=0,"",H{r}/$H${rt2})'], [None, 'num', 'int', 'pct'])
    row_vals(ws0, rt2, 7, ['TOTAL', f'=SUM(H{s4 + 2}:H{rt2 - 1})', f'=SUM(I{s4 + 2}:I{rt2 - 1})', f'=SUM(J{s4 + 2}:J{rt2 - 1})'], [None, 'num', 'int', 'pct'], bold=True, fill=TOT)
    s5 = max(rt, rt2) + 2
    section(ws0, s5, '5. ENCAISSEMENTS PAR SEMAINE')
    header(ws0, s5 + 1, 2, ['Semaine', 'Montant', 'Nb paiements', '% cumulé'], 20)
    for i, w in enumerate(weeks):
        r = s5 + 2 + i
        row_vals(ws0, r, 2, [w[0], f'=SUMIFS({r4("P")},{r4("C")},B{r})', f'=COUNTIFS({r4("C")},B{r})', f'=SUM($C${s5 + 2}:C{r})/SUM($C${s5 + 2}:$C${s5 + 1 + len(weeks)})'], [None, 'num', 'int', 'pct'])
    rw = s5 + 2 + len(weeks)
    row_vals(ws0, rw, 2, ['TOTAL', f'=SUM(C{s5 + 2}:C{rw - 1})', f'=SUM(D{s5 + 2}:D{rw - 1})', ''], [None, 'num', 'int', None], bold=True, fill=TOT)
    s6 = rw + 2
    section(ws0, s6, f"6. RECOUVREMENT SELON L'ANCIENNETÉ DE LA CRÉANCE AU {d0}")
    header(ws0, s6 + 1, 2, [f'Tranche au {d0}', lab0, 'Encaissé période', 'Taux de recouvrement', 'Objectif', labT], 20)
    for i, t in enumerate(TRANCHES + ['Nouvelle']):
        r = s6 + 2 + i
        lab = t if t != 'Nouvelle' else f'Nouvelle (après {d0})'
        smn = f'SUMIFS({r3("M")},{r3("J")},B{r})'
        row_vals(ws0, r, 2, [lab, f'=SUMIFS({r3("L")},{r3("J")},B{r})', f'=SUMIFS({r3("N")},{r3("J")},B{r})',
                             (f'=IF(C{r}=0,"",D{r}/C{r})' if t != 'Nouvelle' else f'=IF({smn}=0,"",D{r}/{smn})'),
                             prm.taux_tr.get(t), f'=SUMIFS({r3("T")},{r3("J")},B{r})'], [None, 'num', 'num', 'pct', 'pct', 'num'])
    ra_ = s6 + 7
    row_vals(ws0, ra_, 2, ['TOTAL', f'=SUM(C{s6 + 2}:C{ra_ - 1})', f'=SUM(D{s6 + 2}:D{ra_ - 1})', '', '', f'=SUM(G{s6 + 2}:G{ra_ - 1})'], [None, 'num', 'num', None, None, 'num'], bold=True, fill=TOT)
    note(ws0, ra_ + 1, 'Nouvelle : taux = encaissé / nouvelle facturation.')
    s7 = ra_ + 3
    section(ws0, s7, '7. LES 10 CLIENTS AYANT LE PLUS PAYÉ DANS LA PÉRIODE')
    header(ws0, s7 + 1, 2, ['Client', 'Responsable (PIC)', 'Encaissé période', lab0, labT, 'Taux de recouvrement'], 20)
    ntop = min(10, len(g))
    for i in range(ntop):
        r, q2 = s7 + 2 + i, 6 + i
        row_vals(ws0, r, 2, [f"='{F2}'!C{q2}", f"='{F2}'!D{q2}", f"='{F2}'!G{q2}", f"='{F2}'!E{q2}", f"='{F2}'!J{q2}", f"='{F2}'!L{q2}"],
                 [None, None, 'num', 'num', 'num', 'pct'])
    top = range(ntop)
    rt7 = s7 + 2 + len(top)
    row_vals(ws0, rt7, 2, ['Total Top 10', '', f'=SUM(D{s7 + 2}:D{rt7 - 1})', f'=SUM(E{s7 + 2}:E{rt7 - 1})', f'=SUM(F{s7 + 2}:F{rt7 - 1})', f'=IF(C20=0,"",D{rt7}/C20)'],
             [None, None, 'num', 'num', 'num', 'pct'], bold=True, fill=TOT)
    note(ws0, rt7 + 1, 'Dernière colonne de la ligne total = part du Top 10 dans les encaissements de la période.')
    s8 = rt7 + 3
    section(ws0, s8, '8. ANALYSE ET RECOMMANDATIONS (analyste flux de trésorerie)')
    enc_t = P.enc.sum(); du0_t = P.du0.sum(); nv = P.nouv.sum(); fin_t = P.fin.sum()
    stock_fin = P[P.ouverture].fin.sum()
    byp = P.groupby('pic').agg(enc=('enc', 'sum'), du0=('du0', 'sum'), nouv=('nouv', 'sum'), fin=('fin', 'sum'))
    byp['taux'] = byp.enc / (byp.du0 + byp.nouv)
    encs = P[P.ouverture].groupby('pic').enc.sum()
    byp['ts'] = encs.reindex(byp.index).fillna(0) / byp.du0.where(byp.du0 > 0)
    byp['obj'] = [sum(P[(P.pic == q_) & P.ouverture & (P.tr0 == t)].du0.sum() * prm.taux_tr[t] for t in TRANCHES) for q_ in byp.index]
    byp['att'] = encs.reindex(byp.index).fillna(0) / byp.obj.where(byp.obj > 0)
    byp = byp.loc[[q_ for q_ in PICS if q_ in byp.index]]
    wk = E.groupby('sem').montant.sum()
    jour = E.groupby('d').agg(m=('montant', 'sum'), n=('montant', 'size'))
    tr_rate = {t: (P[P.tr0 == t].enc.sum() / P[P.tr0 == t].du0.sum() if P[P.tr0 == t].du0.sum() else np.nan) for t in TRANCHES}
    objt = sum(P[P.ouverture & (P.tr0 == t)].du0.sum() * prm.taux_tr[t] for t in TRANCHES)
    nvx = P[~P.ouverture]
    fin_mois = nvx[nvx.date.dt.is_month_end].nouv.sum() if len(nvx) else 0
    av = P[P.avoir > 0].groupby('client').avoir.sum().sort_values(ascending=False)
    chq = E[E.canal == 'Chèque'].montant.sum()
    age = (T - P.date).dt.days
    deb = P[P.fin > 0].assign(p90=lambda x: np.where(age[x.index] > 90, x.fin, 0)).groupby(['cc', 'client', 'pic']).agg(fin=('fin', 'sum'), p90=('p90', 'sum')).sort_values('fin', ascending=False).head(10)
    retard = P[(P.fin > 0) & (age > 45)].groupby(['cc', 'pic']).agg(n=('fin', 'size'), m=('fin', 'sum')).sort_values(['n', 'm'], ascending=False).head(10)
    nr = E[E.cb.str.startswith('Non rapproché')]
    neg = E[E.montant < 0]
    pts = []
    if (P.supp != 0).any():
        x = P[P.supp != 0]
        pts.append(f"{len(x)} facture(s)/NH présente(s) au {d0} absente(s) de l'export : " + ', '.join(f"{k} ({nb(v)})" for k, v in x.supp.head(6).items()))
    if len(nr):
        pts.append(f"{len(nr)} paiement(s) ({m(nr.montant.sum())}) non retrouvé(s) dans l'export des règlements")
    if len(neg):
        pts.append(f"{len(neg)} paiement(s) négatif(s) (chèque impayé / contre-passation) : " + ', '.join(f"{x.client} {nb(x.montant)}" for x in neg.head(3).itertuples()))
    if (P.p_ant > 0).any():
        pts.append(f"{int((P.p_ant > 0).sum())} pièce(s) soldée(s) par un paiement antérieur au {d0} ou une avance ({m(P.p_ant.sum())})")
    hz = R['hors']
    if len(hz[hz.motif == 'Facture annulée par avoir']):
        pts.append(f"paiements saisis sur des factures annulées par avoir ({nb(hz[hz.motif == 'Facture annulée par avoir'].montant.sum())}) - trop-perçu à réaffecter")
    pire = byp.taux.idxmin() if len(byp) else ''
    txt = [('Synthèse', f"Du {d0} au {dT}, KAP a encaissé {m(enc_t)} XOF ({nb(len(E))} paiements, {E.cc.nunique()} clients), soit {m(enc_t / max(jo, 1))} par jour ouvré ({jo} jours). "
                        f"Rapporté aux créances à recouvrer (dû {d0} {m(du0_t)} + nouvelle facturation {m(nv)}), le taux de recouvrement est de {p_(enc_t / (du0_t + nv) if du0_t + nv else np.nan)} ; "
                        f"sur le seul stock du {d0} il atteint {p_(P[P.ouverture].enc.sum() / du0_t if du0_t else np.nan)} ({m(P[P.ouverture].enc.sum())}). "
                        f"Le dû total passe de {m(du0_t)} à {m(fin_t)} ({m(fin_t - du0_t)}, {p_((fin_t - du0_t) / du0_t if du0_t else np.nan)}) ; le passage est équilibré au franc près."),
           ('Effet facturation fin de mois', f"{m(nv)} de factures / NH nouvelles ({int((P.nouv > 0).sum())}), dont {m(fin_mois)} datées d'une fin de mois, dont {m(nvx.fin.sum())} restent dues au {dT}. "
                                            f"Hors nouvelle facturation, le stock du {d0} est ramené de {m(du0_t)} à {m(stock_fin)} ({m(stock_fin - du0_t)}, {p_((stock_fin - du0_t) / du0_t if du0_t else np.nan)})."),
           ('Qualité de la baisse', f"{m(P.avoir.sum() + P.p_ant.sum() + P.supp.sum() + P.revision.sum())} de la baisse proviennent de mouvements sans encaissement : avoirs {m(P.avoir.sum())} "
                                   f"({int((P.avoir > 0).sum())} factures" + (', dont ' + ', '.join(f"{k} {m(v)}" for k, v in av.head(3).items()) if len(av) else '') + f"), paiements antérieurs au {d0} / avances {m(P.p_ant.sum())}, "
                                   f"factures/NH disparues de l'export {m(P.supp.sum())}, révisions de montant {m(P.revision.sum())}. Ces montants doivent être validés avant d'être présentés comme du recouvrement."),
           ('Rythme', (f"Semaine la plus forte : {wk.idxmax()} ({m(wk.max())}, {p_(wk.max() / enc_t if enc_t else np.nan)}), avec un pic le {jour.m.idxmax():%d/%m} ({m(jour.m.max())}, {int(jour.loc[jour.m.idxmax(), 'n'])} paiements). "
                       f"{p_(chq / enc_t if enc_t else np.nan)} des encaissements sont des chèques ({m(chq)}) : la trésorerie disponible dépend du délai de remise en banque - à rapprocher des relevés bancaires.") if len(wk) else 'Aucun encaissement.'),
           ('Ancienneté', 'Recouvrement par tranche au ' + d0 + ' : ' + ' · '.join(f"{t} : {p_(v)} (objectif {p_(prm.taux_tr[t])})" for t, v in tr_rate.items()) +
                          f". Le stock > 90 j au {d0} reste à {m(P[P.tr0 == '91+ j'].fin.sum())}, soit {p_(P[P.tr0 == '91+ j'].fin.sum() / fin_t if fin_t else np.nan)} du dû au {dT}. "
                          f"L'objectif indicatif est atteint à {p_(P[P.ouverture].enc.sum() / objt if objt else np.nan)}."),
           ('Responsables', ' · '.join(f"{q_} : taux {p_(x.taux)} ({m(x.enc)} ; {p_(x.ts)} sur le stock, {p_(x.att)} de l'objectif)" for q_, x in byp.sort_values('taux', ascending=False).iterrows()) + '.'),
           ('Concentration', f"Les 10 plus gros débiteurs représentent {m(deb.fin.sum())} ({p_(deb.fin.sum() / fin_t if fin_t else np.nan)} du dû), dont {m(deb.p90.sum())} de plus de 90 j ; "
                             + ', '.join(f"{c_} chez {q_}" for q_, c_ in deb.reset_index().pic.value_counts().items()) +
                             f". Les 10 clients ayant le plus de factures en retard cumulent {int(retard.n.sum())} factures > 45 j ({m(retard.m.sum())}). Voir l'onglet 'Top 10 clients' du rapport recouvrement {dT}."),
           ('Points à vérifier', ' '.join(f"({i + 1}) {t}." for i, t in enumerate(pts)) if pts else 'Aucun point particulier.'),
           ('Recommandations', f"Relancer la facturation récente encore due ({m(nvx.fin.sum())}) avant qu'elle ne vieillisse ; concentrer les relances sur le stock > 90 j"
                               + (f" et sur le portefeuille {pire}" if pire else '') + " ; fixer à chaque PIC un objectif hebdomadaire d'encaissement ; faire valider les avoirs par la direction ; "
                               "saisir les paiements le jour de leur réception ; rapprocher chaque semaine les encaissements avec les relevés bancaires et les caisses.")]
    for i, (a, b) in enumerate(txt):
        r = s8 + 1 + i
        put(ws0, r, 2, a, bold=True, fill=LAB, wrap=True)
        ws0.merge_cells(start_row=r, start_column=3, end_row=r, end_column=10)
        put(ws0, r, 3, b, wrap=True)
        ws0.row_dimensions[r].height = 45
    widths(ws0, {'B': 46, 'C': 15, 'D': 14, 'E': 14, 'F': 14, 'G': 20, 'H': 14, 'I': 8, 'J': 10})
    from rec_clone import appliquer as cloner
    cloner(wb, 'Flux.xlsx')
    from rec_miseenpage import appliquer
    appliquer(wb, 'Flux.xlsx')
    wb.calculation.fullCalcOnLoad = True
    wb.save(path)


def p_(x):
    return p(x)
