# -*- coding: utf-8 -*-
"""KPI recouvrement : objectif fixé sur le stock d'ouverture vs réalisé à date (classement RANK)."""
import pandas as pd, numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter as L
from rec_styles import *
from rec_styles import p as pct_txt
from rec_moteur import CATS, PICS, NA, fmt_d

K0, K1, K2, K3, K4 = ('0. Synthèse KPI', '1. Par client', '2. Détail par facture', '3. Avoirs', '4. Moratoires')


def ecrire(path, R, prm, nom_ouverture, relances=None):
    P = R['P']
    deb, T = R['debut'], R['T']
    DD, TD = fmt_d(deb), fmt_d(T)
    d0, dT = deb.strftime('%d/%m'), T.strftime('%d/%m')
    O = P[P.ouverture].copy()
    O['taux'] = O.cat0.map(prm.taux_cat).fillna(0)
    O['autres'] = O.p_ant + O.revision + O.supp + O.arrondi
    O['mvt'] = O.mvt.replace({'Sans mouvement': 'Sans encaissement'})
    rel = relances or {}
    pics = PICS + [NA]
    wb = Workbook()
    ws0 = wb.active
    ws0.title = K0
    ws1, ws2, ws3 = [wb.create_sheet(n) for n in (K1, K2, K3)]
    # moratoires signés : objectif = échéances du mois (onglet 4), réparti au prorata du dû sur les factures du client
    mora = R.get('mora') or {}
    codes_o = set(O.cc.astype(str).str.upper())
    mora = {c: v for c, v in mora.items() if c in codes_o}
    ws4 = wb.create_sheet(K4) if mora else None
    lig4 = {c: 6 + i for i, c in enumerate(sorted(mora, key=lambda c: -mora[c]['montant']))}

    # ================= 2. Détail par facture
    O['_p'] = O.pic0.map(lambda p: pics.index(p) if p in pics else 9)
    O = O.sort_values(['_p', 'cc', 'date'])
    title(ws2, f"DÉTAIL PAR FACTURE / NH - STOCK DU {DD} (base de l'objectif)", f"Une ligne par facture / NH due au {d0} (hors KAP CONSEIL) · Objectif = dû × taux de la catégorie client au {d0} · Avoir : non compté comme recouvrement, réduit l'objectif · Recouvré = paiements datés du {d0} au {dT}")
    h = ['N° facture / NH', 'N° actuel (si NH convertie)', 'Code client', 'Client', f'PIC au {d0} (objectif)', 'PIC actuel', f'Catégorie client {d0}',
         'Taux objectif', f'Dû au {d0}', 'Objectif initial', 'Avoir (non compté)', 'Objectif ajusté', f'Recouvré {d0}-{dT}', 'Autres ajustements (info)',
         f'Dû au {dT}', 'Mouvement', 'Dernier encaissement']
    header(ws2, 5, 2, h, 48)
    for i, (k, x) in enumerate(O.iterrows()):
        r = 6 + i
        tx = f"='{K4}'!$M${lig4[str(x.cc).upper()]}" if str(x.cc).upper() in lig4 else x.taux
        row_vals(ws2, r, 2, [k, x.n_actuel, x.cc, x.client, x.pic0, x.pic, x.cat0, tx, x.du0, f'=J{r}*I{r}', x.avoir, f'=(J{r}-L{r})*I{r}', x.enc,
                             x.autres, x.fin, x.mvt, x.dernier],
                 [None] * 7 + ['0%', 'num', 'num', 'num', 'num', 'num', 'num', 'num', None, 'date'])
    a2, b2 = 6, 5 + max(len(O), 1)
    r2 = lambda c: rng(K2, c, a2, b2)
    widths(ws2, {'B': 17, 'C': 17, 'D': 9, 'E': 34, 'F': 13, 'G': 12, 'H': 13, 'I': 9, 'J': 13, 'K': 13, 'L': 12, 'M': 13, 'N': 13, 'O': 12, 'P': 13, 'Q': 24, 'R': 12, 'S': 30})
    ws2.freeze_panes = 'D6'
    ws2.auto_filter.ref = f'B5:R{b2}'
    total_ref(ws2, b2 + 1, 6, b2, ['J', 'K', 'L', 'M', 'N', 'O', 'P'], fin=18)

    # ================= 1. Par client
    g = O.groupby('cc').agg(client=('client', 'first'), pic0=('pic0', 'first'), pic=('pic', 'first'), cat0=('cat0', 'first'), du0=('du0', 'sum'), _p=('_p', 'first'))
    g = g.sort_values(['_p', 'du0'], ascending=[True, False])
    title(ws1, f'KPI PAR CLIENT - OBJECTIF {d0} vs RECOUVRÉ AU {dT}', f"Formules SUMIFS sur l'onglet 2 · regroupé par PIC au {d0} (porteur de l'objectif), trié par dû au {d0} décroissant")
    header(ws1, 5, 2, ['Code client', 'Client', f'PIC au {d0}', 'PIC actuel', f'Catégorie {d0}', f'Dû au {d0}', 'Objectif initial', 'Avoir (non compté)',
                       'Objectif ajusté', 'Recouvré', 'Taux KPI (Recouvré / Objectif ajusté)', 'Autres ajustements (info)', f'Dû au {dT}'], 48)
    for i, (cc, x) in enumerate(g.iterrows()):
        r = 6 + i
        s = lambda c: f'=SUMIFS({r2(c)},{r2("D")},$B{r})'
        row_vals(ws1, r, 2, [cc, x.client, x.pic0, x.pic, x.cat0, s('J'), s('K'), s('L'), s('M'), s('N'), f'=IF(J{r}=0,"",K{r}/J{r})', s('O'), s('P')],
                 [None] * 5 + ['num'] * 5 + ['pct', 'num', 'num'])
    widths(ws1, {'B': 10, 'C': 36, 'D': 11, 'E': 11, 'F': 13, **{L(j): 13 for j in range(7, 15)}, 'O': 30})
    ws1.freeze_panes = 'D6'
    ws1.auto_filter.ref = f'B5:N{5 + max(len(g), 1)}'
    t1_ = 6 + len(g)
    total_ref(ws1, t1_, 6, t1_ - 1, ['G', 'H', 'I', 'J', 'K', 'M', 'N'], {'L': f'=IF(J{t1_}=0,"",K{t1_}/J{t1_})'}, fin=14, pct=('L',))

    # ================= 3. Avoirs
    av = O[O.avoir > 0]
    title(ws3, f'AVOIRS SUR LE STOCK DU {d0} - colonne séparée, non comptés dans le recouvrement', "L'avoir annule la créance : il réduit l'obligation de recouvrement (objectif ajusté = (dû − avoir) × taux) mais n'est pas un encaissement")
    header(ws3, 5, 2, ['N° facture / NH', 'Code client', 'Client', f'PIC au {d0}', f'Catégorie {d0}', f'Dû au {d0}', 'Montant avoir', 'Taux objectif',
                       "Réduction de l'objectif", f'Dû au {dT}'])
    for i, (k, x) in enumerate(av.iterrows()):
        r = 6 + i
        row_vals(ws3, r, 2, [k, x.cc, x.client, x.pic0, x.cat0, x.du0, x.avoir, x.taux, f'=H{r}*I{r}', x.fin], [None] * 5 + ['num', 'num', '0%', 'num', 'num'])
    t3 = 6 + len(av)
    total_ref(ws3, t3, 6, t3 - 1, ['G', 'H', 'J', 'K'], fin=11)
    ws3.auto_filter.ref = f'B5:K{t3 - 1}'

    # ================= 4. Moratoires (objectif = échéances du mois)
    if ws4 is not None:
        title(ws4, f'MORATOIRES SIGNÉS - OBJECTIF = ÉCHÉANCES DU MOIS (règle de la direction)',
              f"Pour un client en moratoire signé, l'objectif est le montant des échéances tombant entre le {d0} et la fin du mois, sans dépasser son dû net · "
              "le taux appliqué est reporté dans l'onglet 2 sur chacune de ses factures · source : fichier Excel des moratoires (plans signés)")
        header(ws4, 5, 2, ['Code client', 'Client', f'PIC au {d0}', f'Catégorie {d0}', f'Dû au {d0}', 'Avoirs (non comptés)', 'Taux catégorie',
                           'Objectif standard (dû net × taux)', 'Échéances du mois (plan signé)', 'Dates des échéances', 'Objectif retenu', 'Taux appliqué',
                           f'Recouvré {d0}-{dT}', 'Taux KPI'], 48)
        for c, r in lig4.items():
            g = O[O.cc.astype(str).str.upper() == c]
            x0 = g.iloc[0]
            s4 = lambda col: f'=SUMIFS({r2(col)},{r2("D")},$B{r})'
            row_vals(ws4, r, 2, [x0.cc, x0.client, x0.pic0, x0.cat0, s4('J'), s4('L'), float(prm.taux_cat.get(x0.cat0, 0)), f'=(F{r}-G{r})*H{r}',
                                 float(mora[c]['montant']), ', '.join(d.strftime('%d/%m') for d, _ in mora[c]['echeances']) or 'aucune ce mois-ci',
                                 f'=MIN(J{r},F{r}-G{r})', f'=IF(F{r}-G{r}<=0,0,L{r}/(F{r}-G{r}))', s4('N'), f'=IF(L{r}=0,"",N{r}/L{r})'],
                     [None, None, None, None, 'num', 'num', '0%', 'num', 'num', None, 'num', '0%', 'num', 'pct'])
        t4 = 6 + len(lig4)
        total_ref(ws4, t4, 6, t4 - 1, ['F', 'G', 'I', 'J', 'L', 'N'], {'O': f'=IF(L{t4}=0,"",N{t4}/L{t4})'}, fin=15, pct=('O',))
        note(ws4, t4 + 2, "Objectif retenu = MIN(échéances du mois ; dû net). Un client sans échéance ce mois-ci a un objectif nul. Un plan seulement proposé ou validé (non signé) garde la règle standard.")
        widths(ws4, {'B': 10, 'C': 32, 'D': 11, 'E': 13, 'F': 13, 'G': 12, 'H': 10, 'I': 15, 'J': 15, 'K': 16, 'L': 14, 'M': 10, 'N': 13, 'O': 10})
        ws4.freeze_panes = 'D6'
    widths(ws3, {'B': 17, 'C': 10, 'D': 34, 'E': 12, 'F': 13, 'G': 13, 'H': 13, 'I': 9, 'J': 13, 'K': 13})

    # ================= 0. Synthèse KPI
    title(ws0, f'KPI RECOUVREMENT - OBJECTIF FIXÉ AU {DD} vs RÉALISÉ AU {TD}',
          f"KAP Expertise (hors KAP CONSEIL) · objectif = dû au {d0} × taux de la catégorie client{' (moratoires signés : échéances du mois, onglet 4)' if mora else ''} (" +
          ' · '.join(f"{c[0]} {int(prm.taux_cat[c] * 100)} %" for c in CATS) + f") · recouvré = paiements datés du {d0} au {dT} sur ce stock · montants en XOF")
    section(ws0, 5, f"1. ATTEINTE DES KPI PAR RESPONSABLE (PIC porteur de l'objectif au {d0})")
    header(ws0, 6, 1, ['Classement', 'Responsable (PIC)', f'Nb clients au {d0}', f'Dû au {d0}', f'Objectif initial ({d0})', 'Avoirs (non comptés)',
                       'Objectif ajusté (net des avoirs)', f'Recouvré {d0} → {dT}', 'Taux KPI', 'RATIO de recouvrement (recouvré PIC / total recouvré)',
                       'Écart vs objectif ajusté', 'Taux de recouvrement du dû net', 'Autres ajustements (info)', f'Dû restant au {dT} (stock {d0})',
                       'RANK (Taux KPI × Ratio)', 'Classement'], 52)
    S2 = lambda c, r, key='F': f'SUMIFS({r2(c)},{r2(key)},$B{r})'
    for i, p in enumerate(pics):
        r = 7 + i
        row_vals(ws0, r, 1, [f'=P{r}', p, int(O[O.pic0 == p].cc.nunique()), '=' + S2('J', r), '=' + S2('K', r), '=' + S2('L', r), '=' + S2('M', r), '=' + S2('N', r),
                             f'=IF(G{r}=0,"",H{r}/G{r})', f'=IF($H$12=0,"",H{r}/$H$12)', f'=H{r}-G{r}', f'=IF(D{r}-F{r}=0,"",H{r}/(D{r}-F{r}))', '=' + S2('O', r),
                             '=' + S2('P', r), f'=IF(OR(I{r}="",J{r}=""),"",I{r}*J{r})',
                             f'=IF(OR(B{r}="{NA}",O{r}=""),"",COUNTIFS($O$7:$O$10,">"&O{r})+1)'],
                 [None, None, 'int', 'num', 'num', 'num', 'num', 'num', 'pct', 'pct', 'num', 'pct', 'num', 'num', 'pct', None], bold=False)
        for j in (1, 2, 9, 10, 15, 16):
            ws0.cell(r, j).font = Font(name=F, size=10, bold=True)
        ws0.cell(r, 1).alignment = ws0.cell(r, 16).alignment = __import__('openpyxl').styles.Alignment(horizontal='center')
    row_vals(ws0, 12, 2, ['TOTAL', '=SUM(C7:C11)', '=SUM(D7:D11)', '=SUM(E7:E11)', '=SUM(F7:F11)', '=SUM(G7:G11)', '=SUM(H7:H11)', '=IF(G12=0,"",H12/G12)',
                          '=SUM(J7:J11)', '=SUM(K7:K11)', '=IF(D12-F12=0,"",H12/(D12-F12))', '=SUM(M7:M11)', '=SUM(N7:N11)'],
             [None, 'int', 'num', 'num', 'num', 'num', 'num', 'pct', 'pct', 'num', 'pct', 'num', 'num'], bold=True, fill=TOT)
    rank_colors(ws0, 'A7:B10', '$P7')
    rank_colors(ws0, 'O7:P10', '$P7')
    note(ws0, 13, 'Taux KPI = Recouvré / Objectif ajusté · Avoirs : colonne séparée, non comptés dans le recouvré ; ils réduisent l\'obligation (objectif ajusté = (dû − avoir) × taux).')
    note(ws0, 14, f"Autres ajustements (info) = paiements antérieurs au {d0} saisis tard, révisions de montant, factures/NH supprimées de l'export, arrondis : ni recouvrement, ni réduction de l'objectif.")
    note(ws0, 15, 'RATIO de recouvrement = recouvré du PIC / total recouvré · RANK = Taux KPI × Ratio · Classement : 1 = vert · 2 = bleu ciel · 3 = orange · 4 = rouge.')
    section(ws0, 16, f'2. DÉTAIL PAR CATÉGORIE DE RISQUE (PIC au {d0})')
    header(ws0, 17, 2, ['Responsable (PIC)'] + [f'{c[0]} - objectif ajusté' for c in CATS] + [f'{c[0]} - recouvré' for c in CATS] + [f'Taux {c[0]}' for c in CATS], 36)
    for i, p in enumerate(pics):
        r = 18 + i
        v = [p] + [f'=SUMIFS({r2("M")},{r2("F")},$B{r},{r2("H")},"{c}")' for c in CATS] + [f'=SUMIFS({r2("N")},{r2("F")},$B{r},{r2("H")},"{c}")' for c in CATS]
        v += [f'=IF({L(3 + k)}{r}=0,"",{L(7 + k)}{r}/{L(3 + k)}{r})' for k in range(4)]
        row_vals(ws0, r, 2, v, [None] + ['num'] * 8 + ['pct'] * 4)
    row_vals(ws0, 23, 2, ['TOTAL'] + [f'=SUM({L(j)}18:{L(j)}22)' for j in range(3, 11)] + [f'=IF({L(3 + k)}23=0,"",{L(7 + k)}23/{L(3 + k)}23)' for k in range(4)],
             [None] + ['num'] * 8 + ['pct'] * 4, bold=True, fill=TOT)
    section(ws0, 26, f'3. VUE APRÈS TRANSFERTS DE PORTEFEUILLE (PIC actuel - Répartition au {dT})')
    header(ws0, 27, 2, ['Responsable (PIC)', f'Dû au {d0}', 'Objectif ajusté', 'Avoirs (non comptés)', 'Recouvré', 'Taux KPI', 'RATIO de recouvrement',
                        'RANK (Taux KPI × Ratio)', 'Classement'], 36)
    for i, p in enumerate(pics):
        r = 28 + i
        row_vals(ws0, r, 2, [p, '=' + S2('J', r, 'G'), '=' + S2('M', r, 'G'), '=' + S2('L', r, 'G'), '=' + S2('N', r, 'G'), f'=IF(D{r}=0,"",F{r}/D{r})',
                             f'=IF($F$33=0,"",F{r}/$F$33)', f'=IF(OR(G{r}="",H{r}=""),"",G{r}*H{r})', f'=IF(OR(B{r}="{NA}",I{r}=""),"",COUNTIFS($I$28:$I$31,">"&I{r})+1)'],
                 [None, 'num', 'num', 'num', 'num', 'pct', 'pct', 'pct', None])
    row_vals(ws0, 33, 2, ['TOTAL', '=SUM(C28:C32)', '=SUM(D28:D32)', '=SUM(E28:E32)', '=SUM(F28:F32)', '=IF(D33=0,"",F33/D33)', '=IF($F$33=0,"",F33/$F$33)', '', ''],
             [None, 'num', 'num', 'num', 'num', 'pct', 'pct', None, None], bold=True, fill=TOT)
    rank_colors(ws0, 'B28:B31', '$J28')
    rank_colors(ws0, 'I28:J31', '$J28')
    tr = O[O.pic0 != O.pic].groupby('cc').agg(client=('client', 'first'), pic0=('pic0', 'first'), pic=('pic', 'first'))
    section(ws0, 35, f"4. CLIENTS TRANSFÉRÉS DEPUIS LE {d0} ({len(tr)}) - l'objectif reste chez le PIC du {d0} dans le tableau 1")
    header(ws0, 36, 2, ['Code client', 'Client', f'PIC au {d0}', 'PIC actuel', f'Dû au {d0}', 'Objectif ajusté', 'Recouvré'], 30)
    for i, (cc, x) in enumerate(tr.iterrows()):
        r = 37 + i
        row_vals(ws0, r, 2, [cc, x.client, x.pic0, x.pic, '=' + S2('J', r, 'D'), '=' + S2('M', r, 'D'), '=' + S2('N', r, 'D')], [None] * 4 + ['num'] * 3)
    r5 = 37 + max(len(tr), 1) + 1
    section(ws0, r5, "5. POUR INFORMATION - hors périmètre de l'objectif")
    hors = R['hors']
    info = [(f'Encaissements sur factures émises après le {d0} (hors objectif)', float(P[~P.ouverture].enc.sum())),
            ('Paiements saisis sur des factures annulées par avoir (exclus)', float(hors[hors.motif == 'Facture annulée par avoir'].montant.sum()))]
    for i, (a, b) in enumerate(info):
        put(ws0, r5 + 1 + i, 2, a, fill=LAB)
        for j in (3, 4, 5):
            put(ws0, r5 + 1 + i, j, None, fill=LAB)
        put(ws0, r5 + 1 + i, 6, b, 'num')
    r6 = r5 + 4
    section(ws0, r6, '6. ANALYSE')
    O['t_app'] = O['taux_obj'] if 'taux_obj' in O else O['taux']   # taux appliqué (moratoires signés compris), comme dans les tableaux
    by = O.groupby('pic0').agg(du0=('du0', 'sum'), avoir=('avoir', 'sum'), enc=('enc', 'sum'))
    by['obj'] = O.groupby('pic0')['obj'].sum() if 'obj' in O else O.assign(o=(O.du0 - O.avoir) * O.t_app).groupby('pic0').o.sum()
    by = by.loc[[p for p in PICS if p in by.index]]
    by['tx'] = by.enc / by.obj
    by['ratio'] = by.enc / O.enc.sum() if O.enc.sum() else np.nan
    by['rank'] = by.tx * by.ratio
    by = by.sort_values('rank', ascending=False)
    obj_t = float(((O.du0 - O.avoir) * O.t_app).sum())
    enc_t = float(O.enc.sum())
    avp = O.groupby('pic0').avoir.sum().sort_values(ascending=False)
    avp = avp[avp > 0]
    avc = O[O.pic0 == avp.index[0]].groupby('client').avoir.sum().sort_values(ascending=False) if len(avp) else pd.Series(dtype=float)
    avc = avc[avc > 0]
    obj_i = (O.du0 * O.t_app).groupby(O.pic0).sum()
    cat = O.assign(o=(O.du0 - O.avoir) * O.t_app).groupby('cat0').agg(o=('o', 'sum'), e=('enc', 'sum'))
    txt = [('Résultat global', f"L'objectif fixé au {d0} est de {m(float((O.du0 * O.t_app).sum()))} (dû {m(float(O.du0.sum()))} hors KAP CONSEIL × taux par catégorie, moratoires signés : échéances du mois). "
                              f"Après déduction des avoirs ({m(float(O.avoir.sum()))}), l'objectif ajusté est de {m(obj_t)}. Le recouvré sur ce stock du {d0} au {dT} est de "
                              f"{m(enc_t)}, soit {pct_txt(enc_t / obj_t if obj_t else np.nan)} de l'objectif (écart {m(enc_t - obj_t)})."),
           ('Par responsable', ' · '.join(f"{k} {pct_txt(x.tx)} ({m(x.enc)} pour {m(x.obj)})" for k, x in by.sort_values('tx', ascending=False).iterrows()) + '.'),
           ('Classement (RANK)', 'RANK = Taux KPI × part du total recouvré : ' + ' · '.join(f"{i + 1}. {k} {pct_txt(x['rank'])}" for i, (k, x) in enumerate(by.iterrows())) + '.'),
           ('Avoirs', "Les avoirs sont présentés dans une colonne séparée et ne sont pas comptés comme recouvrement. " + (
                f"Ils concernent surtout {avp.index[0]} ({m(avp.iloc[0])}" + (f" dont {avc.index[0]} {m(avc.iloc[0])}" if len(avc) else '') + f"), ce qui réduit son objectif de {m(obj_i.get(avp.index[0], 0))} à {m(by.obj.get(avp.index[0], 0))}. "
                f"Sans cet ajustement, son taux serait de {pct_txt(by.enc.get(avp.index[0], 0) / obj_i.get(avp.index[0], np.nan) if obj_i.get(avp.index[0], 0) else np.nan)}." if len(avp) else "Aucun avoir sur le stock de la période.")),
           ('Par catégorie', ' · '.join(f"{c} : {pct_txt(cat.e.get(c, 0) / cat.o.get(c, np.nan) if cat.o.get(c, 0) else np.nan)} de l'objectif" for c in CATS) + '.'),
           ('Transferts de portefeuille', f"{len(tr)} client(s) ont changé de PIC depuis le {d0} ; dans le tableau 1, l'objectif reste chez le PIC du {d0} (tableau 3 = vue après transferts).")]
    for i, (a, b) in enumerate(txt):
        r = r6 + 1 + i
        put(ws0, r, 2, a, bold=True, fill=LAB, wrap=True)
        ws0.merge_cells(start_row=r, start_column=3, end_row=r, end_column=16)
        put(ws0, r, 3, b, wrap=True)
        ws0.row_dimensions[r].height = 40
    widths(ws0, {'A': 10, 'B': 26, 'C': 14, 'D': 15, 'E': 14, 'F': 14, 'G': 15, 'H': 14, 'I': 11, 'J': 14, 'K': 14, 'L': 13, 'M': 13, 'N': 15, 'O': 13, 'P': 11})
    from rec_clone import appliquer as cloner
    cloner(wb, 'KPI.xlsx')
    from rec_miseenpage import appliquer
    appliquer(wb, 'KPI.xlsx')
    wb.calculation.fullCalcOnLoad = True
    wb.save(path)
