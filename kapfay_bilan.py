# -*- coding: utf-8 -*-
"""KapFay — bilan annuel du recouvrement (Excel détaillé + présentation pour la direction).

Page /bilan, bouton sur la page Rapports & KPI. Le calcul tourne en arrière-plan (1 à 2 minutes) : KapFay reste utilisable.
  1. preparer()      : reconstitue l'année mois par mois à partir des extracts Guindy du dossier donnees (les plus récents),
                       du fichier de suivi des relances, des moratoires et des statuts de la présentation direction ;
  2. ecrire_excel()  : classeur au style des rapports de Hai, formules reliées aux onglets de données D1 à D13 ;
  3. recalculer()    : fait calculer les formules par Excel (en arrière-plan) pour que la présentation reprenne
                       exactement les chiffres du classeur ;
  4. deck()          : présentation PowerPoint (même charte que la présentation direction).
Les cases jaunes de l'Excel (prime, objectifs) se modifient dans Excel : « Refaire la présentation depuis l'Excel »
reprend alors les nouveaux chiffres. Rien ne sort du PC.
"""
import datetime as dt
import glob
import json
import logging
import os
import pickle
import re
import shutil
import subprocess
import sys
import tempfile
import threading

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment
from openpyxl.chart import BarChart, LineChart, Reference
from flask import redirect, request, send_file, url_for

import rec_moteur as M
from rec_styles import *  # noqa: F401,F403  (style des rapports de Hai)
from kapfay_presentation import m, pc, _pptx

from kapfay_chemins import ICI, CODE  # ICI = dossier de travail (données), CODE = fichiers de l'application
REC = os.path.join(ICI, 'recouvrement')
SORTIES = os.path.join(REC, 'sorties', 'Bilan annuel')
DONNEES_BILAN = os.path.join(REC, 'bilan_annuel.pkl')


def plus_recent(prefixe):
    f = [x for x in glob.glob(os.path.join(ICI, 'donnees', prefixe + '*.xls*')) if not os.path.basename(x).startswith('~$')]
    if not f:
        raise RuntimeError(f"Extract « {prefixe} » introuvable dans le dossier donnees")
    return max(f, key=os.path.getmtime)


def fichier_suivi():
    try:
        with open(os.path.join(ICI, 'config.json'), encoding='utf-8') as h:
            f = json.load(h).get('fichier_suivi')
        if f and os.path.isfile(f):
            return f
    except Exception:
        pass
    return os.path.join(ICI, 'donnees', 'Suivi_Letter_Relance.xlsx')


# ----------------------------------------------------------------------------------------------- 1. reconstitution
def evenements(D, pay, adv, T):
    """Pièces retenues (hors annulées, hors KAP CONSEIL) + événements de règlement datés.
    Une NH réglée devient une facture définitive (colonne nh_liee) : son paiement, saisi sur le n° de la NH, est rattaché à la facture."""
    V = D[~D.annulee.astype(bool) & ~D.conseil.astype(bool)].copy()
    V['net'] = V.ttc - V.reduc
    V = V[V.net > 0.5]
    nh2f = V[(V.source == 'Facture') & V.nh_liee.notna()].set_index('nh_liee').code
    nh2f = nh2f[~nh2f.index.isin(V.code)]
    p = pay[['piece', 'd', 'montant']].copy()
    p['piece'] = p.piece.map(nh2f).fillna(p.piece)
    p = p[p.piece.isin(V.code)]
    p['nature'] = 'Règlement'
    known = p.groupby('piece').montant.sum()
    V['paye_connu'] = V.code.map(known).fillna(0)
    V['miss'] = V.net - V.restant.clip(lower=0) - V.paye_connu
    a = adv.sort_values('d')
    ev2 = []
    for r in V[V.miss > 0.5].itertuples():
        x = a[(a.cc == r.cc) & (a.d >= r.date)]
        d = x.d.iloc[0] if len(x) else r.date
        ev2.append((r.code, min(d, T), r.miss, 'Imputation avance / ajustement'))
    e2 = pd.DataFrame(ev2, columns=['piece', 'd', 'montant', 'nature'])
    E = pd.concat([p, e2], ignore_index=True)
    return V, E[E.d <= T]


def stock(V, E, t):
    v = V[V.date < t]
    paid = E[(E.d < t) & E.piece.isin(v.code)].groupby('piece').montant.sum()
    out = v.assign(stock=(v.net - v.code.map(paid).fillna(0)).values)
    return out[out.stock > 0.5]


def mensuel(V, E, prm, T, debut=None):
    debut = debut or f'{T.year}-01-01'
    det = []
    for t0 in pd.date_range(debut, T, freq='MS'):
        t1 = min(t0 + pd.offsets.MonthBegin(1), T + pd.Timedelta(days=1))
        s = stock(V, E, t0).copy()
        s['age'] = (t0 - s.date).dt.days
        s['cat'] = s.cc.map(s.groupby('cc').age.max().map(M.categorie))
        s['taux'] = s.cat.map(prm.taux_cat)
        e = E[(E.d >= t0) & (E.d < t1) & E.piece.isin(s.code)].groupby('piece').montant.sum()
        s['rec'] = np.minimum(s.code.map(e).fillna(0).values, s.stock.values)
        s['mois'] = t0
        det.append(s[['mois', 'code', 'source', 'entite', 'cc', 'client', 'date', 'age', 'cat', 'taux', 'stock', 'rec']])
    return pd.concat(det, ignore_index=True)


def preparer(log=print):
    """Toutes les données du bilan (dict de DataFrames), à la date des extracts."""
    import kapfay_encaissements as KE
    import kapfay_credits as K
    import kapfay_dossiers as KD
    calc = sys.modules[__name__]

    DON = os.path.join(ICI, 'donnees')
    prm = M.Params(os.path.join(REC, 'parametres_recouvrement.xlsx'))
    log('Lecture des extracts Guindy…')
    import moteur
    fd = {k: v for k, v in moteur.fichiers_donnees().items() if isinstance(v, str)}   # mêmes extracts que les rapports
    if 'reglements' not in fd:
        raise RuntimeError("Extract des règlements introuvable dans le dossier donnees")
    with M.VERROU_EXTRACTS:
        ex = M.charger_extracts([fd[k] for k in ('factures', 'nh', 'nh_soldes', 'lignes', 'reglements', 'paiements') if k in fd], lambda *a: None)
    f_reg = fd['reglements']
    T = ex['factures_date']
    T_extract = T
    if T.month == 1 and T.day <= 15:        # extracts des premiers jours de janvier : bilan de l'année écoulée, arrêté au 31/12
        T = pd.Timestamp(T.year - 1, 12, 31)
    pay = M.paiements(ex)
    adv = M.avances(ex)
    D = M.documents(ex, prm, pay)
    lc = K.lire()
    if lc is None:
        lc = pd.DataFrame(columns=['lc', 'date', 'montant', 'cc', 'client'])
    log('Reconstitution des 12 mois…')
    x = lc[~lc.lc.isin(set(adv.piece)) & ~lc.lc.str.startswith('LC-AVR') & (lc.montant > 0)]
    adv = pd.concat([adv, pd.DataFrame({'piece': x.lc, 'd': x.date, 'montant': x.montant, 'cc': x.cc})], ignore_index=True)
    adv['cc'] = adv.cc.astype(str).str.strip()
    V, E = calc.evenements(D, pay, adv, T)
    det = calc.mensuel(V, E, prm, T)
    S = M.situation(ex, prm, pay, T)
    o = S['pieces'].copy(); o['code'] = o.index
    types = S['types_all'].types if 'types_all' in S else pd.Series(dtype=str)

    # --- encaissements d'honoraires (factures, NH, avances) 2025-2026
    df = KE.charger(f_reg)
    x = lc[(lc.montant > 0) & ~lc.lc.isin(set(df.piece)) & ~lc.lc.str.startswith('LC-AVR') & lc.date.notna()]
    df = pd.concat([df, pd.DataFrame({'d': x.date.values, 'piece': x.lc.values, 'cc': x.cc.str.upper().values, 'client': x.client.values,
                                      'montant': x.montant.astype(float).values, 'kc': False, 'adv': True})], ignore_index=True)
    ent = D.set_index('code').entite
    df['entite'] = np.where(df.kc, 'KAP CONSEIL', df.piece.map(ent).fillna(''))
    df.loc[df.adv & (df.entite == ''), 'entite'] = 'Avances / acomptes'
    df.loc[(df.entite == '') & df.piece.str.contains('-KA-'), 'entite'] = 'KAP AUDIT'
    df.loc[df.entite == '', 'entite'] = 'KAP EXPERTISE'
    df['nature'] = np.where(df.adv, 'Avance / acompte', np.where(df.piece.str.startswith('NH'), "Note d'honoraires", 'Facture'))
    df['pic'] = df.cc.map(prm.pic).fillna('NON AFFECTÉ')
    enc = df[df.d <= T]

    det['tranche'] = det.age.map(M.tranche)
    det['pic'] = det.cc.map(prm.pic).fillna('NON AFFECTÉ')
    s0 = calc.stock(V, E, pd.Timestamp(f'{T.year}-01-01'))
    e26 = E[(E.d >= f'{T.year}-01-01') & (E.d <= T) & E.piece.isin(s0.code)].groupby('piece').montant.sum()
    s0['recupere'] = np.minimum(s0.code.map(e26).fillna(0).values, s0.stock.values)
    s0['age'] = (pd.Timestamp(f'{T.year}-01-01') - s0.date).dt.days
    s0['tranche'] = s0.age.map(M.tranche)
    s0['pic'] = s0.cc.map(prm.pic).fillna('NON AFFECTÉ')
    F26 = V[(V.date >= f'{T.year}-01-01') & (V.date <= T)].copy()
    F26['type'] = F26.code.map(types).fillna('').str.split(' + ', regex=False).str[0].replace({'': 'Autre', 'CAC': 'Audit / CAC', 'Audit': 'Audit / CAC'})
    last = E.groupby('piece').d.max()
    F26['paye'] = (F26.net - F26.restant.clip(lower=0)).clip(lower=0)
    F26['solde_le'] = np.where(F26.restant <= 0.5, F26.code.map(last), pd.NaT)
    F26['delai'] = (pd.to_datetime(F26.solde_le) - F26.date).dt.days.clip(lower=0)
    F26['pic'] = F26.cc.map(prm.pic).fillna('NON AFFECTÉ')
    sv = pd.read_excel(fd.get('suivi') or fichier_suivi(), sheet_name='Feuil1', header=1)
    sv = sv.rename(columns=lambda c: str(c).strip()); sv = sv[sv['CODE CLIENT'].notna()]
    mor = []
    for cc, dd in KD.tous().items():
        for p in dd.get('plans', []):
            if p.get('statut') == 'actif':
                ech = p.get('echeances') or []
                mor.append(dict(cc=cc, client=dd.get('nom'), du=float((p.get('params') or {}).get('du') or 0), nb=len(ech), fin=ech[-1]['date'] if ech else ''))
    mor = pd.DataFrame(mor, columns=['cc', 'client', 'du', 'nb', 'fin'])
    import kapfay_presentation as KP
    pres = KP.charger_saisie()
    fin = calc.stock(V, E, T + pd.Timedelta(days=1)).copy()
    fin['age'] = (T - fin.date).dt.days
    fin['cat'] = fin.cc.map(fin.groupby('cc').age.max().map(M.categorie)); fin['taux'] = fin.cat.map(prm.taux_cat); fin['rec'] = 0.0
    fin['mois'] = T + pd.Timedelta(days=1); fin['tranche'] = fin.age.map(M.tranche); fin['pic'] = fin.cc.map(prm.pic).fillna('NON AFFECTÉ')
    FACT = V[(V.date >= f'{T.year - 1}-01-01') & (V.date <= T)][['code', 'cc', 'client', 'entite', 'source', 'date', 'net']].copy()

    # --- extract des règlements brut (année en cours) : toutes natures
    rg = M.lire(f_reg, dtype=str, header=None)
    h = next(i for i in range(25) if any(str(v).strip().lower() == 'code client' for v in rg.iloc[i].values))
    rg.columns = [str(c).strip() for c in rg.iloc[h].values]; rg = rg.iloc[h + 1:].copy()
    rg['mt'] = KE._num(rg['Montant']); rg['dt'] = pd.to_datetime(rg['Date'], dayfirst=True, errors='coerce')
    rg['piece'] = rg['Numéro de pièce'].astype(str).str.strip(); rg['p'] = rg.piece.str.extract(r'^([A-Z]+)')[0].fillna('?')
    rg['kc'] = rg.piece.str.contains('-KC-') | rg['Société de facturation'].astype(str).str.upper().str.contains('CONSEIL')
    rg = rg[rg.dt.dt.year == T.year]
    hon = rg[rg.p.isin(['FACT', 'NH', 'LC', 'REG']) & ~rg.kc]
    hon = hon.copy()
    hon['mode'] = hon['Type de Paiement'].fillna('Non précisé').astype(str).str.strip().str.upper().replace({'ESPECE': 'ESPECES', 'ESPÈCES': 'ESPECES', 'CHEQUE': 'CHÈQUE'})
    modes = hon[hon.mt > 0].groupby('mode').agg(n=('mt', 'size'), m=('mt', 'sum')).sort_values('m', ascending=False)

    # --- honoraires ventilés par nature de prestation (au prorata des lignes de la pièce)
    L = M.lignes_prestations(ex)
    L['type'] = L.libelle.map(lambda v: prm.type_service(v)[0]).replace({'CAC': 'Audit / CAC', 'Audit': 'Audit / CAC'})
    Lw = L.groupby(['code', 'type']).ttc.sum().reset_index()
    Lw = Lw[Lw.ttc > 0]
    Lw['part'] = Lw.ttc / Lw.groupby('code').ttc.transform('sum')
    codes = set(Lw.code)
    nh2f = D[(D.source == 'Facture') & D.nh_liee.notna()].set_index('nh_liee').code
    hp = rg[rg.p.isin(['FACT', 'NH'])].copy()
    hp['k'] = hp.piece.map(lambda p: p if p in codes else (nh2f.get(p) if nh2f.get(p) in codes else None))
    m = hp.merge(Lw[['code', 'type', 'part']], left_on='k', right_on='code', how='left')
    m['type'] = m.type.fillna('Non ventilé'); m['part'] = m.part.fillna(1.0)
    m['v'] = m.mt * m.part
    nat = m[['dt', 'piece', 'Code Client', 'kc', 'type', 'v']].rename(columns={'Code Client': 'cc'})
    nat['entite'] = np.where(nat.kc, 'KAP CONSEIL', 'KAP EXPERTISE / KAP AUDIT')
    advr = rg[rg.p.isin(['LC', 'REG']) & ~rg.kc][['dt', 'piece', 'Code Client', 'mt']].rename(columns={'Code Client': 'cc', 'mt': 'v'})
    advr['type'] = 'Avances et acomptes (LC-, REG-)'; advr['kc'] = False; advr['entite'] = 'KAP EXPERTISE / KAP AUDIT'
    lcx = lc[(lc.date.dt.year == T.year) & ~lc.lc.str.startswith('LC-AVR') & ~lc.lc.isin(set(rg.piece)) & (lc.montant > 0)]
    lcr = pd.DataFrame({'dt': lcx.date, 'piece': lcx.lc, 'cc': lcx.cc, 'v': lcx.montant.astype(float), 'type': 'Lignes de crédit absentes des règlements', 'kc': False,
                        'entite': 'KAP EXPERTISE / KAP AUDIT'})
    # --- débours encaissés pour le compte des clients
    es = M.lire(fd.get('caisse') or plus_recent('entreesortiecaisses'), header=4, dtype=str); es.columns = [str(c).strip() for c in es.columns]
    es = es.drop_duplicates('Code').set_index('Code')
    dbx = M.lire(fd.get('debours') or plus_recent('debours'), header=4, dtype=str); dbx.columns = [str(c).strip() for c in dbx.columns]
    dbx = dbx.drop_duplicates('Code').set_index('Code')
    ob = rg[rg.p.isin(['DEB', 'ES', 'RAB'])].copy()
    ob['txt'] = np.where(ob.p == 'DEB', ob.piece.map(dbx['Libelle/description']),
                         np.where(ob.p == 'ES', ob.piece.map(es['MOTIF']).fillna('') + ' ' + ob.piece.map(es['Description']).fillna(''), ''))
    ob['txt'] = (ob.txt.fillna('') + ' ' + ob['Réference'].fillna('')).str.upper()


    def cl(t):
        if re.search(r'NON IDENTIF|MONNAIE|RELIQUAT', t): return 'Non identifié, monnaie, reliquats'
        if re.search(r'ENREG|D\.E\b|DROIT|TIMBRE|BAIL|PV AG|\bAGO\b|\bAGE\b|STATUT|GREFFE|RCCM|NINEA|CONSTITUTION|NOTAIRE', t):
            return "Droits d'enregistrement, timbres, PV AGO/AGE, greffe"
        if re.search(r'VRS|IPRES|IPM|CSS|TVA|\bIS\b|BRS|\bCEL\b|CFPB|FONCIER|PATENTE|DECLAR|IMPOT|TAXE|CGU|TSE|PENALIT|CFCE|IRVM|RAS|CNSS|DGID', t):
            return 'Impôts et cotisations payés pour le client'
        return 'Autres débours (quitus, Trésor, CCA, contrats…)'


    ob['type'] = ob.txt.map(cl)
    deb = ob[['dt', 'piece', 'Code Client', 'type', 'mt', 'p']].rename(columns={'Code Client': 'cc', 'mt': 'v'})
    lcy = lc[(lc.date.dt.year == T.year) & ~lc.lc.str.startswith('LC-AVR')].copy()
    lcy['dans_reg'] = lcy.lc.isin(set(rg.piece))

    out = dict(T=T, T_extract=T_extract, o=o, enc=enc, det=det, s0=s0, F26=F26, sv=sv, mor=mor, pres=pres, taux=prm.taux_cat, fin=fin, fact=FACT, modes=modes,
               nat=nat, advr=advr, lcr=lcr, deb=deb, lc=lc, lcy=lcy, rg_total=float(rg.mt.sum()), rg_neg=float(rg[rg.mt < 0].mt.sum()))
    return out


# ----------------------------------------------------------------------------------------------- 2. Excel
def kpi_officiels(Y, MOIS):
    """Résultats des fichiers KPI envoyés à Hai, par mois : novembre 2026 (période close, repris du fichier KPI)
    et la période en cours (dernière mise à jour des rapports dans KapFay). Mêmes totaux que les fichiers KPI : 4 recouvreuses."""
    OFF = {}
    try:   # périodes closes avant KapFay : recouvrement/kpi_historique.json {"2026": {"Novembre": {"f":…, "du":{…}, "obj":{…}, "rec":{…}}}}
        with open(os.path.join(REC, 'kpi_historique.json'), encoding='utf-8') as h:
            OFF.update(json.load(h).get(str(Y), {}))
    except Exception:
        pass
    try:
        import kapfay_presentation as KP
        snap = KP.charger_situation()
        if snap is not None:
            d0, dT = pd.Timestamp(snap['debut']), pd.Timestamp(snap['date'])
            if d0.year == Y and 'obj' in snap['P']:
                Op = snap['P'][snap['P'].ouverture]
                Op = Op[Op.pic0.astype(str).isin(list(M.PICS))]
                g = Op.groupby('pic0')
                OFF[MOIS[d0.month - 1]] = dict(f=f'KPI objectif {d0:%d-%m} vs réalisé au {dT:%d-%m-%Y}', au=dT.strftime('%d/%m'),
                                               du=g['du0'].sum().to_dict(), obj=g['obj'].sum().to_dict(), rec=g['enc'].sum().to_dict())
    except Exception:
        logging.exception('Bilan annuel : résultats KPI de la période en cours')
    return OFF


def ecrire_excel(d, OUT):

    T = d['T']; TD = T.strftime('%d/%m/%Y'); Td = T.strftime('%d/%m'); Y = T.year
    PICS = sorted(M.PICS)
    MOIS = ['Janvier', 'Février', 'Mars', 'Avril', 'Mai', 'Juin', 'Juillet', 'Août', 'Septembre', 'Octobre', 'Novembre', 'Décembre']

    wb = Workbook()
    S0 = wb.active; S0.title = '0. Synthèse'
    names = ['1. Mois par mois', '2. Encaissements', '3. Portefeuilles', '4. Balance âgée', '5. Créances > 1 an', '6. Clients', '7. Actions',
             "8. Prime d'équipe", '9. Objectifs ' + str(Y + 1), '10. Indicateurs financiers', '11. Encaissements par nature', 'Méthode']
    SH = {n: wb.create_sheet(n) for n in names}
    DN = ['D1 Mensuel', 'D2 Encaissements', 'D3 Dû au ' + T.strftime('%d-%m'), 'D4 Stock 01-01', f'D5 Factures {Y}', 'D6 Courriers', 'D7 Rapports KapFay',
          'D8 Moratoires', 'D9 Facturation', 'D10 Modes de paiement', 'D11 Honoraires par nature', 'D12 Débours', 'D13 Lignes de crédit']
    DS = {n: wb.create_sheet(n) for n in DN}
    D1, D2, D3, D4, D5, D6, D7, D8, D9, D10, D11, D12, D13 = DN
    KC = '"KAP CONSEIL"'


    def cv(v):
        if isinstance(v, pd.Timestamp):
            return None if pd.isna(v) else v.to_pydatetime()
        if isinstance(v, float) and np.isnan(v):
            return None
        if isinstance(v, (np.integer,)):
            return int(v)
        if isinstance(v, (np.floating,)):
            return float(v)
        return v


    def data_sheet(name, titre, sub, cols, rows, fmts, wid):
        ws = DS[name]
        title(ws, titre, sub)
        header(ws, 5, 2, cols, 30)
        for i, r in enumerate(rows):
            for j, v in enumerate(r):
                c = ws.cell(6 + i, 2 + j, cv(v))
                f = fmts[j]
                if f == 'num': c.number_format = NUM
                elif f == 'pct': c.number_format = PCT
                elif f == 'date': c.number_format = DATE
                elif f: c.number_format = f
                c.font = Font(name=F, size=9)
        last = 5 + max(len(rows), 1)
        ws.freeze_panes = 'C6'
        ws.auto_filter.ref = f'B5:{chr(65 + len(cols))}{last}'
        for k, w in wid.items():
            ws.column_dimensions[k].width = w
        ws.sheet_properties.tabColor = 'A6A6A6'
        return last


    R = lambda name, col, last: rng(name, col, 6, last)

    # ======================= données
    det = pd.concat([d['det'], d['fin'][d['det'].columns.intersection(d['fin'].columns)]], ignore_index=True)
    r1 = [[x.mois, x.code, x.cc, x.client, x.pic, x.entite, x.source, x.date, int(x.age), x.tranche, x.cat, x.taux, x.stock, None, x.rec]
          for x in det.sort_values(['mois', 'pic', 'cc']).itertuples()]
    for i, r in enumerate(r1):
        r[13] = f'=N{6 + i}*M{6 + i}'
    L1 = data_sheet(D1, f'STOCK AU 1ER DE CHAQUE MOIS - RECONSTITUTION {Y}',
                    "Une ligne par facture / NH due au 1er du mois (hors KAP CONSEIL) · catégorie client selon la plus ancienne pièce due · objectif = dû × taux · recouvré = paiements datés dans le mois · dernière date = fin de période",
                    ['Mois', 'N° pièce', 'Code client', 'Client', 'Recouvreuse (répartition actuelle)', 'Entité', 'Type', 'Date pièce', 'Âge (j)', 'Tranche',
                     'Catégorie', 'Taux', 'Dû au 1er', 'Objectif', 'Recouvré dans le mois'],
                    r1, ['date', None, None, None, None, None, None, 'date', None, None, None, 'pct', 'num', 'num', 'num'],
                    {'B': 11, 'C': 17, 'D': 9, 'E': 30, 'F': 14, 'G': 14, 'H': 16, 'I': 11, 'J': 7, 'K': 9, 'L': 12, 'M': 7, 'N': 13, 'O': 13, 'P': 13})
    enc = d['enc'].sort_values('d')
    L2 = data_sheet(D2, "ENCAISSEMENTS D'HONORAIRES (EXTRACT DES RÈGLEMENTS GUINDY)",
                    "Règlements sur factures et NH + avances / acomptes (LC-, REG-) · chèques impayés en négatif · hors débours · KAP CONSEIL repéré dans la colonne Entité",
                    ['Date', 'N° pièce', 'Code client', 'Client', 'Recouvreuse (répartition actuelle)', 'Entité', 'Nature', 'Montant'],
                    [[x.d, x.piece, x.cc, x.client, x.pic, x.entite, x.nature, x.montant] for x in enc.itertuples()],
                    ['date', None, None, None, None, None, None, 'num'], {'B': 11, 'C': 17, 'D': 9, 'E': 34, 'F': 14, 'G': 18, 'H': 17, 'I': 13})
    o = d['o'].copy()
    o['type'] = o['types'].fillna('').astype(str).str.split(' + ').str[0] if 'types' in o else ''
    r3 = [[x.code, x.cc, x.client, x.pic, (x.statut if isinstance(x.statut, str) else 'Actif'), x.source, x.date, int(x.jours), x.tranche, x.categorie, x.type, x.restant]
          for x in o.sort_values(['pic', 'cc', 'date']).itertuples()]
    L3 = data_sheet(D3, f'FACTURES ET NH DUES AU {TD} (SITUATION KAPFAY)', "Même périmètre que le rapport de recouvrement (hors KAP CONSEIL)",
                    ['N° pièce', 'Code client', 'Client', 'Recouvreuse', 'Statut client', 'Type', 'Date', 'Âge (j)', 'Tranche', 'Catégorie client', 'Service', 'Reste dû'],
                    r3, [None, None, None, None, None, None, 'date', None, None, None, None, 'num'],
                    {'B': 17, 'C': 9, 'D': 34, 'E': 12, 'F': 12, 'G': 16, 'H': 11, 'I': 7, 'J': 9, 'K': 12, 'L': 14, 'M': 13})
    s0 = d['s0']
    L4 = data_sheet(D4, f'STOCK AU 01/01/{Y} (RECONSTITUTION) ET CE QUI EN A ÉTÉ RÉCUPÉRÉ', "Pièces dues au 1er janvier encore présentes dans Guindy",
                    ['N° pièce', 'Code client', 'Client', 'Recouvreuse', 'Date', 'Âge au 01/01 (j)', 'Tranche', 'Dû au 01/01', f'Récupéré du 01/01 au {Td}'],
                    [[x.code, x.cc, x.client, x.pic, x.date, int(x.age), x.tranche, x.stock, x.recupere] for x in s0.sort_values(['pic', 'cc']).itertuples()],
                    [None, None, None, None, 'date', None, None, 'num', 'num'], {'B': 17, 'C': 9, 'D': 34, 'E': 12, 'F': 11, 'G': 9, 'H': 9, 'I': 13, 'J': 13})
    F26 = d['F26']
    L5 = data_sheet(D5, f'FACTURES ET NH ÉMISES EN {Y}', "Hors KAP CONSEIL, hors pièces annulées · une NH réglée apparaît sous sa facture définitive",
                    ['N° pièce', 'Code client', 'Client', 'Recouvreuse', 'Entité', 'Service', 'Date', 'Montant net', 'Payé', 'Reste dû', 'Soldée le', 'Délai (j)'],
                    [[x.code, x.cc, x.client, x.pic, x.entite, x.type, x.date, x.net, x.paye, max(x.restant, 0), x.solde_le if pd.notna(x.solde_le) else None,
                      (int(x.delai) if pd.notna(x.delai) else None)] for x in F26.sort_values('date').itertuples()],
                    [None, None, None, None, None, None, 'date', 'num', 'num', 'num', 'date', None],
                    {'B': 17, 'C': 9, 'D': 34, 'E': 12, 'F': 14, 'G': 14, 'H': 11, 'I': 13, 'J': 13, 'K': 13, 'L': 11, 'M': 8})
    sv = d['sv']
    r6 = []
    for x in sv[['PERSON EN CHARGE', 'CODE CLIENT', 'NOM COMPLETE', 'TYPE DE RELANCE', 'DATE DE PREPARER', 'DATE DE ENVOYER', 'RETOURN Courriel']].itertuples(index=False):
        a, b, c_, n, e, f, g = x
        n = int(n) if pd.notna(n) and str(n).strip().isdigit() else n
        r6.append([str(a).strip().upper(), b, c_, n, pd.to_datetime(e, errors='coerce'), pd.to_datetime(f, errors='coerce'), g if isinstance(g, str) else None])
    L6 = data_sheet(D6, 'COURRIERS DE RELANCE (DOCUMENT DE SUIVI)', "Source : Suivi_Letter_Relance.xlsx (le document de suivi fait foi)",
                    ['Recouvreuse', 'Code client', 'Client', 'Niveau', 'Préparé le', 'Envoyé le', 'Retour'], r6,
                    [None, None, None, None, 'date', 'date', None], {'B': 12, 'C': 10, 'D': 34, 'E': 8, 'F': 11, 'G': 11, 'H': 30})
    OFF = kpi_officiels(Y, MOIS)
    L7 = data_sheet(D7, 'RÉSULTATS OFFICIELS DES RAPPORTS KPI KAPFAY (NOVEMBRE ET DÉCEMBRE)', "Repris tels quels des fichiers KPI envoyés à Hai (objectif porté par la recouvreuse au début du mois)",
                    ['Mois', 'Recouvreuse', 'Dû au début du mois', 'Objectif ajusté', 'Recouvré', 'Fichier source'],
                    [[mo, p, v['du'][p], v['obj'][p], v['rec'][p], v['f']] for mo, v in OFF.items() for p in v['du']],
                    [None, None, 'num', 'num', 'num', None], {'B': 11, 'C': 13, 'D': 15, 'E': 15, 'F': 15, 'G': 48})
    mor = d['mor']
    L8 = data_sheet(D8, 'MORATOIRES SIGNÉS', "Source : Moratoires_KapFay.xlsx et dossiers KapFay (le fichier des moratoires fait foi)",
                    ['Code client', 'Client', 'Dû mis en plan', 'Nb échéances', 'Dernière échéance'], [[x.cc, x.client, x.du, x.nb, x.fin] for x in mor.itertuples()],
                    [None, None, 'num', None, None], {'B': 10, 'C': 30, 'D': 14, 'E': 10, 'F': 14})
    fa = d['fact'].sort_values('date')
    L9 = data_sheet(D9, f'FACTURES ET NH ÉMISES DEPUIS LE 01/01/{Y - 1}', "Hors KAP CONSEIL, hors pièces annulées · base de la facturation mensuelle et du DSO",
                    ['N° pièce', 'Code client', 'Client', 'Entité', 'Type', 'Date', 'Montant net'],
                    [[x.code, x.cc, x.client, x.entite, x.source, x.date, x.net] for x in fa.itertuples()], [None, None, None, None, None, 'date', 'num'],
                    {'B': 17, 'C': 9, 'D': 34, 'E': 14, 'F': 16, 'G': 11, 'H': 13})
    md = d['modes']
    L10 = data_sheet(D10, f'ENCAISSEMENTS {Y} PAR MODE DE PAIEMENT', "Extract des règlements Guindy · factures, NH et avances · hors KAP CONSEIL · montants positifs",
                     ['Mode de paiement', 'Nombre de règlements', 'Montant'], [[i, int(x.n), float(x.m)] for i, x in md.iterrows()], [None, '#,##0', 'num'],
                     {'B': 20, 'C': 14, 'D': 15})
    nat = pd.concat([d['nat'], d['advr'], d['lcr']], ignore_index=True).sort_values('dt')
    L11 = data_sheet(D11, f'HONORAIRES ENCAISSÉS EN {Y} PAR NATURE DE PRESTATION',
                     "Chaque règlement de facture / NH est réparti entre les lignes de prestation de la pièce, au prorata de leur montant · avances et lignes de crédit à part",
                     ['Date', 'N° pièce', 'Code client', 'Entité', 'Nature', 'Montant'],
                     [[x.dt, x.piece, x.cc, x.entite, x.type, x.v] for x in nat.itertuples()], ['date', None, None, None, None, 'num'],
                     {'B': 11, 'C': 17, 'D': 10, 'E': 24, 'F': 36, 'G': 13})
    deb = d['deb'].sort_values('dt')
    L12 = data_sheet(D12, f'DÉBOURS ENCAISSÉS EN {Y} POUR LE COMPTE DES CLIENTS', "DEB- (débours), ES- (entrées de caisse), RAB- · classement indicatif d'après le libellé Guindy",
                     ['Date', 'N° pièce', 'Code client', 'Préfixe', 'Nature (indicative)', 'Montant'],
                     [[x.dt, x.piece, x.cc, x.p, x.type, x.v] for x in deb.itertuples()], ['date', None, None, None, None, 'num'],
                     {'B': 11, 'C': 17, 'D': 10, 'E': 8, 'F': 46, 'G': 13})
    lcy = d['lcy'].sort_values('date')
    L13 = data_sheet(D13, f'LIGNES DE CRÉDIT CRÉÉES EN {Y} (EXTRACT LIGNES DE CRÉDIT GUINDY)', "Argent reçu avant ou sans facture · « Dans les règlements » = Non : ligne absente de l'extract des règlements",
                     ['N° ligne', 'Date', 'Code client', 'Client', 'Montant', 'Déjà imputé', 'Solde à imputer', 'Dans les règlements'],
                     [[x.lc, x.date, x.cc, x.client, x.montant, x.utilise, x.solde, 'Oui' if x.dans_reg else 'Non'] for x in lcy.itertuples()],
                     [None, 'date', None, None, 'num', 'num', 'num', None], {'B': 14, 'C': 11, 'D': 10, 'E': 34, 'F': 13, 'G': 13, 'H': 13, 'I': 11})

    d1 = lambda c: R(D1, c, L1); d2 = lambda c: R(D2, c, L2); d3 = lambda c: R(D3, c, L3); d4 = lambda c: R(D4, c, L4); d5 = lambda c: R(D5, c, L5)
    d6 = lambda c: R(D6, c, L6); d7 = lambda c: R(D7, c, L7); d9 = lambda c: R(D9, c, L9); d11 = lambda c: R(D11, c, L11); d12 = lambda c: R(D12, c, L12)
    d13 = lambda c: R(D13, c, L13)


    def encs(y1, m1, y2, m2):
        return f'SUMIFS({d2("I")},{d2("B")},">="&DATE({y1},{m1},1),{d2("B")},"<"&DATE({y2},{m2},1),{d2("G")},"<>"&{KC})'

    # ======================= 1. Mois par mois
    ws = SH['1. Mois par mois']
    title(ws, f'RECOUVREMENT {Y} MOIS PAR MOIS - OBJECTIF vs RECOUVRÉ (ÉQUIPE)',
          "Objectif = dû au 1er du mois × taux de la catégorie client (A 85 % · B 65 % · C 50 % · D 30 %) · janvier à octobre : reconstitution à partir des extracts Guindy · novembre et décembre : rapports KPI KapFay")
    header(ws, 5, 2, ['Mois', 'Source', 'Dû au 1er du mois', 'Objectif', 'Recouvré', "Taux d'atteinte", 'Recouvré sur créances > 90 j', "Encaissements d'honoraires du mois (hors KAP CONSEIL)"], 42)
    for i, mo in enumerate(MOIS):
        r = 6 + i
        dt0 = f'DATE({Y},{i + 1},1)'
        if mo in OFF:
            src = 'Rapport KPI KapFay' + (f" (au {OFF[mo]['au']})" if OFF[mo].get('au') else '')
            f_du, f_ob, f_re = [f'=SUMIFS({d7(c)},{d7("B")},B{r})' for c in 'DEF']
        else:
            src = 'Reconstitution'
            f_du, f_ob, f_re = [f'=SUMIFS({d1(c)},{d1("B")},{dt0})' for c in 'NOP']
        f90 = f'=SUMIFS({d1("P")},{d1("B")},{dt0},{d1("K")},"91+ j")'
        fen = '=' + encs(Y, i + 1, Y if i < 11 else Y + 1, i + 2 if i < 11 else 1)
        row_vals(ws, r, 2, [mo, src, f_du, f_ob, f_re, f'=IF(E{r}=0,"",F{r}/E{r})', f90, fen], [None, None, 'num', 'num', 'num', 'pct', 'num', 'num'])
    total_ref(ws, 18, 6, 17, ['D', 'E', 'F', 'H', 'I'], extra={'G': '=IF(E18=0,"",F18/E18)'}, pct=('G',))
    put(ws, 18, 4, '=AVERAGE(D6:D17)', 'num', bold=True, fill=TOT)
    note(ws, 19, f"Ligne TOTAL : objectifs et recouvrés cumulés sur l'année (le dû est la moyenne des 12 mois). Décembre est arrêté au {TD} : le mois n'est pas terminé.")
    note(ws, 20, "Reconstitution : seules les pièces encore présentes dans Guindy sont prises (pièces supprimées ou annulées depuis exclues) : dû et objectif reconstitués légèrement sous-estimés.")
    widths(ws, {'B': 12, 'C': 26, 'D': 15, 'E': 15, 'F': 15, 'G': 11, 'H': 15, 'I': 18})
    ch = BarChart(); ch.type = 'col'; ch.title = 'Objectif et recouvré par mois'; ch.height = 8; ch.width = 22
    ch.add_data(Reference(ws, min_col=5, max_col=6, min_row=5, max_row=17), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=2, min_row=6, max_row=17)); ws.add_chart(ch, 'B23')

    # ======================= 2. Encaissements
    ws = SH['2. Encaissements']
    title(ws, f"ENCAISSEMENTS D'HONORAIRES {Y - 1} ET {Y}", f"Formules SUMIFS sur l'onglet {D2} · hors KAP CONSEIL (montré à part) · {Y} arrêté au {TD} · Guindy n'a de données complètes qu'à partir de février {Y - 1}")
    section(ws, 5, '1. Mois par mois')
    header(ws, 6, 2, ['Mois', str(Y - 1), str(Y), 'Variation', 'Variation %'], 30)
    for i, mo in enumerate(MOIS):
        r = 7 + i
        y2, m2 = (Y - 1, i + 2) if i < 11 else (Y, 1)
        z2, n2 = (Y, i + 2) if i < 11 else (Y + 1, 1)
        row_vals(ws, r, 2, [mo, '=' + encs(Y - 1, i + 1, y2, m2), '=' + encs(Y, i + 1, z2, n2), f'=D{r}-C{r}', f'=IF(C{r}=0,"",E{r}/C{r})'], [None, 'num', 'num', 'num', 'pct'])
    total_ref(ws, 19, 7, 18, ['C', 'D', 'E'], extra={'F': '=IF(C19=0,"",E19/C19)'}, pct=('F',))
    put(ws, 20, 2, f'À période comparable (1er mars → {Td})', bold=True, fill=LAB)
    for col, yy in ((3, Y - 1), (4, Y)):
        put(ws, 20, col, f'=SUMIFS({d2("I")},{d2("B")},">="&DATE({yy},3,1),{d2("B")},"<="&DATE({yy},{T.month},{T.day}),{d2("G")},"<>"&{KC})', 'num', bold=True, fill=LAB)
    put(ws, 20, 5, '=D20-C20', 'num', bold=True, fill=LAB); put(ws, 20, 6, '=IF(C20=0,"",E20/C20)', 'pct', bold=True, fill=LAB)
    note(ws, 21, f"Janvier {Y - 1} est presque vide dans Guindy (démarrage du logiciel) : la comparaison juste est celle à période comparable, de mars à décembre.")
    section(ws, 23, f'2. Encaissements {Y} par entité et par nature')
    header(ws, 24, 2, ['Entité', f'Montant {Y}', '% du total'], 30)
    for i, e in enumerate(['KAP EXPERTISE', 'KAP AUDIT', 'Avances / acomptes', 'KAP CONSEIL']):
        r = 25 + i
        row_vals(ws, r, 2, [e, f'=SUMIFS({d2("I")},{d2("G")},B{r},{d2("B")},">="&DATE({Y},1,1))', f'=IF($C$29=0,"",C{r}/$C$29)'], [None, 'num', 'pct'])
    total_ref(ws, 29, 25, 28, ['C'], extra={'D': '=SUM(D25:D28)'}, pct=('D',))
    header(ws, 24, 6, ['Nature (hors KAP CONSEIL)', f'Montant {Y}', '% du total'], 30)
    for i, e in enumerate(['Facture', "Note d'honoraires", 'Avance / acompte']):
        r = 25 + i
        row_vals(ws, r, 6, [e, f'=SUMIFS({d2("I")},{d2("H")},F{r},{d2("B")},">="&DATE({Y},1,1),{d2("G")},"<>"&{KC})', f'=IF($G$28=0,"",G{r}/$G$28)'], [None, 'num', 'pct'])
    put(ws, 28, 6, 'TOTAL', bold=True, fill=TOT); put(ws, 28, 7, '=SUM(G25:G27)', 'num', bold=True, fill=TOT); put(ws, 28, 8, '=SUM(H25:H27)', 'pct', bold=True, fill=TOT)
    widths(ws, {'B': 30, 'C': 16, 'D': 16, 'E': 15, 'F': 22, 'G': 16, 'H': 11})
    ch = BarChart(); ch.type = 'col'; ch.title = f'Encaissements par mois : {Y - 1} et {Y}'; ch.height = 8; ch.width = 22
    ch.add_data(Reference(ws, min_col=3, max_col=4, min_row=6, max_row=18), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=2, min_row=7, max_row=18)); ws.add_chart(ch, 'J5')

    # ======================= 3. Portefeuilles
    ws = SH['3. Portefeuilles']
    title(ws, f'LES PORTEFEUILLES EN {Y} (ORDRE ALPHABÉTIQUE)',
          "Répartition actuelle des clients · aucun classement : ces chiffres décrivent le travail de chaque portefeuille, dont la taille et la difficulté diffèrent")
    header(ws, 5, 2, ['Recouvreuse', 'Clients débiteurs au ' + Td, 'Dû au ' + Td, 'dont > 90 j', f'Encaissements {Y} (hors KAP CONSEIL)', 'Recouvré sur créances > 90 j (reconstitution)',
                      'Dû au 01/01 (reconstitution)', 'Récupéré sur ce stock du 01/01', '% du stock 01/01 récupéré', 'Objectif novembre', 'Recouvré novembre',
                      'Objectif décembre', 'Recouvré décembre (au ' + Td + ')'], 54)
    for i, p in enumerate(PICS):
        r = 6 + i
        row_vals(ws, r, 2, [p, f'=SUMPRODUCT(({d3("E")}=B{r})/COUNTIFS({d3("C")},{d3("C")}))', f'=SUMIFS({d3("M")},{d3("E")},B{r})',
                            f'=SUMIFS({d3("M")},{d3("E")},B{r},{d3("J")},"91+ j")', f'=SUMIFS({d2("I")},{d2("F")},B{r},{d2("B")},">="&DATE({Y},1,1),{d2("G")},"<>"&{KC})',
                            f'=SUMIFS({d1("P")},{d1("F")},B{r},{d1("K")},"91+ j")', f'=SUMIFS({d4("I")},{d4("E")},B{r})', f'=SUMIFS({d4("J")},{d4("E")},B{r})',
                            f'=IF(H{r}=0,"",I{r}/H{r})', f'=SUMIFS({d7("E")},{d7("B")},"Novembre",{d7("C")},B{r})', f'=SUMIFS({d7("F")},{d7("B")},"Novembre",{d7("C")},B{r})',
                            f'=SUMIFS({d7("E")},{d7("B")},"Décembre",{d7("C")},B{r})', f'=SUMIFS({d7("F")},{d7("B")},"Décembre",{d7("C")},B{r})'],
                 [None, '#,##0', 'num', 'num', 'num', 'num', 'num', 'num', 'pct', 'num', 'num', 'num', 'num'])
    total_ref(ws, 10, 6, 9, ['C', 'D', 'E', 'F', 'G', 'H', 'I', 'K', 'L', 'M', 'N'], extra={'J': '=IF(H10=0,"",I10/H10)'}, pct=('J',))
    note(ws, 11, "Clients débiteurs : nombre de clients distincts. Les clients sans recouvreuse (NON AFFECTÉ) ne sont pas dans ce tableau mais restent dans les totaux des autres onglets.")
    note(ws, 12, "Le recouvré « > 90 j » mesure les créances anciennes récupérées : les plus difficiles, elles demandent relances, appels, rendez-vous et moratoires.")
    widths(ws, {'B': 13, 'C': 11, 'D': 14, 'E': 13, 'F': 15, 'G': 15, 'H': 14, 'I': 14, 'J': 10, 'K': 13, 'L': 13, 'M': 13, 'N': 13})

    # ======================= 4. Balance âgée
    ws = SH['4. Balance âgée']
    title(ws, f'BALANCE ÂGÉE : 01/01/{Y} → {TD}', f"Dû par ancienneté de la pièce · 01/01 : reconstitution · {Td} : situation KapFay")
    header(ws, 5, 2, ['Tranche', 'Dû au 01/01', '% du dû', 'Dû au ' + Td, '% du dû', 'Variation'], 30)
    for i, t in enumerate(['0-45 j', '46-60 j', '61-90 j', '91+ j']):
        r = 6 + i
        row_vals(ws, r, 2, [t, f'=SUMIFS({d4("I")},{d4("H")},B{r})', f'=IF($C$10=0,"",C{r}/$C$10)', f'=SUMIFS({d3("M")},{d3("J")},B{r})', f'=IF($E$10=0,"",E{r}/$E$10)', f'=E{r}-C{r}'],
                 [None, 'num', 'pct', 'num', 'pct', 'num'])
    total_ref(ws, 10, 6, 9, ['C', 'E', 'G'], extra={'D': '=SUM(D6:D9)', 'F': '=SUM(F6:F9)'}, pct=('D', 'F'))
    section(ws, 12, "Plus d'un an d'ancienneté au " + Td)
    put(ws, 13, 2, 'Dû de plus de 365 jours', fill=LAB); put(ws, 13, 3, f'=SUMIFS({d3("M")},{d3("I")},">365")', 'num', bold=True)
    put(ws, 14, 2, 'Nombre de pièces', fill=LAB); put(ws, 14, 3, f'=COUNTIFS({d3("I")},">365")', '#,##0')
    note(ws, 15, "Le détail est dans l'onglet 5 : base d'une décision de provision ou de passage en perte, à prendre par la direction avec la comptabilité.")
    widths(ws, {'B': 26, 'C': 15, 'D': 10, 'E': 15, 'F': 10, 'G': 15})

    # ======================= 5. Créances > 1 an
    ws = SH['5. Créances > 1 an']
    title(ws, "CRÉANCES DE PLUS D'UN AN AU " + TD, f"Lignes reliées à l'onglet {D3} · à examiner pour provision ou passage en perte (décision de la direction)")
    header(ws, 5, 2, ['N° pièce', 'Code client', 'Client', 'Recouvreuse', 'Statut client', 'Date', 'Âge (j)', 'Reste dû'], 30)
    q3 = q(D3)
    old = [i for i, r in enumerate(r3) if r[7] > 365]
    for k, i in enumerate(old):
        r, src = 6 + k, 6 + i
        row_vals(ws, r, 2, [f'={q3}!{c}{src}' for c in 'BCDEFHIM'], [None, None, None, None, None, 'date', '#,##0', 'num'])
    lo = 5 + max(len(old), 1)
    total_ref(ws, lo + 1, 6, lo, ['I'])
    widths(ws, {'B': 17, 'C': 10, 'D': 36, 'E': 12, 'F': 13, 'G': 11, 'H': 8, 'I': 13})

    # ======================= 6. Clients
    ws = SH['6. Clients']
    title(ws, f'LES CLIENTS EN {Y}', "Montants calculés par formules sur les onglets de données")
    e26 = enc[(enc.d.dt.year == Y) & ~enc.kc].groupby('cc').agg(client=('client', 'first'), m=('montant', 'sum')).sort_values('m', ascending=False).head(15)
    section(ws, 5, "1. Les 15 plus gros encaissements de l'année (hors KAP CONSEIL)")
    header(ws, 6, 2, ['Code client', 'Client', f'Encaissé en {Y}'], 26)
    for k, (cc, x) in enumerate(e26.iterrows()):
        r = 7 + k
        row_vals(ws, r, 2, [cc, x.client, f'=SUMIFS({d2("I")},{d2("D")},B{r},{d2("B")},">="&DATE({Y},1,1),{d2("G")},"<>"&{KC})'], [None, None, 'num'])
    top = o.groupby('cc').agg(client=('client', 'first'), m=('restant', 'sum')).sort_values('m', ascending=False).head(15)
    section(ws, 5, '2. Les 15 plus gros encours au ' + Td, col=6)
    header(ws, 6, 6, ['Code client', 'Client', 'Dû', 'dont > 90 j'], 26)
    for k, (cc, x) in enumerate(top.iterrows()):
        r = 7 + k
        row_vals(ws, r, 6, [cc, x.client, f'=SUMIFS({d3("M")},{d3("C")},F{r})', f'=SUMIFS({d3("M")},{d3("C")},F{r},{d3("J")},"91+ j")'], [None, None, 'num', 'num'])
    section(ws, 24, '3. Clients qui ont tout réglé')
    sold = sorted(set(s0.cc) - set(o.cc))
    put(ws, 25, 2, 'Clients débiteurs au 01/01 qui ne doivent plus rien au ' + Td, fill=LAB); put(ws, 25, 3, f'=COUNTA(B31:B{30 + max(len(sold), 1)})', '#,##0', bold=True)
    put(ws, 26, 2, "Montant qu'ils devaient au 01/01", fill=LAB); put(ws, 26, 3, f'=SUM(D31:D{30 + max(len(sold), 1)})', 'num', bold=True)
    header(ws, 30, 2, ['Code client', 'Client', 'Dû au 01/01'], 26)
    for k, cc in enumerate(sold):
        r = 31 + k
        row_vals(ws, r, 2, [cc, s0[s0.cc == cc].client.iloc[0], f'=SUMIFS({d4("I")},{d4("C")},B{r})'], [None, None, 'num'])
    term = o[o.statut.isin(['Terminated', 'Suspendu'])].groupby('cc').agg(client=('client', 'first'), st=('statut', 'first'), m=('restant', 'sum')).sort_values('m', ascending=False)
    section(ws, 24, '4. Clients sortis ou suspendus qui doivent encore', col=6)
    header(ws, 25, 6, ['Code client', 'Client', 'Statut', 'Dû'], 26)
    for k, (cc, x) in enumerate(term.iterrows()):
        r = 26 + k
        row_vals(ws, r, 6, [cc, x.client, x.st, f'=SUMIFS({d3("M")},{d3("C")},F{r})'], [None, None, None, 'num'])
    widths(ws, {'B': 13, 'C': 36, 'D': 15, 'E': 3, 'F': 13, 'G': 36, 'H': 13, 'I': 13})

    # ======================= 7. Actions
    ws = SH['7. Actions']
    title(ws, 'LES ACTIONS DE RECOUVREMENT', "Courriers (document de suivi), moratoires et dossiers suivis avec la direction")
    section(ws, 5, f'1. Courriers de relance envoyés (numérotation KE-xxx/{Y}, depuis août {Y})')
    header(ws, 6, 2, ['Niveau de relance', 'Courriers envoyés', '% du total'], 26)
    for i, n in enumerate((1, 2, 3, 4)):
        r = 7 + i
        row_vals(ws, r, 2, [f'Courrier {n}', f'=COUNTIFS({d6("E")},{n})', f'=IF($C$11=0,"",C{r}/$C$11)'], [None, '#,##0', 'pct'])
    put(ws, 11, 2, 'TOTAL', bold=True, fill=TOT); put(ws, 11, 3, '=SUM(C7:C10)', '#,##0', bold=True, fill=TOT); put(ws, 11, 4, '=SUM(D7:D10)', 'pct', bold=True, fill=TOT)
    note(ws, 12, "Les relances passent aussi par téléphone, mails et rendez-vous, non comptés ici : ce tableau montre seulement les courriers formels.")
    section(ws, 13, '2. Moratoires signés')
    put(ws, 14, 2, 'Nombre de plans signés', fill=LAB); put(ws, 14, 3, f'=COUNTA({R(D8, "B", L8)})', '#,##0', bold=True)
    put(ws, 15, 2, 'Dû mis sous plan de règlement', fill=LAB); put(ws, 15, 3, f'=SUM({R(D8, "D", L8)})', 'num', bold=True)
    section(ws, 17, '3. Dossiers suivis avec la direction (Présentation direction)')
    header(ws, 18, 2, ['Code client', 'Statut', 'Note'], 26)
    st = d['pres'].get('statuts', [])
    for k, x in enumerate(st):
        row_vals(ws, 19 + k, 2, [x.get('cc'), x.get('statut'), x.get('note')], [None, None, None])
    note(ws, 20 + len(st), "Dossiers réglés après rendez-vous avec la direction en décembre : EZAL TRADING (7 729 000, 22/12) et WEST AFRICA INVEST (1 829 000, 22/12).")
    widths(ws, {'B': 18, 'C': 18, 'D': 70})

    # ======================= 8. Prime d'équipe (proposition : enveloppe 4 M, deux parts)
    ws = SH["8. Prime d'équipe"]
    title(ws, "PRIME DE RECOUVREMENT D'ÉQUIPE - PROPOSITION",
          "Cellules jaunes = paramètres à valider par la direction · une même règle pour toute l'équipe, partagée à parts égales, enveloppe plafonnée")
    m1q = q('1. Mois par mois')
    section(ws, 5, 'Bases de calcul (reliées aux autres onglets)')
    base = [('Recouvré sur les objectifs mensuels (cumul)', f'={m1q}!F18', 'num'), ('Objectifs mensuels cumulés', f'={m1q}!E18', 'num'),
            ("Taux d'atteinte annuel", f'={m1q}!G18', 'pct'), ('Créances de plus de 90 jours récupérées', f'={m1q}!H18', 'num'),
            (f"Encaissements d'honoraires {Y} (hors KAP CONSEIL)", f"={q('2. Encaissements')}!D19", 'num'), ('Nombre de recouvreuses', 4, '#,##0')]
    for i, (lbl, f, fm) in enumerate(base):
        put(ws, 6 + i, 2, lbl, fill=LAB); put(ws, 6 + i, 3, f, fm, bold=True, fill=INP if 'Nombre' in lbl else None)
    section(ws, 13, "Part 1 - Atteinte des objectifs (paliers, par recouvreuse)")
    header(ws, 14, 2, ["Taux d'atteinte minimum", 'Prime par recouvreuse', 'Atteint ?'], 26)
    for i, (s, v) in enumerate([(0.6, 150000), (0.65, 250000)]):
        r = 15 + i
        put(ws, r, 2, s, '0%', fill=INP); put(ws, r, 3, v, 'num', fill=INP); put(ws, r, 4, f'=IF($C$8>=B{r},"Oui","Non")', center=True)
    put(ws, 17, 2, 'Prime par recouvreuse (palier le plus haut atteint)', fill=LAB); put(ws, 17, 3, '=IF(D16="Oui",C16,IF(D15="Oui",C15,0))', 'num', bold=True)
    put(ws, 18, 2, "Part 1 pour l'équipe", fill=LAB); put(ws, 18, 3, '=C17*C11', 'num', bold=True)
    section(ws, 20, 'Part 2 - Créances anciennes récupérées (> 90 jours)')
    put(ws, 21, 2, 'Taux appliqué', fill=LAB); put(ws, 21, 3, 0.0225, '0.00%', fill=INP)
    put(ws, 22, 2, "Part 2 calculée pour l'équipe", fill=LAB); put(ws, 22, 3, '=C9*C21', 'num', bold=True)
    section(ws, 24, 'Total')
    put(ws, 25, 2, "Enveloppe maximale de l'équipe", fill=LAB); put(ws, 25, 3, 4000000, 'num', fill=INP)
    put(ws, 26, 2, 'Part 2 retenue (dans la limite de l\'enveloppe)', fill=LAB); put(ws, 26, 3, '=MIN(C22,C25-C18)', 'num', bold=True)
    put(ws, 27, 2, "Prime d'équipe", fill=TOT, bold=True); put(ws, 27, 3, '=C18+C26', 'num', bold=True, fill=TOT)
    put(ws, 28, 2, 'Par recouvreuse', fill=TOT, bold=True); put(ws, 28, 3, '=C27/C11', 'num', bold=True, fill=TOT)
    put(ws, 29, 2, 'En % des honoraires encaissés', fill=LAB); put(ws, 29, 3, '=IF(C10=0,"",C27/C10)', '0.00%')
    put(ws, 30, 2, 'En % du recouvré sur objectifs', fill=LAB); put(ws, 30, 3, '=IF(C6=0,"",C27/C6)', '0.00%')
    put(ws, 31, 2, 'En % des créances anciennes récupérées', fill=LAB); put(ws, 31, 3, '=IF(C9=0,"",C27/C9)', '0.00%')
    note(ws, 33, "Base : paiements réellement reçus et datés dans l'année, chèques impayés déduits, hors débours et hors KAP CONSEIL. Montants à recalculer sur les extracts au 31/12.")
    note(ws, 34, "Pour l'année suivante : même règle, versement trimestriel sur les rapports KPI officiels, paliers fixés en début d'année avec les objectifs.")
    widths(ws, {'B': 52, 'C': 17, 'D': 10})

    # ======================= 9. Objectifs année suivante
    ws = SH['9. Objectifs ' + str(Y + 1)]
    title(ws, f'PROPOSITION POUR FIXER LES OBJECTIFS {Y + 1}', f"Taux réellement recouvrés en {Y} par catégorie (reconstitution, janvier à octobre) et saisonnalité des encaissements")
    section(ws, 5, '1. Taux recouvré dans le mois selon la catégorie du client')
    header(ws, 6, 2, ['Catégorie', 'Dû cumulé au 1er des mois', 'Recouvré cumulé', f'Taux réel {Y}', 'Taux actuel (objectif)', f'Taux proposé {Y + 1}'], 30)
    for i, (c, t) in enumerate(d['taux'].items()):
        r = 7 + i
        row_vals(ws, r, 2, [c, f'=SUMIFS({d1("N")},{d1("L")},B{r},{d1("B")},"<"&DATE({Y},11,1))', f'=SUMIFS({d1("P")},{d1("L")},B{r},{d1("B")},"<"&DATE({Y},11,1))',
                            f'=IF(C{r}=0,"",D{r}/C{r})', t, f'=IF(E{r}="",F{r},MIN(F{r},MAX(E{r},F{r}-0.1)))'], [None, 'num', 'num', 'pct', '0%', '0%'])
    note(ws, 11, "Taux proposé : le taux actuel s'il est réaliste ; sinon le taux réellement atteint, sans baisser de plus de 10 points d'un coup. La colonne G est modifiable.")
    section(ws, 13, f'2. Saisonnalité : poids de chaque mois dans les encaissements {Y}')
    header(ws, 14, 2, ['Mois', f'Encaissé {Y}', 'Coefficient (1 = mois moyen)', 'Lecture'], 30)
    e2 = q('2. Encaissements')
    for i, mo in enumerate(MOIS):
        r = 15 + i
        row_vals(ws, r, 2, [mo, f'={e2}!D{7 + i}', f'=IF(AVERAGE($C$15:$C$25)=0,"",C{r}/AVERAGE($C$15:$C$25))',
                            f'=IF(D{r}="","",IF(D{r}>=1.1,"mois fort",IF(D{r}<=0.9,"mois faible","mois moyen")))'], [None, 'num', '0.00', None])
    note(ws, 27, "Coefficient calculé sur janvier-novembre (décembre incomplet). L'objectif d'un mois fort peut être relevé, celui d'un mois faible allégé, sans changer la règle.")
    widths(ws, {'B': 16, 'C': 18, 'D': 18, 'E': 14, 'F': 16, 'G': 16})

    # ======================= 10. Indicateurs financiers
    ws = SH['10. Indicateurs financiers']
    title(ws, f'INDICATEURS FINANCIERS DU RECOUVREMENT {Y}',
          f"Formules sur les onglets de données · dû reconstitué au 1er de chaque mois ({D1}) · facturation : {D9} · encaissements hors KAP CONSEIL · décembre arrêté au {TD}")
    section(ws, 5, '1. Mois par mois')
    header(ws, 6, 2, ['Mois', 'Dû au début du mois', 'Facturé dans le mois', 'Encaissé dans le mois', 'Dû à la fin du mois', 'DSO (jours)', 'Dû non échu à la fin (≤ 30 j)',
                      'CEI (efficacité du recouvrement)', 'Taux de recouvrement du mois', 'Part du dû > 90 j (fin de mois)', 'Délai moyen de paiement des pièces émises (j)'], 48)
    for i, mo in enumerate(MOIS):
        r = 7 + i
        deb_ = f'DATE({Y},{i + 1},1)'
        fin_ = f'DATE({Y},{i + 2},1)' if i < 11 else f'DATE({Y},12,{T.day + 1})'
        row_vals(ws, r, 2, [mo, f'=SUMIFS({d1("N")},{d1("B")},{deb_})', f'=SUMIFS({d9("H")},{d9("G")},">="&{deb_},{d9("G")},"<"&{fin_})', f'={m1q}!I{6 + i}',
                            f'=SUMIFS({d1("N")},{d1("B")},{fin_})',
                            f'=IFERROR(F{r}/SUMIFS({d9("H")},{d9("G")},">="&EDATE({deb_},-2),{d9("G")},"<"&{fin_})*(({fin_})-EDATE({deb_},-2)),"")',
                            f'=SUMIFS({d1("N")},{d1("B")},{fin_},{d1("J")},"<=30")', f'=IFERROR((C{r}+D{r}-F{r})/(C{r}+D{r}-H{r}),"")',
                            f'=IFERROR(E{r}/(C{r}+D{r}),"")', f'=IFERROR(SUMIFS({d1("N")},{d1("B")},{fin_},{d1("K")},"91+ j")/F{r},"")',
                            f'=IFERROR(AVERAGEIFS({d5("M")},{d5("H")},">="&{deb_},{d5("H")},"<"&{fin_}),"")'],
                 [None, 'num', 'num', 'num', 'num', '0', 'num', 'pct', 'pct', 'pct', '0'])
    note(ws, 19, "DSO = dû à la fin du mois ÷ facturation des 3 derniers mois × nombre de jours de ces 3 mois : jours de facturation restant à encaisser (plus bas = mieux).")
    note(ws, 20, "CEI (Collection Effectiveness Index) = (dû début + facturé − dû fin) ÷ (dû début + facturé − dû non échu fin) : part de ce qui pouvait être encaissé qui l'a été.")
    note(ws, 21, "Le délai de paiement des pièces émises en fin d'année est forcément plus court : beaucoup ne sont pas encore payées.")
    section(ws, 23, "2. Indicateurs de l'année")
    a = 24
    kv = [('Dû au 01/01', '=C7', 'num'), (f'Facturé en {Y}', '=SUM(D7:D18)', 'num'), (f'Encaissé en {Y} (hors KAP CONSEIL)', '=SUM(E7:E18)', 'num'),
          (f'Dû au {TD}', '=F18', 'num'), ('Dû non échu en fin de période (≤ 30 j)', '=H18', 'num'),
          ("CEI de l'année", f'=IFERROR((C{a}+C{a+1}-C{a+3})/(C{a}+C{a+1}-C{a+4}),"")', 'pct'),
          ("Taux de recouvrement de l'année = encaissé ÷ (dû 01/01 + facturé)", f'=IFERROR(C{a+2}/(C{a}+C{a+1}),"")', 'pct'),
          (f'DSO au {TD} (jours)', '=G18', '0'), ("DSO moyen de l'année (jours)", '=AVERAGE(G7:G18)', '0'),
          (f'Chèques impayés en {Y} (nombre)', f'=COUNTIFS({d2("I")},"<0",{d2("B")},">="&DATE({Y},1,1),{d2("G")},"<>"&{KC})', '#,##0'),
          (f'Chèques impayés en {Y} (montant)', f'=-SUMIFS({d2("I")},{d2("I")},"<0",{d2("B")},">="&DATE({Y},1,1),{d2("G")},"<>"&{KC})', 'num'),
          ('… en % des encaissements', f'=IFERROR(C{a+10}/C{a+2},"")', 'pct'),
          ('Part des 10 plus gros débiteurs dans le dû', f"=IFERROR(SUM({q('6. Clients')}!H7:H16)/C{a+3},\"\")", 'pct'),
          ('Part de KAP AUDIT dans le dû', f'=IFERROR(SUMIFS({d3("M")},{d3("B")},"*-KA-*")/C{a+3},"")', 'pct'),
          (f'Part de KAP AUDIT dans les encaissements {Y}', f'=IFERROR(SUMIFS({d2("I")},{d2("G")},"KAP AUDIT",{d2("B")},">="&DATE({Y},1,1))/C{a+2},"")', 'pct')]
    for i, (lbl, f, fm) in enumerate(kv):
        put(ws, a + i, 2, lbl, fill=LAB); put(ws, a + i, 3, f, fm, bold=True)
    section(ws, 23, '3. Provision proposée sur les créances anciennes', col=6)
    header(ws, 24, 6, ['Ancienneté', 'Dû', 'Taux de provision', 'Provision'], 26)
    for j, (lbl, cond, t) in enumerate([('91 à 180 jours', ('>90', '<=180'), 0), ('181 à 365 jours', ('>180', '<=365'), 0.5), ('Plus de 365 jours', ('>365', None), 1)]):
        r = 25 + j
        cnd = f'{d3("I")},"{cond[0]}"' + (f',{d3("I")},"{cond[1]}"' if cond[1] else '')
        row_vals(ws, r, 6, [lbl, f'=SUMIFS({d3("M")},{cnd})', None, f'=G{r}*H{r}'], [None, 'num', None, 'num'])
        put(ws, r, 8, t, '0%', fill=INP)
    put(ws, 28, 6, 'TOTAL', bold=True, fill=TOT); put(ws, 28, 7, '=SUM(G25:G27)', 'num', bold=True, fill=TOT); put(ws, 28, 8, None, fill=TOT); put(ws, 28, 9, '=SUM(I25:I27)', 'num', bold=True, fill=TOT)
    note(ws, 29, "Taux en jaune : exemple à valider par la direction et la comptabilité (pratique courante : 50 % au-delà de 6 mois, 100 % au-delà d'un an).", col=6)
    section(ws, 31, f'4. Modes de paiement {Y}', col=6)
    header(ws, 32, 6, ['Mode', 'Nombre', 'Montant', '% du montant'], 26)
    for j in range(len(md)):
        r = 33 + j
        row_vals(ws, r, 6, [f"={q(D10)}!B{6 + j}", f"={q(D10)}!C{6 + j}", f"={q(D10)}!D{6 + j}", f'=IFERROR(H{r}/SUM($H$33:$H${32 + len(md)}),"")'], [None, '#,##0', 'num', 'pct'])
    section(ws, 41, "5. Ancienneté du dû au 1er de chaque mois (part de chaque tranche)")
    header(ws, 42, 2, ['Mois', '0-45 j', '46-60 j', '61-90 j', '91+ j'], 26)
    for i, mo in enumerate(MOIS):
        r = 43 + i
        row_vals(ws, r, 2, [mo] + [f'=IFERROR(SUMIFS({d1("N")},{d1("B")},DATE({Y},{i + 1},1),{d1("K")},"{t}")/SUMIFS({d1("N")},{d1("B")},DATE({Y},{i + 1},1)),"")'
                                   for t in ('0-45 j', '46-60 j', '61-90 j', '91+ j')], [None, 'pct', 'pct', 'pct', 'pct'])
    widths(ws, {'B': 52, 'C': 16, 'D': 15, 'E': 15, 'F': 18, 'G': 15, 'H': 15, 'I': 15, 'J': 13, 'K': 13, 'L': 14})
    ch = LineChart(); ch.title = 'DSO (jours) mois par mois'; ch.height = 7; ch.width = 16
    ch.add_data(Reference(ws, min_col=7, min_row=6, max_row=18), titles_from_data=True); ch.set_categories(Reference(ws, min_col=2, min_row=7, max_row=18)); ws.add_chart(ch, 'N6')
    ch = BarChart(); ch.type = 'col'; ch.title = 'Facturé et encaissé par mois'; ch.height = 7; ch.width = 16
    ch.add_data(Reference(ws, min_col=4, max_col=5, min_row=6, max_row=18), titles_from_data=True); ch.set_categories(Reference(ws, min_col=2, min_row=7, max_row=18)); ws.add_chart(ch, 'N21')
    ch = BarChart(); ch.type = 'col'; ch.grouping = 'percentStacked'; ch.overlap = 100; ch.title = 'Ancienneté du dû (1er du mois)'; ch.height = 7; ch.width = 16
    ch.add_data(Reference(ws, min_col=3, max_col=6, min_row=42, max_row=54), titles_from_data=True); ch.set_categories(Reference(ws, min_col=2, min_row=43, max_row=54)); ws.add_chart(ch, 'N36')

    # ======================= 11. Encaissements par nature
    ws = SH['11. Encaissements par nature']
    title(ws, f'TOUT CE QUI A ÉTÉ ENCAISSÉ EN {Y}, PAR NATURE', f"Formules sur les onglets {D11}, {D12} et {D13} · arrêté au {TD} · montants nets des chèques impayés")
    section(ws, 5, '1. Honoraires KAP EXPERTISE + KAP AUDIT, par nature de prestation')
    header(ws, 6, 2, ['Nature', f'Encaissé {Y}', '% des honoraires'], 26)
    hn = d['nat'][~d['nat'].kc].groupby('type').v.sum().sort_values(ascending=False)
    types_h = [t for t in hn.index if t != 'Non ventilé'] + (['Non ventilé'] if 'Non ventilé' in hn.index else []) + ['Avances et acomptes (LC-, REG-)', 'Lignes de crédit absentes des règlements']
    for i, t in enumerate(types_h):
        r = 7 + i
        row_vals(ws, r, 2, [t, f'=SUMIFS({d11("G")},{d11("F")},B{r},{d11("E")},"<>"&{KC})', f'=IF($C${7 + len(types_h)}=0,"",C{r}/$C${7 + len(types_h)})'], [None, 'num', 'pct'])
    rt = 7 + len(types_h)
    put(ws, rt, 2, 'TOTAL HONORAIRES', bold=True, fill=TOT); put(ws, rt, 3, f'=SUM(C7:C{rt - 1})', 'num', bold=True, fill=TOT); put(ws, rt, 4, f'=SUM(D7:D{rt - 1})', 'pct', bold=True, fill=TOT)
    note(ws, rt + 1, "Chaque règlement est réparti entre les lignes de prestation de la facture / NH au prorata de leur montant. Audit et CAC sont regroupés.")
    r = rt + 3
    section(ws, r, '2. KAP CONSEIL (suivi à part)')
    put(ws, r + 1, 2, f'Encaissé KAP CONSEIL {Y}', fill=LAB); put(ws, r + 1, 3, f'=SUMIFS({d11("G")},{d11("E")},{KC})', 'num', bold=True); rkc = r + 1
    r = rkc + 2
    section(ws, r, '3. Débours encaissés pour le compte des clients (ressortent vers l\'État, le greffe…)')
    header(ws, r + 1, 2, ['Nature (classement indicatif)', f'Encaissé {Y}', '% des débours'], 26)
    dt_ = list(d['deb'].groupby('type').v.sum().sort_values(ascending=False).index)
    r0 = r + 2
    for i, t in enumerate(dt_):
        rr = r0 + i
        row_vals(ws, rr, 2, [t, f'=SUMIFS({d12("G")},{d12("F")},B{rr})', f'=IF($C${r0 + len(dt_)}=0,"",C{rr}/$C${r0 + len(dt_)})'], [None, 'num', 'pct'])
    rdt = r0 + len(dt_)
    put(ws, rdt, 2, 'TOTAL DÉBOURS', bold=True, fill=TOT); put(ws, rdt, 3, f'=SUM(C{r0}:C{rdt - 1})', 'num', bold=True, fill=TOT); put(ws, rdt, 4, f'=SUM(D{r0}:D{rdt - 1})', 'pct', bold=True, fill=TOT)
    r = rdt + 2
    section(ws, r, '4. Total encaissé toutes natures')
    tt = [('Honoraires KAP EXPERTISE + KAP AUDIT', f'=C{rt}'), ('KAP CONSEIL', f'=C{rkc}'), ('Débours pour le compte des clients', f'=C{rdt}')]
    for i, (lbl, f) in enumerate(tt):
        put(ws, r + 1 + i, 2, lbl, fill=LAB); put(ws, r + 1 + i, 3, f, 'num')
    rto = r + 4
    put(ws, rto, 2, 'TOTAL ENCAISSÉ', bold=True, fill=TOT); put(ws, rto, 3, f'=SUM(C{r + 1}:C{r + 3})', 'num', bold=True, fill=TOT)
    put(ws, rto + 1, 2, 'Chèques impayés déjà déduits', fill=LAB); put(ws, rto + 1, 3, d['rg_neg'], 'num')
    note(ws, rto + 2, "Les débours ne sont pas un revenu de KAP : le recouvrement et ses objectifs portent sur les honoraires. Le total toutes natures montre l'argent réellement reçu.")
    r = rto + 4
    section(ws, r, f'5. Lignes de crédit {Y} (argent reçu avant ou sans facture)')
    lcq = [(f'Lignes de crédit créées en {Y}', f'=COUNTA({d13("B")})', f'=SUM({d13("F")})'),
           ("… présentes dans l'extract des règlements", f'=COUNTIFS({d13("I")},"Oui")', f'=SUMIFS({d13("F")},{d13("I")},"Oui")'),
           ("… absentes de l'extract des règlements (à vérifier en comptabilité)", f'=COUNTIFS({d13("I")},"Non")', f'=SUMIFS({d13("F")},{d13("I")},"Non")'),
           ('Solde encore à imputer sur des factures', f'=COUNTIFS({d13("H")},">0.5")', f'=SUMIFS({d13("H")},{d13("H")},">0.5")')]
    header(ws, r + 1, 2, ['', 'Nombre', 'Montant'], 22)
    for i, (lbl, n_, m_) in enumerate(lcq):
        put(ws, r + 2 + i, 2, lbl, fill=LAB); put(ws, r + 2 + i, 3, n_, '#,##0'); put(ws, r + 2 + i, 4, m_, 'num', bold=True)
    note(ws, r + 6, "Dès qu'une ligne de crédit est imputée dans Guindy, le dû du client baisse d'autant.")
    widths(ws, {'B': 62, 'C': 16, 'D': 16})
    ch = BarChart(); ch.type = 'bar'; ch.title = 'Honoraires encaissés par nature'; ch.height = 9; ch.width = 18
    ch.add_data(Reference(ws, min_col=3, min_row=6, max_row=rt - 1), titles_from_data=True); ch.set_categories(Reference(ws, min_col=2, min_row=7, max_row=rt - 1))
    ch.y_axis.scaling.orientation = 'minMax'; ch.x_axis.scaling.orientation = 'maxMin'; ch.legend = None
    ws.add_chart(ch, 'F6')
    RTOT_NAT = (rt, rkc, rdt, rto)

    # ======================= Méthode
    ws = SH['Méthode']
    title(ws, 'MÉTHODE ET SOURCES')
    lignes = [f"Données : extracts Guindy du {TD} (factures, notes d'honoraires, règlements, lignes de crédit, débours, entrées de caisse), document de suivi des relances, fichier des moratoires, rapports KapFay.",
              "Périmètre du recouvrement : honoraires KAP EXPERTISE et KAP AUDIT. KAP CONSEIL est montré à part. Les débours (impôts, cotisations, droits d'enregistrement payés pour le client) ne sont pas des honoraires : ils figurent seulement dans l'onglet 11.",
              "Objectif mensuel : dû au 1er du mois × taux de la catégorie du client (A 85 %, B 65 %, C 50 %, D 30 %), catégorie selon la plus ancienne pièce due : règle des rapports KPI de Hai.",
              "Janvier à octobre : reconstitution mois par mois à partir des pièces présentes aujourd'hui dans Guindy et des dates de paiement. Novembre et décembre : chiffres officiels des rapports KPI KapFay.",
              "Limite de la reconstitution : les pièces supprimées ou annulées depuis n'apparaissent plus ; le dû et l'objectif reconstitués sont un peu sous-estimés. Contrôle : le dû reconstitué en fin de période est égal au dû officiel.",
              "Notes d'honoraires réglées : Guindy les remplace par une facture définitive ; le paiement, saisi sur la NH, est rattaché à cette facture (pas de double comptage).",
              "Lignes de crédit : celles présentes dans l'extract des lignes de crédit mais absentes de l'extract des règlements sont ajoutées aux encaissements (onglets 11 et D13).",
              "Recouvreuses : chiffres par portefeuille selon la répartition actuelle. Aucun classement n'est établi dans ce bilan.",
              "Toutes les synthèses sont des formules reliées aux onglets de données (D1 à D13), pour que chaque chiffre puisse être vérifié."]
    for i, t in enumerate(lignes):
        c = ws.cell(5 + 2 * i, 2, t); c.font = Font(name=F, size=10); c.alignment = Alignment(wrap_text=True, vertical='top')
        ws.row_dimensions[5 + 2 * i].height = 30
    ws.column_dimensions['B'].width = 120

    # ======================= 0. Synthèse
    ws = S0
    title(ws, f'BILAN DU RECOUVREMENT {Y}', f"KAP Expertise - année {Y} arrêtée au {TD} · hors KAP CONSEIL sauf mention · montants en XOF")
    section(ws, 5, 'CHIFFRES CLÉS')
    e2q = q('2. Encaissements'); a7 = q('7. Actions'); n11 = q('11. Encaissements par nature'); f10 = q('10. Indicateurs financiers')
    kv = [(f"Encaissements d'honoraires {Y}", f'={e2q}!D19', 'num'),
          (f'Encaissements {Y - 1} (année complète)', f'={e2q}!C19', 'num'),
          (f'Progression à période comparable (mars → {Td})', f'={e2q}!F20', 'pct'),
          ('Recouvré sur les objectifs mensuels (cumul)', f'={m1q}!F18', 'num'),
          ('Objectifs mensuels cumulés', f'={m1q}!E18', 'num'),
          ("Taux d'atteinte de l'année", f'={m1q}!G18', 'pct'),
          ('Créances de plus de 90 jours récupérées', f'={m1q}!H18', 'num'),
          ('Dû au 01/01 (reconstitution)', f'=SUM({d4("I")})', 'num'),
          ("… dont récupéré pendant l'année", f'=SUM({d4("J")})', 'num'),
          ('… soit', '=IF(C13=0,"",C14/C13)', 'pct'),
          ('Dû au ' + TD, f'=SUM({d3("M")})', 'num'),
          ('Clients débiteurs au 01/01 qui ont tout réglé', f"={q('6. Clients')}!C25", '#,##0'),
          (f'Factures et NH émises en {Y}', f'=SUM({d5("I")})', 'num'),
          ('… déjà payées', f'=SUM({d5("J")})', 'num'),
          ('… soit', '=IF(C18=0,"",C19/C18)', 'pct'),
          (f'Délai médian de paiement des pièces {Y} soldées (jours)', f'=MEDIAN({d5("M")})', '0'),
          ('CEI (efficacité du recouvrement)', f'={f10}!C29', 'pct'),
          ('DSO en fin de période (jours)', f'={f10}!C31', '0'),
          (f'Courriers de relance envoyés (depuis août)', f'={a7}!C11', '#,##0'),
          ('Moratoires signés', f'={a7}!C14', '#,##0'),
          ('KAP CONSEIL encaissé (à part)', f'={n11}!C{RTOT_NAT[1]}', 'num'),
          ('Débours encaissés pour le compte des clients', f'={n11}!C{RTOT_NAT[2]}', 'num'),
          ('TOTAL ENCAISSÉ TOUTES NATURES', f'={n11}!C{RTOT_NAT[3]}', 'num')]
    for i, (lbl, f, fm) in enumerate(kv):
        r = 6 + i
        tot = lbl.startswith('TOTAL')
        put(ws, r, 2, lbl, fill=TOT if tot else LAB, bold=tot); put(ws, r, 3, f, fm, bold=True, fill=TOT if tot else None)
    section(ws, 5, 'MOIS PAR MOIS', col=5)
    header(ws, 6, 5, ['Mois', 'Objectif', 'Recouvré', 'Taux', 'Encaissé'], 26)
    for i, mo in enumerate(MOIS):
        r = 7 + i
        row_vals(ws, r, 5, [mo, f'={m1q}!E{6 + i}', f'={m1q}!F{6 + i}', f'={m1q}!G{6 + i}', f'={m1q}!I{6 + i}'], [None, 'num', 'num', 'pct', 'num'])
    put(ws, 19, 5, 'TOTAL', bold=True, fill=TOT)
    for j, c in enumerate('EFGI'):
        put(ws, 19, 6 + j, f'={m1q}!{c}18', 'pct' if c == 'G' else 'num', bold=True, fill=TOT)
    section(ws, 31, "CE QU'IL FAUT RETENIR")
    msgs = ["Les encaissements d'honoraires progressent nettement par rapport à l'an dernier, à période comparable.",
            "Près de 90 % du dû du 1er janvier a été récupéré pendant l'année : l'équipe ne se contente pas de suivre les nouvelles factures.",
            "Les créances anciennes (plus de 90 jours), les plus difficiles, ont été récupérées tous les mois, notamment grâce aux moratoires et aux rendez-vous avec la direction.",
            "Le dû restant se concentre sur des clients anciens en catégorie D : c'est là que les décisions de la direction (moratoires, contentieux, provisions) comptent le plus."]
    for i, t in enumerate(msgs):
        c = ws.cell(32 + i, 2, '• ' + t); c.font = Font(name=F, size=10)
    widths(ws, {'B': 52, 'C': 17, 'D': 3, 'E': 12, 'F': 15, 'G': 15, 'H': 9, 'I': 15})
    for w in wb.worksheets:
        w.sheet_view.zoomScale = 90
        if not w.title.startswith('D'):
            w.sheet_view.showGridLines = False
    S0.sheet_properties.tabColor = NAVY
    wb.calculation.fullCalcOnLoad = True
    wb.save(OUT)
    return OUT


# ----------------------------------------------------------------------------------------------- 3. valeurs de la présentation (lues dans le classeur recalculé)
def valeurs(d, RECALC):
    import openpyxl
    Y = d['T'].year
    wb = openpyxl.load_workbook(RECALC, data_only=True)
    v = lambda c: wb['0. Synthèse'][c].value
    MO = ['janv.', 'févr.', 'mars', 'avr.', 'mai', 'juin', 'juil.', 'août', 'sept.', 'oct.', 'nov.', 'déc.']
    e2 = wb['2. Encaissements']; m1 = wb['1. Mois par mois']; pf = wb['3. Portefeuilles']; o9 = wb[f'9. Objectifs {Y + 1}']; pr = wb["8. Prime d'équipe"]
    ac = wb['7. Actions']; fi = wb['10. Indicateurs financiers']; n11 = wb['11. Encaissements par nature']
    F = d['F26']; o = d['o']
    g = F.groupby('type').agg(net=('net', 'sum'), paye=('paye', 'sum'), delai=('delai', 'median')).sort_values('net', ascending=False)
    g['pct'] = g.paye / g.net
    coef = [(MO[i], o9.cell(15 + i, 4).value) for i in range(11)]
    md = {fi.cell(r, 6).value: fi.cell(r, 9).value for r in range(33, 40) if fi.cell(r, 6).value}
    nat = []
    for r in range(7, 40):
        lbl = n11.cell(r, 2).value
        if lbl == 'TOTAL HONORAIRES':
            break
        lab = {'Honoraire': 'Honoraires mensuels', 'VISA FISCAL': 'Visa fiscal', 'PVAGO': 'PV AGO / AGE', 'ETAT 1024': 'États 1024', 'Hebergement': 'Hébergement',
               'Hors Contrat': 'Hors contrat', 'Avances et acomptes (LC-, REG-)': 'Avances et acomptes', 'Lignes de crédit absentes des règlements': 'Lignes de crédit hors règlements'}.get(lbl, lbl)
        nat.append((lab, n11.cell(r, 3).value / 1e6))
    lab_tot = {n11.cell(r, 2).value: n11.cell(r, 3).value for r in range(7, 60) if n11.cell(r, 2).value}
    k = dict(Y=Y, src=f"Source : KapFay, extracts Guindy du {d['T']:%d/%m/%Y}", dT=d['T'].strftime('%d/%m/%Y'),
             enc26=v('C6'), enc25=v('C7'), prog=v('C8'), rec_an=v('C9'), taux_an=v('C11'), r90=v('C12'), s0=v('C13'), rec_s0=v('C14'), pct_s0=v('C15'), du=v('C16'),
             soldes=v('C17'), f26=v('C18'), pct_f26=v('C20'), delai=int(v('C21')), courriers=v('C24'), mora=v('C25'),
             kc=lab_tot.get(f'Encaissé KAP CONSEIL {Y}'), deb=lab_tot.get('TOTAL DÉBOURS'), tot_all=lab_tot.get('TOTAL ENCAISSÉ'),
             lc_solde=lab_tot.get('Solde encore à imputer sur des factures') and n11.cell([r for r in range(7, 70) if n11.cell(r, 2).value == 'Solde encore à imputer sur des factures'][0], 4).value,
             nat_c=[a for a, _ in nat], nat_v=[b for _, b in nat],
             mora_m=ac['C15'].value, c1=ac['C7'].value, c34=(ac['C9'].value or 0) + (ac['C10'].value or 0),
             mois_c=MO, e25=[e2.cell(7 + i, 3).value / 1e6 for i in range(12)], e26=[e2.cell(7 + i, 4).value / 1e6 for i in range(12)],
             obj=[m1.cell(6 + i, 5).value / 1e6 for i in range(12)], rec=[m1.cell(6 + i, 6).value / 1e6 for i in range(12)], r90m=[m1.cell(6 + i, 8).value / 1e6 for i in range(12)],
             types=[(t, x) for t, x in g.head(7).iterrows()],
             pf=[(pf.cell(r, 2).value, dict(enc=pf.cell(r, 6).value, s0=pf.cell(r, 8).value, pct_s0=pf.cell(r, 10).value, r90=pf.cell(r, 7).value)) for r in range(6, 10)],
             du_D=float(o[o.categorie == 'D - Critique'].restant.sum()), p90=wb['4. Balance âgée']['F9'].value, vieux=wb['4. Balance âgée']['C13'].value,
             n_vieux=wb['4. Balance âgée']['C14'].value, top10=float(o.groupby('cc').restant.sum().nlargest(10).sum()),
             p1=pr['C18'].value, p2=pr['C26'].value, p2_t=pr['C21'].value, prime=pr['C27'].value,
             cats=[(o9.cell(r, 2).value, dict(reel=o9.cell(r, 5).value, actuel=o9.cell(r, 6).value, prop=o9.cell(r, 7).value)) for r in range(7, 11)],
             forts=', '.join(a for a, c in coef if c and c >= 1.1), faibles=', '.join(a for a, c in coef if c and c <= 0.9),
             cei=fi['C29'].value, trec=fi['C30'].value, dso=fi['C31'].value, dso_m=fi['C32'].value, imp_n=fi['C33'].value, imp_m=fi['C34'].value, imp=fi['C35'].value,
             ka_du=fi['C37'].value, ka_enc=fi['C38'].value, prov=fi['I28'].value, p_chq=md.get('CHÈQUE', 0), p_vir=md.get('VIREMENT', 0), p_mm=md.get('WAVE', 0) + md.get('OM', 0),
             fac=[fi.cell(7 + i, 4).value / 1e6 for i in range(12)], dso_l=[fi.cell(7 + i, 7).value for i in range(12)],
             ag=[[fi.cell(43 + i, 3 + j).value or 0 for i in range(12)] for j in range(4)])
    return k


# ----------------------------------------------------------------------------------------------- 4. présentation
def deck(k, chemin):
    _pptx()
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.util import Emu, Pt

    def C(h):
        return RGBColor.from_string(h.lstrip('#'))
    DARK, LIGHT, PAPER, CARD, ACC, BLUE, INK, SOFT, SOFTD, HOT = (
        '14213D', 'F7F5F0', 'EDEAE2', 'FCFBF8', 'E07A2E', '2F5D9E', '1B2333', '4A5568', 'C9D3E3', 'C2410C')
    TITRE, TEXTE = 'Segoe UI Semibold', 'Segoe UI'
    px = lambda v: Emu(int(v * 6350))  # 1920 px = 13,333 in

    prs = Presentation()
    prs.slide_width, prs.slide_height = px(1920), px(1080)
    vide = prs.slide_layouts[6]

    def slide(fond, notes=''):
        s = prs.slides.add_slide(vide)
        bg = s.background.fill
        bg.solid()
        bg.fore_color.rgb = C(fond)
        if notes:
            s.notes_slide.notes_text_frame.text = notes
        return s

    def texte(s, x, y, w, h, runs, size=32, color=INK, font=TEXTE, bold=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, spacing=1.1, wrap=True):
        tb = s.shapes.add_textbox(px(x), px(y), px(w), px(h))
        tf = tb.text_frame
        tf.word_wrap = wrap
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = anchor
        paras = runs if isinstance(runs, list) else [runs]
        for i, para in enumerate(paras):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = align
            p.line_spacing = spacing
            for seg in (para if isinstance(para, tuple) else (para,)):
                if isinstance(seg, str):
                    seg = dict(t=seg)
                r_ = p.add_run()
                r_.text = seg['t']
                f = r_.font
                f.size = Pt(seg.get('size', size) * 0.75)
                f.bold = seg.get('bold', bold)
                f.name = seg.get('font', font)
                f.color.rgb = C(seg.get('color', color))
        return tb

    def rect(s, x, y, w, h, fill, line=None, shape=MSO_SHAPE.RECTANGLE):
        r_ = s.shapes.add_shape(shape, px(x), px(y), px(w), px(h))
        r_.fill.solid()
        r_.fill.fore_color.rgb = C(fill)
        if line:
            r_.line.color.rgb = C(line)
        else:
            r_.line.fill.background()
        r_.shadow.inherit = False
        return r_

    def tete(s, eyebrow, titre, dark=False, y=128):
        texte(s, 128, y, 1664, 40, eyebrow.upper(), size=24, color='F0A066' if dark else ACC, bold=True)
        texte(s, 128, y + 46, 1664, 90, titre, size=48, color=LIGHT if dark else DARK, font=TITRE)

    def carte(s, x, y, w, h, num, lbl, top=ACC, numc=DARK, numsize=64):
        rect(s, x, y, w, h, CARD)
        rect(s, x, y, w, 8, top)
        texte(s, x + 36, y + 40, w - 72, 90, num, size=numsize, color=numc, font=TITRE)
        texte(s, x + 36, y + 60 + numsize * 1.4, w - 72, h - 80 - numsize * 1.4, lbl, size=26, color=SOFT)

    def tableau(s, x, y, w, entetes, lignes, largeurs, size=24, droite=(), total=False, rowh=56):
        sh = s.shapes.add_table(len(lignes) + 1, len(entetes), px(x), px(y), px(w), px(rowh * (len(lignes) + 1)))
        tb = sh.table
        tot = sum(largeurs)
        for j, lw in enumerate(largeurs):
            tb.columns[j].width = px(w * lw / tot)
        for i in range(len(lignes) + 1):
            tb.rows[i].height = px(rowh)
            for j in range(len(entetes)):
                c = tb.cell(i, j)
                v = entetes[j] if i == 0 else lignes[i - 1][j]
                c.text = '' if v is None else str(v)
                c.margin_left = c.margin_right = px(14)
                c.vertical_anchor = MSO_ANCHOR.MIDDLE
                c.fill.solid()
                last = total and i == len(lignes)
                c.fill.fore_color.rgb = C(DARK if i == 0 else ('E2DDD1' if last else (CARD if i % 2 else 'F3F0E8')))
                for p in c.text_frame.paragraphs:
                    p.alignment = PP_ALIGN.RIGHT if j in droite else PP_ALIGN.LEFT
                    for r_ in p.runs:
                        r_.font.size = Pt(size * 0.75)
                        r_.font.name = TITRE if (i == 0 or last) else TEXTE
                        r_.font.color.rgb = C(LIGHT if i == 0 else INK)
        return sh

    def pied(s, t, dark=False):
        texte(s, 128, 1000, 1664, 34, t, size=22, color=SOFTD if dark else SOFT)

    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION
    from pptx.enum.dml import MSO_LINE

    def graphe(s, kind, x, y, w, h, cats, series, fmt='0.0', etiquettes=True, legende=False, maxi=None, taille=16):
        """Graphique natif PowerPoint (les données restent modifiables : clic droit > Modifier les données)."""
        cd = CategoryChartData()
        cd.categories = cats
        for nom, vals, _ in series:
            cd.add_series(nom, vals)
        ch = s.shapes.add_chart(kind, px(x), px(y), px(w), px(h), cd).chart
        ch.has_title = False                   # le titre est celui de la diapositive
        ch.font.name, ch.font.size, ch.font.color.rgb = TEXTE, Pt(taille), C(SOFT)
        ch.has_legend = legende
        if legende:
            ch.legend.position = XL_LEGEND_POSITION.BOTTOM
            ch.legend.include_in_layout = False
            ch.legend.font.size = Pt(taille)
        ligne = kind in (XL_CHART_TYPE.LINE, XL_CHART_TYPE.LINE_MARKERS)
        for ser, (_, _, coul) in zip(ch.series, series):
            if ligne:
                ser.smooth = False
                ser.format.line.width = Pt(3)
                ser.format.line.color.rgb = C(coul[0] if isinstance(coul, tuple) else coul)
                if isinstance(coul, tuple):
                    ser.format.line.dash_style = MSO_LINE.DASH
                    ser.format.line.width = Pt(2)
            else:
                ser.format.fill.solid()
                ser.format.fill.fore_color.rgb = C(coul)
        va = ch.value_axis
        va.has_major_gridlines = True
        va.major_gridlines.format.line.color.rgb = C('E2DDD1')
        va.format.line.fill.background()
        va.tick_labels.number_format, va.tick_labels.number_format_is_linked = fmt, False
        va.tick_labels.font.size = Pt(taille - 2)
        if maxi is not None:
            va.maximum_scale = maxi
        va.minimum_scale = 0
        ca = ch.category_axis
        ca.format.line.color.rgb = C('C9C2B3')
        if kind == XL_CHART_TYPE.BAR_CLUSTERED:
            ca.reverse_order = True          # première catégorie en haut
        ca.tick_labels.font.size = Pt(taille - 2)
        if etiquettes and not ligne:
            pl = ch.plots[0]
            pl.has_data_labels = True
            dl = pl.data_labels
            dl.number_format, dl.number_format_is_linked = fmt, False
            dl.font.size, dl.font.bold, dl.font.color.rgb = Pt(taille), True, C(INK)
            dl.position = XL_LABEL_POSITION.OUTSIDE_END
        if not ligne:
            ch.plots[0].gap_width = 60
        return ch

    s = slide(DARK, "Message : l'année est une année de progression nette du recouvrement, portée par le travail de l'équipe sur les créances anciennes.")
    logo = os.path.join(CODE, 'assets', 'kapfay_logo.png')
    if os.path.isfile(logo):
        s.shapes.add_picture(logo, px(1600), px(110), px(192), px(192))
    texte(s, 128, 250, 1664, 40, f"KAP · BILAN DU RECOUVREMENT {k['Y']}", size=24, color='F0A066', bold=True)
    texte(s, 128, 300, 1664, 420, [f"{m(k['enc26'], 0)} encaissés en {k['Y']}.", f"+{pc(k['prog'], 0)} sur {k['Y'] - 1}."], size=80, color=LIGHT, font=TITRE, spacing=1.0)
    texte(s, 128, 820, 1500, 60, "Résultats de l'année, travail de l'équipe et propositions (honoraires hors KAP CONSEIL, à période comparable).", size=36, color=SOFTD)
    pied(s, k['src'], True)

    s = slide(PAPER)
    tete(s, "L'année en quatre chiffres", "Une équipe qui récupère, même le plus difficile")
    cw = (1664 - 3 * 32) / 4
    cs = [(m(k['enc26'], 0), f"d'honoraires encaissés, contre {m(k['enc25'], 0)} l'an dernier", ACC),
          (pc(k['pct_s0'], 0), "du dû au 1er janvier récupéré dans l'année", ACC),
          (m(k['r90'], 0), "de créances de plus de 90 jours récupérées", BLUE),
          (str(k['soldes']), "clients débiteurs au 1er janvier ont tout réglé", BLUE)]
    for i, (a, b, c_) in enumerate(cs):
        carte(s, 128 + i * (cw + 32), 360, cw, 400, a, b, c_, numsize=54)
    texte(s, 128, 810, 1664, 60, f"Sur la facturation de l'année, {pc(k['pct_f26'], 0)} est déjà encaissée, en {k['delai']} jours en médiane.", size=36, color=SOFT)
    pied(s, k['src'])

    s = slide(LIGHT)
    tete(s, "Tout ce qui a été encaissé", f"{m(k['tot_all'], 0)} reçus, dont {m(k['enc26'], 0)} d'honoraires")
    ch_ = graphe(s, XL_CHART_TYPE.BAR_CLUSTERED, 128, 310, 1080, 670, k['nat_c'], [("Honoraires encaissés", k['nat_v'], ACC)], fmt='0" M"', etiquettes=True, taille=13)
    ch_.value_axis.visible = False
    ch_.plots[0].gap_width = 40
    texte(s, 1240, 330, 552, 600, [({'t': 'Toutes natures', 'font': TITRE, 'color': DARK, 'size': 34},), "",
                                   ({'t': m(k['enc26']), 'font': TITRE, 'color': DARK}, ' honoraires'),
                                   ({'t': m(k['kc']), 'font': TITRE, 'color': DARK}, ' KAP CONSEIL'),
                                   ({'t': m(k['deb']), 'font': TITRE, 'color': DARK}, ' débours pour le compte des clients'),
                                   ({'t': '= ' + m(k['tot_all']), 'font': TITRE, 'color': ACC}, ' encaissés'), "",
                                   f"Les débours ne sont pas un revenu : ils repartent vers l'État ou le greffe.",
                                   f"{m(k['lc_solde'])} de lignes de crédit restent à imputer."], size=24, color=SOFT, spacing=1.1)
    pied(s, "Millions XOF · honoraires KAP EXPERTISE + KAP AUDIT répartis selon les lignes de prestation · Audit et CAC regroupés · nets des chèques impayés")

    s = slide(LIGHT)
    tete(s, "Encaissements mois par mois", "Chaque mois bat celui de l'an dernier")
    graphe(s, XL_CHART_TYPE.COLUMN_CLUSTERED, 128, 330, 1664, 600, k['mois_c'], [(str(k['Y'] - 1), k['e25'], SOFTD), (str(k['Y']), k['e26'], ACC)], fmt='0" M"', etiquettes=False, legende=True)
    pied(s, f"Millions XOF · honoraires hors KAP CONSEIL · janvier {k['Y'] - 1} presque vide dans Guindy (démarrage) · décembre arrêté au {k['dT']}")

    s = slide(LIGHT)
    tete(s, "Objectifs mensuels", f"{pc(k['taux_an'], 0)} des objectifs atteints sur l'année")
    graphe(s, XL_CHART_TYPE.COLUMN_CLUSTERED, 128, 330, 1664, 600, k['mois_c'], [('Objectif', k['obj'], SOFTD), ('Recouvré', k['rec'], BLUE)], fmt='0" M"', etiquettes=False, legende=True)
    pied(s, "Objectif = dû au 1er du mois × taux de la catégorie client · janvier à octobre reconstitués, novembre et décembre : rapports KPI KapFay")

    s = slide(PAPER)
    tete(s, "Le stock du 1er janvier", f"{pc(k['pct_s0'], 0)} du dû du 1er janvier récupérés")
    graphe(s, XL_CHART_TYPE.COLUMN_CLUSTERED, 128, 330, 1050, 560, k['mois_c'], [('Créances > 90 j récupérées', k['r90m'], BLUE)], fmt='0.0" M"', etiquettes=False)
    texte(s, 1260, 340, 530, 560, [({'t': m(k['r90']), 'size': 64, 'font': TITRE, 'color': DARK},), "de créances de plus de 90 jours récupérées dans l'année.", "",
                                   "Les dossiers les plus durs : relances, appels, rendez-vous et moratoires."], size=30, color=SOFT)
    pied(s, "Millions XOF par mois · reconstitution à partir des extracts Guindy")

    s = slide(LIGHT)
    tete(s, "La facturation de l'année", f"{pc(k['pct_f26'], 0)} de la facturation déjà encaissée")
    lig = [[t, m(v['net']), pc(v['pct'], 0), f"{int(v['delai'])} j" if v['delai'] == v['delai'] else '–'] for t, v in k['types']]
    lig.append(['Total', m(k['f26']), pc(k['pct_f26'], 0), f"{k['delai']} j"])
    tableau(s, 128, 330, 1664, ['Service', 'Facturé', 'Déjà encaissé', 'Délai médian'], lig, [5, 3, 3, 3], droite=(1, 2, 3), total=True)
    pied(s, "Hors KAP CONSEIL et pièces annulées · délai : de l'émission au solde (0 j : facture définitive émise au paiement de la NH)")

    s = slide(PAPER)
    tete(s, "Indicateurs financiers", "Un recouvrement efficace et des impayés rares")
    cw = (1664 - 3 * 32) / 4
    cs = [(pc(k['cei'], 0), "CEI : part de ce qui pouvait être encaissé dans l'année qui l'a été", ACC),
          (pc(k['trec'], 0), "taux de recouvrement : encaissé ÷ (dû au 1er janvier + facturé)", ACC),
          (f"{k['dso']:.0f} j", f"DSO en fin d'année (moyenne : {k['dso_m']:.0f} j)", BLUE),
          (pc(k['imp'], 1), f"d'impayés : {k['imp_n']} chèques rejetés ({m(k['imp_m'])})", BLUE)]
    for i, (a, b, c_) in enumerate(cs):
        carte(s, 128 + i * (cw + 32), 360, cw, 400, a, b, c_, numsize=58)
    texte(s, 128, 810, 1664, 80, f"Les clients paient surtout par chèque ({pc(k['p_chq'], 0)} des montants), puis par virement ({pc(k['p_vir'], 0)}) ; le mobile money (Wave, OM) pèse {pc(k['p_mm'], 0)}.", size=32, color=SOFT)
    pied(s, "CEI = (dû début + facturé − dû fin) ÷ (dû début + facturé − dû non échu fin) · DSO = dû ÷ facturation des 3 derniers mois × jours")

    s = slide(LIGHT)
    tete(s, "Facturation, encaissements et DSO", "On encaisse au rythme où l'on facture")
    graphe(s, XL_CHART_TYPE.COLUMN_CLUSTERED, 128, 330, 1000, 600, k['mois_c'], [('Facturé', k['fac'], SOFTD), ('Encaissé', k['e26'], ACC)], fmt='0" M"', etiquettes=False, legende=True)
    graphe(s, XL_CHART_TYPE.LINE_MARKERS, 1180, 330, 612, 600, k['mois_c'], [('DSO (jours)', k['dso_l'], BLUE)], fmt='0', etiquettes=False, legende=True)
    pied(s, "Millions XOF · hors KAP CONSEIL · décembre arrêté au " + k['dT'] + " (factures de décembre émises en fin de mois)")

    s = slide(PAPER)
    tete(s, "Où se loge le risque", f"{pc(k['p90'], 0)} du dû a plus de 90 jours en fin d'année")
    graphe(s, XL_CHART_TYPE.COLUMN_STACKED_100, 128, 330, 1050, 600, k['mois_c'],
           [('0-45 j', k['ag'][0], 'C9D3E3'), ('46-60 j', k['ag'][1], '8FA8CF'), ('61-90 j', k['ag'][2], BLUE), ('91+ j', k['ag'][3], HOT)], fmt='0%', etiquettes=False, legende=True)
    carte(s, 1240, 330, 552, 300, pc(k['ka_du'], 0), f"du dû est chez KAP AUDIT, pour {pc(k['ka_enc'], 0)} des encaissements", HOT, numsize=46)
    carte(s, 1240, 660, 552, 300, m(k['prov']), "de provision proposée sur les créances de plus de 6 mois", HOT, numsize=46)
    pied(s, "Ancienneté du dû au 1er de chaque mois (reconstitution) · détail : onglet 10 du fichier Excel")

    s = slide(PAPER)
    tete(s, "Les actions de l'équipe", "Relances, moratoires et rendez-vous direction")
    cw = (1664 - 2 * 32) / 3
    cs = [(str(k['courriers']), f"courriers de relance formels depuis août ({k['c1']} de niveau 1, {k['c34']} de niveau 3 ou 4)", ACC),
          (str(k['mora']), f"moratoires signés, pour {m(k['mora_m'])} de dû mis sous plan de règlement", ACC),
          ('9,6 M', "réglés le 22/12 par EZAL TRADING et WEST AFRICA INVEST après leur rendez-vous avec la direction", BLUE)]
    for i, (a, b, c_) in enumerate(cs):
        carte(s, 128 + i * (cw + 32), 360, cw, 420, a, b, c_, numsize=60)
    texte(s, 128, 830, 1664, 60, "À cela s'ajoutent les appels, mails et visites, qui ne laissent pas de trace dans les tableaux.", size=32, color=SOFT)
    pied(s, "Sources : document de suivi des relances, fichier des moratoires, extracts Guindy")

    s = slide(LIGHT)
    tete(s, "Les portefeuilles", "Plus de 85 % du dû du 1er janvier récupéré")
    lig = [[p_, m(v['enc']), m(v['s0']), pc(v['pct_s0'], 0), m(v['r90'])] for p_, v in k['pf']]
    tableau(s, 128, 330, 1664, ['Portefeuille', 'Encaissé dans l\'année', 'Dû au 1er janvier', 'Part récupérée', 'Créances > 90 j récupérées'], lig, [3, 3, 3, 3, 4],
            droite=(1, 2, 3, 4), rowh=80, size=28)
    texte(s, 128, 780, 1664, 120, "Les portefeuilles n'ont ni la même taille ni la même difficulté : ce tableau décrit le travail de chacune, il ne classe personne.", size=30, color=SOFT)
    pied(s, "Ordre alphabétique · répartition actuelle des clients · hors KAP CONSEIL")

    s = slide(PAPER)
    tete(s, "Ce qui reste à traiter", f"{m(k['du'], 0)} dus, dont {pc(k['p90'], 0)} à plus de 90 jours")
    cw = (1664 - 2 * 32) / 3
    cs = [(m(k['du_D']), "chez des clients en catégorie D : le cœur du sujet pour l'an prochain", HOT),
          (m(k['vieux']), f"de créances de plus d'un an ({k['n_vieux']} pièces) : à examiner pour provision avec la comptabilité", HOT),
          (m(k['top10']), "concentrés chez les 10 plus gros débiteurs", BLUE)]
    for i, (a, b, c_) in enumerate(cs):
        carte(s, 128 + i * (cw + 32), 360, cw, 420, a, b, c_, numsize=60)
    pied(s, "Détail dans le fichier Excel du bilan, onglets 4, 5 et 6")

    s = slide(LIGHT)
    tete(s, "Proposition : une prime de recouvrement d'équipe", f"{m(k['prime'], 0)} pour l'équipe, {m(k['prime'] / 4, 1)} par recouvreuse")
    lig = [['1. Objectifs', f"palier 65 % (atteint : {pc(k['taux_an'], 0)})", m(k['p1'], 1), m(k['p1'] / 4, 2)],
           ['2. Créances > 90 j', f"{pc(k['p2_t'], 2)} de {m(k['r90'])}", m(k['p2'], 1), m(k['p2'] / 4, 2)],
           ['Total (plafonné)', '', m(k['prime'], 1), m(k['prime'] / 4, 2)]]
    tableau(s, 128, 330, 1664, ['Part', 'Base', 'Prime d\'équipe', 'Par recouvreuse'], lig, [4, 5, 3, 3], droite=(2, 3), rowh=80, size=28, total=True)
    texte(s, 128, 740, 1664, 200, [f"Soit {pc(k['prime'] / k['enc26'], 2)} des honoraires encaissés et {pc(k['prime'] / k['r90'], 1)} des créances anciennes récupérées.",
                                   "Même règle pour toutes, à parts égales · versement en janvier sur les chiffres au 31/12."], size=28, color=SOFT, spacing=1.2)
    pied(s, "Paliers et taux modifiables dans l'onglet 8 du fichier Excel · base : paiements réellement reçus, hors débours et KAP CONSEIL")

    s = slide(PAPER)
    tete(s, f"Objectifs {k['Y'] + 1}", "Des taux réalistes et des mois forts identifiés")
    lig = [[c_, pc(v['reel'], 0), pc(v['actuel'], 0), pc(v['prop'], 0)] for c_, v in k['cats']]
    tableau(s, 128, 330, 900, ['Catégorie client', f"Taux réel {k['Y']}", 'Taux actuel', f"Proposé {k['Y'] + 1}"], lig, [4, 3, 3, 3], droite=(1, 2, 3), rowh=72, size=26)
    texte(s, 1100, 340, 690, 520, [({'t': 'Saisonnalité', 'font': TITRE, 'color': DARK, 'size': 36},), f"Mois forts : {k['forts']}.", f"Mois faibles : {k['faibles']}.", "",
                                   "Proposition : garder la règle de calcul, mais moduler l'objectif selon la saison et viser des taux atteignables, pour que l'objectif reste motivant."],
          size=28, color=SOFT)
    pied(s, "Taux réel = part du dû au 1er du mois recouvrée dans le mois, de janvier à octobre (reconstitution)")

    s = slide(DARK)
    tete(s, "Décisions attendues", "Ce que nous proposons à la direction", dark=True)
    pts = [f"Valider la prime de recouvrement d'équipe ({m(k['prime'], 0)}) et sa règle en deux parts.",
           f"Valider les taux d'objectif {k['Y'] + 1} par catégorie et la modulation selon les mois.",
           f"Valider la provision proposée sur les créances anciennes ({m(k['prov'])}).",
           f"Décider du sort des {m(k['vieux'])} de créances de plus d'un an (contentieux ou passage en perte).",
           "Facturer par semestre ou par an les clients qui paient en une fois (8 clients repérés).",
           "Faire payer d'avance les droits d'enregistrement, pour éviter les relances après coup."]
    texte(s, 128, 330, 1664, 620, [f"{i + 1}.  {t}" for i, t in enumerate(pts)], size=28, color=LIGHT, spacing=1.15)
    pied(s, k['src'], True)
    prs.save(chemin)


# ----------------------------------------------------------------------------------------------- 5. recalcul des formules
_PS_EXCEL = r"""
$ErrorActionPreference = 'Stop'
$f = $env:KAPFAY_BILAN
$xl = New-Object -ComObject Excel.Application
try {
  $xl.Visible = $false
  $xl.DisplayAlerts = $false
  $wb = $xl.Workbooks.Open($f, 0, $false)
  if ($wb.ReadOnly) { $wb.Close($false); throw 'Fichier ouvert ailleurs' }
  $xl.CalculateFull()
  $wb.Save()
  $wb.Close($false)
} finally {
  $xl.Quit()
  [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
"""


def _valeurs_presentes(chemin):
    import openpyxl
    try:
        wb = openpyxl.load_workbook(chemin, data_only=True, read_only=True)
        v = wb['0. Synthèse']['C6'].value
        wb.close()
        return isinstance(v, (int, float))
    except Exception:
        return False


def recalculer(chemin, log=print):
    """Fait calculer les formules du classeur. Renvoie le chemin d'un classeur dont les valeurs sont lisibles, ou None.
    1. Excel (Windows, en arrière-plan, sans fenêtre) : le classeur est recalculé et enregistré à sa place ;
    2. sinon LibreOffice s'il est installé (copie recalculée dans un dossier temporaire) ;
    3. sinon les valeurs déjà enregistrées par Excel (classeur ouvert puis enregistré à la main)."""
    if sys.platform.startswith('win'):
        try:
            log('Calcul des formules par Excel…')
            r = subprocess.run(['powershell', '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-Command', _PS_EXCEL],
                               env=dict(os.environ, KAPFAY_BILAN=chemin), capture_output=True, text=True, timeout=600,
                               creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
            if r.returncode != 0:
                logging.warning('Bilan annuel : recalcul Excel impossible : %s', (r.stderr or r.stdout)[-800:])
            elif _valeurs_presentes(chemin):
                return chemin
        except Exception:
            logging.exception('Bilan annuel : recalcul par Excel')
    so = shutil.which('soffice') or next((p for p in (r'C:\Program Files\LibreOffice\program\soffice.exe',
                                                      r'C:\Program Files (x86)\LibreOffice\program\soffice.exe') if os.path.isfile(p)), None)
    if so:
        try:
            log('Calcul des formules par LibreOffice…')
            dd = tempfile.mkdtemp(prefix='kapfay_bilan_')
            subprocess.run([so, '--headless', '--convert-to', 'xlsx', '--outdir', dd, chemin], capture_output=True, timeout=600,
                           creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
            out = os.path.join(dd, os.path.basename(chemin))
            if os.path.isfile(out) and _valeurs_presentes(out):
                return out
        except Exception:
            logging.exception('Bilan annuel : recalcul par LibreOffice')
    return chemin if _valeurs_presentes(chemin) else None


# ----------------------------------------------------------------------------------------------- 6. génération (en arrière-plan)
ETAT_BILAN = dict(en_cours=False, etape='', erreur=None, msg=None, debut=None)
_VERROU = threading.Lock()
RESULTAT = os.path.join(REC, 'bilan_annuel.json')


def dernier():
    try:
        with open(RESULTAT, encoding='utf-8') as h:
            return json.load(h)
    except Exception:
        return None


def _libre(chemin):
    """Chemin de sortie utilisable même si l'ancien fichier est ouvert dans Excel ou PowerPoint."""
    try:
        if os.path.exists(chemin):
            os.remove(chemin)
        return chemin
    except PermissionError:
        b, e = os.path.splitext(chemin)
        return f"{b} ({dt.datetime.now():%Hh%M}){e}"


def _etape(t):
    ETAT_BILAN['etape'] = t
    logging.info('Bilan annuel : %s', t)


def _presentation(d, xlsx):
    _etape('Calcul des formules du classeur…')
    lu = recalculer(xlsx, _etape)
    if not lu:
        raise RuntimeError("Les formules de l'Excel n'ont pas pu être calculées automatiquement. Ouvre le fichier Excel du bilan, "
                           "enregistre-le (Ctrl+S) et ferme-le, puis clique « Refaire la présentation depuis l'Excel ».")
    _etape('Construction de la présentation…')
    k = valeurs(d, lu)
    Y, T = d['T'].year, d['T']
    pptx = _libre(os.path.join(SORTIES, f"Bilan recouvrement {Y} - direction (au {T:%d-%m-%Y}).pptx"))
    deck(k, pptx)
    return pptx


def _tache(seulement_presentation=False):
    try:
        os.makedirs(SORTIES, exist_ok=True)
        if seulement_presentation:
            res = dernier()
            if not res or not os.path.isfile(res.get('xlsx', '')) or not os.path.isfile(DONNEES_BILAN):
                raise RuntimeError("Aucun bilan à reprendre : génère d'abord le bilan annuel.")
            with open(DONNEES_BILAN, 'rb') as h:
                d = pickle.load(h)
            xlsx = res['xlsx']
        else:
            _etape('Lecture des extracts et reconstitution des 12 mois (1 à 2 minutes)…')
            d = preparer(_etape)
            with open(DONNEES_BILAN, 'wb') as h:
                pickle.dump(d, h)
            Y, T = d['T'].year, d['T']
            _etape("Écriture de l'Excel…")
            xlsx = ecrire_excel(d, _libre(os.path.join(SORTIES, f"Bilan recouvrement {Y} (au {T:%d-%m-%Y}).xlsx")))
            res = dict(xlsx=xlsx, annee=Y, date=T.strftime('%d/%m/%Y'), extract=pd.Timestamp(d.get('T_extract', T)).strftime('%d/%m/%Y'))
            res['pptx'] = None
            with open(RESULTAT, 'w', encoding='utf-8') as h:
                json.dump(res, h, ensure_ascii=False)
        try:
            res['pptx'] = _presentation(d, xlsx)
            ETAT_BILAN['msg'] = 'Bilan annuel prêt : Excel et présentation dans recouvrement\\sorties\\Bilan annuel.'
        except Exception as e:
            logging.exception('Bilan annuel : présentation')
            ETAT_BILAN['erreur'] = f"L'Excel est prêt, mais pas la présentation : {e}"
        res['genere'] = dt.datetime.now().strftime('%d/%m/%Y %H:%M')
        with open(RESULTAT, 'w', encoding='utf-8') as h:
            json.dump(res, h, ensure_ascii=False)
    except Exception as e:
        logging.exception('Bilan annuel')
        ETAT_BILAN['erreur'] = f'Bilan annuel impossible : {e}'
    finally:
        ETAT_BILAN['en_cours'] = False
        ETAT_BILAN['etape'] = ''


def lancer(seulement_presentation=False):
    with _VERROU:
        if ETAT_BILAN['en_cours']:
            return False
        ETAT_BILAN.update(en_cours=True, erreur=None, msg=None, debut=dt.datetime.now().strftime('%H:%M'),
                          etape='Démarrage…')
    threading.Thread(target=_tache, args=(seulement_presentation,), daemon=True).start()
    return True


# ----------------------------------------------------------------------------------------------- 7. page
PAGE = r"""{% extends 'base' %}{% block contenu %}
<h2>Bilan annuel du recouvrement</h2>
<p class="sous">Un Excel détaillé (style des rapports de Hai, formules reliées aux données) et une présentation pour toute la direction :
encaissements de l'année par nature, mois par mois, portefeuilles sans classement, balance âgée, indicateurs financiers, prime d'équipe et objectifs de l'an prochain.</p>
{% if etat.en_cours %}<meta http-equiv="refresh" content="4">
<div class="msg">⏳ Bilan en cours (lancé à {{ etat.debut }}) : {{ etat.etape }}<br><span class="petit">Tu peux continuer à utiliser KapFay ; cette page se met à jour toute seule.</span></div>
{% endif %}
{% if etat.msg %}<div class="msg">{{ etat.msg }}</div>{% endif %}{% if etat.erreur %}<div class="err" style="white-space:pre-wrap">{{ etat.erreur }}</div>{% endif %}
<div class="cartes">
 <form method="post" action="{{ url_for('bilan_generer') }}" style="display:flex"><button type="submit" class="carte" {{ 'disabled' if etat.en_cours }} style="min-width:330px;text-align:left;cursor:pointer;border:1px solid var(--bord);background:#fff;color:inherit;font:inherit">
 <span>Avec les extracts du dossier données</span><b style="font-size:16px">📘 Générer le bilan annuel</b><span>Excel + présentation, 1 à 3 minutes</span></button></form>
 {% if res %}<form method="post" action="{{ url_for('bilan_presentation') }}" style="display:flex"><button type="submit" class="carte" {{ 'disabled' if etat.en_cours }} style="min-width:330px;text-align:left;cursor:pointer;border:1px solid var(--bord);background:#fff;color:inherit;font:inherit">
 <span>Après une modification dans l'Excel (prime, objectifs…)</span><b style="font-size:16px">🔁 Refaire la présentation depuis l'Excel</b><span>Ferme d'abord le fichier Excel</span></button></form>{% endif %}
</div>
{% if res %}
<h3>Dernier bilan <span class="petit">(données au {{ res.date }}{% if res.extract and res.extract != res.date %}, extracts du {{ res.extract }}{% endif %} · généré le {{ res.genere or '…' }})</span></h3>
<div class="cartes">
 <a class="carte n1" style="min-width:330px" href="{{ url_for('bilan_ouvrir', quoi='xlsx') }}"><span>Détail et formules</span><b style="font-size:16px">📗 {{ res.xlsx_nom }}</b><span>Cases jaunes modifiables (prime, objectifs)</span></a>
 {% if res.pptx %}<a class="carte" style="min-width:330px" href="{{ url_for('bilan_ouvrir', quoi='pptx') }}"><span>Pour la direction</span><b style="font-size:16px">📊 {{ res.pptx_nom }}</b><span>Ouvre dans PowerPoint</span></a>{% endif %}
</div>
<p class="petit">Les fichiers sont dans recouvrement\sorties\Bilan annuel. Pour l'année complète, mets à jour les extracts Guindy au 31/12 puis génère à nouveau.
Avec des extracts des premiers jours de janvier, le bilan est arrêté au 31/12 de l'année écoulée.</p>
{% endif %}
{% endblock %}"""


def installer(app, rendre, m_=None, ETAT=None):
    app.jinja_loader.mapping['bilan'] = PAGE
    app.jinja_env.globals['bilan_actif'] = True

    def res_():
        r = dernier()
        if r:
            r['xlsx_nom'] = os.path.basename(r.get('xlsx') or '')
            r['pptx_nom'] = os.path.basename(r.get('pptx') or '')
        return r

    @app.route('/bilan')
    def bilan():
        return rendre('bilan', titre='Bilan annuel', page='bilan', etat=ETAT_BILAN, res=res_())

    @app.route('/bilan/generer', methods=['POST'])
    def bilan_generer():
        lancer(False)
        return redirect(url_for('bilan'))

    @app.route('/bilan/presentation', methods=['POST'])
    def bilan_presentation():
        lancer(True)
        return redirect(url_for('bilan'))

    @app.route('/bilan/ouvrir/<quoi>')
    def bilan_ouvrir(quoi):
        r = dernier() or {}
        f = r.get('xlsx' if quoi == 'xlsx' else 'pptx')
        if not f or not os.path.isfile(f):
            ETAT_BILAN['erreur'] = 'Fichier introuvable : génère à nouveau le bilan.'
            return redirect(url_for('bilan'))
        if sys.platform.startswith('win'):
            try:
                os.startfile(f)          # ouvre dans Excel / PowerPoint
                return redirect(url_for('bilan'))
            except Exception:
                logging.exception('Bilan annuel : ouverture')
        return send_file(f, as_attachment=True)
