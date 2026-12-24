# -*- coding: utf-8 -*-
"""Mise à jour des 3 tableaux de recouvrement à partir des extracts Guindy.

Dossiers (à côté du dossier 'programme') :
  donnees/     extracts Guindy du jour (factures, prestationventeservices, prestationnotehonoraires, reglements,
               et si possible paiementfactures + soldes NH) + suivi des relances (Suivi_Letter_Relance)
  ouverture/   rapport de recouvrement qui sert de stock d'ouverture de la période (objectif)
  historique/  rapports de recouvrement précédents (comparaison avec le dernier) - alimenté automatiquement
  sorties/     les 3 fichiers générés
"""
import os, sys, glob, shutil, traceback
import pandas as pd

from kapfay_chemins import ICI, CODE  # ICI = dossier de travail (données), CODE = fichiers de l'application
BASE = os.path.dirname(ICI)
sys.path.insert(0, CODE)
import rec_moteur as M
import rec_rapport as rapport, rec_flux as flux, rec_kpi as kpi
from rec_relances import lire_relances, trouver_suivi


def log(x=''):
    print(x, flush=True)


def dernier_rapport(dossier, avant=None, exclure=None):
    best = None
    for p in glob.glob(os.path.join(dossier, '*.xlsx')):
        if os.path.basename(p).startswith('~$'):
            continue
        d = M.date_rapport_fichier(p)
        if d is None or (avant is not None and d >= avant) or (exclure and os.path.abspath(p) == os.path.abspath(exclure)):
            continue
        if best is None or d > best[0]:
            best = (d, p)
    return best


def main(base=None, chemins=None, suivi=None, log=log, comparer=None):
    """base : dossier de l'outil (parametres, ouverture, historique, sorties) ; chemins : liste d'extracts
    (sinon le dossier base/donnees) ; suivi : chemin du Suivi_Letter_Relance (sinon cherché dans donnees)."""
    BASE_ = base or BASE
    return _main(BASE_, chemins, suivi, log, comparer)


def _main(BASE, chemins, suivi, log, comparer=None):
    log('=' * 70)
    log('  MISE À JOUR DU RECOUVREMENT KAP')
    log('=' * 70)
    prm = M.Params(os.path.join(BASE, 'parametres_recouvrement.xlsx'))
    log(f'Paramètres lus : début de période {M.fmt_d(prm.debut)}, {len(prm.rep)} clients dans la répartition.')
    log('\nExtracts trouvés dans "donnees" :')
    with M.VERROU_EXTRACTS:
        ex = M.charger_extracts(chemins or os.path.join(BASE, 'donnees'), log)
    for k in ('factures', 'prest_fact', 'prest_nh'):
        if k not in ex:
            raise SystemExit(f"\n!! Extract manquant : {k}. Déposez-le dans le dossier 'donnees' puis relancez.")
    if 'reglements' not in ex and 'paiements' not in ex:
        raise SystemExit("\n!! Il faut l'extract des règlements (ou paiementfactures) dans 'donnees'.")
    T = ex['factures_date']
    TD = T.strftime('%d-%m-%Y')
    log(f'\nDate de situation : {M.fmt_d(T)}')
    pay = M.paiements(ex)
    adv = M.avances(ex)
    adv = completer_avances(adv, prm.debut, T, log)
    log(f"Paiements : source {pay.attrs['source']} ({len(pay)} lignes).")
    ouv = dernier_rapport(os.path.join(BASE, 'ouverture'))
    if ouv is None:
        raise SystemExit("\n!! Aucun rapport d'ouverture dans le dossier 'ouverture'.")
    O, dO = M.lire_rapport(ouv[1])
    log(f"Stock d'ouverture : {os.path.basename(ouv[1])} ({len(O)} factures / NH, {O['Reste dû (XOF)'].sum():,.0f} XOF)".replace(',', ' '))
    if T < prm.debut:
        raise SystemExit(f"\n!! Les extracts ({M.fmt_d(T)}) sont antérieurs au début de période ({M.fmt_d(prm.debut)}).")
    prev = dernier_rapport(os.path.join(BASE, 'historique'), avant=T)
    if comparer:   # date de comparaison choisie (ex. il y a une semaine) : le dernier rapport à cette date ou avant
        try:
            c_ = pd.Timestamp(comparer)
            p2 = dernier_rapport(os.path.join(BASE, 'historique'), avant=min(c_ + pd.Timedelta(days=1), T))
            if p2 is not None:
                prev = p2
            else:
                log(f"Aucun rapport au {M.fmt_d(c_)} ou avant : comparaison avec le rapport précédent.")
        except Exception:
            log(f"Date de comparaison illisible ({comparer}) : comparaison avec le rapport précédent.")
    if prev is not None:
        PV, dP = M.lire_rapport(prev[1])
        dP = prev[0]
        log(f'Rapport précédent (comparaison) : {os.path.basename(prev[1])}')
    else:
        PV, dP = O, dO
    rel = lire_relances(os.path.join(BASE, 'donnees'), prm.debut, T, log, chemin=suivi)
    S = M.situation(ex, prm, pay, T, ref=(PV['Reste dû (XOF)'], dP))
    sources = [('Factures', ex['factures_fichier']), ("Notes d'honoraires", ex.get('nh_soldes_fichier') or ex['prest_nh_fichier']),
               ('Prestations factures', ex['prest_fact_fichier']), ("Prestations notes d'honoraires", ex['prest_nh_fichier'])]
    sources.append(('Paiements', ex.get('paiements_fichier') or ex.get('reglements_fichier')))
    out = os.path.join(BASE, 'sorties')
    os.makedirs(out, exist_ok=True)
    f_rap = os.path.join(out, f'Rapport recouvrement - {TD}.xlsx')
    log('Calcul des flux de la période...')
    R = M.periode(S, O, prm, pay, prm.debut, T, adv, date_ouverture=dO if dO is not None else M.date_rapport_fichier(ouv[1]))
    # objectif : dû × taux de la catégorie, sauf moratoire signé = échéances du mois (règle de la direction)
    import rec_objectif as RO
    mora = RO.mensualites(prm.debut)
    Pm = R['P']
    ouv_ = Pm.ouverture.astype(bool)
    ob_, ta_ = RO.objectif_lignes(Pm[ouv_], prm.taux_cat, mora)
    Pm['obj'], Pm['taux_obj'] = 0.0, 0.0
    Pm.loc[ouv_, 'obj'], Pm.loc[ouv_, 'taux_obj'] = ob_.values, ta_.values
    codes_ = set(Pm[ouv_].cc.astype(str).str.upper())
    R['mora'] = {c: v for c, v in mora.items() if c in codes_}
    if R['mora']:
        log(f"Moratoires signés : {len(R['mora'])} client(s), objectif = échéances du mois ({sum(v['montant'] for v in R['mora'].values()):,.0f} XOF)".replace(',', ' '))
    log('\nCalcul du rapport de recouvrement...')
    rapport.ecrire(f_rap, S, prm, PV, dP, sources, rel, periode=R['P'])
    du = float(S['pieces'].restant.sum())
    log(f"  Dû au {M.fmt_d(T)} : {du:,.0f} XOF - {len(S['pieces'])} factures / NH - {len(S['anomalies'])} anomalie(s)".replace(',', ' '))
    os.makedirs(os.path.join(BASE, 'historique'), exist_ok=True)
    shutil.copy(f_rap, os.path.join(BASE, 'historique', os.path.basename(f_rap)))
    R['source_paiements'] = ex.get('paiements_fichier') or ex.get('reglements_fichier')
    try:
        kc = M.lire(ouv[1], sheet_name='KAP CONSEIL (à part)', header=4)
        kc = kc[kc.iloc[:, 4].astype(str).str.match(r'^(FACT|NH)-')]
        R['conseil_ouverture'] = (len(kc), float(pd.to_numeric(kc.iloc[:, 11], errors='coerce').sum()))
    except Exception:
        pass
    ctrl = R['P'].controle.abs().sum()
    DDs, TDs = prm.debut.strftime('%d-%m'), T.strftime('%d-%m-%Y')
    f_flux = os.path.join(out, f'Rapport flux recouvrement {DDs} au {TDs}.xlsx')
    f_kpi = os.path.join(out, f'KPI recouvrement - objectif {DDs} vs realise au {TDs} RANK.xlsx')
    flux.ecrire(f_flux, R, prm, du, len(S['pieces']), os.path.basename(f_rap), os.path.basename(ouv[1]), sources, rel.get('texte'))
    kpi.ecrire(f_kpi, R, prm, os.path.basename(ouv[1]), rel.get('texte'))
    P = R['P']
    log(f"  Encaissé sur la période : {P.enc.sum():,.0f} XOF (dont stock d'ouverture {P[P.ouverture].enc.sum():,.0f})".replace(',', ' '))
    log(f"  Contrôle du tableau de passage : {'OK' if ctrl < 1 else 'ÉCART ' + str(ctrl)}")
    log('\nFichiers créés dans "sorties" :')
    for f in (f_rap, f_flux, f_kpi):
        log('  - ' + os.path.basename(f))
    log('\nTerminé.')
    O_ = P[P.ouverture]
    obj = O_.obj.groupby(O_.pic0).sum()
    rec = O_.groupby('pic0').enc.sum()
    res = []
    for p_ in M.PICS:
        o_, r_ = float(obj.get(p_, 0)), float(rec.get(p_, 0))
        res.append(dict(pic=p_, objectif=o_, recouvre=r_, taux=r_ / o_ if o_ else None, ratio=r_ / rec.sum() if rec.sum() else None))
    for x in res:
        x['rank'] = (x['taux'] or 0) * (x['ratio'] or 0)
    for i, x in enumerate(sorted(res, key=lambda z: -z['rank'])):
        x['classement'] = i + 1
    try:
        evol = evolution(S, PV, dP, pay, prm, T, adv, base=BASE)
    except Exception as e:
        log(f"Évolution depuis le rapport de comparaison non calculée : {e}")
        evol = None
    return dict(date=T, debut=prm.debut, fichiers=[f_rap, f_flux, f_kpi], du=du, encaisse=float(P.enc.sum()), evol=evol,
                encaisse_stock=float(sum(x['recouvre'] for x in res)), objectif=float(sum(x['objectif'] for x in res)), kpi=res,   # = total du fichier KPI relances=len(rel.get('table', [])) if rel else 0,
                anomalies=len(S['anomalies']), _R=R, _S=S, _prm=prm, _rel=rel)



def completer_avances(adv, debut, T, log=print):
    """Ajoute les lignes de crédit (extract « Lignes de crédit ») reçues dans la période mais absentes de l'extract des
    règlements (ex. LC créée après l'export des règlements) : c'est de l'argent reçu, imputable sur les factures du client."""
    try:
        import kapfay_credits as K
        lc = K.lire()
    except Exception:
        lc = None
    if lc is None or not len(lc):
        return adv
    deja = set(adv.piece.astype(str)) if len(adv) else set()
    x = lc[(lc.date >= debut) & (lc.date <= T) & (lc.montant > 0) & ~lc.lc.isin(deja) & ~lc.lc.str.startswith('LC-AVR')]
    if not len(x):
        return adv
    log(f"Lignes de crédit reçues dans la période et absentes des règlements : {', '.join(x.lc)} ({x.montant.sum():,.0f} XOF)".replace(',', ' '))
    add = pd.DataFrame({'piece': x.lc.values, 'd': x.date.values, 'montant': x.montant.astype(float).values, 'cc': x.cc.values,
                        'client_nom': x.client.values, 'type': 'Ligne de crédit', 'cb': 'Ligne de crédit', 'reg': x.lc.values,
                        'ref': 'Extract lignes de crédit', 'canal': 'Ligne de crédit'})
    return pd.concat([adv, add[[c for c in adv.columns if c in add.columns] or add.columns]], ignore_index=True) if len(adv) else add


def evolution(S, PV, dP, pay, prm, T, adv=None, base=None):
    """Évolution par recouvreuse entre le rapport de comparaison (date dP) et T, hors KAP CONSEIL :
    dû avant / dû maintenant, nouvelles factures et encaissements datés entre les deux dates."""
    if dP is None:
        return None
    dP = pd.Timestamp(dP)
    D = S['docs']
    conseil = set(D.loc[D.conseil.astype(bool), 'code']) if 'conseil' in D else set()
    o = S['pieces']
    pv = PV[~PV['N° facture'].isin(conseil)]
    col_pic = 'Responsable (PIC)' if 'Responsable (PIC)' in pv else None
    # dû avant rangé selon la répartition ACTUELLE (comme le dû après) : un client changé de portefeuille
    # entre les deux dates ne crée pas de faux écart chez l'une et l'autre recouvreuse
    if 'Code client' in pv:
        pic_av = pv['Code client'].astype(str).str.strip().map(prm.pic)
        if col_pic:
            pic_av = pic_av.fillna(pv[col_pic].astype(str).str.upper())
        du_av = pv.groupby(pic_av.fillna(M.NA))['Reste dû (XOF)'].sum()
    else:
        du_av = pv.groupby(pv[col_pic].astype(str).str.upper())['Reste dû (XOF)'].sum() if col_pic else pd.Series(dtype=float)
    du_ap = o.groupby('pic').restant.sum()
    p = pay[(pay.d > dP) & (pay.d <= T) & ~pay.piece.isin(conseil)].copy()
    p = p[~p.piece.astype(str).str.contains(r'-KC-', regex=True)]
    p['pic'] = p.cc_reg.map(prm.pic)
    enc = p.groupby('pic').montant.sum()
    if adv is not None and len(adv):   # avances / acomptes / lignes de crédit reçus entre les deux dates (argent reçu)
        a = adv[(adv.d > dP) & (adv.d <= T)].copy()
        cc_kc = set(D.groupby('cc').conseil.apply(lambda v: bool(v.astype(bool).all())).loc[lambda v: v].index) if 'conseil' in D else set()
        a = a[~a.cc.astype(str).str.strip().isin(cc_kc)]   # client uniquement KAP CONSEIL (ex. avance d'un client facturé seulement par KAP CONSEIL) : hors périmètre
        a['pic'] = a.cc.astype(str).str.strip().map(prm.pic)
        enc = enc.add(a.groupby('pic').montant.sum(), fill_value=0)
    nv = D[(D.date > dP) & (D.date <= T) & ~D.conseil.astype(bool) & ~D.annulee.astype(bool)
           & D.etat.isin(['Payé', 'Non payé', 'Partiellement payé'])].copy()
    # une facture définitive remplace une NH réglée : ce n'est pas une nouvelle facturation si la NH existait déjà
    # au rapport de comparaison (dans le dû, ou émise avant cette date)
    if 'nh_liee' in nv:
        nh_avant = set(PV['N° facture'].astype(str))
        try:
            dn_ = pd.read_csv(os.path.join(base or BASE, 'dates_nh.csv'), parse_dates=['date'])
            nh_avant |= set(dn_.loc[dn_.date <= dP, 'code'].astype(str))
        except Exception:
            pass
        nv = nv[~((nv.source == 'Facture') & nv.nh_liee.notna() & nv.nh_liee.astype(str).isin(nh_avant))]
    nv['net'] = nv.ttc - nv.reduc
    nv['pic'] = nv.cc.map(prm.pic)
    fac = nv.groupby('pic').net.sum()
    lignes = []
    for p_ in list(M.PICS) + [M.NA]:
        x = dict(pic=p_, du_avant=float(du_av.get(p_, 0)), du_apres=float(du_ap.get(p_, 0)),
                 facture=float(fac.get(p_, 0)), encaisse=float(enc.get(p_, 0)))
        x['variation'] = x['du_apres'] - x['du_avant']
        x['autres'] = x['variation'] - x['facture'] + x['encaisse']   # avoirs, paiements saisis en retard, révisions, transferts
        if p_ == M.NA and not any(abs(v) > 0.5 for k, v in x.items() if k != 'pic'):
            continue
        lignes.append(x)
    tot = {k: sum(l[k] for l in lignes) for k in ('du_avant', 'du_apres', 'facture', 'encaisse', 'variation', 'autres')}
    return dict(date_ref=dP.strftime('%d/%m/%Y'), date=T.strftime('%d/%m/%Y'), jours=int((T - dP).days), lignes=lignes, total=tot)

if __name__ == '__main__':
    try:
        main()
    except SystemExit as e:
        log(str(e))
    except PermissionError as e:
        log(f"\n!! Fichier ouvert dans Excel ? Fermez-le puis relancez.\n   ({e})")
    except Exception:
        log('\n!! Erreur inattendue :')
        traceback.print_exc()
