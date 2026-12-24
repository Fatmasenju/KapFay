# -*- coding: utf-8 -*-
"""KapFay — présentation « Point recouvrement » pour la direction (PowerPoint).

Les chiffres viennent de la dernière mise à jour des rapports (recouvrement/situation.pkl,
écrit par kapfay_rapports). Ce que les chiffres ne disent pas — statut des dossiers,
actions, décisions — se saisit sur la page /presentation et est gardé dans
recouvrement/presentation.json.
Branché par kapfay_rapports.installer : kapfay_presentation.installer(app, rendre).
"""
import datetime as dt
import json
import re
import logging
import os
import pickle
import subprocess
import sys

import numpy as np
import pandas as pd
from flask import redirect, request, send_file, url_for

from kapfay_chemins import ICI, CODE  # ICI = dossier de travail (données), CODE = fichiers de l'application
REC = os.path.join(ICI, 'recouvrement')
SORTIES = os.path.join(REC, 'sorties')
SITUATION = os.path.join(REC, 'situation.pkl')
SAISIE = os.path.join(REC, 'presentation.json')

STATUTS = ['En moratoire', 'Paiement attendu', 'Promesses non tenues', 'Rendez-vous direction',
           'Décision de la direction', 'Contentieux', 'Dissolution', 'Rupture de collaboration', 'Autre']
HORS_PERIMETRE = ('Contentieux', 'Dissolution', 'Rupture de collaboration')
TRANCHES = ['0-45 j', '46-60 j', '61-90 j', '91+ j']
LIB_TR = {'0-45 j': '0-45 jours', '46-60 j': '46-60 jours', '61-90 j': '61-90 jours', '91+ j': 'Plus de 90 jours'}

# Saisie de départ vide : les statuts, actions et décisions sont saisis sur la page Présentation
# et gardés dans recouvrement/presentation.json (jamais publié).
DEFAUT = {'statuts': [], 'actions': '', 'decisions': '', 'prochain_point': ''}


# ----------------------------------------------------------------------------------------------- données
def sauver_situation(r, E=None, syn=None):
    """Appelé après chaque mise à jour des rapports : garde ce qu'il faut pour la présentation."""
    R, S, prm, rel = r['_R'], r['_S'], r['_prm'], r.get('_rel') or {}
    snap = dict(date=r['date'], debut=r['debut'], objectif=float(r['objectif']), encaisse_stock=float(r['encaisse_stock']),
                P=R['P'], E=R['E'], pieces=S['pieces'], syn=syn, rel=rel.get('tout'), taux_cat=getattr(prm, 'taux_cat', None),
                mora=R.get('mora') or {})
    with open(SITUATION, 'wb') as h:
        pickle.dump(snap, h)


def charger_situation():
    if not os.path.isfile(SITUATION):
        return None
    with open(SITUATION, 'rb') as h:
        return pickle.load(h)


def charger_saisie():
    d = json.loads(json.dumps(DEFAUT))
    if os.path.isfile(SAISIE):
        try:
            with open(SAISIE, encoding='utf-8') as h:
                d.update(json.load(h))
        except Exception:
            logging.exception('presentation.json illisible')
    return d


def sauver_saisie(d):
    with open(SAISIE, 'w', encoding='utf-8') as h:
        json.dump(d, h, ensure_ascii=False, indent=1)


def clients_table(o):
    import rec_moteur as M
    return M.clients({'pieces': o})


def nom_court(s):
    s = str(s).strip()
    for x in (' SARL', ' SUARL', ' SA', '- Sarl', ' Sarl'):
        if s.upper().endswith(x.upper()):
            s = s[: -len(x)].strip(' -')
    if '/' in s:  # « PRÉNOM NOM/ NOM COMMERCIAL » → « NOM COMMERCIAL »
        s = s.split('/')[-1].strip()
    return s.title() if s.isupper() else s


def plans_actifs():
    """Codes clients qui ont un plan signé (fichier Excel des moratoires ou KapFay). None si illisible."""
    try:
        import kapfay_dossiers as KD
        return {str(c).upper() for c, x in KD.tous().items() if KD.plan_actif(x)}
    except Exception:
        logging.exception('Plans de moratoire')
        return None


_NOMS = {}


def nom_client(cc, C=None, P=None):
    """Nom lisible d'un client, même s'il ne doit plus rien (sinon la slide montrerait son code)."""
    if C is not None and cc in C.index:
        return nom_court(C.at[cc, 'client'])
    if P is not None and (P.cc == cc).any():
        return nom_court(P[P.cc == cc].client.iloc[0])
    if not _NOMS:
        try:
            import kapfay_dossiers as KD
            for c, x in KD.tous().items():
                if x.get('nom'):
                    _NOMS[str(c).upper()] = x['nom']
            import openpyxl
            wb = openpyxl.load_workbook(KD.chemin_xl(), read_only=True, data_only=True)
            if 'Clients' in wb.sheetnames:
                for r in wb['Clients'].iter_rows(min_row=2, values_only=True):
                    if r and r[0] and len(r) > 1 and r[1]:
                        _NOMS.setdefault(str(r[0]).strip().upper(), str(r[1]))
            wb.close()
        except Exception:
            logging.exception('Noms des clients')
    return nom_court(_NOMS.get(str(cc).upper(), cc))


def indicateurs(snap, saisie):
    import rec_moteur as M
    masq = {str(c).strip().upper() for c in saisie.get('masquer', []) if str(c).strip()}
    if masq:                       # clients retirés de la présentation (statuts, dossiers suivis, signaux)
        saisie = dict(saisie, statuts=[x for x in saisie.get('statuts', []) if str(x.get('cc', '')).upper() not in masq])
    P, o, E = snap['P'], snap['pieces'], snap['E']
    T, deb = pd.Timestamp(snap['date']), pd.Timestamp(snap['debut'])
    Op = P[P.ouverture]
    Ok = Op[Op.pic0.astype(str).str.upper() != 'NON AFFECTÉ']     # même périmètre que le fichier KPI (4 recouvreuses)
    C = clients_table(o)
    encc = P.groupby('cc').enc.sum()
    C['enc'] = C.index.map(encc).fillna(0.0)
    du = float(o.restant.sum())
    k = dict(T=T, deb=deb, d0=deb.strftime('%d/%m'), dT=T.strftime('%d/%m'), dTY=T.strftime('%d/%m/%Y'))
    k['enc'] = float(P.enc.sum())
    k['enc_stock'] = float(Ok.enc.sum())
    k['objectif'] = float(Ok.obj.sum()) if 'obj' in Ok else snap['objectif']
    k['Ok_cc'] = set(Ok.cc.astype(str))
    k['pct_obj'] = k['enc_stock'] / k['objectif'] if k['objectif'] else np.nan
    k['reste_obj'] = max(k['objectif'] - k['enc_stock'], 0)
    k['du'] = du
    k['du0'] = float(Op.du0.sum())
    k['n_clients'] = int((C.du > 0).sum())
    k['jo'] = max(M.jours_ouvres(deb, T), 1)
    k['par_jour'] = k['enc'] / k['jo']
    k['semaines'] = max(round(((T - deb).days + 1) / 7), 1)
    isD = o.categorie.astype(str).str.startswith('D')
    k['du_D'] = float(o[isD].restant.sum())
    # balance âgée
    b0 = Op.groupby('tr0').du0.sum().reindex(TRANCHES).fillna(0)
    b1 = o.groupby('tranche').restant.sum().reindex(TRANCHES).fillna(0)
    nh = o.source.astype(str).str.startswith('Note')
    k['bal'] = [dict(t=t, d0=float(b0[t]), d1=float(b1[t]), n1=int((o.tranche == t).sum()),
                     fac=float(o[(o.tranche == t) & ~nh].restant.sum()), nh=float(o[(o.tranche == t) & nh].restant.sum()))
                for t in TRANCHES]
    k['n_pieces'] = len(o)
    k['nh_du'] = float(o[nh].restant.sum())
    k['nh_n'] = int(nh.sum())
    k['nh_91'] = float(o[nh & (o.tranche == '91+ j')].restant.sum())
    k['fac_91'] = float(o[~nh & (o.tranche == '91+ j')].restant.sum())
    # équipe
    k['cl0'] = int(Op[Op.du0 > 0].cc.nunique())
    k['payeurs'] = int(Op[Op.enc > 0].cc.nunique())
    nv = P[~P.ouverture]
    k['nouv'] = float(nv.nouv.sum())
    k['nouv_enc'] = float(nv.enc.sum())
    k['nouv_du'] = float(nv.fin.sum())
    syn = snap.get('syn')
    k['rel_pct'] = k['rel_med'] = k['rel_n'] = k['n4_pct'] = None
    if syn is not None and len(syn):
        tous = syn[syn.Niveau.astype(str) == 'Tous']
        if len(tous):
            t_ = tous.iloc[0]
            k['rel_pct'] = float(t_['% ayant payé'])
            k['rel_med'] = float(t_['Délai médian du 1er paiement (j)']) if pd.notna(t_['Délai médian du 1er paiement (j)']) else None
            k['rel_n'] = int(t_['Courriers (fenêtre écoulée)'])
        hauts = syn[pd.to_numeric(syn.Niveau, errors='coerce') >= 4]
        if len(hauts) and hauts['Courriers (fenêtre écoulée)'].sum():
            k['n4_pct'] = float((hauts['Clients ayant payé'].sum()) / hauts['Courriers (fenêtre écoulée)'].sum())
    # clients critiques
    crit = C[(C.enc <= 0) & C.categorie.astype(str).str.startswith('D') & (C.du > 0)]
    k['crit_n'] = len(crit)
    k['crit_du'] = float(crit.du.sum())
    gros = crit[crit.du >= 1_000_000]
    k['gros_n'], k['gros_du'] = len(gros), float(gros.du.sum())
    # recouvrement selon l'ancienneté au début
    k['taux_tr'] = [dict(t=t, du0=float(Op[Op.tr0 == t].du0.sum()),
                         taux=float(Op[Op.tr0 == t].enc.sum() / Op[Op.tr0 == t].du0.sum()) if Op[Op.tr0 == t].du0.sum() else 0.0)
                    for t in TRANCHES]
    # chèques impayés de la période
    neg = E[E.montant < 0] if E is not None and len(E) else pd.DataFrame(columns=['cc', 'montant', 'd'])
    neg = neg[~neg.get('ref', pd.Series('', index=neg.index)).astype(str).str.startswith('Trop-perçu')]
    k['impayes'] = [dict(cc=cc, client=nom_court(C.at[cc, 'client']) if cc in C.index else cc, montant=float(-g.montant.sum()),
                         du=float(C.at[cc, 'du']) if cc in C.index else 0.0) for cc, g in neg.groupby('cc')]
    k['impayes'].sort(key=lambda x: -x['montant'])
    # statuts saisis
    st = {x['cc']: x for x in saisie.get('statuts', []) if x.get('cc')}
    rel = snap.get('rel')
    nrel = rel[(rel.date >= deb) & (rel.date <= T)].groupby('cc').size() if rel is not None and len(rel) else pd.Series(dtype=int)

    def signal(cc):
        if cc in st:
            s_ = st[cc]
            return s_['statut'] + (' : ' + s_['note'] if s_.get('note') else '')
        imp = [x for x in k['impayes'] if x['cc'] == cc]
        if imp:
            return f"Chèque impayé de {m(imp[0]['montant'])} sur la période"
        if nrel.get(cc, 0) >= 2:
            return f"{int(nrel[cc])} relances depuis le {k['d0']}, sans paiement"
        return 'Statut à préciser'

    top = C[(C.enc <= 0) & (C.du > 0)].sort_values('du', ascending=False).head(10)
    k['top'] = [dict(cc=cc, client=nom_court(x.client), du=float(x.du), jours=int(x.jours), signal=signal(cc)) for cc, x in top.iterrows()]
    k['top_du'] = float(top.du.sum())
    # dossiers sensibles groupés. Le fichier Excel des moratoires fait foi : un « En moratoire » saisi à la main
    # sans plan dans ce fichier est montré à part (« Moratoire non enregistré »).
    plans = plans_actifs()
    groupes = []
    for s_ in STATUTS[:1] + ['Moratoire non enregistré'] + STATUTS[1:]:
        lignes = []
        for x in saisie.get('statuts', []):
            if not x.get('cc'):
                continue
            st_x = x.get('statut')
            if st_x == 'En moratoire' and plans is not None and str(x['cc']).upper() not in plans:
                st_x = 'Moratoire non enregistré'
            if st_x != s_:
                continue
            cc = x['cc']
            nom = nom_client(cc, C, P)
            mt = (float(C.at[cc, 'du']) if cc in C.index else 0.0) + float(x.get('complement') or 0)
            lignes.append(dict(client=nom, du=mt, note=x.get('note', '')))
        if lignes:
            groupes.append(dict(statut=s_, total=sum(l_['du'] for l_ in lignes), lignes=lignes))
    k['groupes'] = groupes
    k['actions'] = [[c.strip() for c in l_.split('|')] + ['', ''] for l_ in saisie.get('actions', '').splitlines() if l_.strip()]
    k['decisions'] = [[c.strip() for c in l_.split('|')] + [''] for l_ in saisie.get('decisions', '').splitlines() if l_.strip()]
    k['prochain'] = saisie.get('prochain_point') or ''
    k['masq_cc'] = masq
    k['masq_noms'] = {nom_client(c, C, P) for c in masq}
    k['graphes'] = donnees_graphes(snap, P, Op, o, C, E, k)
    k['annexe'] = annexe_recouvreuses(snap, P, Op, o, C, k, signal, nrel)
    k['prop'] = proposition_perimetre(snap, Op, C, saisie, k)
    return k


def donnees_graphes(snap, P, Op, o, C, E, k):
    """Séries pour les graphiques natifs (modifiables dans PowerPoint). Équipe entière, sans comparaison entre recouvreuses."""
    g = {}
    try:
        T, deb = k['T'], k['deb']
        fin = (deb + pd.offsets.MonthEnd(0)).normalize()
        jours = [j for j in pd.bdate_range(deb, fin) if (j.day, j.month) not in FERIES]
        enc = E[E.ouverture.astype(bool)] if E is not None and len(E) and 'ouverture' in E else (E if E is not None else pd.DataFrame(columns=['d', 'montant']))
        if len(enc) and 'cc' in enc and k.get('Ok_cc'):
            enc = enc[enc.cc.astype(str).isin(k['Ok_cc'])]
        par_j = enc.groupby(pd.to_datetime(enc.d).dt.normalize()).montant.sum() if len(enc) else pd.Series(dtype=float)
        tot = len(jours)
        reel, cible = [], []
        for i, j in enumerate(jours):
            reel.append(float(par_j[par_j.index <= j].sum()) / 1e6 if j <= T else None)
            cible.append(k['objectif'] * (i + 1) / tot / 1e6)
        # dernier jour connu = total encaissé sur le stock (même chiffre que les KPI)
        dern = max((i for i, v in enumerate(reel) if v is not None), default=None)
        if dern is not None:
            reel[dern] = k['enc_stock'] / 1e6
        g['traj'] = dict(cats=[j.strftime('%d/%m') for j in jours], reel=reel, cible=cible, objectif=k['objectif'] / 1e6,
                         part=(dern + 1) / tot if dern is not None else 0, jours_restants=tot - (dern + 1 if dern is not None else 0))
    except Exception:
        logging.exception('Graphique trajectoire')
    try:
        cats = ['A - Faible', 'B - Modéré', 'C - Élevé', 'D - Critique']
        cl = C[C.du > 0]
        g['cat'] = [dict(c=c_, du=float(o[o.categorie.astype(str) == c_].restant.sum()) / 1e6,
                         n=int((cl.categorie.astype(str) == c_).sum())) for c_ in cats]
    except Exception:
        logging.exception('Graphique catégories')
    try:
        d_ = C[C.du > 0].du.sort_values(ascending=False)
        tot = float(d_.sum()) or 1.0
        g['conc'] = [dict(l='10 premiers clients', v=float(d_.head(10).sum()) / tot),
                     dict(l='Clients 11 à 50', v=float(d_.iloc[10:50].sum()) / tot),
                     dict(l=f"Les {max(len(d_) - 50, 0)} autres", v=float(d_.iloc[50:].sum()) / tot)]
        g['conc_n'] = len(d_)
    except Exception:
        logging.exception('Graphique concentration')
    try:
        syn = snap.get('syn')
        if syn is not None and len(syn):
            niv = syn[pd.to_numeric(syn.Niveau, errors='coerce').notna()]
            g['rel'] = [dict(n=f"Courrier {int(float(r_.Niveau))}", pct=float(r_['% ayant payé']), nb=int(r_['Courriers (fenêtre écoulée)']),
                             taux=float(r_['Taux de recouvrement'])) for _, r_ in niv.iterrows()]
    except Exception:
        logging.exception('Graphique relances')
    try:
        import kapfay_indicateurs as KI
        ind = KI.indicateurs()
        if ind and ind.get('mora'):
            g['mora'] = [dict(client=nom_court(x['client']), attendu=float(x['attendu']), recu=float(x['recu']), statut=x['statut']) for x in ind['mora']
                         if str(x.get('cc', '')).upper() not in {c.upper() for c in k.get('masq_cc', ())}]
    except Exception:
        logging.exception('Graphique moratoires')
    return g


def _num(x):
    try:
        return float(re.sub(r'[^\d.,-]', '', str(x)).replace(' ', '').replace(',', '.')) if str(x).strip() else None
    except ValueError:
        return None


def echeance_periode(texte, d0, dT):
    """Montant attendu sur la période d'après l'échéancier saisi.
    Formats acceptés : « 500000 » (montant de la période), ou un échéancier « 09/12/2026=1500000 ; 11/2026=796500 ; … ».
    Une échéance « mois/année » compte pour le mois entier (dès le 1er du mois)."""
    t = str(texte or '').strip()
    if not t:
        return None
    if '=' not in t:
        return _num(t)
    total = 0.0
    for morceau in re.split(r'[;\n]+', t):
        if '=' not in morceau:
            continue
        quand, combien = morceau.split('=', 1)
        quand, v = quand.strip(), _num(combien)
        if v is None:
            continue
        mj = re.match(r'^(\d{1,2})/(\d{1,2})/(\d{4})$', quand)
        mm = re.match(r'^(\d{1,2})/(\d{4})$', quand)
        if mj:
            jour = pd.Timestamp(int(mj.group(3)), int(mj.group(2)), int(mj.group(1)))
            debut = jour
        elif mm:
            jour = debut = pd.Timestamp(int(mm.group(2)), int(mm.group(1)), 1)
        else:
            continue
        if pd.Timestamp(d0).normalize() - pd.offsets.MonthBegin(1) <= debut and jour <= pd.Timestamp(dT):
            total += v
    return total


def proposition_perimetre(snap, Op, C, saisie, k):
    """Moratoires : objectif = échéances du moratoire. Contentieux / dissolution / rupture : hors périmètre, suivis à part."""
    taux = snap.get('taux_cat') if isinstance(snap.get('taux_cat'), dict) else TAUX_DEFAUT
    O_ = Op.assign(t=Op.cat0.map(taux).fillna(0))
    obj_cc = ((O_.du0 - O_.avoir) * O_.t).groupby(O_.cc).sum()
    enc_cc = O_.groupby('cc').enc.sum()

    def ligne(x):
        cc = x['cc']
        nom = nom_court(C.at[cc, 'client']) if cc in C.index else (nom_court(Op[Op.cc == cc].client.iloc[0]) if (Op.cc == cc).any() else cc)
        return dict(cc=cc, client=nom, du=float(C.at[cc, 'du']) if cc in C.index else 0.0, obj=float(obj_cc.get(cc, 0.0)),
                    enc=float(enc_cc.get(cc, 0.0)), echeance=echeance_periode(x.get('echeance'), k['deb'], k['T']), statut=x.get('statut'), note=x.get('note', ''))
    st = [x for x in saisie.get('statuts', []) if x.get('cc')]
    mor = [ligne(x) for x in st if x.get('statut') == 'En moratoire']
    if snap.get('mora') and 'obj' in Op:          # règle appliquée : moratoires signés = échéances du mois (fichier Excel des moratoires)
        obj_cc = Op.groupby('cc')['obj'].sum()
        mor = [dict(cc=cc, client=nom_court(v.get('nom') or cc), du=float(C.at[cc, 'du']) if cc in C.index else 0.0, obj=float(obj_cc.get(cc, 0.0)),
                    enc=float(enc_cc.get(cc, 0.0)), echeance=float(v['montant']), statut='En moratoire', note='') for cc, v in snap['mora'].items()]
        pl = plans_actifs() or set()
        hors_obj = [nom_client(c, C, Op) for c in sorted(pl) if c not in snap['mora']]
        hors = [ligne(x) for x in st if x.get('statut') in HORS_PERIMETRE]
        obj, enc = k['objectif'], k['enc_stock']
        obj_hors = sum(x['obj'] for x in hors)
        enc_aj = enc - sum(x['enc'] for x in hors)
        return dict(applique=True, mor=mor, hors=hors, hors_obj=hors_obj, obj_mor=sum(x['obj'] for x in mor), obj_hors=obj_hors, du_mor=sum(x['du'] for x in mor),
                    du_hors=sum(x['du'] for x in hors), ech=sum(x['echeance'] for x in mor), ech_connues=True, n_ech=len(mor), obj=obj,
                    obj_aj=obj - obj_hors, enc_aj=enc_aj, pct=(enc / obj) if obj else None, pct_aj=(enc_aj / (obj - obj_hors)) if obj - obj_hors else None)
    hors = [ligne(x) for x in st if x.get('statut') in HORS_PERIMETRE]
    obj, enc = k['objectif'], k['enc_stock']
    obj_mor, obj_hors = sum(x['obj'] for x in mor), sum(x['obj'] for x in hors)
    connus = [x for x in mor if x['echeance'] is not None]
    ech_connues = bool(mor) and len(connus) == len(mor)
    ech = sum(x['echeance'] for x in connus)
    obj_aj = obj - obj_hors - sum(x['obj'] for x in connus) + ech     # échéance quand elle est connue, objectif actuel sinon
    enc_aj = enc - sum(x['enc'] for x in hors)
    return dict(mor=mor, hors=hors, obj_mor=obj_mor, obj_hors=obj_hors, du_mor=sum(x['du'] for x in mor), du_hors=sum(x['du'] for x in hors),
                ech=ech, ech_connues=ech_connues, n_ech=len(connus), obj=obj, obj_aj=obj_aj, enc_aj=enc_aj,
                pct=(enc / obj) if obj else None, pct_aj=(enc_aj / obj_aj) if obj_aj else None)


FERIES = {(1, 1), (4, 4), (1, 5), (15, 8), (1, 11), (25, 12)}   # jours fériés à date fixe au Sénégal
TAUX_DEFAUT = {'A - Faible': 0.85, 'B - Modéré': 0.65, 'C - Élevé': 0.50, 'D - Critique': 0.30}


def fr(x):
    return f"{x:,.0f}".replace(',', ' ') if x else '–'


def annexe_recouvreuses(snap, P, Op, o, C, k, signal, nrel):
    """Un bloc par recouvreuse : chiffres de son portefeuille, observations factuelles et détail de tous ses clients.
    Chaque portefeuille est présenté seul, sans classement ni comparaison."""
    taux = snap.get('taux_cat') if isinstance(snap.get('taux_cat'), dict) else TAUX_DEFAUT
    blocs = []
    pics = [x for x in sorted(C.pic.dropna().astype(str).unique()) if x and x.upper() != 'NON AFFECTÉ']
    if (C.pic.astype(str).str.upper() == 'NON AFFECTÉ').any():
        pics.append('NON AFFECTÉ')
    for pic in pics:
        Cp = C[(C.pic.astype(str) == pic) & (C.du > 0)].sort_values('du', ascending=False)
        if not len(Cp):
            continue
        Pp, Opp, op = P[P.pic.astype(str) == pic], Op[Op.pic0.astype(str) == pic], o[o.pic.astype(str) == pic]   # stock d'ouverture : responsable au début (comme les KPI)
        du = float(Cp.du.sum())
        cat = Opp.cat0.map(taux).fillna(0)                 # même calcul que les KPI de référence
        objectif = float(Opp.obj.sum()) if 'obj' in Opp else float(((Opp.du0 - Opp.avoir) * cat).sum())
        enc_stock = float(Opp.enc.sum())
        bal = [dict(t=t, du=float(op[op.tranche == t].restant.sum())) for t in TRANCHES]
        nh = op.source.astype(str).str.startswith('Note')
        sans = Cp[Cp.enc <= 0]
        top3 = Cp.head(3)
        Pop = Pp[Pp.ouverture]                              # portefeuille actuel (tableau « Mouvement du dû » du fichier KPI)
        cl0 = int(Pop[Pop.du0 > 0].cc.nunique())
        payeurs = int(Pop[Pop.enc > 0].cc.nunique())
        isD = Cp.categorie.astype(str).str.startswith('D')
        nrel_p = int(sum(int(nrel.get(cc, 0)) for cc in Cp.index))
        b91 = bal[3]['du']
        obs = []
        if du:
            if len(Cp) > 3:
                obs.append(f"{pc(top3.du.sum() / du, 0)} du dû est concentré sur 3 clients : " + ', '.join(nom_court(x) for x in top3.client) + '.')
            obs.append(f"{pc(b91 / du, 0)} du dû ({m(b91)}) a plus de 90 jours.")
        obs.append(f"{len(sans)} client{'s' if len(sans) > 1 else ''} sur {len(Cp)} n'ont rien payé depuis le {k['d0']} ({m(float(sans.du.sum()))}).")
        if du and isD.any():
            obs.append(f"{pc(float(Cp[isD].du.sum()) / du, 0)} du dû est chez des clients en catégorie D ({int(isD.sum())} clients).")
        if nh.any() and du:
            obs.append(f"Notes d'honoraires : {m(float(op[nh].restant.sum()))}, soit {pc(float(op[nh].restant.sum()) / du, 0)} du dû.")
        if nrel_p:
            obs.append(f"{nrel_p} courrier{'s' if nrel_p > 1 else ''} de relance inscrit{'s' if nrel_p > 1 else ''} au suivi depuis le {k['d0']}.")
        lignes = [[nom_court(x.client), str(x.categorie)[:1], fr(x.du), fr(x['91+ j']) if '91+ j' in Cp.columns else '', fr(x.enc),
                   f"{int(x.jours):,} j".replace(',', ' '), signal(cc).replace('Statut à préciser', '')] for cc, x in Cp.iterrows()]
        blocs.append(dict(pic=pic, n=len(Cp), du=du, du0=float(Pp.du0.sum()), enc=float(Pp.enc.sum()), enc_stock=enc_stock,
                          objectif=objectif, pct_obj=(enc_stock / objectif) if objectif else None, cl0=cl0, payeurs=payeurs,
                          bal=bal, obs=obs, lignes=lignes,
                          total=['Total clients débiteurs', '', fr(du), fr(float(Cp['91+ j'].sum())) if '91+ j' in Cp.columns else '', fr(float(Cp.enc.sum())), '', '']))
    return blocs


def m(x, dec=1):
    """Montant en millions, à la française : 81,4 M — ou en francs sous le million."""
    if x is None:
        return '–'
    if abs(x) < 1_000_000:
        return f"{x:,.0f}".replace(',', ' ')
    return f"{x / 1e6:,.{dec}f} M".replace(',', ' ').replace('.', ',')


def pc(x, dec=1):
    return '–' if x is None or (isinstance(x, float) and np.isnan(x)) else f"{100 * x:.{dec}f} %".replace('.', ',')


# ----------------------------------------------------------------------------------------------- PowerPoint
def _pptx():
    try:
        import pptx  # noqa
    except ImportError:
        if getattr(sys, 'frozen', False):
            raise
        exe = sys.executable.replace('pythonw.exe', 'python.exe')
        subprocess.run([exe, '-m', 'pip', 'install', '--user', '-q', 'python-pptx'],
                       creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0), timeout=300)
        import site
        import importlib
        importlib.invalidate_caches()
        if site.getusersitepackages() not in sys.path:
            sys.path.append(site.getusersitepackages())
        import pptx  # noqa
    return pptx


def construire(k, chemin):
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

    G = k.get('graphes') or {}
    src = f"Source : KapFay, extracts Guindy du {k['dTY']}"
    # 1. couverture
    s = slide(DARK, "Message principal : l'équipe encaisse bien sur les créances récentes, mais l'essentiel du dû est concentré chez des clients critiques qui n'ont rien payé depuis le début de la période.")
    logo = os.path.join(CODE, 'assets', 'kapfay_logo.png')
    if os.path.isfile(logo):
        s.shapes.add_picture(logo, px(1600), px(110), px(192), px(192))
    vr = k.get('version')
    texte(s, 128, 250, 1664, 40, f"KAP · Point recouvrement · {k['d0']} → {k['dTY']}".upper(), size=24, color='F0A066', bold=True)
    if vr:
        texte(s, 128, 180, 1400, 50, f"Version {vr['libelle']}", size=30, color='F0A066', font=TITRE)
    texte(s, 128, 300, 1664, 420, [f"{m(k['enc'], 0)} encaissés en {k['semaines']} semaine{'s' if k['semaines'] > 1 else ''}.", f"{m(k['crit_du'], 0)} qui ne bougent pas."],
          size=80, color=LIGHT, font=TITRE, spacing=1.0)
    texte(s, 128, 820, 1400, 60, "Chiffres de l'équipe, clients qui bloquent et actions à décider.", size=36, color=SOFTD)
    pied(s, src, True)

    # 2. l'essentiel
    s = slide(PAPER)
    tete(s, f"L'essentiel au {k['dT']}", 'Le rythme est bon, mais le stock reste lourd')
    cw = (1664 - 3 * 32) / 4
    cs = [(m(k['enc']), f"encaissés sur la période, soit {m(k['par_jour'])} par jour ouvré", ACC),
          (pc(k['pct_obj']), f"de l'objectif atteint : {m(k['enc_stock'])} sur {m(k['objectif'])}", ACC),
          (m(k['du']), f"encore dus par {k['n_clients']} clients", ACC),
          (pc(k['du_D'] / k['du'] if k['du'] else None, 0), f"du dû est chez des clients en catégorie D ({m(k['du_D'])})", BLUE)]
    for i, (a, b, c_) in enumerate(cs):
        carte(s, 128 + i * (cw + 32), 360, cw, 380, a, b, c_, numsize=54)
    texte(s, 128, 790, 1664, 60, f"Il reste {m(k['reste_obj'])} à recouvrer pour atteindre l'objectif fixé au {k['d0']}.", size=36, color=SOFT)
    pied(s, "Objectif = dû au début de période × taux de la catégorie client (A 85 %, B 65 %, C 50 %, D 30 %), net des avoirs ; moratoire signé : échéances du mois. Mêmes chiffres que le fichier KPI.")

    # 2 bis. rythme du mois (graphique)
    tr = G.get('traj')
    if tr and any(v is not None for v in tr['reel']):
        s = slide(LIGHT, "Courbe bleue : encaissements cumulés sur le stock d'ouverture. Pointillés : le rythme régulier qui mène à l'objectif le dernier jour ouvré du mois.")
        tete(s, f"Rythme du mois · {k['d0']} → fin de mois", f"{pc(k['pct_obj'], 0)} de l'objectif atteint après {pc(tr['part'], 0)} du mois")
        graphe(s, XL_CHART_TYPE.LINE, 128, 290, 1180, 660, tr['cats'],
               [('Encaissé sur le stock (cumul, M FCFA)', tr['reel'], BLUE), ("Rythme vers l'objectif (M FCFA)", tr['cible'], ('B8B0A0',))],
               fmt='0', legende=True, maxi=None)
        par_j = k['reste_obj'] / tr['jours_restants'] if tr['jours_restants'] else None
        carte(s, 1350, 300, 442, 300, m(k['reste_obj']), f"restent à recouvrer pour atteindre {m(k['objectif'])}", ACC, numsize=54)
        carte(s, 1350, 630, 442, 300, m(par_j) if par_j else '–', f"par jour ouvré sur les {tr['jours_restants']} jours restants", BLUE, numsize=54)
        pied(s, src)

    # 3. balance âgée
    s = slide(LIGHT, "Les tranches bougent aussi parce que les factures vieillissent pendant la période.")
    baisse = k['du0'] - k['du']
    tete(s, f"Balance âgée · {k['d0']} → {k['dT']}", f"Le dû baisse de {m(baisse)}, le stock ancien résiste")
    cols = [BLUE, '7A9CC6', 'F0A066', HOT]
    sc = 1350 / max(k['du0'], k['du'], 1)
    for j, (lab, key, tot) in enumerate([(f"{k['d0']} · {m(k['du0'])}", 'd0', k['du0']), (f"{k['dT']} · {m(k['du'])}", 'd1', k['du'])]):
        y = 330 + j * 66
        texte(s, 128, y + 10, 300, 40, lab, size=24, color=DARK, font=TITRE)
        x = 442
        for b_, c_ in zip(k['bal'], cols):
            wv = b_[key] * sc
            if wv >= 1:
                rect(s, x, y, wv, 52, c_)
            x += wv
    lignes = [[('■ ' + LIB_TR[b_['t']]), m(b_['d0']), pc(b_['d0'] / k['du0'] if k['du0'] else 0), m(b_['d1']), pc(b_['d1'] / k['du'] if k['du'] else 0),
               ('+' if b_['d1'] - b_['d0'] > 0 else '−') + m(abs(b_['d1'] - b_['d0']))] for b_ in k['bal']]
    lignes.append(['Total', m(k['du0']), '100 %', m(k['du']), '100 %', '−' + m(baisse) if baisse >= 0 else '+' + m(-baisse)])
    sh = tableau(s, 128, 490, 1664, ['Ancienneté', f"Dû au {k['d0']}", '%', f"Dû au {k['dT']}", '%', 'Variation'], lignes,
                 [22, 16, 10, 16, 10, 16], size=26, droite=(1, 2, 3, 4, 5), total=True, rowh=56)
    for i, c_ in enumerate(cols):
        sh.table.cell(i + 1, 0).text_frame.paragraphs[0].runs[0].font.color.rgb = C(c_)
    b91 = k['bal'][3]
    texte(s, 128, 900, 1664, 50, f"La part de plus de 90 jours passe de {pc(b91['d0'] / k['du0'] if k['du0'] else 0, 0)} à {pc(b91['d1'] / k['du'] if k['du'] else 0, 0)} du dû.",
          size=32, color=SOFT)

    # 3 ter. où se trouve le dû (graphiques)
    if G.get('cat') and G.get('conc'):
        tot_c = sum(x['du'] for x in G['cat']) or 1
        partD = G['cat'][-1]['du'] / tot_c
        s = slide(PAPER, "À gauche : le dû par catégorie de risque client. À droite : la part du dû portée par les plus gros débiteurs.")
        tete(s, f"Où se trouve le dû au {k['dT']}", f"{pc(partD, 0)} du dû en catégorie D, {pc(G['conc'][0]['v'], 0)} chez 10 clients")
        texte(s, 128, 290, 800, 40, 'Dû par catégorie de risque (M FCFA)', size=26, color=DARK, font=TITRE)
        ch = graphe(s, XL_CHART_TYPE.BAR_CLUSTERED, 128, 340, 800, 600,
                    [f"{x['c']} ({x['n']} clients)" for x in G['cat']], [('Dû (M FCFA)', [x['du'] for x in G['cat']], '7A9CC6')], fmt='0.0')
        for i, coul in enumerate(['7A9CC6', '7A9CC6', 'F0A066', HOT]):
            pt = ch.series[0].points[i]
            pt.format.fill.solid()
            pt.format.fill.fore_color.rgb = C(coul)
        texte(s, 992, 290, 800, 40, f"Concentration du dû ({G['conc_n']} clients débiteurs)", size=26, color=DARK, font=TITRE)
        ch = graphe(s, XL_CHART_TYPE.COLUMN_CLUSTERED, 992, 340, 800, 600, [x['l'] for x in G['conc']],
                    [('Part du dû', [x['v'] for x in G['conc']], 'B8B0A0')], fmt='0%', maxi=1)
        pt = ch.series[0].points[0]
        pt.format.fill.solid()
        pt.format.fill.fore_color.rgb = C(ACC)
        pied(s, src)

    # 3 bis. factures récentes mises de côté (version « hors factures de moins de N jours »)
    if vr:
        s = slide(PAPER, "Ces factures viennent d'être émises : le client a encore le délai normal pour payer. Elles sont retirées de tous les chiffres de cette version.")
        tete(s, f"Version {vr['libelle'].lower()}", f"{m(vr['reste'])} de factures récentes mis de côté")
        texte(s, 128, 280, 1664, 100, [f"{vr['n']} factures du {vr['du']} au {vr['au']} : le client a encore {vr['jours']} jours pour payer.",
              "Elles sont retirées du dû, des encaissements et de la balance âgée de cette version."], size=28, color=SOFT)
        lignes = [[p_, str(n_), m(t_), m(t_ - r_), m(r_)] for p_, n_, t_, r_ in vr['par_pic']]
        lignes.append(['Total', str(vr['n']), m(vr['ttc']), m(vr['ttc'] - vr['reste']), m(vr['reste'])])
        tableau(s, 128, 450, 1664, ['Portefeuille', 'Factures', 'Montant TTC', 'Déjà payé', 'Reste dû'], lignes,
                [30, 14, 20, 18, 18], size=26, droite=(1, 2, 3, 4), total=True, rowh=56)
        pied(s, "Détail par facture : onglet « Factures - de 15 jours » des rapports Excel de cette version.")

    # 4. équipe
    s = slide(PAPER, "Résultats de l'équipe dans son ensemble, sans comparaison entre recouvreuses.")
    tete(s, f"L'équipe recouvrement · {k['d0']} → {k['dT']}", 'Ce qui marche, ce qui bloque')
    bien = [(f"{k['payeurs']} / {k['cl0']}", f"clients ont payé au moins une fois depuis le {k['d0']}")]
    mal = [(str(k['cl0'] - k['payeurs']), f"clients n'ont rien payé depuis le {k['d0']}")]
    if k['rel_pct'] is not None:
        bien.append((pc(k['rel_pct'], 0), 'des clients relancés paient dans les 30 jours' + (f", en {str(k['rel_med']).replace('.', ',')} jours en médiane" if k['rel_med'] else '')))
    if k['n4_pct'] is not None:
        mal.append((pc(k['n4_pct'], 0), 'des clients relancés en N4 ou plus ont payé : le courrier ne suffit plus'))
    bien.append((m(k['nouv_enc']), f"déjà encaissés sur les factures émises depuis le {k['d0']}"))
    mal.append((m(k['nouv_du']), f"des factures émises depuis le {k['d0']} sont déjà en attente"))
    for col, (tit, items, c_, numc) in enumerate([('Ce qui marche', bien, BLUE, DARK), ('Ce qui bloque', mal, ACC, HOT)]):
        x = 128 + col * (816 + 32)
        rect(s, x, 300, 816, 700, CARD)
        rect(s, x, 300, 816, 8, c_)
        texte(s, x + 40, 330, 736, 50, tit, size=38, color=DARK, font=TITRE)
        for i, (a, b) in enumerate(items):
            yy = 400 + i * 200
            texte(s, x + 40, yy, 736, 70, a, size=50, color=numc, font=TITRE)
            texte(s, x + 40, yy + 86, 736, 100, b, size=24, color=SOFT)

    # 4 bis. efficacité des relances par niveau (graphique)
    if G.get('rel'):
        rl = G['rel']
        s = slide(LIGHT, "Part des clients relancés qui ont payé dans les 30 jours suivant le courrier, par niveau de courrier (courriers dont la fenêtre de 30 jours est écoulée).")
        tete(s, 'Relances · effet des courriers', f"{rl[0]['n']} : {pc(rl[0]['pct'], 0)} paient sous 30 j · {rl[-1]['n'].lower()} : {pc(rl[-1]['pct'], 0)}")
        ch = graphe(s, XL_CHART_TYPE.COLUMN_CLUSTERED, 128, 290, 1100, 660, [f"{x['n']} ({x['nb']} envois)" for x in rl],
                    [('Clients ayant payé sous 30 jours', [x['pct'] for x in rl], BLUE)], fmt='0%', maxi=1)
        for i, x in enumerate(rl):
            pt = ch.series[0].points[i]
            pt.format.fill.solid()
            pt.format.fill.fore_color.rgb = C(['2E7D32', 'F9A825', 'EF6C00', 'C62828', '6A1B9A'][min(i, 4)])
        texte(s, 1290, 330, 500, 600, [(dict(t='Lecture', bold=True, color=DARK, font=TITRE),),
              "Les premiers courriers déclenchent la majorité des paiements.",
              "Aux niveaux élevés, le courrier seul ne suffit plus : appel, rendez-vous ou décision de la direction."], size=26, color=SOFT, spacing=1.2)
        pied(s, src)

    # 5. phrase choc
    s = slide(ACC, f"{k['crit_n']} clients en catégorie D sans aucun encaissement entre le {k['d0']} et le {k['dT']}. Parmi eux, {k['gros_n']} doivent plus d'un million chacun ({m(k['gros_du'])}).")
    texte(s, 128, 170, 1664, 40, 'LE VRAI SUJET', size=24, color=DARK, bold=True)
    texte(s, 128, 220, 1664, 260, m(k['crit_du'], 0), size=190, color=DARK, font=TITRE, spacing=1.0)
    texte(s, 128, 500, 1600, 300, f"soit {pc(k['crit_du'] / k['du'] if k['du'] else 0, 0)} du dû, chez {k['crit_n']} clients critiques qui n'ont rien payé depuis le {k['d0']}.",
          size=56, color=DARK, font=TITRE)
    texte(s, 128, 850, 1500, 100, "Ces dossiers ne se régleront pas avec un courrier de plus : ils demandent une décision de la direction.", size=32, color=DARK)

    # 6. ancienneté
    s = slide(LIGHT, "Les créances récentes se recouvrent beaucoup mieux que les anciennes : il faut relancer dès les premières semaines.")
    tete(s, 'Ancienneté des créances', 'Plus une facture vieillit, moins on la récupère')
    texte(s, 128, 300, 1664, 40, f"Part du dû au {k['d0']} encaissée au {k['dT']}, selon l'ancienneté de la facture au {k['d0']}", size=28, color=SOFT)
    for i, t_ in enumerate(k['taux_tr']):
        y = 390 + i * 115
        texte(s, 128, y + 12, 340, 50, LIB_TR[t_['t']], size=28, color=DARK, font=TITRE)
        rect(s, 480, y, 900, 64, 'E2DDD1')
        if t_['taux'] > 0:
            rect(s, 480, y, max(900 * min(t_['taux'], 1), 4), 64, BLUE if i < 2 else ACC)
        texte(s, 1410, y + 14, 390, 50, (dict(t=pc(t_['taux'], 0), bold=True), f" de {m(t_['du0'])}"), size=30)
    texte(s, 128, 880, 1664, 60, f"Aujourd'hui, {pc(k['bal'][3]['d1'] / k['du'] if k['du'] else 0, 0)} du dû ({m(k['bal'][3]['d1'])}) a plus de 90 jours.", size=34, color=SOFT)

    # 7. clients problématiques
    s = slide(PAPER, f"Ces {len(k['top'])} clients représentent {m(k['top_du'])}. Aucun n'a payé entre le {k['d0']} et le {k['dT']}.")
    tete(s, f"Clients problématiques · aucun paiement depuis le {k['d0']}", f"{len(k['top'])} clients, {m(k['top_du'], 0)} dus, zéro paiement")
    tableau(s, 128, 300, 1664, ['Client', 'Dû', 'Retard max', 'Statut / signal'],
            [[x['client'], m(x['du'], 2), f"{x['jours']:,} j".replace(',', ' '), x['signal']] for x in k['top']],
            [27, 11, 11, 51], size=21, droite=(1, 2), rowh=58)

    # 8. dossiers sensibles
    if k['groupes']:
        s = slide(PAPER, "Statuts saisis dans KapFay par l'équipe recouvrement. Montants = restes dus d'après Guindy, plus les compléments saisis (devis…).")
        tete(s, f"Dossiers suivis · statut au {k['dT']}", 'Où en sont les dossiers sensibles')
        lignes = []
        for g in k['groupes']:
            txt = ' · '.join(l_['client'] + (f" {m(l_['du'], 2)}" if l_['du'] else ' (rien dû)') + (f" ({l_['note']})" if l_['note'] else '') for l_ in g['lignes'])
            lignes.append([f"{g['statut']} ({m(g['total'])})", txt])
        rowh = max(64, min(120, int(640 / max(len(lignes), 1))))
        tableau(s, 128, 300, 1664, ['Statut', 'Clients'], lignes, [22, 78], size=20, rowh=rowh)

    # 9. alertes
    s = slide(DARK)
    al = [(m(k['nh_du']), f"de notes d'honoraires impayées ({k['nh_n']} NH), soit {pc(k['nh_du'] / k['du'] if k['du'] else 0, 0)} du dû. Au-delà de 90 jours, les NH ({m(k['nh_91'])}) pèsent "
                           + ('plus' if k['nh_91'] > k['fac_91'] else 'moins') + f" que les factures ({m(k['fac_91'])}).")]
    if k['impayes']:
        x = k['impayes'][0]
        al.append((f"{len(k['impayes'])} chèque{'s' if len(k['impayes']) > 1 else ''}", f"impayé{'s' if len(k['impayes']) > 1 else ''} sur la période, dont {x['client']} ({m(x['montant'])}). Ce client doit maintenant {m(x['du'])}."))
    if k['gros_n']:
        al.append((str(k['gros_n']), f"clients en catégorie D doivent plus d'1 M chacun sans avoir rien payé depuis le {k['d0']} ({m(k['gros_du'])})."))
    tete(s, 'Ce qui doit faire réagir', f"{['', 'Un signal', 'Deux signaux', 'Trois signaux'][len(al)]} d'alerte", dark=True)
    for i, (a, b) in enumerate(al):
        y = 330 + i * 210
        rect(s, 128, y, 1664, 2, '3A4A6B')
        texte(s, 128, y + 30, 440, 90, a, size=50, color='F0A066', font=TITRE)
        texte(s, 600, y + 34, 1192, 160, b, size=28, color=LIGHT)

    # 9 bis. proposition : objectifs et périmètre
    p_ = k.get('prop')
    if p_:
        s = slide(LIGHT, "Proposition de méthode : un objectif qui reflète ce qui est réellement exigible, et un périmètre limité aux dossiers que l'équipe peut encore recouvrer à l'amiable.")
        tete(s, 'Proposition · objectifs et périmètre', 'Des objectifs plus justes')
        for col, (tit, txt, items, c_) in enumerate([
                ('Clients en moratoire', ("Règle appliquée (décision de la direction) : pour un moratoire signé, l'objectif est l'échéance du mois, sans dépasser le dû."
                                          if p_.get('applique') else "Objectif = échéances du moratoire sur la période, et non un % du total dû : le client ne doit que ses échéances."),
                 ([f"{len(p_['mor'])} moratoire{'s' if len(p_['mor']) > 1 else ''} signé{'s' if len(p_['mor']) > 1 else ''} · {m(p_['du_mor'])} dus · objectif {m(p_['obj_mor'])}"]
                  + ([f"Hors objectif (rien dû au {k['d0']}) : " + ', '.join(p_['hors_obj'])] if p_.get('hors_obj') else [])
                  if p_.get('applique') else [f"{len(p_['mor'])} client{'s' if len(p_['mor']) > 1 else ''} · {m(p_['du_mor'])} dus · objectif actuel {m(p_['obj_mor'])}"])
                 + ([f"Échéances du mois : {m(p_['ech'])}"] if p_.get('applique') else [f"Échéances attendues sur la période : {m(p_['ech'])}"] if p_['ech_connues'] else
                    [f"Échéances connues pour {p_['n_ech']} client{'s' if p_['n_ech'] > 1 else ''} ({m(p_['ech'])}), à compléter pour les autres"] if p_['n_ech'] else
                    ["Échéances à renseigner dans KapFay pour chaque moratoire"])
                 + [', '.join(x['client'] for x in [y for y in p_['mor'] if y['client'] not in k.get('masq_noms', ())][:6]) + ('…' if len(p_['mor']) > 6 else '')] if p_['mor'] else ['Aucun moratoire saisi pour le moment'], BLUE),
                ('Dossiers à suivre à part', "Dissolution, rupture, contentieux : ces dossiers relèvent de l'avocat ou de l'huissier. Ils sortent des objectifs et sont suivis séparément.",
                 [f"{len(p_['hors'])} client{'s' if len(p_['hors']) > 1 else ''} · {m(p_['du_hors'])} dus · objectif actuel {m(p_['obj_hors'])}",
                  ', '.join(f"{x['client']} ({x['statut'].lower()})" for x in p_['hors'][:5]) + ('…' if len(p_['hors']) > 5 else '')] if p_['hors']
                 else ["Aucun client marqué Contentieux, Dissolution ou Rupture pour le moment", "À identifier avec la direction et le juridique"], ACC)]):
            x = 128 + col * (816 + 32)
            rect(s, x, 280, 816, 600, CARD)
            rect(s, x, 280, 816, 8, c_)
            texte(s, x + 40, 310, 736, 50, tit, size=34, color=DARK, font=TITRE)
            texte(s, x + 40, 375, 736, 170, txt, size=23, color=SOFT, spacing=1.15)
            texte(s, x + 40, 570, 736, 300, ['• ' + i_ for i_ in items if i_], size=23, color=INK, spacing=1.2)
        if abs(p_['obj_aj'] - p_['obj']) >= 1:
            fin = (f"En sortant aussi les dossiers à suivre à part, l'objectif de l'équipe passerait de {m(p_['obj'])} à {m(p_['obj_aj'])}" if p_.get('applique') else
                   f"Avec ces règles{' (échéances connues à ce jour)' if p_['mor'] and not p_['ech_connues'] else ''}, l'objectif de l'équipe passerait de {m(p_['obj'])} à {m(p_['obj_aj'])}"
                   + (f", et le taux atteint de {pc(p_['pct'], 0)} à {pc(p_['pct_aj'], 0)}." if p_['pct_aj'] is not None else '.'))
        elif p_.get('applique'):
            fin = f"Les moratoires signés pèsent {m(p_['obj_mor'])} dans l'objectif de {m(p_['obj'])}. Décision demandée : sortir les dossiers à suivre à part des objectifs."
        else:
            fin = "Décision demandée : valider ces deux règles pour les prochains objectifs."
            if p_['mor'] and not p_['ech_connues']:
                fin += f" Les moratoires pèsent aujourd'hui {m(p_['obj_mor'])} dans l'objectif de {m(p_['obj'])}."
        texte(s, 128, 910, 1664, 90, fin, size=26, color=DARK, font=TITRE)

    # 9 ter. moratoires du mois (graphique)
    if G.get('mora'):
        mo = G['mora']
        att, rec = sum(x['attendu'] for x in mo), sum(x['recu'] for x in mo)
        s = slide(PAPER, "Échéances de moratoire attendues ce mois-ci et montants reçus du client sur le mois, d'après le fichier des moratoires et les règlements Guindy.")
        tete(s, f"Moratoires · échéances du mois", f"{m(rec)} reçus sur {m(att)} d'échéances du mois")
        graphe(s, XL_CHART_TYPE.BAR_CLUSTERED, 128, 290, 1664, min(140 + 90 * len(mo), 680), [x['client'] for x in mo],
               [('Échéances du mois (FCFA)', [x['attendu'] for x in mo], 'B8B0A0'), ('Reçu ce mois-ci (FCFA)', [x['recu'] for x in mo], BLUE)],
               fmt='#,##0', legende=True)
        retard = [x['client'] for x in mo if x['statut'] == 'En retard']
        pied(s, ("En retard : " + ', '.join(retard) + '. ' if retard else '') + "Le fichier Excel des moratoires fait foi.")

    # 10. actions
    if k['actions']:
        s = slide(PAPER, 'Responsables et échéances proposés, à valider en réunion.')
        tete(s, "Plan d'action proposé", f"{len(k['actions'])} actions")
        tableau(s, 128, 300, 1664, ['#', 'Action', 'Qui', 'Quand'],
                [[str(i + 1), a[0], a[1], a[2]] for i, a in enumerate(k['actions'])], [4, 60, 20, 16], size=22,
                rowh=max(56, min(90, int(600 / max(len(k['actions']), 1)))))

    # 11. décisions
    if k['decisions']:
        s = slide(DARK)
        tete(s, 'Décisions attendues', 'Ce que nous demandons à la direction', dark=True)
        n = len(k['decisions'])
        cw = (1664 - (n - 1) * 32) / n
        for i, (t_, d_, *_) in enumerate(k['decisions']):
            x = 128 + i * (cw + 32)
            rect(s, x, 330, cw, 500, CARD)
            rect(s, x, 330, cw, 8, ACC)
            texte(s, x + 36, 370, cw - 72, 130, t_, size=34, color=DARK, font=TITRE)
            texte(s, x + 36, 530, cw - 72, 290, d_, size=26, color=SOFT)
        if k['prochain']:
            texte(s, 128, 880, 1664, 60, f"Prochain point : {k['prochain']}, avec les chiffres mis à jour par KapFay.", size=34, color=SOFTD)
    # 12. annexes : un portefeuille par recouvreuse, présenté seul
    if k.get('annexe'):
        s = slide(DARK, "Les annexes détaillent chaque portefeuille séparément. Elles ne comparent pas les recouvreuses entre elles : les portefeuilles n'ont ni la même taille ni les mêmes clients.")
        texte(s, 128, 330, 1664, 40, 'ANNEXES', size=24, color='F0A066', bold=True)
        texte(s, 128, 380, 1664, 220, 'Détail des clients par portefeuille', size=72, color=LIGHT, font=TITRE, spacing=1.0)
        texte(s, 128, 700, 1500, 120, "Pour chaque recouvreuse : les chiffres de son portefeuille, quelques constats, puis la liste complète de ses clients débiteurs.",
              size=32, color=SOFTD)
        pied(s, src, True)
        PAR = 11
        for b in k['annexe']:
            s = slide(PAPER, f"Portefeuille de {b['pic']} au {k['dT']}.")
            tete(s, f"Annexe · portefeuille {b['pic']}", f"{b['n']} clients, {m(b['du'])} dus")
            cw = (1664 - 3 * 32) / 4
            cs = [(m(b['du']), f"dus au {k['dT']} ({m(b['du0'])} au {k['d0']})", ACC),
                  (m(b['enc']), f"encaissés depuis le {k['d0']}", BLUE),
                  (pc(b['pct_obj'], 0) if b['pct_obj'] is not None else '–', f"de l'objectif ({m(b['enc_stock'])} sur {m(b['objectif'])})", BLUE),
                  (f"{b['payeurs']} / {b['cl0']}", f"clients ont payé depuis le {k['d0']}", ACC)]
            for i, (a_, b_, c_) in enumerate(cs):
                carte(s, 128 + i * (cw + 32), 300, cw, 300, a_, b_, c_, numsize=48)
            lig = [[LIB_TR[x['t']], m(x['du']), pc(x['du'] / b['du'] if b['du'] else 0, 0)] for x in b['bal']]
            tableau(s, 128, 650, 700, ['Ancienneté', 'Dû', '%'], lig, [50, 30, 20], size=22, droite=(1, 2), rowh=54)
            texte(s, 900, 650, 892, 40, 'Constats', size=30, color=DARK, font=TITRE)
            texte(s, 900, 705, 892, 300, ['• ' + x for x in b['obs'][:5]], size=22, color=INK, spacing=1.15)
            pages = [b['lignes'][i:i + PAR] for i in range(0, len(b['lignes']), PAR)] or [[]]
            for ip, pg in enumerate(pages):
                s = slide(PAPER)
                suite = f" ({ip + 1}/{len(pages)})" if len(pages) > 1 else ''
                tete(s, f"Annexe · portefeuille {b['pic']} · détail des clients{suite}", f"{b['n']} clients débiteurs · {m(b['du'])} dus", y=96)
                lignes = pg + ([b['total']] if ip == len(pages) - 1 else [])
                tableau(s, 96, 250, 1728, ['Client', 'Cat.', 'Dû (FCFA)', 'dont > 90 j', f"Encaissé depuis le {k['d0']}", 'Retard max', 'Statut / signal'],
                        lignes, [24, 5, 12, 11, 12, 9, 27], size=17, droite=(2, 3, 4, 5), total=ip == len(pages) - 1, rowh=50)
    prs.save(chemin)
    return chemin


# ----------------------------------------------------------------------------------------------- pages
PAGE = r"""{% extends 'base' %}{% block contenu %}
<h2>Présentation direction</h2>
<p class="sous">Un PowerPoint « Point recouvrement » construit à partir de la dernière mise à jour des rapports{% if dT %} (extracts du {{ dT }}){% endif %}.
Les chiffres sont calculés automatiquement ; complète ici ce qu'ils ne disent pas.</p>
{% if msg %}<div class="msg">{{ msg }}</div>{% endif %}{% if err %}<div class="err" style="white-space:pre-wrap">{{ err }}</div>{% endif %}
{% if not k %}<div class="err">Mets d'abord à jour les rapports (page Rapports &amp; KPI) : la présentation part de leurs chiffres.</div>
{% else %}
<div class="cartes">
 <div class="carte"><span>Encaissé {{ k.d0 }} → {{ k.dT }}</span><b>{{ k.enc|fcfa }}</b></div>
 <div class="carte"><span>Objectif atteint</span><b>{{ ('%.1f'|format(100*k.pct_obj))|replace('.',',') }} %</b></div>
 <div class="carte"><span>Dû au {{ k.dT }}</span><b>{{ k.du|fcfa }}</b></div>
 <div class="carte"><span>Clients critiques sans paiement</span><b>{{ k.crit_n }} · {{ k.crit_du|fcfa }}</b></div>
</div>
<form method="post" action="{{ url_for('presentation_generer') }}" class="barre">
 <button type="submit">📊 Générer la présentation PowerPoint</button>
 <span class="petit">Slides prêtes à projeter ou à envoyer, avec les annexes par portefeuille. Enregistre d'abord tes modifications ci-dessous.</span>
</form>
<form method="post" action="{{ url_for('presentation_saisie') }}">
<h3>Statut des dossiers sensibles</h3>
<p class="petit">Le statut s'affiche dans la liste des clients problématiques et dans la slide « Dossiers sensibles ». « Complément » = montant dû hors Guindy (devis…). « Échéance moratoire » = un montant pour la période, ou l'échéancier complet sous la forme <code>09/12/2026=1500000 ; 12/2026=737500</code> : KapFay retient les échéances tombées dans la période et les utilise comme objectif. Les statuts Contentieux, Dissolution et Rupture sortent le client du périmètre des objectifs. Laisse le client vide pour supprimer une ligne.</p>
<datalist id="lc">{% for cc, nom in clients %}<option value="{{ cc }} — {{ nom }}">{% endfor %}</datalist>
<table id="tst" style="max-width:1200px"><thead><tr><th style="width:34%">Client</th><th style="width:20%">Statut</th><th>Précision</th><th class="num" style="width:12%">Complément</th><th class="num" style="width:12%">Échéance moratoire</th></tr></thead><tbody>
{% for x in saisie.statuts + [{}, {}, {}] %}<tr>
<td><input name="cc" list="lc" value="{{ (x.cc ~ ' — ' ~ noms.get(x.cc, '')) if x.cc else '' }}" style="width:100%"></td>
<td><select name="statut" style="width:100%">{% for s in statuts %}<option {{ 'selected' if x.statut == s }}>{{ s }}</option>{% endfor %}</select></td>
<td><input name="note" value="{{ x.note or '' }}" style="width:100%"></td>
<td><input name="complement" value="{{ x.complement or '' }}" style="width:100%;text-align:right"></td>
<td><input name="echeance" value="{{ x.echeance or '' }}" style="width:100%;text-align:right" title="Moratoire : montant des échéances attendues sur la période"></td></tr>{% endfor %}
</tbody></table>
<p><button type="button" class="btn sec" onclick="var t=document.querySelector('#tst tbody');t.appendChild(t.rows[t.rows.length-1].cloneNode(true));t.rows[t.rows.length-1].querySelectorAll('input').forEach(function(i){i.value=''})">+ Ajouter une ligne</button></p>
<h3>Plan d'action <span class="petit">(une action par ligne : Action | Qui | Quand)</span></h3>
<textarea name="actions" rows="8" style="width:100%;max-width:1200px">{{ saisie.actions }}</textarea>
<h3>Décisions attendues <span class="petit">(une par ligne : Titre | Texte — 3 au maximum de préférence)</span></h3>
<textarea name="decisions" rows="4" style="width:100%;max-width:1200px">{{ saisie.decisions }}</textarea>
<p>Prochain point : <input name="prochain_point" value="{{ saisie.prochain_point }}"></p>
<p>Ne pas afficher dans la présentation (codes clients, séparés par des virgules) : <input name="masquer" value="{{ (saisie.masquer or [])|join(', ') }}" style="width:320px"></p>
<p><button type="submit">💾 Enregistrer</button></p>
</form>
{% endif %}
{% endblock %}"""


def installer(app, rendre):
    app.jinja_loader.mapping['presentation'] = PAGE

    def contexte(msg=None, err=None):
        snap = charger_situation()
        saisie = charger_saisie()
        k = clients = None
        noms = {}
        if snap is not None:
            try:
                k = indicateurs(snap, saisie)
                Ct = clients_table(snap['pieces'])
                clients = sorted(((cc, x) for cc, x in Ct.client.items()), key=lambda t: str(t[1]))
                noms = dict(Ct.client)
                P = snap['P']
                for cc, nom in P.groupby('cc').client.first().items():
                    noms.setdefault(cc, nom)
                for x in saisie.get('statuts', []):          # clients qui ne doivent plus rien : nom quand même
                    if x.get('cc') and x['cc'] not in noms:
                        noms[x['cc']] = nom_client(x['cc'])
            except Exception as e:
                logging.exception('Présentation')
                err = (err or '') + f'Calcul impossible : {e}'
        return dict(k=k, saisie=saisie, statuts=STATUTS, clients=clients or [], noms=noms,
                    dT=k['dTY'] if k else None, msg=msg, err=err)

    @app.route('/presentation')
    def presentation():
        return rendre('presentation', titre='Présentation direction', page='presentation', **contexte(request.args.get('msg'), request.args.get('err')))

    @app.route('/presentation/saisie', methods=['POST'])
    def presentation_saisie():
        f = request.form
        st = []
        try:   # statuts repris automatiquement des dossiers (plans, promesses) : jamais figés dans presentation.json
            import kapfay_dossiers as KD
            auto = KD.statuts_pour_presentation()
        except Exception:
            auto = {}
        ech = f.getlist('echeance') + [''] * len(f.getlist('cc'))
        for cc, s_, note, comp, ec in zip(f.getlist('cc'), f.getlist('statut'), f.getlist('note'), f.getlist('complement'), ech):
            cc = cc.split('—')[0].strip()
            if not cc:
                continue
            try:
                comp = float(str(comp).replace(' ', '').replace(' ', '').replace(',', '.') or 0)
            except ValueError:
                comp = 0
            a_ = auto.get(cc)
            if a_ and a_.get('statut') == s_ and (a_.get('note') or '') == note.strip() and not comp and (a_.get('echeance') or '') == ec.strip():
                continue
            st.append(dict(cc=cc, statut=s_, note=note.strip(), complement=comp, echeance=ec.strip()))
        d = getattr(charger_saisie, '__wrapped__', charger_saisie)()
        d.update(statuts=st, actions=f.get('actions', ''), decisions=f.get('decisions', ''), prochain_point=f.get('prochain_point', ''),
                 masquer=[c.strip().upper() for c in re.split(r'[,;\s]+', f.get('masquer', '')) if c.strip()])
        sauver_saisie(d)
        return redirect(url_for('presentation', msg='Enregistré.'))

    @app.route('/presentation/generer', methods=['POST'])
    def presentation_generer():
        snap = charger_situation()
        if snap is None:
            return redirect(url_for('presentation', err="Mets d'abord à jour les rapports."))
        try:
            k = indicateurs(snap, charger_saisie())
            os.makedirs(SORTIES, exist_ok=True)
            nom = f"Point recouvrement direction - {k['T']:%d-%m-%Y}.pptx"
            cible = os.path.join(SORTIES, nom)
            try:
                if os.path.exists(cible):
                    os.remove(cible)
            except PermissionError:
                cible = os.path.join(SORTIES, f"Point recouvrement direction - {k['T']:%d-%m-%Y} ({dt.datetime.now():%Hh%M}).pptx")
            construire(k, cible)
        except Exception as e:
            logging.exception('Présentation PowerPoint')
            return redirect(url_for('presentation', err=f'Présentation impossible : {e}'))
        import sys
        if sys.platform.startswith('win'):
            # dans la fenêtre KapFay, un téléchargement reste bloqué sur « Préparation en cours » : on ouvre le fichier directement
            try:
                os.startfile(cible)  # noqa
                return redirect(url_for('presentation', msg=f"Présentation créée et ouverte dans PowerPoint : {os.path.basename(cible)} (dossier recouvrement\\sorties)."))
            except Exception:
                logging.exception('Ouverture de la présentation')
        return send_file(cible, as_attachment=True)
