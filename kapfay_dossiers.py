# -*- coding: utf-8 -*-
"""Dossiers sensibles : moratoires, promesses de règlement, litiges et contentieux.

Un seul dossier par client (recouvrement/dossiers.json) : l'échéancier, la lettre, les mails, les alertes,
l'objectif du KPI et les statuts de la présentation direction en sortent.
Fichiers d'un dossier (lettres, mails, plan signé) : recouvrement/dossiers/<code>/.
"""
import datetime as dt
import glob
import json
import logging
import os
import re
import threading
import time
import uuid

import pandas as pd
from flask import abort, jsonify, redirect, request, send_file, url_for

import dossiers_calcul as C
import dossiers_documents as DOC
import dossiers_excel as XL

from kapfay_chemins import ICI, CODE  # ICI = dossier de travail (données), CODE = fichiers de l'application
REC = os.path.join(ICI, 'recouvrement')
FICHIER = os.path.join(REC, 'dossiers.json')
DOSSIERS = os.path.join(REC, 'dossiers')
FICHIER_XL = os.path.join(REC, 'Moratoires_KapFay.xlsx')
EMPLACEMENTS_XL = (os.path.join(ICI, 'Moratoires_KapFay.xlsx'), FICHIER_XL)


def chemin_xl():
    """Le fichier des moratoires : dans le dossier de l'outil ou dans recouvrement, le plus récemment enregistré."""
    ok = [p for p in EMPLACEMENTS_XL if os.path.isfile(p)]
    return max(ok, key=os.path.getmtime) if ok else EMPLACEMENTS_XL[0]
DONNEES = os.path.join(ICI, 'donnees')
VERROU = threading.RLock()

STATUTS = ['Promesse', 'Moratoire', 'Litige', 'Contentieux', 'Dissolution', 'Rupture de collaboration', 'Clos']
VERS_PRESENTATION = {'Contentieux': 'Contentieux', 'Dissolution': 'Dissolution', 'Rupture de collaboration': 'Rupture de collaboration'}
ETAPES = [('propose', 'Proposé'), ('valide', 'Validé'), ('actif', 'Signé · actif'), ('solde', 'Soldé')]
LIB_PLAN = {'propose': 'Proposé', 'valide': 'Validé par la direction', 'actif': 'Signé · actif', 'solde': 'Soldé',
            'refuse': 'Refusé', 'remplace': 'Remplacé par un avenant', 'caduc': 'Caduc (déchéance)'}
LIB_PROMESSE = {'en_attente': 'En attente', 'tenue': 'Tenue', 'partielle': 'Partiellement tenue', 'non_tenue': 'Non tenue', 'annulee': 'Annulée'}
PARAMS_DEFAUT = {'avant': 3, 'apres': 3, 'retard': 10, 'duree_max': 12, 'acompte_pct': 10,
                 'recap_actif': False, 'recap_adresse': '', 'recap_heure': '08:00', 'recap_detaille': True, 'recap_dernier': '',
                 'dossier_partage': '', 'clause': DOC.CLAUSE_DEFAUT}


# ======================================================================= stockage
def _lire():
    try:
        with open(FICHIER, encoding='utf-8') as h:
            return json.load(h) or {}
    except Exception:
        return {}


def _ecrire(d):
    os.makedirs(REC, exist_ok=True)
    tmp = FICHIER + '.tmp'
    with open(tmp, 'w', encoding='utf-8') as h:
        json.dump(d, h, ensure_ascii=False, indent=1, default=str)
    os.replace(tmp, FICHIER)


def params():
    p = dict(PARAMS_DEFAUT)
    p.update(_lire().get('_params') or {})
    return p


def sauver_params(maj):
    with VERROU:
        d = _lire()
        p = dict(PARAMS_DEFAUT)
        p.update(d.get('_params') or {})
        p.update(maj)
        d['_params'] = p
        _ecrire(d)


_XL = {'cle': None, 'res': None, 'lu': None}


def excel():
    """Contenu du fichier Excel des moratoires (relu seulement s'il a changé)."""
    ch = chemin_xl()
    try:
        cle = (ch, os.path.getmtime(ch)) if os.path.isfile(ch) else None
    except OSError:
        cle = None
    if cle != _XL['cle'] or _XL['res'] is None:
        try:
            _XL['res'] = XL.lire(ch)
            _XL['lu'] = dt.datetime.now()
        except PermissionError:
            if _XL['res'] is None:
                _XL['res'] = {'plans': {}, 'echeances': {}, 'paiements': {}, 'promesses': {}, 'lignes': 0,
                              'erreurs': ['Fichier Excel ouvert et verrouillé : enregistrez-le, KapFay le relira.']}
            return _XL['res']
        except Exception as ex:
            logging.exception('Lecture du fichier Excel des moratoires')
            _XL['res'] = {'plans': {}, 'echeances': {}, 'paiements': {}, 'promesses': {}, 'lignes': 0,
                          'erreurs': [f"Fichier Excel illisible : {ex}"]}
        _XL['cle'] = cle
    return _XL['res']


def tous():
    """Dossiers de KapFay complétés par le fichier Excel (qui fait foi pour les plans, paiements et promesses qu'il contient)."""
    base = {k: v for k, v in _lire().items() if not k.startswith('_')}
    xl = excel()
    codes = set(xl['plans']) | set(xl['promesses']) | set(xl['paiements'])
    for code in codes:
        x = base.get(code)
        if x is None:
            x = {'code': code, 'nom': (xl.get('noms') or {}).get(code, ''), 'statut': 'Moratoire' if code in xl['plans'] else 'Promesse', 'cree': '',
                 'notes': '', 'contentieux': {'intervenant': '', 'date': ''}, 'promesses': [], 'plans': [], 'journal': [], 'excel_seul': True}
        else:
            x = dict(x)
        if code in xl['plans']:
            pe = xl['plans'][code]
            x['plans'] = list(x.get('plans') or []) + [{'id': 'xl', 'version': 1, 'statut': pe['statut'], 'cree': '', 'source': 'excel',
                                                        'ligne': pe['ligne'], 'commentaire': pe['commentaire'],
                                                        'params': pe['params'], 'echeances': pe['echeances'], 'date_signature': pe['date_signature']}]
            if x.get('statut') in ('Promesse', 'Litige', None) and pe['statut'] in ('actif', 'propose', 'valide'):
                x['statut'] = 'Moratoire'
        x['promesses'] = list(x.get('promesses') or []) + xl['promesses'].get(code, [])
        x['pointages'] = xl['paiements'].get(code, [])
        base[code] = x
    noms = None
    for code, x in base.items():
        if not x.get('nom'):            # nom absent de l'onglet Clients : on le prend dans l'extract des factures
            noms = noms if noms is not None else _noms_guindy()
            x['nom'] = noms.get(code, '') or code
    return base


def _noms_guindy():
    f = _dernier('factures*.xls*')
    cle = ('noms', f, os.path.getmtime(f) if f else 0)
    if _CACHE.get('noms_cle') != cle:
        res = {}
        try:
            if f:
                d = _lire_guindy(f)
                res = dict(zip(d['Code Client'].astype(str).str.strip(), d['Client'].astype(str).str.strip()))
        except Exception:
            logging.exception('Noms des clients (factures)')
        _CACHE.update(noms_cle=cle, noms=res)
    return _CACHE['noms']


def dossier(code):
    return tous().get(str(code))


def modifier(code, fn):
    """Lit, modifie (fn(dossier)) et écrit sous verrou. Renvoie le dossier."""
    with VERROU:
        d = _lire()
        x = d.get(str(code))
        if x is None:
            if str(code) not in tous():
                raise KeyError(code)
            x = {'code': str(code), 'nom': '', 'statut': 'Moratoire', 'cree': dt.date.today().isoformat(), 'notes': '',
                 'contentieux': {'intervenant': '', 'date': ''}, 'promesses': [], 'plans': [], 'journal': []}
        fn(x)
        x['maj'] = dt.datetime.now().isoformat(timespec='seconds')
        d[str(code)] = x
        _ecrire(d)
        return x


def creer(code, nom, statut='Moratoire'):
    with VERROU:
        d = _lire()
        if str(code) not in d:
            d[str(code)] = {'code': str(code), 'nom': nom, 'statut': statut, 'cree': dt.date.today().isoformat(),
                            'maj': dt.datetime.now().isoformat(timespec='seconds'), 'notes': '',
                            'contentieux': {'intervenant': '', 'date': ''}, 'promesses': [], 'plans': [], 'journal': []}
            d[str(code)]['journal'].append(_entree('Dossier ouvert', f'Statut : {statut}'))
            _ecrire(d)
        return d[str(code)]


def _entree(type_, texte, fichier=''):
    return {'date': dt.datetime.now().isoformat(timespec='minutes'), 'type': type_, 'texte': texte, 'fichier': fichier}


def journaliser(code, type_, texte, fichier=''):
    modifier(code, lambda x: x.setdefault('journal', []).append(_entree(type_, texte, fichier)))


def dossier_fichiers(code, *sous):
    p = os.path.join(DOSSIERS, re.sub(r'[^\w.-]', '_', str(code)), *sous)
    os.makedirs(p, exist_ok=True)
    return p


# ======================================================================= données Guindy
_CACHE = {}


def _dernier(motif):
    f = [x for x in glob.glob(os.path.join(DONNEES, motif)) if not os.path.basename(x).startswith('~$')]
    return max(f, key=os.path.getmtime) if f else None


def _lire_guindy(f):
    brut = pd.read_excel(f, header=None)
    for i in range(min(15, len(brut))):
        vals = [str(v).strip().lower() for v in brut.iloc[i].tolist()]
        if 'code client' in vals or 'code' in vals:
            df = brut.iloc[i + 1:].copy()
            df.columns = [str(v).strip() for v in brut.iloc[i].tolist()]
            return df.dropna(how='all')
    return pd.read_excel(f)


def paiements_tous():
    """{code client: [(date, montant, mode, pièce)]} depuis l'extract des règlements (mis en cache)."""
    f = _dernier('reglements*.xls*') or _dernier('règlements*.xls*')
    cle = ('reg', f, os.path.getmtime(f) if f else 0)
    if _CACHE.get('reg_cle') == cle:
        return _CACHE['reg']
    res = {}
    if f:
        try:
            rg = _lire_guindy(f)
            rg = rg[rg['Code Client'].notna()]
            d = pd.to_datetime(rg['Date'], dayfirst=True, errors='coerce')
            mt = pd.to_numeric(rg['Montant'], errors='coerce').fillna(0)
            mode = rg['Type de Paiement'] if 'Type de Paiement' in rg else pd.Series('', index=rg.index)
            piece = rg['Numéro de pièce'] if 'Numéro de pièce' in rg else pd.Series('', index=rg.index)
            for cc, dd, m_, mo, pi in zip(rg['Code Client'].astype(str).str.strip(), d, mt, mode, piece):
                if pd.notna(dd) and m_:
                    res.setdefault(cc, []).append((dd.date(), float(m_), '' if pd.isna(mo) else str(mo), '' if pd.isna(pi) else str(pi)))
            for v in res.values():
                v.sort(key=lambda x: x[0])
        except Exception:
            logging.exception('Dossiers : lecture des règlements')
    _CACHE['reg_cle'], _CACHE['reg'] = cle, res
    return res


def paiements(code, depuis=None):
    lst = paiements_tous().get(str(code), [])
    return [x for x in lst if not depuis or x[0] >= depuis]


def honoraires_recurrents(code):
    """Devine le montant et la périodicité des honoraires d'après les factures des 12 derniers mois."""
    f = _dernier('factures*.xls*')
    cle = ('fac', f, os.path.getmtime(f) if f else 0)
    if _CACHE.get('fac_cle') != cle:
        res = {}
        if f:
            try:
                fa = _lire_guindy(f)
                fa = fa[fa['Code Client'].notna() & ~fa['Code'].astype(str).str.startswith('FACT-AVR')]
                fa['_d'] = pd.to_datetime(fa['Date'], dayfirst=True, errors='coerce')
                fa['_m'] = pd.to_numeric(fa['Montant'], errors='coerce')
                lim = pd.Timestamp.today() - pd.Timedelta(days=370)
                fa = fa[(fa._d >= lim) & (fa._m > 0)]
                for cc, g in fa.groupby(fa['Code Client'].astype(str).str.strip()):
                    vc = g._m.round(0).value_counts()
                    mt, n = float(vc.index[0]), int(vc.iloc[0])
                    if n >= 2:
                        per = 'mensuel' if n >= 8 else ('trimestriel' if n >= 3 else 'annuel')
                        res[cc] = {'montant': mt, 'period': per, 'nb': n}
            except Exception:
                logging.exception('Dossiers : lecture des factures')
        _CACHE['fac_cle'], _CACHE['fac'] = cle, res
    return _CACHE['fac'].get(str(code))


# ======================================================================= plans, suivi, alertes
def plan_courant(x):
    """Le plan qui compte : actif, sinon le dernier proposé / validé, sinon le dernier tout court."""
    plans = x.get('plans') or []
    for pl in reversed(plans):
        if pl['statut'] in ('propose', 'valide', 'actif', 'solde'):
            return pl
    return plans[-1] if plans else None


def plan_actif(x):
    return next((pl for pl in reversed(x.get('plans') or []) if pl['statut'] == 'actif'), None)


def pointages(code):
    return excel()['paiements'].get(str(code), [])


def depuis_plan(pl):
    return C.en_date(pl['params'].get('compter_depuis')) or (C.en_date(pl['params'].get('date_arrete')) or dt.date.today()) + dt.timedelta(days=1)


def non_pointes(code, pl):
    """Règlements Guindy depuis le début du plan qui ne correspondent à aucun paiement pointé (même montant, à 7 jours près)."""
    pts = [dict(p_) for p_ in pointages(code)]
    res = []
    for d, m_, mode, piece in paiements(code, depuis_plan(pl)):
        if m_ <= 0:
            continue
        ok = next((p_ for p_ in pts if not p_.get('_vu') and abs(p_['montant'] - m_) <= 1 and abs((p_['date'] - d).days) <= 7), None)
        if ok:
            ok['_vu'] = True
        else:
            res.append((d, m_, mode, piece))
    return res


def paiements_plan(code, pl):
    """Paiements du plan, du plus récent au plus ancien : (date, montant, mode, référence)."""
    pts = pointages(code)
    if pts:
        return sorted([(p_['date'], p_['montant'], p_['mode'], p_['reference']) for p_ in pts], key=lambda x: x[0], reverse=True)
    return list(reversed(paiements(code, depuis_plan(pl))))


def suivi_plan(code, pl, aujourd_hui=None):
    """Paiements pointés dans l'Excel s'il y en a (ils font foi), sinon règlements Guindy depuis le début du plan."""
    if not pl:
        return None
    pr = params()
    pts = pointages(code)
    if pts:
        pay = [(p_['date'], p_['montant']) for p_ in pts]
        source = 'pointage'
    else:
        pay = [(d, m_) for d, m_, _, _ in paiements(code, depuis_plan(pl))]
        source = 'guindy'
    s = C.suivi(pl['echeances'], pay, aujourd_hui, apres=int(pr['apres']))
    s['source'] = source
    return s


def promesses_suivies(code, x, aujourd_hui=None):
    pts = pointages(code)
    pay = [(p_['date'], p_['montant']) for p_ in pts] if pts else [(d, m_) for d, m_, _, _ in paiements(code)]
    res = []
    for pr in x.get('promesses') or []:
        st, paye = C.statut_promesse(pr, pay, aujourd_hui)
        res.append(dict(pr, statut=st, paye=paye))
    return res


def alertes(code, x, aujourd_hui=None):
    """Liste d'alertes : {niveau: info|warn|crit|ok, texte, action}."""
    t = aujourd_hui or dt.date.today()
    pr = params()
    res = []
    pl = plan_courant(x)
    if pl and pl['statut'] == 'propose':
        res.append({'niveau': 'info', 'texte': 'Plan proposé : à faire valider par la direction', 'action': 'Faire valider'})
    elif pl and pl['statut'] == 'valide':
        res.append({'niveau': 'info', 'texte': 'Plan validé : en attente de la signature du client', 'action': 'Relancer pour signature'})
    ap = plan_actif(x)
    if ap:
        s = suivi_plan(code, ap, t)
        if s['solde']:
            res.append({'niveau': 'ok', 'texte': 'Toutes les échéances sont réglées', 'action': 'Solder le plan'})
        else:
            if s['manquees'] >= 2:
                res.append({'niveau': 'crit', 'texte': f"{s['manquees']} échéances manquées : déchéance possible", 'action': 'Mise en demeure de 8 jours'})
            for l_ in s['lignes']:
                if l_['reste'] <= 0.5:
                    continue
                ecart = (l_['date'] - t).days
                if 0 < ecart <= int(pr['avant']):
                    res.append({'niveau': 'info', 'texte': f"Échéance du {C.fr(l_['date'])} dans {ecart} jour(s) : {DOC.fcfa(l_['reste'])} FCFA", 'action': 'Rappel courtois (option)'})
                elif ecart == 0:
                    res.append({'niveau': 'info', 'texte': f"Échéance aujourd'hui : {DOC.fcfa(l_['reste'])} FCFA", 'action': 'Vérifier le paiement'})
                elif -ecart >= int(pr['retard']):
                    res.append({'niveau': 'warn', 'texte': f"Échéance du {C.fr(l_['date'])} impayée depuis {-ecart} jours ({DOC.fcfa(l_['reste'])} FCFA)", 'action': 'Mail ou courrier de rappel du moratoire'})
                elif -ecart >= int(pr['apres']):
                    res.append({'niveau': 'warn', 'texte': f"Échéance du {C.fr(l_['date'])} manquée ({DOC.fcfa(l_['reste'])} FCFA)", 'action': 'Appeler le client'})
    if ap and pointages(code):
        np_ = non_pointes(code, ap)
        if np_:
            res.append({'niveau': 'info', 'texte': f"{len(np_)} règlement(s) Guindy non pointé(s) dans l'Excel ({DOC.fcfa(sum(x_[1] for x_ in np_))} FCFA)",
                        'action': 'Vérifier et pointer dans l\'Excel'})
    for p_ in promesses_suivies(code, x, t):
        lim = C.en_date(p_.get('date_promise'))
        if p_['statut'] == 'en_attente' and lim:
            ecart = (lim - t).days
            if 0 <= ecart <= int(pr['avant']):
                res.append({'niveau': 'info', 'texte': f"Promesse de {DOC.fcfa(p_.get('montant'))} FCFA attendue le {C.fr(lim)}", 'action': 'Vérifier le paiement'})
        elif p_['statut'] in ('non_tenue', 'partielle') and lim and 0 < (t - lim).days <= 30 and not p_.get('traitee'):
            res.append({'niveau': 'warn', 'texte': f"Promesse du {C.fr(lim)} {LIB_PROMESSE[p_['statut']].lower()} ({DOC.fcfa(p_['paye'])} / {DOC.fcfa(p_.get('montant'))} FCFA)",
                        'action': 'Appeler, nouvelle promesse ou relance'})
    if x.get('statut') == 'Contentieux' and not (x.get('contentieux') or {}).get('intervenant'):
        res.append({'niveau': 'info', 'texte': "Contentieux : avocat ou huissier non renseigné", 'action': 'Compléter le dossier'})
    return res


def vue(code, x, dn=None, aujourd_hui=None):
    """Tout ce qu'il faut pour afficher un dossier (liste ou page)."""
    pl = plan_courant(x)
    ap = plan_actif(x)
    s = suivi_plan(code, ap, aujourd_hui) if ap else None
    proms = promesses_suivies(code, x, aujourd_hui)
    c = (dn.clients.get(code) if dn is not None and getattr(dn, 'clients', None) else None) or {}
    faites = [p_ for p_ in proms if p_['statut'] not in ('annulee', 'en_attente')]
    return {'code': code, 'x': x, 'client': c, 'nom': x.get('nom') or c.get('nom', code), 'plan': pl, 'actif': ap, 'suivi': s,
            'promesses': proms, 'alertes': alertes(code, x, aujourd_hui),
            'tenues': sum(1 for p_ in faites if p_['statut'] == 'tenue'), 'faites': len(faites),
            'du_guindy': float(c.get('solde') or 0), 'responsable': c.get('responsable', '')}


def toutes_les_vues(dn=None):
    res = []
    try:
        import kapfay_utilisateurs as _KU
        _pf = _KU.portefeuille_force()
    except Exception:
        _pf = None
    for code, x in tous().items():
        try:
            v_ = vue(code, x, dn)
            if not _pf or v_.get('responsable') == _pf:
                res.append(v_)
        except Exception:
            logging.exception('Dossier %s', code)
    return res


def nb_alertes(dn=None):
    try:
        return sum(1 for v in toutes_les_vues(dn) for a in v['alertes'] if a['niveau'] in ('warn', 'crit')) if tous() else 0
    except Exception:
        return 0


# ======================================================================= branchements dans le reste de KapFay
def ajuster_suggestions(dn):
    """Pas de courrier de relance tant qu'un plan signé est respecté ou qu'une promesse est en attente."""
    if dn is None or not getattr(dn, 'clients', None):
        return dn
    for code, x in tous().items():
        c = dn.clients.get(code)
        if not c:
            continue
        try:
            ap = plan_actif(x)
            if ap:
                s = suivi_plan(code, ap)
                if s['manquees'] < 2 and not s['solde']:
                    c['suggestion'], c['statut'] = 0, 'Moratoire en cours'
                    c['raison'] = (f"Plan de règlement signé le {C.fr(ap.get('date_signature'))}" if ap.get('date_signature') else 'Plan de règlement en cours') + \
                        f", respecté ({DOC.fcfa(s['reste'])} FCFA restant sur le plan)"
                    continue
            en_att = [p_ for p_ in promesses_suivies(code, x) if p_['statut'] == 'en_attente']
            if en_att:
                p_ = en_att[-1]
                c['suggestion'], c['statut'] = 0, 'Promesse en attente'
                c['raison'] = f"Promesse de {DOC.fcfa(p_.get('montant'))} FCFA pour le {C.fr(p_.get('date_promise'))}"
            elif x.get('statut') in ('Contentieux', 'Dissolution', 'Rupture de collaboration'):
                c['suggestion'], c['statut'] = 0, x['statut'] if x['statut'] == 'Contentieux' else 'Hors procédure'
                c['raison'] = f"Dossier sensible : {x['statut'].lower()}"
        except Exception:
            logging.exception('Dossier %s (suggestions)', code)
    return dn


def statuts_pour_presentation():
    """Statuts et échéanciers des dossiers, au format de la page Présentation direction."""
    res = {}
    for code, x in tous().items():
        ap = plan_actif(x)
        if ap:
            ech = ' ; '.join(f"{C.fr(C.en_date(e_['date']))}={round(e_['montant'])}" for e_ in ap['echeances'])
            res[code] = {'cc': code, 'statut': 'En moratoire', 'note': (ap.get('commentaire') or '').replace('Repris de la présentation ; ', '').replace('Repris de la présentation', '').strip(' ;:') or (f"Plan signé le {C.fr(ap.get('date_signature'))}" if ap.get('date_signature') else 'Plan de règlement en cours'),
                         'complement': 0, 'echeance': ech}
        elif x.get('statut') in VERS_PRESENTATION:
            res[code] = {'cc': code, 'statut': VERS_PRESENTATION[x['statut']], 'note': (x.get('notes') or '')[:120], 'complement': 0, 'echeance': ''}
        else:
            proms = [p_ for p_ in promesses_suivies(code, x) if p_['statut'] != 'annulee']
            if proms:
                non = sum(1 for p_ in proms if p_['statut'] == 'non_tenue')
                der = proms[-1]
                res[code] = {'cc': code, 'statut': 'Promesses non tenues' if non >= 2 else 'Paiement attendu',
                             'note': f"Promesse de {DOC.fcfa(der.get('montant'))} pour le {C.fr(der.get('date_promise'))}", 'complement': 0, 'echeance': '',
                             '_faible': True}
    return res


def appliquer_moratoires_kpi(chemin, debut):
    """Dans le fichier KPI : objectif d'un client en moratoire = ses échéances du mois (plafonnées au dû), onglet 4."""
    import copy
    import openpyxl
    import kapfay_presentation as KP
    d0 = C.en_date(debut)
    if not d0 or not os.path.isfile(chemin):
        return 0
    fin = C.fin_de_mois(d0)
    statuts = [s for s in KP.charger_saisie().get('statuts', []) if s.get('statut') == 'En moratoire']
    if not statuts:
        return 0
    wb = openpyxl.load_workbook(chemin)
    if '2. Détail par facture' not in wb.sheetnames or '4. Moratoires' in wb.sheetnames:
        return 0
    D = wb['2. Détail par facture']
    A = wb['3. Avoirs'] if '3. Avoirs' in wb.sheetnames else D
    last = 5
    clients = {}
    for r in range(6, D.max_row + 1):
        num = D.cell(r, 2).value
        if not (num and str(num).startswith(('FACT', 'NH'))):
            continue
        last = r
        cc = str(D.cell(r, 4).value).strip()
        g = clients.setdefault(cc, {'client': D.cell(r, 5).value, 'pic': D.cell(r, 6).value, 'cat': D.cell(r, 8).value,
                                    'taux': D.cell(r, 9).value if isinstance(D.cell(r, 9).value, (int, float)) else 0})
    mor = []
    for s in statuts:
        cc = s['cc']
        if cc not in clients:
            continue
        mens = KP.echeance_periode(s.get('echeance'), d0, fin)
        mor.append(dict(cc=cc, ech=s.get('echeance') or '', mens=mens, **clients[cc]))
    if not mor:
        return 0
    M = wb.create_sheet('4. Moratoires')

    def style(dst, src):
        dst.font, dst.fill, dst.border = copy.copy(src.font), copy.copy(src.fill), copy.copy(src.border)
        dst.alignment, dst.number_format = copy.copy(src.alignment), src.number_format
    for rr in (2, 3):
        style(M.cell(rr, 2), A.cell(rr, 2))
    M['B2'] = f"CLIENTS EN MORATOIRE - OBJECTIF LIMITÉ AUX ÉCHÉANCES DU {d0:%m/%Y}"
    M['B3'] = ("Pour un client en moratoire, l'objectif = échéances du moratoire tombant dans le mois (plafonnées au dû), "
               "au lieu de dû × taux de la catégorie. Mensualité vide : la règle normale s'applique.")
    ent = ['Code client', 'Client', 'PIC', 'Catégorie', 'Dû net', 'Échéances du mois', 'Objectif retenu', 'Taux appliqué', 'Objectif normal (pour info)', 'Échéancier']
    for j, t in enumerate(ent):
        style(M.cell(5, 2 + j, t), A.cell(5, min(2 + j, A.max_column)))
    r0 = 6
    for i, x in enumerate(mor):
        rr = r0 + i
        vals = [x['cc'], x['client'], x['pic'], x['cat'],
                f"=SUMIFS('2. Détail par facture'!$J$6:$J${last},'2. Détail par facture'!$D$6:$D${last},$B{rr})"
                f"-SUMIFS('2. Détail par facture'!$L$6:$L${last},'2. Détail par facture'!$D$6:$D${last},$B{rr})",
                x['mens'] if x['mens'] else None, f'=IF(G{rr}="",J{rr},MIN(F{rr},G{rr}))', f'=IF(F{rr}=0,0,H{rr}/F{rr})',
                f"=F{rr}*{x['taux'] or 0}", x['ech'] or 'à renseigner']
        for j, v in enumerate(vals):
            c = M.cell(rr, 2 + j, v)
            style(c, A.cell(6, min(2 + j, A.max_column)))
        for col in (6, 7, 8, 10):
            M.cell(rr, col).number_format = '#,##0'
        M.cell(rr, 9).number_format = '0.0%'
    tr = r0 + len(mor)
    M.cell(tr, 2, 'TOTAL')
    for col in (6, 7, 8, 10):
        L = openpyxl.utils.get_column_letter(col)
        M.cell(tr, col, f'=SUM({L}{r0}:{L}{tr - 1})').number_format = '#,##0'
    for col, w in zip('BCDEFGHIJK', (12, 34, 12, 14, 14, 16, 14, 11, 16, 60)):
        M.column_dimensions[col].width = w
    codes = {x['cc'] for x in mor}
    for r in range(6, last + 1):
        if str(D.cell(r, 4).value).strip() in codes:
            D.cell(r, 9).value = f"=INDEX('4. Moratoires'!$I${r0}:$I${tr - 1},MATCH($D{r},'4. Moratoires'!$B${r0}:$B${tr - 1},0))"
    if isinstance(D['B3'].value, str):
        D['B3'] = D['B3'].value + " · Clients en moratoire : taux objectif = échéances du mois / dû (onglet 4)"
    Y = wb[wb.sheetnames[0]]
    if isinstance(Y['B3'].value, str):
        Y['B3'] = Y['B3'].value + " · clients en moratoire : objectif = échéances du mois (onglet 4)"
    wb.save(chemin)
    return len(mor)


# ======================================================================= export collègues et récap du matin
def chemin_export():
    p = params().get('dossier_partage') or os.path.join(REC, 'sorties')
    return os.path.join(p, 'Suivi des moratoires et promesses.xlsx')


def exporter(dn=None):
    vs = toutes_les_vues(dn)
    lignes, ech = [], []
    for v in sorted(vs, key=lambda v: v['nom']):
        s, ap = v['suivi'], v['actif']
        prochaine = s['a_payer'] if s else None
        retard = max([l_['retard'] for l_ in s['lignes']] + [0]) if s else 0
        al = ' · '.join(a['texte'] for a in v['alertes'] if a['niveau'] in ('warn', 'crit'))
        lignes.append([v['code'], v['nom'], v['responsable'], v['x'].get('statut'), LIB_PLAN.get(v['plan']['statut']) if v['plan'] else '',
                       s['reste'] if s else None, prochaine['date'] if prochaine else None, prochaine['montant'] if prochaine else None,
                       retard or None, f"{v['tenues']} / {v['faites']}" if v['faites'] else '', al])
        if s:
            for l_ in s['lignes']:
                ech.append([v['code'], v['nom'], l_['date'], l_['libelle'], l_['montant'], l_['paye'], DOC.LIB_STATUT.get(l_['statut']), l_['date_reglement']])
    return DOC.export_collegues(chemin_export(), lignes, ech)


def envoyer_recap(dn=None, force=False):
    p = params()
    if not p.get('recap_adresse'):
        return False, "Renseignez votre adresse mail dans les réglages."
    al = [dict(a, client=v['nom']) for v in toutes_les_vues(dn) for a in v['alertes'] if a['niveau'] in ('warn', 'crit', 'info')]
    if not al and not force:
        return True, "Aucune alerte aujourd'hui : pas de récap."
    objet, corps = DOC.recap_html(al, detaille=bool(p.get('recap_detaille', True)))
    ok, msg = DOC.outlook(p['recap_adresse'], objet, corps, envoyer=True)
    if ok:
        sauver_params({'recap_dernier': dt.date.today().isoformat()})
    return ok, msg


def boucle_recap(ETAT):
    time.sleep(90)
    while True:
        try:
            p = params()
            h = str(p.get('recap_heure') or '08:00')
            if p.get('recap_actif') and p.get('recap_adresse') and p.get('recap_dernier') != dt.date.today().isoformat() \
                    and dt.datetime.now().strftime('%H:%M') >= h:
                ok, msg = envoyer_recap(ETAT.get('donnees'))
                logging.info('Récap dossiers sensibles : %s', msg)
                if not ok:
                    sauver_params({'recap_dernier': dt.date.today().isoformat(), 'recap_erreur': msg})
        except Exception:
            logging.exception('Récap dossiers sensibles')
        time.sleep(600)


# ======================================================================= gabarits
CSS = r"""
<style>
.ds-tete{display:flex;align-items:flex-start;gap:14px;flex-wrap:wrap;margin-bottom:6px}
.ds-tete h2{margin:0}.ds-tete .droite{margin-left:auto;display:flex;gap:8px;align-items:center}
.pill{display:inline-block;border-radius:999px;padding:2px 11px;font-size:12px;font-weight:600;white-space:nowrap;border:1px solid transparent}
.pill.Promesse{background:#e6f0fb;color:#1d4f86;border-color:#c5dbf3}.pill.Moratoire{background:#e3f2f1;color:#0f5f5a;border-color:#bfe3df}
.pill.Litige{background:#fff4e0;color:#8a5300;border-color:#f6dcae}.pill.Contentieux{background:#fdecea;color:#a1271d;border-color:#f5c2bd}
.pill.Dissolution{background:#eef0f3;color:#4a5562;border-color:#d8dde3}.pill.Rupture{background:#f1eaf7;color:#5e2d86;border-color:#dccbec}
.pill.Clos{background:#e8f5e9;color:#2e6b31;border-color:#c3e2c5}
.chip{display:inline-flex;align-items:center;gap:5px;border-radius:999px;padding:1px 9px;font-size:12px;font-weight:600;white-space:nowrap}
.chip.reglee,.chip.tenue,.chip.ok{background:#e8f5e9;color:#2e6b31}.chip.partielle{background:#fff4e0;color:#8a5300}
.chip.a_venir,.chip.en_attente,.chip.info{background:#eef2f7;color:#44505e}.chip.retard,.chip.non_tenue,.chip.crit{background:#fdecea;color:#a1271d}
.chip.warn{background:#fff4e0;color:#8a5300}.chip.annulee{background:#f2f2f2;color:#8a94a0;text-decoration:line-through}
.ds-cartes{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:12px;margin:14px 0 18px}
.ds-carte{background:#fff;border:1px solid var(--bord);border-radius:10px;padding:13px 16px}
.ds-carte b{display:block;font-size:21px;letter-spacing:-.2px}.ds-carte span{color:var(--gris);font-size:12px}
.ds-carte.accent{border-top:4px solid var(--bleu)}.ds-carte.alerte{border-top:4px solid #c62828}
.ds-bloc{background:#fff;border:1px solid var(--bord);border-radius:10px;padding:16px 18px;margin-bottom:16px}
.ds-bloc h3{margin:0 0 12px;font-size:16px}.ds-bloc h4{margin:14px 0 8px;font-size:14px;color:#44505e}
.ds-alertes{list-style:none;margin:0;padding:0}.ds-alertes li{display:flex;gap:10px;align-items:center;padding:9px 4px;border-top:1px solid #edf0f4}
.ds-alertes li:first-child{border-top:0}.ds-alertes .quoi{flex:1}.ds-alertes .act{color:var(--gris);font-size:12px}
.prog{height:8px;background:#e9eef3;border-radius:99px;overflow:hidden;min-width:90px}.prog i{display:block;height:100%;background:linear-gradient(90deg,#1b6f84,#2e9c8f)}
.ds-onglets{display:flex;gap:4px;border-bottom:1px solid var(--bord);margin:16px 0 16px}
.ds-onglets a{padding:9px 16px;text-decoration:none;color:#44505e;border-bottom:3px solid transparent;font-weight:600}
.ds-onglets a.on{color:var(--bleu);border-color:var(--bleu)}
.ds-onglet{display:none}.ds-onglet.on{display:block}
.etapes{display:flex;gap:0;margin:4px 0 16px;flex-wrap:wrap}
.etapes div{flex:1;min-width:120px;text-align:center;font-size:12px;color:#8a94a0;position:relative;padding-top:24px}
.etapes div:before{content:'';position:absolute;top:7px;left:50%;width:14px;height:14px;margin-left:-7px;border-radius:50%;background:#dde3ea;z-index:1}
.etapes div:after{content:'';position:absolute;top:13px;left:-50%;width:100%;height:2px;background:#dde3ea}
.etapes div:first-child:after{display:none}
.etapes div.fait{color:#1d2733}.etapes div.fait:before,.etapes div.fait:after{background:#2e9c8f}
.etapes div.ici{color:var(--bleu);font-weight:700}.etapes div.ici:before{background:var(--bleu);box-shadow:0 0 0 4px #d7e8ee}
.form2{display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:12px 16px}
.form2 label{font-size:12px;color:#44505e;display:flex;flex-direction:column;gap:4px}
.form2 input,.form2 select,.form2 textarea{width:100%}
.scenarios{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:12px;margin-top:14px}
@media(max-width:1100px){.scenarios{grid-template-columns:1fr}}
.scen{border:1px solid var(--bord);border-radius:10px;padding:14px;background:#fbfcfe;display:flex;flex-direction:column;gap:8px}
.scen.choisi{border-color:var(--bleu);box-shadow:0 0 0 2px #d7e8ee inset}
.scen .entete{display:flex;gap:6px;align-items:center;min-width:0}.scen .entete select{flex:0 0 auto}.scen .entete input{flex:1;min-width:0}
.scen .grand{font-size:22px;font-weight:700;color:#102e38}.scen dl{display:grid;grid-template-columns:1fr auto;gap:3px 10px;margin:0;font-size:13px}
.scen dt{color:var(--gris)}.scen dd{margin:0;text-align:right;font-variant-numeric:tabular-nums}
.scen .attention{background:#fff4e0;color:#8a5300;border-radius:6px;padding:6px 8px;font-size:12px}
.scen .erreur{background:#fdecea;color:#a1271d;border-radius:6px;padding:6px 8px;font-size:12px}
table.ds td.num,table.ds th.num{text-align:right;font-variant-numeric:tabular-nums}
table.ds tr.reglee td{color:#8a94a0;background:#f7f9fb}
.factures{max-height:220px;overflow:auto;border:1px solid var(--bord);border-radius:8px}
.factures table{border:0}.muet{color:var(--gris);font-size:12px}
.boutons{display:flex;gap:8px;flex-wrap:wrap;align-items:center}
button.danger{background:#fdecea;color:#a1271d}button.ok{background:#2e7d32;color:#fff;font-weight:600}
.modal{position:fixed;inset:0;background:rgba(16,46,56,.55);display:none;align-items:center;justify-content:center;z-index:50}
.modal.on{display:flex}.modal .boite{background:#fff;border-radius:12px;width:min(820px,94vw);max-height:92vh;display:flex;flex-direction:column;overflow:hidden}
.modal .boite header{padding:14px 18px;border-bottom:1px solid var(--bord);display:flex;align-items:center;gap:10px}
.modal iframe{border:0;width:100%;height:60vh;background:#fff}.modal footer{padding:12px 18px;border-top:1px solid var(--bord);display:flex;gap:8px;justify-content:flex-end;align-items:center}
.vide{text-align:center;padding:34px 10px;color:var(--gris)}
.bandeau-ds{display:flex;gap:10px;align-items:center;background:#fff;border:1px solid #f5c2bd;border-left:5px solid #c62828;border-radius:8px;padding:10px 14px;margin-bottom:14px}
</style>"""

PAGE_LISTE = r"""{% extends 'base' %}{% block contenu %}""" + CSS + r"""
<div class="ds-tete"><div><h2>🛡️ Dossiers sensibles</h2>
<p class="sous">Moratoires, promesses de règlement, litiges et contentieux : un dossier par client, suivi automatiquement à chaque mise à jour des extracts.</p></div>
<div class="droite">
 <form method="post" action="{{ url_for('dossiers_nouveau') }}" class="boutons">
  <input type="text" name="client" list="liste_clients" placeholder="Code ou nom du client…" required style="width:260px">
  <select name="statut">{% for s in statuts %}{% if s != 'Clos' %}<option {{ 'selected' if s=='Moratoire' }}>{{ s }}</option>{% endif %}{% endfor %}</select>
  <button type="submit">＋ Ouvrir un dossier</button>
 </form></div></div>
{% if msg %}<div class="msg">{{ msg }}</div>{% endif %}{% if err %}<div class="err">{{ err }}</div>{% endif %}
{% if a_reprendre %}<form method="post" action="{{ url_for('dossiers_reprendre') }}" class="bandeau-ds" style="border-color:#bfe3df;border-left-color:#1b6f84">
<b>{{ a_reprendre|length }} moratoire(s) déjà saisi(s) sur la page Présentation</b><span class="petit">{{ a_reprendre|map(attribute='cc')|join(', ') }}</span>
<button type="submit" class="sec" style="margin-left:auto">Les reprendre en dossiers</button></form>{% endif %}
<div class="ds-bloc" style="display:flex;gap:14px;align-items:center;flex-wrap:wrap;padding:12px 18px">
 <b>📗 Fichier Excel des moratoires</b>
 {% if xl_existe %}<span class="petit" title="{{ xl_chemin }}">{{ xl_chemin.replace('\\','/').split('/')[-2] }}/{{ xl_chemin.replace('\\','/').split('/')[-1] }} · {{ xl.lignes }} ligne(s) lue(s){% if xl_lu %} · relu le {{ xl_lu }}{% endif %} · {{ xl.plans|length }} plan(s), {{ xl.paiements.values()|sum(start=[])|length }} paiement(s) pointé(s), {{ xl.promesses.values()|sum(start=[])|length }} promesse(s)</span>
 <span class="boutons" style="margin-left:auto"><form method="post" action="{{ url_for('dossiers_excel_ouvrir') }}" style="margin:0"><button type="submit">Ouvrir l'Excel</button></form>
 <form method="post" action="{{ url_for('dossiers_excel_relire') }}" style="margin:0"><button type="submit" class="sec">Relire</button></form>
 <a class="btn sec" href="{{ url_for('dossiers_excel_telecharger') }}">⬇ Copie</a></span>
 {% else %}<span class="petit">Pas encore de fichier : il sert à saisir les plans, les paiements reçus et les promesses.</span>
 <form method="post" action="{{ url_for('dossiers_excel_creer') }}" style="margin:0 0 0 auto"><button type="submit">Créer le fichier Excel</button></form>{% endif %}
 {% if xl.erreurs %}<div class="err" style="width:100%;margin:6px 0 0">{% for e in xl.erreurs[:12] %}{{ e }}<br>{% endfor %}{% if xl.erreurs|length > 12 %}… et {{ xl.erreurs|length - 12 }} autre(s){% endif %}</div>{% endif %}
</div>
<div class="ds-cartes">
 <div class="ds-carte accent"><b>{{ stats.actifs }}</b><span>dossiers ouverts</span></div>
 <div class="ds-carte {{ 'alerte' if stats.alertes }}"><b>{{ stats.alertes }}</b><span>alertes à traiter</span></div>
 <div class="ds-carte"><b>{{ stats.semaine }}</b><span>échéances ou promesses dans les 7 jours</span></div>
 <div class="ds-carte"><b>{{ stats.reste|fcfa }}</b><span>FCFA restant sur les plans signés</span></div>
 <div class="ds-carte"><b>{{ stats.tenues }}</b><span>promesses tenues / faites</span></div>
</div>
<div class="ds-bloc"><h3>À faire</h3>
{% if a_faire %}<ul class="ds-alertes">{% for a in a_faire %}
 <li><span class="chip {{ a.niveau }}">{{ {'crit':'Urgent','warn':'À traiter','info':'Info','ok':'Bonne nouvelle'}[a.niveau] }}</span>
 <span class="quoi"><a href="{{ url_for('dossiers_page', code=a.code) }}"><b>{{ a.client }}</b></a> — {{ a.texte }}</span><span class="act">{{ a.action }}</span></li>
{% endfor %}</ul>{% else %}<div class="vide">Rien à faire aujourd'hui sur les dossiers sensibles ✨</div>{% endif %}</div>
<div class="ds-onglets" id="liste-onglets">
 <a href="#tous" data-o="tous">Tous les dossiers ({{ vues|length }})</a>
 <a href="#moratoires" data-o="moratoires">Moratoires ({{ moratoires|length }})</a>
 <a href="#promesses" data-o="promesses">Promesses ({{ promesses|length }}){% if nb_promesses_attente %} <span class="chip en_attente" style="margin-left:4px">{{ nb_promesses_attente }} en attente</span>{% endif %}</a>
</div>
<div class="ds-onglet" id="o-tous"><div class="ds-bloc"><h3 style="display:flex;align-items:center;gap:10px">Tous les dossiers
 <span style="margin-left:auto" class="boutons"><select onchange="dsFiltre(this.value,'o-tous')"><option value="">Tous les statuts</option>{% for s in statuts %}<option>{{ s }}</option>{% endfor %}</select>
 <input type="text" placeholder="Rechercher…" oninput="dsCherche(this.value,'o-tous')"></span></h3>
{% if vues %}<table class="ds"><thead><tr><th data-tri>Client</th><th data-tri>Statut</th><th data-tri>Responsable</th><th>Plan</th><th data-tri class="num">Reste du plan</th>
<th data-tri>Prochaine échéance</th><th data-tri class="num">Promesses</th><th>Alertes</th></tr></thead><tbody>
{% for v in vues %}<tr data-statut="{{ v.x.statut }}">
 <td><a href="{{ url_for('dossiers_page', code=v.code) }}"><b>{{ v.nom }}</b></a><div class="muet">{{ v.code }}</div></td>
 <td><span class="pill {{ v.x.statut.split(' ')[0] }}">{{ v.x.statut }}</span></td>
 <td class="petit">{{ v.responsable }}</td>
 <td>{% if v.suivi %}<div class="prog" title="{{ (v.suivi.avancement*100)|round|int }} % payé"><i style="width:{{ (v.suivi.avancement*100)|round(1) }}%"></i></div>
   <span class="muet">{{ (v.suivi.avancement*100)|round|int }} % payé</span>{% elif v.plan %}<span class="muet">{{ lib_plan[v.plan.statut] }}</span>{% else %}<span class="muet">—</span>{% endif %}</td>
 <td class="num" data-v="{{ v.suivi.reste if v.suivi else 0 }}">{{ v.suivi.reste|fcfa if v.suivi else '' }}</td>
 <td data-v="{{ v.suivi.a_payer.date.isoformat() if v.suivi and v.suivi.a_payer else '9999' }}">{% if v.suivi and v.suivi.a_payer %}{{ v.suivi.a_payer.date.strftime('%d/%m/%Y') }} · {{ v.suivi.a_payer.montant|fcfa }}{% endif %}</td>
 <td class="num">{{ '%d / %d'|format(v.tenues, v.faites) if v.faites else '' }}</td>
 <td>{% for a in v.alertes if a.niveau in ('crit','warn') %}<span class="chip {{ a.niveau }}" title="{{ a.texte }}">{{ a.texte[:38] }}{{ '…' if a.texte|length > 38 }}</span> {% endfor %}</td>
</tr>{% endfor %}</tbody></table>
{% else %}<div class="vide">Aucun dossier pour l'instant. Ouvrez-en un avec le champ en haut à droite, ou depuis la fiche d'un client.</div>{% endif %}
</div></div>

<div class="ds-onglet" id="o-moratoires"><div class="ds-bloc"><h3 style="display:flex;align-items:center;gap:10px">Clients en moratoire
 <span style="margin-left:auto" class="boutons"><select onchange="dsFiltre(this.value,'o-moratoires')"><option value="">Tous les plans</option>{% for k, l in lib_plan.items() %}<option value="{{ l }}">{{ l }}</option>{% endfor %}<option value="Pas encore de plan">Pas encore de plan</option></select>
 <input type="text" placeholder="Rechercher…" oninput="dsCherche(this.value,'o-moratoires')"></span></h3>
{% if moratoires %}<table class="ds"><thead><tr><th data-tri>Client</th><th data-tri>Plan</th><th data-tri>Signé le</th><th data-tri class="num">Versement</th>
<th class="num">Échéances payées</th><th>Avancement</th><th data-tri class="num">Reste du plan</th><th data-tri>Prochaine échéance</th><th data-tri class="num">Retard</th><th data-tri>Fin du plan</th></tr></thead><tbody>
{% for v in moratoires %}{% set pl = v.plan %}{% set s = v.suivi %}
<tr data-statut="{{ lib_plan[pl.statut] if pl else 'Pas encore de plan' }}">
 <td><a href="{{ url_for('dossiers_page', code=v.code) }}#plan"><b>{{ v.nom }}</b></a><div class="muet">{{ v.code }} · {{ v.responsable }}</div></td>
 <td>{% if pl %}<span class="chip {{ 'reglee' if pl.statut in ('actif','solde') else ('info' if pl.statut in ('propose','valide') else 'retard') }}">{{ lib_plan[pl.statut] }}</span>{% else %}<span class="chip a_venir">Pas encore de plan</span>{% endif %}</td>
 <td data-v="{{ pl.date_signature if pl else '' }}">{{ pl.date_signature|dfr if pl }}</td>
 <td class="num">{% if pl %}{% set n = pl.echeances|rejectattr('libelle')|list %}{{ n[0].montant|fcfa if n }}{% endif %}</td>
 <td class="num">{% if s %}{{ s.lignes|selectattr('statut','equalto','reglee')|list|length }} / {{ s.lignes|length }}{% elif pl %}0 / {{ pl.echeances|length }}{% endif %}</td>
 <td>{% if s %}<div class="prog"><i style="width:{{ (s.avancement*100)|round(1) }}%"></i></div><span class="muet">{{ (s.avancement*100)|round|int }} % payé</span>{% endif %}</td>
 <td class="num" data-v="{{ s.reste if s else 0 }}">{{ s.reste|fcfa if s }}</td>
 <td data-v="{{ s.a_payer.date.isoformat() if s and s.a_payer else '9999' }}">{% if s and s.a_payer %}{{ s.a_payer.date.strftime('%d/%m/%Y') }} · {{ s.a_payer.montant|fcfa }}{% endif %}</td>
 {% set ret = (s.lignes|map(attribute='retard')|max) if s and s.lignes else 0 %}
 <td class="num" data-v="{{ ret }}">{% if ret %}<span class="chip retard">{{ ret }} j{% if s.manquees %} · {{ s.manquees }} manquée(s){% endif %}</span>{% endif %}</td>
 <td data-v="{{ pl.echeances[-1].date if pl and pl.echeances else '' }}">{{ pl.echeances[-1].date|dfr if pl and pl.echeances }}</td>
</tr>{% endfor %}</tbody>
<tfoot><tr><td colspan="6"><b>Total sur les plans signés</b></td><td class="num"><b>{{ stats.reste|fcfa }}</b></td><td colspan="3"></td></tr></tfoot></table>
{% else %}<div class="vide">Aucun client en moratoire. Ouvrez un dossier « Moratoire » et simulez un plan.</div>{% endif %}
</div></div>

<div class="ds-onglet" id="o-promesses"><div class="ds-bloc"><h3 style="display:flex;align-items:center;gap:10px">Promesses de règlement
 <span style="margin-left:auto" class="boutons"><select onchange="dsFiltre(this.value,'o-promesses')"><option value="">Tous les statuts</option>{% for k, l in lib_promesse.items() %}<option value="{{ l }}">{{ l }}</option>{% endfor %}</select>
 <input type="text" placeholder="Rechercher…" oninput="dsCherche(this.value,'o-promesses')"></span></h3>
{% if promesses %}<table class="ds"><thead><tr><th data-tri>Client</th><th data-tri>Échange du</th><th>Interlocuteur</th><th data-tri class="num">Montant promis</th>
<th data-tri>Pour le</th><th data-tri class="num">Payé</th><th data-tri>Statut</th><th></th></tr></thead><tbody>
{% for pr in promesses %}<tr data-statut="{{ lib_promesse[pr.statut] }}">
 <td><a href="{{ url_for('dossiers_page', code=pr.code) }}#promesses"><b>{{ pr.nom }}</b></a><div class="muet">{{ pr.code }} · {{ pr.responsable }}</div></td>
 <td data-v="{{ pr.date_emission }}">{{ pr.date_emission|dfr }}</td>
 <td class="petit">{{ pr.interlocuteur }}{% if pr.canal %} · {{ pr.canal }}{% endif %}{% if pr.resume %}<div class="muet">{{ pr.resume[:110] }}{{ '…' if pr.resume|length > 110 }}</div>{% endif %}</td>
 <td class="num" data-v="{{ pr.montant }}">{{ pr.montant|fcfa }}</td>
 <td data-v="{{ pr.date_promise }}">{{ pr.date_promise|dfr }}{% if pr.statut == 'en_attente' and pr.jours is not none %}<div class="muet">{{ "aujourd'hui" if pr.jours == 0 else ('dans %d j'|format(pr.jours)) }}</div>{% endif %}</td>
 <td class="num" data-v="{{ pr.paye }}">{{ pr.paye|fcfa if pr.paye }}</td>
 <td><span class="chip {{ pr.statut }}">{{ lib_promesse[pr.statut] }}</span></td>
 <td><a class="btn sec" href="{{ url_for('dossiers_page', code=pr.code, mail='promesse', id=pr.id) }}#promesses">✉ Accusé de réception</a></td>
</tr>{% endfor %}</tbody></table>
<p class="muet">Statuts mis à jour avec l'extract des règlements : tenue dès que le montant est payé, non tenue le lendemain de la date promise sans paiement.</p>
{% else %}<div class="vide">Aucune promesse enregistrée. Ajoutez-en une depuis le dossier d'un client (onglet Promesses).</div>{% endif %}
</div></div>
<details class="ds-bloc"><summary style="cursor:pointer;font-weight:600">⚙️ Réglages des alertes, du récap du matin et de l'export</summary>
<form method="post" action="{{ url_for('dossiers_parametres') }}" style="margin-top:14px">
<div class="form2">
 <label>Rappel avant l'échéance (jours)<input type="number" name="avant" value="{{ p.avant }}" min="0"></label>
 <label>Échéance manquée après (jours)<input type="number" name="apres" value="{{ p.apres }}" min="0"></label>
 <label>Courrier de rappel après (jours)<input type="number" name="retard" value="{{ p.retard }}" min="1"></label>
 <label>Durée maximale d'un plan (mois)<input type="number" name="duree_max" value="{{ p.duree_max }}" min="1"></label>
 <label>Acompte proposé (% du dû)<input type="number" name="acompte_pct" value="{{ p.acompte_pct }}" min="0" max="100"></label>
 <label>Dossier partagé pour l'export (vide = recouvrement\sorties)<input type="text" name="dossier_partage" value="{{ p.dossier_partage }}" placeholder="C:\Users\…\OneDrive - kap-expertise\Recouvrement"></label>
</div>
<h4>Récap du matin par Outlook</h4>
<div class="form2">
 <label style="flex-direction:row;align-items:center;gap:8px"><input type="checkbox" name="recap_actif" value="1" {{ 'checked' if p.recap_actif }} style="width:auto"> Envoyer chaque matin</label>
 <label>Votre adresse (seule destinataire)<input type="text" name="recap_adresse" value="{{ p.recap_adresse }}" placeholder="prenom.nom@kap-expertise.com"></label>
 <label>Heure<input type="time" name="recap_heure" value="{{ p.recap_heure }}"></label>
 <label>Contenu<select name="recap_detaille"><option value="1" {{ 'selected' if p.recap_detaille }}>Détaillé (clients et montants)</option><option value="0" {{ 'selected' if not p.recap_detaille }}>Nombre d'alertes seulement</option></select></label>
</div>
<p class="muet">Le récap part par votre Outlook, comme un mail que vous enverriez vous-même : aucun mot de passe enregistré, rien ne sort de la messagerie de KAP.
Si le PC était éteint à l'heure prévue, il part au démarrage de KapFay.{% if p.recap_erreur %} <span class="alerte">Dernier essai : {{ p.recap_erreur }}</span>{% endif %}</p>
<h4>Clause de déchéance du terme (lettre et mails)</h4>
<textarea name="clause" rows="3" style="width:100%">{{ p.clause }}</textarea>
<p class="boutons" style="margin-top:12px"><button type="submit">Enregistrer les réglages</button>
 <button type="submit" class="sec" formaction="{{ url_for('dossiers_recap') }}">✉ Envoyer le récap maintenant</button>
 <button type="submit" class="sec" formaction="{{ url_for('dossiers_export') }}">⬇ Mettre à jour l'export pour les collègues</button>
 <span class="muet">Export : {{ export }}</span></p>
</form></details>
<script>
function dsFiltre(s,o){document.querySelectorAll('#'+o+' tr[data-statut]').forEach(tr=>{tr.dataset.f=(!s||tr.dataset.statut===s)?'':'1';dsMontre(tr);});}
function dsCherche(q,o){q=q.toLowerCase();document.querySelectorAll('#'+o+' tbody tr').forEach(tr=>{tr.dataset.q=tr.textContent.toLowerCase().includes(q)?'':'1';dsMontre(tr);});}
function dsMontre(tr){tr.style.display=(tr.dataset.f||tr.dataset.q)?'none':'';}
function dsOngletListe(o){document.querySelectorAll('.ds-onglet').forEach(d=>d.classList.toggle('on',d.id==='o-'+o));document.querySelectorAll('#liste-onglets a').forEach(a=>a.classList.toggle('on',a.dataset.o===o));}
document.querySelectorAll('#liste-onglets a').forEach(a=>a.addEventListener('click',e=>{e.preventDefault();history.replaceState(null,'','#'+a.dataset.o);dsOngletListe(a.dataset.o);}));
dsOngletListe(['tous','moratoires','promesses'].includes(location.hash.slice(1))?location.hash.slice(1):'tous');
</script>
{% endblock %}"""

PAGE_DOSSIER = r"""{% extends 'base' %}{% block contenu %}""" + CSS + r"""
{% set x = v.x %}{% set pl = v.plan %}{% set s = v.suivi %}
<p><a href="{{ url_for('dossiers_liste') }}">← Tous les dossiers</a> · <a href="{{ url_for('client', code=v.code) }}">Fiche client</a></p>
<div class="ds-tete"><div><h2>{{ v.nom }} <span class="petit">{{ v.code }}</span></h2>
<p class="sous" style="margin:4px 0 0">{{ v.client.email or 'email non renseigné' }}{% if v.responsable %} · Responsable : {{ v.responsable }}{% endif %}{% if x.cree %} · dossier ouvert le {{ x.cree|dfr }}{% endif %}</p></div>
<div class="droite"><form method="post" action="{{ url_for('dossiers_statut', code=v.code) }}" class="boutons">
 <span class="pill {{ x.statut.split(' ')[0] }}">{{ x.statut }}</span>
 <select name="statut" onchange="this.form.submit()" title="Changer le statut du dossier">{% for st in statuts %}<option {{ 'selected' if st==x.statut }}>{{ st }}</option>{% endfor %}</select>
</form></div></div>
{% if msg %}<div class="msg">{{ msg }}</div>{% endif %}{% if err %}<div class="err">{{ err }}</div>{% endif %}
<div class="ds-cartes">
 <div class="ds-carte accent"><b>{{ v.du_guindy|fcfa }}</b><span>FCFA dus dans Guindy</span></div>
 {% if s %}<div class="ds-carte"><b>{{ s.reste|fcfa }}</b><span>reste à payer sur le plan · {{ (s.avancement*100)|round|int }} % payé</span><div class="prog" style="margin-top:6px"><i style="width:{{ (s.avancement*100)|round(1) }}%"></i></div></div>
 <div class="ds-carte {{ 'alerte' if s.a_payer and s.a_payer.date < aujourd_hui_d }}"><b>{{ s.a_payer.montant|fcfa if s.a_payer else '—' }}</b><span>{% if s.a_payer %}attendus le {{ s.a_payer.date.strftime('%d/%m/%Y') }}{% else %}plan soldé{% endif %}</span></div>
 {% elif pl %}<div class="ds-carte"><b>{{ lib_plan[pl.statut] }}</b><span>plan de règlement</span></div>{% endif %}
 <div class="ds-carte"><b>{{ '%d / %d'|format(v.tenues, v.faites) if v.faites else '—' }}</b><span>promesses tenues / faites</span></div>
</div>
{% if v.alertes %}<div class="ds-bloc"><ul class="ds-alertes">{% for a in v.alertes %}
<li><span class="chip {{ a.niveau }}">{{ {'crit':'Urgent','warn':'À traiter','info':'Info','ok':'Bonne nouvelle'}[a.niveau] }}</span><span class="quoi">{{ a.texte }}</span><span class="act">{{ a.action }}</span></li>{% endfor %}</ul></div>{% endif %}

<div class="ds-onglets">
 <a href="#plan" data-o="plan">Plan de règlement</a><a href="#promesses" data-o="promesses">Promesses ({{ v.promesses|length }})</a><a href="#journal" data-o="journal">Journal et documents</a>
</div>

<!-- ============================================================ PLAN -->
<div class="ds-onglet" id="o-plan">
{% if not nouveau %}
<div class="ds-bloc">
 {% if pl.source == 'excel' %}<div class="bandeau-ds" style="border-color:#bfe3df;border-left-color:#1b6f84;margin-bottom:12px">
 <b>📗 Plan saisi dans le fichier Excel</b><span class="petit">onglet Plans, ligne {{ pl.ligne }}{% if pl.commentaire %} · {{ pl.commentaire }}{% endif %}. Pour modifier le plan, modifiez la ligne dans l'Excel : KapFay la relit dès l'enregistrement. Le statut peut aussi se changer avec les boutons ci-dessous.</span>
 <form method="post" action="{{ url_for('dossiers_excel_ouvrir') }}" style="margin:0 0 0 auto"><button class="sec" type="submit">Ouvrir l'Excel</button></form></div>{% endif %}
 <h3 style="display:flex;gap:10px;align-items:center">Plan de règlement{% if pl.version > 1 %} · avenant n°{{ pl.version - 1 }}{% endif %}
  <span class="muet" style="font-weight:400">{% if pl.cree %}créé le {{ pl.cree|dfr }}{% endif %}{% if pl.date_signature %}{{ ' · ' if pl.cree }}signé le {{ pl.date_signature|dfr }}{% endif %}</span></h3>
 <div class="etapes">{% set idx = {'propose':0,'valide':1,'actif':2,'solde':3}[pl.statut] %}
  {% for k, lib in etapes %}<div class="{{ 'fait' if loop.index0 < idx else '' }} {{ 'ici' if loop.index0 == idx else '' }}">{{ lib }}</div>{% endfor %}</div>
 {% if pl.source != 'excel' %}<form method="post" action="{{ url_for('dossiers_plan_action', code=v.code, pid=pl.id) }}" class="boutons">
  {% if pl.statut == 'propose' %}<button name="action" value="valider" class="ok">✓ Validé par la direction</button>
   <button name="action" value="refuser" class="danger" onclick="return confirm('Marquer ce plan comme refusé ?')">Refusé</button>
  {% elif pl.statut == 'valide' %}<label class="petit">Date de signature</label><input type="date" name="date_signature" value="{{ aujourd_hui }}">
   <button name="action" value="signer" class="ok">✍ Signé par le client : activer le suivi</button>
   <button name="action" value="refuser" class="danger" onclick="return confirm('Le client a refusé le plan ?')">Refusé par le client</button>
  {% elif pl.statut == 'actif' %}{% if sp and sp.solde %}<button name="action" value="solder" class="ok">✓ Solder le plan</button>{% endif %}
   <a class="btn sec" href="{{ url_for('dossiers_page', code=v.code, nouveau=1) }}#plan">＋ Avenant (nouvelle version)</a>
   {% if sp and sp.manquees >= 2 %}<button name="action" value="caduc" class="danger" onclick="return confirm('Déclarer le plan caduc (déchéance du terme) ? Le client reviendra dans la relance.')">Déchéance : plan caduc</button>{% endif %}
  {% endif %}
  {% if pl.statut in ('propose','valide') %}<a class="btn sec" href="{{ url_for('dossiers_page', code=v.code, nouveau=1) }}#plan">✎ Refaire une simulation</a>{% endif %}
 </form>{% else %}<p class="boutons"><a class="btn sec" href="{{ url_for('dossiers_page', code=v.code, nouveau=1) }}#plan">🧮 Simuler un nouveau plan</a>
 <span class="muet">Le simulateur aide à choisir les montants ; reportez ensuite le plan retenu dans l'Excel.</span></p>{% endif %}
 {% if pl.source == 'excel' and pl.statut in ('propose','valide') %}<form method="post" action="{{ url_for('dossiers_plan_excel', code=v.code) }}" class="boutons">
  {% if pl.statut == 'propose' %}<button name="action" value="valider" class="ok">✓ Validé par la direction</button>
   <button name="action" value="refuser" class="danger" onclick="return confirm('Marquer ce plan comme refusé ?')">Refusé</button>
  {% else %}<label class="petit">Date de signature</label><input type="date" name="date_signature" value="{{ aujourd_hui }}">
   <button name="action" value="signer" class="ok">✍ Signé par le client : activer le suivi</button>
   <button name="action" value="refuser" class="danger" onclick="return confirm('Le client a refusé le plan ?')">Refusé par le client</button>
  {% endif %}<span class="muet">Le statut est écrit dans l'Excel (ligne {{ pl.ligne }}), avec une copie de sauvegarde avant.</span></form>{% endif %}
 <h4>Documents et mails</h4>
 <div class="boutons">
  <form method="get" action="{{ url_for('dossiers_lettre', code=v.code, pid=pl.id) }}" style="display:inline-flex;gap:4px;margin:0">
   <select name="civ" title="Formule d'appel"><option>Monsieur</option><option>Madame</option><option>Madame, Monsieur</option></select>
   <button class="sec" type="submit">📄 Plan de règlement (Word)</button></form>
  <a class="btn sec" href="{{ url_for('dossiers_excel', code=v.code, pid=pl.id) }}">📊 Échéancier (Excel)</a>
  <button class="sec" onclick="dsMail('{{ 'avenant' if pl.version > 1 else 'confirmation' }}','{{ pl.id }}')">✉ Mail de confirmation du plan</button>
  {% if pl.statut == 'actif' %}
   <span class="boutons"><select id="paiement_choisi" title="Paiement à accuser">{% for p in paiements %}<option value="{{ loop.index0 }}">{{ p[0].strftime('%d/%m/%Y') }} · {{ p[1]|fcfa }} FCFA{{ ' · ' + p[2] if p[2] }}</option>{% else %}<option value="">Aucun paiement reçu depuis le plan</option>{% endfor %}</select>
   <button class="sec" onclick="dsMail('reglement','{{ pl.id }}')" {{ 'disabled' if not paiements }}>✉ Accusé de réception du règlement</button></span>
   <button class="sec" onclick="dsMail('rappel','{{ pl.id }}')">✉ Rappel courtois</button>
   <button class="sec" onclick="dsMail('impaye','{{ pl.id }}')">✉ Échéance impayée</button>
   {% if sp and sp.manquees >= 1 %}<a class="btn sec" href="{{ url_for('dossiers_demeure', code=v.code, pid=pl.id) }}">📄 Mise en demeure (Word)</a>
   <button class="sec" onclick="dsMail('demeure','{{ pl.id }}')">✉ Mise en demeure</button>{% endif %}
  {% endif %}
 </div>
</div>
<div class="ds-bloc"><h3>Échéancier{% if sp %} et paiements{% endif %}</h3>
 {% set editable = pl.statut == 'propose' and pl.source != 'excel' %}
 {% if editable %}<form method="post" action="{{ url_for('dossiers_echeances', code=v.code, pid=pl.id) }}">{% endif %}
 <table class="ds"><thead><tr><th>Date</th><th>Libellé</th><th class="num">Honoraires ajoutés</th><th class="num">Somme à régler</th><th class="num">Somme restante</th>
 {% if sp %}<th class="num">Payé</th><th>Statut</th>{% endif %}</tr></thead><tbody>
 {% for e in pl.echeances %}{% set l = sp.lignes[loop.index0] if sp else None %}
 <tr class="{{ l.statut if l }}"><td>{% if editable %}<input type="date" name="date" value="{{ e.date[:10] }}">{% else %}{{ e.date|dfr }}{% endif %}</td>
  <td class="petit">{{ e.libelle }}</td><td class="num">{{ e.honoraires|fcfa if e.honoraires }}</td>
  <td class="num">{% if editable %}<input type="text" name="montant" value="{{ e.montant|round|int }}" style="width:110px;text-align:right">{% else %}{{ e.montant|fcfa }}{% endif %}</td>
  <td class="num">{{ e.restant|fcfa }}</td>
  {% if sp %}<td class="num">{{ l.paye|fcfa if l.paye }}</td><td>{% if l.statut == 'reglee' %}<span class="chip reglee">✓ Réglé le {{ l.date_reglement.strftime('%d/%m/%Y') }}</span>
   {% elif l.statut == 'partielle' %}<span class="chip partielle">Partiel · reste {{ l.reste|fcfa }}</span>
   {% elif l.statut == 'retard' %}<span class="chip retard">En retard de {{ l.retard }} j</span>{% else %}<span class="chip a_venir">À venir</span>{% endif %}</td>{% endif %}</tr>
 {% endfor %}</tbody>
 <tfoot><tr><td colspan="3"><b>Total</b></td><td class="num"><b>{{ pl.echeances|sum(attribute='montant')|fcfa }}</b></td><td></td>{% if sp %}<td class="num"><b>{{ sp.total_paye|fcfa }}</b></td><td></td>{% endif %}</tr></tfoot></table>
 {% if editable %}<p class="boutons" style="margin-top:10px"><button type="submit" class="sec">Enregistrer les dates et montants modifiés</button>
  <span class="muet">Les sommes restantes se recalculent ; la dernière échéance ne s'ajuste pas toute seule si vous modifiez un montant.</span></p></form>{% endif %}
 {% if sp and sp.trop_paye > 0.5 %}<p class="muet">Le client a versé {{ sp.trop_paye|fcfa }} FCFA de plus que le total du plan.</p>{% endif %}
</div>
{% if sp %}<div class="ds-bloc"><h3>Paiements reçus</h3>
 {% if sp.source == 'pointage' %}
 <p class="muet" style="margin-top:-6px">Paiements pointés dans l'onglet Paiements de l'Excel : ce sont eux qui cochent les échéances. Le trop-payé réduit l'échéance suivante ; le manque s'y ajoute.</p>
 <table class="ds"><thead><tr><th>Date</th><th class="num">Montant</th><th>Mode</th><th>Référence</th><th>Échéance visée</th><th>Commentaire</th></tr></thead><tbody>
 {% for p in pointes %}<tr><td>{{ p.date.strftime('%d/%m/%Y') }}</td><td class="num">{{ p.montant|fcfa }}</td><td>{{ p.mode }}</td><td class="petit">{{ p.reference }}</td><td>{{ p.echeance|dfr }}</td><td class="petit">{{ p.commentaire }}</td></tr>{% endfor %}
 </tbody></table>
 {% if non_pointes %}<h4>Règlements Guindy non pointés <span class="chip info">à vérifier</span></h4>
 <p class="muet" style="margin-top:-4px">Ils sont dans Guindy depuis le début du plan mais pas dans l'onglet Paiements. Si l'un d'eux paie une échéance, ajoutez-le dans l'Excel.</p>
 <table class="ds"><thead><tr><th>Date</th><th class="num">Montant</th><th>Mode</th><th>Pièce</th></tr></thead><tbody>
 {% for d, m, mo, pi in non_pointes %}<tr><td>{{ d.strftime('%d/%m/%Y') }}</td><td class="num">{{ m|fcfa }}</td><td>{{ mo }}</td><td class="petit">{{ pi }}</td></tr>{% endfor %}</tbody></table>{% endif %}
 {% else %}<div class="bandeau-ds" style="border-color:#f6dcae;border-left-color:#ef6c00"><b>Suivi provisoire</b>
 <span class="petit">Aucun paiement pointé dans l'Excel pour ce client : KapFay utilise en attendant les règlements Guindy depuis le {{ (pl.params.compter_depuis or '')|dfr }}. Pointez les paiements dans l'onglet Paiements pour un suivi exact.</span></div>
 <table class="ds"><thead><tr><th>Date</th><th class="num">Montant</th><th>Mode</th><th>Pièce</th></tr></thead><tbody>
 {% for d, m, mo, pi in paiements %}<tr><td>{{ d.strftime('%d/%m/%Y') }}</td><td class="num">{{ m|fcfa }}</td><td>{{ mo }}</td><td class="petit">{{ pi }}</td></tr>{% else %}<tr><td colspan="4" class="muet">Aucun règlement dans Guindy depuis le début du plan.</td></tr>{% endfor %}</tbody></table>
 {% endif %}
</div>{% endif %}
{% else %}
<!-- -------------------------------------------- SIMULATEUR -->
<div class="ds-bloc">
 <h3>{{ 'Avenant : nouvelle simulation' if pl and pl.statut == 'actif' else 'Simuler un plan de règlement' }}</h3>
 <p class="muet" style="margin-top:-6px">Réglez les paramètres, comparez jusqu'à 3 scénarios, puis choisissez-en un : il devient un plan « proposé », à faire valider par la direction.</p>
 <h4>1. Pièces à inclure dans le plan</h4>
 <div class="factures"><table class="ds"><thead><tr><th style="width:30px"><input type="checkbox" checked onchange="document.querySelectorAll('.fac').forEach(c=>{c.checked=this.checked});dsDu();dsCalc()"></th>
 <th>Pièce</th><th>Date</th><th>Nature</th><th class="num">Solde</th></tr></thead><tbody>
 {% for p in pieces %}<tr><td><input type="checkbox" class="fac" value="{{ p.numero }}" data-m="{{ p.solde }}" checked onchange="dsDu();dsCalc()"></td><td>{{ p.numero }}</td><td>{{ p.date|d }}</td><td class="petit">{{ (p.nature or '')[:70] }}</td><td class="num">{{ p.solde|fcfa }}</td></tr>
 {% else %}<tr><td colspan="5" class="muet">Aucune pièce impayée dans Guindy pour ce client.</td></tr>{% endfor %}</tbody></table></div>
 <h4>2. Paramètres</h4>
 <div class="form2" id="sim">
  <label>Dû arrêté (FCFA)<input type="text" name="du" id="du" value="{{ pieces|sum(attribute='solde')|round|int }}"></label>
  <label>Arrêté au<input type="date" name="date_arrete" value="{{ aujourd_hui }}"></label>
  <label>Honoraires qui s'ajoutent (FCFA)<input type="text" name="hon_montant" value="{{ hon.montant|round|int if hon else 0 }}"></label>
  <label>Facturés<select name="hon_period">{% for k, l in [('mensuel','chaque mois'),('trimestriel','chaque trimestre'),('annuel','chaque année'),('aucun','aucun honoraire')] %}<option value="{{ k }}" {{ 'selected' if (hon.period if hon else 'mensuel')==k }}>{{ l }}</option>{% endfor %}</select></label>
  <label>Moment de facturation<select name="hon_moment"><option value="fin">fin de période</option><option value="debut">début de période</option></select></label>
  <label>Première échéance<input type="date" name="premiere" value="{{ fin_mois }}"></label>
  <label>Échéances suivantes<select name="rythme" onchange="dsRythme(this.value)"><option value="fin_mois">chaque fin de mois</option><option value="jour_fixe">un jour fixe du mois</option><option value="libre">dates libres</option></select></label>
  <label id="l_jour" style="display:none">Jour du mois<input type="number" name="jour" value="15" min="1" max="31"></label>
  <label id="l_libres" style="display:none">Dates libres (une par ligne, JJ/MM/AAAA)<textarea name="dates_libres" rows="3"></textarea></label>
  <label>Arrondi<select name="arrondi"><option value="1000">1 000 FCFA</option><option value="500">500 FCFA</option></select></label>
  <label style="flex-direction:row;align-items:center;gap:8px"><input type="checkbox" name="acompte" value="1" id="acompte" checked style="width:auto"> Acompte de {{ p.acompte_pct }} % à la signature <span class="chip warn">à valider</span></label>
  <label>Montant de l'acompte<input type="text" name="acompte_montant" id="acompte_montant" value=""></label>
  <label>Date de signature (acompte)<input type="date" name="date_signature" value="{{ aujourd_hui }}"></label>
 </div>
 {% if hon %}<p class="muet">Honoraires proposés d'après les factures des 12 derniers mois : {{ hon.montant|fcfa }} FCFA, {{ hon.nb }} fois ({{ hon.period }}). Vérifiez-les.</p>{% endif %}
 <h4>3. Scénarios <span class="muet" style="font-weight:400">· maximum {{ p.duree_max }} mois</span></h4>
 <div class="scenarios">{% for k, val, lib in [('montant', hon_v, 'Versement fixe'), ('duree', 12, 'Nombre d\'échéances'), ('duree', 6, 'Nombre d\'échéances')] %}
  <div class="scen" id="scen{{ loop.index0 }}">
   <div class="entete"><select class="obj" onchange="dsCalc()"><option value="montant" {{ 'selected' if k=='montant' }}>Versement de</option><option value="duree" {{ 'selected' if k=='duree' }}>Nombre d'échéances</option><option value="fin">Finir le</option></select>
   <input class="val" value="{{ val }}" oninput="dsCalcSoon()"></div>
   <div class="res"><span class="muet">Calcul…</span></div>
   <button class="choisir" onclick="dsChoisir({{ loop.index0 }})" disabled>Choisir ce scénario</button>
  </div>{% endfor %}</div>
</div>
{% endif %}
{% if anciens %}<details class="ds-bloc"><summary style="cursor:pointer;font-weight:600">Versions précédentes ({{ anciens|length }})</summary>
<table class="ds" style="margin-top:10px"><thead><tr><th>Version</th><th>Créée le</th><th>Statut</th><th class="num">Total</th><th></th></tr></thead><tbody>
{% for a in anciens %}<tr><td>{{ 'Plan initial' if a.version == 1 else 'Avenant n°%d'|format(a.version-1) }}</td><td>{{ a.cree|dfr }}</td><td>{{ lib_plan[a.statut] }}</td>
<td class="num">{{ a.echeances|sum(attribute='montant')|fcfa }}</td><td><a href="{{ url_for('dossiers_lettre', code=v.code, pid=a.id) }}">Lettre</a> · <a href="{{ url_for('dossiers_excel', code=v.code, pid=a.id) }}">Excel</a></td></tr>{% endfor %}
</tbody></table></details>{% endif %}
</div>

<!-- ============================================================ PROMESSES -->
<div class="ds-onglet" id="o-promesses">
<div class="ds-bloc"><h3>Nouvelle promesse de règlement</h3>
<form method="post" action="{{ url_for('dossiers_promesse', code=v.code) }}">
<div class="form2">
 <label>Date de l'échange (émission)<input type="date" name="date_emission" value="{{ ech.date_echange_iso or aujourd_hui }}" required></label>
 <label>Interlocuteur<input type="text" name="interlocuteur" value="{{ ech.interlocuteur or '' }}" placeholder="ex. M. Diallo, gérant"></label>
 <label>Canal<select name="canal">{% for c in ['Appel','Mail','Visite','WhatsApp','Courrier'] %}<option>{{ c }}</option>{% endfor %}</select></label>
 <label>Montant promis (FCFA)<input type="text" name="montant" value="{{ ech.montant or '' }}" required></label>
 <label>Date de paiement promise<input type="date" name="date_promise" value="{{ ech.date_promesse_iso or '' }}" required></label>
</div>
<label class="petit" style="display:block;margin-top:10px">Résumé de l'échange (repris dans le mail d'accusé de réception)
<textarea name="resume" rows="3" style="width:100%">{{ ech.resume or '' }}</textarea></label>
{% if ech.resume %}<p class="muet">Champs pré-remplis avec le dernier échange enregistré sur la fiche client (résumé IA). Relisez avant d'enregistrer.</p>{% endif %}
<p class="boutons"><button type="submit">Enregistrer la promesse</button></p></form></div>
<div class="ds-bloc"><h3>Historique des promesses</h3>
{% if v.promesses %}<table class="ds"><thead><tr><th>Émise le</th><th>Interlocuteur</th><th class="num">Montant promis</th><th>Pour le</th><th class="num">Payé</th><th>Statut</th><th></th></tr></thead><tbody>
{% for pr in v.promesses|reverse %}<tr><td>{{ pr.date_emission|dfr }}</td><td class="petit">{{ pr.interlocuteur }}{% if pr.canal %} · {{ pr.canal }}{% endif %}{% if pr.resume %}<div class="muet">{{ pr.resume[:140] }}</div>{% endif %}</td>
<td class="num">{{ pr.montant|fcfa }}</td><td>{{ pr.date_promise|dfr }}</td><td class="num">{{ pr.paye|fcfa if pr.paye }}</td>
<td><span class="chip {{ pr.statut }}">{{ lib_promesse[pr.statut] }}</span></td>
<td class="boutons"><button class="sec" onclick="dsMail('promesse','{{ pr.id }}')">✉ Accusé de réception</button>
{% if pr.source == 'excel' %}<span class="chip info" title="Saisie dans l'onglet Promesses de l'Excel">Excel</span>{% else %}<form method="post" action="{{ url_for('dossiers_promesse_action', code=v.code, prid=pr.id) }}" style="margin:0">{% if pr.statut != 'annulee' %}<button name="action" value="annuler" class="sec" title="La promesse ne compte plus">Annuler</button>{% endif %}</form>{% endif %}</td></tr>
{% endfor %}</tbody></table>{% else %}<div class="vide">Aucune promesse enregistrée.</div>{% endif %}
<p class="muet">Le statut se met à jour tout seul avec l'extract des règlements : tenue dès que le montant est payé, non tenue le lendemain de la date promise sans paiement.</p></div>
</div>

<!-- ============================================================ JOURNAL -->
<div class="ds-onglet" id="o-journal">
<div class="ds-bloc"><h3>Suivi du dossier</h3>
<form method="post" action="{{ url_for('dossiers_statut', code=v.code) }}">
<input type="hidden" name="statut" value="{{ x.statut }}">
<div class="form2">
 <label>Avocat ou huissier (contentieux)<input type="text" name="intervenant" value="{{ (x.contentieux or {}).intervenant }}"></label>
 <label>Date de transmission<input type="date" name="date_transmission" value="{{ (x.contentieux or {}).date }}"></label>
</div>
<label class="petit" style="display:block;margin-top:10px">Notes internes<textarea name="notes" rows="3" style="width:100%">{{ x.notes }}</textarea></label>
<p class="boutons"><button type="submit">Enregistrer</button></p></form></div>
<div class="ds-bloc"><h3>Ajouter au journal</h3>
<form method="post" action="{{ url_for('dossiers_journal', code=v.code) }}" enctype="multipart/form-data" class="boutons">
 <input type="text" name="texte" placeholder="Note : appel, décision de la direction…" style="flex:1;min-width:260px">
 <input type="file" name="fichier" title="Plan signé scanné, mail reçu…">
 <label class="petit"><input type="checkbox" name="plan_signe" value="1"> c'est le plan signé</label>
 <button type="submit">Ajouter</button></form></div>
<div class="ds-bloc"><h3>Journal</h3>
<table class="ds"><thead><tr><th style="width:140px">Date</th><th style="width:160px">Type</th><th>Détail</th><th>Fichier</th></tr></thead><tbody>
{% for j in x.journal|reverse %}<tr><td class="petit">{{ j.date.replace('T',' ')[:16] }}</td><td>{{ j.type }}</td><td>{{ j.texte }}</td>
<td>{% if j.fichier %}<a href="{{ url_for('dossiers_fichier', code=v.code, chemin=j.fichier) }}">{{ j.fichier.split('/')[-1] }}</a>{% endif %}</td></tr>{% endfor %}</tbody></table></div>
</div>

<!-- ============================================================ APERÇU DES MAILS -->
<div class="modal" id="modal"><div class="boite"><header><b id="m_objet">Aperçu du mail</b><span class="muet" id="m_a" style="margin-left:auto"></span></header>
<iframe id="m_frame"></iframe>
<footer><span class="muet" style="margin-right:auto">Outlook s'ouvre sur un brouillon : vous relisez, puis vous cliquez sur Envoyer. Une copie est gardée au journal.</span>
<button class="sec" onclick="document.getElementById('modal').classList.remove('on')">Fermer</button><button id="m_go" onclick="dsPreparer()" style="white-space:nowrap">Ouvrir dans Outlook</button></footer></div></div>

<script>
const DS_CODE={{ v.code|tojson }};
function dsOnglet(o){document.querySelectorAll('.ds-onglet').forEach(d=>d.classList.toggle('on',d.id==='o-'+o));document.querySelectorAll('.ds-onglets a').forEach(a=>a.classList.toggle('on',a.dataset.o===o));}
document.querySelectorAll('.ds-onglets a').forEach(a=>a.addEventListener('click',e=>{e.preventDefault();history.replaceState(null,'','#'+a.dataset.o);dsOnglet(a.dataset.o);}));
dsOnglet((location.hash||'#plan').slice(1)||'plan');
(()=>{const q=new URLSearchParams(location.search);if(q.get('mail')&&q.get('id'))setTimeout(()=>dsMail(q.get('mail'),q.get('id')),300);})();
let _mail={};
function dsMail(kind,id){const sel=document.getElementById('paiement_choisi');_mail={kind:kind,id:id,paiement:sel?sel.value:''};
 const q=new URLSearchParams(_mail);fetch('/dossiers/'+encodeURIComponent(DS_CODE)+'/apercu?'+q).then(r=>r.json()).then(d=>{
 if(d.erreur){toast(d.erreur);return;}document.getElementById('m_objet').textContent=d.objet;document.getElementById('m_a').textContent=d.a?('À : '+d.a):'Adresse du client absente de Guindy';
 document.getElementById('m_frame').srcdoc=d.html;document.getElementById('modal').classList.add('on');});}
function dsPreparer(){const b=document.getElementById('m_go');b.disabled=true;b.textContent='Ouverture…';
 fetch('/dossiers/'+encodeURIComponent(DS_CODE)+'/mail',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(_mail)})
 .then(r=>r.json()).then(d=>{b.disabled=false;b.textContent='Ouvrir dans Outlook';toast(d.message);if(d.telecharger)location.href=d.telecharger;
 document.getElementById('modal').classList.remove('on');}).catch(e=>{b.disabled=false;toast('Erreur : '+e);});}
// ---------------- simulateur
function dsRythme(v){document.getElementById('l_jour').style.display=v==='jour_fixe'?'':'none';document.getElementById('l_libres').style.display=v==='libre'?'':'none';dsCalc();}
function dsParams(){const p={};document.querySelectorAll('#sim [name]').forEach(i=>{p[i.name]=i.type==='checkbox'?i.checked:i.value;});
 p.factures=[...document.querySelectorAll('.fac:checked')].map(c=>c.value);return p;}
const PCT={{ p.acompte_pct }};let _acManuel=false;
document.addEventListener('input',e=>{if(e.target.id==='acompte_montant')_acManuel=true;});
function dsDu(){const cs=[...document.querySelectorAll('.fac')];if(!cs.length)return;let t=0;cs.forEach(c=>{if(c.checked)t+=parseFloat(c.dataset.m||0)});document.getElementById('du').value=Math.round(t);}
let _t=null;function dsCalcSoon(){clearTimeout(_t);_t=setTimeout(dsCalc,350);}
let _res=[];
function f(x){return Math.round(x||0).toLocaleString('fr-FR');}
function dsCalc(){if(!document.getElementById('sim'))return;
 const du=parseFloat((document.getElementById('du').value||'0').replace(/\s/g,''))||0;
 if(!_acManuel)document.getElementById('acompte_montant').value=Math.ceil(du*PCT/100/1000)*1000;
 const p=dsParams();const scen=[...document.querySelectorAll('.scen')].map(s=>({objectif:s.querySelector('.obj').value,valeur:s.querySelector('.val').value}));
 fetch('/dossiers/'+encodeURIComponent(DS_CODE)+'/simuler',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({params:p,scenarios:scen})})
 .then(r=>r.json()).then(d=>{_res=d.scenarios;d.scenarios.forEach((r,i)=>{const box=document.querySelector('#scen'+i+' .res'),btn=document.querySelector('#scen'+i+' .choisir');
  if(r.erreur){box.innerHTML='<div class="erreur">'+r.erreur+'</div>';btn.disabled=true;return;}
  let h='<div class="grand">'+f(r.versement)+' <span class="muet">FCFA</span></div><dl>'+
   (r.acompte?'<dt>Acompte</dt><dd>'+f(r.acompte)+'</dd>':'')+
   '<dt>Échéances</dt><dd>'+r.nb+'</dd><dt>Dernière</dt><dd>'+f(r.derniere)+' le '+r.fin+'</dd>'+
   '<dt>Durée</dt><dd>'+r.mois+' mois</dd><dt>Total versé</dt><dd>'+f(r.total)+'</dd><dt>dont honoraires</dt><dd>'+f(r.part_honoraires)+'</dd>'+
   '<dt>dont arriéré</dt><dd>'+f(r.part_arriere)+'</dd></dl>';
  if(r.trop_long)h+='<div class="attention">⚠ Dépasse {{ p.duree_max }} mois'+(r.minimum_12?' : versement minimum pour tenir le délai '+f(r.minimum_12)+' FCFA':'')+'</div>';
  box.innerHTML=h;btn.disabled=false;});}).catch(()=>{});}
function dsChoisir(i){const r=_res[i];if(!r||r.erreur)return;document.querySelectorAll('.scen').forEach((s,k)=>s.classList.toggle('choisi',k===i));
 const p=dsParams();const s=document.querySelectorAll('.scen')[i];
 fetch('/dossiers/'+encodeURIComponent(DS_CODE)+'/plan',{method:'POST',headers:{'Content-Type':'application/json'},
  body:JSON.stringify({params:p,objectif:s.querySelector('.obj').value,valeur:s.querySelector('.val').value})})
 .then(r=>r.json()).then(d=>{if(d.erreur){toast(d.erreur);return;}location.href=d.url;});}
document.querySelectorAll('#sim input,#sim select,#sim textarea').forEach(i=>i.addEventListener(i.tagName==='SELECT'||i.type==='checkbox'||i.type==='date'?'change':'input',dsCalcSoon));
dsCalc();
</script>
{% endblock %}"""

BLOC_FICHE = r"""
{% set dv = dossier_vue(c.code) %}
<div style="background:#fff;border:1px solid var(--bord);border-left:5px solid {{ '#c62828' if dv and dv.alertes|selectattr('niveau','in',['crit','warn'])|list else '#1b6f84' }};border-radius:8px;padding:10px 14px;margin:10px 0;display:flex;gap:12px;align-items:center;flex-wrap:wrap">
{% if dv %}<b>🛡️ Dossier sensible</b><span style="border-radius:999px;padding:1px 10px;background:#e3f2f1;color:#0f5f5a;font-size:12px;font-weight:600">{{ dv.x.statut }}</span>
 {% if dv.suivi %}<span class="petit">Plan signé · {{ (dv.suivi.avancement*100)|round|int }} % payé · reste {{ dv.suivi.reste|fcfa }} FCFA{% if dv.suivi.a_payer %} · prochaine échéance {{ dv.suivi.a_payer.date.strftime('%d/%m/%Y') }} ({{ dv.suivi.a_payer.montant|fcfa }}){% endif %}</span>
 {% elif dv.plan %}<span class="petit">Plan {{ dv.plan.statut }}</span>{% endif %}
 {% for a in dv.alertes if a.niveau in ('crit','warn') %}<span class="alerte">⚠ {{ a.texte }}</span>{% endfor %}
 <a class="btn sec" style="margin-left:auto" href="{{ url_for('dossiers_page', code=c.code) }}">Ouvrir le dossier</a>
{% else %}<span class="petit">Client en difficulté de paiement ? Enregistrez une promesse ou préparez un moratoire.</span>
 <form method="post" action="{{ url_for('dossiers_nouveau') }}" style="margin:0 0 0 auto" class="boutons"><input type="hidden" name="client" value="{{ c.code }}">
 <select name="statut">{% for s in ['Promesse','Moratoire','Litige','Contentieux','Dissolution','Rupture de collaboration'] %}<option>{{ s }}</option>{% endfor %}</select>
 <button type="submit" class="sec">🛡️ Ouvrir un dossier sensible</button></form>{% endif %}
</div>"""

BANDEAU = r"""{% set nb = dossiers_nb_alertes() %}{% if nb %}<div class="bandeau-ds" style="display:flex;gap:10px;align-items:center;background:#fff;border:1px solid #f5c2bd;border-left:5px solid #c62828;border-radius:8px;padding:10px 14px;margin-bottom:14px">
<b>🛡️ {{ nb }} alerte(s) sur les dossiers sensibles</b><span class="petit">échéances manquées, promesses non tenues…</span>
<a class="btn sec" style="margin-left:auto" href="{{ url_for('dossiers_liste') }}">Voir</a></div>{% endif %}"""


# ======================================================================= installation dans KapFay
def installer(app, rendre, m, ETAT):
    app.jinja_loader.mapping['dossiers_liste'] = PAGE_LISTE
    app.jinja_loader.mapping['dossiers_page'] = PAGE_DOSSIER
    app.jinja_loader.mapping['dossier_bloc'] = BLOC_FICHE
    app.jinja_loader.mapping['dossiers_bandeau'] = BANDEAU

    @app.template_filter('dfr')
    def _dfr(x):
        return C.fr(C.en_date(x))

    def dn():
        return ETAT.get('donnees')

    app.jinja_env.globals['dossiers_nb_alertes'] = lambda: nb_alertes(dn())

    def _vue_fiche(code):
        x = dossier(code)
        return vue(code, x, dn()) if x else None
    app.jinja_env.globals['dossier_vue'] = _vue_fiche

    # --- pas de relance pendant un plan respecté ou une promesse en attente
    if not getattr(m.charger_donnees, '_dossiers', False):
        orig = m.charger_donnees

        def charger_donnees(*a, **k):
            d = orig(*a, **k)
            try:
                ajuster_suggestions(d)
                if tous():
                    threading.Thread(target=lambda: _export_silencieux(d), daemon=True).start()
            except Exception:
                logging.exception('Dossiers sensibles : ajustement des suggestions')
            return d
        charger_donnees._dossiers = True
        m.charger_donnees = charger_donnees
    if ETAT.get('donnees') is not None:
        try:
            ajuster_suggestions(ETAT['donnees'])
        except Exception:
            logging.exception('Dossiers sensibles')

    # --- présentation direction : les statuts des dossiers remplacent les saisies à la main
    try:
        import kapfay_presentation as KP
        if not getattr(KP.charger_saisie, '_dossiers', False):
            orig_s = KP.charger_saisie

            def charger_saisie():
                d = orig_s()
                try:
                    st = statuts_pour_presentation()
                    if st:
                        saisis = {s.get('cc') for s in d.get('statuts', [])}
                        # une simple promesse ne remplace pas un statut saisi à la main (ex. un moratoire déjà noté)
                        st = {k: v for k, v in st.items() if not (v.pop('_faible', False) and k in saisis)}
                        garde = [s for s in d.get('statuts', []) if s.get('cc') not in st]
                        d['statuts'] = garde + list(st.values())
                except Exception:
                    logging.exception('Dossiers sensibles : statuts de la présentation')
                return d
            charger_saisie._dossiers = True
            charger_saisie.__wrapped__ = orig_s
            KP.charger_saisie = charger_saisie
    except Exception:
        logging.exception('Dossiers sensibles : présentation')

    # --- KPI : objectif d'un client en moratoire = échéances du mois
    try:
        import rec_maj
        if not getattr(rec_maj.main, '_dossiers', False):
            orig_m = rec_maj.main

            def main(*a, **k):
                r = orig_m(*a, **k)
                try:
                    import rec_moteur
                    base = k.get('base') or os.path.join(ICI, 'recouvrement')
                    deb = rec_moteur.Params(os.path.join(base, 'parametres_recouvrement.xlsx')).debut
                    for f in r.get('fichiers', []):
                        if os.path.basename(f).startswith('KPI'):
                            n = appliquer_moratoires_kpi(f, deb.date())
                            if n and callable(k.get('log')):
                                k['log'](f"KPI : objectif limité aux échéances du mois pour {n} client(s) en moratoire (onglet 4).")
                except Exception:
                    logging.exception('Dossiers sensibles : KPI')
                return r
            main._dossiers = True
            rec_maj.main = main
    except Exception:
        logging.exception('Dossiers sensibles : rapports')

    threading.Thread(target=boucle_recap, args=(ETAT,), daemon=True).start()

    def _export_silencieux(d):
        try:
            exporter(d)
        except Exception:
            logging.exception('Dossiers sensibles : export')

    # =================================================================== pages
    def _pieces(code):
        d = dn()
        if d is None or d.pieces is None or not len(d.pieces):
            return []
        p = d.pieces[d.pieces.code_client == str(code)].sort_values('date')
        return [{'numero': r.numero, 'date': r.date, 'nature': getattr(r, 'nature', ''), 'solde': float(r.solde)} for r in p.itertuples()]

    @app.route('/dossiers')
    def dossiers_liste():
        vs = sorted(toutes_les_vues(dn()), key=lambda v: (v['x'].get('statut') == 'Clos', -sum(a['niveau'] == 'crit' for a in v['alertes']),
                                                          -sum(a['niveau'] == 'warn' for a in v['alertes']), v['nom']))
        t = dt.date.today()
        a_faire = []
        ordre = {'crit': 0, 'warn': 1, 'info': 2, 'ok': 3}
        for v in vs:
            for a in v['alertes']:
                a_faire.append(dict(a, client=v['nom'], code=v['code']))
        a_faire.sort(key=lambda a: ordre[a['niveau']])
        semaine = 0
        for v in vs:
            if v['suivi']:
                semaine += sum(1 for l_ in v['suivi']['lignes'] if l_['reste'] > 0.5 and 0 <= (l_['date'] - t).days <= 7)
            semaine += sum(1 for p_ in v['promesses'] if p_['statut'] == 'en_attente' and C.en_date(p_.get('date_promise')) and 0 <= (C.en_date(p_['date_promise']) - t).days <= 7)
        stats = {'actifs': sum(1 for v in vs if v['x'].get('statut') != 'Clos'),
                 'alertes': sum(1 for a in a_faire if a['niveau'] in ('crit', 'warn')), 'semaine': semaine,
                 'reste': sum(v['suivi']['reste'] for v in vs if v['suivi']),
                 'tenues': f"{sum(v['tenues'] for v in vs)} / {sum(v['faites'] for v in vs)}"}
        moratoires = [v for v in vs if v['plan'] or v['x'].get('statut') == 'Moratoire']
        moratoires.sort(key=lambda v: (0 if v['actif'] else 1, -(max([l_['retard'] for l_ in v['suivi']['lignes']] + [0]) if v['suivi'] else 0), v['nom']))
        rang = {'en_attente': 0, 'non_tenue': 1, 'partielle': 2, 'tenue': 3, 'annulee': 4}
        promesses = []
        for v in vs:
            for p_ in v['promesses']:
                lim = C.en_date(p_.get('date_promise'))
                promesses.append(dict(p_, code=v['code'], nom=v['nom'], responsable=v['responsable'],
                                      jours=(lim - t).days if lim and lim >= t else None))
        promesses.sort(key=lambda p_: (rang.get(p_['statut'], 9), str(p_.get('date_promise') or '') if p_['statut'] == 'en_attente' else '',
                                       '' if p_['statut'] == 'en_attente' else str(p_.get('date_promise') or '')), reverse=False)
        promesses = sorted([p_ for p_ in promesses if p_['statut'] == 'en_attente'], key=lambda p_: str(p_.get('date_promise'))) + \
            sorted([p_ for p_ in promesses if p_['statut'] != 'en_attente'], key=lambda p_: (rang.get(p_['statut'], 9), str(p_.get('date_promise') or '')), reverse=False)
        return rendre('dossiers_liste', titre='Dossiers sensibles', page='dossiers', vues=vs, a_faire=a_faire, stats=stats,
                      moratoires=moratoires, promesses=promesses, lib_promesse=LIB_PROMESSE,
                      xl=excel(), xl_existe=os.path.isfile(chemin_xl()), xl_chemin=chemin_xl(), xl_lu=_XL['lu'].strftime('%d/%m à %Hh%M') if _XL['lu'] else '',
                      nb_promesses_attente=sum(1 for p_ in promesses if p_['statut'] == 'en_attente'),
                      statuts=STATUTS, p=params(), lib_plan=LIB_PLAN, export=chemin_export(), a_reprendre=_a_reprendre(),
                      msg=request.args.get('msg'), err=request.args.get('err'))

    @app.route('/dossiers/nouveau', methods=['POST'])
    def dossiers_nouveau():
        saisi = (request.form.get('client') or '').strip()
        code = saisi.split(' — ')[0].strip()
        d = dn()
        c = d.clients.get(code) if d is not None else None
        if not c and d is not None:
            q = saisi.lower()
            c = next((x for x in d.clients.values() if q and (q == x['code'].lower() or q in x['nom'].lower())), None)
        if not c:
            return redirect(url_for('dossiers_liste', err=f"Client introuvable : {saisi}"))
        statut = request.form.get('statut') or 'Moratoire'
        creer(c['code'], c['nom'], statut)
        onglet = 'promesses' if statut == 'Promesse' else ('journal' if statut not in ('Moratoire',) else 'plan')
        return redirect(url_for('dossiers_page', code=c['code']) + '#' + onglet)

    @app.route('/dossiers/<code>')
    def dossiers_page(code):
        x = dossier(code)
        if not x:
            return redirect(url_for('dossiers_liste', err='Ce client n\'a pas de dossier sensible.'))
        v = vue(code, x, dn())
        pl = v['plan']
        ap = v['actif']
        pay = paiements_plan(code, ap) if ap else []
        pts = sorted(pointages(code), key=lambda p_: p_['date'], reverse=True)
        np_ = non_pointes(code, ap) if ap and pts else []
        hon = honoraires_recurrents(code)
        t = dt.date.today()
        try:
            import kapfay_echanges as E
            e = E.de(code) or {}
        except Exception:
            e = {}
        ech = dict(e)
        for k in ('date_echange', 'date_promesse'):
            d_ = C.en_date(e.get(k))
            ech[k + '_iso'] = d_.isoformat() if d_ else ''
        ech['montant'] = C.montant(e.get('montant')) and int(C.montant(e.get('montant'))) or ''
        p = params()
        nouveau = bool(request.args.get('nouveau')) or not pl or pl['statut'] in ('refuse', 'remplace', 'caduc')
        affiche = None if nouveau else pl
        anciens = [a for a in reversed(x.get('plans') or []) if not affiche or a['id'] != affiche['id']]
        sp = v['suivi'] if (affiche and ap and affiche['id'] == ap['id']) else None
        hon_v = 0
        if hon:
            hon_v = int(C.arrondi_sup(hon['montant'] * 2, 1000))
        if not hon_v:
            tot = sum(pp['solde'] for pp in _pieces(code))
            hon_v = int(C.arrondi_sup(tot / 6, 1000)) if tot else 100000
        return rendre('dossiers_page', titre=x.get('nom', code), page='dossiers', v=v, statuts=STATUTS, etapes=ETAPES,
                      lib_plan=LIB_PLAN, lib_promesse=LIB_PROMESSE, pieces=_pieces(code), hon=hon, hon_v=hon_v,
                      fin_mois=C.fin_de_mois(t).isoformat(), aujourd_hui_d=t, paiements=pay, nouveau=nouveau, sp=sp,
                      pointes=pts, non_pointes=np_, fichier_xl=chemin_xl(),
                      anciens=anciens, ech=ech, p=p, msg=request.args.get('msg'), err=request.args.get('err'))

    @app.route('/dossiers/<code>/statut', methods=['POST'])
    def dossiers_statut(code):
        f = request.form

        def maj(x):
            ancien = x.get('statut')
            if f.get('statut') in STATUTS:
                x['statut'] = f['statut']
            if 'notes' in f:
                x['notes'] = f.get('notes', '')
            if 'intervenant' in f:
                x['contentieux'] = {'intervenant': f.get('intervenant', ''), 'date': f.get('date_transmission', '')}
            if ancien != x.get('statut'):
                x.setdefault('journal', []).append(_entree('Statut', f"{ancien} → {x['statut']}"))
        modifier(code, maj)
        _rafraichir()
        return redirect(url_for('dossiers_page', code=code, msg='Dossier mis à jour.') + ('#journal' if 'notes' in f else ''))

    def _params_plan(pj):
        p = dict(pj or {})
        p['du'] = C.montant(p.get('du'))
        p['hon_montant'] = C.montant(p.get('hon_montant'))
        p['acompte_montant'] = C.montant(p.get('acompte_montant'))
        p['acompte'] = bool(p.get('acompte')) and p['acompte_montant'] > 0
        p['arrondi'] = int(C.montant(p.get('arrondi')) or 1000)
        p['duree_max'] = int(params().get('duree_max') or 12)
        if isinstance(p.get('dates_libres'), str):
            p['dates_libres'] = [C.iso(C.en_date(s)) for s in re.split(r'[\n;,]+', p['dates_libres']) if C.en_date(s)]
        p['clause'] = params().get('clause')
        return p

    def _jsonable(r):
        r = dict(r)
        r.pop('lignes', None)
        for k in ('fin', 'limite'):
            if isinstance(r.get(k), dt.date):
                r[k] = C.fr(r[k])
        return r

    @app.route('/dossiers/<code>/simuler', methods=['POST'])
    def dossiers_simuler(code):
        j = request.get_json(force=True) or {}
        p = _params_plan(j.get('params'))
        res = []
        for s in (j.get('scenarios') or [])[:3]:
            try:
                res.append(_jsonable(C.simuler(p, s.get('objectif', 'montant'), s.get('valeur'))))
            except Exception as ex:
                res.append({'erreur': str(ex)})
        return jsonify({'scenarios': res})

    @app.route('/dossiers/<code>/plan', methods=['POST'])
    def dossiers_plan(code):
        j = request.get_json(force=True) or {}
        p = _params_plan(j.get('params'))
        r = C.simuler(p, j.get('objectif', 'montant'), j.get('valeur'))
        if r.get('erreur'):
            return jsonify({'erreur': r['erreur']})
        p['compter_depuis'] = C.iso((C.en_date(p.get('date_arrete')) or dt.date.today()) + dt.timedelta(days=1))
        ech = [{'date': C.iso(l_['date']), 'libelle': l_['libelle'], 'honoraires': l_['honoraires'], 'montant': l_['montant'], 'restant': l_['restant']}
               for l_ in r['lignes']]

        def ajout(x):
            plans = x.setdefault('plans', [])
            for a in plans:
                if a['statut'] in ('propose', 'valide'):
                    a['statut'] = 'remplace'
            version = 1 + sum(1 for a in plans if a['statut'] in ('actif', 'solde', 'remplace', 'caduc') and a.get('date_signature'))
            plans.append({'id': uuid.uuid4().hex[:8], 'version': max(version, 1), 'statut': 'propose',
                          'cree': dt.datetime.now().isoformat(timespec='minutes'), 'params': p, 'echeances': ech,
                          'date_signature': ''})
            x['statut'] = 'Moratoire' if x.get('statut') in ('Promesse', 'Litige', None) else x['statut']
            x.setdefault('journal', []).append(_entree('Plan proposé', f"{r['nb']} échéance(s) de {DOC.fcfa(r['versement'])} FCFA, fin le {C.fr(r['fin'])}"))
        modifier(code, ajout)
        return jsonify({'url': url_for('dossiers_page', code=code, msg='Plan créé au statut « proposé ». Faites-le valider par la direction.') + '#plan'})

    @app.route('/dossiers/<code>/plan/<pid>/action', methods=['POST'])
    def dossiers_plan_action(code, pid):
        a = request.form.get('action')
        msg = {}

        def maj(x):
            pl = next((p_ for p_ in x.get('plans', []) if p_['id'] == pid), None)
            if not pl:
                abort(404)
            j = x.setdefault('journal', [])
            if a == 'valider' and pl['statut'] == 'propose':
                pl['statut'] = 'valide'
                j.append(_entree('Plan validé', 'Validé par la direction'))
                msg['m'] = 'Plan validé. Envoyez-le au client pour signature (lettre Word + mail de confirmation).'
            elif a == 'signer' and pl['statut'] == 'valide':
                ds = request.form.get('date_signature') or dt.date.today().isoformat()
                for autre in x['plans']:
                    if autre['statut'] == 'actif':
                        autre['statut'] = 'remplace'
                pl['statut'], pl['date_signature'] = 'actif', ds
                x['statut'] = 'Moratoire'
                j.append(_entree('Plan signé', f"Signé par le client le {C.fr(C.en_date(ds))} : suivi et alertes activés"))
                msg['m'] = 'Plan signé : le suivi des paiements et les alertes sont activés. Pensez au mail de confirmation et à joindre le plan signé au journal.'
            elif a == 'refuser':
                pl['statut'] = 'refuse'
                j.append(_entree('Plan refusé', ''))
                msg['m'] = 'Plan marqué refusé. Vous pouvez refaire une simulation.'
            elif a == 'solder':
                pl['statut'] = 'solde'
                x['statut'] = 'Clos'
                j.append(_entree('Plan soldé', 'Toutes les échéances sont réglées. Dossier clos.'))
                msg['m'] = 'Bravo : plan soldé, dossier clos.'
            elif a == 'caduc':
                pl['statut'] = 'caduc'
                x['statut'] = 'Litige'
                j.append(_entree('Déchéance du terme', 'Plan déclaré caduc : le client revient dans la procédure de relance.'))
                msg['m'] = 'Plan caduc : le client revient dans les suggestions de relance.'
        modifier(code, maj)
        _rafraichir()
        return redirect(url_for('dossiers_page', code=code, msg=msg.get('m', 'Fait.')) + '#plan')

    @app.route('/dossiers/<code>/plan-excel', methods=['POST'])
    def dossiers_plan_excel(code):
        """Boutons Valider / Signer / Refuser pour un plan saisi dans l'Excel : écrit le statut dans la ligne du plan."""
        import dossiers_excel as DX
        a = request.form.get('action')
        ch = chemin_xl()
        try:
            xl = DX.lire(ch)
        except Exception:
            logging.exception('Lecture Excel moratoires')
            return redirect(url_for('dossiers_page', code=code, err="Impossible de lire le fichier Excel des moratoires.") + '#plan')
        pe = xl['plans'].get(code.upper())
        if not pe:
            return redirect(url_for('dossiers_page', code=code, err="Ce plan n'est plus dans l'Excel.") + '#plan')
        st = pe['statut']
        if a == 'valider' and st == 'propose':
            lib, ds, texte = 'Validé', None, 'Plan validé (écrit dans l\'Excel). Envoyez-le au client pour signature (lettre Word + mail de confirmation).'
        elif a == 'signer' and st == 'valide':
            ds = C.en_date(request.form.get('date_signature')) or dt.date.today()
            lib, texte = 'Signé', 'Plan signé (écrit dans l\'Excel) : le suivi des paiements et les alertes sont activés.'
        elif a == 'refuser' and st in ('propose', 'valide'):
            lib, ds, texte = 'Refusé', None, 'Plan marqué refusé dans l\'Excel.'
        else:
            return redirect(url_for('dossiers_page', code=code, msg='Rien à changer.') + '#plan')
        try:
            DX.ecrire_statut(ch, pe['ligne'], lib, ds)
        except PermissionError:
            return redirect(url_for('dossiers_page', code=code, err="Le fichier Excel des moratoires est ouvert : fermez-le puis cliquez à nouveau.") + '#plan')
        except Exception as e:
            logging.exception('Écriture Excel moratoires')
            return redirect(url_for('dossiers_page', code=code, err=f"Écriture impossible dans l'Excel : {e}") + '#plan')

        def maj(x):
            x.setdefault('journal', []).append(_entree(f'Plan {lib.lower()}', f"Statut « {lib} » écrit dans l'Excel (onglet Plans, ligne {pe['ligne']})"
                                                         + (f", signé le {C.fr(ds)}" if ds else '')))
        try:
            modifier(code, maj)
        except Exception:
            logging.exception('Journal dossier')
        _rafraichir()
        return redirect(url_for('dossiers_page', code=code, msg=texte) + '#plan')

    @app.route('/dossiers/<code>/plan/<pid>/echeances', methods=['POST'])
    def dossiers_echeances(code, pid):
        dates, montants = request.form.getlist('date'), request.form.getlist('montant')

        def maj(x):
            pl = next((p_ for p_ in x.get('plans', []) if p_['id'] == pid and p_['statut'] == 'propose'), None)
            if not pl:
                return
            restant = C.montant(pl['params'].get('du'))
            for e_, d_, m_ in zip(pl['echeances'], dates, montants):
                e_['date'], e_['montant'] = C.iso(C.en_date(d_)) or e_['date'], C.montant(m_)
            pl['echeances'].sort(key=lambda e_: e_['date'])
            prec = C.en_date(pl['params'].get('date_arrete'))
            for e_ in pl['echeances']:
                d_ = C.en_date(e_['date'])
                e_['honoraires'] = round(C.honoraires_entre(pl['params'], prec, d_))
                restant += e_['honoraires'] - e_['montant']
                e_['restant'] = round(restant)
                prec = d_
            x.setdefault('journal', []).append(_entree('Échéancier modifié', 'Dates ou montants modifiés à la main'))
        modifier(code, maj)
        return redirect(url_for('dossiers_page', code=code, msg='Échéancier enregistré.') + '#plan')

    def _plan(x, pid):
        pl = next((p_ for p_ in x.get('plans', []) if p_['id'] == pid), None)
        if not pl:
            abort(404)
        return pl

    @app.route('/dossiers/<code>/plan/<pid>/lettre')
    def dossiers_lettre(code, pid):
        x = dossier(code) or abort(404)
        pl = _plan(x, pid)
        nom = f"Plan de reglement {'avenant %d ' % (pl['version'] - 1) if pl['version'] > 1 else ''}- {re.sub(r'[^\w -]', '', x['nom'])[:40]} - {dt.date.today():%d-%m-%Y}.docx"
        civ = request.args.get('civ') if request.args.get('civ') in ('Monsieur', 'Madame', 'Madame, Monsieur') else None
        ch = DOC.lettre_plan(os.path.join(dossier_fichiers(code, 'documents'), nom), x, pl, civilite=civ)
        journaliser(code, 'Lettre du plan', 'Lettre Word générée', 'documents/' + nom)
        return send_file(ch, as_attachment=True, download_name=nom)

    @app.route('/dossiers/<code>/plan/<pid>/excel')
    def dossiers_excel(code, pid):
        x = dossier(code) or abort(404)
        pl = _plan(x, pid)
        s = suivi_plan(code, pl) if pl['statut'] in ('actif', 'solde') else None
        nom = f"Echeancier - {re.sub(r'[^\w -]', '', x['nom'])[:40]} - {dt.date.today():%d-%m-%Y}.xlsx"
        ch = DOC.excel_plan(os.path.join(dossier_fichiers(code, 'documents'), nom), x, pl, s)
        return send_file(ch, as_attachment=True, download_name=nom)

    @app.route('/dossiers/<code>/plan/<pid>/demeure')
    def dossiers_demeure(code, pid):
        x = dossier(code) or abort(404)
        pl = _plan(x, pid)
        s = suivi_plan(code, pl)
        nom = f"Mise en demeure - {re.sub(r'[^\w -]', '', x['nom'])[:40]} - {dt.date.today():%d-%m-%Y}.docx"
        ch = DOC.lettre_demeure(os.path.join(dossier_fichiers(code, 'documents'), nom), x, pl, s)
        journaliser(code, 'Mise en demeure', 'Lettre Word générée (8 jours)', 'documents/' + nom)
        return send_file(ch, as_attachment=True, download_name=nom)

    # ---------------------------------------------------------------- mails
    def _construire_mail(code, kind, id_, paiement_idx):
        x = dossier(code)
        if not x:
            raise ValueError('Dossier introuvable')
        c = (dn().clients.get(code) if dn() is not None else None) or {}
        if kind == 'promesse':
            pr = next((p_ for p_ in x.get('promesses', []) if p_['id'] == id_), None)
            if not pr:
                raise ValueError('Promesse introuvable')
            objet, corps = DOC.mail('promesse', x, promesse=pr, pieces=_pieces(code))
            return x, c, objet, corps, []
        pl = _plan(x, id_)
        s = suivi_plan(code, pl)
        pay = None
        if kind == 'reglement':
            lst = paiements_plan(code, pl)
            if not lst:
                raise ValueError('Aucun paiement reçu depuis le début du plan.')
            i = int(paiement_idx or 0) if str(paiement_idx or '0').isdigit() else 0
            pay = lst[min(i, len(lst) - 1)][:2]
        if kind in ('impaye', 'demeure') and not any(l_['statut'] in ('retard', 'partielle') and l_['date'] <= dt.date.today() for l_ in s['lignes']):
            raise ValueError("Aucune échéance impayée à ce jour.")
        objet, corps = DOC.mail(kind, x, plan=pl, s=s, paiement=pay)
        pj = []
        if kind in ('confirmation', 'avenant'):
            nom = f"Plan de reglement - {re.sub(r'[^\w -]', '', x['nom'])[:40]}.docx"
            pj.append(DOC.lettre_plan(os.path.join(dossier_fichiers(code, 'documents'), nom), x, pl))
        return x, c, objet, corps, pj

    @app.route('/dossiers/<code>/apercu')
    def dossiers_apercu(code):
        try:
            x, c, objet, corps, pj = _construire_mail(code, request.args.get('kind'), request.args.get('id'), request.args.get('paiement'))
        except Exception as ex:
            return jsonify({'erreur': str(ex)})
        return jsonify({'objet': objet + (f"  (pièce jointe : {os.path.basename(pj[0])})" if pj else ''), 'html': corps, 'a': c.get('email', '')})

    @app.route('/dossiers/<code>/mail', methods=['POST'])
    def dossiers_mail(code):
        j = request.get_json(force=True) or {}
        kind = j.get('kind')
        try:
            x, c, objet, corps, pj = _construire_mail(code, kind, j.get('id'), j.get('paiement'))
        except Exception as ex:
            return jsonify({'message': str(ex)})
        nom = f"{dt.datetime.now():%Y-%m-%d_%Hh%M} - {re.sub(r'[^\w -]', '', objet)[:70]}.eml"
        ch = DOC.ecrire_eml(os.path.join(dossier_fichiers(code, 'mails'), nom), c.get('email', ''), objet, corps, pj)
        ok, msg = DOC.outlook(c.get('email', ''), objet, corps, pj)
        lib = {'confirmation': 'Mail de confirmation du plan', 'avenant': "Mail d'avenant", 'reglement': 'Accusé de réception de règlement',
               'promesse': 'Accusé de réception de promesse', 'rappel': 'Rappel courtois', 'impaye': 'Mail : échéance impayée',
               'demeure': 'Mail de mise en demeure'}.get(kind, kind)
        journaliser(code, lib, ('Brouillon ouvert dans Outlook' if ok else 'Brouillon préparé') + f" · {objet}", 'mails/' + nom)
        if ok:
            return jsonify({'message': 'Brouillon ouvert dans Outlook : relisez puis Envoyer. Copie gardée au journal.'})
        return jsonify({'message': f"Outlook n'a pas pu s'ouvrir ({msg}) : le brouillon est téléchargé, ouvrez-le pour l'envoyer.",
                        'telecharger': url_for('dossiers_fichier', code=code, chemin='mails/' + nom)})

    # ---------------------------------------------------------------- promesses
    @app.route('/dossiers/<code>/promesse', methods=['POST'])
    def dossiers_promesse(code):
        f = request.form
        pr = {'id': uuid.uuid4().hex[:8], 'date_emission': f.get('date_emission'), 'interlocuteur': f.get('interlocuteur', '').strip(),
              'canal': f.get('canal', ''), 'montant': C.montant(f.get('montant')), 'date_promise': f.get('date_promise'),
              'resume': f.get('resume', '').strip(), 'cree': dt.datetime.now().isoformat(timespec='minutes')}
        if not pr['montant'] or not C.en_date(pr['date_promise']):
            return redirect(url_for('dossiers_page', code=code, err='Indiquez le montant et la date promise.') + '#promesses')

        def ajout(x):
            x.setdefault('promesses', []).append(pr)
            x.setdefault('journal', []).append(_entree('Promesse', f"{DOC.fcfa(pr['montant'])} FCFA pour le {C.fr(C.en_date(pr['date_promise']))}"
                                                                    f"{' · ' + pr['interlocuteur'] if pr['interlocuteur'] else ''}"))
        modifier(code, ajout)
        _rafraichir()
        return redirect(url_for('dossiers_page', code=code, msg='Promesse enregistrée. Préparez l\'accusé de réception (bouton ✉).') + '#promesses')

    @app.route('/dossiers/<code>/promesse/<prid>', methods=['POST'])
    def dossiers_promesse_action(code, prid):
        def maj(x):
            for p_ in x.get('promesses', []):
                if p_['id'] == prid and request.form.get('action') == 'annuler':
                    p_['annulee'] = True
                    x.setdefault('journal', []).append(_entree('Promesse annulée', f"{DOC.fcfa(p_['montant'])} FCFA pour le {C.fr(C.en_date(p_['date_promise']))}"))
        modifier(code, maj)
        _rafraichir()
        return redirect(url_for('dossiers_page', code=code) + '#promesses')

    # ---------------------------------------------------------------- journal et fichiers
    @app.route('/dossiers/<code>/journal', methods=['POST'])
    def dossiers_journal(code):
        texte = request.form.get('texte', '').strip()
        fichier = request.files.get('fichier')
        rel = ''
        if fichier and fichier.filename:
            nom = re.sub(r'[^\w .()-]', '_', os.path.basename(fichier.filename))
            nom = f"{dt.date.today():%Y-%m-%d} - {nom}"
            fichier.save(os.path.join(dossier_fichiers(code, 'documents'), nom))
            rel = 'documents/' + nom
        if not texte and not rel:
            return redirect(url_for('dossiers_page', code=code) + '#journal')
        signe = bool(request.form.get('plan_signe'))
        journaliser(code, 'Plan signé (scan)' if signe else ('Document' if rel and not texte else 'Note'), texte or os.path.basename(rel), rel)
        return redirect(url_for('dossiers_page', code=code, msg='Ajouté au journal.') + '#journal')

    @app.route('/dossiers/<code>/fichier/<path:chemin>')
    def dossiers_fichier(code, chemin):
        base = os.path.realpath(dossier_fichiers(code))
        ch = os.path.realpath(os.path.join(base, chemin))
        if not ch.startswith(base + os.sep) or not os.path.isfile(ch):
            abort(404)
        return send_file(ch, as_attachment=True, download_name=os.path.basename(ch))

    # ---------------------------------------------------------------- réglages, export, récap
    def _a_reprendre():
        try:
            import kapfay_presentation as KP
            orig_s = getattr(KP.charger_saisie, '__wrapped__', None)
            saisie = orig_s() if orig_s else KP.charger_saisie()
        except Exception:
            return []
        deja = set(tous())
        return [s for s in saisie.get('statuts', []) if s.get('statut') == 'En moratoire' and s.get('cc') not in deja]

    @app.route('/dossiers/reprendre', methods=['POST'])
    def dossiers_reprendre():
        d = dn()
        n = 0
        for s in _a_reprendre():
            cc = s['cc']
            c = (d.clients.get(cc) if d is not None else None) or {}
            creer(cc, c.get('nom', cc), 'Moratoire')
            txt = f"Repris de la page Présentation : échéancier « {s.get('echeance') or 'non renseigné'} »" + (f" · {s['note']}" if s.get('note') else '')
            modifier(cc, lambda x: (x.update(notes=((x.get('notes') or '') + '\n' + txt).strip()), x['journal'].append(_entree('Reprise', txt))))
            n += 1
        return redirect(url_for('dossiers_liste', msg=f"{n} moratoire(s) repris. Ouvrez chacun pour créer son plan (dates libres) et l'activer."))

    @app.route('/dossiers/excel/creer', methods=['POST'])
    def dossiers_excel_creer():
        if not os.path.isfile(chemin_xl()):
            d = dn()
            clients = [(c['code'], c['nom']) for c in d.clients.values()] if d is not None and getattr(d, 'clients', None) else []
            XL.creer_modele(chemin_xl(), clients)
        _XL['cle'] = None
        return redirect(url_for('dossiers_liste', msg='Fichier Excel créé : ouvrez-le pour saisir vos moratoires.'))

    @app.route('/dossiers/excel/ouvrir', methods=['POST'])
    def dossiers_excel_ouvrir():
        ch = chemin_xl()
        if not os.path.isfile(ch):
            return redirect(url_for('dossiers_liste', err='Le fichier Excel n\'existe pas encore.'))
        try:
            import sys
            if sys.platform.startswith('win'):
                os.startfile(ch)  # noqa
                return redirect(request.referrer or url_for('dossiers_liste'))
        except Exception:
            logging.exception('Ouverture du fichier Excel')
        return send_file(ch, as_attachment=True, download_name=os.path.basename(ch))

    @app.route('/dossiers/excel/relire', methods=['POST'])
    def dossiers_excel_relire():
        _XL['cle'] = None
        x = excel()
        _rafraichir()
        return redirect(url_for('dossiers_liste', **({'err': ' · '.join(x['erreurs'][:3])} if x['erreurs'] else {'msg': f"Fichier relu : {x['lignes']} ligne(s)."})))

    @app.route('/dossiers/excel/telecharger')
    def dossiers_excel_telecharger():
        if not os.path.isfile(chemin_xl()):
            abort(404)
        return send_file(chemin_xl(), as_attachment=True, download_name=os.path.basename(chemin_xl()))

    @app.route('/dossiers/parametres', methods=['POST'])
    def dossiers_parametres():
        f = request.form

        def ent(k, d):
            try:
                return max(0, int(f.get(k, d)))
            except ValueError:
                return d
        sauver_params({'avant': ent('avant', 3), 'apres': ent('apres', 3), 'retard': ent('retard', 10), 'duree_max': ent('duree_max', 12),
                       'acompte_pct': ent('acompte_pct', 10), 'dossier_partage': f.get('dossier_partage', '').strip(),
                       'recap_actif': bool(f.get('recap_actif')), 'recap_adresse': f.get('recap_adresse', '').strip(),
                       'recap_heure': f.get('recap_heure') or '08:00', 'recap_detaille': f.get('recap_detaille') == '1',
                       'clause': f.get('clause', '').strip() or DOC.CLAUSE_DEFAUT})
        return redirect(url_for('dossiers_liste', msg='Réglages enregistrés.'))

    @app.route('/dossiers/export', methods=['POST'])
    def dossiers_export():
        try:
            ch = exporter(dn())
            return redirect(url_for('dossiers_liste', msg=f'Export mis à jour : {ch}'))
        except Exception as ex:
            logging.exception('Export dossiers')
            return redirect(url_for('dossiers_liste', err=f"Export impossible : {ex}"))

    @app.route('/dossiers/recap', methods=['POST'])
    def dossiers_recap():
        if request.form.get('recap_adresse'):
            sauver_params({'recap_adresse': request.form['recap_adresse'].strip()})
        ok, msg = envoyer_recap(dn(), force=True)
        return redirect(url_for('dossiers_liste', **({'msg': msg} if ok else {'err': msg})))

    def _rafraichir():
        try:
            if ETAT.get('donnees') is not None:
                ajuster_suggestions(ETAT['donnees'])
        except Exception:
            logging.exception('Dossiers sensibles')
