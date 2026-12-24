# -*- coding: utf-8 -*-
"""Calculs des dossiers sensibles : échéancier d'un moratoire, simulateur, suivi des paiements, alertes.

Fonctions pures (aucune lecture de fichier) : elles reçoivent des dates `datetime.date` et des montants en FCFA.
Règle de calcul (celle des plans KAP) :
    restant(n) = restant(n-1) + honoraires facturés depuis l'échéance précédente - versement(n)
"""
import calendar
import datetime as dt
import math

PERIODICITES = {'mensuel': 'mensuels', 'trimestriel': 'trimestriels', 'annuel': 'annuels', 'aucun': 'aucun'}
MAX_ECHEANCES = 120


# ------------------------------------------------------------------ dates
def fin_de_mois(d):
    return dt.date(d.year, d.month, calendar.monthrange(d.year, d.month)[1])


def ajouter_mois(d, n, jour=None):
    m = d.month - 1 + n
    a, m = d.year + m // 12, m % 12 + 1
    j = min(jour or d.day, calendar.monthrange(a, m)[1])
    return dt.date(a, m, j)


def en_date(x):
    if x is None or x == '':
        return None
    if isinstance(x, dt.datetime):
        return x.date()
    if isinstance(x, dt.date):
        return x
    s = str(x).strip()[:10]
    for f in ('%Y-%m-%d', '%d/%m/%Y', '%d-%m-%Y'):
        try:
            return dt.datetime.strptime(s, f).date()
        except ValueError:
            pass
    return None


def iso(d):
    return d.isoformat() if d else ''


def fr(d):
    d = en_date(d)
    return d.strftime('%d/%m/%Y') if d else ''


def montant(x):
    if x is None:
        return 0.0
    if isinstance(x, (int, float)):
        return float(x)
    s = str(x).replace(' ', '').replace('\xa0', '').replace(' ', '').replace('FCFA', '').replace('F', '')
    s = s.replace(',', '.')
    try:
        return float(s) if s else 0.0
    except ValueError:
        return 0.0


def arrondi_sup(x, pas):
    pas = pas or 1
    return math.ceil(round(x, 6) / pas) * pas


# ------------------------------------------------------------------ honoraires
def dates_honoraires(periodicite, moment, apres, jusqua):
    """Dates de facturation des honoraires dans l'intervalle ]apres, jusqua]."""
    if periodicite not in ('mensuel', 'trimestriel', 'annuel') or not apres or not jusqua or jusqua <= apres:
        return []
    pas = {'mensuel': 1, 'trimestriel': 3, 'annuel': 12}[periodicite]
    res = []
    # premier mois candidat : le mois de `apres`, aligné sur le début de période
    d = dt.date(apres.year, apres.month, 1)
    if periodicite == 'trimestriel':
        d = dt.date(d.year, 3 * ((d.month - 1) // 3) + 1, 1)
    elif periodicite == 'annuel':
        d = dt.date(d.year, 1, 1)
    while d <= jusqua + dt.timedelta(days=1):
        if moment == 'debut':
            f = d
        else:
            f = fin_de_mois(ajouter_mois(d, pas - 1, 1))
        if apres < f <= jusqua:
            res.append(f)
        d = ajouter_mois(d, pas, 1)
    return res


def honoraires_entre(p, apres, jusqua):
    h = montant(p.get('hon_montant'))
    if h <= 0:
        return 0.0
    return h * len(dates_honoraires(p.get('hon_period', 'mensuel'), p.get('hon_moment', 'fin'), apres, jusqua))


# ------------------------------------------------------------------ dates d'échéance
def dates_echeances(p, n_max=MAX_ECHEANCES):
    """Dates successives des échéances (hors acompte)."""
    premiere = en_date(p.get('premiere'))
    if not premiere:
        return []
    rythme = p.get('rythme', 'fin_mois')
    if rythme == 'libre':
        ds = sorted({en_date(x) for x in (p.get('dates_libres') or []) if en_date(x)})
        return [d for d in ds if d >= premiere][:n_max] or ([premiere] if not ds else ds[:n_max])
    res = [premiere]
    if rythme == 'jour_fixe':
        jour = int(p.get('jour') or premiere.day)
        d = premiere
        k = 1
        while len(res) < n_max:
            d2 = ajouter_mois(premiere, k, jour)
            if d2 > res[-1]:
                res.append(d2)
            k += 1
        return res
    # fin de mois : les fins de mois qui suivent la première échéance
    d = fin_de_mois(premiere)
    if d == premiere:
        d = fin_de_mois(ajouter_mois(premiere, 1, 1))
    while len(res) < n_max:
        res.append(d)
        d = fin_de_mois(ajouter_mois(d, 1, 1))
    return res


# ------------------------------------------------------------------ échéancier
class ErreurPlan(ValueError):
    pass


def echeancier(p, versement=None):
    """Construit l'échéancier pour un versement fixe. Renvoie la liste des lignes.

    Ligne : {date, libelle, honoraires, montant, restant}
    """
    du = montant(p.get('du'))
    arrete = en_date(p.get('date_arrete')) or dt.date.today()
    v = montant(versement if versement is not None else p.get('valeur'))
    lignes = []
    restant = du
    prec = arrete
    if p.get('acompte') and montant(p.get('acompte_montant')) > 0:
        ds = en_date(p.get('date_signature')) or en_date(p.get('premiere')) or arrete
        h = honoraires_entre(p, prec, ds)
        restant += h
        a = min(montant(p.get('acompte_montant')), restant)
        restant -= a
        lignes.append({'date': ds, 'libelle': 'Acompte à la signature', 'honoraires': h, 'montant': a, 'restant': restant})
        prec = ds
    dates = [d for d in dates_echeances(p) if d > prec or (not lignes and d >= prec)]
    libre = p.get('rythme') == 'libre'
    if v <= 0 and not libre:
        raise ErreurPlan("Indiquez un montant par échéance.")
    sans_baisse = 0
    for i, d in enumerate(dates):
        if restant <= 0.5:
            break
        h = honoraires_entre(p, prec, d)
        restant += h
        dernier = libre and i == len(dates) - 1
        a = restant if dernier else min(v, restant)
        if a <= h + 0.5 and not dernier:
            sans_baisse += 1
            if sans_baisse >= 3:
                raise ErreurPlan("Le versement ne couvre pas les honoraires qui s'ajoutent : le solde ne baisse jamais.")
        restant -= a
        lignes.append({'date': d, 'libelle': '', 'honoraires': h, 'montant': a, 'restant': max(restant, 0.0)})
        prec = d
    if restant > 0.5:
        raise ErreurPlan(f"Le plan n'est pas soldé après {MAX_ECHEANCES} échéances : augmentez le versement.")
    for l_ in lignes:
        l_['restant'] = round(l_['restant'])
        l_['montant'] = round(l_['montant'])
        l_['honoraires'] = round(l_['honoraires'])
    return lignes


def _nb_hors_acompte(lignes):
    return sum(1 for x in lignes if not x['libelle'])


def versement_pour(p, n, pas):
    """Plus petit versement (multiple de `pas`) qui solde le plan en `n` échéances au plus."""
    n = max(1, int(n))
    lo, hi = pas, arrondi_sup(montant(p.get('du')) + montant(p.get('hon_montant')) * (n + 2), pas) or pas
    for _ in range(40):
        try:
            if _nb_hors_acompte(echeancier(p, hi)) <= n:
                break
        except ErreurPlan:
            pass
        hi *= 2
    while lo < hi:
        mid = arrondi_sup((lo + hi) / 2, pas)
        if mid >= hi:
            mid = hi - pas
        if mid < lo:
            break
        try:
            ok = _nb_hors_acompte(echeancier(p, mid)) <= n
        except ErreurPlan:
            ok = False
        if ok:
            hi = mid
        else:
            lo = mid + pas
    return hi


def resume(p, lignes):
    arrete = en_date(p.get('date_arrete')) or dt.date.today()
    limite = ajouter_mois(arrete, int(p.get('duree_max') or 12))
    normales = [x for x in lignes if not x['libelle']]
    fin = lignes[-1]['date'] if lignes else None
    total = sum(x['montant'] for x in lignes)
    hon = sum(x['honoraires'] for x in lignes)
    mois = 0
    if fin:
        mois = (fin.year - arrete.year) * 12 + fin.month - arrete.month + (1 if fin.day > arrete.day else 0)
    return {
        'versement': normales[0]['montant'] if normales else 0,
        'nb': len(normales), 'acompte': lignes[0]['montant'] if lignes and lignes[0]['libelle'] else 0,
        'derniere': normales[-1]['montant'] if normales else 0, 'fin': fin, 'total': total,
        'part_honoraires': hon, 'part_arriere': total - hon, 'mois': mois,
        'trop_long': bool(fin and fin > limite), 'limite': limite,
    }


def simuler(p, objectif, valeur):
    """Un scénario : objectif = 'montant' (versement donné), 'duree' (nombre d'échéances) ou 'fin' (date de fin)."""
    pas = int(p.get('arrondi') or 1000)
    try:
        if objectif == 'duree':
            v = versement_pour(p, int(montant(valeur)), pas)
        elif objectif == 'fin':
            fin = en_date(valeur)
            if not fin:
                raise ErreurPlan('Indiquez une date de fin.')
            n = sum(1 for d in dates_echeances(p) if d <= fin)
            if n == 0:
                raise ErreurPlan('La date de fin est avant la première échéance.')
            v = versement_pour(p, n, pas)
        else:
            v = montant(valeur)
        lignes = echeancier(p, v)
    except ErreurPlan as e:
        return {'erreur': str(e)}
    r = resume(p, lignes)
    r['lignes'] = lignes
    r['objectif'], r['valeur'] = objectif, valeur
    if r['trop_long'] and p.get('rythme') != 'libre':
        n12 = sum(1 for d in dates_echeances(p) if d <= r['limite'])
        if n12:
            r['minimum_12'] = versement_pour(p, n12, pas)
    return r


# ------------------------------------------------------------------ suivi des paiements
def suivi(echeances, paiements, aujourd_hui=None, apres=3):
    """Affecte les paiements aux échéances dans l'ordre (le trop-payé réduit les suivantes, le manque s'y ajoute).

    echeances : [{date, montant, libelle}] ; paiements : [(date, montant)] déjà filtrés sur la période du plan.
    """
    t = aujourd_hui or dt.date.today()
    pool = sorted([(en_date(d), montant(m_)) for d, m_ in paiements if en_date(d)], key=lambda x: x[0])
    pool = [[d, m_] for d, m_ in pool]
    total_paye = sum(m_ for _, m_ in pool)
    res = []
    k = 0
    for e in echeances:
        d, du = en_date(e['date']), montant(e['montant'])
        paye, date_regl = 0.0, None
        while paye < du - 0.5 and k < len(pool):
            prendre = min(du - paye, pool[k][1]) if pool[k][1] > 0 else pool[k][1]
            paye += prendre
            pool[k][1] -= prendre
            date_regl = pool[k][0]
            if pool[k][1] <= 0.5:
                k += 1
        reste = max(du - paye, 0.0)
        if reste <= 0.5:
            statut = 'reglee'
        elif d > t:
            statut = 'partielle' if paye > 0.5 else 'a_venir'
        else:
            statut = 'partielle' if paye > 0.5 else 'retard'
        retard = (t - d).days if d <= t and reste > 0.5 else 0
        manquee = bool(d <= t and retard >= apres and reste > du / 2)
        res.append({'date': d, 'libelle': e.get('libelle', ''), 'montant': du, 'paye': paye, 'reste': reste,
                    'statut': statut, 'date_reglement': date_regl if reste <= 0.5 else None,
                    'retard': retard, 'manquee': manquee})
    total_plan = sum(montant(e['montant']) for e in echeances)
    prochaine = next((x for x in res if x['reste'] > 0.5), None)
    # prochain paiement attendu : la prochaine date à venir, plus tout ce qui reste dû avant elle
    a_venir = next((x for x in res if x['reste'] > 0.5 and x['date'] >= t), None)
    if a_venir:
        a_payer = {'date': a_venir['date'], 'montant': sum(x['reste'] for x in res if x['date'] <= a_venir['date']),
                   'prevu': a_venir['montant']}
    elif prochaine:
        a_payer = {'date': prochaine['date'], 'montant': sum(x['reste'] for x in res), 'prevu': prochaine['montant']}
    else:
        a_payer = None
    return {
        'lignes': res, 'total_plan': total_plan, 'total_paye': min(total_paye, total_plan),
        'trop_paye': max(total_paye - total_plan, 0.0), 'reste': max(total_plan - total_paye, 0.0),
        'avancement': (min(total_paye, total_plan) / total_plan) if total_plan else 0.0,
        'prochaine': prochaine, 'a_payer': a_payer, 'manquees': sum(1 for x in res if x['manquee']),
        'solde': all(x['reste'] <= 0.5 for x in res) and bool(res),
    }


def statut_promesse(pr, paiements, aujourd_hui=None):
    """Promesse : en attente / tenue / partiellement tenue / non tenue (annulée si marquée)."""
    if pr.get('annulee'):
        return 'annulee', 0.0
    t = aujourd_hui or dt.date.today()
    em, lim = en_date(pr.get('date_emission')), en_date(pr.get('date_promise'))
    m_ = montant(pr.get('montant'))
    paye = sum(montant(x) for d, x in paiements if en_date(d) and em and en_date(d) >= em and (not lim or en_date(d) <= lim + dt.timedelta(days=1)))
    if m_ and paye >= m_ - 0.5:
        return 'tenue', paye
    if lim and t > lim:
        return ('partielle' if paye > 0.5 else 'non_tenue'), paye
    return 'en_attente', paye
