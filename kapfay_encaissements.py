# -*- coding: utf-8 -*-
"""Encaissements dans le temps : par mois, par semaine, moment du mois et jour de la semaine.

Source : l'extract des règlements Guindy (date du règlement), hors KAP CONSEIL. Sert à voir quand les clients paient le plus.
Filtre facultatif par recouvreuse (répartition actuelle) ; aucune comparaison entre recouvreuses.
"""
import logging
import os

import pandas as pd
from flask import request

from kapfay_chemins import ICI, CODE  # ICI = dossier de travail (données), CODE = fichiers de l'application
REC = os.path.join(ICI, 'recouvrement')
_CACHE = {}
MOIS = ['janv.', 'févr.', 'mars', 'avr.', 'mai', 'juin', 'juil.', 'août', 'sept.', 'oct.', 'nov.', 'déc.']
JOURS = ['Lundi', 'Mardi', 'Mercredi', 'Jeudi', 'Vendredi', 'Samedi', 'Dimanche']
TRANCHES = [(1, 5, 'du 1 au 5'), (6, 10, 'du 6 au 10'), (11, 15, 'du 11 au 15'), (16, 20, 'du 16 au 20'),
            (21, 25, 'du 21 au 25'), (26, 31, 'du 26 à la fin du mois')]


def _num(s):
    return pd.to_numeric(s.astype(str).str.replace(r'[\s\u202f\xa0]', '', regex=True).str.replace(',', '.'), errors='coerce').fillna(0)


def charger(chemin):
    """Règlements sur factures et NH (date, pièce, client, montant, kc = KAP CONSEIL). Mis en cache selon la date du fichier."""
    cle = (chemin, os.path.getmtime(chemin))
    if _CACHE.get('cle') == cle:
        return _CACHE['df']
    import rec_moteur as M
    d = M.lire(chemin, dtype=str, header=None)
    h = next((i for i in range(min(25, len(d))) if any(str(v).strip().lower() == 'code client' for v in d.iloc[i].values)), None)
    if h is None:
        raise ValueError("ligne d'en-tête (Code Client) introuvable dans l'extract des règlements")
    d.columns = [str(c).strip() for c in d.iloc[h].values]
    d = d.iloc[h + 1:]
    col = {c.lower(): c for c in d.columns}
    g = lambda *n: next((col[x] for x in n if x in col), None)
    c_date, c_piece, c_cc, c_mt = g('date'), g('numéro de pièce', 'numero de piece', 'n° pièce'), g('code client'), g('montant')
    c_soc, c_cli = g('société de facturation', 'societe de facturation'), g('client')
    if not (c_date and c_cc and c_mt):
        raise ValueError("colonnes Date / Code Client / Montant introuvables dans l'extract des règlements")
    out = pd.DataFrame({'d': pd.to_datetime(d[c_date], dayfirst=True, errors='coerce'),
                        'piece': d[c_piece].astype(str).str.strip() if c_piece else '',
                        'cc': d[c_cc].astype(str).str.strip().str.upper(),
                        'client': d[c_cli].astype(str).str.strip() if c_cli else '',
                        'montant': _num(d[c_mt])})
    out['kc'] = out.piece.astype(str).str.contains('-KC-', na=False)
    if c_soc:
        out['kc'] = out.kc | d[c_soc].astype(str).str.upper().str.contains('CONSEIL', na=False).values
    # honoraires : règlements sur factures et NH + avances / acomptes (LC-, REG-) ; pas les débours (DEB-, ES-, RAB-) ;
    # les chèques impayés (montants négatifs) sont déduits
    out = out[out.piece.astype(str).str.match(r'^(FACT|NH|LC|REG)-', na=False)]
    out['adv'] = out.piece.astype(str).str.match(r'^(LC|REG)-', na=False)   # avance / acompte reçu, pas encore imputé sur une facture
    out = out[out.d.notna() & (out.montant != 0)]
    _CACHE.update(cle=cle, df=out)
    return out


def _lignes(g, lib):
    s = g.agg(montant=('montant', 'sum'), nb=('montant', 'size'), clients=('cc', 'nunique'), kc=('m_kc', 'sum'), adv=('m_adv', 'sum'))
    mx = float(s.montant.max()) if len(s) else 0
    return [dict(lib=lib(k), montant=float(r.montant), nb=int(r.nb), clients=int(r.clients), kc=float(r.kc), adv=float(r.adv),
                 pct=(100 * float(r.montant) / mx) if mx else 0) for k, r in s.iterrows()]


def analyse(df, T, nb_mois=24, nb_sem=16):
    T = pd.Timestamp(T).normalize()
    df = df.assign(m_kc=df.montant.where(df.kc, 0.0), m_adv=df.montant.where(df.adv, 0.0))
    out = {}
    # par mois (mois en cours inclus, partiel), avec le même mois un an avant
    deb_m = (T - pd.DateOffset(months=nb_mois - 1)).replace(day=1)
    x = df[(df.d >= deb_m) & (df.d <= T)].copy()
    x['m'] = x.d.dt.to_period('M')
    mois = _lignes(x.groupby('m'), lambda p: f"{MOIS[p.month - 1]} {p.year}")
    tot_m = df.assign(m=df.d.dt.to_period('M')).groupby('m').montant.sum()
    for l, p in zip(mois, sorted(x.m.unique())):
        l['n1'] = float(tot_m.get(p - 12, 0))
        l['en_cours'] = (p == T.to_period('M'))
    out['mois'] = mois[::-1]
    # par semaine (lundi → dimanche)
    deb_s = T - pd.Timedelta(days=T.weekday()) - pd.Timedelta(weeks=nb_sem - 1)
    y = df[(df.d >= deb_s) & (df.d <= T)].copy()
    y['s'] = y.d - pd.to_timedelta(y.d.dt.weekday, unit='D')
    sem = _lignes(y.groupby('s'), lambda s: f"semaine du {s:%d/%m/%Y}")
    for l, s in zip(sem, sorted(y.s.unique())):
        l['en_cours'] = (pd.Timestamp(s) + pd.Timedelta(days=6) > T)
    out['semaines'] = sem[::-1]
    # moment du mois et jour de la semaine : sur les 12 derniers mois complets
    fin12 = T.replace(day=1) - pd.Timedelta(days=1)
    deb12 = (fin12 - pd.DateOffset(months=11)).replace(day=1)
    z = df[(df.d >= deb12) & (df.d <= fin12)].copy()
    tot = float(z.montant.sum()) or 1.0
    z['tr'] = pd.cut(z.d.dt.day, [0, 5, 10, 15, 20, 25, 31], labels=[t[2] for t in TRANCHES])
    mm = []
    for (a, b, lib) in TRANCHES:
        w = z[z.tr == lib]
        mm.append(dict(lib=lib, montant=float(w.montant.sum()), nb=len(w), clients=int(w.cc.nunique()),
                       part=100 * float(w.montant.sum()) / tot, par_jour=float(w.montant.sum()) / (12 * (b - a + 1) if b < 31 else 12 * 5.4)))
    mxp = max((l['par_jour'] for l in mm), default=0) or 1
    for l in mm:
        l['pct'] = 100 * l['par_jour'] / mxp
    out['moment'] = mm
    z['j'] = z.d.dt.weekday
    js = []
    for j in range(7):
        w = z[z.j == j]
        js.append(dict(lib=JOURS[j], montant=float(w.montant.sum()), nb=len(w), clients=int(w.cc.nunique()), part=100 * float(w.montant.sum()) / tot))
    mxj = max((l['montant'] for l in js), default=0) or 1
    for l in js:
        l['pct'] = 100 * l['montant'] / mxj
    out['jours'] = [l for l in js if l['nb'] or l['lib'] != 'Dimanche']
    out['periode12'] = f"{MOIS[deb12.month - 1]} {deb12.year} → {MOIS[fin12.month - 1]} {fin12.year}"
    out['total12'] = float(z.montant.sum())
    return out


def calcul(ETAT, pic=''):
    """(analyse, date de l'extract en texte) pour l'équipe ou un portefeuille. Utilisé par la page Encaissements et le tableau de bord."""
    dn = ETAT.get('donnees')
    chemin = (getattr(dn, 'fichiers', {}) or {}).get('reglements')
    if not chemin or not os.path.exists(chemin):
        raise ValueError("Pas d'extract des règlements dans Données.")
    df = charger(chemin)
    try:   # lignes de crédit de l'extract « Lignes de crédit » absentes des règlements (créées après l'export)
        import kapfay_credits as K
        lc = K.lire()
        if lc is not None and len(lc):
            x = lc[(lc.montant > 0) & ~lc.lc.isin(set(df.piece)) & ~lc.lc.str.startswith('LC-AVR') & lc.date.notna()]
            if len(x):
                df = pd.concat([df, pd.DataFrame({'d': x.date.values, 'piece': x.lc.values, 'cc': x.cc.str.upper().values,
                                                  'client': x.client.values, 'montant': x.montant.astype(float).values,
                                                  'kc': False, 'adv': True})], ignore_index=True)
    except Exception:
        logging.exception('Encaissements : lignes de crédit')
    import rec_moteur as M
    try:
        dext = M._date_extract(chemin)
    except Exception:
        dext = None
    dext = pd.Timestamp(dext) if dext is not None else df.d.max()
    if pic:
        prm = M.Params(os.path.join(REC, 'parametres_recouvrement.xlsx'))
        df = df[df.cc.map(prm.pic) == pic]
    a = analyse(df, dext)
    return a, dext.strftime('%d/%m/%Y')


PAGE = r"""{% extends 'base' %}{% block contenu %}
<style>.bar{height:14px;background:#2f7f8f;border-radius:3px;min-width:2px}.bar.n1{background:#c9d6da;height:6px;margin-top:2px}
.vue a{margin-right:6px}.vue a.on{background:#0f3f4b;color:#fff}td.bc{width:38%}.encours td{color:#7a8b90;font-style:italic}</style>
<h2>Encaissements dans le temps</h2>
<p class="sous">Règlements d'honoraires Guindy par date de paiement : factures, notes d'honoraires et avances / acomptes (LC-, REG-) · chèques impayés déduits · KAP CONSEIL compris · hors débours (DEB-, ES-, RAB-){% if pic %} · clients de <b>{{ pic }}</b> (répartition actuelle){% else %} · toute l'équipe{% endif %}.
Extract du {{ date_extract }}.</p>
{% if err %}<div class="err">{{ err }}</div>{% else %}
<form class="barre" method="get">
 <span class="vue">{% for k, l in [('mois','Par mois'),('semaines','Par semaine'),('moment','Moment du mois'),('jours','Jour de la semaine')] %}<a class="btn {{ 'on' if vue==k else 'sec' }}" href="?vue={{ k }}&pic={{ pic }}">{{ l }}</a>{% endfor %}</span>
 <label style="margin-left:auto">Clients de</label><select name="pic" onchange="this.form.submit()"><option value="">toute l'équipe</option>{% for p in pics %}<option {{ 'selected' if p==pic }}>{{ p }}</option>{% endfor %}</select>
 <input type="hidden" name="vue" value="{{ vue }}">
</form>
{% if vue in ['mois','semaines'] %}
<p class="petit" style="margin:4px 0 10px"><b>Comment lire :</b> une ligne = {{ 'un mois' if vue=='mois' else 'une semaine' }} ·
<b>Encaissé</b> = total des règlements datés {{ 'ce mois-là' if vue=='mois' else 'cette semaine-là' }}, KAP CONSEIL et avances compris · <b>dont avances / acomptes</b> = argent reçu sur une ligne de crédit ou un acompte, pas encore imputé sur une facture (ex. devis réglé d'avance) · <b>dont KAP CONSEIL</b> = la part KAP CONSEIL ·
{% if vue=='mois' %}<b>Même mois un an avant</b> = pour comparer · {% endif %}<b>Règlements</b> = nombre de paiements · <b>Clients</b> = nombre de clients qui ont payé.<br>
<span style="display:inline-block;width:26px;height:10px;background:#2f7f8f;border-radius:2px;vertical-align:middle"></span> montant encaissé (la plus longue barre = le meilleur {{ 'mois' if vue=='mois' else 'semaine' }})
{% if vue=='mois' %} &nbsp; <span style="display:inline-block;width:26px;height:5px;background:#c9d6da;border-radius:2px;vertical-align:middle"></span> même mois un an avant (si la barre foncée est plus longue, on encaisse plus que l'an dernier){% endif %}
· en gris italique : période en cours, pas encore finie.</p>
<table style="max-width:1000px"><thead><tr><th>{{ 'Mois' if vue=='mois' else 'Semaine' }}</th><th class="num">Encaissé</th><th class="num">dont avances / acomptes</th><th class="num">dont KAP CONSEIL</th>{% if vue=='mois' %}<th class="num">Même mois un an avant</th>{% endif %}<th class="num">Règlements</th><th class="num">Clients</th><th></th></tr></thead><tbody>
{% for l in a[vue] %}<tr class="{{ 'encours' if l.en_cours }}"><td>{{ l.lib }}{% if l.en_cours %} (en cours){% endif %}</td><td class="num"><b>{{ l.montant|fcfa }}</b></td><td class="num">{{ l.adv|fcfa if l.adv else '–' }}</td><td class="num">{{ l.kc|fcfa if l.kc else '–' }}</td>
{% if vue=='mois' %}<td class="num">{{ l.n1|fcfa if l.n1 else '–' }}</td>{% endif %}<td class="num">{{ l.nb }}</td><td class="num">{{ l.clients }}</td>
<td class="bc"><div class="bar" style="width:{{ '%.1f'|format(l.pct) }}%"></div>{% if vue=='mois' and l.n1 and a.mois|map(attribute='montant')|max %}<div class="bar n1" style="width:{{ '%.1f'|format(100*l.n1/(a.mois|map(attribute='montant')|max)) if 100*l.n1/(a.mois|map(attribute='montant')|max) < 100 else 100 }}%"></div>{% endif %}</td></tr>{% endfor %}
</tbody></table>
{% elif vue=='moment' %}
<p>Sur les 12 derniers mois complets ({{ a.periode12 }}, {{ a.total12|fcfa }} encaissés). La barre compare le montant moyen encaissé <b>par jour</b> dans chaque tranche, pour que la dernière tranche (plus longue) ne soit pas avantagée.</p>
<table style="max-width:1000px"><thead><tr><th>Jours du mois</th><th class="num">Encaissé</th><th class="num">Part</th><th class="num">Moyenne par jour</th><th class="num">Règlements</th><th></th></tr></thead><tbody>
{% for l in a.moment %}<tr><td>{{ l.lib }}</td><td class="num"><b>{{ l.montant|fcfa }}</b></td><td class="num">{{ '%.0f'|format(l.part) }} %</td><td class="num">{{ l.par_jour|fcfa }}</td><td class="num">{{ l.nb }}</td>
<td class="bc"><div class="bar" style="width:{{ '%.1f'|format(l.pct) }}%"></div></td></tr>{% endfor %}</tbody></table>
{% set _best = a.moment|sort(attribute='par_jour')|last %}<p>👉 C'est <b>{{ _best.lib }}</b> que les clients paient le plus : un bon moment pour que les relances arrivent juste avant.</p>
{% else %}
<p>Sur les 12 derniers mois complets ({{ a.periode12 }}).</p>
<table style="max-width:900px"><thead><tr><th>Jour</th><th class="num">Encaissé</th><th class="num">Part</th><th class="num">Règlements</th><th></th></tr></thead><tbody>
{% for l in a.jours %}<tr><td>{{ l.lib }}</td><td class="num"><b>{{ l.montant|fcfa }}</b></td><td class="num">{{ '%.0f'|format(l.part) }} %</td><td class="num">{{ l.nb }}</td>
<td class="bc"><div class="bar" style="width:{{ '%.1f'|format(l.pct) }}%"></div></td></tr>{% endfor %}</tbody></table>
<p class="petit">La date est celle du règlement saisi dans Guindy (dépôt du chèque, virement reçu…).</p>
{% endif %}{% endif %}
{% endblock %}"""


def installer(app, rendre, m, ETAT):
    app.jinja_loader.mapping['encaissements'] = PAGE
    app.jinja_env.globals['encaissements_actif'] = True

    @app.route('/encaissements')
    def encaissements():
        vue = request.args.get('vue') or 'mois'
        pic = (request.args.get('pic') or '').upper()
        try:
            import kapfay_utilisateurs as _KU
            pic = _KU.portefeuille_force() or pic
        except Exception:
            pass
        from kapfay_local import RECOUVREUSES
        pics = sorted(RECOUVREUSES)
        a, err, dext = None, None, ''
        try:
            a, dext = calcul(ETAT, pic)
        except Exception as e:
            logging.exception('Encaissements')
            err = f"Encaissements non calculés : {e}"
        return rendre('encaissements', titre='Encaissements', page='encaissements', a=a, vue=vue, pic=pic, pics=pics,
                      err=err, date_extract=dext)
