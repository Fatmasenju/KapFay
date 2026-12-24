# -*- coding: utf-8 -*-
"""Lignes de crédit clients (extract Guindy « Lignes de crédit », donnees/lignecredits*.xlsx).

Une ligne de crédit est de l'argent reçu du client (avance, trop-perçu, avoir) qui n'est pas encore imputé sur une facture
ou une NH. Le « Solde » de la ligne est ce qui reste disponible. Pour nuancer les chiffres du recouvrement :
- dans la fiche client et les listes de relance : crédit disponible et dû net de crédit ;
- page Rapports & KPI : crédits non imputés, dont ceux des clients qui ont aussi un dû (à imputer dans Guindy).
Pour information : ne change ni le dû des rapports de Hai, ni l'objectif, ni le classement.
"""
import glob
import os

import pandas as pd

from kapfay_chemins import ICI, CODE  # ICI = dossier de travail (données), CODE = fichiers de l'application
DONNEES = os.path.join(ICI, 'donnees')
_C = {}


_F = {}


def fichier():
    """Extract des lignes de crédit le plus récent (recherche gardée 5 s : la page d'accueil l'appelle pour chaque client)."""
    import time
    if _F and time.time() - _F['t'] < 5:
        return _F['f']
    f = [x for x in glob.glob(os.path.join(DONNEES, 'lignecredit*.xls*')) + glob.glob(os.path.join(DONNEES, 'ligne*credit*.xls*'))
         if not os.path.basename(x).startswith('~$')]
    _F['f'], _F['t'] = (max(set(f), key=os.path.getmtime) if f else None), time.time()
    return _F['f']


def _num(s):
    return pd.to_numeric(s.astype(str).str.replace('\u202f', '').str.replace('\xa0', '').str.replace(' ', '').str.replace(',', '.'),
                         errors='coerce').fillna(0.0)


def lire():
    """DataFrame des lignes de crédit (une ligne par LC), mis en cache tant que le fichier ne change pas."""
    f = fichier()
    if not f:
        return None
    cle = (f, os.path.getmtime(f))
    if _C.get('cle') != cle:
        brut = pd.read_excel(f, header=None, dtype=str)
        h = next((i for i in range(min(15, len(brut))) if 'Solde' in [str(v).strip() for v in brut.iloc[i].tolist()]), 4)
        df = brut.iloc[h + 1:].copy()
        cols = [str(v).strip() for v in brut.iloc[h].tolist()]
        df.columns = cols
        df = df.dropna(how='all')
        i_code = cols.index('Code')
        i_cc = cols.index('Code', i_code + 1) if cols.count('Code') > 1 else cols.index('Code Client')
        out = pd.DataFrame({
            'lc': df.iloc[:, i_code].astype(str).str.strip(),
            'date': pd.to_datetime(df['Date'], dayfirst=True, errors='coerce'),
            'entite': df.get('Entité', pd.Series('', index=df.index)).astype(str).str.strip(),
            'cc': df.iloc[:, i_cc].astype(str).str.strip(),
            'client': df['Client'].astype(str).str.strip(),
            'montant': _num(df['Montant']),
            'utilise': _num(df['Total Paiements']) if 'Total Paiements' in df else 0.0,
            'solde': _num(df['Solde']),
        })
        out = out[out.lc.str.startswith('LC')]
        date_fichier = None
        for i in range(min(5, len(brut))):
            v = str(brut.iloc[i, 0])
            if v.lower().startswith('date'):
                date_fichier = pd.to_datetime(v.split(':', 1)[-1].strip(), dayfirst=True, errors='coerce')
        _C['cle'], _C['df'], _C['date'] = cle, out, date_fichier
    return _C['df']


def par_client():
    """{code client: {'solde': crédit disponible, 'lignes': [(LC, date, montant, solde)]}} pour les lignes encore ouvertes.
    Calculé une fois par version de l'extract (la page d'accueil l'appelle pour chaque client affiché)."""
    df = lire()
    if df is None:
        return {}
    if _C.get('pc_cle') == _C.get('cle') and 'pc' in _C:
        return _C['pc']
    o = df[df.solde > 0.5]
    res = {}
    for cc, g in o.groupby('cc'):
        res[cc] = {'solde': float(g.solde.sum()), 'client': g.client.iloc[0], 'codes': ', '.join(g.sort_values('date').lc),
                   'lignes': [(r.lc, r.date, float(r.montant), float(r.solde)) for r in g.sort_values('date').itertuples()]}
    _C['pc'], _C['pc_cle'] = res, _C.get('cle')
    return res


def credit_client(code):
    return par_client().get(str(code).strip())


def synthese(clients):
    """clients : {code: objet client KapFay (solde, responsable, nom)}. Vue d'ensemble pour la page Rapports & KPI."""
    df = lire()
    if df is None:
        return None
    pc = par_client()
    lignes = []
    for cc, x in pc.items():
        c = clients.get(cc)
        du = float(c['solde']) if c else 0.0
        lignes.append(dict(cc=cc, client=(c['nom'] if c else x['client']), pic=(c.get('responsable') if c else '') or '—',
                           credit=x['solde'], du=du, imputable=min(du, x['solde']), net=du - min(du, x['solde']),
                           depuis=min((l[1] for l in x['lignes'] if pd.notna(l[1])), default=None), nb=len(x['lignes'])))
    a_imputer = sorted([l for l in lignes if l['du'] > 0.5], key=lambda l: -l['imputable'])
    sans_du = [l for l in lignes if l['du'] <= 0.5]
    pics = {}
    for l in a_imputer:
        p = pics.setdefault(l['pic'], dict(pic=l['pic'], nb=0, credit=0.0, imputable=0.0))
        p['nb'] += 1
        p['credit'] += l['credit']
        p['imputable'] += l['imputable']
    du_total = sum(float(c['solde']) for c in clients.values())
    imp = sum(l['imputable'] for l in a_imputer)
    return dict(date=_C.get('date'), total=sum(l['credit'] for l in lignes), nb=len(lignes),
                a_imputer=a_imputer, imputable=imp, credit_debiteurs=sum(l['credit'] for l in a_imputer),
                sans_du=sum(l['credit'] for l in sans_du), nb_sans_du=len(sans_du),
                du_total=du_total, du_net=du_total - imp, pics=sorted(pics.values(), key=lambda p: p['pic']))


BLOC = r"""{% set cr = credits_info() %}{% if cr %}
<div class="ind-b" style="background:#fff;border:1px solid var(--bord);border-radius:8px;padding:14px 18px;margin:18px 0;max-width:1100px">
<h3 style="margin:0 0 4px">Lignes de crédit clients <span class="petit">(pour information{% if cr.date %} · extract du {{ cr.date.strftime('%d/%m/%Y') }}{% endif %})</span></h3>
<p class="petit">Argent déjà reçu des clients et pas encore imputé sur une facture ou une NH. Il ne change ni les rapports de Hai ni l'objectif : il aide à lire le dû.</p>
<div class="cartes" style="margin:8px 0">
 <div class="carte"><b>{{ cr.total|fcfa }}</b><span>crédits non imputés · {{ cr.nb }} clients</span></div>
 <div class="carte"><b>{{ cr.imputable|fcfa }}</b><span>imputables sur un dû · {{ cr.a_imputer|length }} clients</span></div>
 <div class="carte"><b>{{ cr.du_net|fcfa }}</b><span>dû net de crédit (dû KapFay {{ cr.du_total|fcfa }})</span></div>
 <div class="carte"><b>{{ cr.sans_du|fcfa }}</b><span>crédits de {{ cr.nb_sans_du }} clients sans dû (à garder ou rembourser)</span></div>
</div>
{% if cr.a_imputer %}<details><summary style="cursor:pointer"><b>Clients à imputer dans Guindy</b> <span class="petit">— un crédit et un dû en même temps : imputer avant de relancer</span></summary>
<table style="margin-top:6px"><thead><tr><th>Code</th><th>Client</th><th>Resp.</th><th class="num">Crédit disponible</th><th class="num">Dû</th><th class="num">Imputable</th><th class="num">Reste dû après imputation</th><th>Crédit depuis</th></tr></thead><tbody>
{% for l in cr.a_imputer %}<tr><td><a href="{{ url_for('client', code=l.cc) }}">{{ l.cc }}</a></td><td>{{ l.client }}</td><td>{{ l.pic }}</td><td class="num">{{ l.credit|fcfa }}</td>
<td class="num">{{ l.du|fcfa }}</td><td class="num"><b>{{ l.imputable|fcfa }}</b></td><td class="num">{{ l.net|fcfa }}</td><td>{{ l.depuis.strftime('%d/%m/%Y') if l.depuis else '' }}</td></tr>{% endfor %}
</tbody></table>
<p class="petit">Par portefeuille (ordre alphabétique) : {% for p in cr.pics %}{{ p.pic }} {{ p.imputable|fcfa }} ({{ p.nb }}){{ ' · ' if not loop.last }}{% endfor %}</p></details>{% endif %}
</div>{% elif credits_absent() %}<p class="petit">Lignes de crédit : déposez l'extract Guindy « Lignes de crédit » (lignecredits.xlsx) pour voir les crédits clients non imputés.</p>{% endif %}
"""

ALERTE = r"""{% set _cr = credit_client(c.code) %}{% if _cr %}<div class="alerte" style="color:#1f5c8a">💳 Crédit disponible {{ _cr.solde|fcfa }}{% if _cr.solde >= c.solde - 0.5 %} : couvre tout le dû, imputer dans Guindy au lieu de relancer{% else %} : dû net {{ (c.solde - _cr.solde)|fcfa }} après imputation{% endif %}</div>{% endif %}"""


def installer(app, rendre, m, ETAT):
    import logging
    app.jinja_loader.mapping['credits_bloc'] = BLOC
    app.jinja_loader.mapping['credit_alerte'] = ALERTE

    def _cc(code):
        try:
            return credit_client(code)
        except Exception:
            logging.exception('Lignes de crédit')
            return None

    def _info():
        try:
            d = ETAT.get('donnees')
            return synthese(d.clients if d is not None else {})
        except Exception:
            logging.exception('Lignes de crédit : synthèse')
            return None
    app.jinja_env.globals['credit_client'] = _cc
    app.jinja_env.globals['credits_info'] = _info
    app.jinja_env.globals['credits_absent'] = lambda: fichier() is None
