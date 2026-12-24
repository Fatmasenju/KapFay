# -*- coding: utf-8 -*-
"""Fiche client enrichie : montants dus par type, devis non facturés, dernier règlement, responsables.

Sources (lues dans le dossier de l'outil, mises en cache tant que les fichiers ne changent pas) :
- donnees/factures*.xlsx, prestationnotehonoraires*.xlsx  -> déjà chargés par KapFay (pièces impayées)
- donnees/devis_all*.xlsx      -> devis non encore facturés (code absent de la colonne Contrat des factures)
- donnees/reglements*.xlsx     -> dernier règlement du client
- donnees/clients*.xlsx        -> collaborateurs et CDM affectés au client dans Guindy
- recouvrement/equipe.xlsx     -> département et poste de chaque personne
"""
import glob
import os
import re

import pandas as pd

from kapfay_chemins import ICI, CODE  # ICI = dossier de travail (données), CODE = fichiers de l'application
DONNEES = os.path.join(ICI, 'donnees')
EQUIPE = os.path.join(ICI, 'recouvrement', 'equipe.xlsx')
_CACHE = {}


def _dernier(motif):
    f = [x for x in glob.glob(os.path.join(DONNEES, motif)) if not os.path.basename(x).startswith('~$')]
    return max(f, key=os.path.getmtime) if f else None


def _cle(*fichiers):
    return tuple((f, os.path.getmtime(f)) for f in fichiers if f and os.path.exists(f))


def _lire_guindy(f):
    brut = pd.read_excel(f, header=None)
    for i in range(min(15, len(brut))):
        vals = [str(v).strip().lower() for v in brut.iloc[i].tolist()]
        if 'code' in vals or 'code client' in vals or 'nom du client' in vals:
            df = brut.iloc[i + 1:].copy()
            df.columns = [str(v).strip() for v in brut.iloc[i].tolist()]
            return df.dropna(how='all')
    return pd.read_excel(f)


def _norm(s):
    return re.sub(r'\s+', ' ', str(s or '')).strip().lower()


def _noms(cellule):
    s = str(cellule or '')
    return [] if s.strip() in ('', 'nan', 'None') else [re.sub(r'\s+', ' ', x).strip() for x in s.split(',') if x.strip()]


# ------------------------------------------------------------------ devis non facturés
def devis_non_factures():
    fd, ff = _dernier('devis*.xls*'), _dernier('factures*.xls*')
    cle = ('devis', _cle(fd, ff))
    if cle in _CACHE:
        return _CACHE[cle]
    res = {}
    if fd:
        dv = _lire_guindy(fd)
        factures = set()
        if ff:
            fa = _lire_guindy(ff)
            for col in fa.columns:
                if col.lower() in ('contrat', 'devis'):
                    factures |= {str(x).strip() for x in fa[col].dropna()}
        dv = dv[dv['Code'].notna()]
        dv = dv[~dv['Code'].astype(str).str.strip().isin(factures)]
        dv['ttc'] = pd.to_numeric(dv.get('Montant TTC'), errors='coerce').fillna(0)
        for cc, g in dv.groupby(dv['Code Client'].astype(str).str.strip()):
            res[cc] = {'montant': float(g.ttc.sum()), 'nb': int(len(g)),
                       'liste': [(str(r['Code']), str(r.get('Date', ''))[:10], str(r.get('Libellé', ''))[:80], float(r.ttc))
                                 for _, r in g.iterrows()]}
    _CACHE.clear() if len(_CACHE) > 20 else None
    _CACHE[cle] = res
    return res


# ------------------------------------------------------------------ dernier règlement
def derniers_reglements():
    fr = _dernier('reglements*.xls*') or _dernier('règlements*.xls*')
    cle = ('reg', _cle(fr))
    if cle in _CACHE:
        return _CACHE[cle]
    res = {}
    if fr:
        rg = _lire_guindy(fr)
        rg = rg[rg['Code Client'].notna()]
        rg['_d'] = pd.to_datetime(rg['Date'], dayfirst=True, errors='coerce')
        rg['_m'] = pd.to_numeric(rg['Montant'], errors='coerce').fillna(0)
        rg = rg[rg._d.notna() & (rg._m > 0)]
        for cc, g in rg.groupby(rg['Code Client'].astype(str).str.strip()):
            jour = g._d.max()
            j = g[g._d == jour]
            res[cc] = {'date': jour, 'montant': float(j._m.sum()),
                       'mode': ', '.join(sorted({str(x) for x in j.get('Type de Paiement', pd.Series(dtype=str)).dropna()})),
                       'pieces': ', '.join(str(x) for x in j.get('Numéro de pièce', pd.Series(dtype=str)).dropna())}
    _CACHE[cle] = res
    return res


# ------------------------------------------------------------------ équipe et responsables
def equipe():
    cle = ('eq', _cle(EQUIPE))
    if cle in _CACHE:
        return _CACHE[cle]
    res = {}
    if os.path.exists(EQUIPE):
        brut = pd.read_excel(EQUIPE, header=None)
        for i in range(min(15, len(brut))):
            vals = [str(v).strip() for v in brut.iloc[i].tolist()]
            if 'Nom' in vals:
                cols = {v: j for j, v in enumerate(vals)}
                jn = cols['Nom']
                jd = max(j for j, v in enumerate(vals) if v in ('Département', 'Departement'))
                jp = max(j for j, v in enumerate(vals) if v == 'Poste')
                for _, r in brut.iloc[i + 1:].iterrows():
                    n, d, p = r.iloc[jn], r.iloc[jd], r.iloc[jp]
                    if pd.isna(n):
                        continue
                    d, p = ('' if pd.isna(d) else str(d).strip()), ('' if pd.isna(p) else str(p).strip())
                    if d.upper() == 'DM' and p in ('Comptable', 'Social', 'Juridique', 'Fiscal'):
                        d, p = p, 'DM'                     # département et poste inversés
                    role = 'DM' if p.upper() == 'DM' else ('CDM' if p.upper().startswith('CDM') else 'Collab')
                    res[_norm(n)] = {'nom': re.sub(r'\s+', ' ', str(n)).strip(), 'dept': d, 'poste': p, 'role': role}
                break
    _CACHE[cle] = res
    return res


def affectations():
    fc = _dernier('clients*.xls*')
    cle = ('aff', _cle(fc))
    if cle in _CACHE:
        return _CACHE[cle]
    res = {}
    if fc:
        cl = _lire_guindy(fc)
        c_code = next((c for c in cl.columns if c.lower() == 'code client'), None)
        c_coll = [c for c in cl.columns if c.lower().startswith('collaborateur')]
        c_cdm = next((c for c in cl.columns if c.upper() == 'CDM'), None)
        if c_code:
            for _, r in cl.iterrows():
                cc = str(r[c_code]).strip()
                if cc in ('', 'nan'):
                    continue
                coll = [n for c in c_coll for n in _noms(r[c])]
                cdm = _noms(r[c_cdm]) if c_cdm else []
                res[cc] = {'collab': coll, 'cdm': cdm}
    _CACHE[cle] = res
    return res


def responsables(code):
    a = affectations().get(str(code))
    if not a:
        return None
    eq = equipe()
    out = {'DM': [], 'CDM': [], 'Comptable': [], 'Social': [], 'Juridique': [], 'Fiscal': [], 'Autres': []}

    def ajoute(k, n):
        if n not in out[k]:
            out[k].append(n)
    for n in a['cdm']:
        p = eq.get(_norm(n))
        ajoute('DM' if p and p['role'] == 'DM' else 'CDM', n)
    for n in a['collab']:
        p = eq.get(_norm(n))
        if not p:
            ajoute('Autres', n)
        elif p['role'] in ('DM', 'CDM'):
            ajoute(p['role'], n)
        elif p['dept'] in out:
            ajoute(p['dept'], n)
        elif p['dept'] != 'Finance':
            ajoute('Autres', n)
    return {k: v for k, v in out.items() if v}


# ------------------------------------------------------------------ synthèse pour la fiche
def synthese(code, pieces):
    p = pieces[pieces.code_client == str(code)]
    fac = float(p.loc[p.type == 'Facture', 'solde'].sum())
    nh = float(p.loc[p.type != 'Facture', 'solde'].sum())
    dv = devis_non_factures().get(str(code), {'montant': 0.0, 'nb': 0, 'liste': []})
    return {
        'factures': fac, 'nb_factures': int((p.type == 'Facture').sum()),
        'nh': nh, 'nb_nh': int((p.type != 'Facture').sum()),
        'total': fac + nh,
        'devis': dv['montant'], 'nb_devis': dv['nb'], 'devis_liste': dv['liste'],
        'reglement': derniers_reglements().get(str(code)),
        'responsables': responsables(code),
        'sources': {'clients': bool(_dernier('clients*.xls*')), 'equipe': os.path.exists(EQUIPE),
                    'devis': bool(_dernier('devis*.xls*')), 'reglements': bool(_dernier('reglements*.xls*'))},
    }


BLOC = r"""
{% set s = fiche_synthese(c.code) %}
<div class="cartes fiche2">
 <div class="carte total"><b>{{ s.total|fcfa }}</b><span>FCFA dus (factures + NH)</span></div>
 <div class="carte"><b>{{ s.factures|fcfa }}</b><span>Factures ({{ s.nb_factures }})</span></div>
 <div class="carte"><b>{{ s.nh|fcfa }}</b><span>Notes d'honoraires ({{ s.nb_nh }})</span></div>
 <div class="carte"><b>{{ s.devis|fcfa }}</b><span>Devis non facturés ({{ s.nb_devis }}){% if not s.sources.devis %} · extract devis absent{% endif %}</span></div>
 <div class="carte"><b>{% if s.reglement %}{{ s.reglement.montant|fcfa }}{% else %}—{% endif %}</b>
  <span>{% if s.reglement %}Dernier règlement le {{ s.reglement.date.strftime('%d/%m/%Y') }}{% if s.reglement.mode %} ({{ s.reglement.mode|lower }}){% endif %}{% elif s.sources.reglements %}Aucun règlement trouvé{% else %}extract règlements absent{% endif %}</span></div>
</div>
{% set _cr = credit_client(c.code) if credit_client is defined else none %}{% if _cr %}
<div class="cartes fiche2">
 <div class="carte" style="border-top:4px solid #1f5c8a"><b>{{ _cr.solde|fcfa }}</b><span>Crédit disponible (non imputé) · {{ _cr.codes }}</span></div>
 <div class="carte"><b>{{ [s.total - _cr.solde, 0]|max|fcfa }}</b><span>Dû net de crédit{% if _cr.solde >= s.total - 0.5 and s.total > 0 %} · le crédit couvre tout le dû : imputer dans Guindy{% endif %}</span></div>
</div>{% endif %}
<div class="cartes fiche2">
 <div class="carte"><b>{{ c.age_max }} j</b><span>plus ancienne pièce</span></div>
 <div class="carte n{{ c.suggestion }} large"><b>{{ ('Courrier %d'|format(c.suggestion)) if c.suggestion else c.statut }}</b><span>{{ c.raison }}</span></div>
</div>
<div class="resp">
 <b>Responsables :</b> Recouvrement : {{ c.responsable or '—' }}
 {% if s.responsables %}{% for k, v in s.responsables.items() %} · {{ k }} : {{ v|join(', ') }}{% endfor %}
 {% elif not s.sources.clients %} · <span class="petit">déposez l'extract clients de Guindy (clients_….xlsx) dans le dossier donnees pour voir CDM, DM et collaborateurs</span>
 {% else %} · <span class="petit">client absent de l'extract clients</span>{% endif %}
</div>
{% if s.devis_liste %}<details class="petit" style="margin:4px 0 10px"><summary>Voir les devis non facturés</summary>
<table><tbody>{% for d in s.devis_liste %}<tr><td>{{ d[0] }}</td><td>{{ d[1] }}</td><td>{{ d[2] }}</td><td class="num">{{ d[3]|fcfa }}</td></tr>{% endfor %}</tbody></table></details>{% endif %}
<style>.fiche2 .carte b{font-size:20px}.fiche2{margin-top:10px}.fiche2 .total{border-top:4px solid #102E38}.fiche2 .large{min-width:360px}.resp{margin:10px 0;line-height:1.6}</style>
"""


def installer(app, rendre, m, ETAT):
    app.jinja_loader.mapping['fiche_synthese'] = BLOC

    def _syn(code):
        try:
            return synthese(code, ETAT['donnees'].pieces)
        except Exception as e:  # une source illisible ne doit pas casser la fiche
            return {'factures': 0, 'nb_factures': 0, 'nh': 0, 'nb_nh': 0, 'total': 0, 'devis': 0, 'nb_devis': 0,
                    'devis_liste': [], 'reglement': None, 'responsables': {'Erreur': [str(e)]},
                    'sources': {'clients': True, 'equipe': True, 'devis': True, 'reglements': True}}
    app.jinja_env.globals['fiche_synthese'] = _syn
