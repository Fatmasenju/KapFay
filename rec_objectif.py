"""Objectif de recouvrement par facture / NH.

Règle de la direction (décembre 2026) :
  - client sans moratoire : objectif = (dû au début − avoir) × taux de la catégorie du client ;
  - client en moratoire signé : objectif = échéances du moratoire tombant dans le mois, sans dépasser son dû.
    L'objectif du client est réparti sur ses factures au prorata du dû (pour garder le détail par facture des KPI).
Les plans viennent du fichier Excel des moratoires (qui fait foi) et des plans signés dans KapFay.
"""
import logging

import pandas as pd


def fin_de_mois(d):
    return (pd.Timestamp(d) + pd.offsets.MonthEnd(0)).normalize()


def mensualites(debut, fin=None):
    """{code client: {'montant': échéances du mois, 'echeances': [(date, montant)], 'source': 'excel'|'kapfay'}} pour les plans signés."""
    debut = pd.Timestamp(debut).normalize()
    fin = pd.Timestamp(fin).normalize() if fin is not None else fin_de_mois(debut)
    res = {}
    try:
        import kapfay_dossiers as KD
        for code, x in KD.tous().items():
            pl = next((p for p in reversed(x.get('plans') or []) if p.get('statut') == 'actif'), None)
            if not pl:
                continue
            ech = []
            for e in pl.get('echeances') or []:
                d = pd.to_datetime(e.get('date'), errors='coerce')
                if pd.notna(d) and debut <= d.normalize() <= fin:
                    ech.append((d.date(), float(e.get('montant') or 0)))
            res[str(code).upper()] = dict(montant=sum(m for _, m in ech), echeances=ech, source=pl.get('source') or 'kapfay',
                                          nom=x.get('nom', ''))
    except Exception:
        logging.exception('Mensualités des moratoires')
    return res


def objectif_lignes(O, taux_cat, mora):
    """O : lignes du stock d'ouverture (colonnes cc, du0, avoir, cat0). Renvoie (objectif par ligne, taux appliqué par ligne)."""
    net = (O.du0 - O.avoir).astype(float)
    t = O.cat0.map(taux_cat).fillna(0).astype(float)
    obj = net * t
    t_app = t.copy()
    cc = O.cc.astype(str).str.upper()
    for code, m in (mora or {}).items():
        sel = cc == code
        if not sel.any():
            continue
        net_c = float(net[sel].sum())
        if net_c <= 0:
            continue
        cible = min(float(m['montant']), net_c)
        taux_c = cible / net_c
        obj[sel] = net[sel] * taux_c
        t_app[sel] = taux_c
    return obj, t_app
