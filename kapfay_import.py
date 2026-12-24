# -*- coding: utf-8 -*-
"""Importer depuis Téléchargements en un clic.

Pour chaque type d'extract Guindy (factures, règlements, prestations, NH, devis, débours, caisse, paiements, mails)
et pour le suivi des courriers : prend le fichier le plus récent de Téléchargements et le copie dans donnees/
s'il est plus récent que celui déjà utilisé. Le suivi remplace donnees/Suivi_Letter_Relance.xlsx
(l'ancien est gardé dans sauvegarde_suivi/). Rien n'est supprimé de Téléchargements.
"""
import datetime as dt
import filecmp
import logging
import os
import re
import shutil

from flask import redirect, url_for

from kapfay_chemins import ICI, CODE  # ICI = dossier de travail (données), CODE = fichiers de l'application
SAUVEGARDE_SUIVI = os.path.join(ICI, 'sauvegarde_suivi')


def dossiers_telechargements():
    h = os.path.expanduser('~')
    out = []
    for d in (os.path.join(h, 'Downloads'), os.path.join(h, 'Téléchargements'), os.path.join(h, 'Downloads', '01 Exports Guindy')):
        if os.path.isdir(d) and d not in out:
            out.append(d)
    # exports rangés par mois (« 01 Exports Guindy/2026-12 ») : les 2 mois les plus récents
    g = os.path.join(h, 'Downloads', '01 Exports Guindy')
    try:
        mois = sorted([x for x in os.listdir(g) if re.match(r'^\d{4}-\d{2}$', x)], reverse=True)[:2]
        out += [os.path.join(g, x) for x in mois]
    except OSError:
        pass
    return out


def candidats(m):
    """Le fichier le plus récent de chaque type dans Téléchargements : {type: chemin}."""
    best = {}
    for d in dossiers_telechargements():
        try:
            noms = os.listdir(d)
        except OSError:
            continue
        for n in noms:
            if n.startswith('~$'):
                continue
            p = os.path.join(d, n)
            t = m.type_de_fichier(n)
            if not t or not os.path.isfile(p):
                continue
            if t not in best or os.path.getmtime(p) > os.path.getmtime(best[t]):
                best[t] = p
    return best


def chemin_suivi(m, cfg):
    p = (cfg or {}).get('fichier_suivi')
    return p if p else os.path.join(m.DOSSIER_DONNEES, 'Suivi_Letter_Relance.xlsx')


def a_importer(m, cfg):
    """Ce qui est plus récent dans Téléchargements que dans Données : [(type, source, destination, remplace)]."""
    actuels = m.fichiers_donnees(cfg)
    res = []
    for t, src in candidats(m).items():
        if t == 'suivi':
            dst = chemin_suivi(m, cfg)
            if os.path.exists(dst) and (os.path.getmtime(src) <= os.path.getmtime(dst) or filecmp.cmp(src, dst, shallow=False)):
                continue
            res.append((t, src, dst, os.path.exists(dst)))
            continue
        cur = actuels.get(t) if isinstance(actuels.get(t), str) else None
        if cur and (os.path.getmtime(src) <= os.path.getmtime(cur) or filecmp.cmp(src, cur, shallow=False)):
            continue
        dst = os.path.join(m.DOSSIER_DONNEES, os.path.basename(src))
        if os.path.exists(dst):
            if filecmp.cmp(src, dst, shallow=False):
                continue
            b, e = os.path.splitext(os.path.basename(src))
            dst = os.path.join(m.DOSSIER_DONNEES, f"{b} ({dt.datetime.fromtimestamp(os.path.getmtime(src)):%Y-%m-%d %Hh%M}){e}")
        res.append((t, src, dst, False))
    ordre = list(m.TYPES_FICHIERS)
    return sorted(res, key=lambda x: ordre.index(x[0]) if x[0] in ordre else 99)


def importer(m, cfg):
    """Copie les nouveaux extracts. Renvoie (importés [(libellé, nom, date)], erreurs [texte])."""
    os.makedirs(m.DOSSIER_DONNEES, exist_ok=True)
    faits, erreurs = [], []
    for t, src, dst, remplace in a_importer(m, cfg):
        lib = m.TYPES_FICHIERS.get(t, t).split(' (')[0]
        try:
            if t == 'suivi' and remplace:
                os.makedirs(SAUVEGARDE_SUIVI, exist_ok=True)
                sv = os.path.join(SAUVEGARDE_SUIVI, f"Suivi_Letter_Relance - sauvegarde du {dt.datetime.fromtimestamp(os.path.getmtime(dst)):%Y-%m-%d %Hh%M}.xlsx")
                if not os.path.exists(sv):
                    shutil.copy2(dst, sv)
            shutil.copy2(src, dst)
            faits.append((lib, os.path.basename(src), dt.datetime.fromtimestamp(os.path.getmtime(src))))
        except PermissionError:
            erreurs.append(f"{lib} : le fichier est ouvert dans Excel, ferme-le puis recommence.")
        except Exception as e:
            logging.exception('Import depuis Téléchargements')
            erreurs.append(f"{lib} : {e}")
    return faits, erreurs


BLOC = r"""{% set imp = import_nouveaux() %}
<div style="display:flex;gap:12px;align-items:center;background:#fff;border:1px solid var(--bord);border-left:5px solid {{ '#2e9c8f' if imp else '#cfd8e3' }};border-radius:8px;padding:12px 16px;margin-bottom:14px;max-width:1000px">
 <div><b>{% if imp %}{{ imp|length }} nouveau(x) fichier(s) dans Téléchargements{% else %}Données à jour{% endif %}</b>
 <div class="petit">{% if imp %}{% for t, src, dst, r in imp %}{{ src|basename }}{{ ', ' if not loop.last }}{% endfor %}{% else %}Aucun extract plus récent dans Téléchargements.{% endif %}</div></div>
 <form method="post" action="{{ url_for('importer_telechargements') }}" style="margin-left:auto"><button type="submit" {{ 'class=sec' if not imp }}>📥 Importer depuis Téléchargements</button></form>
</div>"""

BANDEAU = r"""{% set imp = import_nouveaux() %}{% if imp %}<div style="display:flex;gap:10px;align-items:center;background:#fff;border:1px solid #bfe3df;border-left:5px solid #2e9c8f;border-radius:8px;padding:10px 14px;margin-bottom:14px">
<b>📥 {{ imp|length }} nouvel(s) extract(s) dans Téléchargements</b><span class="petit">{% for t, src, dst, r in imp %}{{ src|basename }}{{ ', ' if not loop.last }}{% endfor %}</span>
<form method="post" action="{{ url_for('importer_telechargements') }}" style="margin-left:auto"><button type="submit">Importer</button></form></div>{% endif %}"""


def installer(app, rendre, m, ETAT, charger):
    app.jinja_loader.mapping['import_bloc'] = BLOC
    app.jinja_loader.mapping['import_bandeau'] = BANDEAU
    app.jinja_env.filters.setdefault('basename', os.path.basename)

    def nouveaux():
        try:
            return a_importer(m, ETAT.get('cfg') or m.charger_config())
        except Exception:
            logging.exception('Import : recherche dans Téléchargements')
            return []
    app.jinja_env.globals['import_nouveaux'] = nouveaux

    @app.route('/importer-telechargements', methods=['POST'])
    def importer_telechargements():
        faits, erreurs = importer(m, ETAT.get('cfg') or m.charger_config())
        try:
            charger()
        except Exception:
            logging.exception('Import : rechargement')
        if faits:
            msg = f"✅ {len(faits)} fichier(s) importé(s) : " + ' · '.join(f"{lib} ({nom}, {d:%d/%m %Hh%M})" for lib, nom, d in faits)
        else:
            msg = "Rien de nouveau dans Téléchargements : les données sont déjà à jour."
        if erreurs:
            msg += ' — ⚠ ' + ' ; '.join(erreurs)
        return redirect(url_for('donnees', msg=msg))
