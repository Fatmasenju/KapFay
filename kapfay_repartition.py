# -*- coding: utf-8 -*-
"""Importer à la main une nouvelle répartition des clients (qui suit quel client).

Page Données → « Répartition des clients » : choisir le fichier Excel de répartition, voir ce qui change,
puis « Appliquer ». KapFay met à jour l'onglet Répartition de recouvrement/parametres_recouvrement.xlsx
(copie de l'ancien dans recouvrement/sauvegarde_parametres/). Les clients absents du fichier gardent leur responsable.
"""
import datetime as dt
import logging
import os
import re
import shutil
import unicodedata

from flask import redirect, request, url_for

from kapfay_chemins import ICI, CODE  # ICI = dossier de travail (données), CODE = fichiers de l'application
REC = os.path.join(ICI, 'recouvrement')
PARAMS = os.path.join(REC, 'parametres_recouvrement.xlsx')
DEPOT = os.path.join(REC, 'repartitions_importees')
SAUVEGARDE = os.path.join(REC, 'sauvegarde_parametres')
STATUTS = {'actif': 'Actif', 'suspendu': 'Suspendu', 'terminated': 'Terminated', 'not yet started': 'Not yet Started'}


def _n(s):
    s = unicodedata.normalize('NFKD', str(s)).encode('ascii', 'ignore').decode().lower()
    return re.sub(r'\s+', ' ', s).strip()


def _col(entetes, *cles):
    for i, h in enumerate(entetes):
        if any(_n(h) == c for c in cles):
            return i
    for i, h in enumerate(entetes):
        if any(c in _n(h) for c in cles):
            return i
    return None


def lire_fichier(chemin):
    """Lit un fichier de répartition : {code: {'nom', 'pic', 'statut'}} + feuille utilisée.
    Cherche la ligne d'en-tête qui contient « Code » et une colonne responsable (Personne en charge / Responsable / PIC)."""
    import openpyxl
    wb = openpyxl.load_workbook(chemin, read_only=True, data_only=True)
    feuilles = sorted(wb.sheetnames, key=lambda s: 0 if 'repartition' in _n(s) else 1)
    for nom in feuilles:
        lignes = list(wb[nom].iter_rows(values_only=True))
        for i, l in enumerate(lignes[:30]):
            ent = ['' if v is None else str(v) for v in l]
            c_code = _col(ent, 'code client', 'code')
            c_pic = _col(ent, 'responsable (pic)', 'personne en charge', 'responsable', 'pic', 'recouvreuse')
            if c_code is None or c_pic is None:
                continue
            c_nom = _col(ent, 'client', 'nom', 'raison sociale')
            c_st = _col(ent, 'statut client', 'statut', 'status')
            res = {}
            for l2 in lignes[i + 1:]:
                if c_code >= len(l2) or l2[c_code] is None:
                    continue
                code = str(l2[c_code]).strip().upper()
                if not re.match(r'^[A-Z]\d{3,5}$', code) or code in res:
                    continue
                pic = str(l2[c_pic] or '').strip().upper()
                st = _n(l2[c_st]) if c_st is not None and c_st < len(l2) and l2[c_st] is not None else ''
                res[code] = {'nom': str(l2[c_nom]).strip() if c_nom is not None and c_nom < len(l2) and l2[c_nom] else '',
                             'pic': pic, 'statut': STATUTS.get(st, 'Actif')}
            if res:
                wb.close()
                return res, nom
    wb.close()
    raise ValueError("Aucune feuille avec une colonne « Code » et une colonne « Personne en charge » / « Responsable (PIC) ».")


def actuelle():
    import openpyxl
    wb = openpyxl.load_workbook(PARAMS, read_only=True)
    out = {}
    for l in list(wb['Répartition'].iter_rows(min_row=2, values_only=True)):
        if l and l[0]:
            out[str(l[0]).strip().upper()] = {'nom': l[1] or '', 'pic': str(l[2] or '').strip().upper(), 'statut': l[3] or 'Actif'}
    wb.close()
    return out


def comparer(nouv, anc, pics):
    deplaces, nouveaux, statuts, inconnus = [], [], [], []
    for code, x in sorted(nouv.items()):
        if x['pic'] not in pics:
            inconnus.append((code, x['nom'], x['pic'] or '(vide)'))
            continue
        a = anc.get(code)
        if a is None:
            nouveaux.append((code, x['nom'], x['pic']))
        else:
            if a['pic'] != x['pic']:
                deplaces.append((code, a['nom'] or x['nom'], a['pic'], x['pic']))
            if a['statut'] != x['statut']:
                statuts.append((code, a['nom'] or x['nom'], a['statut'], x['statut']))
    absents = sorted(set(anc) - set(nouv))
    return dict(deplaces=deplaces, nouveaux=nouveaux, statuts=statuts, inconnus=inconnus, absents=absents)


def appliquer(nouv, pics):
    """Écrit la nouvelle répartition dans l'onglet Répartition (les autres onglets ne bougent pas)."""
    import openpyxl
    os.makedirs(SAUVEGARDE, exist_ok=True)
    sauve = os.path.join(SAUVEGARDE, f"parametres_recouvrement ({dt.datetime.now():%Y-%m-%d %Hh%M}).xlsx")
    shutil.copy2(PARAMS, sauve)
    try:
        wb = openpyxl.load_workbook(PARAMS)
    except PermissionError:
        raise
    ws = wb['Répartition']
    anc = {}
    for r in range(2, ws.max_row + 1):
        c = ws.cell(r, 1).value
        if c:
            anc[str(c).strip().upper()] = [ws.cell(r, k).value for k in (1, 2, 3, 4)]
    for code, x in nouv.items():
        if x['pic'] not in pics:
            continue
        if code in anc:
            anc[code][2], anc[code][3] = x['pic'], x['statut']
            if not anc[code][1] and x['nom']:
                anc[code][1] = x['nom']
        else:
            anc[code] = [code, x['nom'], x['pic'], x['statut']]
    rows = sorted(anc.values(), key=lambda v: str(v[0]))
    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)
    for i, v in enumerate(rows, start=2):
        for k, val in enumerate(v, start=1):
            ws.cell(i, k, val)
    if ws.auto_filter.ref:
        ws.auto_filter.ref = f"A1:D{len(rows) + 1}"
    wb.save(PARAMS)
    return sauve, len(rows)


BLOC = r"""<h3 style="margin-top:26px">Répartition des clients</h3>
<p class="petit">Quand la direction change qui suit quel client, importe ici le fichier Excel de répartition
(colonnes « Code » et « Personne en charge » ou « Responsable (PIC) »). Tu vois d'abord ce qui change, rien n'est modifié avant « Appliquer ».</p>
<form class="barre" method="post" enctype="multipart/form-data" action="{{ url_for('repartition_apercu') }}" style="max-width:1000px">
 <input type="file" name="fichier" accept=".xlsx,.xlsm" required>
 <button type="submit">Voir les changements</button></form>"""

PAGE = r"""{% extends 'base' %}{% block contenu %}
<h2>Nouvelle répartition : {{ fichier }}</h2>
<p class="sous">Feuille lue : « {{ feuille }} » · {{ nb }} clients dans le fichier.
Rien n'est encore modifié : vérifie puis clique sur « Appliquer ».</p>
{% if erreur %}<div class="err">{{ erreur }}</div>{% endif %}
<h3>Clients qui changent de responsable ({{ c.deplaces|length }})</h3>
{% if c.deplaces %}<table style="max-width:900px"><thead><tr><th>Code</th><th>Client</th><th>Avant</th><th>Après</th></tr></thead><tbody>
{% for code, nom, a, b in c.deplaces %}<tr><td>{{ code }}</td><td>{{ nom }}</td><td>{{ a }}</td><td><b>{{ b }}</b></td></tr>{% endfor %}</tbody></table>
{% else %}<p class="petit">Aucun.</p>{% endif %}
<h3>Nouveaux clients ({{ c.nouveaux|length }})</h3>
{% if c.nouveaux %}<table style="max-width:900px"><thead><tr><th>Code</th><th>Client</th><th>Responsable</th></tr></thead><tbody>
{% for code, nom, p in c.nouveaux %}<tr><td>{{ code }}</td><td>{{ nom }}</td><td>{{ p }}</td></tr>{% endfor %}</tbody></table>
{% else %}<p class="petit">Aucun.</p>{% endif %}
{% if c.statuts %}<h3>Statut modifié ({{ c.statuts|length }})</h3>
<table style="max-width:900px"><thead><tr><th>Code</th><th>Client</th><th>Avant</th><th>Après</th></tr></thead><tbody>
{% for code, nom, a, b in c.statuts %}<tr><td>{{ code }}</td><td>{{ nom }}</td><td>{{ a }}</td><td>{{ b }}</td></tr>{% endfor %}</tbody></table>{% endif %}
{% if c.inconnus %}<div class="err">{{ c.inconnus|length }} ligne(s) ignorée(s), responsable non reconnu (attendu : {{ pics|join(', ') }}) :
{% for code, nom, p in c.inconnus %}{{ code }} {{ nom }} ({{ p }}){{ ', ' if not loop.last }}{% endfor %}</div>{% endif %}
{% if c.absents %}<p class="petit">{{ c.absents|length }} client(s) des paramètres ne sont pas dans ce fichier : ils gardent leur responsable actuel.</p>{% endif %}
<form method="post" action="{{ url_for('repartition_appliquer') }}" style="margin-top:18px">
 <input type="hidden" name="fichier" value="{{ fichier }}">
 <button type="submit" class="ok" {{ 'disabled' if not (c.deplaces or c.nouveaux or c.statuts) }}>✔ Appliquer cette répartition</button>
 <a href="{{ url_for('donnees') }}" style="margin-left:14px">Annuler</a></form>
<p class="petit">L'ancien fichier de paramètres est gardé dans <code>recouvrement/sauvegarde_parametres</code>.
Pense à cliquer ensuite sur « Mettre à jour les rapports » pour que les rapports et les objectifs suivent la nouvelle répartition.</p>
{% endblock %}"""


def installer(app, rendre, m, ETAT, charger=None):
    app.jinja_loader.mapping['repartition_bloc'] = BLOC
    app.jinja_loader.mapping['repartition'] = PAGE

    def pics():
        from kapfay_local import RECOUVREUSES
        return list(RECOUVREUSES)

    @app.route('/repartition/apercu', methods=['POST'])
    def repartition_apercu():
        f = request.files.get('fichier')
        if not f or not f.filename:
            return redirect(url_for('donnees', msg="Choisis d'abord le fichier de répartition."))
        os.makedirs(DEPOT, exist_ok=True)
        nom = os.path.basename(f.filename)
        f.save(os.path.join(DEPOT, nom))
        try:
            nouv, feuille = lire_fichier(os.path.join(DEPOT, nom))
            c = comparer(nouv, actuelle(), pics())
        except Exception as e:
            logging.exception('Répartition : lecture')
            return redirect(url_for('donnees', msg=f"⚠ Répartition non lue : {e}"))
        return rendre('repartition', titre='Répartition', page='donnees', fichier=nom, feuille=feuille, nb=len(nouv), c=c,
                      pics=pics(), erreur=None)

    @app.route('/repartition/appliquer', methods=['POST'])
    def repartition_appliquer():
        nom = os.path.basename(request.form.get('fichier', ''))
        chemin = os.path.join(DEPOT, nom)
        if not nom or not os.path.exists(chemin):
            return redirect(url_for('donnees', msg="⚠ Fichier de répartition introuvable, recommence l'import."))
        try:
            nouv, _ = lire_fichier(chemin)
            c = comparer(nouv, actuelle(), pics())
            sauve, n = appliquer(nouv, pics())
        except PermissionError:
            return redirect(url_for('donnees', msg="⚠ parametres_recouvrement.xlsx est ouvert dans Excel : ferme-le puis recommence."))
        except Exception as e:
            logging.exception('Répartition : application')
            return redirect(url_for('donnees', msg=f"⚠ Répartition non appliquée : {e}"))
        if charger:
            try:
                charger()
            except Exception:
                logging.exception('Répartition : rechargement')
        msg = (f"✅ Répartition appliquée : {len(c['deplaces'])} client(s) changent de responsable, {len(c['nouveaux'])} nouveau(x), "
               f"{len(c['statuts'])} statut(s) modifié(s). {n} clients dans les paramètres. "
               "Clique sur « Mettre à jour les rapports » pour recalculer.")
        return redirect(url_for('donnees', msg=msg))
