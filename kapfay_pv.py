# -*- coding: utf-8 -*-
"""KapFay — module PV AGO / AGE.
Honoraires KAP et droits d'enregistrement des PV d'assemblée, rapport complet et rapports pour le Juridique.
Branché sur l'application par relance_app.py : kapfay_pv.installer(app, rendre, m, ETAT).

Le calcul se fait dans la page (assets/pv/pv_rapport.html), à partir des extracts du dossier donnees :
reglements, prestationventeservices, factures, prestationnotehonoraires, devis, debours, entreesortiecaisses.
"""
import json
import os

from flask import Response, abort, send_file, send_from_directory

from kapfay_chemins import ICI, CODE  # ICI = dossier de travail (données), CODE = fichiers de l'application
DOSSIER = os.path.join(CODE, 'assets', 'pv')
PAGE_HTML = os.path.join(DOSSIER, 'pv_rapport.html')

# case de la page -> type d'extract reconnu par moteur.type_de_fichier
CASES = [('reg', 'reglements'), ('fac', 'lignes'), ('fac2', 'factures'), ('nh', 'nh'),
         ('dev', 'devis'), ('deb', 'debours'), ('cai', 'caisse')]

PAGE = r"""{% extends 'base' %}{% block contenu %}
<h2>PV AGO / AGE</h2>
<p class="sous">Honoraires KAP et droits d'enregistrement des PV d'assemblée, à partir des extracts du dossier Données
(règlements, factures, NH, devis, journal des débours, caisse). Rapport complet et rapports pour le Juridique.</p>
<iframe src="{{ url_for('pv_app') }}" title="PV AGO / AGE"
 style="width:100%;height:calc(100vh - 150px);min-height:600px;border:1px solid #d9dfea;border-radius:8px;background:#fff"></iframe>
{% endblock %}"""


def corrections():
    """Corrections confirmées (recouvrement/pv_corrections.json) : appliquées par la page au calcul du rapport."""
    try:
        with open(os.path.join(ICI, 'recouvrement', 'pv_corrections.json'), encoding='utf-8') as h:
            return json.load(h)
    except Exception:
        return {}


def installer(app, rendre, m, ETAT):
    app.jinja_loader.mapping['pv'] = PAGE

    def fichiers():
        f = m.fichiers_donnees(ETAT.get('cfg') or m.charger_config())
        return {k: v for k, v in f.items() if isinstance(v, str) and os.path.isfile(v)}

    @app.route('/pv')
    def pv():
        return rendre('pv', titre='PV AGO / AGE', page='pv')

    @app.route('/pv/app')
    def pv_app():
        if not os.path.exists(PAGE_HTML):
            abort(404)
        with open(PAGE_HTML, encoding='utf-8') as h:
            html = h.read()
        # bibliothèques servies par KapFay : la page marche sans internet
        html = html.replace('https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js', '/pv/lib/xlsx.full.min.js')
        html = html.replace('https://cdnjs.cloudflare.com/ajax/libs/exceljs/4.4.0/exceljs.min.js', '/pv/lib/exceljs.min.js')
        f = fichiers()
        conf = {'fichiers': [{'case': case, 'nom': os.path.basename(f[t]), 'url': f'/pv/fichier/{t}'}
                             for case, t in CASES if t in f],
                'dossier': getattr(m, 'DOSSIER_DONNEES', ''), 'corrections': corrections()}
        html = html.replace('<script id="preload"', '<script>window.KAPFAY_PV=' + json.dumps(conf, ensure_ascii=False) + ';</script>\n<script id="preload"', 1)
        r = Response(html, mimetype='text/html')
        r.headers['Cache-Control'] = 'no-store'
        return r

    @app.route('/pv/lib/<path:nom>')
    def pv_lib(nom):
        return send_from_directory(DOSSIER, nom)

    @app.route('/pv/fichier/<t>')
    def pv_fichier(t):
        if t not in dict((b, a) for a, b in CASES):
            abort(404)
        f = fichiers().get(t)
        if not f:
            abort(404)
        r = send_file(f, as_attachment=False, download_name=os.path.basename(f))
        r.headers['Cache-Control'] = 'no-store'
        return r
