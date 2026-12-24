# -*- coding: utf-8 -*-
"""
KAPFAY — OUTIL DE RELANCES KAP
Lancer :  python relance_app.py   (ou double-clic sur LANCER_RELANCES.bat)
L'outil s'ouvre dans le navigateur à l'adresse http://127.0.0.1:5055
"""
import datetime as dt
import json
import os
import sys
import threading
import time
import webbrowser

os.environ.setdefault('KAPFAY_T0', str(time.time()))   # lancement direct (sans le lanceur)
from flask import Flask, abort, redirect, request, send_file, send_from_directory, url_for
from jinja2 import DictLoader

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from kapfay_chemins import ICI as ICI_DONNEES, CODE as CODE_APP  # noqa: E402  (dossier de travail / fichiers de l'application)
import moteur as m  # noqa: E402

app = Flask(__name__)
app.secret_key = 'kap-relances'

# pythonw n'a pas de console : tout ce qui s'écrirait à l'écran part dans le journal
import logging  # noqa: E402
from logging.handlers import RotatingFileHandler  # noqa: E402
_h = RotatingFileHandler(m.FICHIER_JOURNAL, maxBytes=1_000_000, backupCount=2, encoding='utf-8')
_h.setFormatter(logging.Formatter('%(asctime)s %(levelname)s %(message)s'))
logging.getLogger().addHandler(_h)
logging.getLogger().setLevel(logging.INFO)
logging.getLogger('werkzeug').setLevel(logging.WARNING)       # pas chaque clic, seulement les problèmes
if sys.stdout is None or sys.stderr is None:
    _flux = open(m.FICHIER_JOURNAL + '.console', 'a', encoding='utf-8', buffering=1)
    sys.stdout = sys.stdout or _flux
    sys.stderr = sys.stderr or _flux
ETAT = {'donnees': None, 'cfg': None, 'pret': False, 'sig': None, 'vu': 0.0, 'verrou': threading.Lock(),
        'dernier_ping': time.time(), 'recharge_en_cours': False}
_T0 = float(os.environ.get('KAPFAY_T0') or time.time())   # double-clic (lanceur) ou début de ce fichier
_CHRONO = {'premiere_page': False}


def chrono(txt):
    """Temps d'ouverture dans kapfay.log : pour savoir ce qui ralentit le démarrage."""
    logging.info('CHRONO %s : %.1f s depuis le lancement', txt, time.time() - _T0)


def _donnees_en_erreur(msg):
    d = m.Donnees(fichiers={})
    d.erreurs.append(msg)
    d.contrats = {}
    d.info = {}
    return d


def charger():
    """Charge les données. En cas d'échec, garde les données précédentes au lieu de tout bloquer."""
    with ETAT['verrou']:
        try:
            ETAT['cfg'] = m.charger_config()
        except Exception:
            logging.exception('Lecture de config.json')
            ETAT['cfg'] = json.loads(json.dumps(m.CONFIG_DEFAUT))
        try:
            t = time.time()
            fichiers = m.fichiers_donnees(ETAT['cfg'])
            ETAT['sig'] = m.signature_fichiers(fichiers, ETAT['cfg'])
            d = m.charger_donnees(ETAT['cfg'])
            ETAT['donnees'] = d
            chrono(f"données {'reprises du cache' if getattr(d, 'depuis_cache', False) else 'relues dans les extracts'} "
                   f"en {time.time() - t:.1f} s (lecteur Excel : {getattr(m, 'MOTEUR_EXCEL', '?')})")
        except Exception as e:
            logging.exception('Chargement des données')
            msg = (f"Impossible de lire les fichiers du dossier donnees ({type(e).__name__} : {e}). "
                   "Un fichier est peut-être ouvert dans Excel, incomplet ou en cours de synchronisation : ferme-le puis clique « Recharger ».")
            if ETAT['donnees'] is None or not ETAT['donnees'].clients:
                ETAT['donnees'] = _donnees_en_erreur(msg)
            else:
                ETAT['donnees'].avertissements = [a for a in ETAT['donnees'].avertissements if not a.startswith('Dernière mise à jour')]
                ETAT['donnees'].avertissements.append('Dernière mise à jour impossible, données précédentes conservées. ' + msg)
        finally:
            ETAT['vu'] = time.time()
            ETAT['pret'] = True
            ETAT['recharge_en_cours'] = False


def charger_en_fond():
    if not ETAT['recharge_en_cours']:
        ETAT['recharge_en_cours'] = True
        threading.Thread(target=charger, daemon=True).start()


def D():
    if ETAT['donnees'] is None:
        charger()
    elif time.time() - ETAT['vu'] > 10 and not ETAT['recharge_en_cours']:   # un extract a changé ?
        ETAT['vu'] = time.time()
        try:
            sig = m.signature_fichiers(m.fichiers_donnees(ETAT['cfg']), ETAT['cfg'])
            if sig != ETAT['sig']:
                charger_en_fond()          # on continue à servir les données actuelles pendant la mise à jour
        except Exception:
            logging.exception('Vérification des fichiers')
    return ETAT['donnees']


PAGE_ATTENTE = """<!doctype html><html lang="fr"><head><meta charset="utf-8"><meta http-equiv="refresh" content="1">
<title>KapFay</title><link rel="icon" type="image/png" href="/assets/favicon.png"></head>
<body style="margin:0;height:100vh;display:flex;align-items:center;justify-content:center;background:#102e38;font-family:Segoe UI,Arial,sans-serif;color:#e2eaed">
<div style="text-align:center"><img src="/assets/kapfay.png" style="width:120px;height:120px;border-radius:22px"><p style="margin-top:22px;letter-spacing:.3em;font-size:13px;opacity:.85">CHARGEMENT DES DONNÉES…</p></div></body></html>"""


PAGE_ERREUR = """<!doctype html><html lang="fr"><head><meta charset="utf-8"><title>KapFay</title>
<link rel="icon" type="image/png" href="/assets/favicon.png"></head>
<body style="margin:0;font-family:Segoe UI,Arial,sans-serif;background:#f4f6f9;color:#1d2733">
<div style="max-width:640px;margin:80px auto;background:#fff;border:1px solid #dde3ea;border-radius:10px;padding:28px">
<h2 style="margin-top:0">Oups, cette action n'a pas abouti</h2>
<p>KapFay continue de fonctionner. Le détail a été noté dans <code>kapfay.log</code>.</p>
<p style="color:#b3261e">{msg}</p>
<p><a href="javascript:history.back()">← Revenir</a> &nbsp;·&nbsp; <a href="/">Accueil</a></p></div>
<script>setInterval(()=>fetch('/ping',{{cache:'no-store'}}).catch(()=>{{}}),5000)</script></body></html>"""


@app.errorhandler(Exception)
def erreur_generale(e):
    from werkzeug.exceptions import HTTPException
    if isinstance(e, HTTPException):
        return e
    logging.exception('Erreur sur %s', request.path)
    msg = f"{type(e).__name__} : {e}"
    if isinstance(e, PermissionError):
        msg = "Un fichier est ouvert dans Excel ou Word (ou en cours de synchronisation OneDrive). Ferme-le et réessaie. — " + msg
    return PAGE_ERREUR.format(msg=str(msg).replace('<', '&lt;')), 500


def version_code():
    ici = os.path.dirname(os.path.abspath(__file__))
    return '-'.join(str(int(os.path.getmtime(os.path.join(ici, f)))) for f in ('relance_app.py', 'moteur.py', 'docx_outils.py', 'kapfay_rapports.py', 'rec_moteur.py', 'rec_maj.py', 'rec_rapport.py', 'rec_flux.py', 'rec_kpi.py', 'rec_relances.py', 'rec_synthese.py', 'rec_styles.py', 'kapfay_presentation.py', 'kapfay_pv.py', 'kapfay_echanges.py', 'kapfay_fiche.py', 'kapfay_dossiers.py', 'dossiers_calcul.py', 'dossiers_documents.py', 'kapfay_cloture.py', 'kapfay_envoi_factures.py', 'kapfay_import.py', 'assets/pv/pv_rapport.html', 'kapfay_indicateurs.py', 'kapfay_credits.py', 'rec_objectif.py', 'kapfay_repartition.py', 'kapfay_encaissements.py', 'kapfay_bilan.py', 'kapfay_tableau.py', 'kapfay_themes.py', 'kapfay_chemins.py', 'kapfay_utilisateurs.py', 'kapfay_kapbot.py')
                    if os.path.exists(os.path.join(ici, f)))


VERSION = version_code()


@app.route('/version')
def version():
    return VERSION


@app.route('/quitter', methods=['POST'])
def quitter():
    """Arrêt demandé par le lanceur (mise à jour de KapFay)."""
    logging.info('Arrêt demandé (nouvelle version de KapFay)')
    threading.Timer(0.5, lambda: os._exit(0)).start()
    return 'ok'


@app.route('/premier_plan', methods=['POST'])
def premier_plan():
    """Un 2e clic sur le raccourci : on ramène la fenêtre KapFay native au premier plan."""
    f = ETAT.get('premier_plan')
    if not f:
        return 'non'
    try:
        f()
        return 'ok'
    except Exception:
        logging.exception('Premier plan')
        return 'non'


@app.route('/ping')
def ping():
    ETAT['dernier_ping'] = time.time()
    return 'kapfay'


@app.after_request
def _chrono_premiere_page(r):
    if not _CHRONO['premiere_page'] and ETAT['pret'] and request.path == '/' and r.status_code == 200:
        _CHRONO['premiere_page'] = True
        chrono('première page affichée')
    return r


@app.before_request
def attendre_donnees():
    ETAT['dernier_ping'] = time.time()          # toute activité de la fenêtre compte comme un signe de vie
    if not ETAT['pret'] and not request.path.startswith('/assets'):
        return PAGE_ATTENTE


@app.template_test('lettre_mission')
def t_lettre_mission(x):
    return str(x).upper().startswith('CNT')


@app.template_filter('fcfa')
def f_fcfa(x):
    return m.fcfa(x)


@app.template_filter('d')
def f_date(x):
    try:
        return m.date_fr(x) if x is not None else ''
    except Exception:
        return ''


# =========================================================================== gabarits
BASE = r"""<!doctype html><html lang="fr"><head><meta charset="utf-8">
<title>KapFay — {{ titre }}</title>
<link rel="icon" type="image/png" href="/assets/favicon.png">
<style>
:root{--bleu:#135565;--bleu2:#1b6f84;--fond:#f4f6f9;--bord:#dde3ea;--gris:#6b7685;--ombre:0 1px 2px rgba(16,46,56,.05),0 2px 8px rgba(16,46,56,.04);
--n1:#2e7d32;--n2:#f9a825;--n3:#ef6c00;--n4:#c62828;--n5:#6a1b9a;}
*{box-sizing:border-box}body{margin:0;font:14px/1.45 "Segoe UI",Arial,sans-serif;background:var(--fond);color:#1d2733}
nav{position:fixed;top:0;left:0;bottom:0;width:224px;background:#0f3f4b;color:#fff;display:flex;flex-direction:column}
nav .marque{display:flex;align-items:center;gap:10px;padding:16px 16px 12px}nav .marque img{width:36px;height:36px;border-radius:8px}
nav .marque b{display:block;font-size:16px;letter-spacing:.3px}nav .marque small{display:block;font-size:11px;opacity:.65}
nav .recherche{display:flex;align-items:center;gap:6px;margin:0 12px 10px;background:rgba(255,255,255,.1);border-radius:7px;padding:0 9px;color:#b9cdd4}
nav .recherche input{flex:1;min-width:0;background:transparent;border:0;color:#fff;padding:7px 0;font-size:13px;outline:none}
nav .recherche input::placeholder{color:#9fb7bf}
nav .defil{flex:1;overflow-y:auto;padding:2px 0 16px;scrollbar-width:thin;scrollbar-color:rgba(255,255,255,.2) transparent}
nav a{display:flex;align-items:center;gap:10px;color:#cfdde2;text-decoration:none;padding:7px 14px 7px 16px;margin:1px 8px;border-radius:6px;font-size:13.5px;transition:background .15s,color .15s}
nav a:hover{background:rgba(255,255,255,.07);color:#fff}
nav a.on{background:rgba(255,255,255,.14);color:#fff;font-weight:600;box-shadow:inset 3px 0 0 #5fc4b8}
nav .ico{width:17px;height:17px;flex:none;opacity:.85}
nav details.grp{margin-top:8px}
nav summary{list-style:none;display:flex;align-items:center;gap:6px;cursor:pointer;padding:6px 16px 4px 24px;font-size:10.5px;font-weight:700;letter-spacing:1.1px;text-transform:uppercase;color:#86a5ae;user-select:none;position:relative}
nav summary::-webkit-details-marker{display:none}
nav summary::before{content:'';position:absolute;left:12px;top:50%;width:5px;height:5px;border-right:1.6px solid currentColor;border-bottom:1.6px solid currentColor;transform:translateY(-70%) rotate(-45deg);transition:transform .15s}
nav details[open]>summary::before{transform:translateY(-60%) rotate(45deg)}
nav summary:hover{color:#cfe1e6}
nav .pastille{min-width:20px;text-align:center;border-radius:9px;font-size:10.5px;font-weight:600;padding:1px 6px;background:rgba(255,255,255,.14);color:#e6f0f2;margin-left:auto;letter-spacing:0}
nav .pastille.rouge{background:#d64541;color:#fff}
nav .sep{height:1px;background:rgba(255,255,255,.12);margin:8px 16px}
nav .kf-moi{display:flex;align-items:center;gap:9px;padding:10px 14px;border-top:1px solid rgba(255,255,255,.1)}
nav .kf-moi .kf-av{width:30px;height:30px;border-radius:50%;display:flex;align-items:center;justify-content:center;font-size:12px;font-weight:700;color:#fff;flex:none}
nav .kf-moi div{flex:1;min-width:0}nav .kf-moi b{display:block;font-size:12.5px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}nav .kf-moi small{font-size:11px;color:#86a5ae}
nav .kf-moi a{margin:0;padding:4px 7px;font-size:15px}
.kf-bienvenue{display:flex;align-items:center;gap:12px;background:linear-gradient(90deg,#eef7f8,#fff);border:1px solid #cfe1e6;border-radius:10px;padding:10px 14px;margin-bottom:14px;animation:kf-entree .35s ease-out}
.th-nuit .kf-bienvenue{background:#102530;border-color:#1C3A47}.th-editorial .kf-bienvenue{background:#FFFDF8;border-color:#E6DCCB}
main{margin-left:224px;padding:22px 28px 80px;animation:kf-entree .25s ease-out}
@keyframes kf-entree{from{opacity:.0;transform:translateY(4px)}to{opacity:1;transform:none}}
#kf-charge{position:fixed;top:0;left:0;height:3px;width:0;background:linear-gradient(90deg,#5fc4b8,#c9a35a);z-index:50;transition:width 8s cubic-bezier(.1,.7,.2,1),opacity .3s;opacity:0}
#kf-charge.on{width:85%;opacity:1}
.kf-tourne{display:inline-block;width:12px;height:12px;border:2px solid rgba(255,255,255,.45);border-top-color:#fff;border-radius:50%;animation:kf-rot .7s linear infinite;vertical-align:-2px;margin-right:6px}
button.sec .kf-tourne,.btn.sec .kf-tourne{border-color:rgba(19,85,101,.3);border-top-color:var(--bleu)}
@keyframes kf-rot{to{transform:rotate(360deg)}}
:focus-visible{outline:2px solid #5fc4b8;outline-offset:2px}
nav kbd{margin-left:auto;font:11px/1 inherit;color:#86a5ae;border:1px solid rgba(255,255,255,.18);border-radius:4px;padding:2px 5px}
h2{margin:0 0 4px;font-size:22px}.sous{color:var(--gris);margin:0 0 18px}
.cartes{display:flex;gap:12px;flex-wrap:wrap;margin-bottom:18px}
.carte{background:#fff;border:1px solid var(--bord);border-radius:10px;padding:12px 16px;min-width:150px;text-decoration:none;color:inherit;box-shadow:var(--ombre);transition:transform .15s,box-shadow .15s,border-color .15s}
a.carte:hover,button.carte:hover{transform:translateY(-2px);box-shadow:0 6px 18px rgba(16,46,56,.09);border-color:#c5d3dc}
.carte b{display:block;font-size:22px;font-variant-numeric:tabular-nums}.carte span{color:var(--gris);font-size:12px}
.carte.n1{border-top:4px solid var(--n1)}.carte.n2{border-top:4px solid var(--n2)}.carte.n3{border-top:4px solid var(--n3)}
.carte.n4{border-top:4px solid var(--n4)}.carte.n5{border-top:4px solid var(--n5)}
.barre{display:flex;gap:10px;align-items:center;flex-wrap:wrap;background:#fff;border:1px solid var(--bord);border-radius:10px;padding:10px 12px;margin-bottom:10px;box-shadow:var(--ombre)}
.barre label{font-size:12px;color:var(--gris)}
select,input[type=text],input[type=number],input[type=date],textarea{font:inherit;padding:5px 8px;border:1px solid #c7d0da;border-radius:5px;background:#fff}
button,.btn{font:inherit;border:0;border-radius:7px;padding:7px 14px;background:var(--bleu2);color:#fff;cursor:pointer;text-decoration:none;display:inline-block;transition:filter .15s,transform .05s,box-shadow .15s}
button.sec,.btn.sec{background:#e7edf4;color:var(--bleu)}button:hover,.btn:hover{filter:brightness(1.08)}button:active,.btn:active{transform:translateY(1px)}
button[disabled]{opacity:.75;cursor:progress}
select:focus,input:focus,textarea:focus{border-color:#5fc4b8;box-shadow:0 0 0 3px rgba(95,196,184,.18);outline:none}
table{width:100%;border-collapse:collapse;background:#fff;border:1px solid var(--bord);border-radius:10px;overflow:hidden;box-shadow:var(--ombre)}
th{background:#eef2f7;text-align:left;font-size:12px;color:#44505e;padding:7px 8px;position:sticky;top:0;z-index:1;cursor:pointer;white-space:nowrap}
td{padding:6px 8px;border-top:1px solid #edf0f4;vertical-align:top}tr:hover td{background:#f5f9fb}tbody tr{transition:background .1s}
td.num,th.num{text-align:right;white-space:nowrap;font-variant-numeric:tabular-nums}.petit{font-size:12px;color:var(--gris)}
.badge{display:inline-block;border-radius:10px;padding:1px 9px;font-size:12px;font-weight:600;color:#fff;white-space:nowrap}
.b1{background:var(--n1)}.b2{background:var(--n2);color:#3a2a00}.b3{background:var(--n3)}.b4{background:var(--n4)}.b5{background:var(--n5)}
.b0{background:#cfd6de;color:#38424e}
.alerte{color:#b3261e;font-size:12px}.prep{color:#1b6f84;font-size:12px;font-weight:600}.ok{color:var(--n1)}
.pied{position:fixed;left:224px;right:0;bottom:0;background:#fff;border-top:1px solid var(--bord);padding:10px 28px;display:flex;gap:14px;align-items:center;z-index:5}
.pied .compte{font-weight:600}
.msg{background:#e8f5e9;border:1px solid #b7dfba;border-left:4px solid #2e7d32;padding:10px 14px;border-radius:8px;margin-bottom:14px;animation:kf-entree .3s ease-out}
.err{background:#fdecea;border:1px solid #f5c2bd;border-left:4px solid #c62828;padding:10px 14px;border-radius:8px;margin-bottom:14px;animation:kf-entree .3s ease-out}
.grille{display:grid;grid-template-columns:320px 1fr;gap:10px 18px;align-items:center;background:#fff;border:1px solid var(--bord);border-radius:8px;padding:18px;max-width:1000px}
.grille .aide{grid-column:2;color:var(--gris);font-size:12px;margin-top:-6px}
tr.grise td{opacity:.55}
a{color:var(--bleu2)}
</style>{% if kf_theme_css is defined %}{{ kf_theme_css()|safe }}{% endif %}</head><body class="th-{{ kf_theme() if kf_theme is defined else 'clair' }}">
{% macro ico(n) %}<svg class="ico" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">{{ {
'sugg':'<path d="M9 18h6M10 22h4M12 2a7 7 0 0 0-4 12.7V17h8v-2.3A7 7 0 0 0 12 2z"/>',
'mail':'<rect x="3" y="5" width="18" height="14" rx="2"/><path d="m3 7 9 6 9-6"/>',
'lots':'<path d="m12 3 9 5-9 5-9-5 9-5z"/><path d="m3 13 9 5 9-5"/>',
'effi':'<path d="M3 17l6-6 4 4 8-8"/><path d="M15 7h6v6"/>',
'kpi':'<path d="M4 20V10M10 20V4M16 20v-7M22 20H2"/>',
'cloture':'<rect x="3" y="4" width="18" height="17" rx="2"/><path d="M3 9h18M8 2v4M16 2v4M9 15l2 2 4-4"/>',
'envoi':'<path d="M22 2 11 13"/><path d="M22 2l-7 20-4-9-9-4 20-7z"/>',
'pres':'<rect x="2" y="3" width="20" height="13" rx="1"/><path d="M12 16v5M8 21h8M7 12l3-3 2 2 4-4"/>',
'dossiers':'<path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/>',
'pv':'<path d="M3 21h18M5 21V10M19 21V10M9 21V10M15 21V10M2 10l10-7 10 7z"/>',
'donnees':'<path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/>',
'modeles':'<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><path d="M14 2v6h6M8 13h8M8 17h6"/>',
'param':'<circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.7 1.7 0 0 0 .3 1.8l.1.1a2 2 0 1 1-2.8 2.8l-.1-.1a1.7 1.7 0 0 0-1.8-.3 1.7 1.7 0 0 0-1 1.5V21a2 2 0 1 1-4 0v-.1a1.7 1.7 0 0 0-1.1-1.5 1.7 1.7 0 0 0-1.8.3l-.1.1a2 2 0 1 1-2.8-2.8l.1-.1a1.7 1.7 0 0 0 .3-1.8 1.7 1.7 0 0 0-1.5-1H3a2 2 0 1 1 0-4h.1a1.7 1.7 0 0 0 1.5-1.1 1.7 1.7 0 0 0-.3-1.8l-.1-.1a2 2 0 1 1 2.8-2.8l.1.1a1.7 1.7 0 0 0 1.8.3H9a1.7 1.7 0 0 0 1-1.5V3a2 2 0 1 1 4 0v.1a1.7 1.7 0 0 0 1 1.5 1.7 1.7 0 0 0 1.8-.3l.1-.1a2 2 0 1 1 2.8 2.8l-.1.1a1.7 1.7 0 0 0-.3 1.8V9a1.7 1.7 0 0 0 1.5 1H21a2 2 0 1 1 0 4h-.1a1.7 1.7 0 0 0-1.5 1z"/>',
}[n]|safe }}</svg>{% endmacro %}
{% macro lien(url, cle, n, lib, badge=none, rouge=false) %}{% if kf_peut is not defined or kf_peut(url) %}<a href="{{ url }}" class="{{ 'on' if page==cle }}">{{ ico(n) }}<span>{{ lib }}</span>{% if badge %}<span class="pastille{{ ' rouge' if rouge }}">{{ badge }}</span>{% endif %}</a>{% endif %}{% endmacro %}
{% set _pc = page in ['n1','n2','n3','n4','n5','lots','effi'] %}
{% set _cf = page in ['donnees','modeles','param'] %}
<nav>
<div class="marque"><img src="/assets/kapfay.png" alt=""><div><b>KapFay</b><small>Recouvrement · KAP Expertise</small></div></div>
<form action="/chercher" method="get" class="recherche">
 <svg class="ico" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="11" cy="11" r="7"/><path d="m21 21-4.3-4.3"/></svg>
 <input type="text" name="q" id="kf-q" list="liste_clients" placeholder="Chercher un client…"><kbd title="Raccourci clavier">/</kbd>
 <datalist id="liste_clients">{% for c in tous_clients %}<option value="{{ c.code }} — {{ c.nom }}">{% endfor %}</datalist>
</form>
<div class="defil">
{% if tableau_actif is defined %}{{ lien('/tableau', 'tableau', 'kpi', 'Tableau de bord') }}{% endif %}
{{ lien(url_for('suggestions'), 'sugg', 'sugg', 'Suggestions', compte_niveaux.values()|sum or none) }}
{% if dossiers_nb_alertes is defined %}{% set _nbds = dossiers_nb_alertes() %}{{ lien('/dossiers', 'dossiers', 'dossiers', 'Dossiers sensibles', _nbds, true) }}{% endif %}
{% if kf_peut is not defined or kf_peut('/lots') %}<details class="grp" data-g="relances" {{ 'open data-force' if _pc }}><summary>Relances</summary>
{% for n, lib in niveaux.items() %}{{ lien(url_for('courrier', n=n), 'n%d'|format(n), 'mail', 'Courrier %d'|format(n), compte_niveaux.get(n, 0)) }}{% endfor %}
{{ lien(url_for('lots'), 'lots', 'lots', 'Lots générés') }}
{{ lien(url_for('efficacite'), 'effi', 'effi', 'Efficacité des relances') }}
</details>{% endif %}
{% if kf_peut is not defined or kf_peut('/encaissements') %}<details class="grp" data-g="pilotage" open><summary>Pilotage</summary>
{{ lien(url_for('rapports'), 'rapports', 'kpi', 'Rapports & KPI') }}
{% if encaissements_actif is defined %}{{ lien('/encaissements', 'encaissements', 'effi', 'Encaissements') }}{% endif %}
{{ lien(url_for('presentation'), 'presentation', 'pres', 'Présentation direction') }}
{% if bilan_actif is defined %}{{ lien('/bilan', 'bilan', 'modeles', 'Bilan annuel') }}{% endif %}
</details>{% endif %}
{% if kf_peut is not defined or kf_peut('/cloture') %}<details class="grp" data-g="mois" open><summary>Fin de mois</summary>
{% if envoi_factures_actif is defined %}{{ lien('/envoi-factures', 'envoi_factures', 'envoi', 'Envoi des factures') }}{% endif %}
{% if cloture_a_faire is defined %}{{ lien('/cloture', 'cloture', 'cloture', 'Clôture du mois', '!' if cloture_a_faire() else none, true) }}{% endif %}
</details>{% endif %}
{% if kf_peut is not defined or kf_peut('/pv') %}<details class="grp" data-g="juridique" open><summary>Juridique</summary>
{{ lien(url_for('pv'), 'pv', 'pv', 'PV AGO / AGE') }}
</details>{% endif %}
{% if kf_peut is not defined or kf_peut('/donnees') %}<details class="grp" data-g="config" {{ 'open data-force' if _cf or page == 'utilisateurs' }}><summary>Configuration</summary>
{{ lien(url_for('donnees'), 'donnees', 'donnees', 'Données') }}
{{ lien(url_for('modeles'), 'modeles', 'modeles', 'Modèles de courrier') }}
{{ lien(url_for('parametres'), 'param', 'param', 'Paramètres') }}
{{ lien('/utilisateurs', 'utilisateurs', 'param', 'Utilisateurs') if kf_user is defined }}
</details>{% endif %}
</div>
<script>
(function(){try{var k='kapfay_menu';var st=JSON.parse(localStorage.getItem(k)||'{}');
document.querySelectorAll('nav details.grp').forEach(function(d){var g=d.dataset.g;
 if(!d.hasAttribute('data-force')&&g in st){d.open=st[g];}
 d.querySelector('summary').addEventListener('click',function(){st[g]=!d.open;try{localStorage.setItem(k,JSON.stringify(st));}catch(e){}});});}catch(e){}})();
</script>
{% if kf_user is defined and kf_user() %}<div class="kf-moi"><span class="kf-av" style="background:{{ kf_couleur() }}">{{ kf_initiales() }}</span><div><b>{{ kf_user().prenom }} {{ kf_user().nom }}</b><small>{{ kf_role_lib() }}</small></div><a href="/deconnexion" title="Changer d'utilisateur" aria-label="Changer d'utilisateur">⇄</a></div>{% endif %}
{% if kf_selecteur_theme is defined %}{{ kf_selecteur_theme()|safe }}{% endif %}
</nav>
<div id="kf-charge"></div>
<main>
{% if kf_bienvenue is defined %}{% set _bv = kf_bienvenue() %}{% if _bv %}<div class="kf-bienvenue" role="status"><span style="width:34px;height:34px;border-radius:50%;display:flex;align-items:center;justify-content:center;color:#fff;font-weight:700;flex:none;background:{{ kf_couleur() }}">{{ kf_initiales() }}</span><div>{{ _bv }}</div></div>{% endif %}{% endif %}
{% if dn.erreurs %}<div class="err">{% for e in dn.erreurs %}{{ e }}<br>{% endfor %}<a href="{{ url_for('donnees') }}">Aller à la page Données</a></div>{% endif %}
{% block contenu %}{% endblock %}
</main>
<script>
function majCompte(){const f=document.getElementById('sel');if(!f)return;let n=0,t=0;
 f.querySelectorAll('input.cb:checked').forEach(c=>{n++;t+=parseFloat(c.dataset.m||0)});
 const e=document.getElementById('compte');if(e)e.textContent=n+' client(s) coché(s) — '+t.toLocaleString('fr-FR')+' FCFA';}
function toutCocher(v){document.querySelectorAll('tbody tr').forEach(tr=>{if(tr.style.display!=='none'){const c=tr.querySelector('input.cb');if(c&&!c.disabled)c.checked=v;}});majCompte();}
function cocherSuggeres(){document.querySelectorAll('tbody tr').forEach(tr=>{const c=tr.querySelector('input.cb');if(c&&!c.disabled)c.checked=(tr.dataset.sugg==='1'&&tr.style.display!=='none');});majCompte();}
function exporter(){const p=new URLSearchParams(location.search);const m=location.pathname.match(/courrier\/(\d)/);
 p.set('page',m?'niveau':'sugg');if(m)p.set('n',m[1]);const q=document.getElementById('recherche');if(q&&q.value)p.set('q',q.value);
 const url='/export?'+p.toString();
 fetch(url).then(r=>{if(r.status===204){toast('Export ouvert dans Excel ✔');}else{location.href=url;}}).catch(()=>location.href=url);}
(function(){
 var bar=document.getElementById('kf-charge');
 function attente(){if(bar){bar.classList.add('on');}}
 // navigation : fine barre de progression en haut de l'écran
 document.addEventListener('click',function(e){var a=e.target.closest&&e.target.closest('a[href]');if(!a)return;var h=a.getAttribute('href')||'';
  if(a.target||a.hasAttribute('download')||h.charAt(0)==='#'||h.indexOf('javascript')===0||e.ctrlKey||e.metaKey||/telecharger|export|ouvrir|excel/.test(h))return;attente();});
 // formulaires : le bouton montre qu'il travaille et ne peut pas être cliqué deux fois
 document.addEventListener('submit',function(e){var f=e.target;if(e.defaultPrevented||(f.method||'').toLowerCase()!=='post'||f.classList.contains('apparence'))return;
  var b=e.submitter||f.querySelector('button[type=submit],button:not([type])');attente();
  if(b&&!b.disabled){var t=b.dataset.attente;setTimeout(function(){b.dataset.html=b.innerHTML;b.disabled=true;
   b.innerHTML='<span class="kf-tourne"></span>'+(t||'En cours…');},0);
   setTimeout(function(){if(b.disabled){b.disabled=false;b.innerHTML=b.dataset.html;if(bar)bar.classList.remove('on');}},120000);}},true);
 // téléchargement (la page ne change pas) : les boutons reviennent quand la fenêtre reprend la main
 var t0=0;document.addEventListener('submit',function(){t0=Date.now();},true);
 window.addEventListener('focus',function(){if(t0&&Date.now()-t0>4000){document.querySelectorAll('button[disabled][data-html]').forEach(function(b){b.disabled=false;b.innerHTML=b.dataset.html;});if(bar)bar.classList.remove('on');}});
 window.addEventListener('pageshow',function(){if(bar)bar.classList.remove('on');document.querySelectorAll('button[disabled][data-html]').forEach(function(b){b.disabled=false;b.innerHTML=b.dataset.html;});});
 // raccourci « / » : recherche d'un client
 document.addEventListener('keydown',function(e){if(e.key==='/'&&!/input|textarea|select/i.test((document.activeElement||{}).tagName||'')){var q=document.getElementById('kf-q');if(q){e.preventDefault();q.focus();}}});
 // chiffres des cartes : courte animation à l'affichage
 var re=/^(\d{1,3}(?:[ \u202f\u00a0]\d{3})+|\d+)(,\d+)?(\s*(?:%|M|FCFA))?$/;
 document.querySelectorAll('.carte b, .tb-k b[data-compte]').forEach(function(el){var t=(el.textContent||'').trim(),m=t.match(re);if(!m||el.children.length)return;
  var dec=m[2]?m[2].length-1:0,fin=parseFloat(m[1].replace(/[ \u202f\u00a0]/g,'')+(m[2]?'.'+m[2].slice(1):'')),suf=m[3]||'';if(!(fin>0))return;
  var d0=performance.now(),dur=550;function fmt(v){var s=v.toFixed(dec).split('.');s[0]=s[0].replace(/\B(?=(\d{3})+(?!\d))/g,' ');return s.join(',')+suf;}
  function pas(n){var k=Math.min((n-d0)/dur,1);k=1-Math.pow(1-k,3);el.textContent=fmt(fin*k);if(k<1)requestAnimationFrame(pas);else el.textContent=t;}
  requestAnimationFrame(pas);});
})();
function toast(t){const d=document.createElement('div');d.textContent=t;d.style.cssText='position:fixed;top:18px;right:24px;background:#102e38;color:#fff;padding:10px 16px;border-radius:8px;z-index:9;font-size:14px';document.body.appendChild(d);setTimeout(()=>d.remove(),3000);}
function filtrer(q){q=q.toLowerCase();document.querySelectorAll('tbody tr').forEach(tr=>{tr.style.display=tr.textContent.toLowerCase().includes(q)?'':'none';});}
function trier(th){const t=th.closest('table'),i=[...th.parentNode.children].indexOf(th),b=t.tBodies[0],asc=th.dataset.asc!=='1';th.dataset.asc=asc?'1':'0';
 [...b.rows].sort((a,c)=>{let x=a.cells[i].dataset.v??a.cells[i].textContent.trim(),y=c.cells[i].dataset.v??c.cells[i].textContent.trim();
 const nx=parseFloat(x),ny=parseFloat(y);if(!isNaN(nx)&&!isNaN(ny)){x=nx;y=ny;}return (x>y?1:x<y?-1:0)*(asc?1:-1);}).forEach(r=>b.appendChild(r));}
document.addEventListener('change',e=>{if(e.target.classList.contains('cb'))majCompte();});
let _ko=0;setInterval(()=>{fetch('/ping',{cache:'no-store'}).then(()=>{_ko=0;const b=document.getElementById('horsligne');if(b)b.remove();})
 .catch(()=>{if(++_ko>=2&&!document.getElementById('horsligne')){const b=document.createElement('div');b.id='horsligne';
 b.textContent='KapFay ne répond plus. Ferme cette fenêtre et relance KapFay depuis ton raccourci.';
 b.style.cssText='position:fixed;top:0;left:0;right:0;background:#b3261e;color:#fff;padding:10px;text-align:center;z-index:99;font-size:14px';document.body.appendChild(b);}});},5000);
document.querySelectorAll('form').forEach(f=>{const a=f.getAttribute('action')||'';if(!/generer|preparer_tout|ajouter_suivi/.test(a))return;
 f.addEventListener('submit',e=>{if(e.defaultPrevented)return;const o=document.createElement('div');
 o.innerHTML='<div style="background:#fff;padding:26px 34px;border-radius:12px;text-align:center;font-size:15px"><b>Préparation en cours…</b><br><span style="color:#6b7685;font-size:13px">Garde la fenêtre ouverte, cela peut prendre jusqu\'à une minute pour beaucoup de courriers.</span></div>';
 o.style.cssText='position:fixed;inset:0;background:rgba(16,46,56,.55);display:flex;align-items:center;justify-content:center;z-index:98';
 document.body.appendChild(o);f.querySelectorAll('button').forEach(b=>b.disabled=true);});});
document.querySelectorAll('th[data-tri]').forEach(th=>th.addEventListener('click',()=>trier(th)));
majCompte();
</script>{% if kf_decorations is defined %}{{ kf_decorations()|safe }}{% endif %}{% if kf_user is defined and kf_user() and kf_widget is defined %}{{ kf_widget()|safe }}{% endif %}</body></html>"""

FILTRES = r"""
<form class="barre" method="get">
{% if kf_user is defined and kf_user() and kf_user().role == 'recouvreuse' %} <label>Portefeuille</label> <b>{{ resp }}</b><input type="hidden" name="resp" value="{{ resp }}">
{% else %} <label>Responsable</label>
 <select name="resp" onchange="this.form.submit()">
  <option value="">Tous</option>
  {% for r in responsables %}<option {{ 'selected' if r==resp }}>{{ r }}</option>{% endfor %}
  <option value="(aucun)" {{ 'selected' if resp=='(aucun)' }}>(sans responsable)</option>
 </select>{% endif %}
 {% block filtres_extra %}{% endblock %}
 <label>Rechercher</label><input type="text" id="recherche" placeholder="client, code…" oninput="filtrer(this.value)">
 <a class="btn sec" style="margin-left:auto" href="#" onclick="exporter();return false" title="Exporte la liste affichée, avec tes filtres">⬇ Exporter en Excel</a>
</form>"""

PIED = r"""
<div class="pied">
 <label class="petit">Date des courriers</label><input type="date" name="date_courrier" value="{{ aujourd_hui }}">
 <label class="petit"><input type="checkbox" name="pdf" value="1" {{ 'checked' if cfg.generer_pdf }}> PDF aussi</label>
 <span class="compte" id="compte"></span>
 <button type="submit" style="margin-left:auto">Générer les courriers cochés</button>
</div>"""

PAGE_SUGG = r"""{% extends 'base' %}{% block contenu %}
{% include 'dossiers_bandeau' ignore missing %}
{% include 'import_bandeau' ignore missing %}
{% include 'cloture_bandeau' ignore missing %}
{% include 'envoi_factures_bandeau' ignore missing %}
<div style="display:flex;align-items:flex-start;gap:20px;flex-wrap:wrap">
<div style="flex:1;min-width:320px"><h2>Suggestions de relance</h2>
<p class="sous">Le courrier que chaque client devrait recevoir maintenant, d'après ses impayés et les courriers déjà envoyés.</p></div>
{% if nb_a_envoyer %}<form method="post" action="{{ url_for('preparer_tout') }}" onsubmit="return confirm('Préparer {{ nb_a_envoyer }} courrier(s) pour {{ resp or 'tous les responsables' }} ({{ total_a_envoyer|fcfa }} FCFA) ?')">
 <input type="hidden" name="resp" value="{{ resp }}">
 <button type="submit" style="font-size:15px;padding:12px 22px;background:#c9a35a;color:#102e38;font-weight:600">✉️ Préparer les {{ nb_a_envoyer }} courriers suggérés{{ ' de ' ~ resp if resp }}</button>
 <div class="petit" style="margin-top:4px;text-align:right">Word{{ ' + PDF' if cfg.generer_pdf }} · dossier ouvert automatiquement</div>
</form>{% endif %}
</div>
<div class="cartes">
{% for n, lib in niveaux.items() %}
 <a class="carte n{{n}}" href="{{ url_for('courrier', n=n, resp=resp) }}"><b>{{ stats[n].nb }}</b>{{ lib }}<br><span>{{ stats[n].montant|fcfa }} FCFA</span></a>
{% endfor %}
 <div class="carte"><b>{{ nb_attente }}</b>En attente du délai<br><span>{{ nb_autres }} autres sans courrier</span></div>
</div>
{% extends_filtres %}
<form id="sel" method="post" action="{{ url_for('generer') }}">
<div class="barre"><button type="button" class="sec" onclick="toutCocher(true)">Tout cocher</button>
<button type="button" class="sec" onclick="toutCocher(false)">Tout décocher</button>
<span class="petit">Chaque client coché reçoit le courrier suggéré, avec le modèle adapté (à contrat / sans contrat).</span></div>
<table><thead><tr><th></th><th data-tri>Code</th><th data-tri>Client</th><th data-tri>Resp.</th><th data-tri class="num">Solde dû</th>
<th data-tri class="num">Pièces</th><th data-tri class="num">Plus ancienne</th><th data-tri>Dernier courrier</th><th data-tri>Suggestion</th><th>Pourquoi</th></tr></thead><tbody>
{% for c in clients %}
<tr class="{{ 'grise' if not c.suggestion }}" data-sugg="{{ 1 if c.suggestion else 0 }}">
 <td><input type="checkbox" class="cb" name="sel" value="{{ c.code }}|{{ c.suggestion }}|" data-m="{{ c.solde }}" {{ 'disabled' if not c.suggestion }}></td>
 <td><a href="{{ url_for('client', code=c.code) }}">{{ c.code }}</a></td>
 <td>{{ c.nom }}{% if not c.contrat %} <span class="petit">(sans contrat)</span>{% endif %}
   {% if prep.get(c.code) %}<div class="prep">✉ N{{ prep[c.code].niveau }} préparé le {{ prep[c.code].date }} · pas encore dans le suivi</div>{% endif %}{% for a in c.alertes %}<div class="alerte">⚠ {{ a }}</div>{% endfor %}{% include 'credit_alerte' ignore missing %}</td>
 <td>{{ c.responsable }}</td>
 <td class="num" data-v="{{ c.solde }}">{{ c.solde|fcfa }}</td>
 <td class="num">{{ c.nb_pieces }}</td>
 <td class="num" data-v="{{ c.age_max }}">{{ c.age_max }} j</td>
 <td data-v="{{ c.dernier_niveau }}">{% if c.dernier_niveau %}<span class="badge b{{ c.dernier_niveau }}">N{{ c.dernier_niveau }}</span> <span class="petit">{{ c.dernier_date|d }}</span>
   {% if c.dernier_retour %}<div class="petit">« {{ c.dernier_retour[:60] }} »</div>{% endif %}{% else %}<span class="petit">—</span>{% endif %}</td>
 <td data-v="{{ c.suggestion }}">{% if c.suggestion %}<span class="badge b{{ c.suggestion }}">Courrier {{ c.suggestion }}</span>{% else %}<span class="badge b0">{{ c.statut }}</span>{% endif %}</td>
 <td class="petit">{{ c.raison }}</td>
</tr>
{% else %}<tr><td colspan="10" class="petit">Aucun client.</td></tr>{% endfor %}
</tbody></table>
""" + PIED + r"""
</form>
{% endblock %}"""

PAGE_NIVEAU = r"""{% extends 'base' %}{% block contenu %}
<h2><span class="badge b{{ n }}" style="font-size:16px">Courrier {{ n }}</span> {{ niveaux[n] }}</h2>
<p class="sous">Modèles : {% for k, lib, f, pour in modeles %}{{ lib }}{{ ' · ' if not loop.last }}{% endfor %}</p>
{% extends_filtres_niveau %}
<form id="sel" method="post" action="{{ url_for('generer') }}">
<input type="hidden" name="niveau" value="{{ n }}">
<div class="barre">
 <button type="button" class="sec" onclick="toutCocher(true)">Tout cocher</button>
 <button type="button" class="sec" onclick="cocherSuggeres()">Cocher les suggérés N{{ n }}</button>
 <button type="button" class="sec" onclick="toutCocher(false)">Tout décocher</button>
 <label>Modèle pour tous les cochés</label>
 <select onchange="if(this.value)document.querySelectorAll('tbody tr').forEach(tr=>{const c=tr.querySelector('input.cb');if(c&&c.checked){const s=tr.querySelector('select');if(s)s.value=this.value;}});this.value=''">
  <option value="">— garder le modèle de chaque client —</option>
  {% for k, lib, f, pour in modeles %}<option value="{{ k }}">{{ lib }}</option>{% endfor %}
 </select>
</div>
<table><thead><tr><th></th><th data-tri>Code</th><th data-tri>Client</th><th data-tri>Resp.</th><th data-tri class="num">Solde dû</th>
<th data-tri class="num">Pièces</th><th data-tri class="num">Plus ancienne</th><th data-tri>Dernier courrier</th><th data-tri>Suggestion</th><th>Modèle</th></tr></thead><tbody>
{% for c in clients %}
<tr data-sugg="{{ 1 if c.suggestion == n else 0 }}" class="{{ '' if c.suggestion == n else 'grise' }}">
 <td><input type="checkbox" class="cb" name="codes" value="{{ c.code }}" data-m="{{ c.solde }}" {{ 'checked' if c.suggestion == n and voir != 'tous' }}></td>
 <td><a href="{{ url_for('client', code=c.code) }}">{{ c.code }}</a></td>
 <td>{{ c.nom }}{% if prep.get(c.code) %}<div class="prep">✉ N{{ prep[c.code].niveau }} préparé le {{ prep[c.code].date }} · pas encore dans le suivi</div>{% endif %}{% for a in c.alertes %}<div class="alerte">⚠ {{ a }}</div>{% endfor %}{% include 'credit_alerte' ignore missing %}
   {% if n >= 4 and not c.historique[c.historique.niveau == n-1]|length %}<div class="alerte">⚠ aucun courrier N{{ n-1 }} dans le suivi : référence précédente laissée vide</div>{% endif %}</td>
 <td>{{ c.responsable }}</td>
 <td class="num" data-v="{{ c.solde }}">{{ c.solde|fcfa }}</td>
 <td class="num">{{ c.nb_pieces }}</td>
 <td class="num" data-v="{{ c.age_max }}">{{ c.age_max }} j</td>
 <td data-v="{{ c.dernier_niveau }}">{% if c.dernier_niveau %}<span class="badge b{{ c.dernier_niveau }}">N{{ c.dernier_niveau }}</span> <span class="petit">{{ c.dernier_date|d }}</span>{% else %}<span class="petit">—</span>{% endif %}</td>
 <td data-v="{{ c.suggestion }}">{% if c.suggestion %}<span class="badge b{{ c.suggestion }}">N{{ c.suggestion }}</span>{% else %}<span class="petit">{{ c.statut }}</span>{% endif %}
   <div class="petit">{{ c.raison }}</div></td>
 <td><select name="modele_{{ c.code }}">{% for k, lib, f, pour in modeles %}<option value="{{ k }}" {{ 'selected' if k == defauts[c.code] }}>{{ lib }}</option>{% endfor %}</select></td>
</tr>
{% else %}<tr><td colspan="10" class="petit">Aucun client suggéré pour ce courrier. Choisis « Tous les clients avec impayés » pour en ajouter à la main.</td></tr>{% endfor %}
</tbody></table>
""" + PIED + r"""
</form>
{% endblock %}"""

PAGE_CLIENT = r"""{% extends 'base' %}{% block contenu %}
<p><a href="javascript:history.back()">← Retour</a></p>
<h2>{{ c.nom }} <span class="petit">{{ c.code }}</span></h2>
<p class="sous">{{ c.adresse or 'Adresse non renseignée' }} · {{ c.email or 'email non renseigné' }}{% if c.telephone %} · {{ c.telephone }}{% endif %} ·
{% set lm = contrats|select('lettre_mission')|list %}{% if c.contrat %}<span title="{{ contrats|join(', ') }}">À contrat{% if lm %} ({{ lm|join(', ') }}){% endif %}</span>{% else %}Sans contrat{% endif %}</p>
{% include 'fiche_synthese' ignore missing %}
{% include 'dossier_bloc' ignore missing %}
<p><a href="#echanges">📝 Échanges avec le client / promesses de paiement ↓</a></p>
{% if prep.get(c.code) %}<div class="prep">✉ N{{ prep[c.code].niveau }} préparé le {{ prep[c.code].date }} · pas encore dans le suivi</div>{% endif %}{% for a in c.alertes %}<div class="alerte">⚠ {{ a }}</div>{% endfor %}{% include 'credit_alerte' ignore missing %}
<form method="post" action="{{ url_for('generer') }}" class="barre" style="margin-top:12px">
 <b>Générer un courrier :</b>
 <select name="sel">{% for n, lib in niveaux.items() %}{% for k, l, f, pour in modeles[n] %}
  <option value="{{ c.code }}|{{ n }}|{{ k }}" {{ 'selected' if n == (c.suggestion or c.dernier_niveau or 1) and k == defauts[n] }}>N{{ n }} — {{ l }}</option>{% endfor %}{% endfor %}</select>
 <input type="date" name="date_courrier" value="{{ aujourd_hui }}">
 <label class="petit"><input type="checkbox" name="pdf" value="1" {{ 'checked' if cfg.generer_pdf }}> PDF aussi</label><button type="submit">Générer</button>
</form>
<div id="echanges">{% include 'echanges' ignore missing %}</div>
<h3>Archives des courriers générés <span class="petit">(pour retrouver un document ; seules les relances inscrites dans le fichier de suivi comptent)</span></h3>
<table><thead><tr><th>Date du courrier</th><th>Courrier</th><th>Modèle</th><th>Réf.</th><th class="num">Montant</th><th>Fichier</th><th></th></tr></thead><tbody>
{% for g in generes %}<tr><td>{{ g.date_courrier }}</td><td><span class="badge b{{ g.niveau }}">N{{ g.niveau }}</span></td><td class="petit">{{ g.modele }}</td><td>{{ g.ref }}</td>
<td class="num">{{ g.montant|fcfa }}</td>
<td>{% if g.existe %}<a href="{{ url_for('telecharger', lot=g.lot, chemin=g.fichier) }}">Word</a>{% if g.pdf %} · <a href="{{ url_for('telecharger', lot=g.lot, chemin=g.pdf) }}">PDF</a>{% endif %}{% else %}<span class="petit">fichier supprimé</span>{% endif %}</td>
<td><form method="post" action="{{ url_for('generer') }}" style="margin:0"><input type="hidden" name="sel" value="{{ c.code }}|{{ g.niveau }}|{{ g.cle_modele }}">
<button class="sec" type="submit" title="Régénère ce courrier avec les montants à jour, daté d'aujourd'hui">↻ Refaire</button></form></td></tr>
{% else %}<tr><td colspan="7" class="petit">Aucun courrier généré par KapFay pour ce client.</td></tr>{% endfor %}
</tbody></table>
<h3>Pièces impayées</h3>
<table><thead><tr><th>Type</th><th>N°</th><th>Date</th><th>Entité</th><th>Nature</th><th class="num">TTC</th><th class="num">Réglé</th><th class="num">Solde</th><th class="num">Âge</th></tr></thead><tbody>
{% for p in pieces %}<tr><td>{{ p.type }}</td><td>{{ p.numero }}</td><td>{{ p.date|d }}</td><td class="petit">{{ p.entite }}</td><td class="petit">{{ p.nature[:90] }}</td>
<td class="num">{{ p.ttc|fcfa }}</td><td class="num">{{ p.regle|fcfa }}</td><td class="num">{{ p.solde|fcfa }}</td><td class="num">{{ p.age }} j</td></tr>{% endfor %}
</tbody></table>
<h3>Courriers inscrits dans le fichier de suivi</h3>
<table><thead><tr><th>Niveau</th><th>Préparé</th><th>Envoyé</th><th>Réf.</th><th>Par</th><th>Retour</th></tr></thead><tbody>
{% for h in hist %}<tr><td><span class="badge b{{ h.niveau|int }}">N{{ h.niveau|int }}</span></td><td>{{ h.date_prep|d }}</td><td>{{ h.date_envoi|d if h.envoi_confirme else '' }}</td>
<td>{{ h.ref }}</td><td>{{ h.personne }}</td><td class="petit">{{ h.retour }} {{ h.commentaire }}</td></tr>
{% else %}<tr><td colspan="6" class="petit">Aucun courrier dans le suivi.</td></tr>{% endfor %}
</tbody></table>

{% endblock %}"""

PAGE_RESULTAT = r"""{% extends 'base' %}{% block contenu %}
<h2>Courriers générés</h2>
<p class="sous">{{ resultats|length }} courrier(s) — dossier : <code>{{ chemin }}</code></p>
{% if msg %}<div class="msg">{{ msg }}</div>{% endif %}
{% if erreurs %}<div class="err"><b>{{ erreurs|length }} courrier(s) non générés :</b>{% for e in erreurs %}<br>{{ e.code }} {{ ('N' ~ e.niveau) if e.niveau }} — {{ e.erreur }}{% endfor %}</div>{% endif %}
<div class="barre">
 {% if zip %}<a class="btn" href="{{ url_for('telecharger', lot=lot, chemin=zip) }}">⬇ Télécharger tout (zip)</a>{% endif %}
 <a class="btn sec" href="{{ url_for('telecharger', lot=lot, chemin='Recapitulatif_envois.xlsx') }}">⬇ Récapitulatif des envois (Excel)</a>
 <a class="btn sec" href="{{ url_for('ouvrir', lot=lot) }}">📂 Ouvrir le dossier</a>
 <span class="petit">Un courrier ne compte comme relance qu'une fois inscrit dans le fichier de suivi.</span>
</div>
<table><thead><tr><th>Courrier</th><th>Code</th><th>Client</th><th>Modèle</th><th>Réf.</th><th class="num">Montant</th><th>Email</th><th>Fichier</th></tr></thead><tbody>
{% for r in resultats %}<tr><td><span class="badge b{{ r.niveau }}">N{{ r.niveau }}</span></td><td>{{ r.code }}</td><td>{{ r.nom }}
{% if r.precedent_manquant %}<div class="alerte">⚠ courrier précédent absent du suivi : réf./date à compléter</div>{% endif %}</td>
<td class="petit">{{ r.modele }}</td><td>{{ r.ref }}</td><td class="num">{{ r.montant|fcfa }}</td><td class="petit">{{ r.email }}</td>
<td><a href="{{ url_for('telecharger', lot=lot, chemin=r.fichier) }}">Word</a>{% if r.pdf %} · <a href="{{ url_for('telecharger', lot=lot, chemin=r.pdf) }}">PDF</a>{% endif %}</td></tr>{% endfor %}
</tbody></table>
{% endblock %}"""

PAGE_LOTS = r"""{% extends 'base' %}{% block contenu %}
<h2>Lots générés</h2><p class="sous">Tous les courriers déjà générés (dossier <code>sorties</code>). Tape un client pour retrouver ses courriers.</p>
<div class="barre"><label>Rechercher</label><input type="text" placeholder="client, code…" oninput="filtrer(this.value)" autofocus></div>
<table><thead><tr><th>Lot</th><th class="num">Courriers</th><th>Clients</th><th>Suivi</th><th></th></tr></thead><tbody>
{% for l in lots %}<tr><td>{{ l.nom }}</td><td class="num">{{ l.nb }}</td><td class="petit">{{ l.clients }}</td><td>{{ '✔' if l.ajoute else '' }}</td><td><a href="{{ url_for('resultat', lot=l.nom) }}">Ouvrir</a></td></tr>
{% else %}<tr><td colspan="5" class="petit">Aucun lot pour l'instant.</td></tr>{% endfor %}</tbody></table>
{% endblock %}"""

PAGE_DONNEES = r"""{% extends 'base' %}{% block contenu %}
<h2>Données</h2>
<p class="sous">KapFay lit <b>uniquement</b> les extracts placés dans le dossier <code>{{ dossier }}</code> (le plus récent de chaque type).
Dépose-les là, ou envoie-les ci-dessous. Il se met à jour tout seul quand un fichier change.</p>
{% if msg %}<div class="msg">{{ msg }}</div>{% endif %}
{% include 'import_bloc' ignore missing %}
{% for a in dn.avertissements %}<div class="err">{{ a }}</div>{% endfor %}
<table style="max-width:1000px"><thead><tr><th>Type</th><th>Fichier utilisé</th><th>Modifié le</th></tr></thead><tbody>
{% for t, lib in types.items() %}<tr><td>{{ lib }}</td><td>{{ fichiers[t]|default('<span class="alerte">manquant</span>'|safe) }}<div class="petit">{{ dossiers.get(t, '') }}</div></td><td class="petit">{{ dates.get(t, '') }}</td></tr>{% endfor %}
</tbody></table>
<p class="petit">Chargé le {{ dn.charge_le.strftime('%d/%m/%Y à %H:%M') }} — {{ dn.pieces|length }} pièces impayées, {{ dn.clients|length }} clients, dernier n° de courrier dans le suivi : {{ dn.dernier_numero }}.</p>
<form class="barre" method="post" enctype="multipart/form-data" action="{{ url_for('televerser') }}" style="max-width:1000px">
 <label>Ajouter des fichiers (le type est reconnu d'après le nom)</label>
 <input type="file" name="fichiers" multiple accept=".xlsx,.xls">
 <button type="submit">Envoyer</button>
</form>
<form method="post" action="{{ url_for('recharger') }}"><button type="submit">🔄 Recharger les données</button></form>
{% include 'repartition_bloc' ignore missing %}
{% endblock %}"""

PAGE_PARAM = r"""{% extends 'base' %}{% block contenu %}
<h2>Paramètres</h2><p class="sous">Règles de tri et options des courriers. Enregistré dans <code>config.json</code>.</p>
{% if msg %}<div class="msg">{{ msg }}</div>{% endif %}
<form method="post"><div class="grille">
 <b>Format des courriers</b><select name="format_courriers">
  <option value="anciens" {{ 'selected' if cfg.get('format_courriers') == 'anciens' }}>Anciens courriers (en usage, 4 niveaux, avec / sans contrat)</option>
  <option value="nouveaux" {{ 'selected' if cfg.get('format_courriers') != 'anciens' }}>Nouveaux courriers N1 à N5 (en attente de validation)</option>
 </select>
 <span class="aide">Les anciens courriers restent utilisables en attendant la validation des nouveaux. Le modèle avec ou sans contrat est choisi automatiquement selon le client, et reste modifiable courrier par courrier.</span>
 <b>Responsable affiché par défaut</b><select name="responsable_par_defaut"><option value="">Tous</option>{% for r in responsables %}<option {{ 'selected' if r == cfg.responsable_par_defaut }}>{{ r }}</option>{% endfor %}</select>
 <b>Montant minimum à relancer (FCFA)</b><input type="number" name="montant_minimum" value="{{ cfg.montant_minimum }}">
 <b>Âge minimum de la plus vieille pièce pour un rappel n°1 (jours)</b><input type="number" name="age_minimum_jours" value="{{ cfg.age_minimum_jours }}">
 {% for k in ['1','2','3','4'] %}<b>Attente après un courrier {{ k }} avant le {{ k|int + 1 }} (jours)</b><input type="number" name="attente_{{ k }}" value="{{ cfg.attente_apres_niveau[k] }}">{% endfor %}
 <b>Repartir au rappel n°1 si le dernier courrier date de plus de (jours)</b><input type="number" name="relance_reprise_jours" value="{{ cfg.relance_reprise_jours }}">
 <b>Courrier 3 : « Si, après le … » = date du courrier + (jours)</b><input type="number" name="delai_paiement_n3_jours" value="{{ cfg.delai_paiement_n3_jours }}">
 <b>Courrier 4 : durée de la suspension citée (jours après le courrier 3)</b><input type="number" name="delai_n3_pour_n4_jours" value="{{ cfg.delai_n3_pour_n4_jours }}">
 <b>Courrier 5 : délai de la mise en demeure cité (jours après le courrier 4)</b><input type="number" name="delai_n4_pour_n5_jours" value="{{ cfg.get('delai_n4_pour_n5_jours', 15) }}">
 <b>Courrier 3 : déclarations à citer</b><input type="text" name="declarations_niveau3" value="{{ cfg.declarations_niveau3 }}" placeholder="ex. TVA et IS — date limite : 15/12/2026">
 <span class="aide">Vide : la parenthèse « (y compris les déclarations de …) » est retirée du courrier.</span>
 <b>Inclure les notes d'honoraires non payées</b><input type="checkbox" name="inclure_notes_honoraires" value="1" {{ 'checked' if cfg.inclure_notes_honoraires }}>
 <b>Inclure les NH partiellement payées</b><input type="checkbox" name="inclure_nh_partiellement_payees" value="1" {{ 'checked' if cfg.inclure_nh_partiellement_payees }}>
 <span class="aide">L'extract NH ne donne pas le montant déjà réglé : la NH serait comptée en entier.</span>
 <b>Numérotation automatique des courriers</b><input type="checkbox" name="numerotation_auto" value="1" {{ 'checked' if cfg.numerotation_auto }}>
 <span class="aide">Décoché : référence laissée « KE-___/{{ annee }} ». Coché : suite du dernier n° du suivi (actuellement {{ dn.dernier_numero }}).</span>
 <b>Fichier de suivi des courriers (chemin complet)</b><input type="text" name="fichier_suivi" value="{{ cfg.fichier_suivi or '' }}" placeholder="ex. C:\\Users\\...\\Suivi_Letter_Relance.xlsx" style="width:100%">
 <span class="aide">Ton vrai fichier de suivi : il fait foi pour les relances, KapFay le lit sans jamais y écrire. Astuce : dans l'Explorateur, Maj + clic droit sur le fichier, « Copier en tant que chemin d'accès », puis colle ici. Actuellement utilisé : {{ dn.fichiers.get('suivi', 'aucun') }}</span>
 <b>Ouvrir le dossier des courriers après génération</b><input type="checkbox" name="ouvrir_dossier_auto" value="1" {{ 'checked' if cfg.get('ouvrir_dossier_auto', True) }}>
 <b>Générer aussi les PDF par défaut</b><input type="checkbox" name="generer_pdf" value="1" {{ 'checked' if cfg.generer_pdf }}>
 <span class="aide">{{ 'LibreOffice trouvé ✔' if soffice else 'LibreOffice introuvable : seuls les fichiers Word seront produits.' }}</span>
 <b>Entités exclues</b><input type="text" name="entites_exclues" value="{{ cfg.entites_exclues|join(', ') }}">
 <b>Clients exclus (codes séparés par des virgules)</b><textarea name="clients_exclus" rows="2">{{ cfg.clients_exclus|join(', ') }}</textarea>
 <span class="aide">Litiges, échéanciers en cours, clients suivis à part…</span>
 <span></span><div><button type="submit">Enregistrer et recalculer</button></div>
</div></form>
{% endblock %}"""

FILTRES_NIVEAU = FILTRES.replace('{% block filtres_extra %}{% endblock %}', r"""
 <label>Afficher</label>
 <select name="voir" onchange="this.form.submit()">
  <option value="suggeres" {{ 'selected' if voir != 'tous' }}>Clients suggérés pour ce courrier</option>
  <option value="tous" {{ 'selected' if voir == 'tous' }}>Tous les clients avec impayés</option>
 </select>""")
FILTRES_SUGG = FILTRES.replace('{% block filtres_extra %}{% endblock %}', r"""
 <label>Statut</label>
 <select name="statut" onchange="this.form.submit()">
  <option value="a_envoyer" {{ 'selected' if statut == 'a_envoyer' }}>À envoyer</option>
  <option value="tous" {{ 'selected' if statut == 'tous' }}>Tous</option>
  {% for s in statuts %}<option {{ 'selected' if statut == s }}>{{ s }}</option>{% endfor %}
 </select>""")

app.jinja_loader = DictLoader({
    'base': BASE,
    'sugg': PAGE_SUGG.replace('{% extends_filtres %}', FILTRES_SUGG),
    'niveau': PAGE_NIVEAU.replace('{% extends_filtres_niveau %}', FILTRES_NIVEAU),
    'client': PAGE_CLIENT, 'resultat': PAGE_RESULTAT, 'lots': PAGE_LOTS,
    'donnees': PAGE_DONNEES, 'param': PAGE_PARAM,
})


def rendre(nom, **kw):
    dn = D()
    compte = {}
    # compteur du menu : même filtre que la page Suggestions (responsable par défaut quand la page n'en choisit pas)
    r_ = kw['resp'] if 'resp' in kw else (ETAT.get('cfg') or {}).get('responsable_par_defaut', '')
    for c in dn.clients.values():
        if c['suggestion'] and (not r_ or c['responsable'] == r_):
            compte[c['suggestion']] = compte.get(c['suggestion'], 0) + 1
    prep = {}   # le fichier de suivi fait foi : les courriers générés par KapFay ne sont pas affichés comme relances
    base = dict(niveaux=m.NIVEAUX, compte_niveaux=compte, dn=dn, cfg=ETAT['cfg'], prep=prep,
                tous_clients=sorted(dn.clients.values(), key=lambda c: c['nom']),
                aujourd_hui=dt.date.today().isoformat(), responsables=dn.responsables())
    base.update(kw)
    return app.jinja_env.get_template(nom).render(url_for=url_for, **base)


def filtrer_resp(clients, resp):
    if resp == '(aucun)':
        return [c for c in clients if not c['responsable']]
    if resp:
        return [c for c in clients if c['responsable'] == resp]
    return clients


def resp_courant():
    try:
        import kapfay_utilisateurs as _KU
        _p = _KU.portefeuille_force()
        if _p:
            return _p
    except Exception:
        pass
    cfg = ETAT['cfg'] or {}
    if 'resp' in request.args:
        r = request.args.get('resp', '')
        if r != cfg.get('responsable_par_defaut', ''):
            cfg['responsable_par_defaut'] = r      # retenu pour la prochaine fois
            m.sauver_config(cfg)
        return r
    return cfg.get('responsable_par_defaut', '')


# =========================================================================== routes
def courriers_generes(code=None):
    """Tous les courriers générés par KapFay (lus dans sorties/*/lot.json), du plus récent au plus ancien."""
    out = []
    try:
        lots = sorted(os.listdir(m.DOSSIER_SORTIES), reverse=True)
    except OSError:
        return out
    libelle_vers_cle = {lib: k for n, ch in m.MODELES.items() for k, lib, f, pour in ch}
    for nom in lots:
        p = os.path.join(m.DOSSIER_SORTIES, nom, 'lot.json')
        if not os.path.exists(p):
            continue
        try:
            with open(p, encoding='utf-8') as f:
                info = json.load(f)
        except Exception:
            continue
        for r in info.get('resultats', []):
            if code and r.get('code') != code:
                continue
            fichier = os.path.join(m.DOSSIER_SORTIES, nom, r.get('fichier', ''))
            pdf = r.get('pdf') or ''
            dc = info.get('date_courrier', '')
            try:
                dc = dt.date.fromisoformat(dc).strftime('%d/%m/%Y')
            except Exception:
                pass
            out.append(dict(r, lot=nom, date_courrier=dc, existe=os.path.exists(fichier),
                            pdf=pdf if pdf and os.path.exists(os.path.join(m.DOSSIER_SORTIES, nom, pdf)) else '',
                            cle_modele=libelle_vers_cle.get(r.get('modele'), '')))
    return out


def prepares_hors_suivi(dn):
    """Clients dont KapFay a généré un courrier plus récent que ce que dit le fichier de suivi."""
    out = {}
    for g in courriers_generes():
        code = g.get('code')
        if code in out or code not in dn.clients:
            continue                                   # on garde la génération la plus récente
        c = dn.clients[code]
        try:
            d = dt.datetime.strptime(g['date_courrier'], '%d/%m/%Y')
        except Exception:
            continue
        dd = c.get('dernier_date')
        dans_suivi = c['dernier_niveau'] >= g['niveau'] and dd is not None and not m.pd.isna(dd) and dd >= m.pd.Timestamp(d)
        if not dans_suivi:
            out[code] = {'date': g['date_courrier'], 'niveau': g['niveau'], 'lot': g['lot']}
    return out


def liste_suggestions(resp, statut):
    dn = D()
    tous = filtrer_resp(list(dn.clients.values()), resp)
    if statut == 'a_envoyer':
        liste = [c for c in tous if c['suggestion']]
    elif statut == 'tous':
        liste = tous
    else:
        liste = [c for c in tous if c['statut'] == statut]
    return sorted(liste, key=lambda c: (-c['suggestion'], -c['solde']))


def liste_niveau(n, resp, voir):
    dn = D()
    liste = filtrer_resp(list(dn.clients.values()), resp)
    if voir != 'tous':
        liste = [c for c in liste if c['suggestion'] == n or (c['dernier_niveau'] == n and c['statut'] == 'En attente')]
    return sorted(liste, key=lambda c: (c['suggestion'] != n, -c['solde']))


@app.route('/export')
def export():
    """Excel de la liste affichée (mêmes filtres que la page)."""
    import io
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    dn = D()
    resp = resp_courant()
    q = request.args.get('q', '').strip().lower()
    if request.args.get('page') == 'niveau':
        n = int(request.args.get('n', 1))
        voir = request.args.get('voir', 'suggeres')
        liste = liste_niveau(n, resp, voir)
        titre = f"Courrier {n} – {m.NIVEAUX[n]}" + (" (tous les clients avec impayés)" if voir == 'tous' else '')
        niveau_force = n
    else:
        statut = request.args.get('statut', 'a_envoyer')
        liste = liste_suggestions(resp, statut)
        titre = 'Suggestions – ' + ('à envoyer' if statut == 'a_envoyer' else statut.lower())
        niveau_force = None
    if q:
        liste = [c for c in liste if q in f"{c['code']} {c['nom']} {c['responsable']}".lower()]
    cfg = ETAT['cfg']
    wb = Workbook()
    ws = wb.active
    ws.title = 'Clients'
    gris = PatternFill('solid', fgColor='EEF2F5')
    ws['A1'] = f"KapFay – {titre}"
    ws['A1'].font = Font(bold=True, size=13)
    ws['A2'] = (f"Responsable : {resp or 'tous'}" + (f" · recherche « {q} »" if q else '') +
                f" · {len(liste)} client(s) · extrait le {dt.datetime.now():%d/%m/%Y %H:%M}")
    entetes = ['Responsable', 'Code client', 'Client', 'Solde dû (FCFA)', 'Courrier à envoyer', 'Modèle',
               'Statut', 'Motif', 'Dernier courrier', 'Date dernier courrier', 'Plus ancienne pièce',
               'Ancienneté (jours)', 'Nb pièces', "Points d'attention", 'Contrat', 'Email', 'Téléphone', 'Adresse']
    ws.append([])
    ws.append(entetes)
    for c in range(1, len(entetes) + 1):
        ws.cell(4, c).fill = gris
        ws.cell(4, c).font = Font(bold=True)
    for c in liste:
        niv = niveau_force or c['suggestion']
        modele = ''
        if niv:
            cle = m.modele_par_defaut(niv, c, cfg)
            modele = next((lib for k, lib, f, pour in m.MODELES[niv] if k == cle), '')
        dd = c['dernier_date']
        ws.append([c['responsable'], c['code'], c['nom'], round(c['solde']),
                   f"N{niv} – {m.NIVEAUX[niv]}" if niv else '', modele, c['statut'], c['raison'],
                   f"N{c['dernier_niveau']}" if c['dernier_niveau'] else '',
                   dd.to_pydatetime() if dd is not None and not m.pd.isna(dd) else None,
                   c['plus_ancienne'].to_pydatetime() if not m.pd.isna(c['plus_ancienne']) else None,
                   c['age_max'], c['nb_pieces'], ' ; '.join(c['alertes']),
                   'À contrat' if c['contrat'] else 'Sans contrat', c['email'], c['telephone'], c['adresse']])
    der = ws.max_row
    ws.append([])
    ws.append(['TOTAL', '', f'{len(liste)} client(s)', f'=SUM(D5:D{der})'])
    for col in range(1, 5):
        ws.cell(der + 2, col).font = Font(bold=True)
    for r in range(5, der + 3):
        ws.cell(r, 4).number_format = '#,##0'
        for col in (10, 11):
            ws.cell(r, col).number_format = 'DD/MM/YYYY'
        for col in (8, 14):
            ws.cell(r, col).alignment = Alignment(wrap_text=True, vertical='top')
    for col, w in zip('ABCDEFGHIJKLMNOPQR', [12, 11, 34, 15, 30, 36, 13, 46, 10, 13, 13, 11, 9, 36, 12, 28, 15, 30]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = 'D5'
    ws.auto_filter.ref = f"A4:R{der}"
    # détail des pièces impayées
    w2 = wb.create_sheet('Détail factures')
    w2.append(['Responsable', 'Code client', 'Client', 'Type', 'N° pièce', 'Date', 'Nature', 'TTC', 'Réglé', 'Solde', 'Âge (jours)'])
    for col in range(1, 12):
        w2.cell(1, col).fill = gris
        w2.cell(1, col).font = Font(bold=True)
    codes = {c['code']: c for c in liste}
    pieces = dn.pieces[dn.pieces.code_client.isin(codes)]
    ordre = {code: i for i, code in enumerate(codes)}
    pieces = pieces.assign(_o=pieces.code_client.map(ordre)).sort_values(['_o', 'date'])
    for p in pieces.itertuples():
        cl = codes[p.code_client]
        w2.append([cl['responsable'], p.code_client, cl['nom'], p.type, p.numero,
                   p.date.to_pydatetime() if not m.pd.isna(p.date) else None, m.nature_courte(p.nature, 120),
                   round(p.ttc), round(p.regle), round(p.solde), int(p.age) if not m.pd.isna(p.age) else None])
    for r in range(2, w2.max_row + 1):
        w2.cell(r, 6).number_format = 'DD/MM/YYYY'
        for col in (8, 9, 10):
            w2.cell(r, col).number_format = '#,##0'
    for col, w in zip('ABCDEFGHIJK', [12, 11, 34, 16, 18, 12, 60, 13, 13, 13, 10]):
        w2.column_dimensions[col].width = w
    w2.freeze_panes = 'D2'
    w2.auto_filter.ref = f"A1:K{max(1, w2.max_row)}"
    nom = 'KapFay_' + m.nom_fichier(titre) + (f"_{m.nom_fichier(resp)}" if resp else '') + f"_{dt.datetime.now():%Y%m%d_%H%M%S}.xlsx"
    if sys.platform.startswith('win'):
        # sur le PC : enregistré dans sorties\exports et ouvert directement dans Excel
        dossier = os.path.join(m.DOSSIER_SORTIES, 'exports')
        os.makedirs(dossier, exist_ok=True)
        chemin = os.path.join(dossier, nom)
        wb.save(chemin)
        try:
            os.startfile(chemin)  # noqa
            return ('', 204)
        except Exception:
            pass
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name=nom,
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


@app.route('/')
def suggestions():
    dn = D()
    resp = resp_courant()
    statut = request.args.get('statut', 'a_envoyer')
    tous = filtrer_resp(list(dn.clients.values()), resp)
    stats = {n: {'nb': 0, 'montant': 0} for n in m.NIVEAUX}
    for c in tous:
        if c['suggestion']:
            stats[c['suggestion']]['nb'] += 1
            stats[c['suggestion']]['montant'] += c['solde']
    if statut == 'a_envoyer':
        liste = [c for c in tous if c['suggestion']]
    elif statut == 'tous':
        liste = tous
    else:
        liste = [c for c in tous if c['statut'] == statut]
    liste.sort(key=lambda c: (-c['suggestion'], -c['solde']))
    statuts = sorted({c['statut'] for c in dn.clients.values()} - {'À envoyer'})
    a_env = [c for c in tous if c['suggestion']]
    return rendre('sugg', titre='Suggestions', page='sugg', clients=liste, stats=stats, resp=resp, statut=statut,
                  statuts=statuts, nb_a_envoyer=len(a_env), total_a_envoyer=sum(c['solde'] for c in a_env),
                  nb_attente=sum(1 for c in tous if c['statut'] == 'En attente'),
                  nb_autres=sum(1 for c in tous if not c['suggestion'] and c['statut'] != 'En attente'))


@app.route('/courrier/<int:n>')
def courrier(n):
    if n not in m.NIVEAUX:
        abort(404)
    dn = D()
    resp = resp_courant()
    voir = request.args.get('voir', 'suggeres')
    liste = filtrer_resp(list(dn.clients.values()), resp)
    if voir != 'tous':
        liste = [c for c in liste if c['suggestion'] == n]
    liste.sort(key=lambda c: (c['suggestion'] != n, -c['solde']))
    defauts = {c['code']: m.modele_par_defaut(n, c, ETAT['cfg']) for c in liste}
    return rendre('niveau', titre=f'Courrier {n}', page=f'n{n}', n=n, clients=liste, resp=resp, voir=voir,
                  modeles=m.MODELES[n], defauts=defauts)


PAGE_CHERCHER = r"""{% extends 'base' %}{% block contenu %}
<h2>Recherche « {{ q }} »</h2>
<p class="sous">{{ res|length }} client(s) trouvé(s){{ ' parmi les clients avec impayés' }}.</p>
<table><thead><tr><th>Code</th><th>Client</th><th>Resp.</th><th class="num">Solde dû</th><th>Situation</th></tr></thead><tbody>
{% for c in res %}<tr><td><a href="{{ url_for('client', code=c.code) }}">{{ c.code }}</a></td><td><a href="{{ url_for('client', code=c.code) }}">{{ c.nom }}</a></td>
<td>{{ c.responsable }}</td><td class="num">{{ c.solde|fcfa }}</td>
<td>{% if c.suggestion %}<span class="badge b{{ c.suggestion }}">Courrier {{ c.suggestion }}</span>{% else %}<span class="badge b0">{{ c.statut }}</span>{% endif %}</td></tr>
{% else %}<tr><td colspan="5" class="petit">Aucun client avec impayés ne correspond.</td></tr>{% endfor %}
</tbody></table>
{% if gen %}<h3 style="margin-top:22px">Courriers déjà générés qui correspondent</h3>
<table><thead><tr><th>Date</th><th>Client</th><th>Courrier</th><th>Fichier</th></tr></thead><tbody>
{% for g in gen %}<tr><td>{{ g.date_courrier }}</td><td>{{ g.code }} {{ g.nom }}</td><td><span class="badge b{{ g.niveau }}">N{{ g.niveau }}</span> <span class="petit">{{ g.modele }}</span></td>
<td>{% if g.existe %}<a href="{{ url_for('telecharger', lot=g.lot, chemin=g.fichier) }}">Word</a>{% if g.pdf %} · <a href="{{ url_for('telecharger', lot=g.lot, chemin=g.pdf) }}">PDF</a>{% endif %}{% else %}<span class="petit">fichier supprimé</span>{% endif %}</td></tr>{% endfor %}
</tbody></table>{% endif %}
{% endblock %}"""


app.jinja_loader.mapping['chercher'] = PAGE_CHERCHER


def _norm(t):
    return m.sans_accents(t).replace('—', ' ')


@app.route('/chercher')
def chercher():
    dn = D()
    q = request.args.get('q', '').strip()
    code = q.split('—')[0].strip().upper() if '—' in q else q.strip().upper()
    if code in dn.clients:
        return redirect(url_for('client', code=code))
    nq = _norm(q)
    res = [c for c in dn.clients.values() if nq and (nq in _norm(c['nom']) or nq in c['code'].lower())]
    res.sort(key=lambda c: c['nom'])
    if len(res) == 1:
        return redirect(url_for('client', code=res[0]['code']))
    gen = [g for g in courriers_generes() if nq and (nq in _norm(g.get('nom', '')) or nq in g.get('code', '').lower())] if len(res) == 0 else []
    return rendre('chercher', titre='Recherche', page='', q=q, res=res, gen=gen)


@app.route('/client/<code>')
def client(code):
    dn = D()
    c = dn.clients.get(code)
    if not c:
        return redirect(url_for('chercher', q=code))
    pieces = dn.pieces[dn.pieces.code_client == code].sort_values('date').itertuples()
    hist = c['historique'].sort_values('date_ref', ascending=False).itertuples()
    defauts = {n: m.modele_par_defaut(n, c, ETAT['cfg']) for n in m.NIVEAUX}
    return rendre('client', titre=c['nom'], page='', c=c, pieces=list(pieces), hist=list(hist),
                  modeles=m.MODELES, defauts=defauts, contrats=dn.contrats.get(code, []),
                  generes=courriers_generes(code))


@app.route('/generer', methods=['POST'])
def generer():
    dn = D()
    cfg = dict(ETAT['cfg'])
    cfg['generer_pdf'] = bool(request.form.get('pdf'))
    selection = []
    for v in request.form.getlist('sel'):
        code, niv, mod = (v.split('|') + ['', '', ''])[:3]
        if niv and int(niv) > 0:
            selection.append({'code': code, 'niveau': int(niv), 'modele': mod or None})
    niveau = request.form.get('niveau')
    for code in request.form.getlist('codes'):
        selection.append({'code': code, 'niveau': int(niveau), 'modele': request.form.get('modele_' + code)})
    if not selection:
        return redirect(request.referrer or url_for('suggestions'))
    try:
        d = dt.date.fromisoformat(request.form.get('date_courrier') or dt.date.today().isoformat())
    except ValueError:
        d = dt.date.today()
    return lancer_generation(dn, selection, cfg, d)


def ouvrir_dossier(dossier):
    try:
        if sys.platform.startswith('win'):
            os.startfile(dossier)  # noqa
        elif sys.platform == 'darwin':
            os.system(f'open "{dossier}"')
    except Exception:
        pass


def lancer_generation(dn, selection, cfg, d):
    lot, res = m.generer(dn, selection, cfg, d)
    msg = None
    if False:   # le fichier de suivi fait foi : KapFay n'y inscrit jamais les courriers générés
        try:
            msg = m.ajouter_au_suivi(dn, lot)
            charger()
        except PermissionError:
            msg = "Le fichier de suivi est ouvert dans Excel : ferme-le puis clique « Ajouter au fichier de suivi »."
        except Exception as e:
            msg = f"Ajout au suivi impossible : {e}"
    if cfg.get('ouvrir_dossier_auto', True):
        ouvrir_dossier(lot)
    return redirect(url_for('resultat', lot=os.path.basename(lot), msg=msg))


@app.route('/preparer_tout', methods=['POST'])
def preparer_tout():
    dn = D()
    cfg = dict(ETAT['cfg'])
    clients = filtrer_resp(list(dn.clients.values()), request.form.get('resp', ''))
    selection = [{'code': c['code'], 'niveau': c['suggestion'], 'modele': None} for c in clients if c['suggestion']]
    if not selection:
        return redirect(url_for('suggestions'))
    return lancer_generation(dn, selection, cfg, dt.date.today())


def lire_lot(lot):
    import json
    chemin = os.path.join(m.DOSSIER_SORTIES, os.path.basename(lot))
    p = os.path.join(chemin, 'lot.json')
    if not os.path.exists(p):
        abort(404)
    with open(p, encoding='utf-8') as f:
        return chemin, json.load(f)


@app.route('/resultat/<lot>')
def resultat(lot):
    chemin, info = lire_lot(lot)
    z = next((f for f in os.listdir(chemin) if f.endswith('.zip')), '')
    return rendre('resultat', titre='Courriers générés', page='lots', lot=lot, chemin=chemin, zip=z,
                  resultats=info['resultats'], ajoute=info.get('ajoute_au_suivi'), msg=request.args.get('msg'),
                  erreurs=info.get('erreurs', []))


@app.route('/assets/<path:f>')
def assets(f):
    return send_from_directory(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'assets'), f)


@app.route('/lots')
def lots():
    import json
    os.makedirs(m.DOSSIER_SORTIES, exist_ok=True)
    liste = []
    for nom in sorted(os.listdir(m.DOSSIER_SORTIES), reverse=True):
        p = os.path.join(m.DOSSIER_SORTIES, nom, 'lot.json')
        if os.path.exists(p):
            with open(p, encoding='utf-8') as f:
                info = json.load(f)
            liste.append({'nom': nom, 'nb': len(info['resultats']), 'ajoute': info.get('ajoute_au_suivi'),
                          'clients': ', '.join(f"{r.get('code')} {r.get('nom')} (N{r.get('niveau')})" for r in info['resultats'])})
    return rendre('lots', titre='Lots', page='lots', lots=liste)


@app.route('/telecharger/<lot>/<path:chemin>')
def telecharger(lot, chemin):
    dossier = os.path.join(m.DOSSIER_SORTIES, os.path.basename(lot))
    return send_from_directory(dossier, chemin, as_attachment=True)


@app.route('/ouvrir/<lot>')
def ouvrir(lot):
    dossier = os.path.join(m.DOSSIER_SORTIES, os.path.basename(lot))
    try:
        if sys.platform.startswith('win'):
            os.startfile(dossier)  # noqa
        elif sys.platform == 'darwin':
            os.system(f'open "{dossier}"')
        else:
            os.system(f'xdg-open "{dossier}" >/dev/null 2>&1 &')
    except Exception:
        pass
    return redirect(url_for('resultat', lot=lot))


@app.route('/ajouter_suivi/<lot>', methods=['POST'])
def ajouter_suivi(lot):
    return redirect(url_for('resultat', lot=lot, msg="Le fichier de suivi fait foi : KapFay n'y écrit pas. Inscris les courriers dans le suivi quand ils partent."))
    chemin, _ = lire_lot(lot)
    msg = m.ajouter_au_suivi(D(), chemin)
    charger()
    return redirect(url_for('resultat', lot=lot, msg=msg))


@app.route('/donnees')
def donnees():
    dn = D()
    fx = {t: p for t, p in dn.fichiers.items() if isinstance(p, str)}
    noms = {t: os.path.basename(p) for t, p in fx.items()}
    dossiers = {t: os.path.dirname(p) for t, p in fx.items()}
    dates = {t: dt.datetime.fromtimestamp(os.path.getmtime(p)).strftime('%d/%m/%Y %H:%M') for t, p in fx.items() if os.path.exists(p)}
    return rendre('donnees', titre='Données', page='donnees', types=m.TYPES_FICHIERS, fichiers=noms, dates=dates, dossiers=dossiers,
                  dossier=m.DOSSIER_DONNEES, msg=request.args.get('msg'))


@app.route('/televerser', methods=['POST'])
def televerser():
    os.makedirs(m.DOSSIER_DONNEES, exist_ok=True)
    recus, ignores = [], []
    for f in request.files.getlist('fichiers'):
        if not f.filename:
            continue
        nom = os.path.basename(f.filename)
        if m.type_de_fichier(nom):
            dst = os.path.join(m.DOSSIER_DONNEES, nom)
            if m.type_de_fichier(nom) == 'mails' and os.path.exists(dst):   # un extract des mails par mois : on garde les anciens
                b_, e_ = os.path.splitext(nom)
                dst = os.path.join(m.DOSSIER_DONNEES, f"{b_} ({dt.datetime.now():%Y-%m-%d %Hh%M}){e_}")
            f.save(dst)
            recus.append(nom)
        else:
            ignores.append(nom)
    charger()
    msg = f"{len(recus)} fichier(s) reçu(s)."
    if ignores:
        msg += " Type non reconnu (renomme-les avec factures / notehonoraires / venteservices / tiers / suivi / reglements / detailtransactionmails) : " + ', '.join(ignores)
    return redirect(url_for('donnees', msg=msg))


@app.route('/recharger', methods=['POST'])
def recharger():
    charger()
    return redirect(url_for('donnees', msg='Données rechargées.'))


@app.route('/parametres', methods=['GET', 'POST'])
def parametres():
    msg = None
    if request.method == 'POST':
        cfg = ETAT['cfg']
        fm = request.form

        def entier(cle, defaut):
            try:
                return int(fm.get(cle, defaut))
            except ValueError:
                return defaut

        def liste(cle):
            return [x.strip().upper() for x in fm.get(cle, '').replace(';', ',').replace('\n', ',').split(',') if x.strip()]
        for cle in ('montant_minimum', 'age_minimum_jours', 'relance_reprise_jours', 'delai_paiement_n3_jours', 'delai_n3_pour_n4_jours',
                    'delai_n4_pour_n5_jours'):
            cfg[cle] = entier(cle, cfg[cle])
        cfg['attente_apres_niveau'] = {k: entier('attente_' + k, cfg['attente_apres_niveau'].get(k, 15)) for k in '1234'}
        for cle in ('inclure_notes_honoraires', 'inclure_nh_partiellement_payees', 'numerotation_auto', 'generer_pdf',
                    'ouvrir_dossier_auto', 'ajout_auto_suivi'):
            cfg[cle] = bool(fm.get(cle))
        fs = fm.get('fichier_suivi', '').strip().strip('"')
        if fs and not os.path.isfile(fs):
            msg_err = f"Fichier de suivi introuvable : {fs}"
        else:
            msg_err = None
            cfg['fichier_suivi'] = fs
        cfg['responsable_par_defaut'] = fm.get('responsable_par_defaut', '')
        cfg['format_courriers'] = 'anciens' if fm.get('format_courriers') == 'anciens' else 'nouveaux'
        cfg['declarations_niveau3'] = fm.get('declarations_niveau3', '').strip()
        cfg['entites_exclues'] = liste('entites_exclues')
        cfg['clients_exclus'] = liste('clients_exclus')
        m.sauver_config(cfg)
        charger()
        msg = msg_err or 'Paramètres enregistrés, suggestions recalculées.'
    return rendre('param', titre='Paramètres', page='param', msg=msg, modeles3=m.MODELES[3],
                  annee=dt.date.today().year, soffice=bool(m.trouver_soffice()))


PAGE_MODELES = r"""{% extends 'base' %}{% block contenu %}
<h2>Modèles de courrier</h2>
<p class="sous">Quand le service modifie un courrier, importe ici le nouveau Word tel quel (avec ses pointillés …).
KapFay y place automatiquement le nom du client, la date, la référence, le montant, le tableau des factures et l'historique du suivi.
L'ancienne version est gardée et peut être restaurée.</p>
{% if msg %}<div class="msg">{{ msg|safe }}</div>{% endif %}
{% if erreur %}<div class="err">{{ erreur|safe }}</div>{% endif %}
{% for r in rapports %}<div class="{{ 'msg' if not r.manquantes and r.tableau else 'err' }}">
 <b>Courrier {{ r.niveau }} – {{ r.nom_niveau }}</b> : « {{ r.fichier }} » installé{% if r.archive %} (ancienne version archivée){% endif %}.<br>
 {% if r.manquantes %}⚠ Éléments non trouvés dans le texte : <b>{{ r.manquantes_lib|join(', ') }}</b>.
   Ouvre le modèle dans Word et tape la balise à l'endroit voulu (ex. <code>{{ '{{' }}MONTANT{{ '}}' }}</code>), ou restaure l'ancienne version.<br>{% endif %}
 {% if not r.tableau %}⚠ Tableau des factures introuvable : sa première cellule doit contenir « N° de facture ».<br>{% endif %}
 {% for t in r.restes %}⚠ Pointillés restants : « {{ t }} »<br>{% endfor %}
 {% if not r.manquantes and r.tableau and not r.restes %}✔ Tout est en place.{% endif %}
 <a href="{{ url_for('modele_apercu', n=r.niveau) }}">Voir un exemple avec un vrai client</a>
</div>{% endfor %}

<form method="post" action="{{ url_for('modele_importer') }}" enctype="multipart/form-data" class="barre">
 <b>Importer un ou plusieurs modèles</b>
 <input type="file" name="fichiers" accept=".docx" multiple required>
 <select name="niveau"><option value="">Niveau détecté d'après le nom / l'objet</option>
  {% for n, lib in niveaux.items() %}<option value="{{ n }}">Courrier {{ n }} – {{ lib }}</option>{% endfor %}</select>
 <button type="submit">⬆ Importer</button>
</form>

<table><tr><th>Courrier</th><th>Modèle actuel</th><th>Éléments automatiques</th><th></th><th>Versions précédentes</th></tr>
{% for n, e in etats.items() %}<tr>
 <td><span class="badge b{{ n }}">{{ n }}</span> {{ niveaux[n] }}</td>
 <td>{% if e.existe %}N{{ n }}.docx<br><span class="petit">modifié le {{ e.date }}</span>{% else %}<span class="alerte">absent</span>{% endif %}</td>
 <td class="petit">{% if e.existe %}
   {% if e.manquantes or not e.tableau %}<span class="alerte">⚠ manque : {{ (e.manquantes_lib + ([] if e.tableau else ['tableau des factures']))|join(', ') }}</span><br>
   {% else %}<span class="ok">✔ prêt</span><br>{% endif %}
   {{ e.balises_lib|join(' · ') }}{% endif %}</td>
 <td style="white-space:nowrap">{% if e.existe %}
   <a class="btn sec" href="{{ url_for('modele_apercu', n=n) }}" title="Génère ce courrier pour un client qui a de l'historique dans le suivi">👁 Exemple</a>
   <a class="btn sec" href="{{ url_for('modele_ouvrir', n=n) }}" title="Ouvre le modèle dans Word">✎ Word</a>{% endif %}
   <form method="post" action="{{ url_for('modele_importer') }}" enctype="multipart/form-data" style="display:inline">
    <input type="hidden" name="niveau" value="{{ n }}">
    <label class="btn" style="margin:0">⬆ Remplacer<input type="file" name="fichiers" accept=".docx" style="display:none" onchange="this.form.submit()"></label>
   </form></td>
 <td class="petit">{% for v in versions[n][:4] %}
   <form method="post" action="{{ url_for('modele_restaurer', n=n) }}" style="margin:2px 0" onsubmit="return confirm('Remettre la version du {{ v.date }} ? Le modèle actuel sera archivé.')">
    {{ v.date }} <input type="hidden" name="nom" value="{{ v.nom }}"><button class="sec" style="padding:2px 8px;font-size:12px">↺ Restaurer</button></form>
 {% else %}—{% endfor %}</td>
</tr>{% endfor %}</table>
<p class="petit">Balises utilisables dans Word : {% for b, lib in libelles.items() %}<code>{{ '{{' }}{{ b }}{{ '}}' }}</code> {{ lib }}{{ ' · ' if not loop.last }}{% endfor %}</p>
{% endblock %}"""
app.jinja_loader.mapping['modeles'] = PAGE_MODELES


def _page_modeles(**kw):
    import modeles_import as mi
    etats = {n: mi.etat(n) for n in m.NIVEAUX}
    versions = {n: mi.versions(n) for n in m.NIVEAUX}
    return rendre('modeles', titre='Modèles', page='modeles', niveaux=m.NIVEAUX, etats=etats, versions=versions,
                  libelles=mi.LIBELLES, rapports=kw.pop('rapports', []), **kw)


@app.route('/modeles')
def modeles():
    return _page_modeles(msg=request.args.get('msg'))


@app.route('/modeles/importer', methods=['POST'])
def modele_importer():
    import tempfile
    import modeles_import as mi
    from docx import Document
    rapports, erreurs = [], []
    force = request.form.get('niveau', '').strip()
    for f in request.files.getlist('fichiers'):
        if not f.filename:
            continue
        nom = os.path.basename(f.filename)
        if not nom.lower().endswith('.docx'):
            erreurs.append(f"« {nom} » : seul le format Word .docx est accepté (dans Word : Fichier › Enregistrer sous › .docx).")
            continue
        tmp = os.path.join(tempfile.gettempdir(), 'kapfay_import_' + m.nom_fichier(nom) + '.docx')
        f.save(tmp)
        try:
            niveau = int(force) if force else mi.deviner_niveau(nom, Document(tmp))
            if niveau not in m.NIVEAUX:
                erreurs.append(f"« {nom} » : niveau non reconnu. Choisis le courrier dans la liste puis réimporte.")
                continue
            r = mi.installer(tmp, niveau)
            r.update(niveau=niveau, nom_niveau=m.NIVEAUX[niveau], fichier=nom)
            rapports.append(r)
            m.journaliser(f'Modèle N{niveau} importé depuis {nom}')
        except Exception as e:
            erreurs.append(f"« {nom} » : impossible de lire ce Word ({type(e).__name__} : {e}). Le modèle actuel est inchangé.")
        finally:
            try:
                os.remove(tmp)
            except OSError:
                pass
    return _page_modeles(rapports=rapports, erreur='<br>'.join(erreurs) or None)


@app.route('/modeles/restaurer/<int:n>', methods=['POST'])
def modele_restaurer(n):
    import modeles_import as mi
    try:
        mi.restaurer(n, request.form.get('nom', ''))
        return redirect(url_for('modeles', msg=f'Courrier {n} : ancienne version restaurée.'))
    except Exception as e:
        return _page_modeles(erreur=f'Restauration impossible : {e}')


@app.route('/modeles/ouvrir/<int:n>')
def modele_ouvrir(n):
    import modeles_import as mi
    chemin = mi.chemin_modele(n)
    if not os.path.exists(chemin):
        abort(404)
    if sys.platform.startswith('win'):
        try:
            os.startfile(chemin)  # noqa
            return redirect(url_for('modeles', msg=f'N{n}.docx ouvert dans Word. Enregistre-le (Ctrl+S) puis ferme-le : KapFay utilisera la nouvelle version.'))
        except Exception:
            pass
    return send_file(chemin, as_attachment=True, download_name=f'Modele_N{n}.docx')


@app.route('/modeles/exemple/<int:n>')
def modele_apercu(n):
    """Génère le courrier n pour un client réel (de préférence avec historique dans le suivi)."""
    dn = D()
    cands = [c for c in dn.clients.values() if c['suggestion'] == n] or \
            [c for c in dn.clients.values() if c.get('solde', 0) > 0] or list(dn.clients.values())
    if not cands:
        return _page_modeles(erreur='Aucun client chargé : vérifie la page Données.')
    cands.sort(key=lambda c: -len(m.historique_cycle(c, n)))
    dossier = os.path.join(m.DOSSIER_SORTIES, 'exemples_modeles')
    os.makedirs(dossier, exist_ok=True)
    res = []
    try:
        m._generer_un(dn, {'code': cands[0]['code'], 'niveau': n}, ETAT['cfg'], dt.date.today(), dossier,
                      dt.date.today().year, res, dn.dernier_numero)
    except Exception as e:
        return _page_modeles(erreur=f'Exemple impossible : {type(e).__name__} : {e}')
    chemin = os.path.join(dossier, res[-1]['fichier'])
    if sys.platform.startswith('win'):
        try:
            os.startfile(chemin)  # noqa
            return redirect(url_for('modeles', msg=f"Exemple du courrier {n} ouvert dans Word ({cands[0]['nom']})."))
        except Exception:
            pass
    return send_file(chemin, as_attachment=True, download_name='Exemple_' + os.path.basename(chemin))



# =========================================================================== lancement
PORT = 5055


def _port_occupe(port):
    import socket
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as so:
        so.settimeout(0.2)          # local : un port ouvert répond en < 1 ms ; sous Windows un port fermé met ~2 s à refuser
        try:
            return so.connect_ex(('127.0.0.1', port)) == 0
        except OSError:
            return False


def _trouver_navigateur_app():
    """Edge (présent sur tous les Windows) ou Chrome, pour ouvrir une fenêtre d'application."""
    import shutil
    candidats = []
    for base in (os.environ.get('ProgramFiles(x86)', ''), os.environ.get('ProgramFiles', ''), os.environ.get('LOCALAPPDATA', '')):
        if base:
            candidats += [os.path.join(base, r'Microsoft\Edge\Application\msedge.exe'),
                          os.path.join(base, r'Google\Chrome\Application\chrome.exe')]
    for c in candidats:
        if os.path.exists(c):
            return c
    for nom in ('msedge', 'chrome', 'google-chrome', 'chromium'):
        c = shutil.which(nom)
        if c:
            return c
    return None


def installer_calamine_en_fond():
    """Le lecteur Excel rapide s'installe discrètement pour les prochains lancements."""
    if m.MOTEUR_EXCEL or getattr(sys, 'frozen', False):   # version installée : tout est déjà inclus
        return
    import subprocess
    exe = sys.executable
    if exe.lower().endswith('pythonw.exe'):
        exe = exe[:-5] + '.exe' if os.path.exists(exe[:-5] + '.exe') else exe
    try:
        subprocess.Popen([exe, '-m', 'pip', 'install', '--user', '-q', 'python-calamine'],
                         stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                         creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
    except Exception:
        pass


def _kapfay_repond(port):
    import urllib.request
    if not _port_occupe(port):      # sonde éclair avant la requête HTTP (évite ~2 s par port libre)
        return False
    try:
        with urllib.request.urlopen(f'http://127.0.0.1:{port}/ping', timeout=2) as r:
            return r.read().decode(errors='ignore').strip() == 'kapfay'
    except Exception:
        return False


def _ouvrir_fenetre(url):
    """Ouvre KapFay dans une fenêtre d'application (Edge ou Chrome), sinon dans le navigateur."""
    import subprocess
    nav = _trouver_navigateur_app()
    if not nav:
        webbrowser.open(url)
        return None
    profil = os.path.join(os.environ.get('LOCALAPPDATA', os.path.expanduser('~')), 'KapFay', 'fenetre')
    os.makedirs(profil, exist_ok=True)
    return subprocess.Popen([nav, f'--app={url}', f'--user-data-dir={profil}', '--no-first-run',
                             '--no-default-browser-check', '--hide-crash-restore-bubble',
                             '--disable-session-crashed-bubble', '--window-size=1440,900'])


# --- module Rapports & KPI / efficacité des relances
try:
    import kapfay_rapports  # noqa: E402
    kapfay_rapports.installer(app, rendre, m, ETAT)
except Exception:
    logging.exception('Module Rapports & KPI non chargé')

# --- module PV AGO / AGE
try:
    import kapfay_pv  # noqa: E402
    kapfay_pv.installer(app, rendre, m, ETAT)
except Exception:
    logging.exception('Module PV AGO / AGE non chargé')

# Échanges avec le client (résumé des mails par Ollama) et fiche enrichie : modules indépendants, erreurs écrites dans kapfay.log
try:
    import kapfay_echanges  # noqa: E402
    kapfay_echanges.installer(app, rendre, m, ETAT)
    import kapfay_fiche  # noqa: E402
    kapfay_fiche.installer(app, rendre, m, ETAT)
except Exception:
    import traceback as _tb
    try:
        with open(os.path.join(ICI_DONNEES, 'kapfay.log'), 'a', encoding='utf-8') as _h:
            _h.write(time.strftime('%Y-%m-%d %H:%M:%S') + ' ERREUR module échanges\n' + _tb.format_exc() + '\n')
    except Exception:
        pass

# Clôture du mois en un clic : module indépendant, erreurs écrites dans kapfay.log
try:
    import kapfay_cloture  # noqa: E402
    kapfay_cloture.installer(app, rendre, m, ETAT)
except Exception:
    import traceback as _tb
    try:
        with open(os.path.join(ICI_DONNEES, 'kapfay.log'), 'a', encoding='utf-8') as _h:
            _h.write(time.strftime('%Y-%m-%d %H:%M:%S') + ' ERREUR module clôture\n' + _tb.format_exc() + '\n')
    except Exception:
        pass

# Encaissements par mois / semaine / moment du mois (page Encaissements)
try:
    import kapfay_encaissements  # noqa: E402
    kapfay_encaissements.installer(app, rendre, m, ETAT)
except Exception:
    import traceback as _tb
    try:
        with open(os.path.join(ICI_DONNEES, 'kapfay.log'), 'a', encoding='utf-8') as _h:
            _h.write(time.strftime('%Y-%m-%d %H:%M:%S') + ' ERREUR module encaissements\n' + _tb.format_exc() + '\n')
    except Exception:
        pass

# Utilisateurs, rôles et accès ; KapBot (assistant en bas à droite)
try:
    import kapfay_utilisateurs  # noqa: E402
    kapfay_utilisateurs.installer(app, rendre, m, ETAT)
    import kapfay_kapbot  # noqa: E402
    kapfay_kapbot.installer(app, rendre, m, ETAT)
    app.jinja_env.globals['kf_widget'] = lambda: kapfay_kapbot.WIDGET

    def _bienvenue():
        from flask import session as _s
        if _s.pop('kf_bienvenue', False):
            return kapfay_utilisateurs.mot_du_jour(kapfay_utilisateurs.courant())
        return ''
    app.jinja_env.globals['kf_bienvenue'] = _bienvenue
except Exception:
    import traceback as _tb
    try:
        with open(os.path.join(ICI_DONNEES, 'kapfay.log'), 'a', encoding='utf-8') as _h:
            _h.write(time.strftime('%Y-%m-%d %H:%M:%S') + ' ERREUR module utilisateurs\n' + _tb.format_exc() + '\n')
    except Exception:
        pass

# Thèmes d'affichage et décorations des fêtes (bas du menu)
try:
    import kapfay_themes  # noqa: E402
    kapfay_themes.installer(app)
except Exception:
    import traceback as _tb
    try:
        with open(os.path.join(ICI_DONNEES, 'kapfay.log'), 'a', encoding='utf-8') as _h:
            _h.write(time.strftime('%Y-%m-%d %H:%M:%S') + ' ERREUR module thèmes\n' + _tb.format_exc() + '\n')
    except Exception:
        pass

# Tableau de bord de l'équipe (première entrée du menu)
try:
    import kapfay_tableau  # noqa: E402
    kapfay_tableau.installer(app, rendre, m, ETAT)
except Exception:
    import traceback as _tb
    try:
        with open(os.path.join(ICI_DONNEES, 'kapfay.log'), 'a', encoding='utf-8') as _h:
            _h.write(time.strftime('%Y-%m-%d %H:%M:%S') + ' ERREUR module tableau de bord\n' + _tb.format_exc() + '\n')
    except Exception:
        pass

# Bilan annuel du recouvrement : Excel + présentation, générés en arrière-plan (page Rapports & KPI)
try:
    import kapfay_bilan  # noqa: E402
    kapfay_bilan.installer(app, rendre, m, ETAT)
except Exception:
    import traceback as _tb
    try:
        with open(os.path.join(ICI_DONNEES, 'kapfay.log'), 'a', encoding='utf-8') as _h:
            _h.write(time.strftime('%Y-%m-%d %H:%M:%S') + ' ERREUR module bilan annuel\n' + _tb.format_exc() + '\n')
    except Exception:
        pass

# Import manuel d'une nouvelle répartition des clients (page Données)
try:
    import kapfay_repartition  # noqa: E402
    kapfay_repartition.installer(app, rendre, m, ETAT, charger)
except Exception:
    import traceback as _tb
    try:
        with open(os.path.join(ICI_DONNEES, 'kapfay.log'), 'a', encoding='utf-8') as _h:
            _h.write(time.strftime('%Y-%m-%d %H:%M:%S') + ' ERREUR module répartition\n' + _tb.format_exc() + '\n')
    except Exception:
        pass

# Lignes de crédit clients (fiche client, listes de relance, page Rapports & KPI)
try:
    import kapfay_credits  # noqa: E402
    kapfay_credits.installer(app, rendre, m, ETAT)
except Exception:
    import traceback as _tb
    try:
        with open(os.path.join(ICI_DONNEES, 'kapfay.log'), 'a', encoding='utf-8') as _h:
            _h.write(time.strftime('%Y-%m-%d %H:%M:%S') + ' ERREUR module lignes de crédit\n' + _tb.format_exc() + '\n')
    except Exception:
        pass

# Indicateurs pour information (rythme, moratoires, portefeuilles) sur la page Rapports & KPI
try:
    import kapfay_indicateurs  # noqa: E402
    kapfay_indicateurs.installer(app, rendre, m, ETAT)
except Exception:
    import traceback as _tb
    try:
        with open(os.path.join(ICI_DONNEES, 'kapfay.log'), 'a', encoding='utf-8') as _h:
            _h.write(time.strftime('%Y-%m-%d %H:%M:%S') + ' ERREUR module indicateurs\n' + _tb.format_exc() + '\n')
    except Exception:
        pass

# Import des extracts depuis Téléchargements en un clic : module indépendant, erreurs écrites dans kapfay.log
try:
    import kapfay_import  # noqa: E402
    kapfay_import.installer(app, rendre, m, ETAT, charger)
except Exception:
    import traceback as _tb
    try:
        with open(os.path.join(ICI_DONNEES, 'kapfay.log'), 'a', encoding='utf-8') as _h:
            _h.write(time.strftime('%Y-%m-%d %H:%M:%S') + ' ERREUR module import\n' + _tb.format_exc() + '\n')
    except Exception:
        pass

# Envoi des factures du mois (extract Detail Transaction Mails) : module indépendant, erreurs écrites dans kapfay.log
try:
    import kapfay_envoi_factures  # noqa: E402
    kapfay_envoi_factures.installer(app, rendre, m, ETAT)
except Exception:
    import traceback as _tb
    try:
        with open(os.path.join(ICI_DONNEES, 'kapfay.log'), 'a', encoding='utf-8') as _h:
            _h.write(time.strftime('%Y-%m-%d %H:%M:%S') + ' ERREUR module envoi des factures\n' + _tb.format_exc() + '\n')
    except Exception:
        pass

# Dossiers sensibles (moratoires, promesses, litiges) : module indépendant, erreurs écrites dans kapfay.log
try:
    import kapfay_dossiers  # noqa: E402
    kapfay_dossiers.installer(app, rendre, m, ETAT)
except Exception:
    import traceback as _tb
    try:
        with open(os.path.join(ICI_DONNEES, 'kapfay.log'), 'a', encoding='utf-8') as _h:
            _h.write(time.strftime('%Y-%m-%d %H:%M:%S') + ' ERREUR module dossiers sensibles\n' + _tb.format_exc() + '\n')
    except Exception:
        pass


def lancer_en_application(ouvrir=True):
    """KapFay en application :
    - un seul KapFay à la fois (un 2e clic rouvre juste la fenêtre) ;
    - le serveur reste en vie tant que la fenêtre est ouverte (battement de cœur toutes les 5 s),
      même si Edge relance son processus ;
    - si le serveur s'arrête par accident, il est relancé tout seul ;
    - il s'éteint 5 minutes après la fermeture de la fenêtre."""
    from werkzeug.serving import make_server
    # 1. KapFay déjà lancé ? on rouvre seulement la fenêtre
    for port in range(PORT, PORT + 5):
        if _kapfay_repond(port):
            logging.info('KapFay déjà lancé sur le port %s : ouverture d\'une fenêtre', port)
            if ouvrir:
                _ouvrir_fenetre(f'http://127.0.0.1:{port}')
            return
    # 2. premier port libre
    port = next((p for p in range(PORT, PORT + 5) if not _port_occupe(p)), None)
    if port is None:
        logging.error('Aucun port libre entre %s et %s', PORT, PORT + 4)
        webbrowser.open(f'http://127.0.0.1:{PORT}')
        return
    logging.info('Démarrage de KapFay (port %s)', port)
    charger_en_fond()
    installer_calamine_en_fond()

    def demarrer_serveur():
        srv = make_server('127.0.0.1', port, app, threaded=True)
        th = threading.Thread(target=srv.serve_forever, daemon=True)
        th.start()
        return srv, th

    serveur, fil = demarrer_serveur()
    ETAT['dernier_ping'] = time.time()
    if ouvrir:
        _ouvrir_fenetre(f'http://127.0.0.1:{port}')
    debut = time.time()
    tour = time.time()
    while True:
        time.sleep(5)
        if time.time() - tour > 30:                    # le PC sortait de veille : on ne coupe pas
            ETAT['dernier_ping'] = time.time()
        tour = time.time()
        if not fil.is_alive():                         # serveur tombé : on le relance
            logging.error('Serveur arrêté de façon inattendue : redémarrage')
            try:
                serveur.server_close()
            except Exception:
                pass
            try:
                serveur, fil = demarrer_serveur()
            except Exception:
                logging.exception('Redémarrage du serveur impossible')
                time.sleep(5)
                continue
        silence = time.time() - ETAT['dernier_ping']
        if time.time() - debut > 90 and silence > 300:  # plus aucune fenêtre ouverte depuis 5 min
            logging.info('Fenêtre fermée depuis %d s : arrêt de KapFay', silence)
            break
    try:
        serveur.shutdown()
    except Exception:
        pass


chrono('application et modules chargés')

if __name__ == '__main__':
    # Par défaut : KapFay s'ouvre dans sa propre fenêtre. « --navigateur » pour l'ancien mode onglet.
    if '--navigateur' not in sys.argv and '--sans-navigateur' not in sys.argv:
        try:
            lancer_en_application()
        except Exception:
            logging.exception('Lancement de KapFay')
        sys.exit(0)
    print('=' * 60)
    print('  KAPFAY - outil de relances KAP')
    print(f'  Ouvre http://127.0.0.1:{PORT} dans ton navigateur')
    print('  (laisse cette fenêtre ouverte ; ferme-la pour arrêter)')
    print('=' * 60)
    charger_en_fond()
    if '--sans-navigateur' not in sys.argv:
        threading.Timer(1.5, lambda: webbrowser.open(f'http://127.0.0.1:{PORT}')).start()
    app.run(host='127.0.0.1', port=PORT, debug=False)
