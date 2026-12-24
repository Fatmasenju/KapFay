# -*- coding: utf-8 -*-
"""Point d'entrée de KapFay.exe (version installée).

Python, les bibliothèques et le code de KapFay sont compilés dans l'exe : aucun fichier .py sur le PC. Les données du cabinet sont dans le dossier de
travail (voir kapfay_chemins.py), jamais dans le dossier d'installation.

KapFay.exe --verifier : contrôle utilisé pendant la fabrication de l'installateur (toutes les bibliothèques,
toutes les pages) ; écrit le résultat dans %TEMP%\\kapfay_verif.txt et sort avec le code 0 si tout va bien.
"""
import os
import runpy
import sys
import tempfile
import traceback

if not getattr(sys, 'frozen', False):          # lancement depuis les sources (développement)
    sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))


def verifier():
    sortie = os.path.join(tempfile.gettempdir(), 'kapfay_verif.txt')
    lignes = []
    try:
        os.environ.setdefault('KAPFAY_DOSSIER', tempfile.mkdtemp(prefix='kapfay_verif_'))
        import pandas, numpy, openpyxl, docx, pptx, flask, jinja2, werkzeug  # noqa: F401
        try:
            import python_calamine  # noqa: F401
            lignes.append('calamine ok')
        except Exception as e:
            lignes.append(f'calamine absent ({e})')
        import webview  # noqa: F401
        lignes.append('bibliothèques ok')
        import relance_app
        import moteur
        moteur.charger_donnees(moteur.charger_config())   # chemin réel de chargement (cache compris)
        relance_app.charger()
        c = relance_app.app.test_client()
        with c.session_transaction() as s_:      # vérification avec tous les droits, sans toucher aux codes des utilisateurs
            s_['kf_uid'] = 'fatma'
        erreurs = []
        for r in sorted({r.rule for r in relance_app.app.url_map.iter_rules() if 'GET' in r.methods and '<' not in r.rule}):
            if r in ('/quitter', '/deconnexion') or 'export' in r:
                continue
            code = c.get(r).status_code
            if code >= 500:
                erreurs.append(f'{r} -> {code}')
        lignes.append(f'pages : {len(erreurs)} erreur(s) ' + ' ; '.join(erreurs))
        err_d = list(getattr(relance_app.D(), 'erreurs', []) or [])
        if os.listdir(os.path.join(os.environ['KAPFAY_DOSSIER'], 'donnees')):   # vraies données : elles doivent se lire sans erreur
            lignes.append(f'lecture des données : {len(err_d)} erreur(s) ' + ' ; '.join(map(str, err_d)))
            erreurs += err_d
            if os.environ.get('KAPFAY_VERIF_COMPLET'):      # génération complète des rapports et de la présentation
                r = c.post('/rapports/generer', data={'comparer': ''})
                lignes.append(f'rapports : {r.status_code}')
                if r.status_code >= 400 or b'class="err"' in r.data:
                    erreurs.append('rapports')
                r = c.post('/presentation/generer', data={})
                lignes.append(f'présentation : {r.status_code}')
                if r.status_code >= 400:
                    erreurs.append('présentation')
        ok = not erreurs
    except Exception:
        lignes.append(traceback.format_exc())
        ok = False
    with open(sortie, 'w', encoding='utf-8') as h:
        h.write('\n'.join(lignes) + ('\nOK\n' if ok else '\nECHEC\n'))
    os._exit(0 if ok else 1)


if '--verifier' in sys.argv:
    verifier()
elif getattr(sys, 'frozen', False):
    import kapfay_lanceur  # noqa: F401  (le lanceur s'exécute à l'import)
else:
    runpy.run_path(os.path.join(os.path.dirname(__file__), '..', 'kapfay.pyw'), run_name='__main__')
