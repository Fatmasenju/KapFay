# -*- coding: utf-8 -*-
"""Point d'entrée de KapFay.exe (version installée).

Python et toutes les bibliothèques sont inclus dans l'exe ; le code de KapFay reste en fichiers .py dans
_internal\\app (lisibles, remplacés à chaque mise à jour). Les données du cabinet sont dans le dossier de
travail (voir kapfay_chemins.py), jamais dans le dossier d'installation.

KapFay.exe --verifier : contrôle utilisé pendant la fabrication de l'installateur (toutes les bibliothèques,
toutes les pages) ; écrit le résultat dans %TEMP%\\kapfay_verif.txt et sort avec le code 0 si tout va bien.
"""
import os
import runpy
import sys
import tempfile
import traceback

if getattr(sys, 'frozen', False):
    APP = os.path.join(sys._MEIPASS, 'app')
else:
    APP = os.path.abspath(os.path.join(os.path.dirname(__file__), '..'))
sys.path.insert(0, APP)


def verifier():
    sortie = os.path.join(tempfile.gettempdir(), 'kapfay_verif.txt')
    lignes = []
    try:
        os.environ['KAPFAY_DOSSIER'] = tempfile.mkdtemp(prefix='kapfay_verif_')
        import pandas, numpy, openpyxl, docx, pptx, flask, jinja2, werkzeug  # noqa: F401
        try:
            import python_calamine  # noqa: F401
            lignes.append('calamine ok')
        except Exception as e:
            lignes.append(f'calamine absent ({e})')
        import webview  # noqa: F401
        lignes.append('bibliothèques ok')
        import relance_app
        relance_app.charger()
        c = relance_app.app.test_client()
        erreurs = []
        for r in sorted({r.rule for r in relance_app.app.url_map.iter_rules() if 'GET' in r.methods and '<' not in r.rule}):
            if r in ('/quitter',) or 'export' in r:
                continue
            code = c.get(r).status_code
            if code >= 500:
                erreurs.append(f'{r} -> {code}')
        lignes.append(f'pages : {len(erreurs)} erreur(s) ' + ' ; '.join(erreurs))
        ok = not erreurs
    except Exception:
        lignes.append(traceback.format_exc())
        ok = False
    with open(sortie, 'w', encoding='utf-8') as h:
        h.write('\n'.join(lignes) + ('\nOK\n' if ok else '\nECHEC\n'))
    os._exit(0 if ok else 1)


if '--verifier' in sys.argv:
    verifier()
else:
    runpy.run_path(os.path.join(APP, 'kapfay.pyw'), run_name='__main__')
