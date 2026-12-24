# -*- coding: utf-8 -*-
"""Lanceur rapide de KapFay (sans fenêtre noire).
1. KapFay tourne déjà ? -> on ramène sa fenêtre au premier plan (instantané).
2. Sinon -> fenêtre KapFay native (pywebview, moteur Edge WebView2, icône KapFay dans la barre des tâches)
   avec un écran d'accueil pendant que l'outil démarre derrière.
3. Si la fenêtre native est impossible -> fenêtre d'application Edge, sinon Chrome (comme avant)."""
import os
import subprocess
import sys
import time as _t
import urllib.request

os.environ.setdefault('KAPFAY_T0', str(_t.time()))     # heure du double-clic, pour mesurer le temps d'ouverture
try:   # fichiers compilés (.pyc) dans le profil local plutôt que dans OneDrive (pas de synchronisation ni de rescan)
    sys.pycache_prefix = os.path.join(os.environ.get('LOCALAPPDATA', os.path.expanduser('~')), 'KapFay', 'pycache')
except Exception:
    pass

ICI = os.path.dirname(os.path.abspath(__file__))          # fichiers de l'application (code, images)
sys.path.insert(0, ICI)
from kapfay_chemins import ICI as DONNEES                  # dossier de travail (données du cabinet)  # noqa: E402
os.chdir(DONNEES)
INSTALLE = bool(getattr(sys, 'frozen', False))           # lancé depuis KapFay.exe (version installée)
PORT = 5055


def journal(txt):
    try:
        import datetime
        with open(os.path.join(DONNEES, 'kapfay.log'), 'a', encoding='utf-8') as f:
            f.write(f"{datetime.datetime.now():%Y-%m-%d %H:%M:%S} LANCEUR {txt}\n")
    except Exception:
        pass


def port_ouvert(port):
    import socket
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as so:
        so.settimeout(0.2)          # sous Windows, un port fermé met ~2 s à refuser : on n'attend pas
        try:
            return so.connect_ex(('127.0.0.1', port)) == 0
        except OSError:
            return False


def repond(port):
    if not port_ouvert(port):
        return False
    try:
        with urllib.request.urlopen(f'http://127.0.0.1:{port}/ping', timeout=1.5) as r:
            return r.read().decode(errors='ignore').strip() == 'kapfay'
    except Exception:
        return False


def navigateur():
    for base in (os.environ.get('ProgramFiles(x86)', ''), os.environ.get('ProgramFiles', ''), os.environ.get('LOCALAPPDATA', '')):
        for rel in (r'Microsoft\Edge\Application\msedge.exe', r'Google\Chrome\Application\chrome.exe'):
            p = os.path.join(base, rel)
            if base and os.path.exists(p):
                return p
    return None


def ouvrir(url):
    nav = navigateur()
    if not nav:
        import webbrowser
        webbrowser.open(url)
        return
    profil = os.path.join(os.environ.get('LOCALAPPDATA', os.path.expanduser('~')), 'KapFay', 'fenetre')
    os.makedirs(profil, exist_ok=True)
    subprocess.Popen([nav, f'--app={url}', f'--user-data-dir={profil}', '--no-first-run', '--no-default-browser-check',
                      '--hide-crash-restore-bubble', '--disable-session-crashed-bubble', '--window-size=1440,900'])


def version_fichiers():
    return '-'.join(str(int(os.path.getmtime(os.path.join(ICI, f)))) for f in ('relance_app.py', 'moteur.py', 'docx_outils.py', 'kapfay_rapports.py', 'rec_moteur.py', 'rec_maj.py', 'rec_rapport.py', 'rec_flux.py', 'rec_kpi.py', 'rec_relances.py', 'rec_synthese.py', 'rec_styles.py', 'kapfay_presentation.py', 'kapfay_pv.py', 'kapfay_echanges.py', 'kapfay_fiche.py', 'kapfay_dossiers.py', 'dossiers_calcul.py', 'dossiers_documents.py', 'kapfay_cloture.py', 'kapfay_envoi_factures.py', 'kapfay_import.py', 'assets/pv/pv_rapport.html', 'kapfay_indicateurs.py', 'kapfay_credits.py', 'rec_objectif.py', 'kapfay_repartition.py', 'kapfay_encaissements.py', 'kapfay_bilan.py', 'kapfay_tableau.py', 'kapfay_themes.py', 'kapfay_chemins.py', 'kapfay_utilisateurs.py', 'kapfay_kapbot.py', 'kapfay_dynamique.py')
                    if os.path.exists(os.path.join(ICI, f)))


def version_lancee(port):
    try:
        with urllib.request.urlopen(f'http://127.0.0.1:{port}/version', timeout=1.5) as r:
            return r.read().decode(errors='ignore').strip()
    except Exception:
        return None                      # ancienne version sans /version


def arreter(port):
    """Arrête une ancienne instance de KapFay restée en mémoire."""
    import time
    try:
        req = urllib.request.Request(f'http://127.0.0.1:{port}/quitter', data=b'', method='POST')
        urllib.request.urlopen(req, timeout=2).read()
    except Exception:
        pass
    for _ in range(10):
        time.sleep(0.4)
        if not repond(port):
            return
    # pas de réponse à la demande d'arrêt : on arrête le processus qui occupe le port
    try:
        brut = subprocess.run(['netstat', '-ano', '-p', 'TCP'], stdout=subprocess.PIPE, stderr=subprocess.DEVNULL,
                              stdin=subprocess.DEVNULL, creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0)).stdout or b''
        sortie = brut.decode('cp850', errors='ignore')
        for ligne in sortie.splitlines():
            morceaux = ligne.split()
            if len(morceaux) >= 5 and morceaux[1].endswith(f':{port}') and 'LISTEN' in morceaux[3].upper():
                pid = morceaux[-1]
                if pid.isdigit() and int(pid) != os.getpid():
                    subprocess.run(['taskkill', '/PID', pid, '/F'], capture_output=True,
                                   creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
                    journal(f'Ancienne instance arrêtée (PID {pid})')
        time.sleep(0.8)
    except Exception as e:
        journal(f'Arrêt de l\'ancienne instance impossible : {e}')



def premier_plan(port):
    """Demande à l'instance qui tourne de ramener sa fenêtre native. False si elle n'en a pas."""
    try:
        req = urllib.request.Request(f'http://127.0.0.1:{port}/premier_plan', data=b'', method='POST')
        with urllib.request.urlopen(req, timeout=2) as r:
            return r.read().decode(errors='ignore').strip() == 'ok'
    except Exception:
        return False


def installer_pywebview_en_fond():
    """La fenêtre native sera disponible au prochain lancement."""
    if INSTALLE:
        return
    try:
        exe = sys.executable.replace('pythonw.exe', 'python.exe')
        subprocess.Popen([exe, '-m', 'pip', 'install', '--user', '-q', 'pywebview'],
                         creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0),
                         stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, stdin=subprocess.DEVNULL)
        journal('Installation de la fenêtre native (pywebview) lancée en arrière-plan')
    except Exception as e:
        journal(f'Installation de pywebview impossible : {e}')


def accueil_html():
    import base64
    try:
        with open(os.path.join(ICI, 'assets', 'kapfay.png'), 'rb') as f:
            img = 'data:image/png;base64,' + base64.b64encode(f.read()).decode()
    except Exception:
        img = ''
    return ('<!doctype html><html><head><meta charset="utf-8"><title>KapFay</title></head>'
            '<body style="margin:0;height:100vh;display:flex;align-items:center;justify-content:center;'
            'background:#102e38;font-family:Segoe UI,Arial,sans-serif;color:#e2eaed">'
            f'<div style="text-align:center"><img src="{img}" style="width:120px;height:120px;border-radius:22px">'
            '<p style="margin-top:22px;letter-spacing:.3em;font-size:13px;opacity:.85">DÉMARRAGE…</p></div></body></html>')


ICO = os.path.join(ICI, 'assets', 'kfay27.ico')


def icones_nettes(ico):
    """Icône nette dans la barre des tâches : on donne à Windows l'image à la taille exacte de l'écran
    (24 px à 100 %, 30 px à 125 %, 36 px à 150 %…) au lieu d'une image agrandie ou réduite."""
    try:
        import ctypes
        from ctypes import wintypes
        u = ctypes.windll.user32
        pid = os.getpid()
        trouve = []

        @ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
        def cb(h, _):
            p = wintypes.DWORD()
            u.GetWindowThreadProcessId(h, ctypes.byref(p))
            if p.value == pid and u.IsWindowVisible(h) and u.GetWindowTextLengthW(h) > 0:
                trouve.append(h)
            return True
        import time
        for _ in range(20):
            u.EnumWindows(cb, 0)
            if trouve:
                break
            time.sleep(0.25)
        if not trouve:
            return
        u.LoadImageW.restype = wintypes.HANDLE
        u.LoadImageW.argtypes = [wintypes.HINSTANCE, wintypes.LPCWSTR, wintypes.UINT, ctypes.c_int, ctypes.c_int, wintypes.UINT]
        u.SendMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
        for h in trouve:
            try:
                dpi = u.GetDpiForWindow(h) or 96
            except Exception:
                dpi = 96
            grand = round(24 * dpi / 96)      # taille d'une icône de la barre des tâches
            petit = round(16 * dpi / 96)
            hg = u.LoadImageW(None, ico, 1, grand, grand, 0x10)
            hp = u.LoadImageW(None, ico, 1, petit, petit, 0x10)
            if hg:
                u.SendMessageW(h, 0x80, 1, hg)   # WM_SETICON, ICON_BIG
            if hp:
                u.SendMessageW(h, 0x80, 0, hp)   # WM_SETICON, ICON_SMALL
    except Exception as e:
        journal(f'Icônes nettes : {e}')


def port_libre():
    return next((p for p in range(PORT, PORT + 5) if not port_ouvert(p)), None)


def fenetre_native():
    """Lance KapFay dans sa propre fenêtre. Renvoie False si c'est impossible (on passera au navigateur)."""
    try:
        import webview
    except ImportError:
        installer_pywebview_en_fond()
        return False
    import threading
    try:
        import ctypes   # barre des tâches : KapFay a sa propre identité (et donc son icône), pas celle de Python ou d'Edge
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID('KAP.KapFay')
    except Exception:
        pass
    port = port_libre()
    if port is None:
        return False
    try:      # fenêtre agrandie dès l'ouverture
        win = webview.create_window('KapFay', html=accueil_html(), width=1440, height=900, min_size=(1000, 650),
                                    text_select=True, background_color='#102E38', maximized=True)
    except TypeError:   # ancienne version de pywebview : on agrandit après l'ouverture
        win = webview.create_window('KapFay', html=accueil_html(), width=1440, height=900, min_size=(1000, 650),
                                    text_select=True, background_color='#102E38')
        try:
            win.events.shown += lambda: win.maximize()
        except Exception:
            pass
    etat = {'ok': False}

    def demarrer():
        try:
            import relance_app
            from werkzeug.serving import make_server
            srv = make_server('127.0.0.1', port, relance_app.app, threaded=True)
            threading.Thread(target=srv.serve_forever, daemon=True).start()

            def ramener():
                try:
                    win.restore()
                    win.show()
                    win.on_top = True
                    win.on_top = False
                except Exception:
                    pass
            relance_app.ETAT['premier_plan'] = ramener
            relance_app.ETAT['dernier_ping'] = __import__('time').time()
            relance_app.charger_en_fond()
            try:
                relance_app.installer_calamine_en_fond()
            except Exception:
                pass
            etat['ok'] = True
            journal(f'Fenêtre KapFay native ouverte (port {port})')
            win.load_url(f'http://127.0.0.1:{port}/')
            icones_nettes(ICO)
        except Exception:
            import traceback
            journal('Démarrage dans la fenêtre native impossible :\n' + traceback.format_exc())
            try:
                win.destroy()
            except Exception:
                pass

    try:
        webview.settings['ALLOW_DOWNLOADS'] = True
    except Exception:
        pass
    stockage = os.path.join(os.environ.get('LOCALAPPDATA', os.path.expanduser('~')), 'KapFay', 'fenetre_native')
    os.makedirs(stockage, exist_ok=True)
    try:
        webview.start(demarrer, gui='edgechromium', icon=ICO,
                      private_mode=False, storage_path=stockage)
    except Exception:
        import traceback
        journal('Fenêtre native indisponible (WebView2 ?) :\n' + traceback.format_exc())
        return False
    if etat['ok']:
        os._exit(0)          # fenêtre fermée : KapFay s'arrête
    return False


# 1. déjà lancé : même version -> on ramène sa fenêtre ; version périmée -> on la remplace
for p in range(PORT, PORT + 5):
    if repond(p):
        if version_lancee(p) == version_fichiers():
            if premier_plan(p):
                sys.exit(0)
            # instance lancée dans le navigateur : si la fenêtre native est disponible, on la remplace
            try:
                import importlib.util
                natif_dispo = sys.platform == 'win32' and importlib.util.find_spec('webview') is not None
            except Exception:
                natif_dispo = False
            if not natif_dispo:
                ouvrir(f'http://127.0.0.1:{p}')
                sys.exit(0)
            journal(f'Instance en mode navigateur sur le port {p} : passage à la fenêtre native')
            arreter(p)
            break
        journal(f'Instance périmée sur le port {p} : redémarrage avec la nouvelle version')
        arreter(p)

# 2. fenêtre KapFay native
if sys.platform == 'win32' and '--navigateur' not in sys.argv:
    try:
        fenetre_native()
    except Exception:
        import traceback
        journal(traceback.format_exc())

# 3. secours : fenêtre d'application Edge (ou Chrome) sur l'écran d'accueil, qui bascule sur l'outil dès qu'il est prêt
accueil = os.path.join(ICI, 'assets', 'demarrage.html').replace('\\', '/')
ouvrir('file:///' + accueil)

try:
    import relance_app
except ImportError as e:              # bibliothèque manquante : on l'installe puis on réessaie
    if INSTALLE:
        raise
    journal(f'Bibliothèque manquante ({e}) : installation')
    exe = sys.executable.replace('pythonw.exe', 'python.exe')
    subprocess.run([exe, '-m', 'pip', 'install', '--user', '-q', '-r', os.path.join(ICI, 'requirements.txt')],
                   creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
    import relance_app

try:
    relance_app.lancer_en_application(ouvrir=False)
except Exception:
    import traceback
    journal(traceback.format_exc())
