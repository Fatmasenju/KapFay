# -*- mode: python ; coding: utf-8 -*-
# Fabrication de KapFay.exe :  pyinstaller packaging/KapFay.spec --noconfirm
# Résultat : dist/KapFay/KapFay.exe + dist/KapFay/_internal (Python, bibliothèques ; le code est compilé dans l'exe).
import glob
import os

from PyInstaller.utils.hooks import collect_all

RACINE = os.path.abspath(os.path.join(SPECPATH, '..'))
MODULES_APP = sorted(os.path.splitext(os.path.basename(p))[0] for p in glob.glob(os.path.join(RACINE, '*.py')))

datas, binaries, caches = [], [], []
for paquet in ('webview', 'clr_loader', 'pythonnet', 'docx', 'pptx', 'python_calamine', 'openpyxl', 'flask', 'jinja2', 'werkzeug'):
    try:
        d, b, h = collect_all(paquet)
        datas += d
        binaries += b
        caches += h
    except Exception as e:
        print(f'collect_all({paquet}) : {e}')

# le code de KapFay est compilé DANS l'exe (aucun fichier .py lisible sur le PC) ; le lanceur kapfay.pyw
# devient le module kapfay_lanceur. Seuls les images (assets), les exemples et le numéro de version sont à côté.
import shutil
shutil.copyfile(os.path.join(RACINE, 'kapfay.pyw'), os.path.join(SPECPATH, 'kapfay_lanceur.py'))
for p in [os.path.join(RACINE, 'VERSION')]:
    datas.append((p, '.'))
for dossier in ('assets', 'exemples'):
    for p in glob.glob(os.path.join(RACINE, dossier, '**', '*'), recursive=True):
        if os.path.isfile(p):
            datas.append((p, os.path.relpath(os.path.dirname(p), RACINE)))

a = Analysis(
    [os.path.join(SPECPATH, 'kapfay_exe.py')],
    pathex=[RACINE, SPECPATH],
    binaries=binaries,
    datas=datas,
    hiddenimports=caches + MODULES_APP + ['kapfay_lanceur'],
    excludes=['tkinter', 'matplotlib', 'IPython', 'pytest', 'PyQt5', 'PyQt6', 'PySide6', 'pkg_resources', 'setuptools', 'scipy', 'torch', 'sklearn', 'notebook'],
    noarchive=False,
)
pyz = PYZ(a.pure)
exe = EXE(
    pyz, a.scripts, [],
    exclude_binaries=True,
    name='KapFay',
    icon=os.path.join(RACINE, 'assets', 'kfay27.ico'),
    console=False,
    version=os.path.join(SPECPATH, 'version_info.txt') if os.path.exists(os.path.join(SPECPATH, 'version_info.txt')) else None,
)
coll = COLLECT(exe, a.binaries, a.datas, name='KapFay')
