# -*- mode: python ; coding: utf-8 -*-
# Fabrication de KapFay.exe :  pyinstaller packaging/KapFay.spec --noconfirm
# Résultat : dist/KapFay/KapFay.exe + dist/KapFay/_internal (Python, bibliothèques, et le code dans _internal/app).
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

# le code de KapFay est copié tel quel (fichiers .py lisibles) dans _internal/app
for p in glob.glob(os.path.join(RACINE, '*.py')) + [os.path.join(RACINE, 'kapfay.pyw'), os.path.join(RACINE, 'requirements.txt'), os.path.join(RACINE, 'VERSION')]:
    datas.append((p, 'app'))
for dossier in ('assets', 'exemples'):
    for p in glob.glob(os.path.join(RACINE, dossier, '**', '*'), recursive=True):
        if os.path.isfile(p):
            datas.append((p, os.path.join('app', os.path.relpath(os.path.dirname(p), RACINE))))

a = Analysis(
    [os.path.join(SPECPATH, 'kapfay_exe.py')],
    pathex=[RACINE],
    binaries=binaries,
    datas=datas,
    hiddenimports=caches + MODULES_APP,          # analysés pour embarquer toutes leurs bibliothèques…
    excludes=['tkinter', 'matplotlib', 'IPython', 'pytest', 'PyQt5', 'PyQt6', 'PySide6', 'pkg_resources', 'setuptools', 'scipy', 'torch', 'sklearn', 'notebook'],
    noarchive=False,
)
a.pure = [x for x in a.pure if x[0] not in MODULES_APP]   # …mais le code de KapFay reste en .py dans app/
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
