# -*- coding: utf-8 -*-
"""Où sont le code et les données de KapFay.

CODE : le dossier des fichiers .py et des images (assets). Remplacé à chaque mise à jour de l'application.
ICI  : le DOSSIER DE TRAVAIL, avec les données du cabinet (donnees/, recouvrement/, modeles/, sorties/,
       config.json, fichier des moratoires…). Il n'est jamais touché par l'installation ni la désinstallation.

Règles, dans l'ordre :
  1. variable d'environnement KAPFAY_DOSSIER ;
  2. le code est lui-même dans un dossier de travail (il contient recouvrement/ ou config.json) :
     c'est l'installation historique dans OneDrive (…\\COURRIER\\outil_relances), rien ne change ;
  3. le dossier choisi la dernière fois, noté dans %APPDATA%\\KapFay\\emplacement.json ;
  4. un dossier de travail existant trouvé dans OneDrive (…\\Bureau\\COURRIER\\outil_relances) ;
  5. sinon Documents\\KapFay, créé vide (première installation sur un nouveau PC).
"""
import glob
import json
import os
import sys

CODE = os.path.dirname(os.path.abspath(__file__))
_PROFIL = os.environ.get('APPDATA') or os.path.join(os.path.expanduser('~'), '.kapfay')
EMPLACEMENT = os.path.join(_PROFIL, 'KapFay', 'emplacement.json')


def _est_dossier_travail(d):
    return bool(d) and os.path.isdir(d) and (os.path.isdir(os.path.join(d, 'recouvrement')) or os.path.isfile(os.path.join(d, 'config.json')))


def _candidats_onedrive():
    h = os.path.expanduser('~')
    motifs = [os.path.join(h, 'OneDrive*', b, 'COURRIER', 'outil_relances') for b in ('Bureau', 'Desktop')]
    motifs += [os.path.join(h, b, 'COURRIER', 'outil_relances') for b in ('Bureau', 'Desktop')]
    for m in motifs:
        for d in sorted(glob.glob(m)):
            if _est_dossier_travail(d):
                yield d


def _noter(d):
    try:
        os.makedirs(os.path.dirname(EMPLACEMENT), exist_ok=True)
        with open(EMPLACEMENT, 'w', encoding='utf-8') as h:
            json.dump({'dossier': d}, h, ensure_ascii=False)
    except Exception:
        pass


def dossier_travail():
    d = os.environ.get('KAPFAY_DOSSIER')
    if d and os.path.isdir(d):
        return os.path.abspath(d)
    if _est_dossier_travail(CODE):
        return CODE
    try:
        with open(EMPLACEMENT, encoding='utf-8') as h:
            d = json.load(h).get('dossier')
        if d and os.path.isdir(d):
            return d
    except Exception:
        pass
    for d in _candidats_onedrive():
        _noter(d)
        return d
    d = os.path.join(os.path.expanduser('~'), 'Documents', 'KapFay')
    _noter(d)
    return d


def changer_dossier(d):
    """Choisir un autre dossier de travail (pris en compte au prochain démarrage)."""
    _noter(os.path.abspath(d))


def preparer(d):
    """Crée les sous-dossiers attendus et, sur un nouveau PC, les fichiers d'exemple."""
    for s in ('donnees', 'recouvrement', os.path.join('recouvrement', 'ouverture'), os.path.join('recouvrement', 'historique'),
              os.path.join('recouvrement', 'sorties'), 'modeles', 'sorties'):
        try:
            os.makedirs(os.path.join(d, s), exist_ok=True)
        except Exception:
            pass
    if d != CODE:
        import shutil
        for src, dst in (('config.exemple.json', 'config.json'), ('parametres_locaux.exemple.json', os.path.join('recouvrement', 'parametres_locaux.json'))):
            s_, d_ = os.path.join(CODE, 'exemples', src), os.path.join(d, dst)
            if os.path.isfile(s_) and not os.path.exists(d_):
                try:
                    shutil.copy2(s_, d_)
                except Exception:
                    pass


ICI = dossier_travail()
preparer(ICI)
EST_INSTALLE = bool(getattr(sys, 'frozen', False))
