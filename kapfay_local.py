# -*- coding: utf-8 -*-
"""Paramètres propres au cabinet, gardés hors du code.

Le fichier recouvrement/parametres_locaux.json (jamais publié) contient par exemple :
    {"recouvreuses": ["AMINATA", "AWA"], "destinataire_rapports": "la direction"}
S'il est absent, les recouvreuses sont lues dans recouvrement/parametres_recouvrement.xlsx (onglet Répartition).
"""
import json
import os

from kapfay_chemins import ICI, CODE  # ICI = dossier de travail (données), CODE = fichiers de l'application
FICHIER = os.path.join(ICI, 'recouvrement', 'parametres_locaux.json')


def _lire():
    try:
        with open(FICHIER, encoding='utf-8') as h:
            return json.load(h) or {}
    except Exception:
        return {}


def _depuis_parametres():
    try:
        import pandas as pd
        r = pd.read_excel(os.path.join(ICI, 'recouvrement', 'parametres_recouvrement.xlsx'), sheet_name='Répartition', dtype=str)
        v = r['Responsable (PIC)'].dropna().str.strip().str.upper()
        return [x for x in dict.fromkeys(v) if x and x != 'NON AFFECTÉ']
    except Exception:
        return []


P = _lire()
RECOUVREUSES = [str(x).strip().upper() for x in P.get('recouvreuses', []) if str(x).strip()] or _depuis_parametres()
DESTINATAIRE = str(P.get('destinataire_rapports') or 'la direction')
