# -*- coding: utf-8 -*-
"""Moteur de l'outil de relances KAP :
- lecture des extracts Guindy (factures, notes d'honoraires, lignes de prestations, tiers)
- lecture du fichier de suivi des courriers déjà envoyés
- calcul de la suggestion de courrier pour chaque client
- génération des courriers Word (et PDF si LibreOffice est installé)
"""
import copy
import datetime as dt
import glob
import json
import os
import sys
import re
import shutil
import subprocess
import unicodedata
import zipfile

import pandas as pd
from docx import Document

import docx_outils as dx

from kapfay_chemins import ICI, CODE  # ICI = dossier de travail (données), CODE = fichiers de l'application
DOSSIER_DONNEES = os.path.join(ICI, 'donnees')
DOSSIER_MODELES = os.path.join(ICI, 'modeles')
DOSSIER_SORTIES = os.path.join(ICI, 'sorties')
FICHIER_CONFIG = os.path.join(ICI, 'config.json')

NIVEAUX = {
    1: 'Rappel n°1',
    2: 'Rappel n°2',
    3: 'Suspension des prestations',
    4: 'Mise en demeure avant résiliation',
    5: 'Notification de résiliation',
}

# Modèles par niveau : (clé, libellé, fichier, pour quel type de client)
# « nouveaux » : les 5 courriers N1 à N5 (en attente de validation)
# « anciens »  : les courriers en usage avant (4 niveaux, avec / sans contrat), utilisables en attendant
MODELES_NOUVEAUX = {
    1: [('N1', 'Rappel n°1', 'N1.docx', 'tous')],
    2: [('N2', 'Rappel n°2', 'N2.docx', 'tous')],
    3: [('N3', 'Notification de suspension des prestations', 'N3.docx', 'tous')],
    4: [('N4', 'Mise en demeure avant résiliation', 'N4.docx', 'tous')],
    5: [('N5', 'Notification de résiliation', 'N5.docx', 'tous')],
}
MODELES_ANCIENS = {
    1: [('A1', 'Rappel n°1 (ancien format)', 'N1_ancien.docx', 'tous')],
    2: [('A2C', 'Rappel n°2 – client avec contrat (ancien format)', 'N2_contrat.docx', 'contrat'),
        ('A2S', 'Rappel n°2 – client sans contrat (ancien format)', 'N2_sans_contrat.docx', 'sans')],
    3: [('A3P', 'Suspension des prestations – avec contrat (ancien format)', 'N3_contrat_prestations.docx', 'contrat'),
        ('A3C', 'Suspension de collaboration – avec contrat (ancien format)', 'N3_contrat_collaboration.docx', 'contrat'),
        ('A3S', 'Suspension – client sans contrat (ancien format)', 'N3_sans_contrat.docx', 'sans')],
    4: [('A4C', 'Résiliation et mise en demeure – avec contrat (ancien format)', 'N4_contrat.docx', 'contrat'),
        ('A4S', 'Résiliation et mise en demeure – sans contrat (ancien format)', 'N4_sans_contrat.docx', 'sans')],
}
NIVEAUX_NOUVEAUX = dict(NIVEAUX)
NIVEAUX_ANCIENS = {
    1: 'Rappel n°1',
    2: 'Rappel n°2',
    3: 'Suspension des prestations',
    4: 'Résiliation et mise en demeure',
}

# Comment chaque courrier est cité dans l'historique des courriers suivants
NOMS_HISTORIQUE_NOUVEAUX = {1: 'le premier rappel', 2: 'le deuxième rappel', 3: 'la notification de suspension des prestations',
                            4: 'la mise en demeure avant résiliation', 5: 'la notification de résiliation'}
NOMS_HISTORIQUE_ANCIENS = {1: 'le premier rappel', 2: 'le deuxième rappel', 3: 'la notification de suspension',
                           4: 'la notification de résiliation', 5: 'la notification de résiliation'}

# Jeu en service (rempli par appliquer_format, appelé à chaque lecture de config.json)
MODELES = {k: list(v) for k, v in MODELES_NOUVEAUX.items()}
NOMS_HISTORIQUE = dict(NOMS_HISTORIQUE_NOUVEAUX)


def format_courriers(cfg):
    return 'anciens' if str((cfg or {}).get('format_courriers', '')).lower() == 'anciens' else 'nouveaux'


def niveau_max(cfg):
    return 4 if format_courriers(cfg) == 'anciens' else 5


def appliquer_format(cfg):
    """Met en service les anciens ou les nouveaux courriers (mêmes dictionnaires, modifiés sur place)."""
    anc = format_courriers(cfg) == 'anciens'
    for dst, src in ((NIVEAUX, NIVEAUX_ANCIENS if anc else NIVEAUX_NOUVEAUX),
                     (MODELES, MODELES_ANCIENS if anc else MODELES_NOUVEAUX),
                     (NOMS_HISTORIQUE, NOMS_HISTORIQUE_ANCIENS if anc else NOMS_HISTORIQUE_NOUVEAUX)):
        dst.clear()
        dst.update({k: (list(v) if isinstance(v, list) else v) for k, v in src.items()})


CONFIG_DEFAUT = {
    "responsable_par_defaut": "",          # ex. "AMINATA" pour n'afficher que son portefeuille
    "montant_minimum": 10000,              # en dessous : pas de relance
    "age_minimum_jours": 30,               # âge de la plus vieille pièce impayée pour un 1er rappel
    "attente_apres_niveau": {"1": 15, "2": 15, "3": 15, "4": 15},  # jours avant le niveau suivant
    "relance_reprise_jours": 120,          # dernier courrier plus vieux que ça : on repart au rappel 1
    "delai_paiement_n3_jours": 8,          # pour « Si, après le ... » du niveau 3
    "delai_n3_pour_n4_jours": 15,          # durée de la suspension (courrier 3), citée dans le courrier 4
    "delai_n4_pour_n5_jours": 15,          # délai de la mise en demeure (courrier 4), cité dans le courrier 5
    "inclure_notes_honoraires": True,
    "inclure_nh_partiellement_payees": False,
    "entites_exclues": ["KAP CONSEIL"],
    "clients_exclus": [],                  # codes clients (litiges, échéanciers...)
    "clients_sans_contrat": [],            # codes clients à traiter avec les modèles « sans contrat »
    "modele_n3_contrat": "N3_contrat_prestations",
    "format_courriers": "nouveaux",        # « anciens » : courriers en usage avant, en attendant la validation des nouveaux
    "declarations_niveau3": "",            # texte ajouté « (y compris les déclarations de ...) »
    "numerotation_auto": False,            # False : référence laissée « KE-___/AAAA »
    "generer_pdf": False,
    "fichier_suivi": "",                   # chemin du vrai fichier de suivi (ajout automatique des lots)
    "ouvrir_dossier_auto": True,
    "ajout_auto_suivi": False,             # False : le fichier de suivi fait foi, KapFay n'y écrit rien tout seul
}


# ======================================================================== journal
FICHIER_JOURNAL = os.path.join(ICI, 'kapfay.log')


def journaliser(texte):
    try:
        if os.path.exists(FICHIER_JOURNAL) and os.path.getsize(FICHIER_JOURNAL) > 2_000_000:
            os.replace(FICHIER_JOURNAL, FICHIER_JOURNAL + '.1')
        with open(FICHIER_JOURNAL, 'a', encoding='utf-8') as f:
            f.write(f"{dt.datetime.now():%Y-%m-%d %H:%M:%S} {texte}\n")
    except Exception:
        pass


# ======================================================================== config
def charger_config():
    cfg = json.loads(json.dumps(CONFIG_DEFAUT))
    if os.path.exists(FICHIER_CONFIG):
        try:
            with open(FICHIER_CONFIG, encoding='utf-8') as f:
                cfg.update(json.load(f))
        except Exception:
            pass
    appliquer_format(cfg)
    return cfg


def sauver_config(cfg):
    with open(FICHIER_CONFIG, 'w', encoding='utf-8') as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)


# ======================================================================== outils
def sans_accents(s):
    s = unicodedata.normalize('NFKD', str(s))
    return ''.join(c for c in s if not unicodedata.combining(c)).lower().strip()


def fcfa(x):
    try:
        return f"{int(round(float(x))):,}".replace(',', '\u00a0')
    except Exception:
        return ''


def date_fr(d):
    return d.strftime('%d/%m/%Y') if isinstance(d, (dt.date, pd.Timestamp)) and not pd.isna(d) else ''


def nom_fichier(s):
    s = unicodedata.normalize('NFKD', str(s)).encode('ascii', 'ignore').decode()
    s = re.sub(r'[^A-Za-z0-9]+', '_', s).strip('_')
    return s[:60] or 'client'


def nature_courte(txt, maxi=90):
    """Libellé lisible dans le tableau : sans les parenthèses réglementaires, tronqué."""
    morceaux = []
    for m in str(txt).split(' / '):
        m = re.sub(r'\s*\([^)]*\)', '', m).strip(' -')
        m = re.sub(r'\s+', ' ', m)
        if m and m not in morceaux:
            morceaux.append(m)
    s = ' / '.join(morceaux)
    return s if len(s) <= maxi else s[:maxi - 1].rstrip() + '…'


try:
    import python_calamine  # noqa: F401  lecteur Excel ~6x plus rapide
    MOTEUR_EXCEL = 'calamine'
except Exception:
    MOTEUR_EXCEL = None


def lire_excel(chemin, **kw):
    if MOTEUR_EXCEL:
        try:
            return pd.read_excel(chemin, engine=MOTEUR_EXCEL, **kw)
        except Exception:
            pass
    return pd.read_excel(chemin, **kw)


def avec_entete(brut, test):
    """Transforme une feuille lue sans en-tête : la première ligne qui passe le test devient l'en-tête."""
    ligne = None
    for i in range(min(20, len(brut))):
        if test([sans_accents(v) for v in brut.iloc[i].tolist()]):
            ligne = i
            break
    if ligne is None:
        return None
    cols, vus = [], {}
    for j, c in enumerate(brut.iloc[ligne].tolist()):
        c = f'Unnamed: {j}' if pd.isna(c) or str(c).strip() == '' else str(c).strip()
        if c in vus:
            vus[c] += 1
            c = f'{c}.{vus[c]}'
        else:
            vus[c] = 0
        cols.append(c)
    df = brut.iloc[ligne + 1:].reset_index(drop=True)
    df.columns = cols
    return df.dropna(how='all')


def lire_extract_guindy(chemin):
    """Les extracts Guindy ont un titre puis l'en-tête « Code » quelques lignes plus bas."""
    brut = lire_excel(chemin, header=None)
    df = avec_entete(brut, lambda vals: bool(vals) and vals[0] == 'code')
    if df is None:
        df = brut.copy()
        df.columns = [str(c).strip() for c in brut.iloc[0]]
        df = df.iloc[1:]
    return df.infer_objects()


def colonne(df, *noms):
    """Trouve une colonne par son nom, sans tenir compte des accents/majuscules."""
    idx = {sans_accents(c): c for c in df.columns}
    for n in noms:
        if sans_accents(n) in idx:
            return idx[sans_accents(n)]
    for n in noms:
        for k, c in idx.items():
            if sans_accents(n) in k:
                return c
    return None


def to_date(serie):
    return pd.to_datetime(serie, format='%d/%m/%Y', errors='coerce').fillna(
        pd.to_datetime(serie, errors='coerce', dayfirst=True))


# ======================================================================== fichiers
TYPES_FICHIERS = {
    'factures': 'Liste des factures (factures_XX.xlsx)',
    'nh': "Notes d'honoraires (prestationnotehonoraires_XX.xlsx)",
    'nh_soldes': "Liste des notes d'honoraires (notehonoraires_XX.xlsx) — reste dû exact des NH partiellement payées",
    'lignes': 'Lignes de prestations (prestationventeservices_XX.xlsx)',
    'tiers': 'Liste des tiers (tiers.xlsx)',
    'suivi': 'Suivi des courriers de relance (Suivi_Letter_Relance.xlsx)',
    'reglements': 'Règlements (reglements_XX.xlsx) — rapports, KPI et efficacité des relances',
    'paiements': 'Paiements factures et NH (paiementfactures.xlsx) — facultatif, plus précis pour les NH',
    'devis': 'Devis (devis_all_XX.xlsx) — module PV AGO / AGE',
    'debours': "Journal des débours (debours_XX.xlsx) — module PV AGO / AGE, droits d'enregistrement",
    'caisse': 'Entrées / sorties caisse (entreesortiecaisses.xlsx) — module PV AGO / AGE, facultatif',
    'mails': 'Envoi des factures par mail (detailtransactionmails_XX.xlsx) — page Envoi des factures',
    'credits': 'Lignes de crédit (lignecredits_XX.xlsx) — crédits clients non imputés, pour nuancer le dû',
}


def type_de_fichier(nom):
    """Reconnaît les extracts Guindy et le fichier de suivi d'après leur nom
    (ex. « factures (87).xlsx », « prestationventeservices - 2026-11-18T....xlsx »)."""
    n = sans_accents(os.path.basename(nom))
    n = re.sub(r'^[0-9a-f]{8}-', '', n)            # préfixe ajouté par certains envois
    if not re.search(r'\.xls[xm]?$', n) or n.startswith('~$'):
        return None
    n2 = n.replace('_', ' ')
    if 'suivi letter relance' in n2 or 'suivi lettre relance' in n2 or n2.startswith('suivi letter'):
        return 'suivi'
    if n.startswith('prestationnotehonoraires'):
        return 'nh'
    if n.startswith('notehonoraires') or n.startswith('note honoraires') or n.startswith('notes honoraires'):
        return 'nh_soldes'
    if n.startswith('prestationventeservices'):
        return 'lignes'
    date_ = r'( ?\(\d{4}-\d{2}-\d{2}[^)]*\))?'           # copie datée gardée par KapFay, ex. « factures (2026-12-14 14h50).xlsx »
    if re.match(r'tiers[ _-]?(\(\d+\)|\d+)?' + date_ + r'\.xls', n):
        return 'tiers'
    if re.match(r'factures[ _-]?(\(\d+\)|\d+)?' + date_ + r'\.xls', n):
        return 'factures'
    if n.startswith('reglements') or n.startswith('règlements'):
        return 'reglements'
    if n.startswith('paiementfactures') or n.startswith('paiements factures'):
        return 'paiements'
    if n.startswith('devis'):
        return 'devis'
    if n.startswith('debours'):
        return 'debours'
    if n.startswith('lignecredit') or n.startswith('ligne credit') or n.startswith('lignes credit') or n.startswith('lignes de credit'):
        return 'credits'
    if (n.startswith('detailtransactionmail') or n.startswith('detail transaction mail')) and ' - ' not in n:
        return 'mails'
    if n.startswith('entreesortiecaisse') or n.startswith('entree sortie caisse') or n.startswith('entrees sorties caisse'):
        return 'caisse'
    return None


def dossiers_sources(cfg=None):
    """Les extracts sont lus UNIQUEMENT dans le dossier donnees/ de l'outil."""
    return [DOSSIER_DONNEES]


_CACHE_MAILS = {}


def _date_mails(f):
    """Date écrite dans l'extract « Detail Transaction Mails » (ligne « Date: jj-mm-aaaa »), sinon date du fichier."""
    k = (f, os.path.getmtime(f))
    if k not in _CACHE_MAILS:
        d = None
        try:
            import openpyxl
            wb = openpyxl.load_workbook(f, read_only=True)
            for row in wb.worksheets[0].iter_rows(min_row=1, max_row=4, max_col=1, values_only=True):
                mm = re.search(r'(\d{2})-(\d{2})-(\d{4})', str(row[0] or ''))
                if mm:
                    d = (int(mm.group(3)), int(mm.group(2)), int(mm.group(1)))
                    break
            wb.close()
        except Exception:
            pass
        _CACHE_MAILS[k] = (d or (0, 0, 0), os.path.getmtime(f))
    return _CACHE_MAILS[k]


def fichiers_donnees(cfg=None):
    """Le fichier le plus récent de chaque type (et toutes les versions des lignes de prestations)."""
    cfg = cfg or charger_config()
    os.makedirs(DOSSIER_DONNEES, exist_ok=True)
    trouves, lignes = {}, []
    for d in dossiers_sources(cfg):
        try:
            noms = os.listdir(d)
        except OSError:
            continue
        for nom in noms:
            f = os.path.join(d, nom)
            t = type_de_fichier(nom)
            if not t or not os.path.isfile(f):
                continue
            if t == 'lignes':
                lignes.append(f)
            if t == 'mails':                                   # extract des mails : le plus récent d'après sa date interne
                if t not in trouves or _date_mails(f) > _date_mails(trouves[t]):
                    trouves[t] = f
                continue
            if t not in trouves or os.path.getmtime(f) > os.path.getmtime(trouves[t]):
                trouves[t] = f
    if cfg.get('fichier_suivi') and os.path.isfile(cfg['fichier_suivi']):
        trouves['suivi'] = cfg['fichier_suivi']      # seul fichier autorisé hors de donnees/ : ton vrai suivi
    trouves['_lignes_toutes'] = sorted(lignes, key=os.path.getmtime)[-15:]
    return trouves


def signature_fichiers(fichiers, cfg):
    sig = []
    for k, v in sorted(fichiers.items()):
        for f in (v if isinstance(v, list) else [v]):
            try:
                sig.append((k, f, os.path.getmtime(f), os.path.getsize(f)))
            except OSError:
                pass
    version = [os.path.getmtime(os.path.join(CODE, f)) for f in ('moteur.py', 'docx_outils.py') if os.path.exists(os.path.join(CODE, f))]
    return json.dumps([sig, cfg, version, 4], sort_keys=True, default=str)


DOSSIER_CACHE = os.path.join(os.environ.get('LOCALAPPDATA', ICI), 'KapFay')


def charger_donnees(cfg):
    """Charge les données ; réutilise le cache si aucun fichier n'a changé (démarrage quasi instantané)."""
    import hashlib
    import pickle
    fichiers = fichiers_donnees(cfg)
    code = os.path.abspath(__file__)   # le cache est aussi invalidé quand le moteur change
    if not os.path.isfile(code):       # version installée : le code est dans KapFay.exe
        code = sys.executable
    cle = hashlib.md5((signature_fichiers(fichiers, cfg) + f'|{os.path.getmtime(code)}|{os.path.getsize(code)}').encode()).hexdigest()
    cache = os.path.join(DOSSIER_CACHE, 'cache_donnees.pkl')
    try:
        with open(cache, 'rb') as f:
            c, d = pickle.load(f)
        if c == cle:
            d.depuis_cache = True
            return d
    except Exception:
        pass
    d = Donnees(fichiers).charger(cfg)
    if not d.erreurs:
        try:
            os.makedirs(DOSSIER_CACHE, exist_ok=True)
            with open(cache, 'wb') as f:
                pickle.dump((cle, d), f)
        except Exception:
            pass
    return d


# ======================================================================== chargement
class Donnees:
    def __init__(self, fichiers=None):
        self.erreurs = []
        self.avertissements = []
        self.depuis_cache = False
        self.fichiers = fichiers if fichiers is not None else fichiers_donnees()
        self.pieces = pd.DataFrame()
        self.clients = {}
        self.historique = pd.DataFrame()
        self.dernier_numero = 0
        self.charge_le = dt.datetime.now()

    # ------------------------------------------------------------------
    def charger(self, cfg):
        if 'factures' not in self.fichiers:
            self.erreurs.append("Il manque l'extract des factures (factures_XX.xlsx) dans le dossier donnees.")
            return self
        aujourd_hui = pd.Timestamp(dt.date.today())

        # --- libellés des factures (lignes de prestations)
        libelles = {}
        for chemin in self.fichiers.get('_lignes_toutes') or ([self.fichiers['lignes']] if 'lignes' in self.fichiers else []):
            try:
                li = lire_extract_guindy(chemin)
                c_code, c_lib = colonne(li, 'Code'), colonne(li, 'Libellé')
                if c_code and c_lib:
                    g = li.dropna(subset=[c_lib]).groupby(c_code)[c_lib]
                    libelles.update(g.apply(lambda s: ' / '.join(dict.fromkeys(str(x).strip() for x in s))).to_dict())
            except Exception as e:
                self.avertissements.append(f"Lignes de prestations illisibles ({os.path.basename(chemin)}) : {e}")

        # --- factures
        fa = lire_extract_guindy(self.fichiers['factures'])
        c = {k: colonne(fa, *v) for k, v in {
            'code': ['Code'], 'date': ['Date'], 'contrat': ['Contrat'], 'entite': ['Entité'],
            'modalite': ['Modalité De Facturation'], 'code_client': ['Code Client'], 'client': ['Client'],
            'montant': ['Montant'], 'reduction': ['Réduction'], 'paye': ['Montant Déjà Payé'],
            'restant': ['Restant'], 'etat': ['Etat Paiement']}.items()}
        fa = fa[fa[c['code']].notna()]
        contrats = fa.groupby(c['code_client'])[c['contrat']].apply(
            lambda s: sorted({str(x) for x in s if str(x).strip() not in ('--', 'nan', '')}))
        self.contrats = contrats.to_dict()
        fa = fa[~fa[c['code']].astype(str).str.startswith('FACT-AVR')]
        fa = fa[pd.to_numeric(fa[c['restant']], errors='coerce').fillna(0) > 0]
        pieces = pd.DataFrame({
            'type': 'Facture',
            'numero': fa[c['code']].astype(str),
            'date': to_date(fa[c['date']]),
            'entite': fa[c['entite']].astype(str).str.strip(),
            'code_client': fa[c['code_client']].astype(str).str.strip(),
            'client': fa[c['client']].astype(str).str.strip(),
            'ttc': pd.to_numeric(fa[c['montant']], errors='coerce').fillna(0)
                   - pd.to_numeric(fa[c['reduction']], errors='coerce').fillna(0) if c['reduction'] else
                   pd.to_numeric(fa[c['montant']], errors='coerce').fillna(0),
            'regle': pd.to_numeric(fa[c['paye']], errors='coerce').fillna(0),
            'solde': pd.to_numeric(fa[c['restant']], errors='coerce').fillna(0),
            'etat': fa[c['etat']].astype(str),
            'modalite': fa[c['modalite']].astype(str) if c['modalite'] else '',
        })
        pieces['nature'] = pieces['numero'].map(libelles).fillna('')
        pieces.loc[pieces.nature == '', 'nature'] = 'Honoraires ' + pieces['modalite'].replace('--', '').str.lower()
        self.nh_partielles = pd.DataFrame()

        # --- notes d'honoraires non payées
        if cfg.get('inclure_notes_honoraires') and 'nh' in self.fichiers:
            nh = lire_extract_guindy(self.fichiers['nh'])
            n = {k: colonne(nh, *v) for k, v in {
                'code': ['Code'], 'date': ['Date'], 'entite': ['Entité'], 'code_client': ['Code Client'],
                'client': ['Client'], 'lib': ['Libellé'], 'ttc': ['TOTAL TTC'], 'etat': ['État Paiement', 'Etat Paiement']}.items()}
            nh = nh[nh[n['code']].notna()]
            nh['_etat'] = nh[n['etat']].astype(str).map(sans_accents)
            etats_ok = ['non paye'] + (['partiellement paye'] if cfg.get('inclure_nh_partiellement_payees') else [])
            self.nh_partielles = nh[nh._etat == 'partiellement paye']
            # liste simple des NH (colonne « Restant ») : reste dû exact, y compris pour les NH partiellement payées
            restants = {}
            if 'nh_soldes' in self.fichiers:
                try:
                    ns = lire_extract_guindy(self.fichiers['nh_soldes'])
                    c_code, c_rest = colonne(ns, 'Code'), colonne(ns, 'Restant')
                    if c_code and c_rest:
                        restants = dict(zip(ns[c_code].astype(str).str.strip(), pd.to_numeric(ns[c_rest], errors='coerce').fillna(0)))
                        etats_ok = ['non paye', 'partiellement paye']
                except Exception as ex:
                    self.avertissements.append(f"Liste des notes d'honoraires illisible : {ex}")
            nh = nh[nh._etat.isin(etats_ok)]
            g = nh.groupby(n['code'])
            nhp = pd.DataFrame({
                'type': "Note d'honoraires",
                'numero': list(g.groups.keys()),
                'date': to_date(g[n['date']].first()).values,
                'entite': g[n['entite']].first().astype(str).str.strip().values,
                'code_client': g[n['code_client']].first().astype(str).str.strip().values,
                'client': g[n['client']].first().astype(str).str.strip().values,
                'ttc': g[n['ttc']].sum().values,
                'regle': 0,
                'solde': g[n['ttc']].sum().values,
                'etat': g[n['etat']].first().astype(str).values,
                'modalite': '',
                'nature': g[n['lib']].apply(lambda s: ' / '.join(dict.fromkeys(str(x).strip() for x in s))).values,
            })
            if restants:
                r_ = nhp.numero.astype(str).str.strip().map(restants)
                connu = r_.notna()
                nhp.loc[connu, 'solde'] = r_[connu].clip(lower=0)
                nhp.loc[connu, 'regle'] = (nhp.loc[connu, 'ttc'] - nhp.loc[connu, 'solde']).clip(lower=0)
                nhp = nhp[nhp.solde > 0.5]
            pieces = pd.concat([pieces, nhp], ignore_index=True)

        excl_ent = {sans_accents(e) for e in cfg.get('entites_exclues', [])}
        pieces = pieces[~pieces.entite.map(sans_accents).isin(excl_ent)]
        pieces['age'] = (aujourd_hui - pieces['date']).dt.days
        self.pieces = pieces.sort_values(['code_client', 'date']).reset_index(drop=True)

        # --- tiers (adresse, email)
        info = {}
        if 'tiers' in self.fichiers:
            ti = lire_extract_guindy(self.fichiers['tiers'])
            for _, r in ti.iterrows():
                code = str(r.get(colonne(ti, 'Code'), '')).strip()
                if code:
                    info[code] = {
                        'nom': self._s(r, ti, 'Nom'), 'adresse': self._s(r, ti, 'Adresse'),
                        'email': self._s(r, ti, 'Email'), 'telephone': self._s(r, ti, 'Téléphone'),
                        'responsable': ''}
        # --- suivi : feuille clients (responsable) + historique
        self._charger_suivi(info)
        self.info = info
        self._construire_clients(cfg)
        return self

    @staticmethod
    def _s(r, df, nom):
        c = colonne(df, nom)
        v = r.get(c, '') if c else ''
        return '' if pd.isna(v) else str(v).strip()

    # ------------------------------------------------------------------
    def _charger_suivi(self, info):
        hist = pd.DataFrame(columns=['code_client', 'niveau', 'date_prep', 'date_envoi', 'ref', 'retour', 'commentaire', 'personne'])
        if 'suivi' not in self.fichiers:
            self.avertissements.append("Pas de fichier de suivi des courriers : tous les clients partent du rappel n°1.")
            self.historique = hist
            return
        feuilles = lire_excel(self.fichiers['suivi'], sheet_name=None, header=None)
        for feuille, brut in feuilles.items():
            df = avec_entete(brut, lambda vals: any('code' in v for v in vals))
            if df is None:
                continue
            c_type = colonne(df, 'TYPE DE RELANCE')
            if c_type:   # feuille historique
                c_code = colonne(df, 'CODE CLIENT')
                c_prep = colonne(df, 'DATE DE PREPARER', 'DATE DE PREPARATION')
                c_env = colonne(df, 'DATE DE ENVOYER', "DATE D'ENVOI")
                c_ref = colonne(df, 'No de letter', 'No de lettre', 'REFERENCE')
                c_ret = colonne(df, 'RETOURN Courriel', 'RETOUR')
                c_pers = colonne(df, 'PERSON EN CHARGE', 'PERSONNE EN CHARGE')
                autres = [x for x in df.columns if x.startswith('Unnamed')]
                c_n = colonne(df, 'N°')
                if c_n:
                    nums = pd.to_numeric(df[c_n], errors='coerce').tolist()
                    for i in range(len(nums)):
                        if pd.isna(nums[i]) and i > 0 and not pd.isna(nums[i - 1]):
                            nums[i] = nums[i - 1] + 1
                        elif pd.isna(nums[i]) and i == 0:
                            nums[i] = 1
                    df['_n'] = nums
                    if c_ref and c_prep:
                        dp = pd.to_datetime(df[c_prep], errors='coerce', dayfirst=True)
                        calc = [f"KE-{int(n):03d}/{d.year}" if not pd.isna(n) and not pd.isna(d) else ''
                                for n, d in zip(df['_n'], dp)]
                        vide = df[c_ref].isna() | (df[c_ref].astype(str).str.strip().isin(['', 'nan']))
                        df[c_ref] = df[c_ref].where(~vide, pd.Series(calc, index=df.index))
                d = pd.DataFrame({
                    'code_client': df[c_code].astype(str).str.strip(),
                    'niveau': pd.to_numeric(df[c_type], errors='coerce'),
                    'date_prep': pd.to_datetime(df[c_prep], errors='coerce', dayfirst=True) if c_prep else pd.NaT,
                    'date_envoi': pd.to_datetime(df[c_env].where(~df[c_env].astype(str).str.contains('NOT', na=False)),
                                                 errors='coerce', dayfirst=True) if c_env else pd.NaT,
                    'ref': df[c_ref].fillna('').astype(str) if c_ref else '',
                    'num': df['_n'] if c_n else None,
                    'retour': df[c_ret].fillna('').astype(str) if c_ret else '',
                    'commentaire': df[autres[0]].fillna('').astype(str) if autres else '',
                    'personne': df[c_pers].fillna('').astype(str).str.strip() if c_pers else '',
                })
                d = d[d.niveau.notna() & d.code_client.str.match(r'^[A-Za-z]\d+')]
                # date de référence : envoi si cohérente, sinon préparation
                ok = d.date_envoi.notna() & (d.date_envoi >= d.date_prep - pd.Timedelta(days=3)) & \
                     (d.date_envoi <= pd.Timestamp(dt.date.today()) + pd.Timedelta(days=1))
                d['envoi_confirme'] = ok
                d['date_ref'] = d.date_envoi.where(ok, d.date_prep)
                hist = pd.concat([hist, d], ignore_index=True)
                if 'num' in d and d['num'].notna().any():
                    self.dernier_numero = max(self.dernier_numero, int(d['num'].max()))
                else:
                    nums = d.ref.str.extract(r'KE-(\d+)/(\d{4})')
                    n = pd.to_numeric(nums[0], errors='coerce').max()
                    if not pd.isna(n):
                        self.dernier_numero = max(self.dernier_numero, int(n))
            else:
                c_resp = colonne(df, 'Responsable')
                c_code = colonne(df, 'Code')
                if c_resp and c_code:
                    for _, r in df.iterrows():
                        code = str(r[c_code]).strip()
                        resp = '' if pd.isna(r[c_resp]) else str(r[c_resp]).strip().upper()
                        e = info.setdefault(code, {'nom': self._s(r, df, 'Nom'), 'adresse': self._s(r, df, 'Adresse'),
                                                   'email': self._s(r, df, 'Email'),
                                                   'telephone': self._s(r, df, 'Téléphone'), 'responsable': ''})
                        e['responsable'] = resp
                        for k, col in (('adresse', 'Adresse'), ('email', 'Email')):
                            if not e.get(k):
                                e[k] = self._s(r, df, col)
        self.historique = hist

    # ------------------------------------------------------------------
    def _construire_clients(self, cfg):
        aujourd_hui = pd.Timestamp(dt.date.today())
        exclus = {c.strip().upper() for c in cfg.get('clients_exclus', [])}
        sans_contrat = {c.strip().upper() for c in cfg.get('clients_sans_contrat', [])}
        attente = {int(k): int(v) for k, v in cfg.get('attente_apres_niveau', {}).items()}
        self.clients = {}
        for code, g in self.pieces.groupby('code_client'):
            inf = self.info.get(code, {})
            h = self.historique[self.historique.code_client == code].sort_values(['date_ref', 'niveau'])
            dernier = h.iloc[-1] if len(h) else None
            cl = {
                'code': code,
                'nom': inf.get('nom') or g.client.iloc[0],
                'adresse': inf.get('adresse', ''),
                'email': inf.get('email', ''),
                'telephone': inf.get('telephone', ''),
                'responsable': inf.get('responsable', '') or (dernier['personne'].upper() if dernier is not None else ''),
                'solde': float(g.solde.sum()),
                'nb_pieces': int(len(g)),
                'nb_nh': int((g.type != 'Facture').sum()),
                'age_max': int(g.age.max()) if g.age.notna().any() else 0,
                'plus_ancienne': g.date.min(),
                'entites': sorted(g.entite.unique()),
                'contrat': (code.upper() not in sans_contrat) and bool(self.contrats.get(code)),
                'exclu': code.upper() in exclus,
                'dernier_niveau': int(dernier['niveau']) if dernier is not None else 0,
                'dernier_date': dernier['date_ref'] if dernier is not None else None,
                'dernier_ref': dernier['ref'] if dernier is not None else '',
                'dernier_retour': ' '.join(x for x in [dernier['retour'], dernier['commentaire']] if x).strip() if dernier is not None else '',
                'dernier_confirme': bool(dernier['envoi_confirme']) if dernier is not None else False,
                'historique': h,
            }
            cl.update(self._suggerer(cl, g, cfg, attente, aujourd_hui))
            alertes = []
            ret = sans_accents(cl['dernier_retour'])
            for mot, texte in (('moratoire', 'moratoire'), ('echeancier', 'échéancier'), ('promesse', 'promesse de règlement'),
                               ('voir avec', 'à voir en interne'), ('litige', 'litige'), ('pas recep', 'courrier non réceptionné'),
                               ('reprise', 'reprise de collaboration')):
                if mot in ret:
                    alertes.append(texte)
            if cl['suggestion'] >= 2 and not cl['dernier_confirme']:
                alertes.append("envoi du dernier courrier non confirmé")
            if self.nh_partielles is not None and len(self.nh_partielles):
                cc = colonne(self.nh_partielles, 'Code Client')
                if cc and (self.nh_partielles[cc].astype(str).str.strip() == code).any():
                    alertes.append("NH partiellement payée non incluse (montant réglé inconnu)")
            if not cl['adresse'] and not cl['email']:
                alertes.append("ni adresse ni email")
            cl['alertes'] = alertes
            self.clients[code] = cl

    @staticmethod
    def _suggerer(cl, g, cfg, attente, aujourd_hui):
        """Règles de suggestion. Renvoie niveau suggéré (0 = rien), statut, raison."""
        if cl['exclu']:
            return {'suggestion': 0, 'statut': 'Exclu', 'raison': 'Client exclu dans les paramètres'}
        if cl['solde'] < cfg['montant_minimum']:
            return {'suggestion': 0, 'statut': 'Montant faible',
                    'raison': f"Solde inférieur à {fcfa(cfg['montant_minimum'])} FCFA"}
        if cl['age_max'] < cfg['age_minimum_jours']:
            return {'suggestion': 0, 'statut': 'Trop récent',
                    'raison': f"Plus vieille pièce : {cl['age_max']} j (< {cfg['age_minimum_jours']} j)"}
        n, d = cl['dernier_niveau'], cl['dernier_date']
        if n == 0 or d is None or pd.isna(d):
            return {'suggestion': 1, 'statut': 'À envoyer', 'raison': 'Aucun courrier envoyé à ce jour'}
        jours = (aujourd_hui - d).days
        # Toutes les pièces impayées sont postérieures au dernier courrier : l'ancien dossier a été réglé
        if g.date.min() > d:
            return {'suggestion': 1, 'statut': 'À envoyer',
                    'raison': f"Nouvelles impayées depuis le courrier {n} du {date_fr(d)} (ancien dossier réglé)"}
        if jours > cfg['relance_reprise_jours']:
            return {'suggestion': 1, 'statut': 'À envoyer',
                    'raison': f"Dernier courrier (n°{n}) il y a {jours} j : on repart au rappel n°1"}
        if n >= niveau_max(cfg):
            return {'suggestion': 0, 'statut': 'Contentieux',
                    'raison': f"Notification de résiliation déjà envoyée le {date_fr(d)} : dossier pour le conseil juridique"}
        att = attente.get(n, 15)
        if jours < att:
            pret = d + pd.Timedelta(days=att)
            return {'suggestion': 0, 'statut': 'En attente',
                    'raison': f"Courrier n°{n} du {date_fr(d)} : attendre jusqu'au {date_fr(pret)} pour le n°{n + 1}",
                    'pret_le': pret}
        r = f"Courrier n°{n} du {date_fr(d)} resté sans règlement ({jours} j)"
        return {'suggestion': n + 1, 'statut': 'À envoyer', 'raison': r}

    # ------------------------------------------------------------------
    def responsables(self):
        return sorted({c['responsable'] for c in self.clients.values() if c['responsable']})


# ======================================================================== génération
def modele_par_defaut(niveau, client, cfg):
    choix = MODELES.get(niveau) or MODELES_NOUVEAUX[niveau]
    if len(choix) > 1:                         # anciens courriers : avec ou sans contrat
        avec = bool((client or {}).get('contrat'))
        if niveau == 3 and avec:
            return {'N3_contrat_collaboration': 'A3C'}.get((cfg or {}).get('modele_n3_contrat'), 'A3P')
        for k, lib, f, pour in choix:
            if pour == ('contrat' if avec else 'sans'):
                return k
    return choix[0][0]


def fichier_modele(cle, niveau=None):
    for jeu in (MODELES, MODELES_ANCIENS, MODELES_NOUVEAUX):
        for niv, choix in jeu.items():
            for k, lib, fichier, _ in choix:
                if k == cle:
                    return niv, lib, os.path.join(DOSSIER_MODELES, fichier)
    if niveau in MODELES:                      # ancien nom de modèle : on prend celui du niveau
        k, lib, fichier, _ = MODELES[niveau][0]
        return niveau, lib, os.path.join(DOSSIER_MODELES, fichier)
    raise KeyError(cle)


def historique_cycle(client, niveau_cible):
    """Courriers déjà envoyés pour le cycle de relance en cours (d'après le fichier de suivi),
    du plus ancien au plus récent, un par niveau, tous d'un niveau inférieur au courrier préparé."""
    h = client['historique']
    if h is None or not len(h):
        return []
    h = h[h.date_ref.notna()].sort_values(['date_ref', 'niveau'])
    debuts = h[h.niveau == 1]
    if len(debuts):                            # le cycle commence au dernier rappel n°1
        h = h[h.date_ref >= debuts.date_ref.max()]
    h = h[h.niveau < niveau_cible]
    par_niveau = {}
    for r in h.itertuples():
        par_niveau[int(r.niveau)] = r          # garde le plus récent de chaque niveau
    return [par_niveau[k] for k in sorted(par_niveau)]


def _ref_ok(ref):
    ref = str(ref or '').strip()
    return ref if ref and ref.lower() != 'nan' and '___' not in ref else ''


def _cite(r, avec_nom=True):
    ref = _ref_ok(r.ref)
    morceaux = []
    if avec_nom:
        morceaux.append(NOMS_HISTORIQUE.get(int(r.niveau), 'le courrier'))
    if ref:
        morceaux.append(f"réf. {ref}")
    morceaux.append(f"du {date_fr(r.date_ref)}")
    return ' '.join(morceaux)


HOOK_PHRASE_ECHANGE = None     # rempli par kapfay_echanges : phrase d'engagement validée pour un client


def _inserer_phrase(doc, texte):
    """Ajoute un paragraphe juste après le premier paragraphe du corps qui cite le montant."""
    import copy
    from docx.text.paragraph import Paragraph
    for p in doc.paragraphs:
        if '{{MONTANT}}' in p.text.replace(' ', ''):
            nouveau = copy.deepcopy(p._p)
            p._p.addnext(nouveau)
            par = Paragraph(nouveau, p._parent)
            runs = par.runs
            for r in runs[1:]:
                r._r.getparent().remove(r._r)
            if runs:
                runs[0].text = texte
            else:
                par.add_run(texte)
            return True
    return False


def precedent(client, niveau_cible):
    """Dernier courrier du niveau juste en dessous (pour les niveaux 4 et 5)."""
    h = client['historique']
    h = h[h.niveau == niveau_cible - 1]
    if not len(h):
        return None
    return h.sort_values('date_ref').iloc[-1]


def _generer_un(donnees, item, cfg, date_courrier, lot, annee, resultats, numero):
    cl = donnees.clients.get(item['code'])
    if cl is None:
        raise ValueError("client absent des données chargées")
    niveau = int(item['niveau'])
    cle = item.get('modele') or modele_par_defaut(niveau, cl, cfg)
    _, libelle, chemin = fichier_modele(cle, niveau)
    g = donnees.pieces[donnees.pieces.code_client == cl['code']].sort_values('date')
    ref = f"KE-{numero + 1:03d}/{annee}" if cfg.get('numerotation_auto') else f"KE-___/{annee}"

    # historique du fichier de suivi
    hist = historique_cycle(cl, niveau)
    prec = precedent(cl, niveau) if niveau >= 4 else None
    delai_prec = int(cfg.get('delai_n4_pour_n5_jours', 15) if niveau == 5 else cfg.get('delai_n3_pour_n4_jours', 15))
    n1 = next((r for r in hist if int(r.niveau) == 1), None)
    rappels = [r for r in hist if int(r.niveau) in (1, 2)]
    # rappel des courriers antérieurs non déjà cités ailleurs dans le modèle
    doc = Document(chemin)
    tags = set(re.findall(r'\{\{\s*([A-Za-z0-9_]+)\s*\}\}', ' '.join(dx.texte_p(p) for p in dx.tous_paragraphes(doc))))
    recap = list(hist)
    if 'HIST_N1' in tags:
        recap = [r for r in recap if int(r.niveau) != 1]
    if 'HIST_RAPPELS' in tags:
        recap = [r for r in recap if int(r.niveau) not in (1, 2)]
    if 'REF_PRECEDENT' in tags and prec is not None:
        recap = [r for r in recap if not (int(r.niveau) == int(prec['niveau']) and r.date_ref == prec['date_ref'])]
    historique = ''
    if recap:
        historique = 'Pour mémoire, nous vous avions précédemment adressé ' + ' ; '.join(_cite(r) for r in recap) + '.'
    decl = cfg.get('declarations_niveau3', '').strip()
    contrats = [c for c in donnees.contrats.get(cl['code'], []) if c.upper().startswith('CNT')]
    valeurs = {
        'CLIENT': cl['nom'],
        'ADRESSE': cl['adresse'] or '',
        'DATE': date_fr(date_courrier),
        'REF': ref,
        'MONTANT': fcfa(g.solde.sum()),
        'DATE_LIMITE': date_fr(date_courrier + dt.timedelta(days=int(cfg.get('delai_paiement_n3_jours', 8)))),
        'DECLARATIONS': f", y compris les déclarations de {decl}." if decl else '.',
        'DECLARATIONS_N5': f", notamment les déclarations de {decl}" if decl else '',
        'LETTRE_MISSION': f" n° {contrats[0]}" if contrats else '',
        'HIST_N1': f" ({_cite(n1, avec_nom=False)})" if n1 is not None else '',
        'HIST_RAPPELS': (' (' + ' ; '.join(_cite(r) for r in rappels) + ')') if rappels else '',
        'HISTORIQUE': historique,
        'REF_PRECEDENT': (_ref_ok(prec['ref']) or '__________') if prec is not None else '__________',
        'DATE_PRECEDENT': date_fr(prec['date_ref']) if prec is not None else '__/__/____',
        'FIN_DELAI_PRECEDENT': date_fr(prec['date_ref'] + pd.Timedelta(days=delai_prec)) if prec is not None else '__/__/____',
    }
    engagement = HOOK_PHRASE_ECHANGE(cl['code'], date_courrier) if HOOK_PHRASE_ECHANGE else ''
    if engagement:
        if 'ENGAGEMENT' in tags:
            valeurs['ENGAGEMENT'] = engagement
        elif not _inserer_phrase(doc, engagement):
            historique = (historique + ' ' + engagement).strip()
            valeurs['HISTORIQUE'] = historique
    else:
        valeurs['ENGAGEMENT'] = ''
    if not historique:                         # pas d'historique : on retire le paragraphe
        for p in list(doc.paragraphs):
            if '{{HISTORIQUE}}' in p.text:
                p._p.getparent().remove(p._p)
    dx.remplir_balises(doc, valeurs)
    def retard(d):
        if pd.isna(d):
            return ''
        j = (pd.Timestamp(date_courrier) - d).days - 15
        return str(max(0, j))
    lignes = [(r.numero, date_fr(r.date), nature_courte(r.nature), fcfa(r.ttc), fcfa(r.regle), fcfa(r.solde), retard(r.date))
              for r in g.itertuples()]
    dx.remplir_tableau(doc, lignes, (fcfa(g.ttc.sum()), fcfa(g.regle.sum()), fcfa(g.solde.sum())))
    sous = os.path.join(lot, f"Courrier_{niveau}")
    os.makedirs(sous, exist_ok=True)
    nom = f"{cl['code']}_{nom_fichier(cl['nom'])}_N{niveau}.docx"
    k = 2
    while os.path.exists(os.path.join(sous, nom)):
        nom = f"{cl['code']}_{nom_fichier(cl['nom'])}_N{niveau}_{k}.docx"
        k += 1
    doc.save(os.path.join(sous, nom))
    resultats.append({
        'code': cl['code'], 'nom': cl['nom'], 'niveau': niveau, 'modele': libelle, 'ref': ref,
        'montant': float(g.solde.sum()), 'nb_pieces': len(g), 'email': cl['email'],
        'responsable': cl['responsable'], 'fichier': os.path.join(f"Courrier_{niveau}", nom),
        'precedent_manquant': niveau >= 4 and prec is None,
        'historique': len(hist),
    })


def generer(donnees, selection, cfg, date_courrier=None):
    """selection : liste de dicts {code, niveau, modele}. Renvoie le dossier du lot et le résumé."""
    date_courrier = date_courrier or dt.date.today()
    horodatage = dt.datetime.now().strftime('%Y-%m-%d_%H%M%S')
    lot = os.path.join(DOSSIER_SORTIES, horodatage)
    k = 2
    while os.path.exists(lot):                      # deux lots dans la même seconde : dossiers distincts
        lot = os.path.join(DOSSIER_SORTIES, f'{horodatage}_{k}')
        k += 1
    horodatage = os.path.basename(lot)
    os.makedirs(lot)
    annee = date_courrier.year
    numero = donnees.dernier_numero
    resultats = []
    erreurs = []
    for item in selection:
        try:
            _generer_un(donnees, item, cfg, date_courrier, lot, annee, resultats, numero)
            if cfg.get('numerotation_auto'):
                numero += 1
        except Exception as e:  # un client en erreur n'arrête pas le lot
            import traceback
            erreurs.append({'code': item.get('code'), 'niveau': item.get('niveau'), 'erreur': f'{type(e).__name__} : {e}'})
            journaliser('Génération ' + str(item) + '\n' + traceback.format_exc())

    if cfg.get('generer_pdf') and resultats:
        try:
            convertir_pdf(lot)
        except Exception as e:
            erreurs.append({'code': '', 'niveau': '', 'erreur': f'PDF non générés : {e}'})
        for r in resultats:
            pdf = os.path.join(lot, r['fichier'][:-5] + '.pdf')
            r['pdf'] = os.path.relpath(pdf, lot) if os.path.exists(pdf) else ''

    with open(os.path.join(lot, 'lot.json'), 'w', encoding='utf-8') as f:
        json.dump({'date_courrier': date_courrier.isoformat(), 'resultats': resultats, 'erreurs': erreurs},
                  f, ensure_ascii=False, default=str)
    # récapitulatif d'envoi + lignes pour le fichier de suivi
    if resultats:
        rec = pd.DataFrame(resultats)
        envois = pd.DataFrame({
            'Code client': rec.code, 'Client': rec.nom, 'Responsable': rec.responsable,
            'Email': rec.email, 'Courrier': rec.niveau, 'Modèle': rec.modele, 'Référence': rec.ref,
            'Montant dû (FCFA)': rec.montant, 'Nb pièces': rec.nb_pieces, 'Fichier': rec.fichier,
            'Objet mail': ['Rappel n°%d – Factures en attente de règlement' % n if n <= 2 else
                           NIVEAUX[n] + ' – KAP EXPERTISE' for n in rec.niveau],
        })
        suivi = pd.DataFrame({
            'PERSON EN CHARGE': rec.responsable, 'CODE CLIENT': rec.code, 'NOM COMPLETE': rec.nom,
            'TYPE DE RELANCE': rec.niveau, 'DATE DE PREPARER': date_courrier.strftime('%d/%m/%Y'),
            'No de letter': rec.ref,
        })
        with pd.ExcelWriter(os.path.join(lot, 'Recapitulatif_envois.xlsx'), engine='openpyxl') as xw:
            envois.to_excel(xw, sheet_name='Envois', index=False)
            suivi.to_excel(xw, sheet_name='Lignes pour le suivi', index=False)
            for ws in xw.book.worksheets:
                for col in ws.columns:
                    ws.column_dimensions[col[0].column_letter].width = min(45, max(10, max(len(str(c.value or '')) for c in col) + 2))
        # zip complet
        zp = os.path.join(lot, f"Courriers_{horodatage}.zip")
        with zipfile.ZipFile(zp, 'w', zipfile.ZIP_DEFLATED) as z:
            for racine, _, fichiers in os.walk(lot):
                for f in fichiers:
                    if f.endswith(('.docx', '.pdf', '.xlsx')):
                        p = os.path.join(racine, f)
                        z.write(p, os.path.relpath(p, lot))
    return lot, resultats


def trouver_soffice():
    for nom in ('soffice', 'libreoffice'):
        p = shutil.which(nom)
        if p:
            return p
    for p in (r"C:\Program Files\LibreOffice\program\soffice.exe",
              r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
        if os.path.exists(p):
            return p
    return None


def convertir_pdf(lot):
    so = trouver_soffice()
    if not so:
        return False
    for sous in sorted(glob.glob(os.path.join(lot, 'Courrier_*'))):
        docs = glob.glob(os.path.join(sous, '*.docx'))
        if docs:
            subprocess.run([so, '--headless', '--convert-to', 'pdf', '--outdir', sous] + docs,
                           stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=60 + 10 * len(docs))
    return True


def ajouter_au_suivi(donnees, lot):
    """Ajoute les courriers du lot à la feuille historique du fichier de suivi (copie de sauvegarde faite avant)."""
    from openpyxl import load_workbook
    chemin = donnees.fichiers.get('suivi')
    if not chemin:
        return "Aucun fichier de suivi dans le dossier donnees."
    with open(os.path.join(lot, 'lot.json'), encoding='utf-8') as f:
        info = json.load(f)
    if info.get('ajoute_au_suivi'):
        return "Ce lot a déjà été ajouté au fichier de suivi."
    sauvegarde = chemin.replace('.xlsx', f"_sauvegarde_{dt.datetime.now():%Y%m%d_%H%M%S}.xlsx")
    dossier_sauv = os.path.join(DOSSIER_SORTIES, 'sauvegardes_suivi')
    os.makedirs(dossier_sauv, exist_ok=True)
    shutil.copy2(chemin, os.path.join(dossier_sauv, os.path.basename(sauvegarde)))
    for vieux in sorted(glob.glob(os.path.join(dossier_sauv, '*_sauvegarde_*.xlsx')))[:-15]:
        try:
            os.remove(vieux)
        except OSError:
            pass
    wb = load_workbook(chemin)
    ws = None
    for w in wb.worksheets:
        for row in w.iter_rows(min_row=1, max_row=6, values_only=True):
            if any(sans_accents(v) == 'type de relance' for v in row if v):
                ws = w
                break
        if ws:
            break
    if ws is None:
        return "Feuille historique introuvable dans le fichier de suivi."
    entete_ligne, entetes = None, {}
    for i, row in enumerate(ws.iter_rows(min_row=1, max_row=6, values_only=True), start=1):
        if any(sans_accents(v) == 'type de relance' for v in row if v):
            entete_ligne = i
            entetes = {sans_accents(v): j + 1 for j, v in enumerate(row) if v}
            break
    # dernière ligne réellement remplie (colonne code client)
    col_code = next((v for k, v in entetes.items() if 'code client' in k), 3)
    derniere = entete_ligne
    for r in range(entete_ligne + 1, ws.max_row + 1):
        if ws.cell(r, col_code).value not in (None, ''):
            derniere = r
    dernier_n = donnees.dernier_numero
    from openpyxl.formula.translate import Translator
    d = dt.date.fromisoformat(info['date_courrier'])
    modele_ligne = derniere   # ligne servant de modèle pour les formules et la mise en forme
    valeurs_saisies = {'code client', 'type de relance', 'date de preparer'}
    for k, res in enumerate(info['resultats'], start=1):
        r = derniere + k
        vals = {'n°': dernier_n + k, 'person en charge': res['responsable'], 'code client': res['code'],
                'nom complete': res['nom'], 'type de relance': res['niveau'],
                'date de preparer': dt.datetime(d.year, d.month, d.day), 'no de letter': res['ref']}
        for cle, col in entetes.items():
            src = ws.cell(modele_ligne, col)
            dst = ws.cell(r, col)
            if src.has_style:
                dst._style = copy.copy(src._style)
            f = src.value
            if cle not in valeurs_saisies and isinstance(f, str) and f.startswith('='):
                # même formule que la ligne du dessus (N°, responsable, nom, référence…)
                dst.value = Translator(f, origin=src.coordinate).translate_formula(dst.coordinate)
            elif cle in vals:
                dst.value = vals[cle]
            elif cle not in valeurs_saisies:
                dst.value = None
        ws.cell(r, entetes['date de preparer']).number_format = 'DD/MM/YYYY' if 'date de preparer' in entetes else 'General'
    wb.save(chemin)
    info['ajoute_au_suivi'] = True
    with open(os.path.join(lot, 'lot.json'), 'w', encoding='utf-8') as f:
        json.dump(info, f, ensure_ascii=False, default=str)
    return f"{len(info['resultats'])} ligne(s) ajoutée(s) au suivi (sauvegarde dans sorties/sauvegardes_suivi)."
