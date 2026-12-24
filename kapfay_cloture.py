# -*- coding: utf-8 -*-
"""Clôture du mois en un clic.

1. « Préparer » (sans rien toucher à KapFay) : dans recouvrement/cloture/AAAA-MM/, sur une copie du dossier recouvrement :
   rapports du mois écoulé (recouvrement, flux, KPI, synthèse), version hors factures de moins de 15 jours (option),
   présentation direction, et KPI du nouveau mois (objectif fixé sur le dû de fin de mois, moratoires = échéances du mois).
2. « Valider » : le rapport de fin de mois devient le rapport d'ouverture, la date de départ change dans les paramètres,
   tout est rangé dans sorties/Pour <destinataire>/<Mois AAAA>/ avec un zip.
"""
import copy
import datetime as dt
import glob
import json
import logging
import os
import shutil
import threading
import traceback
import zipfile

import pandas as pd
from flask import jsonify, redirect, request, send_file, url_for

from kapfay_chemins import ICI, CODE  # ICI = dossier de travail (données), CODE = fichiers de l'application
REC = os.path.join(ICI, 'recouvrement')
CLOTURES = os.path.join(REC, 'clotures.json')
STAGING = os.path.join(REC, 'cloture')
MOIS = ['janvier', 'février', 'mars', 'avril', 'mai', 'juin', 'juillet', 'août', 'septembre', 'octobre', 'novembre', 'décembre']
JOURS_RECENTS = 15
VERROU = threading.Lock()
JOB = {'etat': 'repos', 'log': [], 'mois': None, 'erreur': None}


def lib_mois(d):
    return f"{MOIS[d.month - 1]} {d.year}"


def cle_mois(d):
    return f"{d.year}-{d.month:02d}"


def fin_de_mois(d):
    import calendar
    return dt.date(d.year, d.month, calendar.monthrange(d.year, d.month)[1])


def clotures():
    try:
        with open(CLOTURES, encoding='utf-8') as h:
            return json.load(h)
    except Exception:
        return {}


def _params():
    import rec_moteur
    return rec_moteur.Params(os.path.join(REC, 'parametres_recouvrement.xlsx'))


_C = {}


def debut_periode():
    f = os.path.join(REC, 'parametres_recouvrement.xlsx')
    try:
        k = os.path.getmtime(f)
    except OSError:
        return None
    if _C.get('k') != k:
        try:
            _C['d'] = _params().debut.date()
        except Exception:
            _C['d'] = None
        _C['k'] = k
    return _C['d']


def a_cloturer(aujourd_hui=None):
    """Le mois de la période en cours est terminé et pas encore clôturé ? Renvoie {cle, lib, fin} ou None."""
    d0 = debut_periode()
    if not d0:
        return None
    fin = fin_de_mois(d0)
    t = aujourd_hui or dt.date.today()
    if t <= fin or cle_mois(d0) in clotures():
        return None
    return {'cle': cle_mois(d0), 'lib': lib_mois(d0), 'fin': fin, 'debut': d0}


# ======================================================================= préparation
def _copie_base(dst):
    if os.path.exists(dst):
        shutil.rmtree(dst)
    shutil.copytree(REC, dst, ignore=shutil.ignore_patterns('sorties', 'cloture', 'dossiers', '*.pkl', 'clotures.json', '~$*'))
    return dst


def _changer_debut(base, d):
    from openpyxl import load_workbook
    pf = os.path.join(base, 'parametres_recouvrement.xlsx')
    wb = load_workbook(pf)
    ws = wb['Paramètres']
    for r in range(1, ws.max_row + 1):
        if str(ws.cell(r, 1).value or '').startswith('Date de début'):
            ws.cell(r, 2).value = dt.datetime.combine(d, dt.time())
    wb.save(pf)


def _ouverture(base, rapport):
    dos = os.path.join(base, 'ouverture')
    arch = os.path.join(dos, 'anciennes')
    os.makedirs(arch, exist_ok=True)
    for p in glob.glob(os.path.join(dos, '*.xlsx')):
        try:
            shutil.move(p, os.path.join(arch, os.path.basename(p)))
        except Exception:
            logging.exception('Archivage ouverture')
    shutil.copy2(rapport, os.path.join(dos, os.path.basename(rapport)))


class _Extracts:
    """Remplace temporairement rec_moteur.charger_extracts (filtre de factures récentes, ou date de situation)."""

    def __init__(self, exclus=None, date_min=None):
        self.exclus, self.date_min = exclus, date_min

    def __enter__(self):
        import rec_moteur as M
        M.VERROU_EXTRACTS.acquire()
        self.M, self.orig = M, M.charger_extracts
        ex_, dm = self.exclus, self.date_min
        orig = self.orig

        def f(dossier, log=print):
            ex = orig(dossier, log)
            if ex_:
                ex['factures'] = ex['factures'][~ex['factures']['Code'].astype(str).str.strip().isin(ex_)]
                if 'prest_fact' in ex:
                    ex['prest_fact'] = ex['prest_fact'][~ex['prest_fact']['Code'].astype(str).str.strip().isin(ex_)]
                if 'reglements' in ex:
                    ex['reglements'] = ex['reglements'][~ex['reglements']['Numéro de pièce'].astype(str).str.strip().isin(ex_)]
            if dm is not None and ex['factures_date'] < dm:
                ex['factures_date'] = dm
            return ex
        M.charger_extracts = f
        return self

    def __exit__(self, *a):
        self.M.charger_extracts = self.orig
        self.M.VERROU_EXTRACTS.release()


def factures_recentes(f_factures, T, prm):
    """Factures de moins de 15 jours (hors NH transformées), avec les avoirs qui les annulent."""
    import rec_moteur as M
    fac = M.lire(f_factures, header=4).dropna(how='all')
    fac.columns = [str(c).strip() for c in fac.columns]
    fac['d'] = M._dates(fac['Date'])
    seuil = T - pd.Timedelta(days=JOURS_RECENTS - 1)
    code = fac['Code'].astype(str).str.strip()
    sans_nh = fac['Note honoraire'].astype(str).str.strip().isin(['--', '', 'nan']) if 'Note honoraire' in fac else True
    avr = code.str.startswith('FACT-AVR')
    neuves = fac[(fac.d >= seuil) & sans_nh & code.str.startswith('FACT') & ~avr]
    lien = dict(zip(fac['Code Avoir'].astype(str).str.strip(), code)) if 'Code Avoir' in fac else {}
    nv = set(neuves.Code.astype(str).str.strip())
    av = fac[avr & code.map(lambda a: lien.get(a) in nv)]
    rec = pd.concat([neuves, av]).copy()
    rec['code'] = rec.Code.astype(str).str.strip()
    rec['ttc'] = pd.to_numeric(rec.Montant, errors='coerce').fillna(0) - pd.to_numeric(rec.get('Réduction', 0), errors='coerce').fillna(0)
    rec['pic'] = rec['Code Client'].astype(str).str.strip().map(prm.pic).fillna('NON AFFECTÉ')
    return rec, seuil


def _onglet_recentes(path, liste, seuil, T):
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    wb = openpyxl.load_workbook(path)
    ws = wb.create_sheet('Factures - de 15 jours')
    ws.sheet_properties.tabColor = 'F2B33D'
    ws['A1'] = 'FACTURES DE MOINS DE 15 JOURS - MISES DE CÔTÉ DANS CETTE VERSION'
    ws['A1'].font = Font(bold=True, size=13, color='102E38')
    ws['A2'] = (f'Factures datées du {seuil:%d/%m/%Y} au {T:%d/%m/%Y} : le client a encore le délai de 15 jours pour payer. '
                f'Elles ne sont comptées ni dans le dû, ni dans les encaissements, ni dans les taux de ce fichier.')
    ws['A2'].alignment = Alignment(wrap_text=True)
    ws.merge_cells('A2:I2')
    ws.row_dimensions[2].height = 32
    ws.append([])
    ws.append(['Recouvreuse', 'Code client', 'Client', 'Facture', 'Date', 'Entité', 'Montant TTC (XOF)', 'Déjà payé (XOF)', 'Reste dû (XOF)'])
    for c in ws[4]:
        c.font, c.fill = Font(bold=True, color='FFFFFF'), PatternFill('solid', fgColor='135565')
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    for _, x in liste.iterrows():
        ws.append([x['pic'], str(x['Code Client']).strip(), str(x['Client']).strip(), x['code'], x['d'].to_pydatetime(),
                   str(x.get('Entité', '')).strip(), float(x['ttc']), float(x['paye']), float(x['reste'])])
    n = ws.max_row
    ws.append(['TOTAL', None, f'{len(liste)} factures', None, None, None, f'=SUBTOTAL(9,G5:G{n})', f'=SUBTOTAL(9,H5:H{n})', f'=SUBTOTAL(9,I5:I{n})'])
    for c in ws[n + 1]:
        c.font, c.fill = Font(bold=True), PatternFill('solid', fgColor='E8EEF2')
    fin = Side(style='thin', color='DDE3EA')
    for row in ws.iter_rows(min_row=5, max_row=n + 1):
        for c in row:
            c.border = Border(bottom=fin)
        row[4].number_format = 'DD/MM/YYYY'
        for c in row[6:9]:
            c.number_format = '#,##0'
    for col, w in zip('ABCDEFGHI', (16, 12, 40, 20, 12, 16, 18, 16, 18)):
        ws.column_dimensions[col].width = w
    ws.auto_filter.ref = f'A4:I{n}'
    ws.freeze_panes = 'A5'
    ws.sheet_view.showGridLines = False
    import kap_excel
    kap_excel.harmoniser(wb, feuilles=['Factures - de 15 jours'])
    wb.save(path)


def _textes_kpi_nouveau(path, d_debut, lib, total, std, n_mor):
    """Titres du KPI du nouveau mois (comme celui de décembre envoyé à Hai)."""
    import openpyxl
    wb = openpyxl.load_workbook(path)
    fm = lambda v: f"{v / 1e6:,.1f} M".replace(',', ' ').replace('.', ',')
    dd = d_debut.strftime('%d/%m')
    for ws in wb.worksheets:
        for row in ws.iter_rows(max_row=min(ws.max_row, 60)):
            for c in row:
                if isinstance(c.value, str) and not c.value.startswith('='):
                    v = c.value
                    v = v.replace(f'Recouvré {dd} → {dd}', f'Recouvré depuis le {dd}').replace(f'Recouvré {dd}-{dd}', f'Recouvré depuis le {dd}')
                    v = v.replace(f'vs RECOUVRÉ AU {dd}', 'vs RECOUVRÉ').replace(f'paiements datés du {dd} au {dd}', f'paiements datés à partir du {dd}')
                    if v.startswith(f"L'objectif fixé au {dd}"):
                        v = (f"L'objectif de {lib} est de {fm(total)}" + (f" : {fm(std)} selon la règle dû × taux de la catégorie, ajusté pour {n_mor} client(s) "
                             f"en moratoire limités à leurs échéances du mois (onglet 4)" if n_mor else " (dû × taux de la catégorie du client)")
                             + f". La période commence le {d_debut:%d/%m/%Y}.")
                    c.value = v
    Y = wb.worksheets[0]
    if isinstance(Y['B2'].value, str):
        Y['B2'] = f"KPI RECOUVREMENT - OBJECTIF {lib.upper()} (FIXÉ AU {d_debut:%d/%m/%Y})"
    wb.save(path)


def _objectif_ajuste(r, d_debut):
    """Objectif du nouveau mois : dû × taux de la catégorie, sauf moratoires signés = échéances du nouveau mois (plafonnées au dû).
    Les plans viennent du fichier Excel des moratoires (même règle que les KPI quotidiens, rec_objectif)."""
    import rec_objectif as RO
    P = r['_R']['P']
    prm = r['_prm']
    O = P[P.ouverture.astype(bool)]
    std = float(((O.du0 - O.avoir) * O.cat0.map(prm.taux_cat).fillna(0)).sum())
    mora = RO.mensualites(d_debut, fin_de_mois(d_debut))
    codes = set(O.cc.astype(str).str.upper())
    mora = {c: v for c, v in mora.items() if c in codes}
    obj, _ = RO.objectif_lignes(O, prm.taux_cat, mora)
    return float(obj.sum()), std, len(mora)


def preparer(fichiers, d_nouveau, version_recentes, log):
    import rec_maj
    import rec_moteur as M
    import rec_relances as RL
    import rec_synthese
    import kapfay_presentation as KP
    d0 = debut_periode()
    cle, lib = cle_mois(d0), lib_mois(d0)
    racine = os.path.join(STAGING, cle)
    if os.path.exists(racine):
        shutil.rmtree(racine)
    out = os.path.join(racine, 'fichiers')
    os.makedirs(out, exist_ok=True)
    chemins = [fichiers[k] for k in ('factures', 'nh', 'nh_soldes', 'lignes', 'reglements', 'paiements') if k in fichiers]
    suivi = fichiers.get('suivi')
    res = {'cle': cle, 'lib': lib, 'debut': d0.isoformat(), 'nouveau_debut': d_nouveau.isoformat(), 'fichiers': [], 'prepare': dt.datetime.now().isoformat(timespec='minutes')}

    # ---- 1. rapports du mois écoulé
    log(f"1/4 · Rapports de {lib}…")
    b1 = _copie_base(os.path.join(racine, 'base_mois'))
    r1 = rec_maj.main(base=b1, chemins=chemins, suivi=suivi, log=lambda *_: None)
    T = r1['date']
    res.update(date=T.strftime('%d/%m/%Y'), du=r1['du'], encaisse=r1['encaisse'], encaisse_stock=r1['encaisse_stock'], objectif=r1['objectif'],
               kpi=[{k: x[k] for k in ('pic', 'objectif', 'recouvre', 'taux')} for x in r1['kpi']])
    if T.date() < fin_de_mois(d0):
        res['attention'] = f"Les extracts datent du {T:%d/%m/%Y}, avant la fin du mois ({fin_de_mois(d0):%d/%m/%Y})."
    for f in r1['fichiers']:
        shutil.copy2(f, out)
        res['fichiers'].append(os.path.basename(f))
    rapport_fin = os.path.join(out, os.path.basename(r1['fichiers'][0]))
    res['rapport_fin'] = os.path.basename(rapport_fin)
    E = syn = None
    try:
        if suivi:
            prm = r1['_prm']
            s_ = RL.lire_suivi(suivi, pd.Timestamp(dt.date.today()))
            fac = M.lire(fichiers['factures'], header=4)
            nh = M.lire(fichiers['nh'], header=4) if 'nh' in fichiers else None
            reg = M.lire(fichiers['reglements'], header=4)
            E = RL.efficacite(s_, fac, nh, reg, pd.Timestamp(dt.date.today()), RL.dates_nh(os.path.join(REC, 'dates_nh.csv'), [nh]), prm.pic)
            noms = dict(zip(fac['Code Client'].astype(str).str.strip(), fac['Client'].astype(str).str.strip()))
            E['nom'] = E.cc.map(noms).fillna(E.cc)
            if 'pic' not in E:
                E['pic'] = E.personne
            E.loc[E.pic.isin(['', 'NON AFFECTÉ']) | E.pic.isna(), 'pic'] = E.personne
            syn = RL.synthese(E, 30)
    except Exception:
        logging.exception('Clôture : efficacité des relances')
    try:
        nom = f"Recouvrement KAP - {T:%d-%m-%Y}.xlsx"
        rec_synthese.ecrire(os.path.join(out, nom), r1, E, syn)
        res['fichiers'].append(nom)
    except Exception:
        logging.exception('Clôture : synthèse')

    # ---- envoi des factures du mois (extract Detail Transaction Mails)
    try:
        import kapfay_envoi_factures as EF
        nom, info = EF.rapport_cloture(fichiers['factures'], d0.year, d0.month, out, os.path.join(REC, 'parametres_recouvrement.xlsx'))
        if nom:
            res['fichiers'].append(nom)
            res['envoi'] = info
        else:
            res.setdefault('avertissements', []).append(info)
    except Exception:
        logging.exception('Clôture : envoi des factures')

    # ---- présentation direction (situation gardée à part jusqu'à la validation)
    log("2/4 · Présentation direction…")
    ancien = KP.SITUATION
    try:
        KP.SITUATION = os.path.join(racine, 'situation.pkl')
        KP.sauver_situation(r1, E, syn)
        k = KP.indicateurs(KP.charger_situation(), KP.charger_saisie())
        nom = f"Presentation direction - point recouvrement {T:%d-%m-%Y}.pptx"
        KP.construire(k, os.path.join(out, nom))
        res['fichiers'].append(nom)
    except Exception:
        logging.exception('Clôture : présentation')
        res.setdefault('avertissements', []).append('Présentation non générée (voir kapfay.log).')
    finally:
        KP.SITUATION = ancien

    # ---- 2. version hors factures de moins de 15 jours
    if version_recentes:
        log("3/4 · Version hors factures de moins de 15 jours…")
        try:
            liste, seuil = factures_recentes(fichiers['factures'], T, r1['_prm'])
            exclus = set(liste.code)
            reg = M.lire(fichiers['reglements'], header=4)
            reg = reg[reg['Numéro de pièce'].astype(str).str.strip().isin(exclus)]
            paye = reg.groupby(reg['Numéro de pièce'].astype(str).str.strip())['Montant'].sum()
            liste['paye'] = liste.code.map(paye).fillna(0)
            liste['reste'] = liste.ttc - liste.paye
            if 'Entité' in liste:
                liste = liste[liste['Entité'].astype(str).str.strip() != 'KAP CONSEIL']
            liste = liste.sort_values(['pic', 'Client', 'd'])
            b2 = _copie_base(os.path.join(racine, 'base_recentes'))
            with VERROU, _Extracts(exclus=exclus):
                r2 = rec_maj.main(base=b2, chemins=chemins, suivi=suivi, log=lambda *_: None)
            suf = ' - hors factures de moins de 15 jours'
            for f in r2['fichiers']:
                b, e = os.path.splitext(os.path.basename(f))
                dst = os.path.join(out, b + suf + e)
                shutil.copy2(f, dst)
                _onglet_recentes(dst, liste, seuil, T)
                res['fichiers'].append(os.path.basename(dst))
            g = liste.groupby('pic').agg(n=('reste', 'size'), ttc=('ttc', 'sum'), reste=('reste', 'sum'))
            version = dict(libelle=f'hors factures de moins de {JOURS_RECENTS} jours', jours=JOURS_RECENTS, du=f'{seuil:%d/%m}', au=f'{T:%d/%m}',
                           n=int(len(liste)), ttc=float(liste.ttc.sum()), reste=float(liste.reste.sum()),
                           par_pic=[(p_, int(x.n), float(x.ttc), float(x.reste)) for p_, x in g.iterrows()])
            ancien = KP.SITUATION
            try:
                KP.SITUATION = os.path.join(racine, 'situation_recentes.pkl')
                KP.sauver_situation(r2, E, syn)
                k = KP.indicateurs(KP.charger_situation(), KP.charger_saisie())
                k['version'] = version
                nom = f"Presentation direction - point recouvrement {T:%d-%m-%Y}{suf}.pptx"
                KP.construire(k, os.path.join(out, nom))
                res['fichiers'].append(nom)
            finally:
                KP.SITUATION = ancien
            res['recentes'] = {'n': version['n'], 'reste': version['reste'], 'du': r2['du'], 'encaisse': r2['encaisse']}
        except Exception as ex:
            logging.exception('Clôture : version hors factures récentes')
            res.setdefault('avertissements', []).append(f"Version hors factures de moins de 15 jours non générée : {ex}")

    # ---- 3. objectif du nouveau mois
    log(f"4/4 · Objectif de {lib_mois(d_nouveau)}…")
    b3 = _copie_base(os.path.join(racine, 'base_nouveau'))
    _ouverture(b3, rapport_fin)
    _changer_debut(b3, d_nouveau)
    with VERROU, _Extracts(date_min=pd.Timestamp(d_nouveau)):
        r3 = rec_maj.main(base=b3, chemins=chemins, suivi=suivi, log=lambda *_: None)
    total, std, n_mor = _objectif_ajuste(r3, d_nouveau)
    kpi3 = next(f for f in r3['fichiers'] if os.path.basename(f).startswith('KPI'))
    nom = f"KPI recouvrement - objectif {lib_mois(d_nouveau)} (fixe au {d_nouveau:%d-%m-%Y}).xlsx"
    shutil.copy2(kpi3, os.path.join(out, nom))
    _textes_kpi_nouveau(os.path.join(out, nom), d_nouveau, lib_mois(d_nouveau), total, std, n_mor)
    res['fichiers'].append(nom)
    res['nouvel_objectif'] = {'lib': lib_mois(d_nouveau), 'total': total, 'standard': std, 'moratoires': n_mor, 'du': r3['du'],
                              'par_pic': [{'pic': x['pic'], 'objectif': x['objectif']} for x in r3['kpi']]}
    with open(os.path.join(racine, 'resume.json'), 'w', encoding='utf-8') as h:
        json.dump(res, h, ensure_ascii=False, default=str)
    for b in ('base_recentes', 'base_nouveau'):
        shutil.rmtree(os.path.join(racine, b), ignore_errors=True)
    log('Prêt : vérifiez le résumé puis validez.')
    return res


def resume_prepare():
    d0 = debut_periode()
    if not d0:
        return None
    f = os.path.join(STAGING, cle_mois(d0), 'resume.json')
    try:
        with open(f, encoding='utf-8') as h:
            return json.load(h)
    except Exception:
        return None


def valider(dest_nom):
    """Applique la clôture préparée : ouverture, date de départ, situation, rangement des fichiers."""
    import kapfay_presentation as KP
    res = resume_prepare()
    if not res:
        raise ValueError("Aucune clôture préparée.")
    racine = os.path.join(STAGING, res['cle'])
    out = os.path.join(racine, 'fichiers')
    rapport = os.path.join(out, res['rapport_fin'])
    os.makedirs(os.path.join(REC, 'historique'), exist_ok=True)
    shutil.copy2(rapport, os.path.join(REC, 'historique', res['rapport_fin']))
    _ouverture(REC, rapport)
    _changer_debut(REC, dt.date.fromisoformat(res['nouveau_debut']))
    sit = os.path.join(racine, 'situation.pkl')
    if os.path.isfile(sit):
        shutil.copy2(sit, KP.SITUATION)
    dossier = os.path.join(REC, 'sorties', f'Pour {dest_nom}', f"Clôture {res['lib']}")
    os.makedirs(dossier, exist_ok=True)
    copies = []
    for n in res['fichiers']:
        src = os.path.join(out, n)
        if os.path.isfile(src):
            dst = os.path.join(dossier, n)
            try:
                shutil.copy2(src, dst)
            except PermissionError:
                b, e = os.path.splitext(dst)
                dst = f"{b} ({dt.datetime.now():%Hh%M}){e}"
                shutil.copy2(src, dst)
            copies.append(dst)
    zp = os.path.join(dossier, f"Clôture recouvrement {res['lib']}.zip")
    with zipfile.ZipFile(zp, 'w', zipfile.ZIP_DEFLATED) as z:
        for c in copies:
            z.write(c, os.path.basename(c))
    res['valide'] = dt.datetime.now().isoformat(timespec='minutes')
    res['dossier'] = dossier
    cl = clotures()
    cl[res['cle']] = {k: res[k] for k in ('lib', 'date', 'du', 'encaisse', 'objectif', 'nouveau_debut', 'valide', 'dossier', 'fichiers')}
    cl[res['cle']]['nouvel_objectif'] = res.get('nouvel_objectif', {}).get('total')
    with open(CLOTURES, 'w', encoding='utf-8') as h:
        json.dump(cl, h, ensure_ascii=False, indent=1)
    _C.clear()
    shutil.rmtree(os.path.join(racine, 'base_mois'), ignore_errors=True)
    return res


# ======================================================================= pages
PAGE = r"""{% extends 'base' %}{% block contenu %}
<style>
.cl-etapes{display:grid;grid-template-columns:repeat(4,1fr);gap:10px;margin:14px 0}
.cl-etapes div{background:#fff;border:1px solid var(--bord);border-radius:10px;padding:12px 14px;font-size:13px}
.cl-etapes b{display:block;margin-bottom:4px;color:#102e38}
.cl-bloc{background:#fff;border:1px solid var(--bord);border-radius:10px;padding:16px 18px;margin-bottom:16px}
.cl-bloc h3{margin:0 0 12px;font-size:16px}
.cl-cartes{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:12px;margin:10px 0 14px}
.cl-carte{border:1px solid var(--bord);border-radius:10px;padding:12px 14px}.cl-carte b{display:block;font-size:20px}.cl-carte span{color:var(--gris);font-size:12px}
.cl-carte.neuf{border-top:4px solid #2e9c8f}
#cl-log{background:#0f2a33;color:#d7e8ee;border-radius:8px;padding:12px 14px;font-family:Consolas,monospace;font-size:12.5px;min-height:90px;white-space:pre-wrap}
.cl-attention{background:#fff4e0;color:#8a5300;border-radius:8px;padding:10px 12px;margin:8px 0}
</style>
<h2>🗓️ Clôture du mois{% if mois %} de {{ mois.lib }}{% endif %}</h2>
<p class="sous">Un clic prépare tout sans rien changer ; vous vérifiez le résumé ; un deuxième clic valide et ouvre le nouveau mois.</p>
{% if msg %}<div class="msg">{{ msg }}</div>{% endif %}{% if err %}<div class="err">{{ err }}</div>{% endif %}
<div class="cl-etapes">
 <div><b>1. Mois écoulé</b>Rapport de recouvrement, rapport flux, KPI (objectif comparé au réalisé), synthèse.</div>
 <div><b>2. Version hors factures récentes</b>Les mêmes rapports sans les factures de moins de 15 jours (option).</div>
 <div><b>3. Présentation et envoi des factures</b>Point recouvrement pour la direction ; liste des factures du mois non reçues par les clients.</div>
 <div><b>4. Nouveau mois</b>Le rapport de fin de mois devient l'ouverture ; KPI d'objectif au format de Hai, moratoires = échéances du mois.</div>
</div>
<div class="cl-bloc">
 <h3>Période en cours</h3>
 <p>Début de la période : <b>{{ debut.strftime('%d/%m/%Y') if debut else '—' }}</b> · fin du mois : <b>{{ fin.strftime('%d/%m/%Y') if fin else '—' }}</b>
 {% if derniere %} · dernière clôture : <b>{{ derniere.lib }}</b> (validée le {{ derniere.valide[8:10] }}/{{ derniere.valide[5:7] }}/{{ derniere.valide[:4] }}){% endif %}</p>
 {% if not mois %}<p class="petit">Le mois en cours n'est pas encore terminé{% if fin %} : la clôture sera proposée à partir du {{ (fin + un_jour).strftime('%d/%m/%Y') }}{% endif %}.
 Vous pouvez quand même la préparer maintenant si besoin.</p>{% endif %}
 {% if job.etat != 'en_cours' %}
 <form method="post" action="{{ url_for('cloture_preparer') }}" class="barre" style="margin-top:10px">
  <label class="petit">Début du nouveau mois</label><input type="date" name="debut" value="{{ debut_propose }}">
  <label class="petit" style="display:flex;gap:6px;align-items:center"><input type="checkbox" name="recentes" value="1" checked> version hors factures de moins de 15 jours</label>
  <button type="submit">{{ 'Refaire la préparation' if resume else '1. Préparer la clôture' }}</button>
 </form>
 <p class="petit">Déposez d'abord les extracts Guindy du dernier jour du mois (ou après). Le nouveau mois commence le 1er ; les paiements déjà compris dans le stock d'ouverture ne sont pas comptés deux fois.</p>
 {% endif %}
</div>
{% if job.etat == 'en_cours' or job.log %}<div class="cl-bloc"><h3>Préparation {{ '…' if job.etat == 'en_cours' }}</h3><div id="cl-log">{{ job.log|join('\n') }}</div>
{% if job.erreur %}<div class="err" style="margin-top:10px">{{ job.erreur }}</div>{% endif %}</div>{% endif %}
{% if resume and job.etat != 'en_cours' %}
<div class="cl-bloc"><h3>Résumé – {{ resume.lib }} (extracts du {{ resume.date }})</h3>
 {% if resume.attention %}<div class="cl-attention">⚠ {{ resume.attention }}</div>{% endif %}
 {% for a in resume.avertissements or [] %}<div class="cl-attention">⚠ {{ a }}</div>{% endfor %}
 <div class="cl-cartes">
  <div class="cl-carte"><b>{{ resume.du|fcfa }}</b><span>FCFA dus en fin de mois</span></div>
  <div class="cl-carte"><b>{{ resume.encaisse|fcfa }}</b><span>FCFA encaissés sur la période</span></div>
  <div class="cl-carte"><b>{{ resume.objectif|fcfa }}</b><span>objectif du mois</span></div>
  <div class="cl-carte"><b>{{ ((resume.encaisse_stock / resume.objectif * 100) if resume.objectif else 0)|round|int }} %</b><span>taux d'atteinte (encaissé sur le stock / objectif)</span></div>
  {% if resume.recentes %}<div class="cl-carte"><b>{{ resume.recentes.du|fcfa }}</b><span>dû hors {{ resume.recentes.n }} factures de moins de 15 jours</span></div>{% endif %}
  {% if resume.envoi %}<div class="cl-carte"><b>{{ resume.envoi.non_recues + resume.envoi.non_envoyees }}</b><span>facture(s) du mois non reçue(s) ou non envoyée(s) · {{ resume.envoi.a_corriger }} adresse(s) à corriger</span></div>{% endif %}
  <div class="cl-carte neuf"><b>{{ resume.nouvel_objectif.total|fcfa }}</b><span>objectif de {{ resume.nouvel_objectif.lib }}{% if resume.nouvel_objectif.moratoires %} ({{ resume.nouvel_objectif.moratoires }} moratoire(s) ajusté(s)){% endif %}</span></div>
 </div>
 <table style="width:auto"><thead><tr><th>Portefeuille</th><th class="num">Objectif {{ resume.lib }}</th><th class="num">Recouvré</th><th class="num">Taux</th><th class="num">Objectif {{ resume.nouvel_objectif.lib }} (règle normale)</th></tr></thead><tbody>
 {% for x in resume.kpi %}{% set n = resume.nouvel_objectif.par_pic|selectattr('pic','equalto',x.pic)|list %}
 <tr><td>{{ x.pic }}</td><td class="num">{{ x.objectif|fcfa }}</td><td class="num">{{ x.recouvre|fcfa }}</td><td class="num">{{ ((x.taux or 0)*100)|round|int }} %</td><td class="num">{{ n[0].objectif|fcfa if n }}</td></tr>{% endfor %}
 </tbody></table>
 <h3 style="margin-top:18px">Fichiers préparés ({{ resume.fichiers|length }})</h3>
 <ul>{% for f in resume.fichiers %}<li><a href="{{ url_for('cloture_fichier', nom=f) }}">{{ f }}</a></li>{% endfor %}</ul>
 <form method="post" action="{{ url_for('cloture_valider') }}" class="barre" style="margin-top:10px">
  <button type="submit" onclick="return confirm('Valider la clôture ? Le rapport de fin de mois devient l\'ouverture et le nouveau mois commence le {{ resume.nouveau_debut }}.')">2. Valider la clôture et ouvrir {{ resume.nouvel_objectif.lib }}</button>
  <span class="petit">Les fichiers seront rangés dans sorties\Pour {{ dest }}\Clôture {{ resume.lib }}, avec un zip prêt à envoyer.</span>
 </form>
</div>{% endif %}
{% if historique %}<div class="cl-bloc"><h3>Clôtures validées</h3><table style="width:auto"><thead><tr><th>Mois</th><th>Extracts du</th><th class="num">Dû</th><th class="num">Encaissé</th><th class="num">Objectif</th><th class="num">Objectif suivant</th><th>Validée le</th></tr></thead><tbody>
{% for k, c in historique %}<tr><td>{{ c.lib }}</td><td>{{ c.date }}</td><td class="num">{{ c.du|fcfa }}</td><td class="num">{{ c.encaisse|fcfa }}</td><td class="num">{{ c.objectif|fcfa }}</td><td class="num">{{ c.nouvel_objectif|fcfa if c.nouvel_objectif }}</td><td>{{ c.valide[8:10] }}/{{ c.valide[5:7] }}/{{ c.valide[:4] }}</td></tr>{% endfor %}
</tbody></table></div>{% endif %}
{% if job.etat == 'en_cours' %}<script>
setInterval(()=>fetch('{{ url_for('cloture_etat') }}').then(r=>r.json()).then(j=>{document.getElementById('cl-log').textContent=j.log.join('\n');if(j.etat!=='en_cours')location.reload();}),1500);
</script>{% endif %}
{% endblock %}"""

BANDEAU = r"""{% set cl = cloture_a_faire() %}{% if cl %}<div style="display:flex;gap:10px;align-items:center;background:#fff;border:1px solid #bfe3df;border-left:5px solid #2e9c8f;border-radius:8px;padding:10px 14px;margin-bottom:14px">
<b>🗓️ Le mois de {{ cl.lib }} est terminé</b><span class="petit">Clôturez-le et fixez l'objectif du mois suivant en un clic.</span>
<a class="btn" style="margin-left:auto" href="{{ url_for('cloture') }}">Clôturer</a></div>{% endif %}"""


def installer(app, rendre, m, ETAT):
    app.jinja_loader.mapping['cloture'] = PAGE
    app.jinja_loader.mapping['cloture_bandeau'] = BANDEAU

    def _a_faire():
        try:
            return a_cloturer()
        except Exception:
            return None
    app.jinja_env.globals['cloture_a_faire'] = _a_faire

    def fichiers():
        f = m.fichiers_donnees(ETAT.get('cfg') or m.charger_config())
        return {k: v for k, v in f.items() if isinstance(v, str)}

    def dest():
        try:
            import kapfay_rapports
            return kapfay_rapports.DEST
        except Exception:
            return 'Hai'

    def _date_extracts():
        """Date de l'extract des factures (sans tout recharger) : la plus grande date de facture."""
        f = fichiers().get('factures')
        if not f:
            return None
        k = (f, os.path.getmtime(f))
        if _C.get('fx') != k:
            try:
                import rec_moteur as M
                fac = M.lire(f, header=4)
                _C['fd'] = M._dates(fac['Date']).max().date()
            except Exception:
                _C['fd'] = None
            _C['fx'] = k
        return _C['fd']

    @app.route('/cloture')
    def cloture():
        d0 = debut_periode()
        fin = fin_de_mois(d0) if d0 else None
        T = _date_extracts()
        propose = (fin + dt.timedelta(days=1)) if fin else dt.date.today()   # le nouveau mois commence le 1er
        hist = sorted(clotures().items(), reverse=True)
        return rendre('cloture', titre='Clôture du mois', page='cloture', mois=a_cloturer(), debut=d0, fin=fin, un_jour=dt.timedelta(days=1),
                      debut_propose=propose.isoformat(), resume=resume_prepare(), job=JOB, historique=hist,
                      derniere=hist[0][1] if hist else None, dest=dest(), msg=request.args.get('msg'), err=request.args.get('err'))

    @app.route('/cloture/preparer', methods=['POST'])
    def cloture_preparer():
        if JOB['etat'] == 'en_cours':
            return redirect(url_for('cloture'))
        try:
            d_nv = dt.date.fromisoformat(request.form.get('debut'))
        except Exception:
            return redirect(url_for('cloture', err='Date de début invalide.'))
        f = fichiers()
        manque = [lib for k, lib in (('factures', 'factures'), ('nh', 'notes d\'honoraires'), ('lignes', 'prestations'), ('reglements', 'règlements')) if k not in f]
        if manque:
            return redirect(url_for('cloture', err='Extracts manquants dans Données : ' + ', '.join(manque)))
        JOB.update(etat='en_cours', log=[], erreur=None)
        recentes = bool(request.form.get('recentes'))

        def tache():
            try:
                preparer(f, d_nv, recentes, JOB['log'].append)
                JOB['etat'] = 'pret'
            except SystemExit as e:
                JOB.update(etat='erreur', erreur=str(e).strip())
            except PermissionError as e:
                JOB.update(etat='erreur', erreur=f"Un fichier est ouvert dans Excel : fermez-le puis recommencez ({e}).")
            except Exception as e:
                logging.exception('Clôture du mois')
                JOB.update(etat='erreur', erreur=f"{e}\n{traceback.format_exc(limit=2)}")
        threading.Thread(target=tache, daemon=True).start()
        return redirect(url_for('cloture'))

    @app.route('/cloture/etat')
    def cloture_etat():
        return jsonify({'etat': JOB['etat'], 'log': JOB['log'][-30:], 'erreur': JOB['erreur']})

    @app.route('/cloture/fichier/<path:nom>')
    def cloture_fichier(nom):
        res = resume_prepare()
        if not res or nom not in res['fichiers']:
            return redirect(url_for('cloture', err='Fichier introuvable.'))
        return send_file(os.path.join(STAGING, res['cle'], 'fichiers', nom), as_attachment=True, download_name=nom)

    @app.route('/cloture/valider', methods=['POST'])
    def cloture_valider():
        try:
            res = valider(dest())
        except PermissionError as e:
            return redirect(url_for('cloture', err=f"Un fichier est ouvert dans Excel : fermez-le puis validez à nouveau ({e})."))
        except Exception as e:
            logging.exception('Validation de la clôture')
            return redirect(url_for('cloture', err=f"Validation impossible : {e}"))
        JOB.update(etat='repos', log=[], erreur=None)
        try:
            rr = os.path.join(REC, 'dernier_resultat.json')
            if os.path.exists(rr):
                os.remove(rr)
        except Exception:
            pass
        return redirect(url_for('cloture', msg=f"Clôture de {res['lib']} validée. Nouveau mois ouvert le {dt.date.fromisoformat(res['nouveau_debut']):%d/%m/%Y}. "
                                               f"Fichiers rangés dans : {res['dossier']}"))
