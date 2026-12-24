# -*- coding: utf-8 -*-
"""Fichier Excel des moratoires (recouvrement/Moratoires_KapFay.xlsx) : c'est lui qui fait foi.

L'utilisatrice y saisit les plans, les échéances particulières, les paiements reçus (pointage) et les promesses.
KapFay le relit dès qu'il change ; il n'écrit jamais dedans (sauf pour le créer la première fois).
"""
import datetime as dt
import os

import dossiers_calcul as C

FEUILLES = ('Plans', 'Échéances', 'Paiements', 'Promesses')
STATUTS_PLAN = {'proposé': 'propose', 'propose': 'propose', 'validé': 'valide', 'valide': 'valide', 'signé': 'actif', 'signe': 'actif',
                'actif': 'actif', 'soldé': 'solde', 'solde': 'solde', 'refusé': 'refuse', 'refuse': 'refuse', 'caduc': 'caduc'}
PERIODES = {'mensuel': 'mensuel', 'mensuels': 'mensuel', 'trimestriel': 'trimestriel', 'trimestriels': 'trimestriel',
            'annuel': 'annuel', 'annuels': 'annuel', 'aucun': 'aucun', '': 'aucun'}
RYTHMES = {'fin de mois': 'fin_mois', 'jour fixe': 'jour_fixe', 'dates libres': 'libre'}

COLONNES = {
    'Plans': [('Code client', 12, 'Obligatoire. Ex. A0623'), ('Client', 30, 'Rempli tout seul'), ('Statut du plan', 13, 'Proposé, Validé, Signé, Soldé, Refusé ou Caduc'),
              ('Date de signature', 13, 'Le suivi démarre à la signature'), ('Dû arrêté (FCFA)', 15, 'Montant à apurer'), ('Arrêté au', 12, 'Date du montant dû'),
              ('Honoraires (FCFA)', 14, "Honoraires qui s'ajoutent au dû"), ('Périodicité des honoraires', 14, 'Mensuel, Trimestriel, Annuel ou Aucun'),
              ('Facturés en', 13, 'Fin de période ou Début de période'), ('Acompte (FCFA)', 13, 'Facultatif'), ("Date de l'acompte", 13, 'Facultatif'),
              ('Première échéance', 13, 'Obligatoire sauf si les échéances sont dans l’onglet Échéances'), ('Échéances suivantes', 14, 'Fin de mois, Jour fixe ou Dates libres'),
              ('Jour fixe', 9, 'Si « Jour fixe » : ex. 15'), ('Versement par échéance (FCFA)', 16, 'Montant de chaque échéance'), ('Commentaire', 40, '')],
    'Échéances': [('Code client', 12, 'Seulement pour un plan aux dates ou montants particuliers'), ('Client', 30, 'Rempli tout seul'),
                  ('Date', 12, 'Date de l’échéance'), ('Montant (FCFA)', 14, 'Montant à payer'), ('Libellé', 18, 'Ex. Acompte'), ('Commentaire', 40, '')],
    'Paiements': [('Code client', 12, 'Obligatoire'), ('Client', 30, 'Rempli tout seul'), ('Date du paiement', 13, 'Date de réception'),
                  ('Montant (FCFA)', 14, 'Montant reçu'), ('Mode', 12, 'Chèque, Virement, Wave, Orange Money, Espèces, Autre'),
                  ('Référence', 18, 'N° de chèque, de virement…'), ('Échéance concernée', 13, 'Facultatif : date de l’échéance'), ('Commentaire', 40, '')],
    'Promesses': [('Code client', 12, 'Obligatoire'), ('Client', 30, 'Rempli tout seul'), ("Date de l'échange", 13, 'Date de la promesse'),
                  ('Interlocuteur', 22, 'Ex. M. Diallo, gérant'), ('Canal', 11, 'Appel, Mail, Visite, WhatsApp, Courrier'),
                  ('Montant promis (FCFA)', 15, ''), ('Date promise', 12, 'Date limite annoncée'), ("Résumé de l'échange", 50, 'Repris dans le mail d’accusé de réception')],
}
LISTES = {'Statut': ['Proposé', 'Validé', 'Signé', 'Soldé', 'Refusé', 'Caduc'], 'Periode': ['Mensuel', 'Trimestriel', 'Annuel', 'Aucun'],
          'Moment': ['Fin de période', 'Début de période'], 'Rythme': ['Fin de mois', 'Jour fixe', 'Dates libres'],
          'Mode': ['Chèque', 'Virement', 'Wave', 'Orange Money', 'Espèces', 'Autre'], 'Canal': ['Appel', 'Mail', 'Visite', 'WhatsApp', 'Courrier']}
LIGNES = 300


# ======================================================================= création du modèle
def creer_modele(chemin, clients=(), plans=(), echeances=(), paiements=(), promesses=()):
    """Crée le fichier. clients : [(code, nom)] ; plans… : listes de lignes dans l'ordre des colonnes."""
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.worksheet.datavalidation import DataValidation

    bleu, clair, jaune = PatternFill('solid', fgColor='135565'), PatternFill('solid', fgColor='EEF2F7'), PatternFill('solid', fgColor='FFFBEA')
    fin = Side(style='thin', color='DDE3EA')
    wb = openpyxl.Workbook()

    # ---- mode d'emploi
    me = wb.active
    me.title = "Mode d'emploi"
    lignes = [
        ('MORATOIRES ET PROMESSES – FICHIER DE SAISIE KAPFAY', True, 15),
        ('Ce fichier fait foi pour les moratoires : KapFay le relit dès que vous l’enregistrez. Rien n’est envoyé ailleurs.', False, 11),
        ('', False, 11),
        ('1. Onglet Plans : une ligne par plan de règlement.', True, 11),
        ('   Remplissez le code client (le nom se met tout seul), le dû, les honoraires, la première échéance et le versement.', False, 11),
        ('   KapFay calcule l’échéancier avec la même règle que vos plans : restant = restant précédent + honoraires − versement.', False, 11),
        ('   Passez le statut à « Signé » avec la date de signature : le suivi et les alertes démarrent.', False, 11),
        ('   Un avenant : changez la ligne (nouveau versement, nouvelle date) et notez-le en commentaire. Une ligne par client.', False, 11),
        ('2. Onglet Échéances (facultatif) : pour un plan aux dates ou montants particuliers.', True, 11),
        ('   Si un client a des lignes ici, KapFay prend ces échéances telles quelles au lieu de les calculer.', False, 11),
        ('3. Onglet Paiements : chaque paiement reçu au titre du moratoire (pointage).', True, 11),
        ('   C’est ce pointage qui coche les échéances. Les règlements Guindy non pointés sont seulement signalés dans KapFay.', False, 11),
        ('   Un client sans aucun paiement pointé est suivi avec les règlements Guindy, en attendant.', False, 11),
        ('4. Onglet Promesses : une ligne par promesse de règlement.', True, 11),
        ('', False, 11),
        ('Les cellules jaunes sont à remplir. Les listes déroulantes donnent les valeurs possibles.', False, 11),
        ('Ne renommez pas les onglets ni les titres de colonnes. Fermez le fichier avant de cliquer « Relire » dans KapFay si un message le demande.', False, 11),
    ]
    for i, (t, g, s) in enumerate(lignes, 1):
        c = me.cell(i, 1, t)
        c.font = Font(bold=g, size=s, color='102E38' if g else '1D2733')
    me.column_dimensions['A'].width = 120

    # ---- listes
    li = wb.create_sheet('Listes')
    for j, (nom, vals) in enumerate(LISTES.items(), 1):
        li.cell(1, j, nom)
        for i, v in enumerate(vals, 2):
            li.cell(i, j, v)
    li.sheet_state = 'hidden'

    # ---- clients (pour remplir le nom tout seul)
    cl = wb.create_sheet('Clients')
    cl.append(['Code client', 'Client'])
    for c in cl[1]:
        c.font, c.fill = Font(bold=True, color='FFFFFF'), bleu
    for code, nom in sorted(clients, key=lambda x: str(x[1])):
        cl.append([code, nom])
    cl.column_dimensions['A'].width, cl.column_dimensions['B'].width = 12, 45
    n_cl = max(cl.max_row, 2)

    def col_liste(nom):
        j = list(LISTES).index(nom) + 1
        L = openpyxl.utils.get_column_letter(j)
        return f"Listes!${L}$2:${L}${len(LISTES[nom]) + 1}"

    validations = {
        'Plans': {3: 'Statut', 8: 'Periode', 9: 'Moment', 13: 'Rythme'},
        'Paiements': {5: 'Mode'}, 'Promesses': {5: 'Canal'}, 'Échéances': {},
    }
    dates = {'Plans': (4, 6, 11, 12), 'Échéances': (3,), 'Paiements': (3, 7), 'Promesses': (3, 7)}
    montants = {'Plans': (5, 7, 10, 15), 'Échéances': (4,), 'Paiements': (4,), 'Promesses': (6,)}
    donnees = {'Plans': plans, 'Échéances': echeances, 'Paiements': paiements, 'Promesses': promesses}

    for f in FEUILLES:
        ws = wb.create_sheet(f)
        cols = COLONNES[f]
        for j, (titre, larg, aide) in enumerate(cols, 1):
            c = ws.cell(1, j, titre)
            c.font, c.fill = Font(bold=True, color='FFFFFF'), bleu
            c.alignment = Alignment(wrap_text=True, vertical='center', horizontal='center')
            a = ws.cell(2, j, aide)
            a.font, a.fill = Font(italic=True, size=9, color='6B7685'), clair
            a.alignment = Alignment(wrap_text=True, vertical='top')
            ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = larg
        ws.row_dimensions[1].height = 34
        ws.row_dimensions[2].height = 30
        ws.freeze_panes = 'C3'
        for i, ligne in enumerate(donnees[f] or [], 3):
            for j, v in enumerate(ligne, 1):
                if j == 2:
                    continue
                if v not in (None, ''):
                    ws.cell(i, j, v)
        for r in range(3, LIGNES + 3):
            ws.cell(r, 2, f'=IF(A{r}="","",IFERROR(VLOOKUP(A{r},Clients!$A$2:$B${n_cl},2,FALSE),"⚠ code inconnu"))')
            ws.cell(r, 2).font = Font(color='44505E')
            for j in range(1, len(cols) + 1):
                c = ws.cell(r, j)
                c.border = Border(bottom=fin)
                if j != 2:
                    c.fill = jaune
                if j in dates[f]:
                    c.number_format = 'DD/MM/YYYY'
                if j in montants[f]:
                    c.number_format = '#,##0'
        for j, nom in validations[f].items():
            dv = DataValidation(type='list', formula1='=' + col_liste(nom), allow_blank=True, showErrorMessage=False)
            L = openpyxl.utils.get_column_letter(j)
            dv.add(f'{L}3:{L}{LIGNES + 2}')
            ws.add_data_validation(dv)
        for j in dates[f]:
            dv = DataValidation(type='date', operator='greaterThan', formula1='DATE(2020,1,1)', allow_blank=True,
                                showErrorMessage=True, errorTitle='Date', error='Saisissez une date (JJ/MM/AAAA).')
            L = openpyxl.utils.get_column_letter(j)
            dv.add(f'{L}3:{L}{LIGNES + 2}')
            ws.add_data_validation(dv)
        ws.auto_filter.ref = f"A1:{openpyxl.utils.get_column_letter(len(cols))}{LIGNES + 2}"
    wb.move_sheet('Clients', offset=10)
    wb.active = 1
    os.makedirs(os.path.dirname(chemin) or '.', exist_ok=True)
    import kap_excel
    kap_excel.harmoniser(wb)
    wb.save(chemin)
    return chemin


# ======================================================================= lecture
def _txt(v):
    return '' if v is None else str(v).strip()


def lire(chemin):
    """Renvoie {'plans': {code: plan}, 'echeances': {code: [...]}, 'paiements': {code: [...]}, 'promesses': {code: [...]},
    'erreurs': [texte], 'lignes': n}."""
    import openpyxl
    res = {'plans': {}, 'echeances': {}, 'paiements': {}, 'promesses': {}, 'erreurs': [], 'lignes': 0}
    if not chemin or not os.path.isfile(chemin):
        return res
    wb = openpyxl.load_workbook(chemin, data_only=True, read_only=True)

    def feuille(nom):
        if nom not in wb.sheetnames:
            res['erreurs'].append(f"Onglet « {nom} » introuvable.")
            return []
        ws = wb[nom]
        out = []
        for i, row in enumerate(ws.iter_rows(min_row=3, values_only=True), 3):
            if not row or not _txt(row[0]):
                continue
            out.append((i, row))
        return out

    def err(f, i, t):
        res['erreurs'].append(f"{f}, ligne {i} : {t}")

    for i, r in feuille('Plans'):
        r = list(r) + [None] * 16
        code = _txt(r[0]).upper()
        st = STATUTS_PLAN.get(_txt(r[2]).lower(), '')
        if not st:
            err('Plans', i, f"statut « {_txt(r[2])} » inconnu (Proposé, Validé, Signé, Soldé, Refusé, Caduc)")
            continue
        per = PERIODES.get(_txt(r[7]).lower())
        if per is None:
            err('Plans', i, f"périodicité « {_txt(r[7])} » inconnue")
            per = 'aucun'
        p = {'du': C.montant(r[4]), 'date_arrete': C.iso(C.en_date(r[5])), 'hon_montant': C.montant(r[6]), 'hon_period': per,
             'hon_moment': 'debut' if 'début' in _txt(r[8]).lower() or 'debut' in _txt(r[8]).lower() else 'fin',
             'acompte': C.montant(r[9]) > 0, 'acompte_montant': C.montant(r[9]), 'date_signature': C.iso(C.en_date(r[10]) or C.en_date(r[3])),
             'premiere': C.iso(C.en_date(r[11])), 'rythme': RYTHMES.get(_txt(r[12]).lower(), 'fin_mois'),
             'jour': int(C.montant(r[13]) or 0) or None, 'valeur': C.montant(r[14]), 'arrondi': 1000}
        res['plans'][code] = {'ligne': i, 'statut': st, 'date_signature': C.iso(C.en_date(r[3])), 'params': p,
                              'commentaire': _txt(r[15])}
        res['lignes'] += 1
    for i, r in feuille('Échéances'):
        code = _txt(r[0]).upper()
        d, m_ = C.en_date(r[2]), C.montant(r[3])
        if not d or not m_:
            err('Échéances', i, 'date ou montant manquant')
            continue
        res['echeances'].setdefault(code, []).append({'date': C.iso(d), 'montant': m_, 'libelle': _txt(r[4]), 'honoraires': 0})
        res['lignes'] += 1
    for i, r in feuille('Paiements'):
        r = list(r) + [None] * 8
        code = _txt(r[0]).upper()
        d, m_ = C.en_date(r[2]), C.montant(r[3])
        if not d or not m_:
            err('Paiements', i, 'date ou montant manquant')
            continue
        res['paiements'].setdefault(code, []).append({'date': d, 'montant': m_, 'mode': _txt(r[4]), 'reference': _txt(r[5]),
                                                       'echeance': C.iso(C.en_date(r[6])), 'commentaire': _txt(r[7])})
        res['lignes'] += 1
    for i, r in feuille('Promesses'):
        r = list(r) + [None] * 8
        code = _txt(r[0]).upper()
        if not C.montant(r[5]) or not C.en_date(r[6]):
            err('Promesses', i, 'montant ou date promise manquant')
            continue
        res['promesses'].setdefault(code, []).append({
            'id': f"xl{i}", 'date_emission': C.iso(C.en_date(r[2]) or C.en_date(r[6])), 'interlocuteur': _txt(r[3]), 'canal': _txt(r[4]),
            'montant': C.montant(r[5]), 'date_promise': C.iso(C.en_date(r[6])), 'resume': _txt(r[7]), 'source': 'excel'})
        res['lignes'] += 1
    if 'Clients' in wb.sheetnames:
        for row in wb['Clients'].iter_rows(min_row=2, values_only=True):
            if row and _txt(row[0]):
                res.setdefault('noms', {})[_txt(row[0]).upper()] = _txt(row[1])
    wb.close()

    # échéanciers : ceux de l'onglet Échéances, sinon calculés
    for code, pl in list(res['plans'].items()):
        p = pl['params']
        ech = sorted(res['echeances'].get(code, []), key=lambda e: e['date'])
        if ech:
            restant = p['du'] or sum(e['montant'] for e in ech)
            if not p['du']:
                p['du'] = restant
            prec = C.en_date(p['date_arrete']) or C.en_date(ech[0]['date'])
            if not p['date_arrete']:
                p['date_arrete'] = C.iso(prec - dt.timedelta(days=1))
                prec = C.en_date(p['date_arrete'])
            for e in ech:
                d = C.en_date(e['date'])
                e['honoraires'] = round(C.honoraires_entre(p, prec, d))
                restant += e['honoraires'] - e['montant']
                e['restant'] = round(max(restant, 0))
                prec = d
            pl['echeances'] = ech
        else:
            if not p['du'] or not p['premiere'] or (not p['valeur'] and p['rythme'] != 'libre'):
                err('Plans', pl['ligne'], 'dû, première échéance ou versement manquant (ou ajoutez les échéances dans l’onglet Échéances)')
                del res['plans'][code]
                continue
            if not p['date_arrete']:
                p['date_arrete'] = C.iso(C.en_date(p['premiere']) - dt.timedelta(days=1))
            try:
                lignes = C.echeancier(p, p['valeur'])
            except C.ErreurPlan as ex:
                err('Plans', pl['ligne'], str(ex))
                del res['plans'][code]
                continue
            pl['echeances'] = [{'date': C.iso(l_['date']), 'libelle': l_['libelle'], 'honoraires': l_['honoraires'],
                                'montant': l_['montant'], 'restant': l_['restant']} for l_ in lignes]
        p['compter_depuis'] = C.iso((C.en_date(p['date_arrete']) or dt.date.today()) + dt.timedelta(days=1))
    return res


def ecrire_statut(chemin, ligne, statut, date_signature=None):
    """Change le statut d'un plan dans l'onglet Plans (colonne C), et la date de signature (colonne D) si elle est donnée.
    Seule exception à la règle « KapFay n'écrit pas dans l'Excel » : uniquement sur clic de l'utilisatrice.
    Une copie de sauvegarde est faite avant chaque écriture. Lève PermissionError si le fichier est ouvert dans Excel."""
    import shutil
    import openpyxl
    sauv = os.path.join(os.path.dirname(chemin), 'sauvegarde_moratoires')
    os.makedirs(sauv, exist_ok=True)
    base = os.path.splitext(os.path.basename(chemin))[0]
    shutil.copy2(chemin, os.path.join(sauv, f"{base} - {dt.datetime.now():%Y-%m-%d %Hh%M%S}.xlsx"))
    wb = openpyxl.load_workbook(chemin)
    ws = wb['Plans']
    ws.cell(row=int(ligne), column=3).value = statut
    if date_signature:
        c = ws.cell(row=int(ligne), column=4)
        c.value = date_signature
        c.number_format = 'DD/MM/YYYY'
    wb.save(chemin)
