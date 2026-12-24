# -*- coding: utf-8 -*-
"""Moteur de calcul du recouvrement KAP à partir des extracts Guindy."""
import os, re, glob, warnings
import pandas as pd, numpy as np
warnings.filterwarnings('ignore')

CATS = ['A - Faible', 'B - Modéré', 'C - Élevé', 'D - Critique']
TRANCHES = ['0-45 j', '46-60 j', '61-90 j', '91+ j']
from kapfay_local import RECOUVREUSES as PICS  # noms gardés hors du code (recouvrement/parametres_locaux.json)
NA = 'NON AFFECTÉ'


def tranche(j):
    return TRANCHES[0] if j <= 45 else TRANCHES[1] if j <= 60 else TRANCHES[2] if j <= 90 else TRANCHES[3]


def categorie(j):
    return CATS[TRANCHES.index(tranche(j))]


def fmt_d(d):
    return pd.Timestamp(d).strftime('%d/%m/%Y')


# ------------------------------------------------------------------ paramètres
class Params:
    def __init__(self, path):
        self.path = path
        p = pd.read_excel(path, sheet_name='Paramètres', header=None)
        kv = {str(k).strip(): v for k, v in zip(p[0], p[1]) if pd.notna(k)}
        self.debut = pd.Timestamp(kv['Date de début de la période (1er jour des encaissements)'])
        self.seuil = float(kv.get("Seuil 'Partiellement payé' considéré soldé (XOF)", 500))
        self.taux_cat = {c: float(kv[f'Objectif catégorie {c}']) for c in CATS}
        self.taux_tr = {t: float(kv[f'Objectif tranche {t}']) for t in TRANCHES}
        self.conseil_resp = str(kv.get('Responsable KAP CONSEIL', ''))
        r = pd.read_excel(path, sheet_name='Répartition', header=0, dtype=str)
        r = r.dropna(subset=['Code client'])
        r['Code client'] = r['Code client'].str.strip()
        r['Responsable (PIC)'] = r['Responsable (PIC)'].fillna(NA).str.strip().str.upper()
        r['Statut client'] = r['Statut client'].fillna('Actif').str.strip()
        self.rep = r.drop_duplicates('Code client', keep='last').set_index('Code client')
        t = pd.read_excel(path, sheet_name='Types de service', header=0, dtype=str).dropna(subset=['Libellé'])
        self.types_exact = {self._norm(a): b.strip() for a, b in zip(t['Libellé'], t['Type de service'])}
        k = pd.read_excel(path, sheet_name='Mots-clés', header=0, dtype=str).dropna(subset=['Mot-clé'])
        self.types_kw = [(self._norm(a), b.strip()) for a, b in zip(k['Mot-clé'], k['Type de service'])]
        self.type_defaut = 'Honoraire'
        order = list(dict.fromkeys(list(t['Type de service'].str.strip()) + [b for _, b in self.types_kw]))
        base = ['Honoraire', 'ETAT 1024', 'Bilan', 'VISA FISCAL', 'PVAGO', 'Audit', 'CAC', 'CGU/CGF', 'Hebergement', 'Quitus', 'Hors Contrat']
        self.types = base + [x for x in order if x not in base]

    @staticmethod
    def _norm(s):
        return re.sub(r'\s+', ' ', str(s)).strip().lower()

    def type_service(self, lib):
        n = self._norm(lib)
        if n in self.types_exact:
            return self.types_exact[n], True
        for k, t in self.types_kw:
            if k in n:
                return t, True
        return self.type_defaut, False

    def pic(self, cc):
        return self.rep['Responsable (PIC)'].get(cc, NA)

    def statut(self, cc):
        return self.rep['Statut client'].get(cc, 'Actif')


# ------------------------------------------------------------------ extracts
try:
    import python_calamine  # noqa: F401  lecture Excel bien plus rapide
    _ENGINE = 'calamine'
except Exception:
    _ENGINE = None


def lire(path, **kw):
    if _ENGINE:
        try:
            return pd.read_excel(path, engine=_ENGINE, **kw)
        except Exception:
            pass
    return pd.read_excel(path, **kw)


def _date_extract(path):
    try:
        raw = lire(path, header=None, nrows=4)
        for v in raw[0].tolist():
            v = str(v)
            m = re.search(r'(\d{2})-(\d{2})-(\d{4})', v)
            if m:
                return pd.Timestamp(f'{m.group(3)}-{m.group(2)}-{m.group(1)}')
    except Exception:
        pass
    return pd.Timestamp(os.path.getmtime(path), unit='s').normalize()


def _num_col(df, *noms):
    """Colonne numérique (première trouvée parmi les noms), 0 si absente."""
    for nm in noms:
        if nm in df.columns:
            return pd.to_numeric(df[nm], errors='coerce').fillna(0)
    return pd.Series(0.0, index=df.index)


def _kind(cols, codes):
    c = set(cols)
    if "N° facture / note d'honoraires" in c:
        return 'paiements'
    if 'Numéro de pièce' in c:
        return 'reglements'
    if 'Personne en Charge' in c:
        return 'repartition'
    nh = codes.astype(str).str.startswith('NH').mean() > 0.8 if len(codes) else False
    if 'Restant' in c:
        return 'nh_soldes' if nh else 'factures'
    if 'Libellé' in c and ('TOTAL TTC' in c or 'Total TTC' in c):
        return 'prest_nh' if (nh and 'Note honoraire' not in c) else 'prest_fact'
    return None


def charger_extracts(dossier, log=print):
    """Repère chaque extract par ses colonnes ; garde le plus récent de chaque type.
    'dossier' : un dossier, ou une liste de chemins de fichiers."""
    found = {}
    chemins = dossier if isinstance(dossier, (list, tuple)) else glob.glob(os.path.join(dossier, '*.xls*'))
    for p in chemins:
        if os.path.basename(p).startswith('~$'):
            continue
        try:
            d = lire(p, header=4)
        except Exception as e:
            log(f'  ! fichier illisible ignoré : {os.path.basename(p)} ({e})')
            continue
        d = d.dropna(how='all')
        k = _kind([str(x).strip() for x in d.columns], d.iloc[:, 0] if len(d.columns) else pd.Series([], dtype=str))
        if k is None:
            # suivi des relances ?
            if 'relance' in os.path.basename(p).lower():
                found.setdefault('relances', []).append((pd.Timestamp(os.path.getmtime(p), unit='s'), p, None))
            continue
        d.columns = [str(x).strip() for x in d.columns]
        found.setdefault(k, []).append((_date_extract(p), p, d))
    out = {}
    for k, lst in found.items():
        lst.sort(key=lambda x: (x[0], os.path.getmtime(x[1])))
        dt, p, d = lst[-1]
        out[k] = d
        out[k + '_date'] = dt
        out[k + '_fichier'] = os.path.basename(p)
        log(f'  - {k:<11} : {os.path.basename(p)} (du {fmt_d(dt)})')
    return out


def _dates(s):
    return pd.to_datetime(s.astype(str).str.strip(), format='%d/%m/%Y', errors='coerce').fillna(
        pd.to_datetime(s, dayfirst=True, errors='coerce'))


# ------------------------------------------------------------------ paiements
CANAL = {'chèque': 'Chèque', 'cheque': 'Chèque', 'especes': 'Espèces', 'espèces': 'Espèces', 'virement': 'Virement',
         'wave': 'Mobile money', 'om': 'Mobile money', 'free money': 'Mobile money', 'orange money': 'Mobile money'}


def paiements(ex):
    """Table des paiements : pièce, date, montant, type, canal, caisse/banque, n° règlement, référence, société."""
    reg = ex.get('reglements')
    if reg is not None:
        reg = reg.copy()
        reg['d'] = _dates(reg['Date'])
        reg['piece'] = reg['Numéro de pièce'].astype(str).str.strip()
        reg['cb'] = reg['Caisse'].fillna('').astype(str).str.strip()
        reg.loc[reg.cb == '', 'cb'] = reg['Banque'].fillna('').astype(str).str.strip()
    pf = ex.get('paiements')
    if pf is not None:
        p = pd.DataFrame({
            'piece': pf["N° facture / note d'honoraires"].astype(str).str.strip(),
            'd': _dates(pf['Date du paiement']),
            'montant': pd.to_numeric(pf['Montant payé'], errors='coerce').fillna(0),
            'restant_apres': pd.to_numeric(pf.get('Montant restant'), errors='coerce'),
            'type': pf['Type de paiement'].astype(str).str.strip(),
            'ref': pf.get("Référence du paiement", pd.Series('', index=pf.index)).fillna('').astype(str),
            'societe': pf['Société'].astype(str).str.strip(),
            'client_nom': pf['Client'].astype(str).str.strip()})
        p['reg'] = ''
        p['cb'] = ''
        p['cc_reg'] = ''
        if reg is not None:
            # rapprochement pièce + date + montant
            r2 = reg[['piece', 'd', 'Montant', 'Code', 'cb', 'Code Client']].copy()
            r2['k'] = r2.groupby(['piece', 'd', 'Montant']).cumcount()
            p['k'] = p.groupby(['piece', 'd', 'montant']).cumcount()
            m = p.merge(r2, left_on=['piece', 'd', 'montant', 'k'], right_on=['piece', 'd', 'Montant', 'k'], how='left')
            p['reg'] = m['Code'].fillna('').values
            p['cb'] = m['cb_y'].fillna('').values
            p['cc_reg'] = m['Code Client'].fillna('').values
            p = p.drop(columns='k')
        src = 'paiementfactures'
    elif reg is not None:
        r = reg[reg.piece.str.match(r'^(FACT|NH)-')]
        p = pd.DataFrame({'piece': r.piece, 'd': r.d, 'montant': r['Montant'].astype(float), 'restant_apres': np.nan,
                          'type': r['Type de Paiement'].astype(str), 'ref': r['Réference'].fillna('').astype(str),
                          'societe': r['Société de facturation'].astype(str), 'client_nom': r['Client'].astype(str),
                          'reg': r['Code'], 'cb': r['cb'], 'cc_reg': r['Code Client']})
        src = 'reglements'
    else:
        raise SystemExit("Aucun extract de paiements trouvé (paiementfactures ou reglements).")
    p['canal'] = p['type'].str.lower().map(lambda x: CANAL.get(x, x.title() if x else 'Autre'))
    p.loc[p.cb == '', 'cb'] = 'Non rapproché (' + p['type'] + ')'
    p = p[p.montant != 0].reset_index(drop=True)
    p.attrs['source'] = src
    return p


def avances(ex):
    """Règlements non rattachés à une facture (avances, lignes de crédit LC-, règlements REG- non affectés).
    Les débours (DEB-) sont exclus."""
    reg = ex.get('reglements')
    if reg is None:
        return pd.DataFrame(columns=['piece', 'd', 'montant', 'cc', 'client_nom', 'type', 'cb', 'reg', 'ref'])
    r = reg.copy()
    r['d'] = _dates(r['Date'])
    r['piece'] = r['Numéro de pièce'].astype(str).str.strip()
    r = r[r.piece.str.match(r'^(LC|REG)-')]
    cb = r['Caisse'].fillna('').astype(str).str.strip()
    cb = cb.where(cb != '', r['Banque'].fillna('').astype(str).str.strip())
    out = pd.DataFrame({'piece': r.piece, 'd': r.d, 'montant': pd.to_numeric(r['Montant'], errors='coerce').fillna(0),
                        'cc': r['Code Client'].astype(str).str.strip(), 'client_nom': r['Client'].astype(str),
                        'type': r['Type de Paiement'].astype(str), 'cb': cb.replace('', 'Non rapproché'),
                        'reg': r['Code'].astype(str), 'ref': r['Réference'].fillna('').astype(str)})
    out['canal'] = out['type'].str.lower().map(lambda x: CANAL.get(x, x.title() if x else 'Autre'))
    return out.reset_index(drop=True)


# ------------------------------------------------------------------ documents (factures + NH)
def documents(ex, prm, pay, ref=None):
    """Toutes les factures et NH (hors documents d'avoir), avec état et reste dû actuels."""
    f = ex['factures'].copy()
    f['Code'] = f['Code'].astype(str).str.strip()
    f = f[~f.Code.str.startswith('FACT-AV')]
    f['Date'] = _dates(f['Date'])
    etat = f['Etat Paiement'].astype(str).str.strip().str.replace('Non Payé', 'Non payé')
    nhl = f['Note honoraire'].astype(str).str.strip()
    F = pd.DataFrame({'code': f.Code, 'source': 'Facture', 'nh_liee': nhl.where(~nhl.isin(['--', 'nan', ''])),
                      'entite': f['Entité'].astype(str).str.strip(), 'date': f.Date,
                      'cc': f['Code Client'].astype(str).str.strip(), 'client': f['Client'].astype(str).str.strip(),
                      'ttc': pd.to_numeric(f['Montant'], errors='coerce').fillna(0),
                      'reduc': pd.to_numeric(f['Réduction'], errors='coerce').fillna(0),
                      'deja': pd.to_numeric(f['Montant Déjà Payé'], errors='coerce').fillna(0),
                      'restant': pd.to_numeric(f['Restant'], errors='coerce').fillna(0),
                      'etat': etat, 'avoir': f['Code Avoir'].notna() | (etat == '--')})
    F['annulee'] = etat == '--'
    # NH
    if 'nh_soldes' in ex:
        n = ex['nh_soldes'].copy()
        n['Code'] = n['Code'].astype(str).str.strip()
        et = n.get('Etat Paiement', n.get('État Paiement')).astype(str).str.strip().str.replace('Non Payé', 'Non payé')
        N = pd.DataFrame({'code': n.Code, 'source': "Note d'honoraires", 'nh_liee': np.nan,
                          'entite': n['Entité'].astype(str).str.strip(), 'date': _dates(n['Date']),
                          'cc': n['Code Client'].astype(str).str.strip(), 'client': n['Client'].astype(str).str.strip(),
                          'ttc': _num_col(n, 'Montant', 'TOTAL TTC'),
                          'reduc': _num_col(n, 'Réduction'),
                          'deja': (_num_col(n, 'Montant Déjà Payé') if 'Montant Déjà Payé' in n.columns
                                   else (_num_col(n, 'Montant', 'TOTAL TTC') - _num_col(n, 'Réduction') - _num_col(n, 'Restant')).clip(lower=0)),
                          'restant': _num_col(n, 'Restant'), 'etat': et})
        N_liste = N.drop_duplicates('code')
    else:
        N_liste = None
    if 'prest_nh' in ex:
        n = ex['prest_nh'].copy()
        n['Code'] = n['Code'].astype(str).str.strip()
        ttc_col = 'TOTAL TTC' if 'TOTAL TTC' in n.columns else 'Total TTC'
        et_col = 'État Paiement' if 'État Paiement' in n.columns else 'Etat Paiement'
        N = n.groupby('Code').agg(date=('Date', 'first'), entite=('Entité', 'first'), cc=('Code Client', 'first'),
                                  client=('Client', 'first'), ttc=(ttc_col, 'sum'), etat=(et_col, 'first')).reset_index()
        N = N.rename(columns={'Code': 'code'})
        N['date'] = _dates(N['date'])
        N['etat'] = N.etat.astype(str).str.strip().str.replace('Non Payé', 'Non payé')
        N['cc'] = N.cc.astype(str).str.strip()
        N['source'] = "Note d'honoraires"
        N['nh_liee'] = np.nan
        N['reduc'] = 0.0
        paid = pay.groupby('piece').montant.sum()
        last_rest = pay.dropna(subset=['restant_apres']).sort_values('d').groupby('piece').restant_apres.last()
        N['deja'] = N.code.map(paid).fillna(0)
        rest_part = N.code.map(last_rest).fillna(N.ttc - N.deja).clip(lower=0)
        # Sans l'extract des soldes NH : dans Guindy, un acompte sur NH est saisi comme règlement « REG- » (avance)
        # au nom du client, et la NH prend la date de ce paiement. On déduit donc ces règlements du reste dû.
        adv = avances(ex)
        part = N.etat == 'Partiellement payé'
        if ref is not None:
            rd, rdate = ref
        else:
            rd, rdate = pd.Series(dtype=float), None
        alts = []
        for code, x in N[part].iterrows() if False else N[part].set_index('code').iterrows():
            base = rd.get(code) if code in rd.index else None
            debut_ = rdate if base is not None else x.date - pd.Timedelta(days=120)
            if base is None:
                base = x.ttc - float(pay[pay.piece == code].montant.sum())
            trac = float(pay[(pay.piece == code) & (pay.d >= debut_)].montant.sum()) if base is not None and code in rd.index else 0.0
            av_ = adv[(adv.cc == x.cc) & (adv.d >= debut_) & (adv.d <= x.date + pd.Timedelta(days=1))].montant.sum() if len(adv) else 0.0
            alts.append((code, max(float(base) - trac - float(av_), 0.0)))
        alt = pd.Series(dict(alts)) if alts else pd.Series(dtype=float)
        rest_part = np.where(N.code.isin(alt.index), N.code.map(alt).fillna(0), rest_part)
        N['restant'] = np.where(N.etat == 'Non payé', N.ttc, np.where(part, np.minimum(rest_part, N.ttc), 0))
        if N_liste is not None:
            # la liste des NH (colonne Restant) fait foi ; une NH absente de la liste garde le calcul à partir du détail
            N = pd.concat([N_liste, N[~N.code.isin(set(N_liste.code))]], ignore_index=True)
    else:
        N = N_liste
    N['avoir'] = N.etat == '--'
    N['annulee'] = N.etat == '--'
    D = pd.concat([F, N], ignore_index=True).drop_duplicates('code', keep='first').set_index('code', drop=False)
    D['conseil'] = D.entite.str.upper().str.contains('CONSEIL')
    return D


def lignes_prestations(ex):
    out = []
    for k in ('prest_fact', 'prest_nh'):
        if k not in ex:
            continue
        p = ex[k]
        ttc = 'TOTAL TTC' if 'TOTAL TTC' in p.columns else 'Total TTC'
        out.append(pd.DataFrame({'code': p['Code'].astype(str).str.strip(), 'libelle': p['Libellé'].astype(str).str.strip(),
                                 'ht': pd.to_numeric(p.get('Total HT'), errors='coerce').fillna(0),
                                 'tva': pd.to_numeric(p.get('TVA'), errors='coerce').fillna(0),
                                 'ttc': pd.to_numeric(p[ttc], errors='coerce').fillna(0)}))
    return pd.concat(out, ignore_index=True) if out else pd.DataFrame(columns=['code', 'libelle', 'ht', 'tva', 'ttc'])


# ------------------------------------------------------------------ situation à une date
def situation(ex, prm, pay, T, ref=None):
    """Factures / NH dues à la date T (hors KAP CONSEIL) + prestations ventilées + anomalies."""
    D = documents(ex, prm, pay, ref)
    anomalies = []
    ouvert = D[D.etat.isin(['Non payé', 'Partiellement payé']) & (D.restant > 0)].copy()
    petits = ouvert[(ouvert.etat == 'Partiellement payé') & (ouvert.restant < prm.seuil)]
    ouvert = ouvert.drop(petits.index)
    conseil = ouvert[ouvert.conseil].copy()
    o = ouvert[~ouvert.conseil].copy()
    for x in (o, conseil):
        x['jours'] = (T - x.date).dt.days.clip(lower=0)
        x['tranche'] = x.jours.map(tranche)
    o['pic'] = o.cc.map(prm.pic)
    o['statut'] = o.cc.map(prm.statut)
    o['categorie'] = o.cc.map(o.groupby('cc').jours.max().map(categorie))
    # prestations
    L = lignes_prestations(ex)
    libs_all = L.groupby('code').libelle.agg(lambda s: ' | '.join(dict.fromkeys(s)))
    conseil['libelles'] = libs_all.reindex(conseil.index).fillna('')
    try:  # types / libellés de toutes les pièces (y compris soldées), pour les fiches
        La = L[['code', 'libelle']].dropna().copy()
        La['type'] = La.libelle.map(lambda v: prm.type_service(v)[0])
        tl_all = La.groupby('code').agg(types=('type', lambda s: ' + '.join(dict.fromkeys(s))),
                                        libs=('libelle', lambda s: ' | '.join(dict.fromkeys(s))))
    except Exception:
        tl_all = pd.DataFrame(columns=['types', 'libs'])
    L = L[L.code.isin(o.index)].copy()
    L['type'], L['connu'] = zip(*L.libelle.map(prm.type_service)) if len(L) else ([], [])
    for lib in sorted(L[~L.connu].libelle.unique()):
        anomalies.append(('Libellé sans type de service', lib, f"Classé « {prm.type_defaut} » par défaut : ajouter le libellé dans l'onglet 'Types de service' des paramètres."))
    sans = o.index.difference(L.code.unique())
    for c in sans:
        L = pd.concat([L, pd.DataFrame([{'code': c, 'libelle': '(aucune ligne de prestation dans l\'export)', 'ht': 0, 'tva': 0,
                                         'ttc': o.at[c, 'ttc'] - o.at[c, 'reduc'], 'type': prm.type_defaut, 'connu': False}])], ignore_index=True)
        anomalies.append(('Facture sans ligne de prestation', c, f"Montant dû entièrement classé « {prm.type_defaut} »."))
    # ventilation du reste dû par ligne (la dernière ligne reçoit l'arrondi)
    L['tot'] = L.groupby('code').ttc.transform('sum')
    L['rd'] = L.code.map(o.restant)
    L['du'] = np.where(L.tot != 0, (L.rd * L.ttc / L.tot.replace(0, np.nan)).round(0), 0)
    L['n'] = L.groupby('code').cumcount(ascending=False)
    adj = L.groupby('code').du.sum()
    L.loc[L.n == 0, 'du'] += (L.loc[L.n == 0, 'code'].map(o.restant) - L.loc[L.n == 0, 'code'].map(adj)).values
    L = L.drop(columns=['tot', 'rd', 'n'])
    tl = L.groupby('code').agg(types=('type', lambda s: ' + '.join(dict.fromkeys(s))),
                               libs=('libelle', lambda s: ' | '.join(dict.fromkeys(s))))
    o['types'] = tl.types.reindex(o.index).fillna(prm.type_defaut)
    o['libelles'] = tl.libs.reindex(o.index).fillna('')
    for cc in sorted(o[o.pic == NA].cc.unique()):
        anomalies.append(('Client sans responsable (PIC)', cc, f"{o[o.cc == cc].client.iloc[0]} : ajouter le client dans l'onglet 'Répartition' des paramètres."))
    S = dict(T=T, pieces=o, lignes=L, conseil=conseil, petits=len(petits), anomalies=anomalies, docs=D, types_all=tl_all)
    return S


def clients(S):
    o = S['pieces']
    g = o.groupby('cc').agg(client=('client', 'first'), pic=('pic', 'first'), statut=('statut', 'first'),
                            nb=('code', 'size'), plus_ancienne=('date', 'min'), jours=('jours', 'max'),
                            categorie=('categorie', 'first'), du=('restant', 'sum'))
    for t in TRANCHES:
        g[t] = o[o.tranche == t].groupby('cc').restant.sum().reindex(g.index).fillna(0)
    return g.sort_values('du', ascending=False)


# ------------------------------------------------------------------ rapport précédent / ouverture
def lire_rapport(path):
    """Lit l'onglet '3. Détail factures' d'un rapport de recouvrement (généré par cet outil ou par la direction)."""
    d = lire(path, sheet_name='3. Détail factures', header=4)
    d = d.loc[:, [c for c in d.columns if not str(c).startswith('Unnamed')]]
    d = d[d['N° facture'].astype(str).str.match(r'^(FACT|NH)-')].copy()
    d['N° facture'] = d['N° facture'].astype(str).str.strip()
    d['Date facture'] = pd.to_datetime(d['Date facture'], errors='coerce')
    for c in ['Montant TTC', 'Réduction', 'Déjà payé', 'Reste dû (XOF)', 'Jours de retard']:
        d[c] = pd.to_numeric(d[c], errors='coerce').fillna(0)
    t = lire(path, sheet_name='0. Synthèse', header=None, nrows=4)
    m = re.search(r'(\d{2})/(\d{2})/(\d{4})', ' '.join(str(v) for v in t.values.ravel()))
    dt = pd.Timestamp(f'{m.group(3)}-{m.group(2)}-{m.group(1)}') if m else None
    return d.set_index('N° facture', drop=False), dt


def date_rapport_fichier(p):
    m = re.search(r'(\d{2})-(\d{2})-(\d{4})', os.path.basename(p))
    return pd.Timestamp(f'{m.group(3)}-{m.group(2)}-{m.group(1)}') if m else None


# ------------------------------------------------------------------ période (flux + KPI)
def periode(S, ouverture, prm, pay, debut, T, adv=None, date_ouverture=None):
    """Tableau de passage par facture / NH entre l'ouverture (stock du rapport d'ouverture) et T.
    date_ouverture : date du rapport d'ouverture. Si la période commence ce jour-là ou avant (ex. période au 01/12 avec le
    rapport du 01/12), les paiements datés entre le début et cette date déjà pris en compte dans le stock d'ouverture
    (« Déjà payé ») ne sont pas comptés une deuxième fois ; ceux saisis après l'extract d'ouverture comptent."""
    D = S['docs']
    O = ouverture
    # NH converties : facture(s) portant la NH en 'Note honoraire'
    conv = D[D.nh_liee.notna()].groupby('nh_liee').code.apply(list).to_dict()
    nh_de = {c: nh for nh, lst in conv.items() for c in lst}
    pay = pay.copy()
    pay['cle'] = pay.piece.map(lambda x: nh_de.get(x, x))
    per = pay[(pay.d >= debut) & (pay.d <= T)]
    avant = pay[pay.d < debut]
    enc = per.groupby('cle').montant.sum()
    nb = per.groupby('cle').size()
    dern = per.groupby('cle').d.max()
    p_av = avant.groupby('cle').montant.sum()
    chevauche = date_ouverture is not None and pd.notna(date_ouverture) and debut <= date_ouverture
    p_ouv = per[per.d <= date_ouverture].groupby('cle').montant.sum() if chevauche else pd.Series(dtype=float)

    def etat_actuel(cle):
        """(document actuel, n° actuel, reste dû, annulé, présent, montant net actuel)"""
        lst = conv.get(cle)
        if lst:  # NH convertie
            x = D.loc[lst]
            rest = x.restant.where(~((x.etat == 'Partiellement payé') & (x.restant < prm.seuil)), 0)
            rest = rest.where(x.etat.isin(['Non payé', 'Partiellement payé']), 0).sum()
            nh_open = D.loc[cle] if cle in D.index else None
            if nh_open is not None and nh_open.etat in ('Non payé', 'Partiellement payé'):
                rest += nh_open.restant
            return ', '.join(lst), rest, bool(x.annulee.all()), True, float((x.ttc - x.reduc).sum())
        if cle in D.index:
            x = D.loc[cle]
            rest = x.restant if x.etat in ('Non payé', 'Partiellement payé') else 0
            if x.etat == 'Partiellement payé' and rest < prm.seuil:
                rest = 0
            return '', float(rest), bool(x.annulee), True, float(x.ttc - x.reduc)
        return '', 0.0, False, False, np.nan

    rows = []
    for code, r in O.iterrows():
        nact, fin, ann, pres, net = etat_actuel(code)
        du0 = float(r['Reste dû (XOF)'])
        e = float(enc.get(code, 0))
        if ann:  # facture annulée par avoir : encaissé 0, dû ramené à 0 (paiements éventuels exclus)
            e = 0.0
        elif chevauche and code in p_ouv.index:
            # part des paiements du chevauchement déjà comprise dans le « Déjà payé » du rapport d'ouverture
            w = float(p_ouv[code])
            deja = float(r['Déjà payé']) - float(p_av.get(code, 0))
            e -= min(max(deja, min(w, 0)), max(w, 0))
        av = max(du0 - e, 0) if ann else 0.0
        resid = du0 - e - av - fin
        late = max(float(p_av.get(code, 0)) - float(r['Déjà payé']), 0)
        pa = rev = sup = arr = 0.0
        if abs(resid) >= 0.5:
            if resid > 0 and late > 0:
                pa = min(resid, late); resid -= pa
            if abs(resid) >= 0.5:
                net0 = float(r['Montant TTC'] - r['Réduction'])
                if not pres:
                    sup = resid
                elif abs(resid) < prm.seuil:
                    arr = resid
                elif resid < 0:
                    rev = resid  # trop-perçu / montant revu à la hausse
                elif pd.notna(net) and abs(net0 - net) >= 1:
                    rev = resid
                else:
                    arr = resid
        mvt = ('Annulée par avoir' if av else 'Supprimée de l\'export' if sup else 'Paiement annulé (chèque impayé)' if e < 0 else
               'Soldée' if fin == 0 and e > 0 else 'Paiement partiel' if e > 0 else
               'Soldée sans encaissement' if fin == 0 else 'Sans encaissement')
        rows.append(dict(cle=code, n_actuel=nact, cc=r['Code client'], client=r['Client'], pic0=r['Responsable (PIC)'],
                         cat0=r['Catégorie client'], tr0=r["Tranche d'ancienneté"], date=r['Date facture'],
                         entite=r['Entité'], du0=du0, nouv=0.0, enc=e, avoir=av, p_ant=pa, revision=rev, supp=sup,
                         arrondi=arr, fin=fin, nb=int(nb.get(code, 0)), dernier=dern.get(code, pd.NaT), mvt=mvt, ouverture=True))
    # nouvelles factures / NH
    dans_ouv = set(O.index)
    Dn = D[~D.conseil & ~D.index.isin(dans_ouv) & ~D.index.isin(nh_de.keys())]
    # une facture issue d'une NH : suivie sous la NH
    for code, x in Dn.iterrows():
        nact, fin, ann, pres, net = etat_actuel(code)
        e = 0.0 if ann else float(enc.get(code, 0))
        pav = float(p_av.get(code, 0))
        if x.date >= debut:
            nv = max(net - pav, 0) if pd.notna(net) else 0
            if x.source == "Note d'honoraires" and code in conv:
                nv = max(float(x.ttc) - pav, 0)
        else:
            nv = e + fin  # pièce antérieure non présente à l'ouverture
        if nv == 0 and e == 0 and fin == 0:
            continue
        av = max(nv - e - fin, 0) if ann else 0.0
        resid = nv - e - av - fin
        arr = resid if abs(resid) >= 0.5 else 0.0
        mvt = ('Nouvelle - annulée par avoir' if av else 'Nouvelle - soldée' if fin == 0 and e > 0 else
               'Nouvelle - paiement partiel' if e > 0 else 'Nouvelle - non encaissée')
        rows.append(dict(cle=code, n_actuel=nact, cc=x.cc, client=x.client, pic0=None, cat0='Nouvelle', tr0='Nouvelle',
                         date=x.date, entite=x.entite, du0=0.0, nouv=nv, enc=e, avoir=av, p_ant=0.0, revision=0.0, supp=0.0,
                         arrondi=arr, fin=fin, nb=int(nb.get(code, 0)), dernier=dern.get(code, pd.NaT), mvt=mvt, ouverture=False))
    # pièces payées dans la période mais absentes des exports (NH réglée pas encore convertie, etc.)
    connus = set(r['cle'] for r in rows) | set(D.index)
    inc = per[~per.cle.isin(connus) & ~per.cle.str.contains(r'-KC-')]
    for code, g in inc.groupby('cle'):
        e = float(g.montant.sum())
        cc = next((c for c in g.cc_reg if isinstance(c, str) and c.startswith('A')), '')
        rows.append(dict(cle=code, n_actuel='', cc=cc, client=g.client_nom.iloc[0], pic0=None, cat0='Nouvelle', tr0='Nouvelle',
                         date=g.d.min(), entite=g.societe.iloc[0], du0=0.0, nouv=e, enc=e, avoir=0.0, p_ant=0.0, revision=0.0, supp=0.0,
                         arrondi=0.0, fin=0.0, nb=len(g), dernier=g.d.max(), mvt="Nouvelle - soldée (pièce absente de l'export)", ouverture=False))
    P = pd.DataFrame(rows).set_index('cle', drop=False)
    # Baisses du dû sans paiement rattaché (≥ seuil) : réglées par une avance / ligne de crédit du client.
    # On impute d'abord les avances reçues dans la période (= encaissement), le reste est un paiement antérieur.
    P['avance'] = 0.0
    synth = []
    pool = {}
    if adv is not None and len(adv) and pay.attrs.get('source') == 'reglements':
        a = adv[(adv.d >= debut) & (adv.d <= T)]
        pool = a.groupby('cc').montant.sum().clip(lower=0).to_dict()
    unexpl = (P.p_ant + P.arrondi).where(~P.mvt.str.contains('avoir|Supprimée'), 0)
    idx = P.index[(unexpl >= prm.seuil)]
    # Lignes de crédit (LC-) reçues peu avant le début de période et jamais lettrées : une facture émise après
    # une LC est d'abord réglée par celle-ci (paiement antérieur), pas par une avance reçue dans la période.
    pre = {}
    if adv is not None and len(adv) and pay.attrs.get('source') == 'reglements':
        a0 = adv[(adv.d < debut) & (adv.d >= debut - pd.Timedelta(days=45)) & adv.piece.str.startswith('LC-') & (adv.montant > 0)]
        # LC annulées (montant négatif sur la même pièce) : on les retire
        neg = adv[adv.montant < 0].piece.unique()
        a0 = a0[~a0.piece.isin(neg)]
        for cc_, g_ in a0.sort_values('d').groupby('cc'):
            pre[cc_] = [[d_, float(m_)] for d_, m_ in zip(g_.d, g_.montant)]
    for code in sorted(idx, key=lambda c: (P.at[c, 'date'] if pd.notna(P.at[c, 'date']) else pd.Timestamp(0))):
        u = float(unexpl[code])
        cc = P.at[code, 'cc']
        dt_ = P.at[code, 'date']
        if str(code).startswith('FACT-') and cc in pre and pd.notna(dt_):
            for lc in pre[cc]:
                if u <= 0:
                    break
                if lc[0] <= dt_ and lc[1] > 0:
                    t_ = min(u, lc[1])
                    lc[1] -= t_
                    u -= t_
            u_ant = float(unexpl[code]) - u
        else:
            u_ant = 0.0
        take = min(u, pool.get(cc, 0.0))
        if take > 0:
            pool[cc] -= take
            P.at[code, 'enc'] += take
            P.at[code, 'avance'] = take
            P.at[code, 'nb'] += 1
            aa = adv[(adv.cc == cc) & (adv.d >= debut) & (adv.d <= T)].sort_values('d')
            synth.append(dict(piece=code, cle=code, d=aa.d.iloc[-1], montant=take, restant_apres=np.nan,
                              type=aa['type'].iloc[-1], ref='Avance affectée : ' + ', '.join(aa.piece.unique()[:3]),
                              societe=P.at[code, 'entite'], client_nom=P.at[code, 'client'], reg=', '.join(aa.reg.unique()[:3]),
                              cb=aa.cb.iloc[-1], cc_reg=cc, canal=aa.canal.iloc[-1]))
            if pd.isna(P.at[code, 'dernier']) or aa.d.iloc[-1] > P.at[code, 'dernier']:
                P.at[code, 'dernier'] = aa.d.iloc[-1]
        P.at[code, 'p_ant'] = u - take + u_ant
        P.at[code, 'arrondi'] = 0.0
        if P.at[code, 'fin'] == 0:
            P.at[code, 'mvt'] = ('Nouvelle - soldée' if not P.at[code, 'ouverture'] else 'Soldée') + (' (avance / ligne de crédit)' if take > 0 else ' (paiement antérieur / avance)')
    # Trop-perçu : plus encaissé que dû (souvent un même chèque saisi sur deux factures dans Guindy).
    # On ne compte comme encaissé que le montant dû ; l'excédent est signalé.
    tp = (P.revision < -0.5) & (P.enc > 0)
    trop_percu = [(c, P.at[c, 'client'], -float(P.at[c, 'revision'])) for c in P.index[tp]]
    P.loc[tp, 'enc'] = P.loc[tp, 'enc'] + P.loc[tp, 'revision']
    P.loc[tp, 'revision'] = 0.0
    # libellés de mouvement identiques à ceux des tableaux de référence
    d0 = debut.strftime('%d/%m')

    def _lib(x):
        m_ = x.mvt
        if 'avoir' in m_.lower():
            return 'Avoir'
        if 'Supprimée' in m_:
            return "Supprimée de l'export"
        if 'chèque impayé' in m_:
            return 'Paiement annulé (chèque impayé)'
        if 'paiement antérieur' in m_:
            return f'Paiement antérieur au {d0}'
        if not x.ouverture:
            return 'Nouvelle - soldée' if x.fin == 0 and x.enc > 0 else ('Nouvelle - non encaissée' if x.enc == 0 else 'Encaissée partiellement')
        if x.revision and not x.enc:
            return 'Montant révisé'
        if x.fin == 0:
            return 'Soldée'
        if x.enc > 0:
            return 'Encaissée partiellement'
        return 'Sans mouvement'
    P['mvt'] = P.apply(_lib, axis=1)
    P['pic'] = P.cc.map(prm.pic)
    P['pic0'] = P.pic0.fillna(P.pic)
    P['controle'] = (P.du0 + P.nouv - P.enc - P.avoir - P.p_ant - P.revision - P.supp - P.arrondi - P.fin).round(0)
    # encaissements de la période (détail)
    E = pd.concat([per, pd.DataFrame(synth)], ignore_index=True) if synth else per.copy()
    ok = P.index[P.enc != 0]
    E = E[E.cle.isin(ok)]
    if trop_percu:
        adj = []
        for c_, _, ex_ in trop_percu:
            base_ = E[E.cle == c_].sort_values('d')
            if len(base_):
                y_ = base_.iloc[-1].copy()
                y_['montant'] = -ex_
                y_['ref'] = 'Trop-perçu retiré (même règlement saisi sur plusieurs factures ? à vérifier dans Guindy)'
                adj.append(y_)
        if adj:
            E = pd.concat([E, pd.DataFrame(adj)], ignore_index=True)
    hors = per[~per.cle.isin(ok)].copy()
    hors['motif'] = np.where(hors.cle.isin(P.index), 'Facture annulée par avoir',
                    np.where(hors.cle.map(lambda c: c in D.index and D.at[c, 'conseil']), 'KAP CONSEIL', 'Pièce hors périmètre'))
    E['cc'] = E.cle.map(P.cc)
    E['client'] = E.cle.map(P.client)
    E['pic'] = E.cle.map(P.pic)
    E['tr0'] = E.cle.map(P.tr0)
    E['ouverture'] = E.cle.map(P.ouverture)
    A = adv[(adv.d >= debut) & (adv.d <= T)].copy() if adv is not None else pd.DataFrame()
    if len(A):
        A['pic'] = A.cc.map(prm.pic)
    reste_pool = {k: v for k, v in pool.items() if v > 0.5}
    return dict(P=P, E=E.sort_values(['d', 'piece']), hors=hors, debut=debut, T=T, avances=A, avances_non_affectees=reste_pool, trop_percu=trop_percu)


def semaines(debut, T):
    """S1 = du début au dimanche suivant, puis semaines lundi-dimanche jusqu'à T."""
    out = []
    s = pd.Timestamp(debut)
    i = 1
    while s <= T:
        e = min(s + pd.Timedelta(days=6 - s.weekday()), T)
        lab = f"S{i} : {s:%d/%m}" + (f" - {e:%d/%m}" if e != s else '')
        out.append((lab, s, e))
        s = e + pd.Timedelta(days=1)
        i += 1
    return out


FERIES_FIXES = ((1, 1), (4, 4), (1, 5), (15, 8), (1, 11), (25, 12))   # jours fériés à date fixe au Sénégal


def jours_ouvres(debut, T, feries=True):
    """Jours ouvrés entre deux dates incluses, hors jours fériés à date fixe (les fêtes religieuses varient chaque année)."""
    d0, d1 = pd.Timestamp(debut).date(), (pd.Timestamp(T) + pd.Timedelta(days=1)).date()
    fer = [pd.Timestamp(a, m_, j).date() for a in range(d0.year, d1.year + 1) for j, m_ in FERIES_FIXES] if feries else []
    return int(np.busday_count(d0, d1, holidays=fer))


# La clôture remplace un instant charger_extracts (version filtrée) : ce verrou évite qu'une autre génération
# lancée en même temps (rapports, bilan annuel) lise les extracts filtrés.
import threading as _th
VERROU_EXTRACTS = _th.RLock()
