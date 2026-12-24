# -*- coding: utf-8 -*-
"""Suivi des courriers de relance (Suivi_Letter_Relance) et mesure de leur efficacité."""
import os, glob, re
import pandas as pd, numpy as np


def _sa(s):
    import unicodedata
    s = unicodedata.normalize('NFKD', str(s))
    return ''.join(c for c in s if not unicodedata.combining(c)).lower().strip()


def _col(cols, *noms):
    idx = {_sa(c): c for c in cols}
    for n in noms:
        for k, c in idx.items():
            if _sa(n) in k:
                return c
    return None


def lire_suivi(path, aujourd_hui=None):
    """Feuille historique du suivi (colonnes TYPE DE RELANCE, CODE CLIENT, DATE DE PREPARER, DATE DE ENVOYER...).
    Date de référence = date d'envoi ; si elle est vide (ou incohérente), date de préparation. Une date d'envoi vide = courrier considéré comme envoyé à sa date de préparation."""
    aujourd_hui = pd.Timestamp(aujourd_hui or pd.Timestamp.today().normalize())
    out = []
    try:
        feuilles = pd.read_excel(path, sheet_name=None, header=None, engine='calamine')
    except Exception:
        feuilles = pd.read_excel(path, sheet_name=None, header=None)
    for sh, brut in feuilles.items():
        hdr = next((i for i in range(min(15, len(brut))) if any(_sa(v) == 'type de relance' for v in brut.iloc[i].tolist())), None)
        if hdr is None:
            continue
        d = brut.iloc[hdr + 1:].copy()
        d.columns = [str(c).strip() if pd.notna(c) else f'Unnamed: {j}' for j, c in enumerate(brut.iloc[hdr].tolist())]
        cc, ty = _col(d.columns, 'code client'), _col(d.columns, 'type de relance')
        dp, de = _col(d.columns, 'date de prepar'), _col(d.columns, 'date de envoy', "date d'envoi")
        rt, pe, rf = _col(d.columns, 'retour'), _col(d.columns, 'person'), _col(d.columns, 'no de let', 'reference')
        autres = [c for c in d.columns if c.startswith('Unnamed')]
        x = pd.DataFrame({'cc': d[cc].astype(str).str.strip(), 'niveau': pd.to_numeric(d[ty], errors='coerce'),
                          'd_prep': pd.to_datetime(d[dp], errors='coerce', dayfirst=True) if dp else pd.NaT,
                          'd_env': pd.to_datetime(d[de].where(~d[de].astype(str).str.contains('NOT', na=False)), errors='coerce', dayfirst=True) if de else pd.NaT,
                          'retour': (d[rt].fillna('').astype(str) if rt else '') + (' ' + d[autres[0]].fillna('').astype(str) if autres else ''),
                          'personne': d[pe].fillna('').astype(str).str.strip().str.upper() if pe else '',
                          'ref': d[rf].fillna('').astype(str) if rf else ''})
        x['vide'] = (d[de].isna() | d[de].astype(str).str.strip().isin(['', 'nan', 'NaT'])) if de else True
        x = x[x.niveau.notna() & x.cc.str.match(r'^[A-Za-z]\d+')]
        ok = x.d_env.notna() & (x.d_env >= x.d_prep - pd.Timedelta(days=3)) & (x.d_env <= aujourd_hui + pd.Timedelta(days=1))
        # date d'envoi vide : on considère le courrier envoyé à sa date de préparation
        x['envoye'] = ok | x.vide
        x['date'] = x.d_env.where(ok, x.d_prep)
        x['retour'] = x.retour.str.replace('nan', '').str.strip()
        out.append(x)
    if not out:
        return pd.DataFrame(columns=['cc', 'niveau', 'date', 'envoye', 'retour', 'personne', 'ref'])
    t = pd.concat(out)
    t['niveau'] = t.niveau.astype(int)
    return t[t.date.notna()].sort_values('date').reset_index(drop=True)


def trouver_suivi(dossiers):
    f = []
    for d in dossiers:
        f += [p for p in glob.glob(os.path.join(d, '*.xls*')) if 'relance' in os.path.basename(p).lower() and not os.path.basename(p).startswith('~$')]
    return max(f, key=os.path.getmtime) if f else None


def lire_relances(dossier, debut, T, log=print, chemin=None):
    """Pour les 3 tableaux : {'texte': {code client: 'N2 le 12/11 ; ...'}, 'table': relances de la période}."""
    p = chemin or trouver_suivi([dossier])
    if not p:
        log('Suivi des relances : aucun fichier « Suivi_Letter_Relance » trouvé - colonne relance laissée vide.')
        return {}
    tout = lire_suivi(p, T)
    tout = tout[tout.date <= T + pd.Timedelta(days=1)]
    t = tout[tout.date >= debut]
    txt = t.groupby('cc').apply(lambda g: ' ; '.join(f"N{n} le {d:%d/%m}" + ('' if e else ' (préparé)') for n, d, e in zip(g.niveau, g.date, g.envoye))).to_dict()
    log(f'Suivi des relances : {os.path.basename(p)} - {len(t)} courrier(s) dans la période pour {len(txt)} client(s).')
    return {'texte': txt, 'table': t, 'tout': tout, 'fichier': p}


# ------------------------------------------------------------------ efficacité
def dates_nh(fichier_cache, dossiers_nh=()):
    """Date d'émission des NH (une NH réglée devient une facture datée du jour du règlement) :
    mémorisée à chaque passage dans un petit fichier, puis estimée par interpolation sur le numéro."""
    known = {}
    if fichier_cache and os.path.exists(fichier_cache):
        c = pd.read_csv(fichier_cache, dtype=str)
        known.update(dict(zip(c.code, pd.to_datetime(c.date))))
    for d in dossiers_nh:
        if d is None or not len(d):
            continue
        dd = d.drop_duplicates('Code')
        known.update(dict(zip(dd['Code'].astype(str).str.strip(), pd.to_datetime(dd['Date'].astype(str), dayfirst=True, errors='coerce'))))
    known = {k: v for k, v in known.items() if pd.notna(v)}
    if fichier_cache:
        try:
            pd.DataFrame({'code': list(known), 'date': [v.strftime('%Y-%m-%d') for v in known.values()]}).to_csv(fichier_cache, index=False)
        except Exception:
            pass
    k = pd.DataFrame({'code': list(known), 'date': list(known.values())})
    e = k.code.str.extract(r'^(NH-K[A-Z])-(\d+)-(\d+)$')
    k['pre'], k['num'], k['an'] = e[0], pd.to_numeric(e[1]), e[2]
    courbes = {}
    for key, g in k.dropna(subset=['pre']).groupby(['pre', 'an']):
        g = g.sort_values('num')
        t = g.date.map(pd.Timestamp.toordinal).astype(float).rolling(5, center=True, min_periods=1).median()
        courbes[key] = (g.num.values, np.maximum.accumulate(t.values))

    def date_de(code):
        if code in known:
            return known[code]
        m = re.match(r'^(NH-K[A-Z])-(\d+)-(\d+)$', str(code))
        if not m or (m.group(1), m.group(3)) not in courbes:
            return pd.NaT
        xs, ys = courbes[(m.group(1), m.group(3))]
        return pd.Timestamp.fromordinal(int(np.interp(int(m.group(2)), xs, ys)))
    return date_de


def efficacite(suivi, factures, nh_ouvertes, reglements, T, date_nh, pic=None, fenetres=(15, 30, 45)):
    """Pour chaque courrier : dû du client à la date du courrier, paiements reçus ensuite (15/30/45 j),
    délai du premier paiement, comparaison avec les 30 jours précédents."""
    T = pd.Timestamp(T)
    f = factures.copy()
    f['Code'] = f['Code'].astype(str).str.strip()
    f = f[~f.Code.str.startswith('FACT-AV') & ~f['Entité'].astype(str).str.upper().str.contains('CONSEIL')]
    etat = f['Etat Paiement'].astype(str).str.strip()
    f = f[etat != '--']
    nh = f['Note honoraire'].astype(str).str.strip()
    D = pd.DataFrame({'code': f.Code, 'cle': np.where(nh.isin(['--', 'nan', '']), f.Code, nh), 'cc': f['Code Client'].astype(str).str.strip(),
                      'date': pd.to_datetime(f['Date'].astype(str), dayfirst=True, errors='coerce'),
                      'net': pd.to_numeric(f['Montant'], errors='coerce').fillna(0) - pd.to_numeric(f['Réduction'], errors='coerce').fillna(0),
                      'restant': pd.to_numeric(f['Restant'], errors='coerce').fillna(0)})
    conv = D[D.cle != D.code]
    D.loc[conv.index, 'date'] = conv.cle.map(date_nh).fillna(conv.date)
    G = D.groupby('cle').agg(cc=('cc', 'first'), date=('date', 'min'), net=('net', 'sum'), restant=('restant', 'sum'))
    if nh_ouvertes is not None and len(nh_ouvertes):
        n = nh_ouvertes.copy()
        n['Code'] = n['Code'].astype(str).str.strip()
        et = n.get('État Paiement', n.get('Etat Paiement')).astype(str).str.strip()
        n = n[(et != '--') & ~n['Entité'].astype(str).str.upper().str.contains('CONSEIL')]
        ttc = 'TOTAL TTC' if 'TOTAL TTC' in n.columns else 'Total TTC'
        N = n.groupby('Code').agg(cc=('Code Client', 'first'), date=('Date', 'first'), net=(ttc, 'sum'))
        N['cc'] = N.cc.astype(str).str.strip()
        N['date'] = pd.to_datetime(N.date.astype(str), dayfirst=True, errors='coerce')
        N['restant'] = N.net
        G = pd.concat([G, N[~N.index.isin(G.index)]])
    r = reglements.copy()
    r['d'] = pd.to_datetime(r['Date'].astype(str), dayfirst=True, errors='coerce')
    r['piece'] = r['Numéro de pièce'].astype(str).str.strip()
    r['cc'] = r['Code Client'].astype(str).str.strip()
    r['m'] = pd.to_numeric(r['Montant'], errors='coerce').fillna(0)
    r = r[~r.piece.str.startswith('DEB') & ~r.piece.str.contains('-KC-')]
    cle_de = dict(zip(D.code, D.cle))
    r['cle'] = r.piece.map(lambda p: cle_de.get(p, p))
    tr = r[r.cle.isin(G.index)]
    trac = tr.groupby('cle').m.sum()
    G['untraced'] = (G.net - G.restant - G.index.map(trac).fillna(0)).clip(lower=0)
    rows = []
    for x in suivi.itertuples():
        d0 = x.date
        g = G[(G.cc == x.cc) & (G.date <= d0)]
        if len(g):
            pb = tr[(tr.cle.isin(g.index)) & (tr.d < d0)].groupby('cle').m.sum()
            du = float((g.net - g.index.map(pb).fillna(0) - g.untraced).clip(lower=0).sum())
        else:
            du = 0.0
        pr = r[(r.cc == x.cc)]
        after = pr[pr.d >= d0]
        res = dict(cc=x.cc, niveau=x.niveau, date=d0, envoye=x.envoye, personne=x.personne, retour=x.retour, du=du,
                   recul=int((T - d0).days), avant30=float(pr[(pr.d >= d0 - pd.Timedelta(days=30)) & (pr.d < d0)].m.sum()))
        pos = after[after.m > 0]
        res['premier'] = pos.d.min() if len(pos) else pd.NaT
        res['delai'] = int((res['premier'] - d0).days) if len(pos) else np.nan
        for w in fenetres:
            res[f'p{w}'] = float(after[after.d <= d0 + pd.Timedelta(days=w)].m.sum())
        res['p_total'] = float(after.m.sum())
        rows.append(res)
    E = pd.DataFrame(rows)
    if pic is not None and len(E):
        E['pic'] = E.cc.map(pic)
        E.loc[E.pic.isna() | (E.pic == ''), 'pic'] = E.personne
    return E


def synthese(E, w=30):
    """Indicateurs par niveau, sur les courriers dont la fenêtre de w jours est écoulée."""
    c = E[E.recul >= w]
    out = []
    for niv, g in list(c.groupby('niveau')) + [('Tous', c)]:
        n = len(g)
        out.append({'Niveau': niv, 'Courriers (fenêtre écoulée)': n, 'Clients ayant payé': int((g[f'p{w}'] > 0).sum()),
                    '% ayant payé': (g[f'p{w}'] > 0).mean() if n else np.nan,
                    'Délai médian du 1er paiement (j)': g[g.delai <= w].delai.median() if n else np.nan,
                    'Montant relancé': g.du.sum(), f'Encaissé sous {w} j': g[f'p{w}'].sum(),
                    'Taux de recouvrement': g[f'p{w}'].clip(upper=g.du.where(g.du > 0, np.inf)).sum() / g.du.sum() if g.du.sum() else np.nan,
                    '% soldés (≥ 95 % du dû)': ((g[f'p{w}'] >= 0.95 * g.du) & (g.du > 0)).mean() if n else np.nan,
                    'Payé les 30 j AVANT le courrier': g.avant30.sum()})
    return pd.DataFrame(out)
