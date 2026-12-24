# -*- coding: utf-8 -*-
"""Indicateurs pour information, sous le classement de la page Rapports & KPI (ils ne changent ni l'objectif ni le classement).

1. Rythme : le recouvré à date comparé à la part du mois écoulée (jours ouvrés) → en avance / dans le rythme / en retard,
   avec la projection de fin de mois et ce qu'il reste à recouvrer par jour ouvré.
2. Moratoires : échéances du mois attendues et payées, client par client.
3. Volume et difficulté des portefeuilles : nombre de clients, dû, part des clients à risque (C et D), part du dû de plus
   de 90 jours, taux d'objectif moyen. Présenté par ordre alphabétique, sans classement.
Calculé à partir de la situation enregistrée à chaque mise à jour des rapports (recouvrement/situation.pkl).
"""
import calendar
import datetime as dt
import logging
import os

import pandas as pd

from kapfay_chemins import ICI, CODE  # ICI = dossier de travail (données), CODE = fichiers de l'application
REC = os.path.join(ICI, 'recouvrement')
MARGE = 0.05   # ± 5 points autour du rythme attendu = « dans le rythme »
_C = {}


FICHIER_ABS = os.path.join(REC, 'absences.json')


def absences():
    """{PIC: [{'du': 'AAAA-MM-JJ', 'au': 'AAAA-MM-JJ', 'motif': '...'}]} : congés des recouvreuses (pour le rythme, l'objectif ne change pas)."""
    import json
    try:
        with open(FICHIER_ABS, encoding='utf-8') as h:
            return json.load(h)
    except Exception:
        return {}


def ecrire_absences(d):
    import json
    with open(FICHIER_ABS, 'w', encoding='utf-8') as h:
        json.dump(d, h, ensure_ascii=False, indent=1)


def _jours_absents(liste, a, b):
    """Jours ouvrés d'absence entre a et b inclus."""
    import numpy as np
    n = 0
    for x in liste or []:
        try:
            d1, d2 = max(pd.Timestamp(x['du']).date(), a), min(pd.Timestamp(x['au']).date(), b)
        except Exception:
            continue
        if d1 <= d2:
            n += int(np.busday_count(d1, d2 + dt.timedelta(days=1)))
    return n


def _fin_mois(d):
    return dt.date(d.year, d.month, calendar.monthrange(d.year, d.month)[1])


def calculer():
    import kapfay_presentation as KP
    import rec_moteur as M
    snap = KP.charger_situation()
    if not snap:
        return None
    T, debut = pd.Timestamp(snap['date']).date(), pd.Timestamp(snap['debut']).date()
    fin = _fin_mois(debut)
    jo_tot = max(M.jours_ouvres(debut, fin), 1)
    jo_ec = min(max(M.jours_ouvres(debut, T), 0), jo_tot)
    part = jo_ec / jo_tot
    P = snap['P']
    O = P[P.ouverture].copy()
    taux = snap.get('taux_cat') or {}
    O['net'] = O.du0 - O.avoir
    if 'obj' not in O:                 # ancien instantané : règle standard (dû × taux) ; sinon objectif calculé par KapFay (moratoires inclus)
        O['obj'] = O.net * O.cat0.map(taux).fillna(0)
    pics = [p for p in M.PICS if p in set(O.pic0)] + sorted(set(O.pic0) - set(M.PICS) - {M.NA})

    # ---- 1. rythme (le rythme attendu d'une recouvreuse tient compte de ses jours de congé ; son objectif ne change pas)
    ABS = absences()

    def ligne_rythme(nom, g):
        abs_ = ABS.get(nom) or []
        tot_p = max(jo_tot - _jours_absents(abs_, debut, fin), 1)
        ec_p = min(max(jo_ec - _jours_absents(abs_, debut, T), 0), tot_p)
        part = ec_p / tot_p if abs_ else jo_ec / jo_tot
        jo_reste = (tot_p - ec_p) if abs_ else max(jo_tot - jo_ec, 0)
        conge = ', '.join(f"{x.get('motif') or 'congé'} du {pd.Timestamp(x['du']):%d/%m} au {pd.Timestamp(x['au']):%d/%m}" for x in abs_
                          if pd.Timestamp(x['au']).date() >= debut and pd.Timestamp(x['du']).date() <= fin)
        obj, rec = float(g.obj.sum()), float(g.enc.sum())
        t = rec / obj if obj else None
        if t is None:
            st = '–'
        elif t >= part + MARGE:
            st = 'En avance'
        elif t >= part - MARGE:
            st = 'Dans le rythme'
        else:
            st = 'En retard'
        reste_j = jo_reste
        return dict(pic=nom, objectif=obj, recouvre=rec, taux=t, attendu=obj * part, ecart=rec - obj * part, statut=st, part=part, conge=conge,
                    projection=(rec / part) if part > 0 else None, par_jour=(max(obj - rec, 0) / reste_j) if reste_j else None)
    rythme = [ligne_rythme(p, O[O.pic0 == p]) for p in pics]
    equipe = ligne_rythme('Équipe', O[O.pic0.isin(pics)])   # même périmètre que le fichier KPI (sans NON AFFECTÉ)

    # ---- 3. volume et difficulté
    porte = []
    for p in sorted(pics):
        g = O[O.pic0 == p]
        net = float(g.net.sum())
        porte.append(dict(pic=p, clients=int(g.cc.nunique()), factures=int(len(g)), du=net,
                          du_moyen=net / g.cc.nunique() if g.cc.nunique() else 0,
                          risque=float(g[g.cat0.isin(['C - Élevé', 'D - Critique'])].net.sum()) / net if net else 0,
                          vieux=float(g[g.tr0 == '91+ j'].net.sum()) / net if net else 0,
                          taux_obj=float(g.obj.sum()) / net if net else 0))
    for x in porte:
        x['lecture'] = 'plutôt facile' if x['taux_obj'] >= 0.65 else 'moyen' if x['taux_obj'] >= 0.5 else 'difficile'

    # ---- 2. moratoires
    mora = []
    try:
        import kapfay_dossiers as KD
        prm = M.Params(os.path.join(REC, 'parametres_recouvrement.xlsx'))
        for v in KD.toutes_les_vues():
            s = v.get('suivi')
            if not s:
                continue
            L = [l for l in s['lignes'] if l['date'] and debut <= l['date'] <= fin]
            avant = [l for l in s['lignes'] if l['date'] and l['date'] < debut and l['reste'] > 0.5]
            if not L and not avant:
                continue
            att, pay = sum(l['montant'] for l in L), sum(l['paye'] for l in L)
            retard = sum(l['reste'] for l in avant)
            # tout ce qui a été reçu dans le mois (il couvre d'abord les échéances en retard, puis celles du mois)
            recu = sum(float(p_[1]) for p_ in KD.paiements_plan(v['code'], v['actif'])
                       if p_[0] and debut <= pd.Timestamp(p_[0]).date() <= fin)
            rattrapage = max(recu - pay, 0.0)
            if att and pay >= att - 0.5 and not retard:
                st = 'Payé'
            elif retard or any(l['statut'] == 'retard' for l in L):
                st = 'En retard'
            else:
                st = 'À jour'
            mora.append(dict(cc=v['code'], client=v['nom'], pic=prm.pic(v['code']), echeances=', '.join(l['date'].strftime('%d/%m') for l in L),
                             attendu=att, recu=recu, rattrapage=rattrapage, paye=pay, reste=max(att - pay, 0), retard=retard, statut=st))
        mora.sort(key=lambda x: (x['pic'], x['client']))
    except Exception:
        logging.exception('Indicateurs : moratoires')
    tot_m = dict(attendu=sum(x['attendu'] for x in mora), paye=sum(x['paye'] for x in mora), retard=sum(x['retard'] for x in mora),
                 recu=sum(x['recu'] for x in mora), rattrapage=sum(x['rattrapage'] for x in mora), reste=sum(x['reste'] for x in mora))
    return dict(date=T, debut=debut, fin=fin, jo_ec=jo_ec, jo_tot=jo_tot, part=part, rythme=rythme, equipe=equipe,
                porte=porte, mora=mora, tot_m=tot_m)


def indicateurs():
    """Mis en cache tant que la situation et les dossiers ne changent pas."""
    cles = []
    for f in (os.path.join(REC, 'situation.pkl'), os.path.join(REC, 'dossiers.json'), os.path.join(REC, 'Moratoires_KapFay.xlsx'),
              os.path.join(ICI, 'Moratoires_KapFay.xlsx'), FICHIER_ABS):
        cles.append(os.path.getmtime(f) if os.path.exists(f) else 0)
    cle = (tuple(cles), dt.date.today())
    if _C.get('cle') != cle:
        try:
            _C['v'] = calculer()
        except Exception:
            logging.exception('Indicateurs')
            _C['v'] = None
        _C['cle'] = cle
    return _C['v']


BLOC = r"""{% set ind = indicateurs_info() %}{% if ind %}
<style>.ind-b{background:#fff;border:1px solid var(--bord);border-radius:8px;padding:14px 18px;margin:18px 0;max-width:1100px}
.ind-b h3{margin:0 0 4px}.ind-b table{width:100%;max-width:none!important}.ind-b th{white-space:normal}.ind-st{display:inline-block;white-space:nowrap;border-radius:9px;padding:1px 9px;font-size:12px;font-weight:600}
.st-avance,.st-paye{background:#e2efda;color:#2e6b1f}.st-rythme,.st-avenir{background:#ddebf7;color:#1f3864}.st-retard{background:#fce4d6;color:#9c3d00}.st-partiel{background:#fff2cc;color:#7a5a00}
.ind-jauge{height:8px;background:#eef2f7;border-radius:4px;position:relative;min-width:120px}.ind-jauge i{position:absolute;left:0;top:0;bottom:0;background:#1f3864;border-radius:4px}
.ind-jauge b{position:absolute;top:-3px;bottom:-3px;width:2px;background:#c9a35a}</style>
{% macro pc(x) %}{{ ('%.1f %%'|format(100*x))|replace('.',',') if x is not none else '–' }}{% endmacro %}
{% macro st(s) %}<span class="ind-st st-{{ {'En avance':'avance','Dans le rythme':'rythme','En retard':'retard','Payé':'paye','Partiel':'partiel','À venir':'avenir','À jour':'paye'}.get(s,'rythme') }}">{{ s }}</span>{% endmacro %}

<div class="ind-b"><h3>Rythme du mois <span class="petit">(pour information)</span></h3>
<p class="petit">{{ ind.jo_ec }} jour(s) ouvré(s) écoulé(s) sur {{ ind.jo_tot }} du {{ ind.debut.strftime('%d/%m') }} au {{ ind.fin.strftime('%d/%m') }} : à ce stade, le rythme attendu est de <b>{{ pc(ind.part) }}</b> de l'objectif.
« Dans le rythme » = à ± 5 points. Les jours de congé sont retirés du rythme attendu de la recouvreuse concernée (l'objectif ne change pas). Les paiements arrivent souvent en fin de mois : c'est un repère, pas une note.</p>
<table style="max-width:1050px"><thead><tr><th>Recouvreuse</th><th class="num">Objectif</th><th class="num">Recouvré</th><th class="num">Taux</th><th>Avancement (trait = rythme attendu)</th><th class="num">Écart au rythme</th><th class="num">Projection fin de mois</th><th class="num">À recouvrer / jour ouvré</th><th>Rythme</th></tr></thead><tbody>
{% for x in ind.rythme + [ind.equipe] %}<tr{% if x.pic == 'Équipe' %} style="font-weight:600;background:#f4f6f9"{% endif %}><td>{{ x.pic }}</td><td class="num">{{ x.objectif|fcfa }}</td><td class="num">{{ x.recouvre|fcfa }}</td><td class="num">{{ pc(x.taux) }}</td>
<td><div class="ind-jauge"><i style="width:{{ [100*(x.taux or 0),100]|min }}%"></i><b style="left:{{ 100*x.part }}%"></b></div>{% if x.conge %}<span class="petit">{{ x.conge }} : rythme attendu {{ pc(x.part) }}</span>{% endif %}</td>
<td class="num" style="color:{{ '#2e6b1f' if x.ecart >= 0 else '#9c3d00' }}">{{ '+' if x.ecart >= 0 }}{{ x.ecart|fcfa }}</td><td class="num">{{ x.projection|fcfa if x.projection is not none else '–' }}</td>
<td class="num">{{ x.par_jour|fcfa if x.par_jour is not none else '–' }}</td><td>{{ st(x.statut) }}</td></tr>{% endfor %}
</tbody></table>
<details style="margin-top:8px"><summary class="petit" style="cursor:pointer">Congés des recouvreuses ({{ absences_liste()|length }})</summary>
<table style="max-width:700px;margin-top:6px"><tbody>{% for a in absences_liste() %}<tr><td>{{ a.pic }}</td><td>{{ a.motif or 'Congé' }}</td><td>du {{ a.du_fr }} au {{ a.au_fr }}</td>
<td><form method="post" action="{{ url_for('absences_suppr') }}" style="margin:0"><input type="hidden" name="pic" value="{{ a.pic }}"><input type="hidden" name="i" value="{{ a.i }}"><button class="sec" type="submit">Retirer</button></form></td></tr>{% endfor %}</tbody></table>
<form method="post" action="{{ url_for('absences_ajout') }}" style="display:flex;gap:8px;align-items:center;flex-wrap:wrap;margin-top:6px">
<select name="pic">{% for x in ind.rythme %}<option>{{ x.pic }}</option>{% endfor %}</select>
<label class="petit">du <input type="date" name="du" required></label><label class="petit">au <input type="date" name="au" required></label>
<input type="text" name="motif" placeholder="Congé" style="width:140px"><button type="submit" class="sec">Ajouter</button></form></details>
</div>

{% if ind.mora %}<div class="ind-b"><h3>Moratoires du mois <span class="petit">(objectif = échéances du mois)</span></h3>
<p class="petit">Reçu depuis le {{ ind.debut.strftime('%d/%m') }} : <b>{{ ind.tot_m.recu|fcfa }}</b>{% if ind.tot_m.rattrapage %}, dont {{ ind.tot_m.rattrapage|fcfa }} pour des échéances des mois précédents{% endif %}.
Échéances du mois : {{ ind.tot_m.attendu|fcfa }}, reste {{ ind.tot_m.reste|fcfa }} à payer{% if ind.tot_m.retard %} ; encore {{ ind.tot_m.retard|fcfa }} d'échéances passées non payées{% endif %}.
Un paiement couvre d'abord les échéances en retard, puis celles du mois.</p>
<table style="max-width:1050px"><thead><tr><th>Recouvreuse</th><th>Client</th><th>Échéance(s) du mois</th><th class="num">Échéances du mois</th><th class="num">Reçu ce mois-ci</th><th class="num">dont échéances passées</th><th class="num">Reste à payer ce mois</th><th class="num">Échéances passées encore dues</th><th>Situation</th></tr></thead><tbody>
{% for x in ind.mora %}<tr><td>{{ x.pic }}</td><td><a href="/dossiers/{{ x.cc }}">{{ x.client }}</a></td><td>{{ x.echeances or '–' }}</td><td class="num">{{ x.attendu|fcfa }}</td><td class="num"><b>{{ x.recu|fcfa }}</b></td>
<td class="num">{{ x.rattrapage|fcfa if x.rattrapage else '–' }}</td><td class="num">{{ x.reste|fcfa }}</td><td class="num">{{ x.retard|fcfa if x.retard else '–' }}</td><td>{{ st(x.statut) }}</td></tr>{% endfor %}
</tbody></table></div>{% endif %}

<div class="ind-b"><h3>Volume et difficulté des portefeuilles <span class="petit">(stock d'ouverture du {{ ind.debut.strftime('%d/%m') }})</span></h3>
<p class="petit">Pour lire les résultats en tenant compte de ce que chacune doit recouvrer. Le taux d'objectif moyen résume la difficulté : plus il est bas, plus le portefeuille contient de clients à risque.</p>
<table style="max-width:1050px"><thead><tr><th>Recouvreuse</th><th class="num">Clients</th><th class="num">Factures / NH</th><th class="num">Dû d'ouverture</th><th class="num">Dû moyen par client</th><th class="num">Part du dû en catégorie C ou D</th><th class="num">Part du dû de plus de 90 jours</th><th class="num">Taux d'objectif moyen</th><th>Portefeuille</th></tr></thead><tbody>
{% for x in ind.porte %}<tr><td>{{ x.pic }}</td><td class="num">{{ x.clients }}</td><td class="num">{{ x.factures }}</td><td class="num">{{ x.du|fcfa }}</td><td class="num">{{ x.du_moyen|fcfa }}</td>
<td class="num">{{ pc(x.risque) }}</td><td class="num">{{ pc(x.vieux) }}</td><td class="num">{{ pc(x.taux_obj) }}</td><td>{{ x.lecture }}</td></tr>{% endfor %}
</tbody></table></div>
{% endif %}"""


def installer(app, rendre, m, ETAT):
    from flask import redirect, request, url_for
    app.jinja_loader.mapping['indicateurs_bloc'] = BLOC
    app.jinja_env.globals['indicateurs_info'] = indicateurs

    def absences_liste():
        out = []
        for pic, l in absences().items():
            for i, a in enumerate(l):
                try:
                    out.append(dict(pic=pic, i=i, motif=a.get('motif', ''), du_fr=f"{pd.Timestamp(a['du']):%d/%m/%Y}", au_fr=f"{pd.Timestamp(a['au']):%d/%m/%Y}"))
                except Exception:
                    pass
        return out
    app.jinja_env.globals['absences_liste'] = absences_liste

    @app.route('/rapports/absences/ajout', methods=['POST'])
    def absences_ajout():
        d = absences()
        du, au = request.form.get('du'), request.form.get('au')
        if du and au:
            if au < du:
                du, au = au, du
            d.setdefault(request.form.get('pic', ''), []).append({'du': du, 'au': au, 'motif': (request.form.get('motif') or 'Congé').strip()})
            ecrire_absences(d)
        return redirect(url_for('rapports', msg='Congé enregistré : le rythme attendu en tient compte.'))

    @app.route('/rapports/absences/suppr', methods=['POST'])
    def absences_suppr():
        d = absences()
        l = d.get(request.form.get('pic', ''), [])
        try:
            l.pop(int(request.form.get('i', -1)))
        except Exception:
            pass
        ecrire_absences(d)
        return redirect(url_for('rapports', msg='Congé retiré.'))
