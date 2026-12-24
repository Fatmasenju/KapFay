# -*- coding: utf-8 -*-
"""KapFay — module Rapports & KPI + efficacité des relances.
Branché sur l'application par relance_app.py : kapfay_rapports.installer(app, rendre, m, ETAT)."""
import datetime as dt
import glob
import json
import logging
import os
import shutil
import traceback

import pandas as pd
from flask import redirect, request, send_file, url_for, abort

from kapfay_local import DESTINATAIRE as DEST

from kapfay_chemins import ICI, CODE  # ICI = dossier de travail (données), CODE = fichiers de l'application
REC = os.path.join(ICI, 'recouvrement')
SORTIES = os.path.join(REC, 'sorties')
RESULTAT = os.path.join(REC, 'dernier_resultat.json')
CACHE_NH = os.path.join(REC, 'dates_nh.csv')
_cache = {'sig': None, 'E': None}

PAGE_RAPPORTS = r"""{% extends 'base' %}{% block contenu %}
<h2>Rapports &amp; KPI</h2>
{% include 'cloture_bandeau' ignore missing %}
<p class="sous">Les 3 tableaux de référence (rapport de recouvrement, rapport de flux, KPI objectif vs réalisé) et l'efficacité des relances, recalculés à partir des extracts du dossier Données.</p>
{% if msg %}<div class="msg">{{ msg }}</div>{% endif %}{% if err %}<div class="err" style="white-space:pre-wrap">{{ err }}</div>{% endif %}
<div class="cartes" style="display:grid;grid-template-columns:repeat(auto-fit,minmax(190px,1fr))">
 <div class="carte"><span>Période</span><b style="font-size:17px">{{ debut }} → {{ fin or 'date des extracts' }}</b></div>
 <div class="carte"><span>Stock d'ouverture (objectif)</span><b style="font-size:13px;word-break:break-word">{{ ouverture or 'aucun' }}</b></div>
 {% if res %}
 <div class="carte"><span>Dû au {{ res.date_txt }}</span><b>{{ res.du|fcfa }}</b></div>
 <div class="carte"><span>Encaissé sur la période</span><b>{{ res.encaisse|fcfa }}</b></div>
 <div class="carte"><span>Objectif KPI atteint</span>{% set _o = res.kpi|map(attribute='objectif')|sum if res.kpi else res.objectif %}{% set _r = res.kpi|map(attribute='recouvre')|sum if res.kpi else res.encaisse_stock %}<b>{{ ('%.1f'|format(100*_r/_o))|replace('.',',') if _o else '–' }} %</b></div>
 {% endif %}
</div>
{% if manque %}<div class="err">Il manque dans le dossier Données : {{ manque|join(', ') }}.</div>{% endif %}
<form method="post" action="{{ url_for('rapports_generer') }}" class="barre" id="fgen">
 <label>Comparer avec</label><select name="comparer">
  <option value="">le rapport précédent</option>
  <option value="semaine" {{ 'selected' if comparer_choix=='semaine' }}>il y a une semaine</option>
  {% for h in historique %}{% set _d = h|date_rapport %}{% if _d %}<option value="{{ _d }}" {{ 'selected' if comparer_choix==_d }}>le rapport du {{ _d[8:10] }}/{{ _d[5:7] }}</option>{% endif %}{% endfor %}
 </select>
 <label style="font-weight:normal"><input type="checkbox" name="pres" value="1"> + présentation direction (PowerPoint)</label>
 <button type="submit" {{ 'disabled' if manque }}>🔄 Mettre à jour les rapports</button>
 <a class="btn sec" href="/cloture">🗓️ Clôture du mois</a>
 <span class="petit">Environ 30 secondes. Résultat : 1 fichier pour toi + 1 zip pour {{ dest }}.</span>
 {% if res %}<a class="btn sec" style="margin-left:auto" href="{{ url_for('rapports_ouvrir') }}">📁 Ouvrir le dossier</a>{% endif %}
</form>
{% if res %}
<h3>Classement au {{ res.date_txt }} <span class="petit">(objectif fixé au {{ debut }} · RANK = taux KPI × part du recouvré)</span></h3>
<table style="max-width:900px"><thead><tr><th>Classement</th><th>Recouvreuse</th><th class="num">Objectif ajusté</th><th class="num">Recouvré</th><th class="num">Taux KPI</th><th class="num">Ratio</th><th class="num">RANK</th></tr></thead><tbody>
{% for k in res.kpi|sort(attribute='classement') %}<tr><td><span class="badge b{{ [1,1,2,4][k.classement-1] if k.classement<=4 else 0 }}">{{ k.classement }}</span></td><td><b>{{ k.pic }}</b></td>
<td class="num">{{ k.objectif|fcfa }}</td><td class="num">{{ k.recouvre|fcfa }}</td><td class="num">{{ ('%.1f %%'|format(100*k.taux))|replace('.',',') if k.taux is not none else '–' }}</td>
<td class="num">{{ ('%.1f %%'|format(100*k.ratio))|replace('.',',') if k.ratio is not none else '–' }}</td><td class="num">{{ ('%.1f %%'|format(100*k.rank))|replace('.',',') }}</td></tr>{% endfor %}
</tbody></table>
{% if res.evol %}{% set ev = res.evol %}
<h3>Évolution du {{ ev.date_ref }} au {{ ev.date }} <span class="petit">({{ ev.jours }} jours · hors KAP CONSEIL · sert de comparaison dans le rapport de recouvrement)</span></h3>
<table style="max-width:900px"><thead><tr><th>Recouvreuse</th><th class="num">Dû au {{ ev.date_ref[:5] }}</th><th class="num">+ Nouvelles factures</th><th class="num">− Encaissé</th><th class="num">± Avoirs et ajustements</th><th class="num">Dû au {{ ev.date[:5] }}</th><th class="num">Variation du dû</th></tr></thead><tbody>
{% for l in ev.lignes|sort(attribute='pic') %}<tr><td><b>{{ l.pic }}</b></td><td class="num">{{ l.du_avant|fcfa }}</td><td class="num">{{ l.facture|fcfa }}</td><td class="num">{{ l.encaisse|fcfa }}</td><td class="num">{{ '+' if l.autres > 0 }}{{ l.autres|fcfa }}</td><td class="num">{{ l.du_apres|fcfa }}</td>
<td class="num {{ 'ok' if l.variation < 0 }}">{{ '+' if l.variation > 0 }}{{ l.variation|fcfa }}</td></tr>{% endfor %}
<tr><td><b>TOTAL</b></td><td class="num"><b>{{ ev.total.du_avant|fcfa }}</b></td><td class="num"><b>{{ ev.total.facture|fcfa }}</b></td><td class="num"><b>{{ ev.total.encaisse|fcfa }}</b></td><td class="num"><b>{{ '+' if ev.total.autres > 0 }}{{ ev.total.autres|fcfa }}</b></td><td class="num"><b>{{ ev.total.du_apres|fcfa }}</b></td><td class="num"><b>{{ '+' if ev.total.variation > 0 }}{{ ev.total.variation|fcfa }}</b></td></tr>
</tbody></table>
<p class="petit">Dû au début + nouvelles factures − encaissé ± avoirs et ajustements (avoirs, paiements saisis en retard, révisions, changements de recouvreuse) = dû à la fin. Pour une autre période, choisis la date dans « Comparer avec » puis mets à jour.</p>
{% endif %}
{% include 'indicateurs_bloc' ignore missing %}
{% include 'credits_bloc' ignore missing %}
<h3>Fichiers <span class="petit">(générés le {{ res.genere }})</span></h3>
<div class="cartes">
 <a class="carte n1" style="min-width:330px" href="{{ url_for('rapports_telecharger', nom=res.principal) }}"><span>Pour toi — tout en un</span><b style="font-size:16px">📗 {{ res.principal }}</b>
 <span>Tableau de bord · Clients · Relances</span></a>
 <a class="carte" style="min-width:330px" href="{{ url_for('rapports_telecharger', nom=res.zip_hai) }}"><span>À envoyer à {{ dest }}</span><b style="font-size:16px">📦 Les 3 tableaux détaillés (zip)</b>
 <span>Rapport de recouvrement · Flux · KPI</span></a>
 <form method="post" action="{{ url_for('presentation_generer') }}" style="display:flex"><button type="submit" class="carte" style="min-width:330px;text-align:left;cursor:pointer;border:1px solid var(--bord);background:#fff;color:inherit;font:inherit">
 <span>Pour la direction</span><b style="font-size:16px">📊 Générer la présentation PowerPoint</b><span>{{ ('Dernière : ' ~ res.pres) if res.pres else 'Au ' ~ res.date_txt ~ ', ouverte dans PowerPoint' }}</span></button></form>
{% if bilan_actif %} <a class="carte" style="min-width:330px" href="{{ url_for('bilan') }}"><span>Pour toute la direction</span><b style="font-size:16px">📘 Bilan annuel {{ res.date_txt[-4:] }}</b><span>Excel détaillé + présentation de l'année</span></a>{% endif %}
</div>
{% if res.relances %}<p>Relances : <b>{{ ('%.0f'|format(100*res.relances.payes)) }} %</b> des clients relancés ont payé dans les 30 jours ({{ res.relances.n }} courriers analysés) —
<a href="{{ url_for('efficacite') }}">voir le détail</a>.</p>{% endif %}
{% if res.anomalies %}<p class="alerte">{{ res.anomalies }} anomalie(s) : voir l'onglet « 9. Anomalies » du rapport de recouvrement.</p>{% endif %}
{% endif %}
<h3 style="margin-top:28px">Nouvelle période</h3>
<form method="post" action="{{ url_for('rapports_periode') }}" class="barre" onsubmit="return confirm('Ouvrir une nouvelle période à partir de ce rapport ? L\'objectif sera recalculé sur son stock.')">
 <label>Stock d'ouverture</label><select name="rapport">{% for h in historique %}<option>{{ h }}</option>{% endfor %}</select>
 <label>Encaissements à partir du</label><input type="date" name="debut" value="{{ debut_iso }}">
 <button class="sec" type="submit">Ouvrir la période</button>
 <span class="petit">Le rapport choisi devient la base de l'objectif (stock et catégories des clients).</span>
</form>
{% if com %}
<div style="margin-top:30px;max-width:900px;background:#fff;border:1px solid #dde3e6;border-left:4px solid #c9a35a;border-radius:8px;padding:16px 22px;line-height:1.55">
<h3 style="margin-top:0">Comment lire le classement</h3>
<p>Ce tableau applique la méthode de référence de la direction. Il mesure deux choses à la fois : l'atteinte de l'objectif de chacune et son poids dans le total recouvré par l'équipe.</p>
<ul>
<li><b>Objectif ajusté</b> : ce qui est attendu de chaque recouvreuse sur la période. Pour chaque facture due au {{ com.debut }} de son portefeuille, on retire les avoirs puis on applique le taux de la catégorie du client : A 85 %, B 65 %, C 50 %, D 30 %. Un client D pèse peu dans l'objectif, parce qu'il est attendu qu'il paie mal.</li>
<li><b>Recouvré</b> : les paiements reçus depuis le {{ com.debut }} sur les factures qui étaient dues au {{ com.debut }}. Les paiements sur des factures émises après ne comptent pas, puisqu'elles ne font pas partie de l'objectif.</li>
<li><b>Taux KPI</b> = Recouvré ÷ Objectif : la performance individuelle. Exemple {{ com.ex.pic }} : {{ com.ex.rec }} ÷ {{ com.ex.obj }} = <b>{{ com.ex.taux }}</b>.</li>
<li><b>Ratio</b> = Recouvré ÷ recouvré total de l'équipe ({{ com.tot }}) : le poids dans le résultat collectif. {{ com.ex.pic }} : <b>{{ com.ex.ratio }}</b>.</li>
<li><b>RANK</b> = Taux KPI × Ratio. {{ com.ex.pic }} : {{ com.ex.taux }} × {{ com.ex.ratio }} = <b>{{ com.ex.rank }}</b>. Ce n'est pas un pourcentage de quelque chose de concret : c'est un score qui sert seulement à classer.</li>
</ul>
<p><b>Pourquoi l'ordre peut surprendre</b></p>
<ul>{% for l in com.ordre %}<li>{{ l|safe }}</li>{% endfor %}</ul>
<p><b>La limite de la méthode</b> : le RANK favorise les gros portefeuilles. Une recouvreuse qui a peu de clients ne peut pas avoir un gros ratio, même à 100 % de son objectif. Le taux KPI seul juge mieux la performance individuelle ; le RANK montre surtout qui porte le résultat de l'équipe.</p>
<p><b>Suggestions</b></p>
<ul>
<li>Lire les deux indicateurs séparément : le taux KPI pour la performance de chacune, le ratio pour la contribution au résultat, plutôt que le seul rang.</li>
<li>Suivre l'évolution du taux KPI d'une période à l'autre : la progression de chacune est indépendante de la taille de son portefeuille.</li>
<li>Rapprocher le ratio de la part de chacune dans l'objectif total : une part du recouvré proche de sa part de l'objectif signifie une contribution proportionnelle à son portefeuille.</li>
</ul>
</div>
{% endif %}
{% endblock %}"""

PAGE_EFFI = r"""{% extends 'base' %}{% block contenu %}
<h2>Efficacité des relances</h2>
<p class="sous">Après chaque courrier du suivi : le client a-t-il payé, en combien de jours, et pour quel montant ?</p>
{% if err %}<div class="err">{{ err }}</div>{% else %}
<form class="barre" method="get">
 <label>Fenêtre</label><select name="w" onchange="this.form.submit()">{% for x in [15,30,45] %}<option value="{{ x }}" {{ 'selected' if x==w }}>{{ x }} jours</option>{% endfor %}</select>
 <label>Recouvreuse</label><select name="resp" onchange="this.form.submit()"><option value="">Toutes</option>{% for r in pics %}<option {{ 'selected' if r==resp }}>{{ r }}</option>{% endfor %}</select>
 <a class="btn sec" style="margin-left:auto" href="{{ url_for('efficacite_export', w=w) }}">⬇ Exporter en Excel</a>
</form>
<div class="cartes">
 <div class="carte"><span>Courriers analysés (fenêtre de {{ w }} j écoulée)</span><b>{{ tot['Courriers (fenêtre écoulée)'] }}</b></div>
 <div class="carte n1"><span>Clients ayant payé sous {{ w }} j</span><b>{{ pct(tot['% ayant payé']) }}</b></div>
 <div class="carte"><span>Délai médian du 1er paiement</span><b>{{ ('%d j'|format(tot['Délai médian du 1er paiement (j)'])) if tot['Délai médian du 1er paiement (j)']==tot['Délai médian du 1er paiement (j)'] else '–' }}</b></div>
 <div class="carte n2"><span>Encaissé sous {{ w }} j / montant relancé</span><b>{{ pct(tot['Taux de recouvrement']) }}</b></div>
 <div class="carte"><span>Encaissé {{ w }} j après vs 30 j avant</span><b>{{ (tot['Encaissé sous %d j'|format(w)]|fcfa) }}</b><span>contre {{ tot['Payé les 30 j AVANT le courrier']|fcfa }} avant</span></div>
</div>
<h3>Par niveau de courrier</h3>
<table><thead><tr><th>Niveau</th><th class="num">Courriers</th><th class="num">Ont payé</th><th class="num">% ont payé</th><th class="num">Délai médian</th><th class="num">Montant relancé</th><th class="num">Encaissé sous {{ w }} j</th><th class="num">Taux</th><th class="num">% soldés</th><th class="num">Payé les 30 j avant</th></tr></thead><tbody>
{% for r in par_niveau %}<tr><td>{% if r['Niveau']=='Tous' %}<b>Tous</b>{% else %}<span class="badge b{{ r['Niveau'] }}">Courrier {{ r['Niveau'] }}</span>{% endif %}</td>
<td class="num">{{ r['Courriers (fenêtre écoulée)'] }}</td><td class="num">{{ r['Clients ayant payé'] }}</td><td class="num">{{ pct(r['% ayant payé']) }}</td>
<td class="num">{{ ('%d j'|format(r['Délai médian du 1er paiement (j)'])) if r['Délai médian du 1er paiement (j)']==r['Délai médian du 1er paiement (j)'] else '–' }}</td>
<td class="num">{{ r['Montant relancé']|fcfa }}</td><td class="num">{{ r['Encaissé sous %d j'|format(w)]|fcfa }}</td><td class="num">{{ pct(r['Taux de recouvrement']) }}</td>
<td class="num">{{ pct(r['% soldés (≥ 95 % du dû)']) }}</td><td class="num">{{ r['Payé les 30 j AVANT le courrier']|fcfa }}</td></tr>{% endfor %}
</tbody></table>
<h3>Par recouvreuse (tous niveaux)</h3>
<table style="max-width:1000px"><thead><tr><th>Recouvreuse</th><th class="num">Courriers</th><th class="num">% ont payé</th><th class="num">Délai médian</th><th class="num">Montant relancé</th><th class="num">Encaissé sous {{ w }} j</th><th class="num">Taux</th></tr></thead><tbody>
{% for r in par_pic %}<tr><td><b>{{ r.pic }}</b></td><td class="num">{{ r.n }}</td><td class="num">{{ pct(r.payes) }}</td><td class="num">{{ ('%d j'|format(r.delai)) if r.delai==r.delai else '–' }}</td>
<td class="num">{{ r.du|fcfa }}</td><td class="num">{{ r.enc|fcfa }}</td><td class="num">{{ pct(r.taux) }}</td></tr>{% endfor %}
</tbody></table>
<h3>Détail des courriers <span class="petit">(en gris : fenêtre de {{ w }} jours pas encore écoulée)</span></h3>
<input type="text" placeholder="Filtrer…" oninput="filtrer(this.value)" style="margin-bottom:8px">
<table><thead><tr><th data-tri>Date</th><th data-tri>Client</th><th data-tri>Recouvreuse</th><th data-tri>Courrier</th><th data-tri class="num">Dû à la date</th><th data-tri class="num">Payé 15 j</th><th data-tri class="num">Payé 30 j</th><th data-tri class="num">Payé 45 j</th><th data-tri class="num">1er paiement</th><th>Retour</th></tr></thead><tbody>
{% for r in detail %}<tr class="{{ 'grise' if r.recul < w }}"><td data-v="{{ r.date.strftime('%Y%m%d') }}">{{ r.date|d }}{% if not r.envoye %} <span class="petit">(préparé)</span>{% endif %}</td>
<td><a href="{{ url_for('client', code=r.cc) }}">{{ r.nom }}</a> <span class="petit">{{ r.cc }}</span></td><td>{{ r.pic }}</td><td data-v="{{ r.niveau }}"><span class="badge b{{ r.niveau }}">{{ r.niveau }}</span></td>
<td class="num" data-v="{{ r.du }}">{{ r.du|fcfa }}</td><td class="num" data-v="{{ r.p15 }}">{{ r.p15|fcfa }}</td><td class="num" data-v="{{ r.p30 }}">{{ r.p30|fcfa }}</td><td class="num" data-v="{{ r.p45 }}">{{ r.p45|fcfa }}</td>
<td class="num" data-v="{{ r.delai if r.delai==r.delai else 9999 }}">{{ ('%d j'|format(r.delai)) if r.delai==r.delai else '—' }}</td><td class="petit">{{ r.retour }}</td></tr>{% endfor %}
</tbody></table>
<p class="petit" style="margin-top:14px">Paiements = tous les règlements du client (factures, NH, avances), hors débours. Dû à la date = factures et NH du client non réglées au jour du courrier
(une NH réglée est datée à son émission, estimée sur son numéro). Date d'envoi vide dans le suivi = date de préparation. Ce sont des corrélations : un client peut aussi avoir payé grâce à un appel ou une visite.</p>
{% endif %}
{% endblock %}"""



def _fmt_m(x):
    return f"{x:,.0f}".replace(',', ' ')


def _pc(x):
    return f"{100 * x:.1f} %".replace('.', ',') if x is not None else '–'


def commentaire_classement(kpi, debut):
    """Commentaire objectif sous le classement, recalculé à chaque mise à jour."""
    k = [x for x in (kpi or []) if x.get('taux') is not None and x.get('ratio') is not None]
    if not k:
        return None
    k = sorted(k, key=lambda x: x['classement'])
    tot = sum(x['recouvre'] for x in k)
    ex = k[0]
    lignes = []
    best_t = max(k, key=lambda x: x['taux'])
    best_v = max(k, key=lambda x: x['recouvre'])
    if best_t['classement'] != 1:
        lignes.append(f"<b>{best_t['pic'].title()}</b> a le meilleur taux ({_pc(best_t['taux'])}) mais finit {best_t['classement']}e : "
                      f"son recouvré ne pèse que {_pc(best_t['ratio'])} du total, et le score en tient compte.")
    low_t = min(k, key=lambda x: x['taux'])
    if low_t is best_v and low_t['classement'] < len(k):
        lignes.append(f"<b>{low_t['pic'].title()}</b> a le taux le plus bas ({_pc(low_t['taux'])}) mais finit {low_t['classement']}e : "
                      f"elle recouvre le plus gros montant ({_fmt_m(low_t['recouvre'])}, soit {_pc(low_t['ratio'])} du total), et ce volume compense.")
    elif best_v['classement'] != 1:
        lignes.append(f"<b>{best_v['pic'].title()}</b> recouvre le plus gros montant ({_fmt_m(best_v['recouvre'])}, soit {_pc(best_v['ratio'])} du total).")
    lignes.append(f"<b>{ex['pic'].title()}</b> est 1re parce qu'elle combine un taux de {_pc(ex['taux'])} et {_pc(ex['ratio'])} du recouvré total.")
    return dict(tot=_fmt_m(tot), ex=dict(pic=ex['pic'].title(), obj=_fmt_m(ex['objectif']), rec=_fmt_m(ex['recouvre']),
                                        taux=_pc(ex['taux']), ratio=_pc(ex['ratio']), rank=_pc(ex['rank'])),
                ordre=lignes, debut=debut)

def installer(app, rendre, m, ETAT):
    app.jinja_env.globals['dest'] = DEST

    def _date_rapport(nom):
        import rec_moteur as _rm
        d = _rm.date_rapport_fichier(nom)
        return d.strftime('%Y-%m-%d') if d is not None else ''
    app.jinja_env.filters['date_rapport'] = _date_rapport
    app.jinja_loader.mapping['rapports'] = PAGE_RAPPORTS
    app.jinja_loader.mapping['efficacite'] = PAGE_EFFI
    import kapfay_presentation
    kapfay_presentation.installer(app, rendre)
    import rec_moteur
    import rec_relances as RL

    def fichiers():
        f = m.fichiers_donnees(ETAT.get('cfg') or m.charger_config())
        return {k: v for k, v in f.items() if isinstance(v, str)}

    def params():
        return rec_moteur.Params(os.path.join(REC, 'parametres_recouvrement.xlsx'))

    def ouverture():
        l = [p for p in glob.glob(os.path.join(REC, 'ouverture', '*.xlsx')) if not os.path.basename(p).startswith('~$')]
        return os.path.basename(max(l, key=os.path.getmtime)) if l else None

    @app.route('/rapports')
    def rapports():
        f = fichiers()
        manque = [lib for k, lib in (('factures', 'factures'), ('nh', 'prestationnotehonoraires'), ('lignes', 'prestationventeservices'),
                                     ('reglements', 'reglements')) if k not in f]
        res = None
        if os.path.exists(RESULTAT):
            try:
                with open(RESULTAT, encoding='utf-8') as h:
                    res = json.load(h)
            except Exception:
                res = None
        try:
            prm = params()
            debut, debut_iso = prm.debut.strftime('%d/%m/%Y'), prm.debut.strftime('%Y-%m-%d')
        except Exception as e:
            debut, debut_iso = f'paramètres illisibles ({e})', ''
        hist = sorted((os.path.basename(p) for p in glob.glob(os.path.join(REC, 'historique', '*.xlsx'))),
                      key=lambda n: rec_moteur.date_rapport_fichier(n) or pd.Timestamp(0), reverse=True)
        return rendre('rapports', titre='Rapports & KPI', page='rapports', res=res, com=commentaire_classement(res.get('kpi') if res else None, debut), manque=manque, debut=debut, debut_iso=debut_iso,
                      fin=res.get('date_txt') if res else None, ouverture=ouverture(), historique=hist, comparer_choix=(res or {}).get('comparer_choix', ''),
                      msg=request.args.get('msg'), err=request.args.get('err'))

    @app.route('/rapports/generer', methods=['POST'])
    def rapports_generer():
        f = fichiers()
        chemins = [f[k] for k in ('factures', 'nh', 'nh_soldes', 'lignes', 'reglements', 'paiements') if k in f]
        journal = []
        import rec_maj
        try:
            choix = request.form.get('comparer', '')
            comparer = None
            if choix == 'semaine':
                comparer = (pd.Timestamp.today().normalize() - pd.Timedelta(days=7)).strftime('%Y-%m-%d')
            elif choix:
                comparer = choix
            r = rec_maj.main(base=REC, chemins=chemins, suivi=f.get('suivi'), log=journal.append, comparer=comparer)
        except BaseException as e:
            logging.exception('Rapports')
            return redirect(url_for('rapports', err='Génération impossible : ' + str(e) + '\n' + '\n'.join(journal[-8:])))
        if not isinstance(r, dict):
            return redirect(url_for('rapports', err='\n'.join(journal[-10:])))
        import zipfile
        import rec_synthese
        TD = r['date'].strftime('%d-%m-%Y')
        hai = os.path.join(SORTIES, f'Pour {DEST}')
        arch = os.path.join(SORTIES, 'Anciens')
        os.makedirs(hai, exist_ok=True)
        os.makedirs(arch, exist_ok=True)
        gardes = [os.path.abspath(y) for y in r['fichiers']]
        verrous = []

        def deplacer(src, dst):
            """Déplace un fichier ; s'il est ouvert dans Excel, on garde un nouveau nom au lieu de planter."""
            try:
                if os.path.exists(dst):
                    os.remove(dst)
                shutil.move(src, dst)
                return dst
            except PermissionError:
                base_, ext_ = os.path.splitext(dst)
                alt = f"{base_} ({dt.datetime.now():%Hh%M}){ext_}"
                try:
                    shutil.move(src, alt)
                    verrous.append(os.path.basename(dst))
                    return alt
                except PermissionError:
                    verrous.append(os.path.basename(src))
                    return src

        for x in glob.glob(os.path.join(SORTIES, '*.xlsx')) + glob.glob(os.path.join(hai, '*')):
            if os.path.abspath(x) not in gardes:
                try:
                    shutil.move(x, os.path.join(arch, f"{dt.datetime.now():%Y%m%d_%H%M%S}_{os.path.basename(x)}"))
                except PermissionError:
                    verrous.append(os.path.basename(x))
        detail = [deplacer(x, os.path.join(hai, os.path.basename(x))) for x in r['fichiers']]
        zp = os.path.join(hai, f'Tableaux recouvrement pour {DEST} - {TD}.zip')
        if os.path.exists(zp):
            try:
                os.remove(zp)
            except PermissionError:
                zp = os.path.join(hai, f'Tableaux recouvrement pour {DEST} - {TD} ({dt.datetime.now():%Hh%M}).zip')
        with zipfile.ZipFile(zp, 'w', zipfile.ZIP_DEFLATED) as z:
            for x in detail:
                z.write(x, os.path.basename(x))
        E = syn = None
        try:
            if 'suivi' in f:
                E = calcul_efficacite()
                syn = RL.synthese(E, 30)
        except Exception:
            logging.exception('Efficacité des relances (génération avec les rapports)')
        cible = os.path.join(SORTIES, f'Recouvrement KAP - {TD}.xlsx')
        try:
            if os.path.exists(cible):
                os.remove(cible)
        except PermissionError:
            verrous.append(os.path.basename(cible))
            cible = os.path.join(SORTIES, f'Recouvrement KAP - {TD} ({dt.datetime.now():%Hh%M}).xlsx')
        principal = rec_synthese.ecrire(cible, r, E, syn)
        try:
            kapfay_presentation.sauver_situation(r, E, syn)
        except Exception:
            logging.exception('Situation pour la présentation')
        res = dict(date_txt=r['date'].strftime('%d/%m/%Y'), du=r['du'], encaisse=r['encaisse'], encaisse_stock=r['encaisse_stock'],
                   objectif=r['objectif'], kpi=r['kpi'], principal=os.path.basename(principal), zip_hai=f'Pour {DEST}/' + os.path.basename(zp),
                   anomalies=r['anomalies'], evol=r.get('evol'), comparer_choix=request.form.get('comparer', ''),
                   relances=(dict(n=int(syn.iloc[-1]['Courriers (fenêtre écoulée)']), payes=float(syn.iloc[-1]['% ayant payé']),
                                  taux=float(syn.iloc[-1]['Taux de recouvrement'])) if syn is not None and len(syn) else None),
                   genere=dt.datetime.now().strftime('%d/%m/%Y %H:%M'))
        pres = None
        if request.form.get('pres'):   # présentation direction à la demande, avec les rapports
            try:
                k_ = kapfay_presentation.indicateurs(kapfay_presentation.charger_situation(), kapfay_presentation.charger_saisie())
                pres = os.path.join(SORTIES, f"Point recouvrement direction - {k_['T']:%d-%m-%Y}.pptx")
                try:
                    if os.path.exists(pres):
                        os.remove(pres)
                except PermissionError:
                    pres = os.path.join(SORTIES, f"Point recouvrement direction - {k_['T']:%d-%m-%Y} ({dt.datetime.now():%Hh%M}).pptx")
                kapfay_presentation.construire(k_, pres)
                res['pres'] = os.path.basename(pres)
            except Exception as e:
                logging.exception('Présentation direction (avec les rapports)')
                pres = None
                res['pres_err'] = str(e)
        with open(RESULTAT, 'w', encoding='utf-8') as h:
            json.dump(res, h, ensure_ascii=False)
        msg = f"Rapports à jour au {res['date_txt']}."
        if pres:
            msg += f" Présentation direction créée : {os.path.basename(pres)} (dossier recouvrement\\sorties)."
            try:
                import sys
                if sys.platform.startswith('win'):
                    os.startfile(pres)  # noqa
            except Exception:
                logging.exception('Ouverture de la présentation')
        elif res.get('pres_err'):
            msg += f" ⚠ Présentation non créée : {res['pres_err']}"
        if verrous:
            msg += " Attention : fichier(s) ouvert(s) dans Excel (" + ', '.join(sorted(set(verrous))) + ") - ferme-les : les nouveaux fichiers portent l'heure dans leur nom."
        return redirect(url_for('rapports', msg=msg))

    @app.route('/rapports/telecharger/<path:nom>')
    def rapports_telecharger(nom):
        p = os.path.abspath(os.path.join(SORTIES, nom))
        if not p.startswith(os.path.abspath(SORTIES)) or not os.path.isfile(p):
            abort(404)
        return send_file(p, as_attachment=True)

    @app.route('/rapports/ouvrir')
    def rapports_ouvrir():
        try:
            os.startfile(SORTIES)  # Windows
        except Exception:
            pass
        return redirect(url_for('rapports'))

    @app.route('/rapports/periode', methods=['POST'])
    def rapports_periode():
        from openpyxl import load_workbook
        nom = os.path.basename(request.form.get('rapport', ''))
        src = os.path.join(REC, 'historique', nom)
        if not os.path.isfile(src):
            return redirect(url_for('rapports', err='Rapport introuvable dans recouvrement/historique.'))
        debut = pd.Timestamp(request.form.get('debut') or (rec_moteur.date_rapport_fichier(nom) or pd.Timestamp.today()))
        dos = os.path.join(REC, 'ouverture')
        arch = os.path.join(dos, 'anciennes')
        os.makedirs(arch, exist_ok=True)
        for p in glob.glob(os.path.join(dos, '*.xlsx')):
            shutil.move(p, os.path.join(arch, os.path.basename(p)))
        shutil.copy2(src, os.path.join(dos, nom))
        pf = os.path.join(REC, 'parametres_recouvrement.xlsx')
        wb = load_workbook(pf)
        ws = wb['Paramètres']
        for r in range(1, ws.max_row + 1):
            if str(ws.cell(r, 1).value or '').startswith('Date de début'):
                ws.cell(r, 2).value = debut.to_pydatetime()
        wb.save(pf)
        if os.path.exists(RESULTAT):
            os.remove(RESULTAT)
        return redirect(url_for('rapports', msg=f"Nouvelle période ouverte : stock {nom}, encaissements à partir du {debut:%d/%m/%Y}."))

    def calcul_efficacite():
        f = fichiers()
        for k, lib in (('suivi', 'le fichier de suivi des courriers'), ('factures', "l'extract des factures"), ('reglements', "l'extract des règlements")):
            if k not in f:
                raise ValueError(f"Il manque {lib} dans le dossier Données.")
        sig = json.dumps({k: (v, os.path.getmtime(v)) for k, v in f.items() if os.path.exists(v)}, sort_keys=True)
        if _cache['sig'] == sig:
            return _cache['E']
        T = pd.Timestamp(dt.date.today())
        suivi = RL.lire_suivi(f['suivi'], T)
        fac = rec_moteur.lire(f['factures'], header=4)
        nh = rec_moteur.lire(f['nh'], header=4) if 'nh' in f else None
        reg = rec_moteur.lire(f['reglements'], header=4)
        dnh = RL.dates_nh(CACHE_NH, [nh])
        try:
            prm = params()
            pic = prm.pic
        except Exception:
            pic = None
        E = RL.efficacite(suivi, fac, nh, reg, T, dnh, pic)
        noms = dict(zip(fac['Code Client'].astype(str).str.strip(), fac['Client'].astype(str).str.strip()))
        E['nom'] = E.cc.map(noms).fillna(E.cc)
        if 'pic' not in E:
            E['pic'] = E.personne
        E.loc[E.pic.isin(['', 'NON AFFECTÉ']) | E.pic.isna(), 'pic'] = E.personne
        _cache.update(sig=sig, E=E)
        return E

    def tableaux(E, w):
        par_niveau = RL.synthese(E, w).to_dict('records')
        c = E[E.recul >= w]
        par_pic = []
        for p, g in c.groupby('pic'):
            par_pic.append(dict(pic=p or '(non renseigné)', n=len(g), payes=(g[f'p{w}'] > 0).mean(), delai=g[g.delai <= w].delai.median(),
                                du=g.du.sum(), enc=g[f'p{w}'].sum(), taux=(g[f'p{w}'].clip(upper=g.du.where(g.du > 0, float('inf'))).sum() / g.du.sum()) if g.du.sum() else float('nan')))
        return par_niveau, sorted(par_pic, key=lambda x: -x['n'])

    def pct(x):
        return '–' if x is None or x != x else f"{100 * x:.1f} %".replace('.', ',')

    @app.route('/relances/efficacite')
    def efficacite():
        w = int(request.args.get('w', 30))
        resp = request.args.get('resp', '')
        try:
            E = calcul_efficacite()
        except Exception as e:
            logging.exception('Efficacité des relances')
            return rendre('efficacite', titre='Efficacité des relances', page='effi', err=str(e), w=w, resp=resp, pct=pct)
        pics = sorted(x for x in E.pic.dropna().unique() if x)
        Ef = E[E.pic == resp] if resp else E
        par_niveau, par_pic = tableaux(Ef, w)
        tot = par_niveau[-1]
        detail = Ef.sort_values('date', ascending=False).to_dict('records')
        return rendre('efficacite', titre='Efficacité des relances', page='effi', w=w, resp=resp, pics=pics, par_niveau=par_niveau,
                      par_pic=par_pic, tot=tot, detail=detail, pct=pct, err=None)

    @app.route('/relances/efficacite/export')
    def efficacite_export():
        return send_file(ecrire_efficacite(int(request.args.get('w', 30))), as_attachment=True)

    def ecrire_efficacite(w=30):
        E = calcul_efficacite()
        par_niveau, par_pic = tableaux(E, w)
        import tempfile
        out = os.path.join(tempfile.mkdtemp(prefix='kapfay_'), f"Efficacite_relances_{dt.date.today():%d-%m-%Y}.xlsx")
        det = E.sort_values('date')[['date', 'cc', 'nom', 'pic', 'niveau', 'envoye', 'du', 'avant30', 'p15', 'p30', 'p45', 'p_total', 'premier', 'delai', 'recul', 'retour']]
        det.columns = ['Date du courrier', 'Code client', 'Client', 'Recouvreuse', 'Niveau', 'Envoi confirmé', 'Dû à la date', 'Payé 30 j avant',
                       'Payé sous 15 j', 'Payé sous 30 j', 'Payé sous 45 j', 'Payé depuis', 'Date 1er paiement', 'Délai 1er paiement (j)',
                       'Jours écoulés', 'Retour / commentaire']
        with pd.ExcelWriter(out, engine='openpyxl') as xw:
            pd.DataFrame(par_niveau).to_excel(xw, sheet_name=f'Par niveau ({w} j)', index=False)
            pd.DataFrame(par_pic).rename(columns={'pic': 'Recouvreuse', 'n': 'Courriers', 'payes': '% ont payé', 'delai': 'Délai médian (j)',
                                                  'du': 'Montant relancé', 'enc': f'Encaissé sous {w} j', 'taux': 'Taux'}).to_excel(xw, sheet_name='Par recouvreuse', index=False)
            det.to_excel(xw, sheet_name='Détail des courriers', index=False)
            from openpyxl.styles import Font, PatternFill
            for ws in xw.book.worksheets:
                for c in ws[1]:
                    c.font = Font(bold=True, color='FFFFFF')
                    c.fill = PatternFill('solid', fgColor='135565')
                for col in ws.columns:
                    ws.column_dimensions[col[0].column_letter].width = min(40, max(11, len(str(col[0].value)) + 2))
                    for c in col[1:]:
                        if isinstance(c.value, float):
                            c.number_format = '0.0%' if ('%' in str(col[0].value) or col[0].value == 'Taux') else '#,##0'
                        elif isinstance(c.value, (dt.datetime, pd.Timestamp)):
                            c.number_format = 'dd/mm/yyyy'
                ws.freeze_panes = 'A2'
        return out
