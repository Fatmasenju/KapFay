# -*- coding: utf-8 -*-
"""KapFay — tableau de bord : la situation de l'équipe en un coup d'œil (aucun classement entre recouvreuses).

Tout vient de calculs déjà faits ailleurs (dernière mise à jour des rapports, rythme du mois, encaissements,
dossiers sensibles) : la page ne relit aucun extract. Chaque bloc est indépendant : s'il ne peut pas être
calculé, il est simplement masqué.
"""
import json
import logging
import os

from kapfay_chemins import ICI, CODE  # ICI = dossier de travail (données), CODE = fichiers de l'application
REC = os.path.join(ICI, 'recouvrement')

PAGE = r"""{% extends 'base' %}{% block contenu %}
<style>
.tb-tete{display:flex;align-items:flex-end;justify-content:space-between;gap:16px;flex-wrap:wrap;margin-bottom:16px}
.tb-grille{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:14px;margin-bottom:16px}
.tb-k{background:#fff;border:1px solid var(--bord);border-radius:12px;padding:16px 18px;box-shadow:var(--ombre);position:relative;overflow:hidden}
.tb-k span{display:block;color:var(--gris);font-size:12px;letter-spacing:.2px}
.tb-k b{display:block;font-size:26px;font-weight:650;margin:4px 0 2px;font-variant-numeric:tabular-nums;color:#14303a}
.tb-k small{color:var(--gris);font-size:12px}
.tb-k::before{content:'';position:absolute;left:0;top:0;bottom:0;width:4px;background:var(--acc,#1b6f84)}
.tb-jauge{height:8px;background:#eef2f7;border-radius:5px;position:relative;margin:10px 0 4px}
.tb-jauge i{position:absolute;left:0;top:0;bottom:0;border-radius:5px;background:linear-gradient(90deg,#1b6f84,#3aa39a);transition:width 1s ease}
.tb-jauge em{position:absolute;top:-4px;bottom:-4px;width:2px;background:#c9a35a}
.tb-deux{display:grid;grid-template-columns:3fr 2fr;gap:14px;margin-bottom:16px}
.tb-bloc{background:#fff;border:1px solid var(--bord);border-radius:12px;padding:16px 18px;box-shadow:var(--ombre)}
.tb-bloc h3{margin:0 0 2px;font-size:15px}.tb-bloc .petit{margin:0 0 12px}
.tb-hist{display:flex;align-items:flex-end;gap:8px;height:150px;padding-top:8px}
.tb-hist div{flex:1;display:flex;flex-direction:column;align-items:center;justify-content:flex-end;height:100%;gap:4px;min-width:0}
.tb-hist i{display:block;width:100%;max-width:46px;border-radius:5px 5px 0 0;background:#1b6f84;transition:height .8s ease;height:0}
.tb-hist div.cours i{background:repeating-linear-gradient(45deg,#8fc3c6,#8fc3c6 4px,#a9d3d5 4px,#a9d3d5 8px)}
.tb-hist small{font-size:10.5px;color:var(--gris);white-space:nowrap}
.tb-hist b{font-size:10.5px;color:#14303a;font-weight:600;white-space:nowrap}
.tb-faire a{display:flex;align-items:center;justify-content:space-between;gap:10px;padding:9px 10px;border-radius:8px;text-decoration:none;color:inherit;border:1px solid transparent}
.tb-faire a:hover{background:#f4f8fa;border-color:var(--bord)}
.tb-faire a b{font-variant-numeric:tabular-nums}
.tb-raccourcis{display:flex;gap:10px;flex-wrap:wrap}
@media (max-width:1200px){.tb-grille{grid-template-columns:repeat(2,minmax(0,1fr))}.tb-deux{grid-template-columns:1fr}}
</style>
<div class="tb-tete"><div><h2>Tableau de bord</h2>
<p class="sous" style="margin:0">{% if r %}Situation au {{ r.date_txt }} · période du {{ ind.debut.strftime('%d/%m') if ind else '…' }} · rapports mis à jour le {{ r.genere }}{% else %}Mets à jour les rapports pour remplir ce tableau.{% endif %} · équipe entière, sans classement.</p></div>
<div class="tb-raccourcis">
 <form method="post" action="{{ url_for('rapports_generer') }}" style="margin:0"><input type="hidden" name="comparer" value=""><button type="submit" data-attente="Mise à jour des rapports…">🔄 Mettre à jour les rapports</button></form>
 <a class="btn sec" href="{{ url_for('presentation') }}">📊 Présentation direction</a>
</div></div>
{% if r %}{% set k_obj = r.kpi|map(attribute='objectif')|sum if r.kpi else r.objectif %}{% set k_rec = r.kpi|map(attribute='recouvre')|sum if r.kpi else r.encaisse_stock %}
<div class="tb-grille">
 <div class="tb-k" style="--acc:#1b6f84"><span>Dû au {{ r.date_txt[:5] }}</span><b data-compte>{{ r.du|fcfa }}</b>
  <small>{% if r.evol %}{{ '−' if r.evol.total.variation < 0 else '+' }}{{ (r.evol.total.variation|abs)|fcfa }} depuis le {{ r.evol.date_ref[:5] }}{% else %}FCFA{% endif %}</small></div>
 <div class="tb-k" style="--acc:#3aa39a"><span>Encaissé depuis le {{ ind.debut.strftime('%d/%m') if ind else 'début de période' }}</span><b data-compte>{{ r.encaisse|fcfa }}</b>
  <small>dont {{ k_rec|fcfa }} sur le stock d'ouverture (objectif)</small></div>
 <div class="tb-k" style="--acc:#c9a35a"><span>Objectif du mois atteint</span><b data-compte>{{ ('%.1f'|format(100*k_rec/k_obj))|replace('.',',') if k_obj else '–' }} %</b>
  {% if eq %}<div class="tb-jauge" title="Trait doré = rythme attendu à ce jour"><i style="width:0" data-l="{{ [100*(eq.taux or 0),100]|min }}"></i><em style="left:{{ 100*eq.part }}%"></em></div>
  <small>{{ eq.statut }} · rythme attendu {{ ('%.0f'|format(100*eq.part)) }} %</small>{% else %}<small>{{ k_rec|fcfa }} sur {{ k_obj|fcfa }}</small>{% endif %}</div>
 <div class="tb-k" style="--acc:#c0392b"><span>Reste à recouvrer pour l'objectif</span><b data-compte>{{ ([k_obj - k_rec, 0]|max)|fcfa }}</b>
  <small>{% if eq and eq.par_jour is not none %}soit {{ eq.par_jour|fcfa }} par jour ouvré restant{% else %}FCFA{% endif %}</small></div>
</div>
{% endif %}
<div class="tb-deux">
 <div class="tb-bloc"><h3>Encaissements par semaine</h3><p class="petit">Les {{ sem|length }} dernières semaines, toute l'équipe, KAP CONSEIL et avances compris · semaine en cours hachurée{% if dext %} · extract du {{ dext }}{% endif %}</p>
 {% if sem %}{% set mx = sem|map(attribute='montant')|max %}<div class="tb-hist">{% for s in sem %}<div class="{{ 'cours' if s.en_cours }}" title="{{ s.lib }} : {{ s.montant|fcfa }} FCFA, {{ s.clients }} clients">
  <b>{{ '%.1f'|format(s.montant/1e6)|replace('.',',') }} M</b><i data-h="{{ (100*s.montant/mx) if mx else 0 }}"></i><small>{{ s.lib[11:16] }}</small></div>{% endfor %}</div>
  <p class="petit" style="margin:10px 0 0"><a href="/encaissements?vue=semaines">Voir le détail des encaissements →</a></p>
 {% else %}<p class="petit">Encaissements indisponibles : vérifie l'extract des règlements dans Données.</p>{% endif %}</div>
 <div class="tb-bloc tb-faire"><h3>À faire</h3><p class="petit">Ce qui attend une action, d'après les extracts et les dossiers.</p>
  <a href="{{ url_for('suggestions') }}"><span>✉️ Courriers de relance suggérés{% if resp %} ({{ resp }}){% endif %}</span><b>{{ compte_niveaux.values()|sum }}</b></a>
  {% if nb_alertes is not none %}<a href="/dossiers"><span>🛡️ Alertes sur les dossiers sensibles</span><b style="color:{{ '#c0392b' if nb_alertes else 'inherit' }}">{{ nb_alertes }}</b></a>{% endif %}
  {% if mora %}<a href="{{ url_for('rapports') }}#moratoires"><span>🤝 Moratoires : reçu / échéances du mois</span><b>{{ ('%.1f'|format(mora.recu/1e6))|replace('.',',') }} M / {{ ('%.1f'|format(mora.attendu/1e6))|replace('.',',') }} M</b></a>{% endif %}
  {% if cloture %}<a href="/cloture"><span>🗓️ Clôture du mois à préparer</span><b style="color:#c0392b">!</b></a>{% endif %}
  {% if credits %}<a href="{{ url_for('rapports') }}"><span>💳 Crédits clients à imputer dans Guindy</span><b>{{ credits.imputable|fcfa }}</b></a>{% endif %}
  {% if bilan %}<a href="/bilan"><span>📘 Bilan annuel</span><b class="petit" style="font-weight:400">{{ bilan }}</b></a>{% endif %}
 </div>
</div>
<script>
requestAnimationFrame(function(){setTimeout(function(){
 document.querySelectorAll('.tb-hist i[data-h]').forEach(function(e){e.style.height=Math.max(2,parseFloat(e.dataset.h)*0.82)+'%';});
 document.querySelectorAll('.tb-jauge i[data-l]').forEach(function(e){e.style.width=e.dataset.l+'%';});},60);});
</script>
{% endblock %}"""


def installer(app, rendre, m, ETAT):
    app.jinja_loader.mapping['tableau'] = PAGE
    app.jinja_env.globals['tableau_actif'] = True

    @app.route('/tableau')
    def tableau():
        r = ind = eq = mora = credits = None
        sem, dext, nb_alertes, cloture, bilan = [], '', None, False, None
        try:
            with open(os.path.join(REC, 'dernier_resultat.json'), encoding='utf-8') as h:
                r = json.load(h)
        except Exception:
            r = None
        try:
            import kapfay_indicateurs as KI
            ind = KI.indicateurs()
            if ind:
                eq = ind.get('equipe')
                tm = ind.get('tot_m') or {}
                mora = tm if tm.get('attendu') else None
        except Exception:
            logging.exception('Tableau de bord : rythme')
        try:
            import kapfay_encaissements as KE
            a, dext = KE.calcul(ETAT)
            sem = list(reversed(a['semaines'][:10]))
        except Exception:
            logging.exception('Tableau de bord : encaissements')
        g = app.jinja_env.globals
        try:
            nb_alertes = g['dossiers_nb_alertes']() if 'dossiers_nb_alertes' in g else None
        except Exception:
            logging.exception('Tableau de bord : alertes')
        try:
            cloture = bool(g['cloture_a_faire']()) if 'cloture_a_faire' in g else False
        except Exception:
            logging.exception('Tableau de bord : clôture')
        try:
            c_ = g['credits_info']() if 'credits_info' in g else None
            credits = c_ if c_ and c_.get('imputable') else None
        except Exception:
            logging.exception('Tableau de bord : crédits')
        try:
            import kapfay_bilan as KB
            b = KB.dernier()
            bilan = f"au {b['date']}" if b else 'à générer'
        except Exception:
            bilan = None
        resp = (ETAT.get('cfg') or {}).get('responsable_par_defaut', '')
        return rendre('tableau', titre='Tableau de bord', page='tableau', r=r, ind=ind, eq=eq, mora=mora, sem=sem, dext=dext,
                      nb_alertes=nb_alertes, cloture=cloture, credits=credits, bilan=bilan, resp=resp)
