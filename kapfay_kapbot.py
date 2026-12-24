# -*- coding: utf-8 -*-
"""KapBot — le petit assistant en bas à droite de KapFay.

Il pose des questions et répond à partir des données déjà chargées dans KapFay (extracts, rapports, dossiers
sensibles, rythme du mois). Tout reste sur le PC : aucune intelligence artificielle en ligne, aucune donnée envoyée.
Les réponses tiennent compte de la personne connectée : une recouvreuse ne voit que son portefeuille, sans
comparaison avec ses collègues ; la direction voit l'équipe.
"""
import datetime as dt
import html
import logging
import random
import unicodedata

from flask import jsonify, request

QUESTIONS = {
    'recouvreuse': [('jour', "Par quoi je commence aujourd'hui ?"), ('appels', 'Quels clients appeler en priorité ?'),
                    ('objectif', 'Où en est mon objectif ?'), ('moratoires', 'Quels moratoires surveiller ?'), ('conseil', 'Un conseil ?')],
    'direction': [('essentiel', "L'essentiel du mois"), ('decisions', 'Quels dossiers attendent une décision ?'),
                  ('debiteurs', 'Les plus gros débiteurs'), ('rythme', 'Le rythme est-il bon ?')],
    'admin': [('essentiel', "L'essentiel du mois"), ('decisions', 'Quels dossiers attendent une décision ?'),
              ('debiteurs', 'Les plus gros débiteurs'), ('rythme', 'Le rythme est-il bon ?'), ('reste', 'Que reste-t-il à faire ?')],
    'superadmin': [('jour', "Par quoi je commence aujourd'hui ?"), ('appels', 'Quels clients appeler en priorité ?'),
                   ('essentiel', "L'essentiel du mois"), ('decisions', 'Quels dossiers attendent une décision ?'),
                   ('reste', 'Que reste-t-il à faire ?'), ('conseil', 'Un conseil ?')],
}

MOTS_CLES = {
    'jour': ('commence', 'priorite', 'aujourd', 'faire', 'matin'), 'appels': ('appeler', 'appel', 'client', 'relancer', 'telephone'),
    'objectif': ('objectif', 'kpi', 'taux', 'atteint'), 'moratoires': ('moratoire', 'echeance', 'plan'),
    'essentiel': ('essentiel', 'resume', 'mois', 'situation', 'bilan'), 'decisions': ('decision', 'direction', 'valider', 'contentieux'),
    'debiteurs': ('debiteur', 'gros', 'doit', 'plus', 'client', 'appeler'), 'rythme': ('rythme', 'retard', 'avance', 'projection'),
    'reste': ('reste', 'cloture', 'rapport', 'extract'), 'conseil': ('conseil', 'astuce', 'aide', 'motivation'),
}

CONSEILS = [
    "Appelle avant d'écrire : un coup de fil de deux minutes obtient souvent une date de paiement, qu'un courrier n'obtient pas.",
    "Note chaque promesse de règlement dans le dossier du client : KapFay te préviendra si elle n'est pas tenue.",
    "Commence par les clients qui doivent le plus et qui ont payé récemment : ce sont eux qui paient le plus vite.",
    "Un client qui ne peut pas tout payer ? Propose un moratoire : une petite échéance tenue vaut mieux qu'une grosse promesse.",
    "Les factures de plus de 90 jours sont les plus difficiles : une relance par semaine, sans les laisser vieillir davantage.",
    "Avant une relance, vérifie l'onglet Encaissements : le client a peut-être déjà payé hier.",
]


def _n(x):
    return f"{float(x):,.0f}".replace(',', ' ')


def _m(x):
    return f"{float(x) / 1e6:.1f} M".replace('.', ',')


def _sans_accents(t):
    return unicodedata.normalize('NFKD', t.lower()).encode('ascii', 'ignore').decode()


def _ul(items):
    return '<ul>' + ''.join(f'<li>{i}</li>' for i in items) + '</ul>' if items else ''


def _nom(cc):
    try:
        import kapfay_presentation as KP
        return KP.nom_client(cc)
    except Exception:
        return cc


def _a(href, txt):
    return f'<a href="{href}">{html.escape(txt)}</a>'


def installer(app, rendre, m, ETAT):
    import kapfay_utilisateurs as KU

    def clients(pic=None):
        dn = ETAT.get('donnees')
        cl = list(getattr(dn, 'clients', {}).values()) if dn else []
        return [c for c in cl if not pic or c.get('responsable') == pic]

    def rythme(pic=None):
        try:
            import kapfay_indicateurs as KI
            ind = KI.indicateurs()
            if not ind:
                return None, None
            if pic:
                return next((x for x in ind['rythme'] if x['pic'] == pic), None), ind
            return ind['equipe'], ind
        except Exception:
            logging.exception('KapBot : rythme')
            return None, None

    def vues(pic=None):
        try:
            import kapfay_dossiers as KD
            return [v for v in KD.toutes_les_vues(ETAT.get('donnees')) if not pic or v.get('responsable') == pic]
        except Exception:
            return []

    def repondre(cle, u):
        pic = KU.portefeuille_force() or (u.get('portefeuille') if cle in ('jour', 'appels', 'objectif', 'moratoires') else None)
        if cle == 'jour':
            cl = clients(pic)
            sugg = [c for c in cl if c.get('suggestion')]
            alertes = [(v, [a for a in v['alertes'] if a['niveau'] in ('crit', 'warn')]) for v in vues(pic)]
            alertes = [(v, a) for v, a in alertes if a]
            r, _ = rythme(pic)
            out = []
            if alertes:
                out.append(f"<b>{len(alertes)} dossier(s) sensible(s) en alerte</b>, à traiter d'abord : " +
                           ', '.join(_a(f"/dossiers/{v['code']}", v['nom']) for v, _ in alertes[:3]) + '.')
            if sugg:
                out.append(f"<b>{len(sugg)} courrier(s) de relance</b> à préparer ({_m(sum(c.get('solde') or 0 for c in sugg))} en jeu) : {_a('/', 'voir les suggestions')}.")
            if r:
                out.append(f"Pour ton objectif : il reste <b>{_m(max(r['objectif'] - r['recouvre'], 0))}</b>, soit environ "
                           f"<b>{_m(r['par_jour'] or 0)} par jour ouvré</b>.")
            return 'Voici ton plan pour aujourd\'hui :' + _ul(out) if out else "Rien d'urgent aujourd'hui : profites-en pour appeler les clients qui doivent le plus."
        if cle == 'appels':
            cl = sorted([c for c in clients(pic) if (c.get('solde') or 0) > 0], key=lambda c: -(c.get('solde') or 0) * (1.5 if (c.get('age_max') or 0) <= 90 else 1))
            if not cl:
                return "Aucun client débiteur dans ce portefeuille."
            return ("Les clients à appeler d'abord (gros montants, et dettes pas encore trop anciennes, donc plus faciles à récupérer) :" +
                    _ul(f"{_a('/client/' + c['code'], c['nom'])} — {_n(c['solde'])} FCFA, plus ancienne facture {c.get('age_max') or 0} j"
                        + (f" · {html.escape(c.get('telephone'))}" if c.get('telephone') else '') for c in cl[:5]))
        if cle == 'objectif':
            r, _ = rythme(pic)
            if not r:
                return "Je n'ai pas encore le rythme du mois : il faut mettre à jour les rapports."
            ok = r['statut'] in ('En avance', 'Dans le rythme')
            return (f"Tu as recouvré <b>{_m(r['recouvre'])}</b> sur un objectif de <b>{_m(r['objectif'])}</b>, soit "
                    f"<b>{100 * (r['taux'] or 0):.0f} %</b>. Statut : <b>{r['statut']}</b>. " +
                    ("Bravo, continue comme ça !" if ok else f"Il faut environ {_m(r['par_jour'] or 0)} par jour ouvré pour l'atteindre : tu peux le faire.") +
                    (f" <span class='petit'>({r['conge']})</span>" if r.get('conge') else ''))
        if cle == 'moratoires':
            _, ind = rythme()
            mo = [x for x in (ind or {}).get('mora', []) if not pic or x.get('pic') == pic]
            if not mo:
                return "Aucun moratoire à surveiller ce mois-ci."
            mo.sort(key=lambda x: (x['statut'] == 'À jour', -x['reste']))
            return "Moratoires du mois :" + _ul(f"{_a('/dossiers/' + x['cc'], x['client'])} — {x['statut']}, reste {_n(x['reste'])} FCFA (échéances {x['echeances']})" for x in mo[:6])
        if cle in ('essentiel', 'rythme'):
            r, ind = rythme()
            if not r:
                return "Les rapports ne sont pas encore à jour."
            txt = (f"Équipe : <b>{_m(r['recouvre'])}</b> recouvrés sur un objectif de <b>{_m(r['objectif'])}</b> "
                   f"(<b>{100 * r['taux']:.1f} %</b>)".replace('.', ',') + f", pour un rythme attendu de {100 * r['part']:.0f} % à ce jour. ")
            if cle == 'rythme':
                txt += (f"Statut : <b>{r['statut']}</b>. À ce rythme, on finirait vers <b>{_m(r['projection'])}</b>. "
                        f"Il faut {_m(r['par_jour'] or 0)} par jour ouvré pour atteindre l'objectif.")
            else:
                tm = ind.get('tot_m') or {}
                txt += f"Il reste {_m(max(r['objectif'] - r['recouvre'], 0))} à recouvrer."
                if tm.get('attendu'):
                    txt += f" Moratoires : {_m(tm.get('recu', 0))} reçus sur {_m(tm['attendu'])} d'échéances."
                txt += f" Détail : {_a('/tableau', 'tableau de bord')}, {_a('/rapports', 'rapports & KPI')}."
            return txt
        if cle == 'decisions':
            out, vus = [], set()
            noms = getattr(ETAT.get('donnees'), 'clients', {}) or {}
            for v in vues():
                for a in v['alertes']:
                    t = a['texte'].lower()
                    if v['code'] not in vus and ('direction' in t or 'déchéance' in t or 'demeure' in t or 'contentieux' in t):
                        vus.add(v['code'])
                        nom = v['nom'] if v['nom'] != v['code'] else noms.get(v['code'], {}).get('nom') or _nom(v['code'])
                        out.append(f"{_a('/dossiers/' + v['code'], nom)} — {html.escape(a['texte'])}")
            try:
                import kapfay_presentation as KP
                for x in KP.charger_saisie().get('statuts', []):
                    if x.get('statut') == 'Décision de la direction' and x['cc'] not in vus:
                        c = (getattr(ETAT.get('donnees'), 'clients', {}) or {}).get(x['cc'], {})
                        out.append(f"{_a('/client/' + x['cc'], c.get('nom') or _nom(x['cc']))} — {html.escape(x.get('note') or 'décision de la direction')}")
            except Exception:
                pass
            return ("Dossiers qui attendent une décision :" + _ul(out[:8])) if out else "Aucun dossier n'attend de décision de la direction pour l'instant."
        if cle == 'debiteurs':
            cl = sorted([c for c in clients() if (c.get('solde') or 0) > 0], key=lambda c: -(c.get('solde') or 0))[:5]
            tot = sum(c.get('solde') or 0 for c in clients())
            return (f"Les 5 plus gros débiteurs ({_m(sum(c['solde'] for c in cl))} sur {_m(tot)} dus) :" +
                    _ul(f"{_a('/client/' + c['code'], c['nom'])} — {_n(c['solde'])} FCFA, {c.get('age_max') or 0} j" for c in cl))
        if cle == 'reste':
            out = []
            try:
                g = app.jinja_env.globals
                if 'cloture_a_faire' in g and g['cloture_a_faire']():
                    out.append(_a('/cloture', 'Préparer la clôture du mois'))
            except Exception:
                pass
            try:
                import json
                import os
                from kapfay_chemins import ICI
                with open(os.path.join(ICI, 'recouvrement', 'dernier_resultat.json'), encoding='utf-8') as h:
                    rr = json.load(h)
                out.append(f"Rapports mis à jour le {rr.get('genere', '?')} (extracts du {rr.get('date_txt', '?')}) : "
                           f"{_a('/rapports', 'les remettre à jour')} si de nouveaux extracts Guindy sont arrivés.")
            except Exception:
                out.append(_a('/rapports', 'Mettre à jour les rapports'))
            out.append(_a('/presentation', 'Vérifier la présentation direction'))
            return 'Ce qu\'il reste à faire :' + _ul(out)
        if cle == 'conseil':
            return random.choice(CONSEILS)
        return "Je n'ai pas compris. Choisis une des questions ci-dessous."

    @app.route('/kapbot', methods=['GET', 'POST'])
    def kapbot():
        u = KU.courant()
        if not u:
            return jsonify(ok=False)
        qs = QUESTIONS.get(u['role'], QUESTIONS['recouvreuse'])
        q = (request.values.get('q') or '').strip()
        if not q:
            return jsonify(ok=True, questions=qs, bonjour=f"{KU.salut()} {KU.nom_affiche(u) if u.get('civilite') else u['prenom']} ! Je suis KapBot. Que veux-tu savoir ?"
                           if not u.get('civilite') else f"{KU.salut()} {KU.nom_affiche(u)}. Je suis KapBot, que puis-je vous montrer ?")
        cle = q if q in dict(qs) else None
        if not cle:
            t = _sans_accents(q)
            cle = max(dict(qs), key=lambda k: sum(w in t for w in MOTS_CLES.get(k, ())))
            if not any(w in t for w in MOTS_CLES.get(cle, ())):
                cle = None
        try:
            rep = repondre(cle, u) if cle else "Je ne sais pas encore répondre à ça. Voici ce que je sais faire :"
        except Exception:
            logging.exception('KapBot')
            rep = "Je n'arrive pas à lire les données pour le moment : recharge-les depuis la page Données."
        return jsonify(ok=True, reponse=rep, questions=qs)


WIDGET = r"""<style>
#kb-btn{position:fixed;right:22px;bottom:70px;z-index:70;display:flex;align-items:center;gap:8px;border:0;border-radius:26px;padding:10px 16px 10px 12px;background:#135565;color:#fff;font:600 13.5px "Segoe UI",Arial,sans-serif;box-shadow:0 8px 24px rgba(16,46,56,.28);cursor:pointer;transition:transform .15s}
#kb-btn:hover{transform:translateY(-2px)}#kb-btn .kb-av{width:26px;height:26px;border-radius:50%;background:#5fc4b8;display:flex;align-items:center;justify-content:center;font-size:15px}
#kb-panneau{position:fixed;right:22px;bottom:124px;z-index:71;width:370px;max-height:min(560px,75vh);display:none;flex-direction:column;background:#fff;border:1px solid #dde3ea;border-radius:16px;box-shadow:0 18px 50px rgba(16,46,56,.25);overflow:hidden;font:13.5px/1.45 "Segoe UI",Arial,sans-serif;color:#1d2733}
#kb-panneau.on{display:flex;animation:kf-entree .2s ease-out}
#kb-tete{display:flex;align-items:center;gap:10px;padding:12px 14px;background:#135565;color:#fff}#kb-tete b{flex:1}
#kb-tete button{background:transparent;border:0;color:#fff;font-size:18px;cursor:pointer;padding:0 4px}
#kb-fil{flex:1;overflow-y:auto;padding:12px;display:flex;flex-direction:column;gap:8px;background:#f6f8fa}
.kb-m{max-width:88%;padding:8px 11px;border-radius:12px;background:#fff;border:1px solid #e3e8ee}.kb-m ul{margin:6px 0 0;padding-left:18px}
.kb-m.moi{align-self:flex-end;background:#1b6f84;color:#fff;border-color:#1b6f84}
#kb-q{display:flex;flex-wrap:wrap;gap:6px;padding:10px 12px;border-top:1px solid #edf0f4;background:#fff}
#kb-q button{border:1px solid #cfe1e6;background:#eef7f8;color:#135565;border-radius:14px;padding:5px 10px;font:12.5px inherit;cursor:pointer}
#kb-f{display:flex;gap:6px;padding:0 12px 12px;background:#fff}#kb-f input{flex:1;border:1px solid #c7d0da;border-radius:8px;padding:7px 9px;font:inherit}
.th-nuit #kb-panneau{background:#102530;color:#E6EEF2;border-color:#1C3A47}.th-nuit #kb-fil{background:#0C1E27}.th-nuit .kb-m{background:#102530;border-color:#1C3A47}
.th-nuit #kb-q,.th-nuit #kb-f{background:#102530;border-color:#1C3A47}.th-nuit #kb-q button{background:#173341;color:#F3E3BE;border-color:#24485A}
.th-nuit #kb-btn,.th-nuit #kb-tete{background:#C99A3F;color:#1A1405}
.th-editorial #kb-btn,.th-editorial #kb-tete{background:#1F3B2D}
body:not(:has(.pied)) #kb-btn{bottom:22px}body:not(:has(.pied)) #kb-panneau{bottom:76px}
body:has(.kf-moi) .kf-sapins{bottom:100px}
@media print{#kb-btn,#kb-panneau{display:none}}
</style>
<button id="kb-btn" type="button" aria-label="Ouvrir KapBot"><span class="kb-av" aria-hidden="true">🤖</span>KapBot</button>
<div id="kb-panneau" role="dialog" aria-label="KapBot">
 <div id="kb-tete"><span class="kb-av" aria-hidden="true">🤖</span><b>KapBot</b><button type="button" id="kb-x" aria-label="Fermer">×</button></div>
 <div id="kb-fil" aria-live="polite"></div>
 <div id="kb-q"></div>
 <form id="kb-f"><input id="kb-t" type="text" placeholder="Pose ta question…" aria-label="Question pour KapBot"><button type="submit">Envoyer</button></form>
</div>
<script>
(function(){var P=document.getElementById('kb-panneau'),F=document.getElementById('kb-fil'),Q=document.getElementById('kb-q'),dejà=false;
function msg(h,moi){var d=document.createElement('div');d.className='kb-m'+(moi?' moi':'');if(moi)d.textContent=h;else d.innerHTML=h;F.appendChild(d);F.scrollTop=F.scrollHeight;}
function boutons(qs){Q.innerHTML='';qs.forEach(function(q){var b=document.createElement('button');b.type='button';b.textContent=q[1];b.onclick=function(){demander(q[0],q[1]);};Q.appendChild(b);});}
function demander(q,lib){msg(lib||q,true);fetch('/kapbot?q='+encodeURIComponent(q)).then(function(r){return r.json();}).then(function(d){if(d.reponse)msg(d.reponse);if(d.questions)boutons(d.questions);}).catch(function(){msg("Je n'arrive pas à répondre pour le moment.");});}
function ouvrir(){P.classList.add('on');if(!dejà){dejà=true;fetch('/kapbot').then(function(r){return r.json();}).then(function(d){if(d.bonjour)msg(d.bonjour);if(d.questions)boutons(d.questions);});}setTimeout(function(){document.getElementById('kb-t').focus();},50);}
document.getElementById('kb-btn').onclick=function(){P.classList.contains('on')?P.classList.remove('on'):ouvrir();};
document.getElementById('kb-x').onclick=function(){P.classList.remove('on');};
document.getElementById('kb-f').onsubmit=function(e){e.preventDefault();var t=document.getElementById('kb-t');if(t.value.trim()){demander(t.value.trim());t.value='';}};
document.addEventListener('keydown',function(e){if(e.key==='Escape')P.classList.remove('on');});
})();
</script>"""
