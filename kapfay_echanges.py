# -*- coding: utf-8 -*-
"""Échanges avec le client : résumé des mails par une IA locale (Ollama) et phrase d'engagement dans les courriers.

- Les mails collés ne quittent pas le PC : ils sont envoyés à Ollama sur 127.0.0.1.
- Rien n'entre dans un courrier sans validation : l'IA remplit des cases que l'on relit et corrige.
- Tout est gardé dans recouvrement/echanges.json (jamais dans le fichier de suivi).
"""
import datetime as dt
import json
import os
import re
import urllib.error
import urllib.request

from flask import jsonify, redirect, request, url_for

from kapfay_chemins import ICI, CODE  # ICI = dossier de travail (données), CODE = fichiers de l'application
FICHIER = os.path.join(ICI, 'recouvrement', 'echanges.json')
OLLAMA = 'http://127.0.0.1:11434'
MODELE_DEFAUT = 'qwen2.5:3b'


# ------------------------------------------------------------------ stockage
def tout():
    try:
        with open(FICHIER, encoding='utf-8') as h:
            return json.load(h) or {}
    except Exception:
        return {}


def de(code):
    return tout().get(str(code), {})


def sauver(code, valeurs):
    d = tout()
    d[str(code)] = valeurs
    os.makedirs(os.path.dirname(FICHIER), exist_ok=True)
    tmp = FICHIER + '.tmp'
    with open(tmp, 'w', encoding='utf-8') as h:
        json.dump(d, h, ensure_ascii=False, indent=1)
    os.replace(tmp, FICHIER)


# ------------------------------------------------------------------ petites aides
def _date(s):
    s = str(s or '').strip()
    for f in ('%d/%m/%Y', '%Y-%m-%d', '%d-%m-%Y', '%d/%m/%y'):
        try:
            return dt.datetime.strptime(s, f).date()
        except ValueError:
            pass
    return None


def _montant(s):
    t = re.sub(r'[.,]\d{1,2}\s*$', '', str(s or '').strip())     # enlève les centimes
    chiffres = re.sub(r'\D', '', t)
    return int(chiffres) if chiffres else None


def _fcfa(n):
    return f"{n:,}".replace(',', ' ')


# ------------------------------------------------------------------ Ollama
def ollama_dispo():
    try:
        with urllib.request.urlopen(OLLAMA + '/api/tags', timeout=0.6) as r:
            return [m.get('name') for m in json.load(r).get('models', [])]
    except Exception:
        return None


def demarrer_ollama(attente=20):
    """Lance le service Ollama en arrière-plan, sans fenêtre, s'il ne répond pas. Renvoie la liste des modèles ou None."""
    if ollama_dispo() is not None:
        return ollama_dispo()
    import shutil
    import subprocess
    import time
    exe = shutil.which('ollama') or os.path.join(os.environ.get('LOCALAPPDATA', ''), 'Programs', 'Ollama', 'ollama.exe')
    if not exe or not os.path.exists(exe):
        return None
    try:
        drapeaux = 0x08000000 if os.name == 'nt' else 0          # CREATE_NO_WINDOW : aucune fenêtre
        subprocess.Popen([exe, 'serve'], creationflags=drapeaux, stdin=subprocess.DEVNULL,
                         stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, close_fds=True)
    except Exception:
        return None
    fin = time.time() + attente
    while time.time() < fin:
        time.sleep(0.5)
        m = ollama_dispo()
        if m is not None:
            return m
    return None


CONSIGNE = """Tu aides le service recouvrement d'un cabinet d'expertise comptable.
On te donne un fil de mails échangés avec un client qui doit des factures.
Réponds UNIQUEMENT avec un objet JSON contenant :
- "resume" : 2 ou 3 phrases en français, factuelles, sur l'état des échanges (ce que le client a dit, promis, contesté).
- "date_echange" : date du dernier échange où le client a pris un engagement, au format JJ/MM/AAAA, sinon "".
- "interlocuteur" : nom et fonction de la personne côté client qui s'est engagée, sinon "".
- "montant_promis" : montant que le client a promis de payer, en chiffres sans espace ni devise, sinon "".
- "date_promesse" : date à laquelle le client a promis de payer, au format JJ/MM/AAAA, sinon "".
Règles : n'invente rien. Si une information n'est pas clairement écrite dans les mails, laisse "".
Les dates relatives (« vendredi prochain », « fin du mois ») se calculent à partir de la date du mail concerné.
Date du jour : {aujourdhui}."""


_BRUIT = re.compile(
    r"^\s*(>|À\s*:|A\s*:|To\s*:|Cc\s*:|Cci\s*:|Bcc\s*:|Pièces? jointes?|Attachments?\s*:|"
    r"Envoyé (depuis|de mon)|Sent from|Get Outlook|Télécharger Outlook|\[cid:|\[image|<image)", re.I)
_FIN = re.compile(r"(ce message (et toutes les pièces|est confidentiel)|this (e-?mail|message) (and any|is confidential)|"
                  r"avant d.imprimer|please consider the environment|pensez à l.environnement)", re.I)


def nettoyer(texte, maxi=6000):
    """Retire ce qui ralentit l'IA sans rien apporter : citations '>', en-têtes À/Cc, mentions légales,
    signatures répétées, lignes en double, blancs. Garde le début du fil (les mails les plus récents)."""
    vues, lignes = set(), []
    for l in str(texte).replace('\r', '').split('\n'):
        l = re.sub(r'[ \t\u00a0]+', ' ', l).strip()
        if not l:
            if lignes and lignes[-1] != '':
                lignes.append('')
            continue
        if _BRUIT.match(l) or _FIN.search(l):
            continue
        cle = l.lower()
        if len(cle) > 25 and cle in vues:          # paragraphe déjà vu plus haut dans le fil
            continue
        vues.add(cle)
        lignes.append(l)
    propre = '\n'.join(lignes).strip()
    return propre[:maxi]


def prechauffer(modele=MODELE_DEFAUT):
    """Charge le modèle en mémoire à l'avance (appelé à l'ouverture de la fiche client)."""
    try:
        corps = json.dumps({'model': modele, 'prompt': '', 'keep_alive': '30m'}).encode('utf-8')
        req = urllib.request.Request(OLLAMA + '/api/generate', data=corps, headers={'Content-Type': 'application/json'})
        urllib.request.urlopen(req, timeout=120).read()
        return True
    except Exception:
        return False


def resumer(texte, modele=MODELE_DEFAUT):
    corps = {
        'model': modele,
        'stream': False,
        'format': 'json',
        'keep_alive': '30m',                          # le modèle reste chargé 30 minutes
        'options': {'temperature': 0, 'num_ctx': 3072, 'num_predict': 350},
        'messages': [
            {'role': 'system', 'content': CONSIGNE.format(aujourdhui=dt.date.today().strftime('%d/%m/%Y'))},
            {'role': 'user', 'content': nettoyer(texte)},
        ],
    }
    req = urllib.request.Request(OLLAMA + '/api/chat', data=json.dumps(corps).encode('utf-8'),
                                 headers={'Content-Type': 'application/json'})
    with urllib.request.urlopen(req, timeout=300) as r:
        rep = json.load(r)
    brut = rep.get('message', {}).get('content', '')
    try:
        d = json.loads(brut)
    except ValueError:
        m = re.search(r'\{.*\}', brut, re.S)
        d = json.loads(m.group(0)) if m else {}
    m = _montant(d.get('montant_promis'))
    return {
        'resume': str(d.get('resume') or '').strip(),
        'date_echange': (_date(d.get('date_echange')) or '') and _date(d.get('date_echange')).strftime('%d/%m/%Y'),
        'interlocuteur': str(d.get('interlocuteur') or '').strip(),
        'montant': _fcfa(m) if m else '',
        'date_promesse': (_date(d.get('date_promesse')) or '') and _date(d.get('date_promesse')).strftime('%d/%m/%Y'),
    }


# ------------------------------------------------------------------ phrase pour le courrier
def phrase(code, date_courrier=None):
    """Phrase d'engagement à insérer dans le courrier, ou '' (rien de validé / rien de promis)."""
    e = de(code)
    if not e or not e.get('inclure'):
        return ''
    montant = _montant(e.get('montant'))
    promesse = _date(e.get('date_promesse'))
    if not montant and not promesse:
        return ''
    debut = 'Lors de nos échanges'
    d_ech = _date(e.get('date_echange'))
    if d_ech:
        debut += f" du {d_ech.strftime('%d/%m/%Y')}"
    qui = (e.get('interlocuteur') or '').strip()
    if qui:
        debut += f" avec {qui}"
    quoi = f"la somme de {_fcfa(montant)} FCFA" if montant else 'les sommes dues'
    quand = f" au plus tard le {promesse.strftime('%d/%m/%Y')}" if promesse else ''
    jour = date_courrier or dt.date.today()
    if isinstance(jour, dt.datetime):
        jour = jour.date()
    if promesse and promesse >= jour:
        return f"{debut}, vous vous êtes engagé à régler {quoi}{quand}. Nous en prenons bonne note et comptons sur le respect de cet engagement."
    return f"{debut}, vous vous étiez engagé à régler {quoi}{quand}. À ce jour, cet engagement n'a pas été honoré."


# ------------------------------------------------------------------ page
BLOC = r"""
<h3>Échanges avec le client</h3>
{% set e = echange_de(c.code) %}
<form method="post" action="{{ url_for('echanges_enregistrer', code=c.code) }}" class="echanges">
 <p class="petit">Collez ici le fil de mails. Le bouton « Résumer » le fait lire par l'IA installée sur ce PC (Ollama) : rien ne part sur internet.
 Relisez toujours les cases avant d'enregistrer.</p>
 <textarea name="texte" id="ech_texte" rows="7" style="width:100%">{{ e.texte or '' }}</textarea>
 <p class="barre"><button type="button" id="ech_btn" onclick="echResumer()">✨ Résumer avec l'IA</button>
  <select id="ech_modele" title="Modèle d'IA (plus petit = plus rapide)" style="max-width:220px"></select>
  <span id="ech_etat" class="petit">{% if not ollama_actif() %}Ollama est en veille : il démarrera tout seul au premier clic (quelques secondes de plus).{% endif %}</span></p>
 <label><b>Résumé</b> <span class="petit">(interne, n'apparaît pas dans le courrier)</span></label>
 <textarea name="resume" id="ech_resume" rows="3" style="width:100%">{{ e.resume or '' }}</textarea>
 <div class="ech_cases">
  <label>Date de l'échange<br><input name="date_echange" id="ech_date_echange" value="{{ e.date_echange or '' }}" placeholder="JJ/MM/AAAA"></label>
  <label>Interlocuteur<br><input name="interlocuteur" id="ech_interlocuteur" value="{{ e.interlocuteur or '' }}" placeholder="ex. M. Diallo, gérant"></label>
  <label>Montant promis (FCFA)<br><input name="montant" id="ech_montant" value="{{ e.montant or '' }}" placeholder="ex. 500 000"></label>
  <label>Date promise<br><input name="date_promesse" id="ech_date_promesse" value="{{ e.date_promesse or '' }}" placeholder="JJ/MM/AAAA"></label>
 </div>
 <p><label><input type="checkbox" name="inclure" value="1" {{ 'checked' if e.inclure }}> Citer cet engagement dans les prochains courriers</label></p>
 {% if echange_phrase(c.code) %}<p class="petit">Phrase qui sera ajoutée : <i>« {{ echange_phrase(c.code) }} »</i></p>{% endif %}
 <p><button type="submit">Enregistrer</button> {% if e.maj %}<span class="petit">Dernière mise à jour : {{ e.maj }}</span>{% endif %}</p>
</form>
<style>.ech_cases{display:grid;grid-template-columns:repeat(4,1fr);gap:10px;margin:8px 0}.ech_cases input{width:100%}</style>
<script>
async function echResumer(){
  const t=document.getElementById('ech_texte').value.trim(), etat=document.getElementById('ech_etat'), b=document.getElementById('ech_btn');
  if(!t){etat.textContent='Collez d\'abord le fil de mails.';return;}
  b.disabled=true; const t0=Date.now();
  const chrono=setInterval(()=>{etat.textContent='L\'IA lit les mails… '+Math.round((Date.now()-t0)/1000)+' s';},1000);
  try{
    const r=await fetch('{{ url_for('echanges_resumer', code=c.code) }}',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({texte:t, modele:document.getElementById('ech_modele').value})});
    const d=await r.json();
    if(d.erreur){etat.textContent=d.erreur;}
    else{
      for(const k of ['resume','date_echange','interlocuteur','montant','date_promesse']){document.getElementById('ech_'+k).value=d[k]||'';}
      etat.textContent='Proposition prête en '+Math.round((Date.now()-t0)/1000)+' s : relisez et corrigez les cases, puis Enregistrer.';
    }
  }catch(e){etat.textContent='Erreur : '+e;}
  clearInterval(chrono);
  if(etat.textContent.startsWith('L\'IA lit')) etat.textContent='';
  b.disabled=false;
}
// liste des modèles installés + chargement du modèle en mémoire dès l'ouverture de la fiche
(async()=>{
  try{
    const r=await fetch('{{ url_for('echanges_modeles') }}'); const d=await r.json(); const s=document.getElementById('ech_modele');
    const ms=d.modeles.length?d.modeles:[d.defaut];
    for(const m of ms){const o=document.createElement('option'); o.value=m; o.textContent='Modèle : '+m; if(m===d.defaut||m===d.defaut+':latest') o.selected=true; s.appendChild(o);}
    fetch('{{ url_for('echanges_prechauffer') }}',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({modele:s.value})});
  }catch(e){}
})();
</script>
"""


def installer(app, rendre, m, ETAT):
    app.jinja_loader.mapping['echanges'] = BLOC
    app.jinja_env.globals['echange_de'] = de
    app.jinja_env.globals['echange_phrase'] = lambda code: phrase(code)
    m.HOOK_PHRASE_ECHANGE = phrase

    app.jinja_env.globals['ollama_actif'] = lambda: ollama_dispo() is not None

    def _choisir(modeles, demande=None):
        voulu = demande or ETAT['cfg'].get('ollama_modele') or MODELE_DEFAUT
        if modeles and voulu not in modeles and voulu + ':latest' not in modeles:
            voulu = next((x for x in modeles if x.startswith('qwen')), modeles[0])
        return voulu

    @app.route('/echanges/<code>/resumer', methods=['POST'])
    def echanges_resumer(code):
        texte = (request.get_json(silent=True) or {}).get('texte', '')
        if not texte.strip():
            return jsonify(erreur='Aucun texte.')
        modeles = demarrer_ollama()
        if modeles is None:
            return jsonify(erreur="Ollama n'a pas pu être démarré. Vérifiez qu'il est bien installé (ollama.com), ou remplissez les cases à la main.")
        voulu = _choisir(modeles, (request.get_json(silent=True) or {}).get('modele'))
        try:
            return jsonify(resumer(texte, voulu))
        except urllib.error.URLError as e:
            return jsonify(erreur=f"Ollama n'a pas répondu à temps ({e}).")
        except Exception as e:
            return jsonify(erreur=f"Résumé impossible : {e}")

    @app.route('/echanges/prechauffer', methods=['POST'])
    def echanges_prechauffer():
        import threading
        def _go():
            modeles = demarrer_ollama()
            if modeles is not None:
                prechauffer(_choisir(modeles, (request_json or {}).get('modele')))
        request_json = request.get_json(silent=True)
        threading.Thread(target=_go, daemon=True).start()
        return jsonify(ok=True)

    @app.route('/echanges/modeles')
    def echanges_modeles():
        return jsonify(modeles=ollama_dispo() or [], defaut=ETAT['cfg'].get('ollama_modele') or MODELE_DEFAUT)

    @app.route('/echanges/<code>', methods=['POST'])
    def echanges_enregistrer(code):
        f = request.form
        sauver(code, {
            'texte': f.get('texte', ''),
            'resume': f.get('resume', '').strip(),
            'date_echange': f.get('date_echange', '').strip(),
            'interlocuteur': f.get('interlocuteur', '').strip(),
            'montant': f.get('montant', '').strip(),
            'date_promesse': f.get('date_promesse', '').strip(),
            'inclure': f.get('inclure') == '1',
            'maj': dt.datetime.now().strftime('%d/%m/%Y %H:%M'),
        })
        return redirect(url_for('client', code=code) + '#echanges')
