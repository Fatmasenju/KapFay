# -*- coding: utf-8 -*-
"""KapFay — utilisateurs, rôles et accès, mots de bienvenue personnalisés.

Rôles :
  superadmin  : tout, y compris la gestion des utilisateurs et la configuration ;
  admin       : voit tout, mais ne modifie ni la configuration, ni les données, ni la répartition, ni les clôtures ;
  direction   : pilotage (tableau de bord, rapports, encaissements, présentation, bilan) et dossiers sensibles en lecture ;
  recouvreuse : son portefeuille (suggestions, courriers, dossiers sensibles, encaissements, fiches clients).
Les utilisateurs sont dans recouvrement/utilisateurs.json (codes PIN chiffrés, jamais en clair).
Ce contrôle d'accès organise le travail dans KapFay ; il ne remplace pas les droits Windows / OneDrive sur les fichiers.
"""
import datetime as dt
import json
import logging
import os
import random
import re
import secrets
import threading

from flask import g, redirect, request, session, url_for
from werkzeug.security import check_password_hash, generate_password_hash

from kapfay_chemins import ICI

FICHIER = os.path.join(ICI, 'recouvrement', 'utilisateurs.json')
SECRET = os.path.join(ICI, 'recouvrement', '.cle_session')
_VERROU = threading.Lock()

ROLES = {'superadmin': 'Super-administratrice', 'admin': 'Administratrice (lecture)', 'direction': 'Direction', 'recouvreuse': 'Recouvreuse'}

DEFAUT = [
    dict(id='fatma', prenom='Fatma', nom='Diop', civilite='', role='superadmin', portefeuille='FATIMA'),
    dict(id='hai', prenom='Hai', nom='Dang', civilite='Madame', role='admin', portefeuille=''),
    dict(id='radoine', prenom='Radoine', nom='Kreaime', civilite='Monsieur', role='direction', portefeuille=''),
    dict(id='rayan', prenom='Rayan', nom='Darwiche', civilite='Monsieur', role='direction', portefeuille=''),
    dict(id='fary', prenom='Fary', nom='', civilite='', role='recouvreuse', portefeuille='FARY'),
    dict(id='maya', prenom='Maya', nom='', civilite='', role='recouvreuse', portefeuille='MAYA'),
    dict(id='seynabou', prenom='Seynabou', nom='', civilite='', role='recouvreuse', portefeuille='SEYNABOU'),
]

# ------------------------------------------------------------------------------------------------ accès
# Chaque page ou action de KapFay appartient à une section ; on peut « voir » une section et, pour certaines, y « modifier ».
TOUJOURS = ('/assets', '/static', '/ping', '/version', '/premier_plan', '/quitter', '/connexion', '/deconnexion', '/kapbot',
            '/apparence', '/sons')

SECTIONS = [  # clé, libellé, ce que « voir » permet, ce que « modifier » permet (None = pas d'action)
    ('relances', 'Relances', 'Suggestions, courriers, lots', 'Générer les courriers, ajouter au suivi'),
    ('dossiers', 'Dossiers sensibles et fiches clients', 'Consulter les dossiers et les fiches', 'Noter promesses, échanges, statuts ; proposer un moratoire'),
    ('moratoires', 'Moratoires', None, 'Valider, signer, refuser ; Excel des moratoires'),
    ('encaissements', 'Encaissements', 'Consulter les encaissements', None),
    ('pilotage', 'Pilotage', 'Tableau de bord, rapports & KPI, présentation, bilan, efficacité', 'Mettre à jour rapports, présentation et bilan'),
    ('fin_mois', 'Fin de mois', 'Envoi des factures, clôture', 'Déposer les extracts, préparer et valider la clôture'),
    ('juridique', 'Juridique', 'PV AGO / AGE', None),
    ('config', 'Configuration', 'Données, modèles, paramètres', 'Modifier les données, la répartition, les modèles et les paramètres'),
]
PORTEFEUILLES = 'tous_portefeuilles'

# (méthode, motif du chemin, droit exigé) — la première règle qui correspond s'applique
_R = re.compile
REGLES = [
    ('*', _R(r'^/utilisateurs'), 'superadmin'),
    # moratoires (avant les dossiers)
    ('POST', _R(r'^/dossiers/[^/]+/(plan-excel|plan/[^/]+/(action|echeances))$'), 'moratoires:modifier'),
    ('POST', _R(r'^/dossiers/(excel|parametres|recap)(/|$)'), 'moratoires:modifier'),
    # dossiers et fiches clients
    ('POST', _R(r'^/dossiers/[^/]+/simuler$|^/dossiers/export$'), 'dossiers:voir'),
    ('POST', _R(r'^/dossiers(/|$)|^/echanges/'), 'dossiers:modifier'),
    ('GET', _R(r'^/dossiers(/|$)|^/client/|^/chercher$'), 'dossiers:voir'),
    # relances
    ('POST', _R(r'^/(generer|preparer_tout|ajouter_suivi)(/|$)'), 'relances:modifier'),
    ('GET', _R(r'^/$|^/(courrier|lots|resultat|ouvrir|telecharger|export)(/|$)'), 'relances:voir'),
    # encaissements
    ('GET', _R(r'^/encaissements(/|$)'), 'encaissements:voir'),
    # pilotage
    ('POST', _R(r'^/(rapports|presentation|bilan)(/|$)'), 'pilotage:modifier'),
    ('GET', _R(r'^/(tableau|rapports|presentation|bilan|relances/efficacite)(/|$)'), 'pilotage:voir'),
    # fin de mois
    ('POST', _R(r'^/(cloture|envoi-factures)(/|$)'), 'fin_mois:modifier'),
    ('GET', _R(r'^/(cloture|envoi-factures)(/|$)'), 'fin_mois:voir'),
    # juridique
    ('GET', _R(r'^/pv(/|$)'), 'juridique:voir'),
    # configuration
    ('GET', _R(r'^/(donnees|modeles|parametres|echanges/modeles)(/|$)'), 'config:voir'),
    ('POST', _R(r'^/(parametres|modeles|televerser|importer-telechargements|recharger|repartition|echanges/prechauffer)(/|$)'), 'config:modifier'),
]

TOUS_DROITS = [f'{k}:voir' for k, _, v, _m in SECTIONS if v] + [f'{k}:modifier' for k, _, _v, mo in SECTIONS if mo] + [PORTEFEUILLES]
DROITS_ROLE = {
    'admin': [f'{k}:voir' for k, _, v, _m in SECTIONS if v] + ['dossiers:modifier', 'pilotage:modifier', PORTEFEUILLES],
    'direction': ['dossiers:voir', 'encaissements:voir', 'pilotage:voir', 'pilotage:modifier', 'juridique:voir', PORTEFEUILLES],
    'recouvreuse': ['relances:voir', 'relances:modifier', 'dossiers:voir', 'dossiers:modifier', 'encaissements:voir'],
}


def _correspond(chemin, prefixes):
    for p in prefixes:
        if p == '/' and chemin == '/':
            return True
        if p != '/' and (chemin == p or chemin.startswith(p + '/')):
            return True
    return False


def droits(u):
    """Droits effectifs : ceux réglés pour la personne, sinon ceux de son rôle."""
    if not u:
        return set()
    if u['role'] == 'superadmin':
        return set(TOUS_DROITS) | {'superadmin'}
    d = u.get('droits')
    return set(d if isinstance(d, list) else DROITS_ROLE.get(u['role'], []))


def droit_requis(chemin, methode='GET'):
    for m_, motif, dr in REGLES:
        if (m_ == '*' or m_ == methode) and motif.search(chemin):
            return dr
    return 'superadmin'          # page non classée : réservée à la super-admin


def peut(u, chemin, methode='GET'):
    if not u:
        return False
    chemin = (chemin or '/').split('?')[0]
    if _correspond(chemin, TOUJOURS):
        return True
    if u['role'] == 'superadmin':
        return True
    return droit_requis(chemin, methode) in droits(u)


def peut_un(u, chemins):
    return any(peut(u, c) for c in chemins)


def accueil(u):
    ordre = ('/tableau', '/', '/dossiers') if u and u['role'] in ('admin', 'direction') else ('/', '/tableau', '/dossiers')
    for c in ordre + ('/encaissements', '/rapports', '/pv', '/donnees'):
        if peut(u, c):
            return c
    return '/connexion'


# ------------------------------------------------------------------------------------------------ fichier
def lire():
    with _VERROU:
        try:
            with open(FICHIER, encoding='utf-8') as h:
                d = json.load(h)
            if isinstance(d, list) and d:
                return d
        except Exception:
            pass
        d = [dict(x, pin='', droits=None) for x in DEFAUT]
        _ecrire(d)
        return d


def _ecrire(d):
    try:
        os.makedirs(os.path.dirname(FICHIER), exist_ok=True)
        tmp = FICHIER + '.tmp'
        with open(tmp, 'w', encoding='utf-8') as h:
            json.dump(d, h, ensure_ascii=False, indent=1)
        os.replace(tmp, FICHIER)
    except Exception:
        logging.exception('Utilisateurs : enregistrement')


def ecrire(d):
    with _VERROU:
        _ecrire(d)


def trouver(uid):
    return next((x for x in lire() if x['id'] == uid), None)


def nom_affiche(u, formel=True):
    if not u:
        return ''
    if formel and u.get('civilite'):
        return f"{u['civilite']} {u.get('nom') or u['prenom']}"
    return u['prenom']


def initiales(u):
    return ((u.get('prenom') or '?')[:1] + (u.get('nom') or '')[:1]).upper()


def cle_secrete():
    try:
        with open(SECRET, encoding='utf-8') as h:
            k = h.read().strip()
            if len(k) >= 32:
                return k
    except Exception:
        pass
    k = secrets.token_hex(32)
    try:
        os.makedirs(os.path.dirname(SECRET), exist_ok=True)
        with open(SECRET, 'w', encoding='utf-8') as h:
            h.write(k)
    except Exception:
        pass
    return k


# ------------------------------------------------------------------------------------------------ mots personnalisés
MOTS = {
    'fatma': ["La cheffe d'orchestre de KapFay est là : la partition du jour est prête.",
              "Bonjour Fatma ! KapFay a rangé les chiffres, il ne reste plus qu'à briller.",
              "Te revoilà : les tableaux se tiennent droits.",
              "Tu as construit cet outil pièce par pièce : merci pour tout ce travail."],
    'hai': ["Bonjour Madame Dang. L'essentiel du mois vous attend, préparé avec soin.",
            "Ravie de vous retrouver, Madame Dang. Les chiffres de l'équipe sont à jour.",
            "Madame Dang, votre méthode KPI guide chaque tableau de KapFay : merci."],
    'radoine': ["Bonjour Monsieur Kreaime. Voici où en est le recouvrement, en un coup d'œil.",
                "Monsieur Kreaime, l'équipe avance : les dossiers qui demandent votre décision sont en tête.",
                "Bienvenue Monsieur Kreaime. Tout est prêt pour le point de la semaine."],
    'rayan': ["Bonjour Monsieur Darwiche. Les chiffres du mois sont prêts pour vous.",
              "Bienvenue Monsieur Darwiche. L'essentiel est en haut, le détail un clic plus bas.",
              "Monsieur Darwiche, merci de votre confiance : l'équipe recouvrement est au travail."],
    'recouvreuse': ["Bonjour {p} ! Chaque appel compte : aujourd'hui, un client de plus va dire oui.",
                    "{p}, une relance bien faite vaut mieux que trois courriers oubliés. Courage !",
                    "Bonjour {p} ! Ton café est servi, tes priorités aussi (voir KapBot en bas à droite).",
                    "{p}, rappel du jour : un moratoire signé, c'est déjà une victoire.",
                    "Bonjour {p} ! Les clients qui paient ne le font pas tout seuls : merci pour ton travail."],
    'direction': ["Bonjour {c}. Voici l'essentiel du recouvrement."],
    'admin': ["Bonjour {c}. Tous les tableaux sont à votre disposition."],
}


def salut():
    h = dt.datetime.now().hour
    return 'Bonsoir' if h >= 18 else 'Bon après-midi' if h >= 13 else 'Bonjour'


def mot_du_jour(u):
    if not u:
        return ''
    pool = MOTS.get(u['id']) or MOTS.get(u['role']) or MOTS['recouvreuse']
    j = dt.date.today()
    r = random.Random(f"{u['id']}-{j.isoformat()}")      # même mot toute la journée, un autre demain
    txt = r.choice(pool).format(p=u['prenom'], c=nom_affiche(u))
    if j.weekday() == 4:
        txt += ' Et bon vendredi !'
    if j.month == 12 and 20 <= j.day <= 26:
        txt += ' Joyeuses fêtes de fin d\'année.'
    elif (j.month == 12 and j.day >= 27) or (j.month == 1 and j.day <= 6):
        txt += f' Meilleurs vœux pour {j.year + (1 if j.month == 12 else 0)} !'
    return txt.replace('Bonjour', salut()) if salut() != 'Bonjour' else txt


# ------------------------------------------------------------------------------------------------ pages
PAGE_CONNEXION = r"""<!doctype html><html lang="fr"><head><meta charset="utf-8"><title>KapFay — Connexion</title>
<link rel="icon" type="image/png" href="/assets/favicon.png">
<style>
*{box-sizing:border-box}body{margin:0;min-height:100vh;font:14px/1.45 "Segoe UI",Arial,sans-serif;background:linear-gradient(160deg,#0f3f4b,#135565 60%,#1b6f84);color:#1d2733;display:flex;align-items:center;justify-content:center}
.boite{background:#fff;border-radius:18px;box-shadow:0 20px 60px rgba(0,0,0,.25);padding:34px 38px;width:min(760px,94vw);animation:e .3s ease-out}
@keyframes e{from{opacity:0;transform:translateY(8px)}to{opacity:1;transform:none}}
.tete{display:flex;align-items:center;gap:14px;margin-bottom:22px}.tete img{width:52px;height:52px;border-radius:12px}
h1{margin:0;font-size:22px}.sous{color:#6b7685;margin:2px 0 0}
.grille{display:grid;grid-template-columns:repeat(auto-fill,minmax(160px,1fr));gap:12px}
.u{display:flex;flex-direction:column;align-items:center;gap:8px;border:1px solid #dde3ea;border-radius:14px;padding:16px 10px;background:#fff;cursor:pointer;font:inherit;color:inherit;transition:transform .15s,box-shadow .15s,border-color .15s}
.u:hover{transform:translateY(-2px);box-shadow:0 8px 20px rgba(16,46,56,.12);border-color:#5fc4b8}
.av{width:48px;height:48px;border-radius:50%;display:flex;align-items:center;justify-content:center;color:#fff;font-weight:700;font-size:17px}
.u b{font-size:14px}.u span{font-size:11.5px;color:#6b7685}.u span.av,.av{color:#fff;font-size:17px}
form.pin{display:flex;flex-direction:column;gap:12px;max-width:340px;margin:0 auto;text-align:center}
input{font:inherit;font-size:22px;letter-spacing:8px;text-align:center;padding:10px;border:1px solid #c7d0da;border-radius:10px}
input:focus{outline:none;border-color:#5fc4b8;box-shadow:0 0 0 3px rgba(95,196,184,.2)}
button.ok{font:inherit;font-weight:600;border:0;border-radius:10px;padding:11px;background:#1b6f84;color:#fff;cursor:pointer}
.err{background:#fdecea;border:1px solid #f5c2bd;border-radius:8px;padding:8px 12px;color:#8a1c14}
a{color:#1b6f84}
</style></head><body><div class="boite">
<div class="tete"><img src="/assets/kapfay.png" alt=""><div><h1>{{ titre }}</h1><p class="sous">{{ sous }}</p></div></div>
{% if err %}<p class="err">{{ err }}</p>{% endif %}
{% if not choisi %}
<div class="grille">{% for x in users %}
<form method="post" action="/connexion" style="display:contents"><input type="hidden" name="uid" value="{{ x.id }}">
<button class="u" type="submit"><span class="av" style="background:{{ x.couleur }}">{{ x.ini }}</span><b>{{ x.affiche }}</b><span>{{ x.role_lib }}</span></button></form>
{% endfor %}</div>
{% else %}
<form class="pin" method="post" action="/connexion">
<input type="hidden" name="uid" value="{{ choisi.id }}">
<div class="av" style="background:{{ choisi.couleur }};margin:0 auto">{{ choisi.ini }}</div>
<b style="font-size:16px">{{ choisi.affiche }}</b>
{% if nouveau %}<span class="sous">Première connexion : choisis ton code (4 à 8 chiffres ou lettres).</span>
<input type="password" name="pin" autofocus required minlength="4" maxlength="8" autocomplete="new-password" aria-label="Nouveau code">
<input type="password" name="pin2" required minlength="4" maxlength="8" autocomplete="new-password" aria-label="Confirmer le code" placeholder="confirmer">
{% else %}<input type="password" name="pin" autofocus required maxlength="8" autocomplete="current-password" aria-label="Code">{% endif %}
<button class="ok" type="submit">Entrer dans KapFay</button>
<a href="/connexion">← Changer d'utilisateur</a>
</form>
{% endif %}
</div></body></html>"""

PAGE_UTILISATEURS = r"""{% extends 'base' %}{% block contenu %}
<h2>Utilisateurs</h2>
<p class="sous">Qui entre dans KapFay et ce que chacun peut voir ou modifier. Les codes sont chiffrés : personne ne peut les lire, même toi.</p>
{% if msg %}<div class="msg">{{ msg }}</div>{% endif %}
<div class="u-grille">
{% for x in users %}<a class="u-carte" href="/utilisateurs/{{ x.id }}">
 <span class="u-av" style="background:{{ x.couleur }}">{{ x.ini }}</span>
 <span class="u-txt"><b>{{ x.affiche }}</b><small>{{ x.role_vrai }}{% if x.portefeuille %} · {{ x.portefeuille }}{% endif %}</small>
 <small class="u-etat">{{ 'Droits personnalisés' if x.droits is iterable and x.droits is not string and x.id != moi.id else 'Droits du rôle' }} · {{ 'code défini' if x.pin else 'code à choisir' }}</small></span>
 <span class="u-fl">›</span></a>{% endfor %}
<a class="u-carte u-ajout" href="/utilisateurs/nouveau"><span class="u-av">+</span><span class="u-txt"><b>Ajouter un utilisateur</b><small>Nom, rôle, portefeuille et droits</small></span></a>
</div>
<style>
.u-grille{display:grid;grid-template-columns:repeat(auto-fill,minmax(280px,1fr));gap:12px;margin-top:8px}
.u-carte{display:flex;align-items:center;gap:12px;padding:14px 16px;border:1px solid var(--bord);border-radius:12px;background:#fff;color:inherit;text-decoration:none;transition:transform .15s,box-shadow .15s,border-color .15s}
.u-carte:hover{transform:translateY(-2px);box-shadow:0 8px 22px rgba(16,46,56,.1);border-color:#5fc4b8}
.u-av{width:42px;height:42px;border-radius:50%;flex:none;display:flex;align-items:center;justify-content:center;color:#fff;font-weight:700;background:#9aa8b5;font-size:16px}
.u-txt{flex:1;min-width:0;display:flex;flex-direction:column;gap:2px}.u-txt small{color:#6b7685;font-size:12px}.u-etat{font-size:11px!important}
.u-fl{font-size:22px;color:#9aa8b5}.u-ajout{border-style:dashed;background:transparent}
.th-nuit .u-carte{background:#102530;border-color:#1C3A47}
</style>
{% endblock %}"""

PAGE_UTILISATEUR = r"""{% extends 'base' %}{% block contenu %}
<p><a href="/utilisateurs">← Utilisateurs</a></p>
<h2>{{ 'Nouvel utilisateur' if nouveau else x.affiche }}</h2>
{% if msg %}<div class="msg">{{ msg }}</div>{% endif %}{% if err %}<div class="err">{{ err }}</div>{% endif %}
<form method="post" action="/utilisateurs/{{ 'nouveau' if nouveau else x.id }}" class="u-form">
<div class="u-champs">
 <label>Civilité<select name="civilite"><option value="">—</option>{% for c in ['Madame', 'Monsieur'] %}<option {{ 'selected' if x.civilite == c }}>{{ c }}</option>{% endfor %}</select></label>
 <label>Prénom<input type="text" name="prenom" value="{{ x.prenom }}" required></label>
 <label>Nom<input type="text" name="nom" value="{{ x.nom }}"></label>
 <label>Rôle<select name="role" id="u-role" {{ 'disabled' if soi }}>{% for k, v in roles.items() %}{% if k != 'superadmin' or x.role == 'superadmin' %}<option value="{{ k }}" {{ 'selected' if x.role == k }}>{{ v }}</option>{% endif %}{% endfor %}</select></label>
 <label>Portefeuille<select name="portefeuille"><option value="">— aucun —</option>{% for p in pics %}<option {{ 'selected' if x.portefeuille == p }}>{{ p }}</option>{% endfor %}</select></label>
</div>
{% if soi %}<p class="petit">C'est ton compte : tu gardes tous les droits (les autres te voient comme « Recouvreuse »).</p>
{% else %}
<h3>Droits</h3>
<p class="petit">Cochés au départ selon le rôle. Décoche ou coche pour faire une exception à cette personne.</p>
<table class="u-droits"><thead><tr><th>Section</th><th>Voir</th><th>Modifier</th></tr></thead><tbody>
{% for k, lib, voir, modif in sections %}<tr><td><b>{{ lib }}</b></td>
<td>{% if voir %}<label class="u-cb"><input type="checkbox" name="d" value="{{ k }}:voir" {{ 'checked' if k ~ ':voir' in dr }}> <span>{{ voir }}</span></label>{% else %}<span class="petit">—</span>{% endif %}</td>
<td>{% if modif %}<label class="u-cb"><input type="checkbox" name="d" value="{{ k }}:modifier" {{ 'checked' if k ~ ':modifier' in dr }}> <span>{{ modif }}</span></label>{% else %}<span class="petit">—</span>{% endif %}</td></tr>{% endfor %}
<tr><td><b>Portefeuilles</b></td><td colspan="2"><label class="u-cb"><input type="checkbox" name="d" value="tous_portefeuilles" {{ 'checked' if 'tous_portefeuilles' in dr }}> <span>Voir toute l'équipe (sinon : son portefeuille seulement)</span></label></td></tr>
</tbody></table>
<input type="hidden" name="droits_role" id="u-droits-role" value="">
{% endif %}
<div class="u-actions"><button type="submit">Enregistrer</button>
{% if not nouveau and not soi %}<button type="submit" class="sec" onclick="document.getElementById('u-droits-role').value='1'">Revenir aux droits du rôle</button>{% endif %}</div>
</form>
{% if not nouveau and not soi %}
<div class="u-zone">
 <form method="post" action="/utilisateurs/{{ x.id }}/code"><button class="sec" type="submit" {{ 'disabled' if not x.pin }}>Réinitialiser le code</button>
 <span class="petit">{{ 'La personne choisira un nouveau code à sa prochaine connexion.' if x.pin else 'Code pas encore choisi.' }}</span></form>
 <form method="post" action="/utilisateurs/{{ x.id }}/supprimer"><label class="petit"><input type="checkbox" required> je confirme</label> <button class="sec u-suppr" type="submit">Supprimer cet utilisateur</button></form>
</div>{% endif %}
<script>
(function(){var r=document.getElementById('u-role'),D={{ droits_roles|tojson }};if(!r)return;
r.addEventListener('change',function(){var d=D[r.value]||[];document.querySelectorAll('.u-droits input[name=d]').forEach(function(c){c.checked=d.indexOf(c.value)>=0;});});})();
</script>
<style>
.u-champs{display:grid;grid-template-columns:repeat(auto-fill,minmax(190px,1fr));gap:12px;margin:10px 0 6px}
.u-champs label{display:flex;flex-direction:column;gap:4px;font-size:12.5px;color:#6b7685}
.u-droits{max-width:900px}.u-droits td{vertical-align:top}.u-cb{display:flex;gap:7px;align-items:flex-start;cursor:pointer}.u-cb span{font-size:12.5px}
.u-actions{display:flex;gap:10px;margin:16px 0}
.u-zone{display:flex;flex-wrap:wrap;gap:24px;align-items:center;border-top:1px solid var(--bord);padding-top:14px;margin-top:8px}
.u-zone form{display:flex;gap:8px;align-items:center}.u-suppr{color:#b3261e!important}
</style>
{% endblock %}"""


COULEURS = {'superadmin': '#3AA39A', 'admin': '#C99A3F', 'direction': '#135565', 'recouvreuse': '#3AA39A'}


def role_affiche(role):
    """Rôle montré aux autres : la super-admin apparaît comme recouvreuse (ses droits ne changent pas)."""
    return ROLES['recouvreuse'] if role == 'superadmin' else ROLES.get(role, role)


def _carte(x):
    return dict(x, ini=initiales(x), affiche=(f"{x.get('prenom', '')} {x.get('nom', '')}".strip()),
                role_lib=role_affiche(x['role']), couleur=COULEURS.get(x['role'], '#6b7685'))


def courant():
    return getattr(g, 'kf_user', None)


def installer(app, rendre, m=None, ETAT=None):
    app.secret_key = cle_secrete()
    app.permanent_session_lifetime = dt.timedelta(days=30)
    app.jinja_loader.mapping['utilisateurs'] = PAGE_UTILISATEURS
    app.jinja_loader.mapping['utilisateur'] = PAGE_UTILISATEUR
    gl = app.jinja_env.globals
    gl['kf_user'] = courant
    gl['kf_peut'] = lambda url, methode='GET': peut(courant(), url, methode)
    gl['kf_peut_un'] = lambda *urls: peut_un(courant(), urls)
    gl['kf_sons'] = lambda: sons_actifs(courant())
    gl['kf_mot_du_jour'] = lambda: mot_du_jour(courant())
    gl['kf_initiales'] = lambda: initiales(courant() or {})
    gl['kf_role_lib'] = lambda: role_affiche((courant() or {}).get('role'))
    gl['kf_nom_affiche'] = lambda: nom_affiche(courant())
    gl['kf_couleur'] = lambda: COULEURS.get((courant() or {}).get('role'), '#6b7685')

    @app.before_request
    def controle_acces():
        g.kf_user = None
        uid = session.get('kf_uid')
        if uid:
            g.kf_user = trouver(uid)
        chemin = request.path
        if _correspond(chemin, TOUJOURS):
            return None
        u = g.kf_user
        if not u:
            return redirect('/connexion')
        pf = portefeuille_force()
        if pf and ETAT is not None:
            mm = re.match(r'^/(?:dossiers|client)/([^/]+)', chemin)
            if mm and mm.group(1) not in ('nouveau', 'reprendre', 'excel', 'parametres', 'export', 'recap'):
                cl = (getattr(ETAT.get('donnees'), 'clients', {}) or {}).get(mm.group(1))
                if cl is not None and cl.get('responsable') != pf:
                    return (rendre('acces', titre='Accès réservé', page=''), 403)
        if not peut(u, chemin, request.method):
            if request.method == 'GET' and chemin in ('/', '/tableau') and accueil(u) != chemin:
                return redirect(accueil(u))
            return (rendre('acces', titre='Accès réservé', page='') if 'acces' in app.jinja_loader.mapping else
                    ('Accès réservé', 403)), 403

    app.jinja_loader.mapping['acces'] = """{% extends 'base' %}{% block contenu %}<h2>Accès réservé</h2>
<p class="sous">Cette page ne fait pas partie de ton espace dans KapFay. Si tu en as besoin, demande à Fatma.</p>
<a class="btn" href="/">Revenir à l'accueil</a>{% endblock %}"""

    def page_connexion(**kw):
        return app.jinja_env.from_string(PAGE_CONNEXION).render(**kw)

    @app.route('/connexion', methods=['GET', 'POST'])
    def connexion():
        users = [_carte(x) for x in lire()]
        base = dict(titre='Bienvenue dans KapFay', sous='Qui es-tu ?', users=users, choisi=None, nouveau=False, err=None)
        if request.method == 'GET':
            return page_connexion(**base)
        uid = request.form.get('uid', '')
        x = next((y for y in users if y['id'] == uid), None)
        if not x:
            return page_connexion(**base)
        nouveau = not x.get('pin')
        base.update(choisi=x, nouveau=nouveau, sous='Entre ton code' if not nouveau else 'Bienvenue !')
        pin = request.form.get('pin')
        if pin is None:
            return page_connexion(**base)
        if nouveau:
            if len(pin) < 4 or pin != request.form.get('pin2'):
                return page_connexion(**dict(base, err='Les deux codes doivent être identiques (4 caractères minimum).'))
            d = lire()
            for y in d:
                if y['id'] == uid:
                    y['pin'] = generate_password_hash(pin)
            ecrire(d)
        elif not check_password_hash(x['pin'], pin):
            return page_connexion(**dict(base, err='Code incorrect.'))
        session.permanent = True
        session['kf_uid'] = uid
        session['kf_bienvenue'] = True
        return redirect(accueil(x))

    @app.route('/deconnexion', methods=['GET', 'POST'])
    def deconnexion():
        session.pop('kf_uid', None)
        return redirect('/connexion')

    def _pics():
        try:
            from kapfay_local import RECOUVREUSES
            p = list(RECOUVREUSES)
        except Exception:
            p = []
        for y in lire():
            if y.get('portefeuille') and y['portefeuille'] not in p:
                p.append(y['portefeuille'])
        return sorted(p)

    @app.route('/utilisateurs')
    def utilisateurs():
        return rendre('utilisateurs', titre='Utilisateurs', page='utilisateurs', moi=courant(), msg=request.args.get('msg'),
                      users=[dict(_carte(x), role_vrai=ROLES.get(x['role'], x['role'])) for x in lire()])

    def _fiche(x, nouveau=False, **kw):
        return rendre('utilisateur', titre='Utilisateurs', page='utilisateurs', x=dict(_carte(x), **{}) if not nouveau else x,
                      nouveau=nouveau, soi=(not nouveau and x['id'] == courant()['id']), roles=ROLES, sections=SECTIONS,
                      pics=_pics(), dr=sorted(droits(x)), droits_roles=DROITS_ROLE, msg=request.args.get('msg'), **kw)

    @app.route('/utilisateurs/<uid>', methods=['GET', 'POST'])
    def utilisateur(uid):
        import unicodedata
        nouveau = uid == 'nouveau'
        d = lire()
        x = next((y for y in d if y['id'] == uid), None)
        if nouveau:
            x = dict(id='', prenom='', nom='', civilite='', role='recouvreuse', portefeuille='', pin='', droits=None)
        elif not x:
            return redirect('/utilisateurs')
        if request.method == 'GET':
            return _fiche(x, nouveau)
        f = request.form
        prenom = (f.get('prenom') or '').strip()
        if not prenom:
            return _fiche(x, nouveau, err='Le prénom est obligatoire.')
        soi = not nouveau and x['id'] == courant()['id']
        role = x['role'] if soi else (f.get('role') if f.get('role') in ROLES and f.get('role') != 'superadmin' else 'recouvreuse')
        x.update(prenom=prenom, nom=(f.get('nom') or '').strip(), civilite=f.get('civilite') if f.get('civilite') in ('Madame', 'Monsieur') else '',
                 portefeuille=(f.get('portefeuille') or '').strip().upper())
        if not soi:
            choisis = [v for v in f.getlist('d') if v in TOUS_DROITS]
            meme = sorted(choisis) == sorted(DROITS_ROLE.get(role, []))
            x['droits'] = None if (f.get('droits_role') or meme) else choisis     # None = droits du rôle
            x['role'] = role
        if nouveau:
            base = re.sub(r'[^a-z0-9]', '', unicodedata.normalize('NFKD', prenom.lower()).encode('ascii', 'ignore').decode()) or 'utilisateur'
            nid, i = base, 2
            while any(y['id'] == nid for y in d) or nid in ('nouveau',):
                nid, i = f'{base}{i}', i + 1
            x['id'] = nid
            d.append(x)
        ecrire(d)
        msg = f"{prenom} ajouté(e) : la personne choisira son code à sa première connexion." if nouveau else 'Enregistré.'
        return redirect(f"/utilisateurs/{x['id']}?msg={msg}" if not nouveau else f"/utilisateurs?msg={msg}")

    @app.route('/utilisateurs/<uid>/code', methods=['POST'])
    def utilisateur_code(uid):
        d = lire()
        for y in d:
            if y['id'] == uid and y['id'] != courant()['id']:
                y['pin'] = ''
        ecrire(d)
        return redirect(f'/utilisateurs/{uid}?msg=Code réinitialisé : la personne en choisira un nouveau à sa prochaine connexion.')

    @app.route('/utilisateurs/<uid>/supprimer', methods=['POST'])
    def utilisateur_supprimer(uid):
        d = lire()
        x = next((y for y in d if y['id'] == uid), None)
        if x and x['id'] != courant()['id'] and x['role'] != 'superadmin':
            ecrire([y for y in d if y['id'] != uid])
            return redirect(f"/utilisateurs?msg={x['prenom']} n'a plus accès à KapFay.")
        return redirect('/utilisateurs')

    @app.route('/sons', methods=['POST'])
    def sons():
        u = courant()
        if u:
            d = lire()
            for y in d:
                if y['id'] == u['id']:
                    y['sons'] = not sons_actifs(y)
            ecrire(d)
        return ('', 204)


def sons_actifs(u):
    if not u:
        return False
    return bool(u['sons']) if 'sons' in u else u['role'] == 'superadmin'


def portefeuille_force():
    """Portefeuille imposé (si la personne ne voit pas toute l'équipe) ou None."""
    u = courant()
    if u and u['role'] != 'superadmin' and PORTEFEUILLES not in droits(u):
        return u.get('portefeuille') or '(aucun)'
    return None
