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
TOUJOURS = ('/assets', '/static', '/ping', '/version', '/premier_plan', '/quitter', '/connexion', '/deconnexion', '/kapbot', '/apparence')

LECTURE_PILOTAGE = ('/tableau', '/rapports', '/rapports/ouvrir', '/rapports/telecharger', '/encaissements', '/presentation',
                    '/bilan', '/bilan/ouvrir', '/dossiers', '/client', '/chercher', '/relances/efficacite')
ACCES = {
    'direction': dict(get=LECTURE_PILOTAGE + ('/pv',),
                      post=('/presentation/generer', '/bilan/generer', '/bilan/presentation', '/rapports/generer')),
    'admin': dict(get=('*',),
                  post=('/presentation/generer', '/bilan/generer', '/bilan/presentation', '/rapports/generer', '/echanges')),
    'recouvreuse': dict(get=('/', '/courrier', '/resultat', '/lots', '/telecharger', '/ouvrir', '/export', '/client',
                             '/chercher', '/dossiers', '/echanges', '/encaissements'),
                        post=('/generer', '/preparer_tout', '/ajouter_suivi', '/dossiers', '/echanges')),
}
INTERDIT_ADMIN_GET = ('/utilisateurs',)
import re as _re
INTERDIT_RECOUVREUSE = _re.compile(r'^/dossiers/(parametres|excel/|recap|export)|^/dossiers/[^/]+/plan/[^/]+/action')


def _correspond(chemin, prefixes):
    for p in prefixes:
        if p == '*':
            return True
        if p == '/' and chemin == '/':
            return True
        if p != '/' and (chemin == p or chemin.startswith(p + '/') or chemin.startswith(p + '?')):
            return True
    return False


def peut(u, chemin, methode='GET'):
    if not u:
        return False
    if u['role'] == 'superadmin':
        return True
    chemin = (chemin or '/').split('?')[0]
    if _correspond(chemin, TOUJOURS):
        return True
    a = ACCES.get(u['role'])
    if not a:
        return False
    if u['role'] == 'admin' and _correspond(chemin, INTERDIT_ADMIN_GET):
        return False
    if u['role'] == 'recouvreuse' and INTERDIT_RECOUVREUSE.search(chemin):
        return False
    return _correspond(chemin, a['post'] if methode == 'POST' else a['get'])


def accueil(u):
    return '/' if u and u['role'] in ('recouvreuse', 'superadmin') else '/tableau'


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
        d = [dict(x, pin='') for x in DEFAUT]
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
<p class="sous">Qui peut entrer dans KapFay et ce que chacun voit. Les codes sont chiffrés : personne ne peut les lire, même toi ; « Réinitialiser » laisse la personne en choisir un nouveau à sa prochaine connexion.</p>
{% if msg %}<div class="msg">{{ msg }}</div>{% endif %}
<table><thead><tr><th>Utilisateur</th><th>Rôle</th><th>Portefeuille</th><th>Code</th><th></th></tr></thead><tbody>
{% for x in users %}<tr>
<td><b>{{ x.affiche }}</b><br><span class="petit">{{ x.id }}</span></td>
<td><form method="post" action="/utilisateurs/role" style="display:flex;gap:6px"><input type="hidden" name="uid" value="{{ x.id }}">
<select name="role" {{ 'disabled' if x.id == moi.id }}>{% for k, v in roles.items() %}<option value="{{ k }}" {{ 'selected' if x.role == k }}>{{ v }}</option>{% endfor %}</select>
<input type="text" name="portefeuille" value="{{ x.portefeuille }}" placeholder="portefeuille" style="width:110px">
<button class="sec" type="submit">Enregistrer</button></form></td>
<td>{{ x.portefeuille or '—' }}</td>
<td>{{ 'défini' if x.pin else 'à choisir à la 1re connexion' }}</td>
<td>{% if x.pin and x.id != moi.id %}<form method="post" action="/utilisateurs/reinitialiser"><input type="hidden" name="uid" value="{{ x.id }}"><button class="sec" type="submit">Réinitialiser le code</button></form>{% endif %}</td>
</tr>{% endfor %}</tbody></table>
<h3 style="margin-top:22px">Ajouter un utilisateur</h3>
<form method="post" action="/utilisateurs/ajouter" class="barre">
<input type="text" name="prenom" placeholder="Prénom" required> <input type="text" name="nom" placeholder="Nom">
<select name="civilite"><option value="">—</option><option>Madame</option><option>Monsieur</option></select>
<select name="role">{% for k, v in roles.items() %}{% if k != 'superadmin' %}<option value="{{ k }}">{{ v }}</option>{% endif %}{% endfor %}</select>
<input type="text" name="portefeuille" placeholder="Portefeuille (recouvreuse)">
<button type="submit">Ajouter</button></form>
<p class="petit"><b>Accès :</b> Direction = tableau de bord, rapports (et leur mise à jour), encaissements, présentation, bilan, dossiers sensibles (lecture), PV.
Administratrice (lecture) = tout voir, sans modifier la configuration, les données, la répartition ni les clôtures.
Recouvreuse = son portefeuille : suggestions, courriers, dossiers sensibles, encaissements, fiches clients.</p>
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
    gl = app.jinja_env.globals
    gl['kf_user'] = courant
    gl['kf_peut'] = lambda url: peut(courant(), url)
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
        if u['role'] == 'recouvreuse' and ETAT is not None:
            mm = _re.match(r'^/(?:dossiers|client)/([^/]+)', chemin)
            if mm and mm.group(1) not in ('nouveau', 'reprendre', 'excel', 'parametres', 'export', 'recap'):
                cl = (getattr(ETAT.get('donnees'), 'clients', {}) or {}).get(mm.group(1))
                if cl is not None and cl.get('responsable') != (u.get('portefeuille') or '(aucun)'):
                    return (rendre('acces', titre='Accès réservé', page=''), 403)
        if not peut(u, chemin, request.method):
            if request.method == 'GET' and chemin in ('/', '/tableau'):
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

    @app.route('/utilisateurs')
    def utilisateurs():
        return rendre('utilisateurs', titre='Utilisateurs', page='utilisateurs', users=[_carte(x) for x in lire()],
                      roles=ROLES, moi=courant(), msg=request.args.get('msg'))

    @app.route('/utilisateurs/role', methods=['POST'])
    def utilisateurs_role():
        d = lire()
        for y in d:
            if y['id'] == request.form.get('uid') and y['id'] != courant()['id']:
                if request.form.get('role') in ROLES:
                    y['role'] = request.form['role']
                y['portefeuille'] = (request.form.get('portefeuille') or '').strip().upper()
        ecrire(d)
        return redirect(url_for('utilisateurs', msg='Enregistré.'))

    @app.route('/utilisateurs/reinitialiser', methods=['POST'])
    def utilisateurs_reinitialiser():
        d = lire()
        for y in d:
            if y['id'] == request.form.get('uid'):
                y['pin'] = ''
        ecrire(d)
        return redirect(url_for('utilisateurs', msg='Code réinitialisé : la personne en choisira un nouveau à sa prochaine connexion.'))

    @app.route('/utilisateurs/ajouter', methods=['POST'])
    def utilisateurs_ajouter():
        import re
        import unicodedata
        d = lire()
        p = (request.form.get('prenom') or '').strip()
        if not p:
            return redirect(url_for('utilisateurs'))
        base = re.sub(r'[^a-z0-9]', '', unicodedata.normalize('NFKD', p.lower()).encode('ascii', 'ignore').decode()) or 'utilisateur'
        uid, i = base, 2
        while any(y['id'] == uid for y in d):
            uid, i = f'{base}{i}', i + 1
        role = request.form.get('role') if request.form.get('role') in ROLES and request.form.get('role') != 'superadmin' else 'recouvreuse'
        d.append(dict(id=uid, prenom=p, nom=(request.form.get('nom') or '').strip(), civilite=request.form.get('civilite', ''),
                      role=role, portefeuille=(request.form.get('portefeuille') or '').strip().upper(), pin=''))
        ecrire(d)
        return redirect(url_for('utilisateurs', msg=f'{p} ajouté(e).'))


def portefeuille_force():
    """Portefeuille imposé (recouvreuse) ou None (accès à toute l'équipe)."""
    u = courant()
    if u and u['role'] == 'recouvreuse':
        return u.get('portefeuille') or '(aucun)'
    return None
