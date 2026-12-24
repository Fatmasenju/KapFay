# -*- coding: utf-8 -*-
"""KapFay — thèmes d'affichage (Clarté, Nuit & or, Éditorial) et décorations des fêtes.

Le choix se fait en un clic en bas du menu ; il est gardé dans recouvrement/apparence.json.
Décorations automatiques selon la date (désactivables d'un clic) :
  - Noël, du 1er au 26 décembre : bonnet sur le logo, guirlande de boules, quelques étoiles et flocons ;
  - Nouvel an, du 27 décembre au 6 janvier : feux d'artifice quelques secondes à l'ouverture, « Bonne année » ;
  - Fête de l'indépendance, du 1er au 4 avril : ruban vert-or-rouge et étoile.
Tout est purement visuel (rien ne gêne les clics) et s'arrête si Windows demande de réduire les animations.
"""
import datetime as dt
import json
import logging
import os

from flask import redirect, request

from kapfay_chemins import ICI, CODE  # ICI = dossier de travail (données), CODE = fichiers de l'application
FICHIER = os.path.join(ICI, 'recouvrement', 'apparence.json')
THEMES = {'clair': 'Clarté', 'nuit': 'Nuit & or', 'editorial': 'Éditorial'}
_FEU = {'montre': False}


def lire():
    try:
        with open(FICHIER, encoding='utf-8') as h:
            d = json.load(h)
    except Exception:
        d = {}
    if d.get('theme') not in THEMES:
        d['theme'] = 'clair'
    if d.get('deco') not in ('auto', 'off'):
        d['deco'] = 'auto'
    return d


def ecrire(d):
    try:
        with open(FICHIER, 'w', encoding='utf-8') as h:
            json.dump(d, h, ensure_ascii=False)
    except Exception:
        logging.exception('Apparence : enregistrement')


def fete(jour=None):
    j = jour or dt.date.today()
    if (j.month == 12 and j.day >= 27) or (j.month == 1 and j.day <= 6):
        return 'nouvel_an'
    if j.month == 12:
        return 'noel'
    if j.month == 4 and j.day <= 4:
        return 'independance'
    return None


CSS = r"""<style>
/* ---------- thème Nuit & or ---------- */
body.th-nuit{--fond:#0B1A22;--bord:#1C3A47;--gris:#93AAB5;--bleu:#E2BE73;--bleu2:#C99A3F;--ombre:none;color:#E6EEF2}
.th-nuit nav{background:#081419;border-right:1px solid #16303B}
.th-nuit nav a.on{background:linear-gradient(90deg,rgba(212,169,85,.2),rgba(212,169,85,0));box-shadow:inset 3px 0 0 #D4A955;color:#F3E3BE}
.th-nuit .carte,.th-nuit .barre,.th-nuit table,.th-nuit .grille,.th-nuit .pied,.th-nuit .tb-k,.th-nuit .tb-bloc,.th-nuit details:not(.grp){background:#102530;color:#E6EEF2;border-color:#1C3A47}
.th-nuit th{background:#0E222C;color:#A9BCC5}.th-nuit td{border-top-color:#17323E}.th-nuit tr:hover td{background:#132C38}
.th-nuit select,.th-nuit input[type=text],.th-nuit input[type=number],.th-nuit input[type=date],.th-nuit input[type=email],.th-nuit textarea{background:#0C1E27;color:#E6EEF2;border-color:#24485A}
.th-nuit button,.th-nuit .btn{color:#1A1405;font-weight:600}.th-nuit button.sec,.th-nuit .btn.sec{background:#173341;color:#E6EEF2;font-weight:400}
.th-nuit button.carte{color:#E6EEF2}
.th-nuit a{color:#E2BE73}.th-nuit nav a{color:#A9BCC5}.th-nuit nav a:hover{color:#fff}
.th-nuit h2,.th-nuit h3,.th-nuit .tb-k b,.th-nuit .carte b{color:#F2F6F8}
.th-nuit .msg{background:#0F2E25;border-color:#1E5A45;color:#CDEFE0}.th-nuit .err{background:#3A1517;border-color:#6B2A2D;color:#F6D3D4}
.th-nuit .tb-hist i{background:#D4A955}.th-nuit .tb-hist div.cours i{background:repeating-linear-gradient(45deg,#8a6f38,#8a6f38 4px,#a6874a 4px,#a6874a 8px)}.th-nuit .tb-hist b{color:#C9D6DD}
.th-nuit .tb-jauge{background:#1C3A47}.th-nuit .tb-jauge i{background:linear-gradient(90deg,#C99A3F,#E8C982)}
.th-nuit .tb-faire a:hover{background:#0C1E27;border-color:#1C3A47}
.th-nuit [style*="background:#fff"],.th-nuit [style*="background: #fff"],.th-nuit [style*="background:#ffffff"],.th-nuit [style*="background:white"],.th-nuit [style*="background:#fafcff"],.th-nuit [style*="background:#f4f6f9"],.th-nuit [style*="background:#f7f9fb"]{background:#102530!important;color:#E6EEF2}
.th-nuit [style*="color:#14303a"],.th-nuit [style*="color:#1d2733"],.th-nuit [style*="color:#333"]{color:#E6EEF2!important}
.th-nuit .b0{background:#2B4A57;color:#E6EEF2}
.th-nuit .ds-carte,.th-nuit .ds-bloc,.th-nuit .boite,.th-nuit .bandeau-ds,.th-nuit .cl-bloc,.th-nuit .ef-carte,.th-nuit .ef-bloc,.th-nuit .pc-b{background:#102530;color:#E6EEF2;border-color:#1C3A47}
.th-nuit .partielle,.th-nuit .warn,.th-nuit .attention,.th-nuit .cl-attention{background:#3A2E12;color:#F3D99A}
.th-nuit [style*="color:#44505e"],.th-nuit [style*="color:#8a94a0"],.th-nuit [style*="color:#6b7685"]{color:#A9BCC5!important}
.th-nuit input:not([type=checkbox]):not([type=radio]):not([type=submit]),.th-nuit select{background:#0C1E27;color:#E6EEF2;border-color:#24485A}
.th-editorial .ds-carte,.th-editorial .ds-bloc,.th-editorial .cl-bloc,.th-editorial .ef-carte,.th-editorial .ef-bloc,.th-editorial .pc-b,.th-editorial .bandeau-ds{background:#FFFDF8;border-color:#E6DCCB}
/* ---------- thème Éditorial ---------- */
body.th-editorial{--fond:#F6F1E8;--bord:#E6DCCB;--gris:#6B6355;--bleu:#1F3B2D;--bleu2:#B4532A;color:#1E2A24}
.th-editorial nav{background:#1F3B2D}
.th-editorial nav a.on{box-shadow:inset 3px 0 0 #E7A47E;background:rgba(255,255,255,.1)}
.th-editorial h2,.th-editorial h3,.th-editorial .tb-k b,.th-editorial .carte b,.th-editorial nav .marque b{font-family:Fraunces,Georgia,"Times New Roman",serif;font-weight:500;letter-spacing:-.2px}
.th-editorial h2{font-size:26px}
.th-editorial .carte,.th-editorial table,.th-editorial .barre,.th-editorial .tb-k,.th-editorial .tb-bloc,.th-editorial .grille,.th-editorial .pied{background:#FFFDF8;border-color:#E6DCCB}
.th-editorial th{background:#F1E9DA;color:#5A5346}.th-editorial td{border-top-color:#EFE7D8}.th-editorial tr:hover td{background:#FBF6EC}
.th-editorial button,.th-editorial .btn{border-radius:20px}.th-editorial button.sec,.th-editorial .btn.sec{background:#EFE6D6;color:#1F3B2D}
.th-editorial a{color:#9C4422}.th-editorial nav a{color:#D9E4DC}
.th-editorial .tb-k::before{background:#B4532A}.th-editorial .tb-hist i{background:#B4532A}.th-editorial .tb-jauge i{background:#B4532A}
.th-editorial [style*="background:#fff"]{background:#FFFDF8!important}
/* ---------- choix du thème, en bas du menu ---------- */
nav .apparence{display:flex;align-items:center;gap:8px;padding:10px 16px 12px;border-top:1px solid rgba(255,255,255,.1)}
nav .apparence span{font-size:11px;color:#86a5ae;margin-right:auto}
nav .apparence button{width:20px;height:20px;border-radius:50%;padding:0;border:2px solid rgba(255,255,255,.25);cursor:pointer}
nav .apparence button.on{border-color:#fff;box-shadow:0 0 0 2px rgba(255,255,255,.25)}
nav .apparence button.deco{width:auto;height:22px;border-radius:11px;padding:0 8px;font-size:12px;background:rgba(255,255,255,.1);color:#fff;border:0}
/* ---------- fêtes ---------- */
.kf-fete{position:fixed;pointer-events:none;z-index:40}
nav .marque{position:relative}
.kf-bonnet{position:absolute;left:8px;top:2px;width:34px;transform:rotate(-18deg);filter:drop-shadow(0 1px 1px rgba(0,0,0,.3))}
.kf-guirlande{top:0;left:224px;right:0;height:40px}
body.kf-noel main{padding-top:44px}
.kf-flocon{top:-20px;color:#cfe8ef;opacity:.75;font-size:12px;animation:kf-tombe linear infinite}
body.th-clair .kf-flocon,body.th-editorial .kf-flocon{color:#9cc3cf}
@keyframes kf-tombe{to{transform:translateY(105vh) rotate(200deg)}}
.kf-sapins{left:0;bottom:46px;width:224px;height:46px;opacity:.9}
.kf-annee{left:0;bottom:50px;width:224px;text-align:center;font:600 13px/1.2 Georgia,serif;color:#F3E3BE;letter-spacing:.5px}
.kf-ruban{left:0;top:0;width:224px;height:5px;background:linear-gradient(90deg,#00853F 33%,#FDEF42 33% 66%,#E31B23 66%)}
#kf-feux{position:fixed;inset:0;pointer-events:none;z-index:60}
@media (prefers-reduced-motion:reduce){.kf-flocon,#kf-feux{display:none}}
</style>"""

BONNET = ('<svg class="kf-bonnet" viewBox="0 0 64 48" aria-hidden="true"><path d="M6 38 C14 14 34 4 50 10 C56 12 58 20 54 26 C48 18 36 20 26 36 Z" fill="#D7263D"/>'
          '<rect x="2" y="34" width="34" height="10" rx="5" fill="#F4F4F4"/><circle cx="55" cy="27" r="6" fill="#F4F4F4"/></svg>')


def guirlande():
    cols = ['#D7263D', '#E8B730', '#2E8B57', '#3B82C4', '#D7263D', '#E8B730']
    parts = ['<svg class="kf-fete kf-guirlande" viewBox="0 0 1200 46" preserveAspectRatio="none" aria-hidden="true">',
             '<path d="M0 4 Q 50 26 100 4 T 200 4 T 300 4 T 400 4 T 500 4 T 600 4 T 700 4 T 800 4 T 900 4 T 1000 4 T 1100 4 T 1200 4" fill="none" stroke="#2E6B4F" stroke-width="2"/>']
    for i in range(12):
        x = 50 + i * 100
        c = cols[i % len(cols)]
        parts.append(f'<line x1="{x}" y1="15" x2="{x}" y2="24" stroke="#9AA" stroke-width="1"/><circle cx="{x}" cy="30" r="6.5" fill="{c}"/>'
                     f'<circle cx="{x - 2}" cy="28" r="1.8" fill="#fff" opacity=".6"/>')
        if i % 3 == 1:
            parts.append(f'<text x="{x + 50}" y="20" font-size="12" text-anchor="middle" fill="#E8B730">★</text>')
    parts.append('</svg>')
    return ''.join(parts)


def sapins():
    s = ['<svg class="kf-fete kf-sapins" viewBox="0 0 224 46" aria-hidden="true">']
    for x, h in ((30, 40), (62, 30), (170, 36), (198, 26)):
        s.append(f'<path d="M{x} {46 - h} L{x - h * .42} 44 L{x + h * .42} 44 Z" fill="#2E7D4F"/><rect x="{x - 2}" y="44" width="4" height="2" fill="#6B4A2B"/>'
                 f'<text x="{x}" y="{46 - h + 4}" font-size="8" text-anchor="middle" fill="#F3D35A">★</text>')
    s.append('</svg>')
    return ''.join(s)


FEUX_JS = r"""<canvas id="kf-feux"></canvas><script>
(function(){if(matchMedia('(prefers-reduced-motion: reduce)').matches)return;var c=document.getElementById('kf-feux');if(!c)return;
var x=c.getContext('2d'),W,H,P=[],t0=performance.now(),cols=['#F3C969','#FF6B6B','#5FC4B8','#7AA2F7','#FFFFFF','#E879F9'];
function taille(){W=c.width=innerWidth;H=c.height=innerHeight;}taille();addEventListener('resize',taille);
function boum(){var cx=W*(.25+Math.random()*.6),cy=H*(.15+Math.random()*.35),col=cols[Math.random()*cols.length|0];
 for(var i=0;i<110;i++){var a=Math.random()*6.283,v=1+Math.random()*4.5;P.push({x:cx,y:cy,vx:Math.cos(a)*v,vy:Math.sin(a)*v,l:1,c:col});}}
var n=0,iv=setInterval(function(){boum();if(++n>=7)clearInterval(iv);},550);
(function pas(t){x.clearRect(0,0,W,H);P=P.filter(function(p){return p.l>0;});
 x.lineCap='round';P.forEach(function(p){p.x+=p.vx;p.y+=p.vy;p.vy+=.04;p.vx*=.985;p.vy*=.99;p.l-=.011;x.globalAlpha=Math.max(p.l,0);x.strokeStyle=p.c;x.lineWidth=2.4;
 x.beginPath();x.moveTo(p.x-p.vx*4,p.y-p.vy*4);x.lineTo(p.x,p.y);x.stroke();if(Math.random()<.08){x.fillStyle='#fff';x.fillRect(p.x,p.y,1.5,1.5);}});
 if(t-t0<7000||P.length)requestAnimationFrame(pas);else c.remove();})(t0);})();
</script>"""


def decorations():
    a = lire()
    if a['deco'] == 'off':
        return ''
    f = fete()
    if f == 'noel':
        flocons = ''.join(f'<span class="kf-fete kf-flocon" style="left:{(i * 37 + 11) % 97}%;animation-duration:{9 + (i * 7) % 9}s;animation-delay:-{(i * 13) % 11}s;font-size:{9 + (i * 5) % 8}px">{"✦" if i % 3 == 0 else "❄"}</span>'
                          for i in range(16))
        return guirlande() + sapins() + flocons + '<script>(function(){document.body.classList.add("kf-noel");var m=document.querySelector("nav .marque");if(m)m.insertAdjacentHTML("afterbegin",' + json.dumps(BONNET) + ');})();</script>'
    if f == 'nouvel_an':
        annee = dt.date.today().year + (1 if dt.date.today().month == 12 else 0)
        h = f'<div class="kf-fete kf-annee">✨ Bonne année {annee} ✨</div>'
        if not _FEU['montre']:          # une fois par ouverture de KapFay
            _FEU['montre'] = True
            h += FEUX_JS
        return h
    if f == 'independance':
        return '<div class="kf-fete kf-ruban"></div><div class="kf-fete kf-annee" style="color:#FDEF42">★ Bonne fête de l\'indépendance ★</div>'
    return ''


SELECTEUR = """<form class="apparence" method="post" action="/apparence">
<span>Thème</span>
<button type="submit" name="theme" value="clair" title="Clarté" aria-label="Thème Clarté" class="{on_clair}" style="background:#f4f6f9"></button>
<button type="submit" name="theme" value="nuit" title="Nuit &amp; or" aria-label="Thème Nuit et or" class="{on_nuit}" style="background:linear-gradient(135deg,#0B1A22 50%,#D4A955 50%)"></button>
<button type="submit" name="theme" value="editorial" title="Éditorial" aria-label="Thème Éditorial" class="{on_edito}" style="background:linear-gradient(135deg,#F6F1E8 50%,#B4532A 50%)"></button>
<button type="submit" name="deco" value="{deco_suiv}" class="deco" title="{deco_titre}" aria-label="{deco_titre}">{deco_ico}</button>
</form>"""


def selecteur():
    a = lire()
    t = a['theme']
    actif = a['deco'] == 'auto'
    return SELECTEUR.format(on_clair='on' if t == 'clair' else '', on_nuit='on' if t == 'nuit' else '', on_edito='on' if t == 'editorial' else '',
                            deco_suiv='off' if actif else 'auto', deco_ico='✨' if actif else '·',
                            deco_titre='Décorations des fêtes : activées (cliquer pour enlever)' if actif else 'Décorations des fêtes : désactivées (cliquer pour remettre)')


def installer(app, rendre=None, m=None, ETAT=None):
    g = app.jinja_env.globals
    g['kf_theme'] = lambda: lire()['theme']
    g['kf_theme_css'] = lambda: CSS + ('<link href="https://fonts.googleapis.com/css2?family=Fraunces:opsz,wght@9..144,500&display=swap" rel="stylesheet">'
                                       if lire()['theme'] == 'editorial' else '')
    g['kf_selecteur_theme'] = selecteur
    g['kf_decorations'] = decorations

    @app.route('/apparence', methods=['POST'])
    def apparence():
        a = lire()
        if request.form.get('theme') in THEMES:
            a['theme'] = request.form['theme']
        if request.form.get('deco') in ('auto', 'off'):
            a['deco'] = request.form['deco']
        ecrire(a)
        ref = request.referrer or '/'
        return redirect(ref if ref.startswith(request.host_url) or ref.startswith('/') else '/')
