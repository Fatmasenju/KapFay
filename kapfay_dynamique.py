# -*- coding: utf-8 -*-
"""KapFay — mouvement et sons.

- menu en accordéon : sections repliées, seule celle de la page ouverte est dépliée ; ouverture et fermeture animées ;
- passage d'une page à l'autre en fondu (le menu reste en place) ;
- notifications qui glissent en haut à droite, attente des longues opérations avec barre animée ;
- confettis sobres pour les bonnes nouvelles (moratoire signé, objectif atteint) ;
- sons courts et doux, fabriqués par l'application (aucun fichier), sur les moments qui comptent ;
  chacun les active ou les coupe avec le bouton du menu (coupés par défaut, sauf pour Fatma).
Tout est désactivé si Windows demande de réduire les animations.
"""

CSS = r"""<style>
@view-transition{navigation:auto}
::view-transition-old(root){animation:kf-vt-sortie .14s ease-in both}
::view-transition-new(root){animation:kf-vt-entree .22s ease-out both}
nav{view-transition-name:kf-nav}
@keyframes kf-vt-sortie{to{opacity:0;transform:translateY(-4px)}}
@keyframes kf-vt-entree{from{opacity:0;transform:translateY(6px)}}
main{animation:kf-entree .28s ease-out}
/* menu en accordéon */
nav details.grp>a{transform-origin:top}
nav details.grp.kf-ouvre>a{animation:kf-deplie .24s cubic-bezier(.2,.8,.2,1) both}
nav details.grp.kf-ouvre>a:nth-of-type(2){animation-delay:.03s}nav details.grp.kf-ouvre>a:nth-of-type(3){animation-delay:.06s}
nav details.grp.kf-ouvre>a:nth-of-type(4){animation-delay:.09s}nav details.grp.kf-ouvre>a:nth-of-type(5){animation-delay:.12s}
nav details.grp.kf-ouvre>a:nth-of-type(n+6){animation-delay:.15s}
nav details.grp.kf-ferme>a{animation:kf-replie .16s ease-in both}
@keyframes kf-deplie{from{opacity:0;transform:translateY(-6px) scaleY(.9)}to{opacity:1;transform:none}}
@keyframes kf-replie{to{opacity:0;transform:translateY(-6px) scaleY(.9)}}
nav summary{transition:color .15s,letter-spacing .2s}nav details[open]>summary{color:#cfe1e6}
nav summary::before{transition:transform .22s cubic-bezier(.2,.8,.2,1)!important}
nav a .ico{transition:transform .2s}nav a:hover .ico{transform:translateX(2px) scale(1.08)}
/* cartes et boutons */
.carte:hover,.tb-k:hover{transform:translateY(-2px);box-shadow:0 10px 26px rgba(16,46,56,.12)}
.tb-k{transition:transform .18s,box-shadow .18s}
button,.btn{transition:filter .15s,transform .12s,box-shadow .15s}
button:not(:disabled):hover,.btn:hover{box-shadow:0 4px 12px rgba(16,46,56,.16)}
tbody tr{transition:background .12s}
.msg{position:relative;overflow:hidden}
.msg::after{content:'';position:absolute;inset:0;background:linear-gradient(90deg,transparent,rgba(255,255,255,.55),transparent);transform:translateX(-100%);animation:kf-reflet 1.1s .25s ease-out}
@keyframes kf-reflet{to{transform:translateX(100%)}}
/* son */
nav .kf-moi .kf-son{background:transparent;border:0;padding:4px 6px;margin:0;color:#cfdde2;cursor:pointer;font-size:14px;border-radius:6px;box-shadow:none;opacity:.75}
nav .kf-moi .kf-son::before{content:'🔇'}nav .kf-moi .kf-son.on::before{content:'🔈'}nav .kf-moi .kf-son.on{opacity:1}
nav .kf-moi .kf-son:hover{background:rgba(255,255,255,.08);filter:none}
/* notifications */
#kf-toasts{position:fixed;top:16px;right:20px;z-index:120;display:flex;flex-direction:column;gap:8px;pointer-events:none}
.kf-toast{pointer-events:auto;display:flex;align-items:center;gap:10px;min-width:240px;max-width:420px;background:#102e38;color:#fff;padding:11px 16px;border-radius:10px;
 box-shadow:0 12px 30px rgba(16,46,56,.28);font-size:13.5px;animation:kf-toast-in .32s cubic-bezier(.2,.9,.3,1.2) both}
.kf-toast.ok{background:#1f6f4a}.kf-toast.err{background:#a7322a}
.kf-toast.sort{animation:kf-toast-out .25s ease-in both}
@keyframes kf-toast-in{from{opacity:0;transform:translateX(30px) scale(.96)}}
@keyframes kf-toast-out{to{opacity:0;transform:translateX(30px)}}
/* attente des longues opérations */
#kf-attente{position:fixed;inset:0;z-index:110;background:rgba(16,46,56,.5);backdrop-filter:blur(2px);display:flex;align-items:center;justify-content:center;animation:kf-entree .2s ease-out}
#kf-attente .boite{background:#fff;color:#1d2733;border-radius:16px;padding:26px 32px;width:min(440px,90vw);text-align:center;box-shadow:0 20px 50px rgba(0,0,0,.25)}
#kf-attente b{font-size:16px}#kf-attente p{color:#6b7685;font-size:13px;margin:8px 0 16px;min-height:2.6em;transition:opacity .3s}
#kf-attente .barre{height:6px;border-radius:3px;background:#e7edf4;overflow:hidden;position:relative}
#kf-attente .barre i{position:absolute;top:0;bottom:0;width:40%;border-radius:3px;background:linear-gradient(90deg,#1b6f84,#5fc4b8);animation:kf-va 1.2s ease-in-out infinite}
@keyframes kf-va{from{left:-40%}to{left:100%}}
#kf-attente .chrono{font-size:12px;color:#9aa8b5;margin-top:10px;font-variant-numeric:tabular-nums}
.th-nuit #kf-attente .boite{background:#102530;color:#E6EEF2}.th-nuit #kf-attente .barre{background:#1C3A47}
#kf-fete{position:fixed;inset:0;pointer-events:none;z-index:130}
@media (prefers-reduced-motion:reduce){*,*::before,*::after,::view-transition-group(*),::view-transition-old(*),::view-transition-new(*){animation:none!important;transition:none!important}}
</style>"""

JS = r"""<div id="kf-toasts" aria-live="polite"></div>
<script>
(function(){
var RED=window.matchMedia&&matchMedia('(prefers-reduced-motion: reduce)').matches;
/* ---------- sons (Web Audio, rien à télécharger) ---------- */
var AC=null,bt=document.getElementById('kf-son');
function actifs(){return bt&&bt.classList.contains('on');}
function note(f,t0,d,type,vol){var o=AC.createOscillator(),g=AC.createGain();o.type=type||'sine';o.frequency.value=f;
 g.gain.setValueAtTime(0.0001,t0);g.gain.exponentialRampToValueAtTime(vol||0.07,t0+0.015);g.gain.exponentialRampToValueAtTime(0.0001,t0+d);
 o.connect(g);g.connect(AC.destination);o.start(t0);o.stop(t0+d+0.02);}
window.kfSon=function(type,force){if(!actifs()&&!force)return;try{AC=AC||new (window.AudioContext||window.webkitAudioContext)();var t=AC.currentTime+0.01;
 if(type==='ok'){note(784,t,.18);note(1175,t+.09,.28);}
 else if(type==='err'){note(330,t,.2,'triangle',.06);note(247,t+.12,.3,'triangle',.06);}
 else if(type==='bot'){note(988,t,.09,'sine',.045);note(1319,t+.05,.12,'sine',.04);}
 else if(type==='fete'){[523,659,784,1047].forEach(function(f,i){note(f,t+i*.08,.3,'sine',.06);});}
 else if(type==='ouvre'){note(1568,t,.05,'sine',.02);}
}catch(e){}};
if(bt)bt.addEventListener('click',function(){bt.classList.toggle('on');bt.setAttribute('aria-pressed',actifs()?'true':'false');
 fetch('/sons',{method:'POST'});if(actifs())kfSon('ok');toast(actifs()?'Sons activés':'Sons coupés');});
/* ---------- notifications ---------- */
var zone=document.getElementById('kf-toasts');
window.toast=function(t,genre){if(!zone)return;var d=document.createElement('div');d.className='kf-toast '+(genre||'');
 d.textContent=(genre==='ok'?'✓  ':genre==='err'?'⚠  ':'')+t;zone.appendChild(d);
 setTimeout(function(){d.classList.add('sort');setTimeout(function(){d.remove();},260);},genre==='err'?6000:3400);};
/* ---------- confettis ---------- */
window.kfFete=function(){kfSon('fete');if(RED)return;var c=document.createElement('canvas');c.id='kf-fete';document.body.appendChild(c);
 var x=c.getContext('2d'),W=c.width=innerWidth,H=c.height=innerHeight,coul=['#1b6f84','#5fc4b8','#c99a3f','#e9c46a','#b4532a','#3aa39a'],P=[];
 for(var i=0;i<110;i++)P.push({x:W*(.25+.5*Math.random()),y:H*.35,vx:(Math.random()-.5)*9,vy:-Math.random()*9-3,r:Math.random()*6+3,a:Math.random()*6,va:(Math.random()-.5)*.3,c:coul[i%coul.length]});
 var t0=performance.now();(function pas(n){var k=(n-t0)/1800;x.clearRect(0,0,W,H);P.forEach(function(p){p.vy+=.25;p.vx*=.99;p.x+=p.vx;p.y+=p.vy;p.a+=p.va;
  x.save();x.globalAlpha=Math.max(0,1-k);x.translate(p.x,p.y);x.rotate(p.a);x.fillStyle=p.c;x.fillRect(-p.r/2,-p.r/4,p.r,p.r/2);x.restore();});
  if(k<1)requestAnimationFrame(pas);else c.remove();})(t0);};
/* ---------- menu en accordéon ---------- */
var grps=[].slice.call(document.querySelectorAll('nav details.grp'));
grps.forEach(function(d){d.querySelector('summary').addEventListener('click',function(e){e.preventDefault();
 if(d.open){fermer(d);}else{grps.forEach(function(o){if(o!==d&&o.open)fermer(o);});d.classList.remove('kf-ferme');d.open=true;d.classList.add('kf-ouvre');kfSon('ouvre');
  setTimeout(function(){d.classList.remove('kf-ouvre');},420);}});});
function fermer(d){if(RED){d.open=false;return;}d.classList.remove('kf-ouvre');d.classList.add('kf-ferme');setTimeout(function(){d.open=false;d.classList.remove('kf-ferme');},150);}
/* ---------- attente des longues opérations ---------- */
var LONG=[[/rapports\/generer/,'Mise à jour des rapports',['KapFay relit les extracts Guindy…','Calcul des KPI de chaque recouvreuse…','Préparation des fichiers Excel…','Presque fini…']],
 [/presentation\/generer/,'Préparation de la présentation',['Calcul des chiffres du mois…','Mise en page des diapositives…','Presque fini…']],
 [/generer$|preparer_tout|ajouter_suivi/,'Préparation des courriers',['Remplissage des modèles Word…','Mise à jour du suivi des relances…','Garde la fenêtre ouverte, cela peut prendre une minute pour beaucoup de courriers.']],
 [/cloture\/(preparer|valider)/,'Clôture du mois',['Archivage des rapports…','Préparation du nouveau mois…']]];
document.addEventListener('submit',function(e){var f=e.target;if(e.defaultPrevented||(f.method||'').toLowerCase()!=='post')return;var a=f.getAttribute('action')||'';
 var L=LONG.filter(function(l){return l[0].test(a);})[0];if(!L)return;
 setTimeout(function(){var o=document.createElement('div');o.id='kf-attente';
  o.innerHTML='<div class="boite"><b>'+L[1]+'…</b><p>'+L[2][0]+'</p><div class="barre"><i></i></div><div class="chrono">0 s</div></div>';document.body.appendChild(o);
  var p=o.querySelector('p'),ch=o.querySelector('.chrono'),i=0,s=0;
  setInterval(function(){s++;ch.textContent=s+' s';if(s%4===0&&L[2].length>1){i=Math.min(i+1,L[2].length-1);p.style.opacity=0;setTimeout(function(){p.textContent=L[2][i];p.style.opacity=1;},300);}},1000);},0);},false);
/* ---------- réactions à l'arrivée sur une page ---------- */
window.addEventListener('pageshow',function(ev){var a=document.getElementById('kf-attente');if(a&&ev.persisted)a.remove();});
var m=document.querySelector('main .msg'),er=document.querySelector('main > .err, main .err:not(.permanent)');
if(m){kfSon('ok');if(/signé|signée|objectif atteint|tous les courriers/i.test(m.textContent))setTimeout(kfFete,300);}
else if(er&&!/Aller à la page Données/.test(er.textContent))kfSon('err');
// objectif du mois atteint (tableau de bord) : une fête par jour
document.querySelectorAll('.tb-k').forEach(function(k){var s=k.querySelector('span');if(!s||!/^Objectif du mois atteint/.test(s.textContent))return;
 var v=parseFloat((k.querySelector('b').textContent||'').replace(',','.'));if(v>=100){var cle='kf-fete-'+new Date().toISOString().slice(0,10);
 try{if(!localStorage.getItem(cle)){localStorage.setItem(cle,'1');setTimeout(kfFete,700);}}catch(e){}}});
// KapBot : petit son à chaque réponse
var fil=document.getElementById('kb-fil');if(fil)new MutationObserver(function(ms){ms.forEach(function(x){x.addedNodes.forEach(function(n){
 if(n.classList&&n.classList.contains('kb-m')&&!n.classList.contains('moi')){kfSon('bot');if(/Bravo/.test(n.textContent))kfFete();}});});}).observe(fil,{childList:true});
})();
</script>"""


def installer(app):
    app.jinja_env.globals['kf_dynamique'] = lambda: CSS + JS
