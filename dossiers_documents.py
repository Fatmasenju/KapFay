# -*- coding: utf-8 -*-
"""Documents des dossiers sensibles : mails (HTML pour Outlook), lettre Word du plan, échéancier Excel,
export « Suivi des moratoires » pour les collègues, et passage par Outlook (brouillon ou envoi à soi-même).

Rien n'est envoyé à un client automatiquement : Outlook s'ouvre sur un brouillon, l'utilisatrice relit et envoie.
Seul le récapitulatif du matin peut partir seul, et uniquement vers l'adresse de l'utilisatrice.
"""
import copy
import datetime as dt
import html
import json
import os
import subprocess
import sys
import tempfile
from email.message import EmailMessage
from email.utils import formatdate

import dossiers_calcul as C

from kapfay_chemins import ICI, CODE  # ICI = dossier de travail (données), CODE = fichiers de l'application
ENTITE = 'KAP EXPERTISE'
CONTACT = 'service.recouvrement@kap-expertise.com'
CLAUSE_DEFAUT = ("À défaut de paiement de deux échéances, et huit jours après une mise en demeure restée sans effet, "
                 "le présent plan sera caduc de plein droit et la totalité du solde restant dû deviendra immédiatement exigible.")
LIB_STATUT = {'reglee': 'Réglé', 'partielle': 'Partiel', 'a_venir': 'À venir', 'retard': 'En retard'}


def fcfa(x):
    try:
        return f"{round(float(x)):,}".replace(',', ' ')
    except (TypeError, ValueError):
        return ''


def fr(d):
    d = C.en_date(d)
    return d.strftime('%d/%m/%Y') if d else ''


def e(t):
    return html.escape(str(t or ''))


# ------------------------------------------------------------------ phrases réutilisées (mail et lettre)
def phrase_rythme(p):
    r = p.get('rythme', 'fin_mois')
    if r == 'jour_fixe':
        return f"le {int(p.get('jour') or 1)} de chaque mois"
    if r == 'libre':
        return "aux dates indiquées dans l'échéancier"
    return "à chaque fin de mois"


def phrase_honoraires(p):
    h = C.montant(p.get('hon_montant'))
    per = p.get('hon_period', 'mensuel')
    if h <= 0 or per == 'aucun':
        return ''
    quand = {'mensuel': 'chaque mois', 'trimestriel': 'chaque trimestre', 'annuel': 'chaque année'}[per]
    lib = {'mensuel': 'mensuels', 'trimestriel': 'trimestriels', 'annuel': 'annuels'}[per]
    return (f"La somme à apurer s'incrémente {quand} de {fcfa(h)} FCFA, montant correspondant aux honoraires {lib} ; "
            f"ces honoraires sont déjà compris dans l'échéancier ci-dessous.")


def paragraphes_plan(dossier, plan, avenant=False):
    """Texte commun à la lettre du plan et au mail de confirmation."""
    p = plan['params']
    nom = dossier['nom']
    ech = plan['echeances']
    normales = [x for x in ech if not x.get('libelle')]
    v = normales[0]['montant'] if normales else 0
    debut = normales[0]['date'] if normales else p.get('premiere')
    par = []
    if avenant:
        par.append(f"Faisant suite à nos échanges, nous vous adressons l'avenant n°{plan['version'] - 1} au plan de règlement "
                   f"de votre compte. Le solde à apurer est arrêté au {fr(p.get('date_arrete'))} à {fcfa(p.get('du'))} FCFA TTC.")
    else:
        par.append(f"Faisant suite à nos échanges, nous vous confirmons le plan de règlement convenu pour l'apurement du solde "
                   f"impayé de votre compte, arrêté au {fr(p.get('date_arrete'))} à {fcfa(p.get('du'))} FCFA TTC.")
    acompte = next((x for x in ech if x.get('libelle')), None)
    if acompte:
        par.append(f"Un acompte de {fcfa(acompte['montant'])} FCFA est réglé à la signature du présent plan, le {fr(acompte['date'])}.")
    if p.get('rythme') == 'libre':
        par.append(f"{nom} s'engage à régler les sommes indiquées aux dates de l'échéancier ci-dessous, jusqu'à apurement complet du solde.")
    else:
        par.append(f"{nom} s'engage à régler la somme de {fcfa(v)} FCFA {phrase_rythme(p)}, à compter du {fr(debut)}, "
                   f"jusqu'à apurement complet du solde, selon l'échéancier ci-dessous.")
    ph = phrase_honoraires(p)
    if ph:
        par.append(ph)
    return par


def clause(p):
    return (p.get('clause') or CLAUSE_DEFAUT).strip()


# ------------------------------------------------------------------ mails HTML (compatibles Outlook)
CSS_P = "margin:0 0 10px 0;font-family:Arial,sans-serif;font-size:10.5pt;color:#1d2733;line-height:1.45"
TH = "padding:7px 10px;background:#135565;color:#ffffff;font-family:Arial,sans-serif;font-size:9.5pt;text-align:left;border:1px solid #135565"
TD = "padding:6px 10px;font-family:Arial,sans-serif;font-size:10pt;border:1px solid #dde3ea"


def _p(t):
    return f'<p style="{CSS_P}">{t}</p>'


def tableau_html(lignes, suivi_lignes=None):
    """Échéancier ; les échéances réglées restent visibles, cochées et grisées (jamais rayées ni effacées)."""
    rows = []
    restant_aff = None
    for i, x in enumerate(lignes):
        s = suivi_lignes[i] if suivi_lignes and i < len(suivi_lignes) else None
        statut, style_ligne = '', ''
        if s:
            if s['statut'] == 'reglee':
                statut = f"&#10003; Réglé le {fr(s['date_reglement'])}"
                style_ligne = 'color:#8a94a0;background:#f4f6f8'
            elif s['statut'] == 'partielle':
                statut = f"Partiel : reste {fcfa(s['reste'])}"
            elif s['statut'] == 'retard':
                statut = 'En attente de règlement'
            else:
                statut = 'À venir'
        lib = f" <span style='color:#6b7685'>({e(x['libelle'])})</span>" if x.get('libelle') else ''
        cells = [f"{fr(x['date'])}{lib}", f"{fcfa(x['montant'])}", f"{fcfa(x['restant'])}"]
        if suivi_lignes is not None:
            cells.append(statut)
        tds = ''.join(f'<td style="{TD};{style_ligne}{";text-align:right" if 0 < j < 3 else ""}">{c}</td>' for j, c in enumerate(cells))
        rows.append(f'<tr>{tds}</tr>')
        restant_aff = x['restant']
    entetes = ['Date de paiement', 'Somme à régler (FCFA)', 'Somme restante (FCFA)'] + (['Statut'] if suivi_lignes is not None else [])
    th = ''.join(f'<th style="{TH}{";text-align:right" if 0 < j < 3 else ""}">{t}</th>' for j, t in enumerate(entetes))
    return (f'<table cellspacing="0" cellpadding="0" style="border-collapse:collapse;margin:6px 0 14px 0">'
            f'<thead><tr>{th}</tr></thead><tbody>{"".join(rows)}</tbody></table>')


def signature_html():
    return (f'<p style="{CSS_P};margin-top:16px">Restant à votre disposition pour tout complément d\'information '
            f'({CONTACT}), nous vous prions d\'agréer, Madame, Monsieur, l\'expression de nos salutations distinguées.</p>'
            f'<p style="{CSS_P}"><b>{ENTITE}</b><br>Le service finance – Recouvrement</p>')


def _enveloppe(corps):
    return ('<html><head><meta charset="utf-8"></head><body style="margin:0;padding:12px 4px">'
            f'<div style="max-width:680px">{corps}</div></body></html>')


def mail(kind, dossier, plan=None, s=None, promesse=None, paiement=None, pieces=None):
    """Renvoie (objet, html). kind : confirmation, reglement, promesse, rappel, impaye, demeure."""
    nom = dossier['nom']
    c = [_p('Madame, Monsieur,')]
    if kind in ('confirmation', 'avenant'):
        av = kind == 'avenant'
        objet = f"{'Avenant au plan' if av else 'Plan'} de règlement – {nom}"
        c += [_p(e(t)) for t in paragraphes_plan(dossier, plan, avenant=av)]
        c.append(_p('<b>Échéancier de règlement</b>'))
        c.append(tableau_html(plan['echeances']))
        c.append(_p(e(clause(plan['params']))))
        c.append(_p("Nous vous remercions de bien vouloir nous retourner le plan signé avec la mention « Bon pour accord »."))
    elif kind == 'reglement':
        d, mt = paiement or (None, 0)
        objet = f"Accusé de réception de votre règlement – {nom}"
        c.append(_p(f"Nous accusons réception de votre règlement de <b>{fcfa(mt)} FCFA</b>"
                    f"{' du ' + fr(d) if d else ''} et vous en remercions."))
        c.append(_p("Voici la situation à jour de votre plan de règlement :"))
        c.append(tableau_html(plan['echeances'], s['lignes']))
        ap = s.get('a_payer')
        if s.get('solde'):
            c.append(_p("<b>Votre plan de règlement est entièrement soldé.</b> Nous vous remercions pour le respect de vos engagements."))
        elif ap:
            txt = f"Prochaine échéance : <b>{fr(ap['date'])} – {fcfa(ap['montant'])} FCFA</b>"
            if ap['montant'] < ap['prevu'] - 0.5:
                txt += f" (ramenée de {fcfa(ap['prevu'])} FCFA grâce à votre versement)"
            elif ap['montant'] > ap['prevu'] + 0.5:
                txt += f" (dont {fcfa(ap['montant'] - ap['prevu'])} FCFA restant de l'échéance précédente)"
            c.append(_p(txt + '.'))
            c.append(_p(f"Reste à payer sur le plan : <b>{fcfa(s['reste'])} FCFA</b>."))
    elif kind == 'promesse':
        pr = promesse
        objet = f"Votre engagement de règlement – {nom}"
        qui = f", pris auprès de nous par {e(pr.get('interlocuteur'))}" if pr.get('interlocuteur') else ''
        c.append(_p(f"Nous accusons réception de votre engagement du <b>{fr(pr.get('date_emission'))}</b>{qui}, "
                    f"à régler la somme de <b>{fcfa(pr.get('montant'))} FCFA</b> au plus tard le <b>{fr(pr.get('date_promise'))}</b>."))
        if pr.get('resume'):
            c.append(_p('Pour mémoire, voici le résumé de notre échange : ' + e(pr['resume'])))
        if pieces:
            rows = ''.join(f'<tr><td style="{TD}">{e(p_["numero"])}</td><td style="{TD}">{fr(p_["date"])}</td>'
                           f'<td style="{TD};text-align:right">{fcfa(p_["solde"])}</td></tr>' for p_ in pieces)
            tot = sum(float(p_['solde']) for p_ in pieces)
            c.append(_p('Pièces concernées :'))
            c.append(f'<table cellspacing="0" cellpadding="0" style="border-collapse:collapse;margin:6px 0 14px 0"><thead><tr>'
                     f'<th style="{TH}">Pièce</th><th style="{TH}">Date</th><th style="{TH};text-align:right">Solde (FCFA)</th></tr></thead>'
                     f'<tbody>{rows}<tr><td style="{TD};font-weight:bold" colspan="2">Total</td>'
                     f'<td style="{TD};text-align:right;font-weight:bold">{fcfa(tot)}</td></tr></tbody></table>')
        c.append(_p("Nous vous remercions de cet engagement et restons attentifs à son respect."))
    elif kind == 'rappel':
        ap = s.get('a_payer') or {}
        objet = f"Rappel : prochaine échéance de votre plan de règlement – {nom}"
        c.append(_p(f"Nous nous permettons de vous rappeler que la prochaine échéance de votre plan de règlement, "
                    f"d'un montant de <b>{fcfa(ap.get('montant'))} FCFA</b>, arrive le <b>{fr(ap.get('date'))}</b>."))
        c.append(_p("Si votre règlement est déjà en cours, nous vous prions de ne pas tenir compte de ce message."))
    elif kind == 'impaye':
        objet = f"Échéance impayée – plan de règlement – {nom}"
        en_retard = [x for x in s['lignes'] if x['statut'] in ('retard', 'partielle') and x['date'] <= dt.date.today()]
        total = sum(x['reste'] for x in en_retard)
        c.append(_p(f"Sauf erreur de notre part, nous n'avons pas reçu le règlement de l'échéance du "
                    f"<b>{fr(en_retard[0]['date']) if en_retard else ''}</b> prévue par votre plan de règlement. "
                    f"Le montant restant dû à ce jour au titre du plan est de <b>{fcfa(total)} FCFA</b>."))
        c.append(_p("Nous vous remercions de bien vouloir régulariser cette situation dans les meilleurs délais."))
        c.append(tableau_html(plan['echeances'], s['lignes']))
        c.append(_p(e(clause(plan['params']))))
    elif kind == 'demeure':
        objet = f"Mise en demeure – plan de règlement – {nom}"
        en_retard = [x for x in s['lignes'] if x['statut'] in ('retard', 'partielle') and x['date'] <= dt.date.today()]
        total = sum(x['reste'] for x in en_retard)
        c.append(_p(f"Malgré nos rappels, {len([x for x in en_retard if x['manquee']])} échéances de votre plan de règlement "
                    f"restent impayées, pour un montant de <b>{fcfa(total)} FCFA</b>."))
        c.append(_p(f"Nous vous mettons en demeure de régler cette somme sous <b>huit (8) jours</b> à compter de la réception "
                    f"du présent courrier. À défaut, et conformément au plan signé, celui-ci sera caduc et la totalité du "
                    f"solde restant dû, soit <b>{fcfa(s['reste'])} FCFA</b>, deviendra immédiatement exigible."))
        c.append(tableau_html(plan['echeances'], s['lignes']))
    else:
        raise ValueError(kind)
    c.append(signature_html())
    return objet, _enveloppe(''.join(c))


def ecrire_eml(chemin, a, objet, corps_html, pieces_jointes=()):
    msg = EmailMessage()
    msg['To'] = a or ''
    msg['Subject'] = objet
    msg['Date'] = formatdate(localtime=True)
    msg['X-Unsent'] = '1'                     # Outlook l'ouvre comme un brouillon prêt à envoyer
    msg.set_content("Ce message est au format HTML.")
    msg.add_alternative(corps_html, subtype='html')
    for pj in pieces_jointes:
        if pj and os.path.isfile(pj):
            with open(pj, 'rb') as h:
                msg.add_attachment(h.read(), maintype='application', subtype='octet-stream', filename=os.path.basename(pj))
    os.makedirs(os.path.dirname(chemin), exist_ok=True)
    with open(chemin, 'wb') as h:
        h.write(bytes(msg))
    return chemin


# ------------------------------------------------------------------ Outlook (Windows) via PowerShell, sans mot de passe
PS_OUTLOOK = r"""
$ErrorActionPreference = 'Stop'
$j = Get-Content -Raw -Encoding UTF8 -LiteralPath $args[0] | ConvertFrom-Json
$o = New-Object -ComObject Outlook.Application
$m = $o.CreateItem(0)
$m.To = $j.to
$m.Subject = $j.subject
$m.HTMLBody = [IO.File]::ReadAllText($j.html, [Text.Encoding]::UTF8)
foreach ($p in $j.attachments) { if (Test-Path -LiteralPath $p) { $m.Attachments.Add($p) | Out-Null } }
if ($j.send) { $m.Send() } else { $m.Display() }
"""


def outlook(a, objet, corps_html, pieces_jointes=(), envoyer=False, timeout=40):
    """Ouvre un brouillon Outlook (ou envoie, pour le récap à soi-même). Renvoie (ok, message)."""
    if not sys.platform.startswith('win'):
        return False, "Outlook n'est disponible que sur le PC Windows."
    d = tempfile.mkdtemp(prefix='kapfay_mail_')
    fh, fj, fs = os.path.join(d, 'corps.html'), os.path.join(d, 'mail.json'), os.path.join(d, 'outlook.ps1')
    with open(fh, 'w', encoding='utf-8') as h:
        h.write(corps_html)
    with open(fj, 'w', encoding='utf-8') as h:
        json.dump({'to': a or '', 'subject': objet, 'html': fh, 'attachments': [p for p in pieces_jointes if p], 'send': bool(envoyer)}, h)
    with open(fs, 'w', encoding='utf-8-sig') as h:
        h.write(PS_OUTLOOK)
    try:
        r = subprocess.run(['powershell', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', fs, fj],
                           capture_output=True, text=True, timeout=timeout,
                           creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
        if r.returncode == 0:
            return True, 'Envoyé par Outlook.' if envoyer else 'Brouillon ouvert dans Outlook.'
        return False, (r.stderr or r.stdout or 'Outlook ne répond pas').strip().splitlines()[-1][:300]
    except Exception as ex:
        return False, str(ex)


# ------------------------------------------------------------------ lettre Word
def _vider_corps(doc):
    body = doc.element.body
    for el in list(body):
        if not el.tag.endswith('sectPr'):
            body.remove(el)


def _para(doc, texte, gras=False, droite=False, apres=6, taille=10.5):
    from docx.shared import Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    p = doc.add_paragraph()
    r = p.add_run(texte)
    r.font.name, r.font.size, r.bold = 'Arial', Pt(taille), gras
    p.paragraph_format.space_after = Pt(apres)
    if droite:
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    else:
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    return p


def _cellule(cell, texte, gras=False, droite=False, fond=None, blanc=False, taille=10):
    from docx.shared import Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    cell.text = ''
    lignes = str(texte).split('\n')
    p = cell.paragraphs[0]
    for i, t in enumerate(lignes):
        if i:
            p = cell.add_paragraph()
        r = p.add_run(t)
        r.font.name, r.font.size, r.bold = 'Arial', Pt(taille), gras
        if blanc:
            r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if droite else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_after = Pt(2)
    if fond:
        tcPr = cell._tc.get_or_add_tcPr()
        sh = OxmlElement('w:shd')
        sh.set(qn('w:val'), 'clear')
        sh.set(qn('w:color'), 'auto')
        sh.set(qn('w:fill'), fond)
        tcPr.append(sh)


def _bordures(t, couleur='BFC8D2'):
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    tblPr = t._tbl.tblPr
    b = OxmlElement('w:tblBorders')
    for cote in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        e_ = OxmlElement(f'w:{cote}')
        e_.set(qn('w:val'), 'single')
        e_.set(qn('w:sz'), '4')
        e_.set(qn('w:space'), '0')
        e_.set(qn('w:color'), couleur)
        b.append(e_)
    tblPr.append(b)


def _tableau_docx(doc, entetes, lignes, droites=(1, 2)):
    t = doc.add_table(rows=1, cols=len(entetes))
    _bordures(t)
    for j, h in enumerate(entetes):
        _cellule(t.rows[0].cells[j], h, gras=True, droite=j in droites, fond='135565', blanc=True)
    for l_ in lignes:
        cells = t.add_row().cells
        for j, v in enumerate(l_):
            _cellule(cells[j], v, droite=j in droites)
    doc.add_paragraph()
    return t


def _signatures(doc, nom):
    t = doc.add_table(rows=1, cols=2)
    _cellule(t.rows[0].cells[0], f"Bon pour accord – {nom}\nNom et qualité :\nDate :\nSignature et cachet :\n\n\n", taille=10)
    _cellule(t.rows[0].cells[1], f"{ENTITE}\nLa Direction\nDate :\nSignature et cachet :\n\n\n", taille=10)
    t.rows[0].cells[0].paragraphs[0].runs[0].bold = True
    t.rows[0].cells[1].paragraphs[0].runs[0].bold = True


MODELE_MORATOIRE = os.path.join(ICI, 'modeles', 'Moratoire_modele.docx')   # modèle de plan de règlement du cabinet, rempli tel quel


def _ecrire(par, morceaux):
    """Remplace le texte d'un paragraphe en gardant la mise en forme de son premier morceau. morceaux : [(texte, gras)]."""
    import copy as _cp
    runs = par.runs
    if not runs:
        r = par.add_run()
        runs = [r]
    modele = runs[0]._r
    for r in runs[1:]:
        r._r.getparent().remove(r._r)
    runs[0].text = morceaux[0][0]
    if morceaux[0][1] is not None:
        runs[0].bold = morceaux[0][1]
    prec = runs[0]._r
    for txt, gras in morceaux[1:]:
        nr = _cp.deepcopy(modele)
        prec.addnext(nr)
        prec = nr
        from docx.text.run import Run
        R = Run(nr, par)
        R.text = txt
        if gras is not None:
            R.bold = gras


def lettre_plan_modele(chemin, dossier, plan, date_lettre=None, civilite=None):
    """Plan de règlement sur le modèle du cabinet : même logo, mêmes phrases, même tableau."""
    import copy as _cp
    import docx
    doc = docx.Document(MODELE_MORATOIRE)
    P = doc.paragraphs
    nom = dossier['nom']
    p = plan['params']
    ech = plan['echeances']
    civ = civilite or dossier.get('civilite') or 'Monsieur'
    avenant = plan.get('version', 1) > 1
    normales = [x for x in ech if not x.get('libelle')]
    acompte = next((x for x in ech if x.get('libelle')), None)
    v = normales[0]['montant'] if normales else 0
    debut = normales[0]['date'] if normales else p.get('premiere')
    d_lettre = date_lettre or dt.date.today()
    _ecrire(P[1], [(f"Dakar, le {fr(d_lettre)}", None)])
    _ecrire(P[2], [(f"À l’attention du Gérant – {nom}", None)])
    _ecrire(P[3], [(f"OBJET : AVENANT N°{plan['version'] - 1} AU PLAN DE RÈGLEMENT" if avenant else "OBJET : PLAN DE RÈGLEMENT", None)])
    _ecrire(P[4], [(f"{civ},", None)])
    if avenant:
        t5 = (f"Faisant suite à nos échanges, nous vous adressons l’avenant n°{plan['version'] - 1} au plan de règlement de votre compte. "
              f"Le solde à apurer est arrêté au {fr(p.get('date_arrete'))} à {fcfa(p.get('du'))} FCFA TTC.")
    else:
        t5 = (f"Faisant suite à nos échanges, nous vous confirmons le plan de règlement convenu pour l’apurement du solde impayé "
              f"de votre compte, arrêté au {fr(p.get('date_arrete'))} à {fcfa(p.get('du'))} FCFA TTC.")
    _ecrire(P[5], [(t5, None)])
    if p.get('rythme') == 'libre':
        t6 = f"{nom} s’engage à régler les sommes indiquées aux dates de l’échéancier ci-dessous, jusqu’à apurement complet du solde."
    else:
        t6 = f"{nom} s’engage à régler la somme de {fcfa(v)} FCFA {phrase_rythme(p)}, à compter du {fr(debut)}, jusqu’à apurement complet du solde."
    if acompte:
        t6 = f"Un acompte de {fcfa(acompte['montant'])} FCFA est réglé à la signature du présent plan, le {fr(acompte['date'])}. " + t6
    _ecrire(P[6], [(t6, None)])
    h = C.montant(p.get('hon_montant'))
    per = p.get('hon_period', 'mensuel')
    if h > 0 and per != 'aucun':
        quand = {'mensuel': 'chaque mois', 'trimestriel': 'chaque trimestre', 'annuel': 'chaque année'}.get(per, 'chaque mois')
        lib = {'mensuel': 'mensuels', 'trimestriel': 'trimestriels', 'annuel': 'annuels'}.get(per, 'mensuels')
        _ecrire(P[7], [("À noter : ", True), (f"la somme à apurer s’incrémente {quand} de {fcfa(h)} FCFA, montant correspondant aux honoraires {lib}.", False)])
    else:
        P[7]._p.getparent().remove(P[7]._p)
    # paragraphe après le tableau : texte fixé par le cabinet (11/12/2026), seul
    rappel = ("Nous vous remercions par avance de veiller au respect des échéances convenues. "
              "En cas de deux échéances impayées, le présent plan pourra être remis en cause et le solde restant dû devenir exigible. "
              "Nous souhaitons également préciser que tout retard dans le respect de cet engagement pourrait nous amener "
              "à suspendre temporairement nos prestations, dans l’attente de la régularisation de votre situation.")
    _ecrire(P[10], [(rappel, None)])
    salut = _cp.deepcopy(P[10]._p)
    P[10]._p.addnext(salut)
    from docx.text.paragraph import Paragraph as _Par
    _ecrire(_Par(salut, P[10]._parent), [(f"Veuillez agréer, {civ}, l’expression de nos salutations distinguées.", None)])
    # échéancier : on reprend la ligne du modèle pour chaque échéance
    t = doc.tables[0]
    ligne = t.rows[1]._tr
    for r in list(t.rows)[1:]:
        r._tr.getparent().remove(r._tr)
    for x in ech:
        tr = _cp.deepcopy(ligne)
        t._tbl.append(tr)
        row = t.rows[-1]
        vals = [fr(x['date']) + (f" ({x['libelle']})" if x.get('libelle') else ''), fcfa(x['montant']), fcfa(x['restant'])]
        for cell, val in zip(row.cells, vals):
            _ecrire(cell.paragraphs[0], [(val, None)])
    sig = doc.tables[1].rows[0].cells
    _ecrire(sig[0].paragraphs[0], [(f"Bon pour accord – {nom}\nNom et qualité :\nDate :\nSignature et cachet :\n\n\n", None)])
    _ecrire(sig[1].paragraphs[0], [(f"{ENTITE}\nLa Direction\nDate : {fr(d_lettre)}\nSignature et cachet :\n\n\n", None)])
    os.makedirs(os.path.dirname(chemin), exist_ok=True)
    doc.save(chemin)
    return chemin


def lettre_plan(chemin, dossier, plan, date_lettre=None, civilite=None):
    if os.path.isfile(MODELE_MORATOIRE):
        try:
            return lettre_plan_modele(chemin, dossier, plan, date_lettre, civilite)
        except Exception:
            import logging
            logging.exception('Plan de règlement sur le modèle du cabinet : modèle KapFay utilisé à la place')
    return lettre_plan_kapfay(chemin, dossier, plan, date_lettre)


def lettre_plan_kapfay(chemin, dossier, plan, date_lettre=None):
    import docx
    modele = os.path.join(ICI, 'modeles', 'N1_ancien.docx')
    doc = docx.Document(modele) if os.path.isfile(modele) else docx.Document()
    _vider_corps(doc)
    nom = dossier['nom']
    avenant = plan.get('version', 1) > 1
    _para(doc, f"Dakar, le {fr(date_lettre or dt.date.today())}", droite=True, apres=12)
    _para(doc, nom, gras=True, apres=2)
    _para(doc, "À l'attention de la Gérance", apres=14)
    _para(doc, f"OBJET : {'AVENANT N°%d AU PLAN DE RÈGLEMENT' % (plan['version'] - 1) if avenant else 'PLAN DE RÈGLEMENT'}", gras=True, apres=12)
    _para(doc, 'Madame, Monsieur,', apres=8)
    for t in paragraphes_plan(dossier, plan, avenant=avenant):
        _para(doc, t)
    _para(doc, 'Échéancier de règlement', gras=True, apres=4)
    lignes = [[fr(x['date']) + (f" ({x['libelle']})" if x.get('libelle') else ''), fcfa(x['montant']) + ' FCFA', fcfa(x['restant']) + ' FCFA']
              for x in plan['echeances']]
    _tableau_docx(doc, ['Date de paiement', 'Somme à régler (FCFA)', 'Somme restante (FCFA)'], lignes)
    _para(doc, clause(plan['params']))
    _para(doc, "Veuillez agréer, Madame, Monsieur, l'expression de nos salutations distinguées.", apres=14)
    _signatures(doc, nom)
    os.makedirs(os.path.dirname(chemin), exist_ok=True)
    doc.save(chemin)
    return chemin


def lettre_demeure(chemin, dossier, plan, s, date_lettre=None):
    import docx
    modele = os.path.join(ICI, 'modeles', 'N1_ancien.docx')
    doc = docx.Document(modele) if os.path.isfile(modele) else docx.Document()
    _vider_corps(doc)
    nom = dossier['nom']
    en_retard = [x for x in s['lignes'] if x['statut'] in ('retard', 'partielle') and x['date'] <= dt.date.today()]
    total = sum(x['reste'] for x in en_retard)
    _para(doc, f"Dakar, le {fr(date_lettre or dt.date.today())}", droite=True, apres=12)
    _para(doc, nom, gras=True, apres=2)
    _para(doc, "À l'attention de la Gérance", apres=14)
    _para(doc, "OBJET : MISE EN DEMEURE – PLAN DE RÈGLEMENT", gras=True, apres=12)
    _para(doc, 'Madame, Monsieur,', apres=8)
    _para(doc, f"Par un plan de règlement signé le {fr(plan.get('date_signature'))}, {nom} s'est engagé à apurer le solde de son compte "
               f"selon un échéancier convenu. À ce jour, les échéances suivantes restent impayées, pour un montant total de {fcfa(total)} FCFA :")
    _tableau_docx(doc, ['Échéance', 'Montant prévu (FCFA)', 'Reste impayé (FCFA)'],
                  [[fr(x['date']), fcfa(x['montant']), fcfa(x['reste'])] for x in en_retard])
    _para(doc, f"Nous vous mettons en demeure de régler cette somme sous huit (8) jours à compter de la réception du présent courrier. "
               f"À défaut, le plan de règlement sera caduc et la totalité du solde restant dû, soit {fcfa(s['reste'])} FCFA, "
               f"deviendra immédiatement exigible, sans préjudice de toute action en recouvrement.")
    _para(doc, f"Restant à votre disposition ({CONTACT}), nous vous prions d'agréer, Madame, Monsieur, l'expression de nos salutations distinguées.", apres=14)
    _para(doc, ENTITE, gras=True, apres=2)
    _para(doc, 'La Direction')
    os.makedirs(os.path.dirname(chemin), exist_ok=True)
    doc.save(chemin)
    return chemin


# ------------------------------------------------------------------ échéancier Excel (formules ligne par ligne)
def excel_plan(chemin, dossier, plan, s=None):
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    p = plan['params']
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Échéancier'
    bleu, gris = PatternFill('solid', fgColor='135565'), PatternFill('solid', fgColor='EEF2F7')
    fin = Side(style='thin', color='DDE3EA')
    ws['A1'] = dossier['nom']
    ws['A1'].font = Font(bold=True, size=14, color='102E38')
    ws['A2'] = f"Plan de règlement{' – avenant n°%d' % (plan['version'] - 1) if plan.get('version', 1) > 1 else ''} · statut : {plan['statut']}"
    ws['A2'].font = Font(italic=True, color='6B7685')
    infos = [('Dû arrêté au', C.en_date(p.get('date_arrete')), C.montant(p.get('du'))),
             ('Honoraires qui s\'ajoutent', {'mensuel': 'chaque mois', 'trimestriel': 'chaque trimestre', 'annuel': 'chaque année'}.get(p.get('hon_period'), 'aucun'),
              C.montant(p.get('hon_montant')))]
    r = 4
    for lib, a, b in infos:
        ws.cell(r, 1, lib).font = Font(bold=True)
        ws.cell(r, 2, a)
        ws.cell(r, 3, b)
        if isinstance(a, dt.date):
            ws.cell(r, 2).number_format = 'DD/MM/YYYY'
        ws.cell(r, 3).number_format = '#,##0'
        r += 1
    du_cell = 'C4'
    r += 1
    entetes = ['Date de paiement', 'Libellé', 'Honoraires ajoutés', 'Somme à régler', 'Somme restante'] + (['Statut', 'Payé', 'Réglé le'] if s else [])
    for j, h in enumerate(entetes, 1):
        c = ws.cell(r, j, h)
        c.font, c.fill = Font(bold=True, color='FFFFFF'), bleu
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    r0 = r + 1
    for i, x in enumerate(plan['echeances']):
        rr = r0 + i
        ws.cell(rr, 1, C.en_date(x['date'])).number_format = 'DD/MM/YYYY'
        ws.cell(rr, 2, x.get('libelle') or '')
        ws.cell(rr, 3, x.get('honoraires') or 0).number_format = '#,##0'
        ws.cell(rr, 4, x['montant']).number_format = '#,##0'
        prec = du_cell if i == 0 else f'E{rr - 1}'
        ws.cell(rr, 5, f'={prec}+C{rr}-D{rr}').number_format = '#,##0'
        if s:
            l_ = s['lignes'][i]
            ws.cell(rr, 6, LIB_STATUT.get(l_['statut'], l_['statut']))
            ws.cell(rr, 7, l_['paye']).number_format = '#,##0'
            if l_['date_reglement']:
                ws.cell(rr, 8, l_['date_reglement']).number_format = 'DD/MM/YYYY'
            if l_['statut'] == 'reglee':
                for j in range(1, 9):
                    ws.cell(rr, j).font = Font(color='8A94A0')
        for j in range(1, len(entetes) + 1):
            ws.cell(rr, j).border = Border(bottom=fin)
    rt = r0 + len(plan['echeances'])
    ws.cell(rt, 1, 'Total').font = Font(bold=True)
    for col in ('C', 'D') + (('G',) if s else ()):
        c = ws[f'{col}{rt}']
        c.value = f'=SUM({col}{r0}:{col}{rt - 1})'
        c.number_format, c.font = '#,##0', Font(bold=True)
    for j in range(1, len(entetes) + 1):
        ws.cell(rt, j).fill = gris
    for col, w in zip('ABCDEFGH', (16, 24, 18, 16, 16, 14, 14, 12)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = ws.cell(r0, 1)
    ws.cell(rt + 2, 1, "Somme restante = restant précédent + honoraires ajoutés − somme réglée (formule sur chaque ligne).").font = Font(italic=True, color='6B7685')
    os.makedirs(os.path.dirname(chemin), exist_ok=True)
    import kap_excel
    kap_excel.harmoniser(wb)
    wb.save(chemin)
    return chemin


# ------------------------------------------------------------------ export pour les collègues
def export_collegues(chemin, lignes_dossiers, lignes_echeances):
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Dossiers'
    ws['A1'] = 'SUIVI DES MORATOIRES ET PROMESSES'
    ws['A1'].font = Font(bold=True, size=14, color='102E38')
    ws['A2'] = f"Mis à jour le {dt.datetime.now():%d/%m/%Y à %Hh%M} par KapFay · lecture seule : les modifications se font dans KapFay"
    ws['A2'].font = Font(italic=True, color='6B7685')

    def table(feuille, r, entetes, lignes, fmt):
        for j, h in enumerate(entetes, 1):
            c = feuille.cell(r, j, h)
            c.font, c.fill = Font(bold=True, color='FFFFFF'), PatternFill('solid', fgColor='135565')
            c.alignment = Alignment(wrap_text=True, vertical='center')
        for i, l_ in enumerate(lignes, r + 1):
            for j, v in enumerate(l_, 1):
                c = feuille.cell(i, j, v)
                if j in fmt:
                    c.number_format = fmt[j]
        feuille.auto_filter.ref = f"A{r}:{openpyxl.utils.get_column_letter(len(entetes))}{r + len(lignes)}"
        feuille.freeze_panes = feuille.cell(r + 1, 1)

    table(ws, 4, ['Code', 'Client', 'Responsable', 'Statut', 'Plan', 'Reste du plan (FCFA)', 'Prochaine échéance', 'Montant attendu (FCFA)',
                  'Retard (jours)', 'Promesses tenues / faites', 'Alerte'], lignes_dossiers,
          {6: '#,##0', 7: 'DD/MM/YYYY', 8: '#,##0'})
    for col, w in zip('ABCDEFGHIJK', (9, 36, 14, 16, 12, 16, 14, 16, 10, 14, 50)):
        ws.column_dimensions[col].width = w
    ws2 = wb.create_sheet('Échéances')
    table(ws2, 1, ['Code', 'Client', 'Date', 'Libellé', 'Montant (FCFA)', 'Payé (FCFA)', 'Statut', 'Réglé le'], lignes_echeances,
          {3: 'DD/MM/YYYY', 5: '#,##0', 6: '#,##0', 8: 'DD/MM/YYYY'})
    for col, w in zip('ABCDEFGH', (9, 36, 12, 22, 14, 14, 12, 12)):
        ws2.column_dimensions[col].width = w
    os.makedirs(os.path.dirname(chemin), exist_ok=True)
    import threading as _th
    tmp = f'{chemin}.{os.getpid()}-{_th.get_ident()}.tmp.xlsx'   # nom unique : deux exports simultanés ne se gênent pas
    import kap_excel
    kap_excel.harmoniser(wb)
    wb.save(tmp)
    try:
        os.replace(tmp, chemin)
    except PermissionError:          # fichier ouvert par un collègue : on écrit à côté
        b, e_ = os.path.splitext(chemin)
        chemin = f"{b} ({dt.datetime.now():%Hh%M}){e_}"
        os.replace(tmp, chemin)
    return chemin


def recap_html(alertes, detaille=True):
    n = len(alertes)
    if not detaille:
        corps = _p(f"<b>{n} alerte(s)</b> sur les dossiers sensibles aujourd'hui. Ouvrez KapFay, page « Dossiers sensibles », pour le détail.")
        return f"KapFay – {n} alerte(s) dossiers sensibles", _enveloppe(corps)
    rows = ''.join(f'<tr><td style="{TD}">{e(a["client"])}</td><td style="{TD}">{e(a["texte"])}</td><td style="{TD}">{e(a.get("action", ""))}</td></tr>'
                   for a in alertes)
    corps = (_p(f"Bonjour,<br>Voici les <b>{n} alerte(s)</b> du jour sur les dossiers sensibles :")
             + f'<table cellspacing="0" cellpadding="0" style="border-collapse:collapse"><thead><tr><th style="{TH}">Client</th>'
               f'<th style="{TH}">Alerte</th><th style="{TH}">À faire</th></tr></thead><tbody>{rows}</tbody></table>'
             + _p('<br>Message envoyé par KapFay depuis votre Outlook, à votre seule adresse.'))
    return f"KapFay – {n} alerte(s) dossiers sensibles – {dt.date.today():%d/%m/%Y}", _enveloppe(corps)
