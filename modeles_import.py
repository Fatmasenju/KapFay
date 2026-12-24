"""Import des modèles de courrier modifiés en interne.

Le service envoie un Word « normal » (avec des pointillés …… à la place du nom du client,
de la date, du montant…). Ce module le transforme en modèle KapFay en posant les balises
{{CLIENT}}, {{DATE}}, {{MONTANT}}, l'historique du suivi, etc. Les balises déjà présentes
sont conservées. L'ancien modèle est archivé dans modeles/anciens avant remplacement.
"""
import copy
import datetime as dt
import os
import re
import shutil
import unicodedata

from docx import Document

import docx_outils as dx
from docx_outils import W

from kapfay_chemins import ICI, CODE  # ICI = dossier de travail (données), CODE = fichiers de l'application
DOSSIER_MODELES = os.path.join(ICI, 'modeles')
DOSSIER_ANCIENS = os.path.join(DOSSIER_MODELES, 'anciens')

P = r'[…._]+'
COMMUNS = [
    (r"À l[’']attention de\s*:?\s*[….]*\s*-?\s*\[Société[….]*\]\.?", "À l’attention de : {{CLIENT}}"),
    (r"^À l[’']attention de\s*:?\s*[….]*\s*$", "À l’attention de : {{CLIENT}}"),
    (r"^Adresse\s*:\s*[….]*\s*$", "Adresse : {{ADRESSE}}"),
    (r"(?:Ref\s*[nN][o°]|R[ée]f[ée]rence|R[ée]f\.?)[\s ]*:[  ]*(?!\s*\{\{)(?:KE-?)?[…._]*(?:\s*/\s*(?:\d{4}|[…._]+))?", "Réf. : {{REF}}"),
    (r"Dakar,?\s*le\s*" + P + r"\s*/\s*" + P + r"\s*/?\s*(?:\d{4}|" + P + r")", "Dakar, le {{DATE}}"),
    (r"Dakar,?\s*le\s*" + P + r"\s*$", "Dakar, le {{DATE}}"),
    (r"montant total de\s*" + P + r"\s*FCFA", "montant total de {{MONTANT}} FCFA"),
    (r"soit\s*" + P + r"\s*FCFA", "soit {{MONTANT}} FCFA"),
    (r"la somme de\s*" + P + r"\s*FCFA", "la somme de {{MONTANT}} FCFA"),
]
PRECEDENT = [
    (r"Par courrier n°\s*" + P + r"\s*du\s*" + P + r"\s*,", "Par courrier n° {{REF_PRECEDENT}} du {{DATE_PRECEDENT}},"),
    (r"a expiré le\s*" + P + r"\s*sans", "a expiré le {{FIN_DELAI_PRECEDENT}} sans"),
]
SPECIFIQUES = {
    2: [(r"(Malgré notre premier rappel)(?=\s*,)", r"\1{{HIST_N1}}")],
    3: [(r"(courriers de rappel successifs)(?=\s*[,.])", r"\1{{HIST_RAPPELS}}"),
        (r",\s*y compris les déclarations de.*$", "{{DECLARATIONS}}")],
    4: PRECEDENT,
    5: PRECEDENT + [(r"de la lettre de mission du\s*" + P + r"\s*,", "de la lettre de mission{{LETTRE_MISSION}},"),
                    (r",\s*notamment les déclarations de\s*" + P + r"(?:\s*\(date limite\s*:\s*" + P + r"\))?",
                     "{{DECLARATIONS_N5}}")],
}
# balises indispensables par niveau (absentes = avertissement)
ATTENDUES = {
    1: ['CLIENT', 'DATE', 'MONTANT'],
    2: ['CLIENT', 'DATE', 'REF', 'MONTANT'],
    3: ['CLIENT', 'DATE', 'REF', 'MONTANT'],
    4: ['CLIENT', 'DATE', 'REF', 'MONTANT', 'REF_PRECEDENT', 'DATE_PRECEDENT'],
    5: ['CLIENT', 'DATE', 'REF', 'MONTANT', 'REF_PRECEDENT', 'DATE_PRECEDENT'],
}
HISTO_INLINE = ('HIST_N1', 'HIST_RAPPELS', 'HISTORIQUE')
LIBELLES = {
    'CLIENT': 'nom du client', 'ADRESSE': 'adresse', 'DATE': 'date du courrier', 'REF': 'référence KE-',
    'MONTANT': 'montant dû', 'REF_PRECEDENT': 'réf. du courrier précédent', 'DATE_PRECEDENT': 'date du courrier précédent',
    'FIN_DELAI_PRECEDENT': 'date d’expiration du délai', 'HIST_N1': 'réf./date du rappel n°1',
    'HIST_RAPPELS': 'réf./dates des rappels', 'HISTORIQUE': 'paragraphe « Pour mémoire… »',
    'DECLARATIONS': 'déclarations (courrier 3)', 'DECLARATIONS_N5': 'déclarations (courrier 5)',
    'LETTRE_MISSION': 'n° de lettre de mission', 'DATE_LIMITE': 'date limite',
}


def _sans_accents(s):
    return ''.join(c for c in unicodedata.normalize('NFD', s) if unicodedata.category(c) != 'Mn').lower()


def deviner_niveau(nom_fichier, doc=None):
    """Devine le niveau (1 à 5) d'après le nom du fichier, sinon d'après l'objet du courrier."""
    n = _sans_accents(os.path.basename(nom_fichier))
    m = re.search(r'(?:n[o°]?|niveau|relance|courrier)[\s_\-.]*([1-5])(?!\d)', n)
    if m:
        return int(m.group(1))
    for mot, niv in (('resiliation', 5), ('mise_en_demeure', 4), ('mise en demeure', 4), ('demeure', 4),
                     ('suspension', 3), ('deuxieme', 2), ('premier', 1)):
        if mot in n:
            return niv
    if doc is not None:
        t = _sans_accents(' '.join(dx.texte_p(p) for p in dx.tous_paragraphes(doc))[:3000])
        for mot, niv in (('notification de resiliation', 5), ('mise en demeure', 4),
                         ('suspension des prestations', 3), ('deuxieme rappel', 2), ('premier rappel', 1)):
            if mot in t:
                return niv
    return None


def balises(doc):
    texte = ' '.join(dx.texte_p(p) for p in dx.tous_paragraphes(doc))
    return sorted(set(re.findall(r'\{\{\s*([A-Za-z0-9_]+)\s*\}\}', texte)))


def analyser(doc, niveau):
    """Rapport sur un modèle : balises posées, manquantes, pointillés restants, tableau."""
    b = balises(doc)
    manquantes = [x for x in ATTENDUES.get(niveau, []) if x not in b]
    if niveau >= 2 and not any(x in b for x in HISTO_INLINE):
        manquantes.append('HISTORIQUE')
    restes = []
    for p in dx.tous_paragraphes(doc):
        t = dx.texte_p(p)
        if re.search(r'[….]{4,}|_{4,}|\[Société', t):
            restes.append(t.strip()[:160])
    return {
        'balises': b,
        'balises_lib': [f"{LIBELLES.get(x, x)}" for x in b],
        'manquantes': manquantes,
        'manquantes_lib': [LIBELLES.get(x, x) for x in manquantes],
        'restes': restes[:8],
        'tableau': dx.trouver_tableau_factures(doc) is not None,
    }


def preparer(chemin_source, niveau):
    """Ouvre un Word et le transforme en modèle KapFay. Renvoie (Document, rapport)."""
    doc = Document(chemin_source)
    dx.accepter_modifications(doc)
    for rid, rel in list(doc.part.rels.items()):          # commentaires de relecture retirés
        if 'comments' in rel.reltype.lower() or rel.reltype.endswith('/people'):
            doc.part.drop_rel(rid)
    for motif, rep in COMMUNS + SPECIFIQUES.get(niveau, []):
        dx.remplacer_partout(doc, motif, rep)

    textes = [dx.texte_p(p) for p in dx.tous_paragraphes(doc)]
    if not any('{{ADRESSE}}' in t for t in textes):
        for p in dx.tous_paragraphes(doc):
            if '{{CLIENT}}' in dx.texte_p(p):
                dx.inserer_paragraphe_apres(p, 'Adresse : {{ADRESSE}}')
                break
    # paragraphe « Pour mémoire… » après « Madame, Monsieur, » (si le modèle n'en a pas déjà un)
    textes = ' '.join(dx.texte_p(p) for p in dx.tous_paragraphes(doc))
    besoin = niveau >= 3 or (niveau == 2 and '{{HIST_N1}}' not in textes)
    if besoin and '{{HISTORIQUE}}' not in textes:
        for p in doc.paragraphs:
            if p.text.strip().lower().startswith('madame, monsieur'):
                nouveau = dx.inserer_paragraphe_apres(p._p, '{{HISTORIQUE}}')
                corps = next((q for q in doc.paragraphs if len(q.text) > 120), None)
                if corps is not None and corps._p.pPr is not None:
                    if nouveau.find(W + 'pPr') is not None:
                        nouveau.remove(nouveau.find(W + 'pPr'))
                    nouveau.insert(0, copy.deepcopy(corps._p.pPr))
                break
    return doc, analyser(doc, niveau)


def chemin_modele(niveau):
    return os.path.join(DOSSIER_MODELES, f'N{int(niveau)}.docx')


def installer(chemin_source, niveau):
    """Prépare le Word reçu, archive le modèle actuel et installe le nouveau. Renvoie le rapport."""
    doc, rapport = preparer(chemin_source, niveau)
    os.makedirs(DOSSIER_ANCIENS, exist_ok=True)
    cible = chemin_modele(niveau)
    if os.path.exists(cible):
        horo = dt.datetime.now().strftime('%Y-%m-%d_%H%M%S')
        rapport['archive'] = f'N{niveau}_avant_{horo}.docx'
        shutil.copy2(cible, os.path.join(DOSSIER_ANCIENS, rapport['archive']))
    tmp = cible + '.tmp.docx'
    doc.save(tmp)
    Document(tmp)                                    # relecture : le fichier est valide
    os.replace(tmp, cible)
    return rapport


def versions(niveau):
    """Anciennes versions archivées d'un modèle, de la plus récente à la plus ancienne."""
    if not os.path.isdir(DOSSIER_ANCIENS):
        return []
    res = []
    for f in os.listdir(DOSSIER_ANCIENS):
        if re.match(rf'N{int(niveau)}_avant_.*\.docx$', f):
            p = os.path.join(DOSSIER_ANCIENS, f)
            res.append({'nom': f, 'date': dt.datetime.fromtimestamp(os.path.getmtime(p)).strftime('%d/%m/%Y %H:%M')})
    return sorted(res, key=lambda x: x['nom'], reverse=True)


def restaurer(niveau, nom):
    nom = os.path.basename(nom)
    src = os.path.join(DOSSIER_ANCIENS, nom)
    if not re.match(rf'N{int(niveau)}_avant_.*\.docx$', nom) or not os.path.isfile(src):
        raise FileNotFoundError(nom)
    cible = chemin_modele(niveau)
    horo = dt.datetime.now().strftime('%Y-%m-%d_%H%M%S')
    if os.path.exists(cible):
        shutil.copy2(cible, os.path.join(DOSSIER_ANCIENS, f'N{niveau}_avant_{horo}.docx'))
    shutil.copy2(src, cible)


def etat(niveau):
    p = chemin_modele(niveau)
    if not os.path.exists(p):
        return {'existe': False}
    try:
        r = analyser(Document(p), niveau)
    except Exception as e:
        r = {'erreur': str(e), 'balises': [], 'manquantes': [], 'restes': [], 'tableau': False}
    r['existe'] = True
    r['date'] = dt.datetime.fromtimestamp(os.path.getmtime(p)).strftime('%d/%m/%Y %H:%M')
    return r
