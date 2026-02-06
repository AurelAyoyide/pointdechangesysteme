#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Document Client - Architecture du Systeme d'Echange de Points.
Auteur : Aurel AYOYIDE
"""

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import nsdecls
from docx.oxml import parse_xml

# -- Couleurs --
BLEU_FONCE = RGBColor(0x1F, 0x3A, 0x5F)
BLEU_MOYEN = RGBColor(0x2E, 0x75, 0xB6)
GRIS_FONCE = RGBColor(0x33, 0x33, 0x33)
GRIS_MOYEN = RGBColor(0x66, 0x66, 0x66)
BLANC = RGBColor(0xFF, 0xFF, 0xFF)
BLEU_HEX = "2E75B6"
GRIS_ALT = "F2F2F2"
BLEU_CLAIR = "D9E2F3"
VERT_HEX = "E2EFDA"
ROUGE_HEX = "FCE4EC"
JAUNE_HEX = "FFF9C4"
ORANGE_HEX = "FFF3E0"

doc = Document()

# ================================================================
#  STYLES
# ================================================================
style_normal = doc.styles['Normal']
style_normal.font.name = 'Calibri'
style_normal.font.size = Pt(11)
style_normal.font.color.rgb = GRIS_FONCE
style_normal.paragraph_format.space_after = Pt(6)
style_normal.paragraph_format.line_spacing = 1.15

for lvl, (sz, col) in enumerate(
    [(20, BLEU_FONCE), (15, BLEU_MOYEN), (13, BLEU_MOYEN)], start=1
):
    s = doc.styles[f'Heading {lvl}']
    s.font.name = 'Calibri'
    s.font.size = Pt(sz)
    s.font.bold = True
    s.font.color.rgb = col
    s.paragraph_format.space_before = Pt(18 if lvl == 1 else 12)
    s.paragraph_format.space_after = Pt(6)


# ================================================================
#  HELPERS
# ================================================================

def shade(cell, hex_color):
    cell._tc.get_or_add_tcPr().append(
        parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    )

def cell_text(cell, text, bold=False, size=10, color=GRIS_FONCE, align=None):
    cell.text = ""
    p = cell.paragraphs[0]
    if align:
        p.alignment = align
    r = p.add_run(str(text))
    r.font.name = 'Calibri'
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.color.rgb = color

def table_h(headers, rows, widths=None):
    t = doc.add_table(rows=1 + len(rows), cols=len(headers))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.style = 'Table Grid'
    for i, h in enumerate(headers):
        shade(t.rows[0].cells[i], BLEU_HEX)
        cell_text(t.rows[0].cells[i], h, bold=True, size=10, color=BLANC)
    for ri, rd in enumerate(rows):
        for ci, v in enumerate(rd):
            c = t.rows[ri + 1].cells[ci]
            cell_text(c, v, size=9)
            if ri % 2 == 1:
                shade(c, GRIS_ALT)
    if widths:
        for row in t.rows:
            for idx, w in enumerate(widths):
                row.cells[idx].width = Cm(w)
    return t

def info_box(text, bg=BLEU_CLAIR):
    t = doc.add_table(rows=1, cols=1)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    c = t.rows[0].cells[0]
    shade(c, bg)
    r = c.paragraphs[0].add_run(text)
    r.font.name = 'Calibri'
    r.font.size = Pt(10)
    r.font.color.rgb = GRIS_FONCE
    r.italic = True
    doc.add_paragraph()

def code_block(text):
    t = doc.add_table(rows=1, cols=1)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    c = t.rows[0].cells[0]
    shade(c, "F5F5F5")
    r = c.paragraphs[0].add_run(text)
    r.font.name = 'Courier New'
    r.font.size = Pt(8)
    r.font.color.rgb = GRIS_FONCE
    doc.add_paragraph()

def flow(steps):
    t = doc.add_table(rows=len(steps), cols=3)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.style = 'Table Grid'
    for i, (titre, desc) in enumerate(steps):
        c0 = t.rows[i].cells[0]
        shade(c0, BLEU_HEX)
        cell_text(c0, str(i + 1), bold=True, size=12, color=BLANC,
                  align=WD_ALIGN_PARAGRAPH.CENTER)
        c0.width = Cm(1.2)
        c1 = t.rows[i].cells[1]
        shade(c1, BLEU_CLAIR)
        cell_text(c1, titre, bold=True, size=10)
        c1.width = Cm(4.5)
        c2 = t.rows[i].cells[2]
        cell_text(c2, desc, size=9)
        c2.width = Cm(10.5)
    doc.add_paragraph()

def decision_table(title, alternatives, chosen_idx=0):
    """Tableau de decision architecture (ADR-like)."""
    doc.add_paragraph()
    t = doc.add_table(rows=1 + len(alternatives), cols=4)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.style = 'Table Grid'
    for i, h in enumerate(["Option", "Description", "Avantages", "Inconvenients"]):
        shade(t.rows[0].cells[i], BLEU_HEX)
        cell_text(t.rows[0].cells[i], h, bold=True, size=10, color=BLANC)
    for ri, (opt, desc, pros, cons) in enumerate(alternatives):
        bg = VERT_HEX if ri == chosen_idx else None
        for ci, val in enumerate([opt, desc, pros, cons]):
            c = t.rows[ri + 1].cells[ci]
            cell_text(c, val, size=9, bold=(ri == chosen_idx))
            if bg:
                shade(c, bg)
    doc.add_paragraph()
    info_box(
        f"Decision retenue : {alternatives[chosen_idx][0]} (surligne en vert).",
        VERT_HEX,
    )

def h1(text): doc.add_heading(text, level=1)
def h2(text): doc.add_heading(text, level=2)
def h3(text): doc.add_heading(text, level=3)

def p(text, bold=False, italic=False):
    par = doc.add_paragraph()
    r = par.add_run(text)
    r.bold = bold
    r.italic = italic
    return par

def b(text, level=0):
    par = doc.add_paragraph(text, style='List Bullet')
    par.paragraph_format.left_indent = Cm(1.27 + level * 0.63)
    return par


# ================================================================
#  MISE EN PAGE
# ================================================================
sec = doc.sections[0]
sec.top_margin = Cm(2.5)
sec.bottom_margin = Cm(2)
sec.left_margin = Cm(2.5)
sec.right_margin = Cm(2.5)

# En-tete
hp = sec.header.paragraphs[0]
hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
rh = hp.add_run("Document Client - Architecture Systeme de Points")
rh.font.name = 'Calibri'
rh.font.size = Pt(8)
rh.font.color.rgb = GRIS_MOYEN
rh.italic = True

# Pied de page avec numero
fp = sec.footer.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
rf = fp.add_run("Page ")
rf.font.size = Pt(8)
rf.font.color.rgb = GRIS_MOYEN
fc1 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>')
it = parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve"> PAGE </w:instrText>')
fc2 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>')
fp.runs[0]._r.addnext(fc1)
fc1.addnext(it)
it.addnext(fc2)


# ================================================================
#                      PAGE DE GARDE
# ================================================================
for _ in range(5):
    doc.add_paragraph()

pr = doc.add_paragraph()
pr.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = pr.add_run("_" * 60)
r.font.color.rgb = BLEU_MOYEN

pr = doc.add_paragraph()
pr.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = pr.add_run("DOSSIER D'ARCHITECTURE")
r.font.name = 'Calibri'; r.font.size = Pt(28)
r.font.bold = True; r.font.color.rgb = BLEU_FONCE

pr = doc.add_paragraph()
pr.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = pr.add_run("Systeme d'Echange de Produits\ncontre Points Virtuels")
r.font.name = 'Calibri'; r.font.size = Pt(20)
r.font.color.rgb = BLEU_MOYEN

pr = doc.add_paragraph()
pr.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = pr.add_run("_" * 60)
r.font.color.rgb = BLEU_MOYEN

doc.add_paragraph()
doc.add_paragraph()

for txt, bld, sz, col in [
    ("Document Client - Decisions d'Architecture", False, Pt(13), GRIS_FONCE),
    ("", False, Pt(10), GRIS_FONCE),
    ("Version 1.0", True, Pt(14), BLEU_FONCE),
    ("6 fevrier 2026", True, Pt(14), BLEU_FONCE),
    ("", False, Pt(10), GRIS_FONCE),
    ("Auteur : Aurel AYOYIDE", True, Pt(14), BLEU_FONCE),
    ("", False, Pt(10), GRIS_FONCE),
    ("Confidentiel - Diffusion restreinte", False, Pt(11), GRIS_MOYEN),
]:
    pr = doc.add_paragraph()
    pr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = pr.add_run(txt)
    r.font.name = 'Calibri'; r.font.size = sz
    r.font.bold = bld; r.font.color.rgb = col

doc.add_page_break()


# ================================================================
#  SOMMAIRE
# ================================================================
h1("Sommaire")
p("Pour mettre a jour dans Word : clic droit sur le sommaire, puis "
  "Mettre a jour les champs.", italic=True)

for num, titre in [
    ("1.", "Executive Summary"),
    ("2.", "Architecture conceptuelle"),
    ("3.", "Decisions d'architecture (ADR)"),
    ("4.", "Risques et mitigations"),
    ("5.", "Workflow detaille"),
    ("6.", "Modele de donnees"),
    ("7.", "Annexes"),
]:
    pr = doc.add_paragraph()
    r = pr.add_run(f"{num}  {titre}")
    r.font.size = Pt(12)
    r.font.color.rgb = BLEU_FONCE
    r.bold = True
    pr.paragraph_format.space_after = Pt(2)

doc.add_page_break()


# ================================================================
#  1. EXECUTIVE SUMMARY
# ================================================================
h1("1. Executive Summary")

h2("1.1 Contexte")
p("Ce projet cree une plateforme d'echange solidaire entre associations. "
  "Plutot que d'utiliser de l'argent, les associations echangent des "
  "produits (alimentaire, vetements, materiel) via une monnaie virtuelle : "
  "les points.")
p("Chaque association recoit un quota de points chaque mois selon son plan, "
  "et peut en gagner davantage en vendant ses propres produits a d'autres "
  "associations.")

h2("1.2 Objectifs")
b("Permettre les echanges inter-associatifs sans flux financiers")
b("Garantir l'equite via des quotas mensuels et des niveaux de plans")
b("Assurer la transparence totale de chaque mouvement (ledger immuable)")
b("Securiser les echanges via un mecanisme de sequestre automatique")
b("Offrir un workflow clair en 5 etapes pour chaque echange")

h2("1.3 Perimetre")
table_h(
    ["Inclus dans le perimetre", "Hors perimetre"],
    [
        ["Gestion des associations et plans",
         "Interface utilisateur (frontend)"],
        ["Portefeuille de points (3 poches)",
         "Gestion des paiements en euros"],
        ["Catalogue de produits",
         "Systeme de messagerie interne"],
        ["Workflow complet d'echange",
         "Application mobile"],
        ["Journal immuable (ledger)",
         "Reporting / Business Intelligence"],
        ["Reset mensuel automatique",
         "Gestion des stocks physiques"],
    ],
)

h2("1.4 Decisions cles d'architecture")
doc.add_paragraph()
info_box(
    "3 decisions structurantes ont ete prises :\n\n"
    "1. Trois poches de points separees (monthly, welcome, earned)\n"
    "   pour garantir l'equite et permettre les remboursements exacts.\n\n"
    "2. Un ledger APPEND-ONLY (journal immuable)\n"
    "   pour assurer la tracabilite et servir de source de verite absolue.\n\n"
    "3. Une table de ventilation (order_point_locks)\n"
    "   pour tracer exactement quelles poches ont ete debitees par commande.",
    VERT_HEX,
)

doc.add_page_break()


# ================================================================
#  2. ARCHITECTURE CONCEPTUELLE
# ================================================================
h1("2. Architecture conceptuelle")

h2("2.1 Vue d'ensemble du systeme")
p("Le systeme s'articule autour de 4 composants principaux :")

table_h(
    ["Composant", "Role", "Principe fondamental"],
    [
        ["Associations + Plans",
         "Identite et niveau de service de chaque organisation",
         "Chaque asso a un plan qui definit son quota mensuel"],
        ["Portefeuille (Wallet)",
         "Stocke les points dans 3 poches distinctes",
         "Chaque poche a un solde 'disponible' et un solde 'bloque'"],
        ["Commandes (Orders)",
         "Gere le cycle de vie des echanges en 5 etapes",
         "Les points sont sequestres des la demande, transferes a la fin"],
        ["Journal (Ledger)",
         "Trace chaque mouvement de points de maniere immuable",
         "APPEND-ONLY : aucune modification ni suppression possible"],
    ],
)
doc.add_paragraph()

p("Schema des flux entre composants :", bold=True)
flow([
    ("Association s'inscrit",
     "Creation automatique du wallet avec 15 000 pts de bienvenue "
     "et le quota mensuel du plan."),
    ("L'asso publie des produits",
     "Chaque produit a un prix en euros et un prix en points "
     "(calcul : euros / 3). L'asso choisit le mode de paiement accepte."),
    ("Un acheteur demande un echange",
     "Les points sont BLOQUES (sequestres) immediatement dans le wallet. "
     "Impossible de les depenser deux fois."),
    ("Le vendeur accepte et remet le produit",
     "Verification via un code de remise a 6 chiffres (handover_code). "
     "Les points restent bloques."),
    ("Finalisation de l'echange",
     "Les points bloques de l'acheteur sont DEPENSES definitivement. "
     "Le vendeur RECOIT les points dans sa poche 'earned'."),
])

h2("2.2 Pourquoi 3 poches de points ?")
p("Chaque association dispose d'un portefeuille divise en 3 poches. "
  "Ce choix architectural n'est pas arbitraire, il repond a 3 problemes "
  "concrets :")

table_h(
    ["Poche", "Origine", "Duree de vie", "Priorite de debit"],
    [
        ["Monthly\n(mensuelle)",
         "Quota mensuel du plan\n(SET chaque mois, pas ADD)",
         "1 mois, remplace au reset",
         "1ere (debitee en premier)"],
        ["Welcome\n(bienvenue)",
         "15 000 pts offerts a l'inscription",
         "Infinie, mais non renouvelable",
         "2eme"],
        ["Earned\n(gagnee)",
         "Points recus des ventes",
         "Infinie, cumul sans limite",
         "3eme (protegee en dernier)"],
    ],
)
doc.add_paragraph()

p("Probleme resolu :", bold=True)
p("Quand une commande est annulee, les points bloques doivent etre restitues "
  "dans les bonnes poches. Avec un solde unique, c'est impossible : on ne "
  "sait pas d'ou venaient les points. Avec 3 poches + la table de "
  "ventilation (order_point_locks), chaque remboursement est exact.")

doc.add_paragraph()
info_box(
    "Ordre de debit : Monthly d'abord (perissables), "
    "Welcome ensuite, Earned en dernier (acquis par le travail).\n"
    "Cet ordre protege les points les plus 'precieux'.",
    VERT_HEX,
)

h2("2.3 Pourquoi un ledger APPEND-ONLY ?")
p("Le point_ledger est le journal comptable du systeme. Il enregistre "
  "CHAQUE mouvement de points avec un horodatage et un snapshot du "
  "solde apres le mouvement.")

p("Proprietes fondamentales :", bold=True)
b("Aucune modification possible (trigger SQL bloque les UPDATE)")
b("Aucune suppression possible (trigger SQL bloque les DELETE)")
b("Chaque ligne = un mouvement atomique sur une seule poche")
b("Chaque ligne contient le solde APRES le mouvement (snapshot)")

doc.add_paragraph()
p("Benefices concrets :", bold=True)
b("Audit : reconstitution de l'etat du wallet a n'importe quelle date passee")
b("Support client : en cas de reclamation, le ledger est la preuve irrefutable")
b("Debugging : si le wallet est desynchronise, le ledger est la source de verite")
b("Conformite : tracabilite complete exigee par la plupart des reglementations")

h2("2.4 Pourquoi 5 etapes dans le workflow ?")
p("Le workflow en 5 etapes securise les deux parties (acheteur ET vendeur) :")

table_h(
    ["Etape", "Qui agit", "Protection", "Mouvement de points"],
    [
        ["1. REQUESTED",
         "Acheteur",
         "Le vendeur ne peut pas etre debite sans accepter",
         "BLOCK : points sequestres"],
        ["2. ACCEPTED",
         "Vendeur",
         "L'acheteur recoit un code de remise a 6 chiffres",
         "Aucun"],
        ["3. HANDOVER_CONFIRMED",
         "Vendeur",
         "Le code prouve que la remise physique a eu lieu",
         "Aucun"],
        ["4. RECEIPT_CONFIRMED",
         "Acheteur",
         "L'acheteur confirme avoir recu le produit en bon etat",
         "Aucun"],
        ["5. COMPLETED",
         "Systeme",
         "Transfert definitif, irrevocable",
         "SPEND + EARN"],
    ],
)
doc.add_paragraph()

info_box(
    "Les points ne changent de mains qu'a l'etape 5 (COMPLETED).\n"
    "Avant cela, ils sont bloques chez l'acheteur.\n"
    "En cas de probleme a n'importe quelle etape, annulation = "
    "restitution integrale.",
    JAUNE_HEX,
)

doc.add_page_break()


# ================================================================
#  3. DECISIONS D'ARCHITECTURE (ADR)
# ================================================================
h1("3. Decisions d'architecture")

p("Cette section documente les 3 decisions structurantes du systeme "
  "selon le format ADR (Architecture Decision Record). Pour chaque "
  "decision, les alternatives considerees sont presentees avec leurs "
  "avantages et inconvenients.")

# -- ADR 1 --
h2("3.1 Decision 1 : Pourquoi 3 poches de points ?")

p("Contexte :", bold=True)
p("Chaque association recoit des points de plusieurs sources (bienvenue, "
  "quota mensuel, ventes). Le systeme doit pouvoir rembourser exactement "
  "les bonnes poches en cas d'annulation, et le reset mensuel ne doit "
  "toucher que les points mensuels.")

decision_table(
    "3 poches de points",
    [
        ("3 poches separees\n(monthly, welcome, earned)",
         "Chaque source de points a son propre compteur "
         "dans le wallet. Debit dans un ordre fixe.",
         "Remboursement exact par poche\n"
         "Reset mensuel isole\n"
         "Ordre de debit protege les points gagnes",
         "6 colonnes dans le wallet (3 x 2 etats)\n"
         "Logique de debit plus complexe"),
        ("Solde unique global",
         "Un seul compteur de points total pour "
         "l'association. Plus simple.",
         "Schema minimal\n"
         "Logique de debit triviale",
         "Impossible de rembourser la bonne poche\n"
         "Reset mensuel affecte tout le solde\n"
         "Pas de priorite de debit"),
        ("2 poches\n(quota + earned)",
         "Fusionner welcome et monthly en un seul "
         "compteur de quota.",
         "Plus simple que 3 poches\n"
         "Reset mensuel fonctionne",
         "Perte de tracabilite bienvenue vs mensuel\n"
         "Reset ecrase les points de bienvenue restants\n"
         "Remboursement imprecis"),
    ],
    chosen_idx=0,
)

p("Consequences de la decision :", bold=True)
b("Le wallet contient 6 colonnes : 3 poches x 2 etats (available/blocked)")
b("La table order_point_locks est necessaire pour tracer la ventilation")
b("Le code applicatif doit implementer l'algorithme de debit dans l'ordre : "
  "monthly, welcome, earned")

# -- ADR 2 --
h2("3.2 Decision 2 : Pourquoi un ledger APPEND-ONLY ?")

p("Contexte :", bold=True)
p("Le systeme manipule des points virtuels qui ont une valeur pour les "
  "associations. Il faut garantir la tracabilite complete de chaque "
  "mouvement, pouvoir reconstituer l'historique, et disposer d'une "
  "source de verite en cas de litige.")

decision_table(
    "Ledger APPEND-ONLY",
    [
        ("Ledger APPEND-ONLY\n(journal immuable)",
         "Table dediee ou chaque mouvement est une nouvelle "
         "ligne. UPDATE et DELETE interdits par triggers.",
         "Tracabilite complete\n"
         "Source de verite absolue\n"
         "Audit instantane\n"
         "Reconstruction historique possible",
         "Croissance continue de la table\n"
         "Necessite des index performants\n"
         "Snapshots denormalises (balance_after)"),
        ("Historique dans le wallet\n(colonnes de logs)",
         "Ajouter des colonnes last_operation, previous_balance "
         "dans le wallet lui-meme.",
         "Schema simple\n"
         "Pas de table supplementaire",
         "Un seul niveau d'historique\n"
         "Impossible de reconstituer le passe\n"
         "Pas de tracabilite des annulations"),
        ("Event sourcing complet",
         "Stocker tous les events bruts et recalculer "
         "l'etat du wallet a la volee.",
         "Historique parfait\n"
         "Replay possible",
         "Complexite extreme\n"
         "Performances degradees (recalcul)\n"
         "Surdimensionne pour le besoin"),
    ],
    chosen_idx=0,
)

p("Consequences de la decision :", bold=True)
b("Triggers SQL pour bloquer UPDATE et DELETE sur le ledger")
b("Chaque mouvement est trace avec un snapshot du solde apres (balance_*_after)")
b("Le ledger est la source de verite : si le wallet diverge, c'est le ledger qui fait foi")
b("Index composites necessaires pour les performances (association_id + created_at)")

# -- ADR 3 --
h2("3.3 Decision 3 : Pourquoi order_point_locks ?")

p("Contexte :", bold=True)
p("Quand une commande bloque 800 points, ces points peuvent provenir de "
  "plusieurs poches (ex: 500 de monthly + 300 de welcome). En cas "
  "d'annulation, il faut restituer exactement 500 en monthly et 300 "
  "en welcome. Comment stocker cette ventilation ?")

decision_table(
    "Table order_point_locks",
    [
        ("Table order_point_locks\n(ventilation dediee)",
         "Table avec une ligne par poche debitee "
         "par commande. Max 3 lignes par commande.",
         "Remboursement exact et automatique\n"
         "Pas de recalcul necessaire\n"
         "Lisible et auditable",
         "Table supplementaire\n"
         "Ecriture a chaque commande"),
        ("Recalcul depuis le ledger",
         "Pas de table dediee. En cas d'annulation, "
         "recalculer la ventilation depuis les lignes "
         "BLOCK du ledger.",
         "Pas de table supplementaire\n"
         "Ledger suffit",
         "Requete complexe a chaque annulation\n"
         "Risque d'erreur de recalcul\n"
         "Performance degradee"),
        ("Champ JSON dans la commande",
         "Stocker la ventilation dans un champ JSON "
         "de la table exchange_orders.",
         "Pas de table supplementaire\n"
         "Donnee collocalisee",
         "JSON pas indexable\n"
         "Pas de contrainte CHECK possible\n"
         "Viole la 1NF (forme normale)"),
    ],
    chosen_idx=0,
)

p("Consequences de la decision :", bold=True)
b("Max 3 lignes par commande (une par poche touchee)")
b("Contrainte UNIQUE (order_id, pocket) pour eviter les doublons")
b("L'annulation lit order_point_locks et restitue chaque poche independamment")
b("Le ledger contient les lignes RELEASE miroir des lignes BLOCK")

doc.add_page_break()


# ================================================================
#  4. RISQUES ET MITIGATIONS
# ================================================================
h1("4. Risques et mitigations")

p("Cette section identifie les principaux risques techniques du systeme "
  "et les strategies de mitigation mises en place.")

h2("4.1 Matrice des risques")

table_h(
    ["Risque", "Probabilite", "Impact", "Criticite"],
    [
        ["Concurrence : deux commandes debitent le meme wallet simultanement",
         "Moyenne", "Critique", "HAUTE"],
        ["Desynchronisation wallet / ledger",
         "Faible", "Critique", "HAUTE"],
        ["CRON defaillant : reset mensuel ou expiration manques",
         "Moyenne", "Moyen", "MOYENNE"],
        ["Litige non resolu : points bloques indefiniment",
         "Faible", "Moyen", "MOYENNE"],
        ["Depassement de quota mensuel temporaire",
         "Certaine", "Faible", "FAIBLE"],
    ],
)

h2("4.2 Risque 1 : Concurrence sur le wallet")

p("Description :", bold=True)
p("Si deux commandes arrivent simultanement pour la meme association, "
  "elles peuvent lire le meme solde disponible et debiter deux fois. "
  "Resultat : solde negatif, points crees a partir de rien.")

p("Mitigation : SELECT ... FOR UPDATE", bold=True)
p("Chaque operation de debit commence par un verrouillage exclusif "
  "du wallet dans une transaction :")

code_block(
    "BEGIN TRANSACTION;\n"
    "\n"
    "  -- Verrouille la ligne du wallet\n"
    "  -- jusqu'au COMMIT\n"
    "  SELECT * FROM point_wallets\n"
    "  WHERE association_id = 42\n"
    "  FOR UPDATE;\n"
    "\n"
    "  -- Verifier le solde, debiter,\n"
    "  -- ecrire le ledger...\n"
    "\n"
    "COMMIT;"
)

p("La deuxieme commande concurrente attend que la premiere ait termine. "
  "Quand elle accede au wallet, le solde est deja a jour.")

doc.add_paragraph()
p("Couche supplementaire : verrouillage optimiste", bold=True)
p("Les colonnes updated_at permettent de detecter les conflits apres coup. "
  "Si l'UPDATE affecte 0 lignes, c'est qu'une autre transaction a modifie "
  "le wallet entre-temps.")

h2("4.3 Risque 2 : Desynchronisation wallet / ledger")

p("Description :", bold=True)
p("Le wallet (soldes en temps reel) et le ledger (journal des mouvements) "
  "doivent etre parfaitement synchronises. Si un UPDATE du wallet reussit "
  "mais que l'INSERT dans le ledger echoue, les deux divergent.")

p("Mitigation : transactions ACID", bold=True)
b("Chaque operation (BLOCK, RELEASE, SPEND, EARN) est encapsulee dans "
  "une seule transaction")
b("Le wallet et le ledger sont modifies dans la meme transaction")
b("Si n'importe quelle etape echoue, ROLLBACK automatique de tout")

doc.add_paragraph()
p("Mitigation complementaire : le ledger est la source de verite", bold=True)
b("En cas de divergence detectee, le solde correct est recalcule "
  "depuis le ledger")
b("Requete d'audit disponible : SUM(amount) du ledger par poche = "
  "solde du wallet")
b("Le ledger etant APPEND-ONLY, il ne peut pas etre corrompu")

h2("4.4 Risque 3 : CRON defaillant")

p("Description :", bold=True)
p("Le systeme depend de deux jobs CRON :")
b("Reset mensuel : renouvelle le quota de points de chaque association")
b("Expiration : annule automatiquement les commandes trop anciennes")
p("Si le CRON ne s'execute pas (serveur down, erreur), des operations "
  "seront en retard.")

p("Mitigation : rattrapage automatique", bold=True)
b("Le reset mensuel utilise WHERE next_monthly_reset_at <= NOW()")
b("Les commandes expirees utilisent WHERE expires_at < NOW()")
b("Dans les deux cas, le retard est automatiquement rattrape au "
  "prochain passage du CRON")
b("Aucune donnee n'est perdue, seul le traitement est differe")

doc.add_paragraph()
info_box(
    "Recommandation : executer le CRON de reset toutes les heures "
    "(pas seulement a minuit) pour minimiser les retards.\n"
    "Le traitement est idempotent : l'executer deux fois ne cause pas d'erreur.",
    JAUNE_HEX,
)

h2("4.5 Risque 4 : Litiges non resolus")

p("Description :", bold=True)
p("Quand une commande passe en statut DISPUTED, les points restent "
  "bloques chez l'acheteur. Si le litige n'est jamais resolu, ces "
  "points sont geles indefiniment.")

p("Mitigation :", bold=True)
b("Le statut DISPUTED est une transition intermediaire, pas un etat final")
b("Seules deux issues possibles : COMPLETED (en faveur du vendeur) ou "
  "CANCELLED_BY_SELLER (en faveur de l'acheteur)")
b("Recommandation : mettre en place une alerte automatique si un litige "
  "n'est pas resolu sous 7 jours")
b("En derniere instance, un administrateur peut forcer la resolution")

h2("4.6 Risque 5 : Croissance du ledger")

p("Description :", bold=True)
p("Le ledger etant APPEND-ONLY, il grandit sans limite. Un systeme actif "
  "peut accumuler des millions de lignes (1M d'echanges = ~3M de lignes ledger, "
  "car chaque echange genere 5+ mouvements : BLOCK, RELEASE eventuellement, SPEND, EARN, etc.).")
p("Au fil du temps, les requetes sur le ledger peuvent ralentir malgre les indexes.")

p("Mitigation :", bold=True)
b("Partitionnement par date : une partition par annee de production")
b("Les requetes recentes utilisent la partition courante (petite, rapide)")
b("Les anciennes partitions peuvent etre archivees ou supprimees si retention < 7 ans")
b("PostgreSQL support nativement le partitionnement par range (DATE)")
b("Exemple : ledger_2024, ledger_2025, ledger_2026...")

doc.add_paragraph()
info_box(
    "Impact pratique : avec 10M d'echanges/an (50 assos x 200k echanges/an),"
    " le ledger annuel = 50M lignes = ~5GB. Compresse (archivage) = ~1GB."
    " Acceptable sur 7 ans de retention.",
    ORANGE_HEX,
)

doc.add_page_break()


# ================================================================
#  5. WORKFLOW DETAILLE
# ================================================================
h1("5. Workflow detaille")

h2("5.1 Scenario nominal (cas normal)")
p("Acheteur : Les Restos du Coeur (asso #42). "
  "Vendeur : Emmaus (asso #87).\n"
  "Produit : Lot de vetements, 1 200 points.")

p("Flux detaille :", bold=True)
flow([
    ("REQUESTED\n(Demande)",
     "L'acheteur demande le lot de vetements.\n"
     "Verification du solde : 1000 (monthly) + 14500 (welcome) + 500 (earned) "
     "= 16000 >= 1200. OK.\n"
     "Debit : 1000 pts de monthly, 200 pts de welcome.\n"
     "Ventilation enregistree : monthly=1000, welcome=200."),
    ("ACCEPTED\n(Acceptation)",
     "Le vendeur (Emmaus) accepte la demande.\n"
     "Un code de remise a 6 chiffres est genere : 847293.\n"
     "Le code est envoye a l'acheteur.\n"
     "Aucun mouvement de points."),
    ("HANDOVER_CONFIRMED\n(Remise)",
     "L'acheteur communique le code 847293 au vendeur.\n"
     "Le vendeur saisit le code dans le systeme.\n"
     "Verification backend : code correct.\n"
     "Aucun mouvement de points."),
    ("RECEIPT_CONFIRMED\n(Reception)",
     "L'acheteur confirme avoir recu les vetements en bon etat.\n"
     "Simple confirmation, pas de code requis.\n"
     "Aucun mouvement de points."),
    ("COMPLETED\n(Finalise)",
     "SPEND : les 1000 pts monthly bloques et 200 pts welcome bloques "
     "disparaissent du wallet de l'acheteur.\n"
     "EARN : le vendeur recoit 1200 pts dans sa poche 'earned'.\n"
     "Echange termine, irrevocable."),
])

p("Schema de sequence (roles et responsabilites) :", bold=True)
table_h(
    ["Etape", "Acheteur", "Vendeur", "Systeme"],
    [
        ["1. REQUESTED",
         "Demande un produit",
         "(passif)",
         "BLOCK 1200 pts chez l'acheteur"],
        ["2. ACCEPTED",
         "(passif)",
         "Accepte et remet le produit",
         "Generate handover_code (847293)"],
        ["3. HANDOVER_CONFIRMED",
         "Communique le code au vendeur",
         "Saisit le code dans le systeme",
         "Valide le code, confirme la remise"],
        ["4. RECEIPT_CONFIRMED",
         "Confirme la reception du produit",
         "(passif)",
         "Prepare le transfert final"],
        ["5. COMPLETED",
         "(passif, bloques resolus)",
         "(passif, points recu)",
         "SPEND 1200 pts chez acheteur + EARN 1200 pts chez vendeur"],
    ],
)

p("Bilan de l'echange :", bold=True)
table_h(
    ["", "Acheteur (Restos)", "Vendeur (Emmaus)"],
    [
        ["Avant", "16 000 pts disponibles", "16 000 pts disponibles"],
        ["Apres", "14 800 pts disponibles", "17 200 pts (dont 1200 earned)"],
        ["Impact", "-1 200 pts", "+1 200 pts (poche earned)"],
    ],
)

h2("5.2 Scenario d'annulation")
p("Meme commande, mais l'acheteur change d'avis apres acceptation.")

flow([
    ("REQUESTED",
     "Points bloques : monthly=1000, welcome=200.\n"
     "Wallet acheteur : monthly_available=0, welcome_available=14300."),
    ("ACCEPTED",
     "Code 847293 genere. Aucun mouvement."),
    ("CANCELLED_BY_BUYER",
     "L'acheteur annule la commande.\n"
     "RELEASE : monthly_available += 1000, welcome_available += 200.\n"
     "Wallet acheteur restaure a l'identique : monthly=1000, welcome=14500.\n"
     "Aucun impact sur le vendeur."),
])

doc.add_paragraph()
info_box(
    "La restitution est EXACTE grace a order_point_locks :\n"
    "monthly=1000 est remis en monthly_available (pas en earned).\n"
    "welcome=200 est remis en welcome_available (pas en monthly).",
    VERT_HEX,
)

h2("5.3 Scenario de litige")
p("L'acheteur a recu le produit mais le conteste (lot incomplet).")

flow([
    ("HANDOVER_CONFIRMED",
     "Le vendeur a confirme la remise du produit.\n"
     "Les 1200 pts sont toujours bloques chez l'acheteur."),
    ("DISPUTED\n(Litige ouvert)",
     "L'acheteur ouvre un litige : 'lot incomplet, 3 articles manquants'.\n"
     "Les points restent BLOQUES. Aucun mouvement.\n"
     "Un moderateur examine le dossier."),
    ("Resolution",
     "Issue A : En faveur de l'acheteur.\n"
     "   -> CANCELLED_BY_SELLER, points restitues (RELEASE).\n\n"
     "Issue B : En faveur du vendeur.\n"
     "   -> COMPLETED, transfert definitif (SPEND + EARN)."),
])

doc.add_paragraph()
table_h(
    ["Issue du litige", "Statut final", "Impact acheteur", "Impact vendeur"],
    [
        ["En faveur de l'acheteur",
         "CANCELLED_BY_SELLER",
         "Points restitues integralement",
         "Aucun impact"],
        ["En faveur du vendeur",
         "COMPLETED",
         "Points depenses definitivement",
         "Recoit les points en 'earned'"],
    ],
)

doc.add_page_break()


# ================================================================
#  6. MODELE DE DONNEES
# ================================================================
h1("6. Modele de donnees")

h2("6.1 Vue d'ensemble des entites")
p("Le modele de donnees comprend 7 tables principales et 1 table d'audit :")

table_h(
    ["Entite", "Role", "Relations cles"],
    [
        ["Plans",
         "Definit les niveaux de service et quotas mensuels",
         "1 plan -> N associations"],
        ["Associations",
         "Organisations inscrites sur la plateforme",
         "1 asso -> 1 wallet, 1 asso -> N produits"],
        ["Point Wallets",
         "Portefeuille : 3 poches x 2 etats = 6 compteurs",
         "1:1 avec Association"],
        ["Products",
         "Catalogue des produits proposes a l'echange",
         "N produits -> 1 association"],
        ["Exchange Orders",
         "Commandes d'echange (buyer, seller, produit)",
         "FK vers buyer, seller, product"],
        ["Order Point Locks",
         "Ventilation du blocage par poche",
         "N locks -> 1 order (max 3 par commande)"],
        ["Point Ledger",
         "Journal immuable de tous les mouvements",
         "FK vers association et order"],
        ["Monthly Reset Log",
         "Historique des resets mensuels (audit)",
         "FK vers association et plan"],
    ],
)

h2("6.2 Diagramme de relations (MCD simplifie)")

table_h(
    ["Entite A", "Cardinalite", "Entite B", "Description"],
    [
        ["Plan", "1 : N", "Association",
         "Un plan est utilise par plusieurs associations"],
        ["Association", "1 : 1", "Point Wallet",
         "Chaque association a exactement un portefeuille"],
        ["Association", "1 : N", "Product",
         "Une association propose plusieurs produits"],
        ["Association (buyer)", "1 : N", "Exchange Order",
         "Une asso peut passer plusieurs commandes"],
        ["Association (seller)", "1 : N", "Exchange Order",
         "Une asso peut recevoir plusieurs commandes"],
        ["Product", "1 : N", "Exchange Order",
         "Un produit peut etre commande plusieurs fois"],
        ["Exchange Order", "1 : 3 max", "Order Point Locks",
         "Ventilation du blocage par poche"],
        ["Exchange Order", "1 : N", "Point Ledger",
         "Mouvements de points lies a la commande"],
    ],
)

h2("6.3 Tables principales : colonnes critiques")

p("Portefeuille de points (point_wallets) :", bold=True)
table_h(
    ["Colonne", "Type", "Role"],
    [
        ["welcome_available / welcome_blocked", "int", "Points de bienvenue (dispo / bloques)"],
        ["monthly_available / monthly_blocked", "int", "Points mensuels (dispo / bloques)"],
        ["earned_available / earned_blocked", "int", "Points gagnes (dispo / bloques)"],
    ],
)
doc.add_paragraph()
info_box(
    "Total disponible = welcome_available + monthly_available + earned_available\n"
    "Total bloque     = welcome_blocked  + monthly_blocked  + earned_blocked\n"
    "Total general    = Total disponible + Total bloque",
)

p("Commandes (exchange_orders) :", bold=True)
table_h(
    ["Colonne", "Type", "Role"],
    [
        ["reference", "varchar(30)", "Reference lisible unique (ex: EXC-20260206-0001)"],
        ["buyer_id / seller_id", "int (FK)", "Acheteur et vendeur (2 associations)"],
        ["total_points", "int", "Montant total de l'echange en points"],
        ["status", "enum (9 valeurs)", "Statut courant du workflow"],
        ["handover_code", "char(6)", "Code de remise a 6 chiffres"],
    ],
)
doc.add_paragraph()

p("Les 9 statuts possibles :", bold=True)
table_h(
    ["Statut", "Type", "Description"],
    [
        ["REQUESTED", "Initial", "Demande creee, points bloques"],
        ["ACCEPTED", "En cours", "Vendeur accepte, code genere"],
        ["HANDOVER_CONFIRMED", "En cours", "Remise physique confirmee"],
        ["RECEIPT_CONFIRMED", "En cours", "Reception confirmee par l'acheteur"],
        ["COMPLETED", "Terminal", "Echange finalise, points transferes"],
        ["CANCELLED_BY_BUYER", "Terminal", "Annule par l'acheteur"],
        ["CANCELLED_BY_SELLER", "Terminal", "Annule par le vendeur"],
        ["EXPIRED", "Terminal", "Expire automatiquement (CRON)"],
        ["DISPUTED", "Intermediaire", "Litige ouvert, en attente de resolution"],
    ],
)

h2("6.4 Plans et quotas de reference")
table_h(
    ["Plan", "Quota mensuel", "Cible"],
    [
        ["free", "500 pts/mois", "Petites associations, decouverte"],
        ["solidarity", "1 000 pts/mois", "Associations de taille moyenne"],
        ["pro", "3 000 pts/mois", "Grandes associations actives"],
        ["engaged_plus", "5 000 pts/mois", "Tres grandes structures"],
    ],
)
doc.add_paragraph()
p("Toutes les associations recoivent 15 000 pts de bienvenue a l'inscription, "
  "quel que soit le plan choisi.", italic=True)

doc.add_page_break()


# ================================================================
#  7. ANNEXES
# ================================================================
h1("7. Annexes")

h2("7.1 Schema DBML complet")
p("Le schema DBML source (source de verite du modele de donnees) est "
  "disponible dans le fichier schema.dbml a la racine du projet.")
p("Il contient :")
b("7 tables avec toutes les colonnes, types, et valeurs par defaut")
b("5 enumerations (plan_tier, product_pricing_mode, order_status, "
  "point_pocket, ledger_entry_type)")
b("Toutes les contraintes CHECK, UNIQUE, et FK")
b("Les triggers (creation wallet, protection ledger)")
b("Les indexes de performance")
b("Le pseudo-code des operations CRON")

h2("7.2 FAQ technique")

faq = [
    ("Pourquoi le reset mensuel est un SET et pas un ADD ?",
     "Pour eviter l'accumulation infinie de points mensuels. Si une "
     "association ne depense pas ses points mensuels, ils sont perdus "
     "au reset suivant. Cela encourage l'utilisation active et evite "
     "la thesaurisation."),

    ("Que se passe-t-il si une association change de plan ?",
     "Le changement de plan affecte uniquement le prochain reset mensuel. "
     "Le nouveau quota sera applique a la prochaine echeance. Les points "
     "en cours (bloques ou disponibles) ne sont pas affectes."),

    ("Comment est calcule le prix en points ?",
     "Prix en points = prix en euros / 3 (arrondi). Par exemple, un "
     "produit a 30 euros vaut 10 points. Ce ratio est fixe et identique "
     "pour tous les produits."),

    ("Une association peut-elle s'acheter a elle-meme ?",
     "Non. La contrainte CHECK (buyer_id != seller_id) l'interdit au "
     "niveau de la base de donnees."),

    ("Que se passe-t-il en cas de panne serveur pendant un echange ?",
     "Toutes les operations sont encapsulees dans des transactions ACID. "
     "Si le serveur tombe, la transaction est automatiquement annulee "
     "(ROLLBACK). Aucune donnee corrompue, aucun point perdu."),

    ("Le ledger peut-il devenir trop gros ?",
     "Le ledger croit lineairement avec le nombre d'echanges. Les index "
     "composites (association_id + created_at) garantissent des requetes "
     "rapides meme avec des millions de lignes. Si necessaire, un "
     "partitionnement par date est possible."),
]

for question, answer in faq:
    h3(question)
    p(answer)
    doc.add_paragraph()


h2("7.3 Documents de reference")

info_box(
    "Pour les details d'implementation (DDL SQL, triggers, requetes d'audit, "
    "pseudo-code des operations CRON, structure complete du ledger), "
    "consulter le document technique complet :"
    "\n\n"
    "Dossier_Conception_Systeme_Points.docx (65+ pages)",
    BLEU_CLAIR,
)

h2("7.4 Glossaire")

table_h(
    ["Terme", "Definition"],
    [
        ["Points", "Monnaie virtuelle utilisee pour les echanges entre associations"],
        ["Wallet", "Portefeuille de points d'une association (3 poches)"],
        ["Sequestre", "Points bloques pour une commande en cours, non depensables"],
        ["Ledger", "Journal immuable de tous les mouvements de points"],
        ["Reset mensuel", "Remplacement du quota mensuel (SET, pas ADD)"],
        ["Handover code", "Code a 6 chiffres prouvant la remise physique d'un produit"],
        ["ADR", "Architecture Decision Record : documentation formelle d'une decision"],
        ["ACID", "Atomicite, Coherence, Isolation, Durabilite (proprietes des transactions)"],
        ["CRON", "Job planifie execute a intervalles reguliers"],
        ["APPEND-ONLY", "Table ou seuls les INSERT sont autorises (pas d'UPDATE/DELETE)"],
    ],
)


# -- Derniere page --
doc.add_page_break()
for _ in range(8):
    doc.add_paragraph()

pr = doc.add_paragraph()
pr.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = pr.add_run("_" * 40)
r.font.color.rgb = BLEU_MOYEN

pr = doc.add_paragraph()
pr.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = pr.add_run("Fin du document")
r.font.size = Pt(16); r.font.bold = True; r.font.color.rgb = BLEU_FONCE

pr = doc.add_paragraph()
pr.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = pr.add_run("Version 1.0 - 6 fevrier 2026")
r.font.size = Pt(12); r.font.color.rgb = GRIS_MOYEN

pr = doc.add_paragraph()
pr.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = pr.add_run("Auteur : Aurel AYOYIDE")
r.font.size = Pt(12); r.font.color.rgb = GRIS_MOYEN

pr = doc.add_paragraph()
pr.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = pr.add_run("_" * 40)
r.font.color.rgb = BLEU_MOYEN


# ================================================================
#  SAUVEGARDE
# ================================================================
out = "/home/aurel/Rendu/pointdechangesysteme/Document_Client_Architecture.docx"
doc.save(out)
print(f"Document genere : {out}")
