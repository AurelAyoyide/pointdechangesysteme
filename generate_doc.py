#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Generation du Dossier de Conception DOCX
Systeme d'Echange de Produits contre Points.
Auteur : Aurel AYOYIDE
"""

from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml

# -- Couleurs --
BLEU_FONCE = RGBColor(0x1F, 0x3A, 0x5F)
BLEU_MOYEN = RGBColor(0x2E, 0x75, 0xB6)
GRIS_FONCE = RGBColor(0x33, 0x33, 0x33)
GRIS_MOYEN = RGBColor(0x66, 0x66, 0x66)
BLANC = RGBColor(0xFF, 0xFF, 0xFF)
BLEU_HEADER_HEX = "2E75B6"
GRIS_ALTERNE_HEX = "F2F2F2"
GRIS_CLAIR_HEX = "D9E2F3"
VERT_HEX = "E2EFDA"
ROUGE_HEX = "FCE4EC"
JAUNE_HEX = "FFF9C4"

doc = Document()

# ================================================================
#  STYLES
# ================================================================

style_normal = doc.styles['Normal']
font = style_normal.font
font.name = 'Calibri'
font.size = Pt(11)
font.color.rgb = GRIS_FONCE
pf = style_normal.paragraph_format
pf.space_after = Pt(6)
pf.line_spacing = 1.15

for level, (size, color) in enumerate(
    [(18, BLEU_FONCE), (15, BLEU_MOYEN), (13, BLEU_MOYEN)], start=1
):
    s = doc.styles[f'Heading {level}']
    s.font.name = 'Calibri'
    s.font.size = Pt(size)
    s.font.bold = True
    s.font.color.rgb = color
    s.paragraph_format.space_before = Pt(18 if level == 1 else 12)
    s.paragraph_format.space_after = Pt(6)


# -- Helpers --

def set_cell_shading(cell, hex_color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_text(cell, text, bold=False, size=10, color=GRIS_FONCE, alignment=None):
    cell.text = ""
    p = cell.paragraphs[0]
    if alignment:
        p.alignment = alignment
    run = p.add_run(str(text))
    run.font.name = 'Calibri'
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color


def add_table_with_header(doc_obj, headers, rows, col_widths=None):
    table = doc_obj.add_table(rows=1 + len(rows), cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = 'Table Grid'
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        set_cell_shading(cell, BLEU_HEADER_HEX)
        set_cell_text(cell, h, bold=True, size=10, color=BLANC)
    for r_idx, row_data in enumerate(rows):
        for c_idx, val in enumerate(row_data):
            cell = table.rows[r_idx + 1].cells[c_idx]
            set_cell_text(cell, val, size=9)
            if r_idx % 2 == 1:
                set_cell_shading(cell, GRIS_ALTERNE_HEX)
    if col_widths:
        for row in table.rows:
            for idx, w in enumerate(col_widths):
                row.cells[idx].width = Cm(w)
    return table


def add_info_box(doc_obj, text, bg_color=GRIS_CLAIR_HEX):
    table = doc_obj.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = table.rows[0].cells[0]
    set_cell_shading(cell, bg_color)
    p = cell.paragraphs[0]
    run = p.add_run(text)
    run.font.name = 'Calibri'
    run.font.size = Pt(10)
    run.font.color.rgb = GRIS_FONCE
    run.italic = True
    doc_obj.add_paragraph()


def add_code_block(doc_obj, code_text):
    """Bloc de code monospace dans un tableau a une cellule."""
    table = doc_obj.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = table.rows[0].cells[0]
    set_cell_shading(cell, "F5F5F5")
    p = cell.paragraphs[0]
    run = p.add_run(code_text)
    run.font.name = 'Courier New'
    run.font.size = Pt(8)
    run.font.color.rgb = GRIS_FONCE
    doc_obj.add_paragraph()


def add_flow_table(doc_obj, steps):
    """Cree un workflow sous forme de tableau Word natif (pas d'ASCII).
    steps = [(titre, description), ...]
    """
    table = doc_obj.add_table(rows=len(steps), cols=3)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = 'Table Grid'
    for i, (titre, desc) in enumerate(steps):
        # Colonne 1 : numero
        cell0 = table.rows[i].cells[0]
        set_cell_shading(cell0, BLEU_HEADER_HEX)
        set_cell_text(cell0, str(i + 1), bold=True, size=11, color=BLANC,
                      alignment=WD_ALIGN_PARAGRAPH.CENTER)
        cell0.width = Cm(1.2)
        # Colonne 2 : titre
        cell1 = table.rows[i].cells[1]
        set_cell_shading(cell1, GRIS_CLAIR_HEX)
        set_cell_text(cell1, titre, bold=True, size=10)
        cell1.width = Cm(5)
        # Colonne 3 : description
        cell2 = table.rows[i].cells[2]
        set_cell_text(cell2, desc, size=9)
        cell2.width = Cm(10)
    doc_obj.add_paragraph()


def heading(level, text):
    doc.add_heading(text, level=level)


def para(text, bold=False, italic=False):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.bold = bold
    run.italic = italic
    return p


def bullet(text, level=0):
    p = doc.add_paragraph(text, style='List Bullet')
    p.paragraph_format.left_indent = Cm(1.27 + level * 0.63)
    return p


# ================================================================
#  SECTIONS ET MARGES
# ================================================================
section = doc.sections[0]
section.top_margin = Cm(2.5)
section.bottom_margin = Cm(2)
section.left_margin = Cm(2.5)
section.right_margin = Cm(2.5)

# En-tete / pied de page
header = section.header
hp = header.paragraphs[0]
hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
run_h = hp.add_run("Dossier de Conception - Systeme d'Echange de Points")
run_h.font.name = 'Calibri'
run_h.font.size = Pt(8)
run_h.font.color.rgb = GRIS_MOYEN
run_h.italic = True

footer = section.footer
fp = footer.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
run_f = fp.add_run("Page ")
run_f.font.size = Pt(8)
run_f.font.color.rgb = GRIS_MOYEN
fldChar1 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>')
instrText = parse_xml(
    f'<w:instrText {nsdecls("w")} xml:space="preserve"> PAGE </w:instrText>'
)
fldChar2 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>')
fp.runs[0]._r.addnext(fldChar1)
fldChar1.addnext(instrText)
instrText.addnext(fldChar2)


# ================================================================
#  1. PAGE DE GARDE
# ================================================================
for _ in range(6):
    doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("_" * 60)
run.font.color.rgb = BLEU_MOYEN
run.font.size = Pt(12)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("DOSSIER DE CONCEPTION")
run.font.name = 'Calibri'
run.font.size = Pt(28)
run.font.bold = True
run.font.color.rgb = BLEU_FONCE

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("Systeme d'Echange de Produits\ncontre Points")
run.font.name = 'Calibri'
run.font.size = Pt(20)
run.font.color.rgb = BLEU_MOYEN

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("_" * 60)
run.font.color.rgb = BLEU_MOYEN
run.font.size = Pt(12)

doc.add_paragraph()
doc.add_paragraph()

info_garde = [
    ("Documentation Technique et Metier", False, Pt(13), GRIS_FONCE),
    ("", False, Pt(12), GRIS_FONCE),
    ("Version 1.0", True, Pt(14), BLEU_FONCE),
    ("6 fevrier 2026", True, Pt(14), BLEU_FONCE),
    ("", False, Pt(12), GRIS_FONCE),
    ("Auteur : Aurel AYOYIDE", True, Pt(14), BLEU_FONCE),
    ("", False, Pt(12), GRIS_FONCE),
    ("Confidentiel - Diffusion restreinte", False, Pt(11), GRIS_MOYEN),
]
for text, bold, size, color in info_garde:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    run.font.name = 'Calibri'
    run.font.size = size
    run.font.bold = bold
    run.font.color.rgb = color

doc.add_page_break()


# ================================================================
#  2. SOMMAIRE
# ================================================================
heading(1, "Sommaire")

para(
    "Ce sommaire est genere automatiquement a partir des styles "
    "Titre 1, 2 et 3 du document. "
    "Pour le mettre a jour dans Word : clic droit sur le sommaire, "
    "puis Mettre a jour les champs, "
    "puis Mettre a jour toute la table.",
    italic=True,
)

sommaire_items = [
    ("1.", "Introduction"),
    ("2.", "Vue d'ensemble du systeme"),
    ("3.", "Modele Conceptuel de Donnees (MCD)"),
    ("4.", "Modele Logique de Donnees (MLD)"),
    ("5.", "Dictionnaire de donnees complet"),
    ("6.", "Regles de gestion metier"),
    ("7.", "Workflows detailles"),
    ("8.", "Exemples concrets"),
    ("9.", "Contraintes et validations"),
    ("10.", "Indexes et performances"),
    ("11.", "Securite et integrite"),
    ("12.", "Operations et maintenance"),
    ("13.", "FAQ technique"),
    ("14.", "Annexes"),
]
for num, titre in sommaire_items:
    p = doc.add_paragraph()
    run = p.add_run(f"{num}  {titre}")
    run.font.size = Pt(12)
    run.font.color.rgb = BLEU_FONCE
    run.bold = True
    p.paragraph_format.space_after = Pt(2)

doc.add_page_break()


# ================================================================
#  3. INTRODUCTION
# ================================================================
heading(1, "1. Introduction")

heading(2, "1.1 Contexte du projet")
para(
    "Ce projet vise a creer une plateforme d'echange solidaire entre associations. "
    "Contrairement a un systeme marchand classique base sur l'euro, cette plateforme "
    "repose sur une monnaie virtuelle : les points. Chaque association dispose d'un "
    "compte de points qu'elle utilise pour acquerir les produits d'autres associations."
)
para(
    "Ce modele favorise la solidarite inter-associative en permettant des echanges "
    "sans flux financiers directs, tout en maintenant un systeme d'equite grace aux "
    "quotas et a la tracabilite complete des mouvements."
)

heading(2, "1.2 Objectifs du systeme")
bullet("Permettre aux associations d'echanger des produits via un systeme de points virtuel")
bullet("Garantir l'equite grace a trois poches de points distinctes (bienvenue, mensuelle, gagnee)")
bullet("Assurer la tracabilite complete de chaque mouvement de points (ledger immuable)")
bullet("Securiser les echanges via un mecanisme de sequestre (blocage/liberation)")
bullet("Offrir differents niveaux de service via un systeme de plans (free, solidarity, pro, engaged_plus)")
bullet("Gerer le cycle de vie complet d'une commande, de la demande a la finalisation")

heading(2, "1.3 Perimetre fonctionnel")
para("Le perimetre couvert par ce dossier de conception comprend :")
bullet("La gestion des associations et de leurs plans")
bullet("Le portefeuille de points avec trois poches distinctes")
bullet("Le catalogue de produits avec double tarification (euros et/ou points)")
bullet("Le workflow complet d'echange (demande, acceptation, remise, reception, finalisation)")
bullet("Le mecanisme de sequestre et de liberation de points")
bullet("Le journal immuable des mouvements (ledger)")
bullet("Le reset mensuel automatique des quotas")
bullet("La gestion des litiges (DISPUTED)")

heading(2, "1.4 Lecteurs cibles")
add_table_with_header(doc,
    ["Profil", "Sections prioritaires"],
    [
        ["Developpeurs backend", "Sections 5, 7, 9, 10, 14 (DDL, workflows, contraintes)"],
        ["Developpeurs frontend", "Sections 6, 7, 8 (regles metier, workflows, exemples)"],
        ["Chefs de projet", "Sections 2, 3, 4, 6 (vue d'ensemble, MCD/MLD, regles)"],
        ["Product Owners", "Sections 2, 6, 8 (vue d'ensemble, regles, exemples concrets)"],
        ["DBA / Ops", "Sections 9, 10, 11, 12 (contraintes, index, securite, maintenance)"],
    ],
)

doc.add_page_break()


# ================================================================
#  4. VUE D'ENSEMBLE DU SYSTEME
# ================================================================
heading(1, "2. Vue d'ensemble du systeme")

heading(2, "2.1 Le concept des trois poches de points")
para(
    "Chaque association dispose d'un portefeuille de points divise en trois "
    "poches distinctes. Cette separation est cruciale pour gerer correctement "
    "les quotas, les remboursements et la tracabilite."
)

add_table_with_header(doc,
    ["Poche", "Description", "Renouvellement", "Exemple"],
    [
        ["Bienvenue\n(welcome)",
         "Credit initial offert a l'inscription",
         "Unique, jamais renouvele",
         "15 000 pts a l'inscription"],
        ["Mensuelle\n(monthly)",
         "Quota alloue chaque mois selon le plan",
         "Chaque mois, REMPLACE (SET)\nPas cumulable",
         "Plan pro = 3 000 pts/mois"],
        ["Gagnee\n(earned)",
         "Points accumules par les ventes",
         "Pas de limite, cumul infini",
         "Vente a 500 pts = +500"],
    ],
)
doc.add_paragraph()

add_info_box(doc,
    "Points disponibles = welcome_available + monthly_available + earned_available\n"
    "Points bloques     = welcome_blocked  + monthly_blocked  + earned_blocked\n"
    "Points TOTAUX      = disponibles + bloques",
)

heading(2, "2.2 Principe de l'echange")
para("Le systeme met en relation deux associations :")
bullet("L'acheteur (buyer) : souhaite acquerir un produit et paie en points")
bullet("Le vendeur (seller) : propose un produit et recoit des points en contrepartie")

para(
    "Les points de l'acheteur sont immediatement bloques (sequestres) des la "
    "demande, puis transferes definitivement au vendeur uniquement lorsque les "
    "deux parties confirment la bonne reception du produit.",
    bold=True,
)

heading(2, "2.3 Workflow simplifie d'une commande")
para("Le cycle de vie d'une commande d'echange se deroule en 5 etapes :")

add_flow_table(doc, [
    ("REQUESTED\n(Demande)",
     "L'acheteur demande un produit. Le systeme verifie le solde et "
     "bloque immediatement les points (sequestre). Les points passent "
     "de 'available' a 'blocked' dans le wallet."),
    ("ACCEPTED\n(Acceptation)",
     "Le vendeur accepte la demande. Un code de remise a 6 chiffres "
     "(handover_code) est genere et envoye a l'acheteur. "
     "Aucun mouvement de points."),
    ("HANDOVER_CONFIRMED\n(Remise confirmee)",
     "Le vendeur saisit le code de remise pour confirmer l'expedition "
     "ou la remise physique du produit. Le code est verifie cote backend. "
     "Aucun mouvement de points."),
    ("RECEIPT_CONFIRMED\n(Reception confirmee)",
     "L'acheteur confirme avoir recu le produit en bon etat. "
     "Simple confirmation, pas de code requis. Aucun mouvement de points."),
    ("COMPLETED\n(Finalisation)",
     "Les points bloques de l'acheteur disparaissent definitivement (SPEND). "
     "Le vendeur recoit les points dans sa poche 'earned' (EARN). "
     "Statut terminal, aucune transition possible."),
])

para("Annulation : possible a tout moment avant COMPLETED. Les points bloques "
     "sont liberes et restitues dans les poches d'origine.", italic=True)

heading(2, "2.4 Schema bloc du systeme")
para("Le schema ci-dessous montre les relations entre les principales entites du systeme :")

add_table_with_header(doc,
    ["Entite", "Depend de", "Relation", "Role"],
    [
        ["PLANS", "-", "-", "Definit le quota mensuel de points"],
        ["ASSOCIATIONS", "PLANS", "N:1", "Chaque asso a un plan"],
        ["POINT_WALLETS", "ASSOCIATIONS", "1:1", "Stocke les 3 poches de points (available + blocked)"],
        ["PRODUCTS", "ASSOCIATIONS", "N:1", "Catalogue des produits proposes par une asso"],
        ["EXCHANGE_ORDERS", "ASSOCIATIONS, PRODUCTS", "N:1", "Commandes d'echange (buyer, seller, produit)"],
        ["ORDER_POINT_LOCKS", "EXCHANGE_ORDERS", "N:1", "Ventilation du blocage par poche"],
        ["POINT_LEDGER", "ASSOCIATIONS, EXCHANGE_ORDERS", "N:1", "Journal immuable de tous les mouvements"],
        ["MONTHLY_RESET_LOG", "ASSOCIATIONS, PLANS", "N:1", "Historique des resets mensuels"],
    ],
)

doc.add_page_break()


# ================================================================
#  5. MCD
# ================================================================
heading(1, "3. Modele Conceptuel de Donnees (MCD)")

heading(2, "3.1 Diagramme entite-association")
para("Le diagramme est presente sous forme de tableau de relations pour "
     "garantir une lisibilite parfaite :")

add_table_with_header(doc,
    ["Entite A", "Cardinalite", "Entite B", "Description de la relation"],
    [
        ["PLAN", "1 : N", "ASSOCIATION", "Un plan est utilise par plusieurs associations"],
        ["ASSOCIATION", "1 : 1", "POINT_WALLET", "Chaque association a exactement un portefeuille"],
        ["ASSOCIATION", "1 : N", "PRODUCT", "Une association propose plusieurs produits"],
        ["ASSOCIATION (buyer)", "1 : N", "EXCHANGE_ORDER", "Une asso peut passer plusieurs commandes"],
        ["ASSOCIATION (seller)", "1 : N", "EXCHANGE_ORDER", "Une asso peut recevoir plusieurs commandes"],
        ["PRODUCT", "1 : N", "EXCHANGE_ORDER", "Un produit peut etre commande plusieurs fois"],
        ["EXCHANGE_ORDER", "1 : N (max 3)", "ORDER_POINT_LOCKS", "Ventilation du blocage par poche"],
        ["EXCHANGE_ORDER", "1 : N", "POINT_LEDGER", "Mouvements de points lies a la commande"],
        ["ASSOCIATION", "1 : N", "POINT_LEDGER", "Tous les mouvements d'une association"],
        ["ASSOCIATION", "1 : N", "MONTHLY_RESET_LOG", "Historique des resets mensuels"],
    ],
)

heading(2, "3.2 Description des entites")

entities = [
    ("Plan",
     "Definit le niveau de service d'une association. Chaque plan determine le "
     "quota mensuel de points attribue. Quatre niveaux : free (500 pts), "
     "solidarity (1 000 pts), pro (3 000 pts), engaged_plus (5 000 pts)."),
    ("Association",
     "Represente une organisation inscrite sur la plateforme. Chaque association "
     "possede un compte unique, un plan, et un portefeuille de points. Elle peut "
     "acheter et vendre des produits."),
    ("Point Wallet (Portefeuille)",
     "Stocke le solde de points d'une association dans trois poches distinctes "
     "(bienvenue, mensuelle, gagnee). Chaque poche a un etat disponible et un "
     "etat bloque (sequestre pour des commandes en cours). Relation 1:1 avec "
     "Association."),
    ("Product (Produit)",
     "Un bien ou service propose par une association a l'echange. Peut etre "
     "tarife en euros, en points, ou les deux. Le prix en points est calcule : "
     "prix_euros / 3."),
    ("Exchange Order (Commande)",
     "Represente un echange entre un acheteur (buyer) et un vendeur (seller). "
     "Suit un workflow en 5 etapes : demande, acceptation, remise, reception, "
     "finalisation. Les points sont sequestres des la demande."),
    ("Order Point Locks (Ventilation)",
     "Enregistre la repartition exacte des points bloques par poche pour chaque "
     "commande. Permet de restituer les points dans les bonnes poches en cas "
     "d'annulation."),
    ("Point Ledger (Journal)",
     "Journal immuable (APPEND-ONLY) de tous les mouvements de points. Chaque "
     "ligne trace un mouvement atomique avec snapshot des soldes. Sert d'audit "
     "trail complet."),
    ("Monthly Reset Log (Journal reset)",
     "Trace chaque reset mensuel pour audit : ancien solde, nouveau quota "
     "applique, delta, plan au moment du reset."),
]
for name, desc in entities:
    heading(3, name)
    para(desc)

doc.add_page_break()


# ================================================================
#  6. MLD
# ================================================================
heading(1, "4. Modele Logique de Donnees (MLD)")

heading(2, "4.1 Schema relationnel")
para(
    "Le schema relationnel est exprime en notation standard. Les cles primaires "
    "sont soulignees, les cles etrangeres suivies de (FK)."
)

# On utilise un tableau plutot qu'un bloc ASCII
add_table_with_header(doc,
    ["Table", "Colonnes", "Cles"],
    [
        ["plans",
         "id, tier, label, monthly_points_quota, created_at, updated_at",
         "PK: id / UNIQUE: tier"],
        ["associations",
         "id, name, email, plan_id, next_monthly_reset_at, created_at, updated_at",
         "PK: id / FK: plan_id / UNIQUE: email"],
        ["point_wallets",
         "id, association_id, welcome_available, welcome_blocked, "
         "monthly_available, monthly_blocked, earned_available, "
         "earned_blocked, created_at, updated_at",
         "PK: id / FK: association_id / UNIQUE: association_id"],
        ["products",
         "id, association_id, name, description, price_euros, price_points, "
         "pricing_mode, accept_euros, accept_points, stock, is_active, "
         "created_at, updated_at",
         "PK: id / FK: association_id"],
        ["exchange_orders",
         "id, reference, buyer_id, seller_id, product_id, quantity, "
         "unit_price_points, total_points, status, handover_code, "
         "status_reason, requested_at, accepted_at, handover_at, "
         "receipt_at, completed_at, cancelled_at, expires_at, "
         "created_at, updated_at",
         "PK: id / FK: buyer_id, seller_id, product_id / UNIQUE: reference"],
        ["order_point_locks",
         "id, order_id, pocket, amount, created_at",
         "PK: id / FK: order_id / UNIQUE: (order_id, pocket)"],
        ["point_ledger",
         "id, association_id, order_id, entry_type, pocket, amount, "
         "balance_available_after, balance_blocked_after, description, created_at",
         "PK: id / FK: association_id, order_id [NULL]"],
        ["monthly_reset_log",
         "id, association_id, plan_id, quota_applied, previous_available, "
         "previous_blocked, new_available, delta, reset_at, next_reset_at",
         "PK: id / FK: association_id, plan_id"],
    ],
)

heading(2, "4.2 Justification de la normalisation (3NF)")
para("Le schema respecte la troisieme forme normale (3NF). Voici les justifications :")

bullet("1NF : Toutes les colonnes contiennent des valeurs atomiques. "
       "Pas de tableaux, pas de colonnes multivaluees.")
bullet("2NF : Toutes les colonnes non-cle dependent de la totalite de la cle "
       "primaire (chaque table a une PK simple auto-incrementee).")
bullet("3NF : Aucune dependance transitive. Chaque colonne non-cle depend "
       "directement de la PK.")

para("Exceptions de denormalisation assumees :", bold=True)
bullet("products.accept_euros / accept_points : colonnes denormalisees calculables "
       "depuis pricing_mode. Justification : performances de filtrage SQL.")
bullet("point_ledger.balance_available_after / balance_blocked_after : snapshots "
       "denormalises. Justification : reconstruction du solde historique sans "
       "recalculer tous les mouvements precedents.")
bullet("monthly_reset_log.delta : calculable depuis new_available - previous_available. "
       "Justification : coherence immediate avec le montant ecrit dans le ledger.")

doc.add_page_break()


# ================================================================
#  7. DICTIONNAIRE DE DONNEES COMPLET
# ================================================================
heading(1, "5. Dictionnaire de donnees complet")
para("Cette section decrit exhaustivement chaque table, chaque colonne, "
     "et chaque contrainte du schema.")

# -- Table: plans --
heading(2, "5.1 Table : plans")
para("Table de reference des plans d'abonnement. Chaque plan definit le "
     "quota mensuel de points.")

add_table_with_header(doc,
    ["Colonne", "Type", "Nullable", "Defaut", "Description", "Exemple"],
    [
        ["id", "int", "NOT NULL", "auto-incr.", "Identifiant unique du plan", "1"],
        ["tier", "plan_tier (enum)", "NOT NULL", "-",
         "Palier du plan (free, solidarity, pro, engaged_plus)", "solidarity"],
        ["label", "varchar(100)", "NOT NULL", "-",
         "Nom affiche du plan", "Plan Solidarite"],
        ["monthly_points_quota", "int", "NOT NULL", "-",
         "Quota mensuel de points (SET a chaque reset)", "1000"],
        ["created_at", "timestamp", "NOT NULL", "now()",
         "Date de creation de l'enregistrement", "2026-01-15 10:00:00"],
        ["updated_at", "timestamp", "NOT NULL", "now()",
         "Date de derniere modification", "2026-01-15 10:00:00"],
    ],
)
doc.add_paragraph()

para("Contraintes :", bold=True)
bullet("PK : id")
bullet("UNIQUE : tier")
bullet("CHECK : monthly_points_quota >= 0")
doc.add_paragraph()

para("Donnees de reference :", bold=True)
add_table_with_header(doc,
    ["tier", "label", "monthly_points_quota"],
    [
        ["free", "Plan Gratuit", "500"],
        ["solidarity", "Plan Solidarite", "1 000"],
        ["pro", "Plan Professionnel", "3 000"],
        ["engaged_plus", "Plan Engage+", "5 000"],
    ],
)

doc.add_page_break()

# -- Table: associations --
heading(2, "5.2 Table : associations")
para("Table principale des associations inscrites sur la plateforme. "
     "Chaque association dispose d'un compte unique et est rattachee a un plan.")

add_table_with_header(doc,
    ["Colonne", "Type", "Nullable", "Defaut", "Description", "Exemple"],
    [
        ["id", "int", "NOT NULL", "auto-incr.",
         "Identifiant unique de l'association", "42"],
        ["name", "varchar(255)", "NOT NULL", "-",
         "Nom de l'association", "Les Restos du Coeur"],
        ["email", "varchar(255)", "NOT NULL", "-",
         "Email de contact (unique)", "contact@restos.org"],
        ["plan_id", "int (FK)", "NOT NULL", "-",
         "Reference vers le plan actif", "2"],
        ["next_monthly_reset_at", "timestamp", "NOT NULL", "-",
         "Date du prochain reset mensuel des points",
         "2026-03-01 00:00:00"],
        ["created_at", "timestamp", "NOT NULL", "now()",
         "Date d'inscription", "2026-02-06 14:30:00"],
        ["updated_at", "timestamp", "NOT NULL", "now()",
         "Derniere modification", "2026-02-06 14:30:00"],
    ],
)
doc.add_paragraph()

para("Contraintes :", bold=True)
bullet("PK : id")
bullet("FK : plan_id vers plans(id)")
bullet("UNIQUE : email")

doc.add_page_break()

# -- Table: point_wallets --
heading(2, "5.3 Table : point_wallets")
para("Portefeuille de points de chaque association. Relation 1:1 avec associations. "
     "Contient 3 poches x 2 etats (disponible / bloque) = 6 compteurs de points.")

add_table_with_header(doc,
    ["Colonne", "Type", "Nullable", "Defaut", "Description", "Exemple"],
    [
        ["id", "int", "NOT NULL", "auto-incr.", "Identifiant unique", "42"],
        ["association_id", "int (FK)", "NOT NULL", "-",
         "Association proprietaire (1:1)", "42"],
        ["welcome_available", "int", "NOT NULL", "0",
         "Points de bienvenue disponibles", "14 500"],
        ["welcome_blocked", "int", "NOT NULL", "0",
         "Points de bienvenue en sequestre", "500"],
        ["monthly_available", "int", "NOT NULL", "0",
         "Points mensuels disponibles", "300"],
        ["monthly_blocked", "int", "NOT NULL", "0",
         "Points mensuels en sequestre", "700"],
        ["earned_available", "int", "NOT NULL", "0",
         "Points gagnes disponibles", "2 000"],
        ["earned_blocked", "int", "NOT NULL", "0",
         "Points gagnes en sequestre", "0"],
        ["created_at", "timestamp", "NOT NULL", "now()",
         "Date de creation", "2026-02-06"],
        ["updated_at", "timestamp", "NOT NULL", "now()",
         "Derniere modification", "2026-02-06"],
    ],
)
doc.add_paragraph()

para("Contraintes :", bold=True)
bullet("PK : id")
bullet("FK : association_id vers associations(id)")
bullet("UNIQUE : association_id (garantit la relation 1:1)")
bullet("CHECK : welcome_available >= 0")
bullet("CHECK : welcome_blocked >= 0")
bullet("CHECK : monthly_available >= 0")
bullet("CHECK : monthly_blocked >= 0")
bullet("CHECK : earned_available >= 0")
bullet("CHECK : earned_blocked >= 0")

doc.add_paragraph()
para("Trigger associe :", bold=True)
para("trg_create_wallet_on_association_insert : Cree automatiquement le wallet "
     "a l'inscription avec welcome_available = 15 000 et monthly_available = quota "
     "du plan. Ecrit aussi les lignes WELCOME_CREDIT et MONTHLY_RESET initiales "
     "dans le ledger.")

doc.add_page_break()

# -- Table: products --
heading(2, "5.4 Table : products")
para("Catalogue des produits proposes par les associations. Chaque produit peut "
     "etre vendu en euros, en points, ou les deux.")

add_table_with_header(doc,
    ["Colonne", "Type", "Nullable", "Defaut", "Description", "Exemple"],
    [
        ["id", "int", "NOT NULL", "auto-incr.", "Identifiant unique", "101"],
        ["association_id", "int (FK)", "NOT NULL", "-",
         "Association vendeuse", "42"],
        ["name", "varchar(255)", "NOT NULL", "-",
         "Nom du produit", "Lot de conserves"],
        ["description", "text", "NULL", "-",
         "Description detaillee", "Lot de 12 boites..."],
        ["price_euros", "decimal(10,2)", "NOT NULL", "-",
         "Prix en euros", "30.00"],
        ["price_points", "int", "NOT NULL", "-",
         "Prix en points (= euros / 3)", "10"],
        ["pricing_mode", "enum", "NOT NULL", "both",
         "Mode de tarification (euros_only, points_only, both)", "both"],
        ["accept_euros", "boolean", "NOT NULL", "true",
         "Accepte le paiement en euros", "true"],
        ["accept_points", "boolean", "NOT NULL", "true",
         "Accepte le paiement en points", "true"],
        ["stock", "int", "NOT NULL", "0",
         "Quantite disponible en stock", "50"],
        ["is_active", "boolean", "NOT NULL", "true",
         "Produit visible dans le catalogue", "true"],
        ["created_at", "timestamp", "NOT NULL", "now()",
         "Date de creation", "2026-02-06"],
        ["updated_at", "timestamp", "NOT NULL", "now()",
         "Derniere modification", "2026-02-06"],
    ],
)
doc.add_paragraph()

para("Contraintes :", bold=True)
bullet("PK : id")
bullet("FK : association_id vers associations(id)")
bullet("CHECK : price_euros > 0")
bullet("CHECK : price_points > 0")
bullet("CHECK : stock >= 0")
bullet("CHECK : accept_euros OR accept_points (au moins un mode actif)")
bullet("CHECK : coherence pricing_mode avec accept_euros / accept_points")

para("Indexes :", bold=True)
bullet("idx_products_asso_active : (association_id, is_active)")
bullet("association_id")
bullet("is_active")

doc.add_page_break()

# -- Table: exchange_orders --
heading(2, "5.5 Table : exchange_orders")
para("Table centrale du systeme. Chaque ligne represente une commande d'echange "
     "entre un acheteur et un vendeur. Le cycle de vie est suivi via la colonne "
     "status et les timestamps dedies.")

add_table_with_header(doc,
    ["Colonne", "Type", "Nullable", "Defaut", "Description", "Exemple"],
    [
        ["id", "int", "NOT NULL", "auto-incr.", "Identifiant unique", "1001"],
        ["reference", "varchar(30)", "NOT NULL", "-",
         "Reference lisible unique", "EXC-20260206-0001"],
        ["buyer_id", "int (FK)", "NOT NULL", "-",
         "Association acheteuse", "42"],
        ["seller_id", "int (FK)", "NOT NULL", "-",
         "Association vendeuse", "87"],
        ["product_id", "int (FK)", "NOT NULL", "-",
         "Produit commande", "101"],
        ["quantity", "int", "NOT NULL", "1",
         "Quantite commandee", "2"],
        ["unit_price_points", "int", "NOT NULL", "-",
         "Prix unitaire en points (fige)", "500"],
        ["total_points", "int", "NOT NULL", "-",
         "Total = quantity x unit_price_points", "1 000"],
        ["status", "order_status", "NOT NULL", "REQUESTED",
         "Statut courant de la commande", "ACCEPTED"],
        ["handover_code", "char(6)", "NULL", "-",
         "Code de remise 6 chiffres", "847293"],
        ["status_reason", "text", "NULL", "-",
         "Motif (annulation / litige)", "Produit non conforme"],
        ["requested_at", "timestamp", "NOT NULL", "now()",
         "Date de la demande", "2026-02-06 14:00"],
        ["accepted_at", "timestamp", "NULL", "-",
         "Date d'acceptation", "2026-02-06 15:00"],
        ["handover_at", "timestamp", "NULL", "-",
         "Date confirmation remise", "2026-02-07 10:00"],
        ["receipt_at", "timestamp", "NULL", "-",
         "Date confirmation reception", "2026-02-08 09:00"],
        ["completed_at", "timestamp", "NULL", "-",
         "Date de finalisation", "2026-02-08 09:00"],
        ["cancelled_at", "timestamp", "NULL", "-",
         "Date d'annulation", "-"],
        ["expires_at", "timestamp", "NULL", "-",
         "Date d'expiration auto", "2026-02-13 14:00"],
        ["created_at", "timestamp", "NOT NULL", "now()",
         "Date de creation", "2026-02-06 14:00"],
        ["updated_at", "timestamp", "NOT NULL", "now()",
         "Derniere modification", "2026-02-08 09:00"],
    ],
)
doc.add_paragraph()

para("Contraintes :", bold=True)
bullet("PK : id")
bullet("FK : buyer_id vers associations(id)")
bullet("FK : seller_id vers associations(id)")
bullet("FK : product_id vers products(id)")
bullet("UNIQUE : reference")
bullet("CHECK : quantity > 0")
bullet("CHECK : unit_price_points > 0")
bullet("CHECK : total_points > 0")
bullet("CHECK : total_points = quantity x unit_price_points")
bullet("CHECK : buyer_id != seller_id (impossible de s'acheter a soi-meme)")
bullet("CHECK : handover_code format 6 chiffres ou NULL")

para("Indexes :", bold=True)
bullet("buyer_id, seller_id, status, reference")

doc.add_page_break()

# -- Table: order_point_locks --
heading(2, "5.6 Table : order_point_locks")
para("Table critique pour la tracabilite des remboursements. Enregistre la "
     "ventilation exacte des points bloques par poche pour chaque commande.")

add_table_with_header(doc,
    ["Colonne", "Type", "Nullable", "Defaut", "Description", "Exemple"],
    [
        ["id", "int", "NOT NULL", "auto-incr.", "Identifiant unique", "501"],
        ["order_id", "int (FK)", "NOT NULL", "-",
         "Commande associee", "1001"],
        ["pocket", "point_pocket", "NOT NULL", "-",
         "Poche debitee (monthly, welcome, earned)", "monthly"],
        ["amount", "int", "NOT NULL", "-",
         "Montant bloque depuis cette poche", "500"],
        ["created_at", "timestamp", "NOT NULL", "now()",
         "Date du blocage", "2026-02-06 14:00"],
    ],
)
doc.add_paragraph()

para("Contraintes :", bold=True)
bullet("PK : id")
bullet("FK : order_id vers exchange_orders(id)")
bullet("UNIQUE : (order_id, pocket) - une seule ligne par poche et par commande")
bullet("CHECK : amount > 0 (toujours positif, c'est un montant absolu)")

doc.add_paragraph()
add_info_box(doc,
    "Exemple : commande de 800 pts\n"
    "   order_point_locks : monthly=500, welcome=300, earned=0\n"
    "   En cas d'annulation : on restitue 500 en monthly_available "
    "et 300 en welcome_available",
    VERT_HEX,
)

doc.add_page_break()

# -- Table: point_ledger --
heading(2, "5.7 Table : point_ledger")
para("Journal immuable (APPEND-ONLY) de tous les mouvements de points. "
     "Chaque ligne represente un mouvement atomique sur une seule poche. "
     "Ce journal ne peut etre ni modifie ni supprime.")

add_table_with_header(doc,
    ["Colonne", "Type", "Nullable", "Defaut", "Description", "Exemple"],
    [
        ["id", "int", "NOT NULL", "auto-incr.", "Identifiant unique", "10001"],
        ["association_id", "int (FK)", "NOT NULL", "-",
         "Association concernee", "42"],
        ["order_id", "int (FK)", "NULL", "-",
         "Commande associee (NULL si pas lie)", "1001"],
        ["entry_type", "ledger_entry_type", "NOT NULL", "-",
         "Type de mouvement", "BLOCK"],
        ["pocket", "point_pocket", "NOT NULL", "-",
         "Poche concernee", "monthly"],
        ["amount", "int", "NOT NULL", "-",
         "Montant (+ credit, - debit)", "-500"],
        ["balance_available_after", "int", "NOT NULL", "-",
         "Solde dispo de la poche APRES", "300"],
        ["balance_blocked_after", "int", "NOT NULL", "-",
         "Solde bloque de la poche APRES", "700"],
        ["description", "varchar(500)", "NULL", "-",
         "Description humaine", "Sequestre commande #1001"],
        ["created_at", "timestamp", "NOT NULL", "now()",
         "Horodatage du mouvement", "2026-02-06 14:00"],
    ],
)
doc.add_paragraph()

para("Contraintes :", bold=True)
bullet("PK : id")
bullet("FK : association_id vers associations(id)")
bullet("FK : order_id vers exchange_orders(id) [NULLABLE]")
bullet("CHECK : amount != 0")
bullet("CHECK : balance_available_after >= 0")
bullet("CHECK : balance_blocked_after >= 0")

para("Triggers :", bold=True)
bullet("trg_prevent_ledger_update : Interdit tout UPDATE (APPEND-ONLY)")
bullet("trg_prevent_ledger_delete : Interdit tout DELETE (APPEND-ONLY)")

para("Indexes :", bold=True)
bullet("association_id")
bullet("order_id")
bullet("entry_type")
bullet("created_at")
bullet("(association_id, created_at)")
bullet("idx_ledger_asso_type : (association_id, entry_type)")
bullet("idx_ledger_asso_pocket : (association_id, pocket)")

doc.add_page_break()

# -- Table: monthly_reset_log --
heading(2, "5.8 Table : monthly_reset_log")
para("Journal d'audit de chaque reset mensuel. Trace l'avant/apres pour "
     "chaque association.")

add_table_with_header(doc,
    ["Colonne", "Type", "Nullable", "Defaut", "Description", "Exemple"],
    [
        ["id", "int", "NOT NULL", "auto-incr.", "Identifiant unique", "201"],
        ["association_id", "int (FK)", "NOT NULL", "-",
         "Association concernee", "42"],
        ["plan_id", "int (FK)", "NOT NULL", "-",
         "Plan au moment du reset", "2"],
        ["quota_applied", "int", "NOT NULL", "-",
         "Quota SET (valeur du plan)", "1 000"],
        ["previous_available", "int", "NOT NULL", "-",
         "monthly_available AVANT reset", "200"],
        ["previous_blocked", "int", "NOT NULL", "-",
         "monthly_blocked AVANT reset", "800"],
        ["new_available", "int", "NOT NULL", "-",
         "monthly_available APRES reset", "1 000"],
        ["delta", "int", "NOT NULL", "-",
         "new - previous (ecrit dans ledger)", "+800"],
        ["reset_at", "timestamp", "NOT NULL", "now()",
         "Date du reset", "2026-03-01 00:00"],
        ["next_reset_at", "timestamp", "NOT NULL", "-",
         "Prochaine echeance", "2026-04-01 00:00"],
    ],
)
doc.add_paragraph()

para("Contraintes :", bold=True)
bullet("PK : id")
bullet("FK : association_id vers associations(id)")
bullet("FK : plan_id vers plans(id)")
bullet("CHECK : quota_applied >= 0")
bullet("CHECK : previous_available >= 0")
bullet("CHECK : previous_blocked >= 0")
bullet("CHECK : new_available >= 0")
bullet("CHECK : new_available = quota_applied")

para("Indexes :", bold=True)
bullet("association_id")
bullet("reset_at")

doc.add_page_break()


# ================================================================
#  8. REGLES DE GESTION METIER
# ================================================================
heading(1, "6. Regles de gestion metier")

heading(2, "6.1 Les trois poches de points")

para("Poche Bienvenue (welcome)", bold=True)
bullet("Montant : 15 000 points, credites une seule fois a l'inscription")
bullet("Non renouvelable : quand ils sont epuises, c'est fini")
bullet("Usage : permet aux nouvelles associations de commencer a echanger immediatement")
bullet("Priorite de debit : 2eme (apres les points mensuels)")

para("Poche Mensuelle (monthly)", bold=True)
bullet("Montant : depend du plan (500, 1 000, 3 000 ou 5 000 pts)")
bullet("Renouvellement : chaque mois a date fixe")
bullet("ATTENTION : les points mensuels sont REMPLACES (SET), pas ajoutes (ADD)")
bullet("Exemple : si une asso a 200 pts mensuels restants et que son quota est "
       "1 000, au reset elle aura 1 000 (pas 1 200)")
bullet("Priorite de debit : 1ere (les points mensuels sont debites en premier)")

para("Poche Gagnee (earned)", bold=True)
bullet("Montant : illimite, cumul des gains de ventes")
bullet("Renouvellement : aucun, les points s'accumulent sans limite")
bullet("Chaque vente finalisee ajoute des points dans cette poche")
bullet("Priorite de debit : 3eme (derniere poche debitee)")

doc.add_paragraph()
add_info_box(doc,
    "Ordre de debit lors d'un blocage de points :\n"
    "    1. Monthly (mensuels)  : on consomme d'abord les points du quota mensuel\n"
    "    2. Welcome (bienvenue) : puis les points de bienvenue restants\n"
    "    3. Earned (gagnes)     : enfin les points acquis par les ventes\n\n"
    "    Cet ordre protege les points les plus 'precieux' (gagnes par le travail).",
    VERT_HEX,
)

heading(2, "6.2 Les plans d'association")
add_table_with_header(doc,
    ["Plan", "Quota mensuel", "Cible", "Exemple d'usage"],
    [
        ["free", "500 pts/mois",
         "Petites associations, decouverte",
         "Echanges ponctuels, 1-2 par mois"],
        ["solidarity", "1 000 pts/mois",
         "Associations de taille moyenne",
         "Echanges reguliers, 3-5 par mois"],
        ["pro", "3 000 pts/mois",
         "Grandes associations actives",
         "Echanges frequents, volume important"],
        ["engaged_plus", "5 000 pts/mois",
         "Tres grandes structures",
         "Echanges intensifs, reseau large"],
    ],
)
doc.add_paragraph()
para("Le plan determine uniquement le quota mensuel. Toutes les autres "
     "fonctionnalites (bienvenue, catalogue, commandes) sont identiques "
     "quel que soit le plan.")

heading(2, "6.3 Workflow d'une commande")

para("Etape 1 : REQUESTED (Demande)", bold=True)
bullet("L'acheteur selectionne un produit et demande l'echange")
bullet("Le systeme verifie immediatement que l'acheteur a assez de points disponibles")
bullet("Si suffisant : les points sont bloques (sequestres) instantanement")
bullet("Les points passent de *_available a *_blocked dans le wallet")
bullet("La ventilation par poche est enregistree dans order_point_locks")
bullet("Des lignes BLOCK sont ecrites dans le ledger")
doc.add_paragraph()

para("Etape 2 : ACCEPTED (Acceptation)", bold=True)
bullet("Le vendeur examine la demande et l'accepte")
bullet("Un code de remise a 6 chiffres (handover_code) est genere automatiquement")
bullet("Le code est envoye au buyer (email / notification)")
bullet("Aucun mouvement de points a cette etape")
doc.add_paragraph()

para("Etape 3 : HANDOVER_CONFIRMED_BY_SELLER (Confirmation de remise)", bold=True)
bullet("Le vendeur remet le produit au buyer (physiquement ou par expedition)")
bullet("Le buyer communique le handover_code au seller comme preuve")
bullet("Le seller saisit le code dans le systeme, verification backend")
bullet("Si correct : passage au statut. Si incorrect : erreur 400")
bullet("Aucun mouvement de points a cette etape")
doc.add_paragraph()

para("Etape 4 : RECEIPT_CONFIRMED_BY_BUYER (Confirmation de reception)", bold=True)
bullet("Le buyer confirme avoir recu le produit en bon etat")
bullet("Simple confirmation (pas de code requis)")
bullet("Aucun mouvement de points a cette etape")
doc.add_paragraph()

para("Etape 5 : COMPLETED (Finalisation)", bold=True)
bullet("C'est SEULEMENT a ce moment que les points changent definitivement de mains")
bullet("Les points bloques de l'acheteur disparaissent (SPEND dans le ledger)")
bullet("Le vendeur recoit les points dans sa poche earned (EARN dans le ledger)")
bullet("La commande est terminee, statut terminal")
doc.add_paragraph()

para("Annulation (CANCELLED_BY_BUYER / CANCELLED_BY_SELLER / EXPIRED)", bold=True)
bullet("Possible a tout moment avant COMPLETED")
bullet("Les points bloques sont LIBERES (RELEASE dans le ledger)")
bullet("Restitution dans les poches d'origine grace a order_point_locks")
bullet("Le champ status_reason doit etre renseigne")

heading(2, "6.4 Reset mensuel")

para("Quand :", bold=True)
bullet("A la date fixee dans associations.next_monthly_reset_at")
bullet("Declenche par un CRON job (quotidien ou horaire)")

para("Comment :", bold=True)
bullet("monthly_available est REMPLACE par le quota du plan (SET, pas ADD)")
bullet("monthly_blocked reste INCHANGE (commandes en cours protegees)")
bullet("Le delta (nouveau - ancien) est ecrit dans le ledger comme MONTHLY_RESET")
bullet("next_monthly_reset_at est avance d'un mois")

doc.add_paragraph()
para("Exemple chiffre :", bold=True)
add_table_with_header(doc,
    ["Moment", "monthly_available", "monthly_blocked", "Total monthly", "Action"],
    [
        ["Avant reset", "200", "800", "1 000", "-"],
        ["Apres reset (quota=1000)", "1 000", "800", "1 800",
         "SET available = 1000"],
        ["Commande finalisee", "1 000", "0", "1 000",
         "SPEND : bloques disparus"],
    ],
)

doc.add_paragraph()
add_info_box(doc,
    "Consequence : une association peut temporairement avoir PLUS que son quota "
    "mensuel si des commandes etaient en cours au moment du reset.\n"
    "Ce n'est PAS un bug : les bloques sont un engagement anterieur protege.",
    JAUNE_HEX,
)

heading(2, "6.5 Blocage et liberation de points")

para("Blocage (a la demande, REQUESTED) :", bold=True)
bullet("1. Calcul du total_points necessaire")
bullet("2. Debit dans l'ordre : monthly puis welcome puis earned")
bullet("3. Pour chaque poche debitee : *_available -= X, *_blocked += X")
bullet("4. Enregistrement de la ventilation dans order_point_locks")
bullet("5. Ecriture de lignes BLOCK dans le ledger (une par poche touchee)")

doc.add_paragraph()
para("Liberation (a l'annulation) :", bold=True)
bullet("1. Lecture de order_point_locks pour connaitre la ventilation exacte")
bullet("2. Pour chaque poche : *_blocked -= X, *_available += X")
bullet("3. Ecriture de lignes RELEASE dans le ledger (miroir exact des BLOCK)")

doc.add_paragraph()
para("Exemple :", bold=True)
add_table_with_header(doc,
    ["Etape", "monthly_avail", "monthly_blocked",
     "welcome_avail", "welcome_blocked"],
    [
        ["Initial", "500", "0", "15 000", "0"],
        ["BLOCK 800 pts", "0", "500", "14 700", "300"],
        ["RELEASE (annule)", "500", "0", "15 000", "0"],
    ],
)

heading(2, "6.6 Ledger (journal immuable)")

para("Le point_ledger est le journal comptable du systeme. Il enregistre "
     "CHAQUE mouvement de points avec une tracabilite complete.")

para("Proprietes fondamentales :", bold=True)
bullet("APPEND-ONLY : aucune modification ni suppression autorisee (protege par triggers)")
bullet("Atomique : chaque ligne = un mouvement sur UNE poche")
bullet("Snapshot : chaque ligne contient le solde APRES le mouvement")
bullet("Complet : tous les types de mouvements sont traces")

doc.add_paragraph()
add_table_with_header(doc,
    ["Type (entry_type)", "Amount", "Poche", "Description", "order_id"],
    [
        ["WELCOME_CREDIT", "+15 000", "welcome",
         "Credit de bienvenue a l'inscription", "NULL"],
        ["MONTHLY_RESET", "+/- N (delta)", "monthly",
         "Reset mensuel (nouveau quota - ancien)", "NULL"],
        ["BLOCK", "-N", "toute",
         "Sequestre pour commande", "obligatoire"],
        ["RELEASE", "+N", "toute",
         "Liberation (annulation de commande)", "obligatoire"],
        ["SPEND", "-N", "toute",
         "Depense definitive (finalisation)", "obligatoire"],
        ["EARN", "+N", "earned",
         "Gain recu suite a une vente", "obligatoire"],
        ["REFUND", "+N", "toute",
         "Remboursement exceptionnel", "optionnel"],
    ],
)

doc.add_page_break()


# ================================================================
#  9. WORKFLOWS DETAILLES
# ================================================================
heading(1, "7. Workflows detailles")

heading(2, "7.1 Inscription d'une association")
para("Scenario : inscription de l'association 'Les Restos du Coeur', plan solidarity.")

add_flow_table(doc, [
    ("INSERT association",
     "INSERT INTO associations (name, email, plan_id, next_monthly_reset_at)\n"
     "VALUES ('Les Restos', 'r@r.org', 2, NOW() + INTERVAL 1 MONTH);"),
    ("Trigger : creation wallet",
     "INSERT INTO point_wallets (association_id, welcome_available, monthly_available)\n"
     "VALUES (NEW.id, 15000, 1000);"),
    ("Trigger : ledger WELCOME_CREDIT",
     "Ligne : entry_type=WELCOME_CREDIT, pocket=welcome, amount=+15000\n"
     "balance_available_after=15000, balance_blocked_after=0"),
    ("Trigger : ledger MONTHLY_RESET",
     "Ligne : entry_type=MONTHLY_RESET, pocket=monthly, amount=+1000\n"
     "balance_available_after=1000, balance_blocked_after=0"),
])

para("Resultat final du wallet :", bold=True)
add_table_with_header(doc,
    ["Poche", "Available", "Blocked", "Total"],
    [
        ["welcome", "15 000", "0", "15 000"],
        ["monthly", "1 000", "0", "1 000"],
        ["earned", "0", "0", "0"],
        ["TOTAL", "16 000", "0", "16 000"],
    ],
)

heading(2, "7.2 Creation d'une commande (demande a finalisation)")
para("Buyer = Asso #42 (Les Restos). Seller = Asso #87 (Emmaus).\n"
     "Wallet buyer : monthly=1000, welcome=14500, earned=500.\n"
     "Produit : 'Lot vetements' = 1200 pts.")

para("Etape 1 : REQUESTED", bold=True)
add_table_with_header(doc,
    ["Operation", "Detail"],
    [
        ["Verification", "1000 + 14500 + 500 = 16000 >= 1200. OK."],
        ["Debit monthly", "MIN(1000, 1200) = 1000. monthly_blocked += 1000. Reste = 200."],
        ["Debit welcome", "MIN(14500, 200) = 200. welcome_blocked += 200. Reste = 0."],
        ["order_point_locks", "monthly=1000, welcome=200"],
        ["Ledger buyer", "BLOCK monthly -1000 / BLOCK welcome -200"],
    ],
)
doc.add_paragraph()

para("Wallet buyer apres REQUESTED :", bold=True)
add_table_with_header(doc,
    ["Poche", "Available", "Blocked"],
    [
        ["monthly", "0", "1 000"],
        ["welcome", "14 300", "200"],
        ["earned", "500", "0"],
    ],
)
doc.add_paragraph()

para("Etape 2 : ACCEPTED", bold=True)
para("handover_code = 847293 genere et envoye au buyer. Aucun mouvement de points.")

para("Etape 3 : HANDOVER_CONFIRMED_BY_SELLER", bold=True)
para("Le seller saisit le code 847293, verification OK. Aucun mouvement de points.")

para("Etape 4 : RECEIPT_CONFIRMED_BY_BUYER", bold=True)
para("Le buyer confirme reception du lot de vetements. Aucun mouvement de points.")

para("Etape 5 : COMPLETED", bold=True)
add_table_with_header(doc,
    ["Operation", "Detail"],
    [
        ["SPEND buyer (monthly)", "monthly_blocked -= 1000. Ledger : SPEND monthly -1000."],
        ["SPEND buyer (welcome)", "welcome_blocked -= 200. Ledger : SPEND welcome -200."],
        ["EARN seller", "earned_available += 1200. Ledger : EARN earned +1200."],
    ],
)

heading(2, "7.3 Annulation d'une commande")
para("Commande #1001 en statut ACCEPTED (buyer=#42, 1200 pts).\n"
     "order_point_locks : monthly=1000, welcome=200.")

add_flow_table(doc, [
    ("UPDATE statut",
     "SET status = 'CANCELLED_BY_BUYER', cancelled_at = NOW(),\n"
     "status_reason = 'Je n'ai plus besoin du produit'"),
    ("RELEASE monthly",
     "monthly_blocked -= 1000, monthly_available += 1000\n"
     "Ledger : RELEASE monthly +1000"),
    ("RELEASE welcome",
     "welcome_blocked -= 200, welcome_available += 200\n"
     "Ledger : RELEASE welcome +200"),
])

para("Wallet buyer apres annulation (restaure a l'identique) :", bold=True)
add_table_with_header(doc,
    ["Poche", "Available", "Blocked"],
    [
        ["monthly", "1 000", "0"],
        ["welcome", "14 500", "0"],
        ["earned", "500", "0"],
    ],
)

heading(2, "7.4 Reset mensuel")
para("Association #42, plan solidarity (quota = 1000 pts).\n"
     "Date : 2026-03-01. Wallet AVANT : monthly_available=200, monthly_blocked=800.")

add_flow_table(doc, [
    ("SET monthly_available",
     "monthly_available = 1000 (quota du plan)\n"
     "monthly_blocked reste a 800 (protege)"),
    ("Calcul du delta",
     "delta = 1000 - 200 = +800"),
    ("INSERT monthly_reset_log",
     "quota_applied=1000, previous_available=200, previous_blocked=800,\n"
     "new_available=1000, delta=800, next_reset_at=2026-04-01"),
    ("INSERT point_ledger",
     "entry_type=MONTHLY_RESET, pocket=monthly, amount=+800,\n"
     "balance_available_after=1000, balance_blocked_after=800"),
    ("UPDATE association",
     "next_monthly_reset_at = 2026-04-01"),
])

para("Wallet APRES :", bold=True)
add_table_with_header(doc,
    ["Poche", "Available", "Blocked", "Total"],
    [
        ["monthly", "1 000", "800", "1 800"],
    ],
)
para("Le total temporaire de 1800 pts mensuels revient a la normale quand "
     "la commande en cours se finalise (SPEND) ou s'annule (RELEASE).")

heading(2, "7.5 Ouverture et resolution d'un litige")
para("Commande #1001 en statut HANDOVER_CONFIRMED_BY_SELLER.\n"
     "Le buyer conteste : 'produit non conforme, lot incomplet'.")

para("Ouverture du litige :", bold=True)
add_table_with_header(doc,
    ["Action", "Detail"],
    [
        ["UPDATE statut", "SET status = 'DISPUTED', "
         "status_reason = 'Produit non conforme, lot incomplet'"],
        ["Impact sur les points", "Les points restent BLOQUES (sequestres). "
         "Aucun mouvement dans le wallet. Aucune ecriture dans le ledger."],
    ],
)
doc.add_paragraph()

para("Resolution :", bold=True)
add_table_with_header(doc,
    ["Issue", "Statut final", "Impact points"],
    [
        ["En faveur du buyer",
         "CANCELLED_BY_SELLER",
         "RELEASE : points restitues dans les poches d'origine"],
        ["En faveur du seller",
         "COMPLETED",
         "SPEND (buyer) + EARN (seller) : transfert definitif"],
    ],
)

doc.add_page_break()


# ================================================================
#  10. EXEMPLES CONCRETS
# ================================================================
heading(1, "8. Exemples concrets")

heading(2, "8.1 Scenario complet : Les Restos du Coeur")
para("Contexte : L'association 'Les Restos du Coeur' s'inscrit avec le plan "
     "solidarity (1 000 pts/mois).")

para("Etape 0 : Inscription", bold=True)
add_table_with_header(doc,
    ["Poche", "Available", "Blocked", "Total"],
    [
        ["welcome", "15 000", "0", "15 000"],
        ["monthly", "1 000", "0", "1 000"],
        ["earned", "0", "0", "0"],
        ["TOTAL", "16 000", "0", "16 000"],
    ],
)
doc.add_paragraph()

para("Etape 1 : Commande 1 de 800 pts (lot de conserves)", bold=True)
para("Debit : monthly a 1000 >= 800, donc on prend 800 pts entierement de monthly.")
add_table_with_header(doc,
    ["Poche", "Available", "Blocked", "Total"],
    [
        ["welcome", "15 000", "0", "15 000"],
        ["monthly", "200", "800", "1 000"],
        ["earned", "0", "0", "0"],
        ["TOTAL", "15 200", "800", "16 000"],
    ],
)
doc.add_paragraph()
para("Locks : monthly=800")

doc.add_paragraph()
para("Etape 2 : Commande 1 finalisee (COMPLETED)", bold=True)
add_table_with_header(doc,
    ["Poche", "Available", "Blocked", "Total"],
    [
        ["welcome", "15 000", "0", "15 000"],
        ["monthly", "200", "0", "200"],
        ["earned", "0", "0", "0"],
        ["TOTAL", "15 200", "0", "15 200"],
    ],
)

doc.add_paragraph()
para("Etape 3 : Commande 2 de 1 200 pts (mobilier)", bold=True)
para("Debit : monthly=200 (reste), welcome=1 000 (complement)")
add_table_with_header(doc,
    ["Poche", "Available", "Blocked", "Total"],
    [
        ["welcome", "14 000", "1 000", "15 000"],
        ["monthly", "0", "200", "200"],
        ["earned", "0", "0", "0"],
        ["TOTAL", "14 000", "1 200", "15 200"],
    ],
)
doc.add_paragraph()
para("Locks : monthly=200, welcome=1 000")

doc.add_paragraph()
para("Etape 4 : Reset mensuel (quota = 1 000)", bold=True)
para("monthly_available : 0 vers 1 000 (SET). monthly_blocked : 200 (inchange).")
add_table_with_header(doc,
    ["Poche", "Available", "Blocked", "Total"],
    [
        ["welcome", "14 000", "1 000", "15 000"],
        ["monthly", "1 000", "200", "1 200"],
        ["earned", "0", "0", "0"],
        ["TOTAL", "15 000", "1 200", "16 200"],
    ],
)

doc.add_paragraph()
para("Etape 5 : Commande 2 finalisee (COMPLETED)", bold=True)
add_table_with_header(doc,
    ["Poche", "Available", "Blocked", "Total"],
    [
        ["welcome", "14 000", "0", "14 000"],
        ["monthly", "1 000", "0", "1 000"],
        ["earned", "0", "0", "0"],
        ["TOTAL", "15 000", "0", "15 000"],
    ],
)
doc.add_paragraph()
para("Le vendeur qui a recu les 1 200 pts les a dans sa poche earned_available.")

heading(2, "8.2 Scenario d'annulation")
para("L'association 'Emmaus' a commande 600 pts de fournitures.\n"
     "Ventilation du blocage : monthly=400, welcome=200")

add_table_with_header(doc,
    ["Moment", "monthly_avail", "monthly_blocked",
     "welcome_avail", "welcome_blocked"],
    [
        ["Avant commande", "1 000", "0", "15 000", "0"],
        ["Apres REQUESTED", "600", "400", "14 800", "200"],
        ["Apres ANNULATION", "1 000", "0", "15 000", "0"],
    ],
)
doc.add_paragraph()
para("Les points sont restitues dans les poches exactes d'origine "
     "grace a order_point_locks.")

heading(2, "8.3 Scenario de litige")
para("Commande de 500 pts, statut HANDOVER_CONFIRMED_BY_SELLER.\n"
     "Le buyer ouvre un litige : 'produit recu endommage'.")

add_table_with_header(doc,
    ["Moment", "Statut", "Points buyer", "Points seller", "Action"],
    [
        ["Avant litige", "HANDOVER_CONFIRMED", "500 bloques", "-", "-"],
        ["Litige ouvert", "DISPUTED", "500 bloques", "-", "Points geles"],
        ["Resolu en faveur buyer", "CANCELLED_BY_SELLER",
         "500 liberes", "-", "RELEASE"],
        ["OU resolu en faveur seller", "COMPLETED",
         "500 depenses", "+500 earned", "SPEND + EARN"],
    ],
)

doc.add_page_break()


# ================================================================
#  11. CONTRAINTES ET VALIDATIONS
# ================================================================
heading(1, "9. Contraintes et validations")

heading(2, "9.1 Contraintes CHECK : liste exhaustive")

add_table_with_header(doc,
    ["Table", "Contrainte CHECK", "Objectif"],
    [
        ["plans", "monthly_points_quota >= 0", "Quota toujours positif ou nul"],
        ["point_wallets", "welcome_available >= 0", "Pas de solde negatif"],
        ["point_wallets", "welcome_blocked >= 0", "Pas de blocage negatif"],
        ["point_wallets", "monthly_available >= 0", "Pas de solde negatif"],
        ["point_wallets", "monthly_blocked >= 0", "Pas de blocage negatif"],
        ["point_wallets", "earned_available >= 0", "Pas de solde negatif"],
        ["point_wallets", "earned_blocked >= 0", "Pas de blocage negatif"],
        ["products", "price_euros > 0", "Prix toujours positif"],
        ["products", "price_points > 0", "Prix points toujours positif"],
        ["products", "stock >= 0", "Stock jamais negatif"],
        ["products", "accept_euros OR accept_points", "Au moins un mode actif"],
        ["exchange_orders", "quantity > 0", "Quantite positive"],
        ["exchange_orders", "unit_price_points > 0", "Prix unitaire positif"],
        ["exchange_orders", "total_points > 0", "Total positif"],
        ["exchange_orders", "total = qty x unit_price", "Coherence calcul"],
        ["exchange_orders", "buyer_id != seller_id", "Pas d'auto-achat"],
        ["order_point_locks", "amount > 0", "Montant absolu positif"],
        ["point_ledger", "amount != 0", "Mouvement non nul"],
        ["point_ledger", "balance_available_after >= 0", "Solde jamais negatif"],
        ["point_ledger", "balance_blocked_after >= 0", "Blocage jamais negatif"],
        ["monthly_reset_log", "quota_applied >= 0", "Quota positif"],
        ["monthly_reset_log", "new_available = quota_applied", "Coherence SET"],
    ],
)

heading(2, "9.2 Triggers SQL")

para("Trigger 1 : Creation automatique du wallet", bold=True)
add_code_block(doc,
    "CREATE TRIGGER trg_create_wallet_on_association_insert\n"
    "AFTER INSERT ON associations\n"
    "FOR EACH ROW\n"
    "BEGIN\n"
    "  INSERT INTO point_wallets (\n"
    "    association_id, welcome_available, monthly_available\n"
    "  ) VALUES (\n"
    "    NEW.id, 15000,\n"
    "    (SELECT monthly_points_quota\n"
    "     FROM plans WHERE id = NEW.plan_id)\n"
    "  );\n"
    "\n"
    "  INSERT INTO point_ledger (\n"
    "    association_id, entry_type, pocket, amount,\n"
    "    balance_available_after, balance_blocked_after,\n"
    "    description\n"
    "  ) VALUES (\n"
    "    NEW.id, 'WELCOME_CREDIT', 'welcome', 15000,\n"
    "    15000, 0, 'Credit de bienvenue'\n"
    "  );\n"
    "\n"
    "  INSERT INTO point_ledger (\n"
    "    association_id, entry_type, pocket, amount,\n"
    "    balance_available_after, balance_blocked_after,\n"
    "    description\n"
    "  ) VALUES (\n"
    "    NEW.id, 'MONTHLY_RESET', 'monthly',\n"
    "    (SELECT monthly_points_quota\n"
    "     FROM plans WHERE id = NEW.plan_id),\n"
    "    (SELECT monthly_points_quota\n"
    "     FROM plans WHERE id = NEW.plan_id),\n"
    "    0, 'Premier quota mensuel'\n"
    "  );\n"
    "END;"
)

para("Trigger 2 : Protection APPEND-ONLY du ledger", bold=True)
add_code_block(doc,
    "CREATE TRIGGER trg_prevent_ledger_update\n"
    "BEFORE UPDATE ON point_ledger\n"
    "FOR EACH ROW\n"
    "BEGIN\n"
    "  SIGNAL SQLSTATE '45000'\n"
    "  SET MESSAGE_TEXT =\n"
    "    'point_ledger est APPEND-ONLY : UPDATE interdit';\n"
    "END;\n"
    "\n"
    "CREATE TRIGGER trg_prevent_ledger_delete\n"
    "BEFORE DELETE ON point_ledger\n"
    "FOR EACH ROW\n"
    "BEGIN\n"
    "  SIGNAL SQLSTATE '45000'\n"
    "  SET MESSAGE_TEXT =\n"
    "    'point_ledger est APPEND-ONLY : DELETE interdit';\n"
    "END;"
)

heading(2, "9.3 Validations applicatives")
bullet("Verification du solde suffisant avant BLOCK "
       "(monthly + welcome + earned >= total_points)")
bullet("Validation de la transition de statut (voir matrice section 9.4)")
bullet("Verification du handover_code au passage HANDOVER_CONFIRMED")
bullet("Coherence pricing_mode avec accept_euros / accept_points "
       "a chaque mise a jour produit")
bullet("Calcul automatique de price_points = ROUND(price_euros / 3) "
       "a chaque modification")

heading(2, "9.4 Matrice des transitions de statut")

add_table_with_header(doc,
    ["Depuis", "Vers (autorises)"],
    [
        ["REQUESTED",
         "ACCEPTED, CANCELLED_BY_BUYER, CANCELLED_BY_SELLER, EXPIRED"],
        ["ACCEPTED",
         "HANDOVER_CONFIRMED, CANCELLED_BY_BUYER, CANCELLED_BY_SELLER, EXPIRED"],
        ["HANDOVER_CONFIRMED",
         "RECEIPT_CONFIRMED, DISPUTED, CANCELLED_BY_BUYER, CANCELLED_BY_SELLER"],
        ["RECEIPT_CONFIRMED",
         "COMPLETED, DISPUTED"],
        ["DISPUTED",
         "COMPLETED, CANCELLED_BY_BUYER, CANCELLED_BY_SELLER"],
        ["COMPLETED", "(terminal, aucune transition)"],
        ["CANCELLED_BY_BUYER", "(terminal)"],
        ["CANCELLED_BY_SELLER", "(terminal)"],
        ["EXPIRED", "(terminal)"],
    ],
)
doc.add_paragraph()
add_info_box(doc,
    "Toute transition non listee dans cette matrice DOIT etre rejetee "
    "avec une erreur HTTP 400.",
    ROUGE_HEX,
)

doc.add_page_break()


# ================================================================
#  12. INDEXES ET PERFORMANCES
# ================================================================
heading(1, "10. Indexes et performances")

heading(2, "10.1 Liste complete des indexes")

add_table_with_header(doc,
    ["Table", "Colonnes", "Type", "Justification"],
    [
        ["associations", "email", "UNIQUE",
         "Recherche par email, garantie unicite"],
        ["associations", "plan_id", "FK",
         "Jointure plans / associations"],
        ["point_wallets", "association_id", "UNIQUE",
         "Relation 1:1, lookup rapide"],
        ["products", "association_id", "INDEX",
         "Produits par association"],
        ["products", "is_active", "INDEX",
         "Filtrer produits actifs"],
        ["products", "(association_id, is_active)", "COMPOSITE",
         "Catalogue actif d'une asso"],
        ["exchange_orders", "buyer_id", "INDEX",
         "Commandes par acheteur"],
        ["exchange_orders", "seller_id", "INDEX",
         "Commandes par vendeur"],
        ["exchange_orders", "status", "INDEX",
         "Filtrer par statut"],
        ["exchange_orders", "reference", "UNIQUE",
         "Lookup par reference"],
        ["order_point_locks", "(order_id, pocket)", "UNIQUE",
         "Unicite par poche/commande"],
        ["point_ledger", "association_id", "INDEX",
         "Mouvements par asso"],
        ["point_ledger", "order_id", "INDEX",
         "Mouvements par commande"],
        ["point_ledger", "entry_type", "INDEX",
         "Filtrer par type de mouvement"],
        ["point_ledger", "created_at", "INDEX",
         "Tri chronologique"],
        ["point_ledger", "(association_id, created_at)", "COMPOSITE",
         "Historique chrono par asso"],
        ["point_ledger", "(association_id, entry_type)", "COMPOSITE",
         "Filtrer par type pour une asso"],
        ["point_ledger", "(association_id, pocket)", "COMPOSITE",
         "Solde par poche pour une asso"],
        ["monthly_reset_log", "association_id", "INDEX",
         "Resets par asso"],
        ["monthly_reset_log", "reset_at", "INDEX",
         "Tri chronologique des resets"],
    ],
)

heading(2, "10.2 Requetes optimisees par les indexes")

para("Requete 1 : Solde total d'une association", bold=True)
add_code_block(doc,
    "SELECT\n"
    "  (welcome_available + monthly_available\n"
    "   + earned_available) AS total_disponible,\n"
    "  (welcome_blocked + monthly_blocked\n"
    "   + earned_blocked) AS total_bloque\n"
    "FROM point_wallets\n"
    "WHERE association_id = 42;\n"
    "-- Utilise : index UNIQUE sur association_id"
)

para("Requete 2 : Historique des mouvements", bold=True)
add_code_block(doc,
    "SELECT entry_type, pocket, amount,\n"
    "       balance_available_after, created_at\n"
    "FROM point_ledger\n"
    "WHERE association_id = 42\n"
    "ORDER BY created_at DESC\n"
    "LIMIT 50;\n"
    "-- Utilise : index composite (association_id, created_at)"
)

para("Requete 3 : Commandes expirees a traiter (CRON)", bold=True)
add_code_block(doc,
    "SELECT id, buyer_id, total_points\n"
    "FROM exchange_orders\n"
    "WHERE expires_at < NOW()\n"
    "  AND status IN ('REQUESTED', 'ACCEPTED');\n"
    "-- Utilise : index sur status"
)

doc.add_page_break()


# ================================================================
#  13. SECURITE ET INTEGRITE
# ================================================================
heading(1, "11. Securite et integrite")

heading(2, "11.1 Ledger immuable")
bullet("Les triggers trg_prevent_ledger_update et trg_prevent_ledger_delete "
       "empechent toute modification")
bullet("Alternative : REVOKE UPDATE, DELETE ON point_ledger FROM app_user")
bullet("Le ledger sert de source de verite pour tout audit ou reclamation")
bullet("En cas de divergence wallet/ledger, c'est le ledger qui fait foi")

heading(2, "11.2 Transactions ACID")
para("Chaque operation critique doit etre encapsulee dans une transaction :")

add_code_block(doc,
    "BEGIN TRANSACTION;\n"
    "\n"
    "  -- 1. Verifier solde suffisant\n"
    "  --    (SELECT ... FOR UPDATE)\n"
    "  -- 2. Debiter le wallet\n"
    "  --    (UPDATE point_wallets)\n"
    "  -- 3. Creer les point_locks\n"
    "  --    (INSERT order_point_locks)\n"
    "  -- 4. Ecrire dans le ledger\n"
    "  --    (INSERT point_ledger)\n"
    "  -- 5. Creer la commande\n"
    "  --    (INSERT exchange_orders)\n"
    "\n"
    "COMMIT;\n"
    "\n"
    "-- Si erreur a n'importe quelle etape\n"
    "-- ROLLBACK automatique"
)

para("Le SELECT ... FOR UPDATE est essentiel pour eviter les conditions de "
     "course (race conditions) sur le wallet lors de commandes simultanees.")

heading(2, "11.3 Optimistic locking")
para("Les colonnes updated_at sur les tables critiques (point_wallets, "
     "exchange_orders) permettent d'implementer un verrouillage optimiste :")

add_code_block(doc,
    "UPDATE point_wallets\n"
    "SET monthly_available = monthly_available - 500,\n"
    "    monthly_blocked = monthly_blocked + 500,\n"
    "    updated_at = NOW()\n"
    "WHERE association_id = 42\n"
    "  AND updated_at = '2026-02-06 14:30:00';\n"
    "\n"
    "-- Si 0 lignes affectees\n"
    "-- conflit detecte, recommencer"
)

heading(2, "11.4 Permissions DB recommandees")
add_table_with_header(doc,
    ["Role", "Tables", "Droits"],
    [
        ["app_user", "point_ledger",
         "INSERT uniquement (pas UPDATE/DELETE)"],
        ["app_user", "Toutes les autres",
         "SELECT, INSERT, UPDATE"],
        ["admin", "Toutes", "Tous droits"],
        ["readonly", "Toutes",
         "SELECT uniquement (audit, reporting)"],
    ],
)

doc.add_page_break()


# ================================================================
#  14. OPERATIONS ET MAINTENANCE
# ================================================================
heading(1, "12. Operations et maintenance")

heading(2, "12.1 Job CRON : Expiration des commandes")
para("Frequence recommandee : toutes les heures")

add_code_block(doc,
    "-- 1. Identifier les commandes expirees\n"
    "SELECT id, buyer_id, total_points\n"
    "FROM exchange_orders\n"
    "WHERE expires_at < NOW()\n"
    "  AND status IN ('REQUESTED', 'ACCEPTED');\n"
    "\n"
    "-- 2. Pour chaque commande expiree :\n"
    "BEGIN TRANSACTION;\n"
    "  UPDATE exchange_orders\n"
    "  SET status = 'EXPIRED',\n"
    "      cancelled_at = NOW(),\n"
    "      status_reason = 'Expiration automatique';\n"
    "\n"
    "  -- Lire la ventilation\n"
    "  SELECT pocket, amount\n"
    "  FROM order_point_locks\n"
    "  WHERE order_id = :order_id;\n"
    "\n"
    "  -- RELEASE chaque poche\n"
    "  UPDATE point_wallets\n"
    "  SET monthly_available =\n"
    "      monthly_available + :monthly_amount,\n"
    "      monthly_blocked =\n"
    "      monthly_blocked - :monthly_amount,\n"
    "      updated_at = NOW()\n"
    "  WHERE association_id = :buyer_id;\n"
    "\n"
    "  -- Ecrire dans le ledger\n"
    "  INSERT INTO point_ledger (...)\n"
    "  VALUES (...);\n"
    "COMMIT;"
)

heading(2, "12.2 Job CRON : Reset mensuel")
para("Frequence recommandee : quotidien a 00:05")

add_code_block(doc,
    "-- 1. Identifier les assos a reset\n"
    "SELECT a.id, a.plan_id,\n"
    "       p.monthly_points_quota,\n"
    "       w.monthly_available,\n"
    "       w.monthly_blocked\n"
    "FROM associations a\n"
    "JOIN plans p ON p.id = a.plan_id\n"
    "JOIN point_wallets w\n"
    "  ON w.association_id = a.id\n"
    "WHERE a.next_monthly_reset_at <= NOW();\n"
    "\n"
    "-- 2. Pour chaque association :\n"
    "BEGIN TRANSACTION;\n"
    "  UPDATE point_wallets\n"
    "  SET monthly_available = :quota,\n"
    "      updated_at = NOW()\n"
    "  WHERE association_id = :asso_id;\n"
    "\n"
    "  INSERT INTO monthly_reset_log (...)\n"
    "  VALUES (...);\n"
    "\n"
    "  INSERT INTO point_ledger (...)\n"
    "  VALUES (...);\n"
    "\n"
    "  UPDATE associations\n"
    "  SET next_monthly_reset_at =\n"
    "    next_monthly_reset_at + INTERVAL 1 MONTH\n"
    "  WHERE id = :asso_id;\n"
    "COMMIT;"
)

heading(2, "12.3 Requetes d'audit utiles")

para("Verifier la coherence wallet / ledger :", bold=True)
add_code_block(doc,
    "-- Somme des mouvements ledger\n"
    "-- pour la poche welcome de l'asso #42\n"
    "SELECT SUM(amount) AS total_ledger\n"
    "FROM point_ledger\n"
    "WHERE association_id = 42\n"
    "  AND pocket = 'welcome';\n"
    "\n"
    "-- Comparer avec le wallet\n"
    "SELECT (welcome_available + welcome_blocked)\n"
    "  AS total_wallet\n"
    "FROM point_wallets\n"
    "WHERE association_id = 42;\n"
    "\n"
    "-- Les deux valeurs DOIVENT etre egales"
)

para("Lister les commandes bloquees depuis trop longtemps :", bold=True)
add_code_block(doc,
    "SELECT id, reference, buyer_id,\n"
    "       seller_id, status, requested_at,\n"
    "       NOW() - requested_at AS duree\n"
    "FROM exchange_orders\n"
    "WHERE status IN (\n"
    "  'REQUESTED', 'ACCEPTED',\n"
    "  'HANDOVER_CONFIRMED_BY_SELLER'\n"
    ")\n"
    "AND requested_at <\n"
    "    NOW() - INTERVAL 30 DAY\n"
    "ORDER BY requested_at ASC;"
)

heading(2, "12.4 Procedures de depannage")

para("Probleme : wallet desynchronise du ledger", bold=True)
bullet("1. Identifier la divergence avec la requete d'audit ci-dessus")
bullet("2. Recalculer le solde correct a partir du ledger (source de verite)")
bullet("3. Corriger le wallet avec un UPDATE direct (necessite role admin)")
bullet("4. Ajouter une ligne REFUND dans le ledger pour tracer la correction")

para("Probleme : reset mensuel manque", bold=True)
bullet("1. Le CRON rattrape les retards automatiquement "
       "(WHERE next_monthly_reset_at <= NOW())")
bullet("2. Les associations en retard seront traitees au prochain passage")
bullet("3. Verifier dans monthly_reset_log que le reset a ete enregistre")

doc.add_page_break()


# ================================================================
#  15. FAQ TECHNIQUE
# ================================================================
heading(1, "13. FAQ technique")

faq = [
    ("Pourquoi 3 poches et pas un seul solde ?",
     "Trois raisons : (1) le reset mensuel doit remplacer uniquement le "
     "quota mensuel sans toucher aux autres poches ; (2) l'ordre de debit "
     "(monthly, welcome, earned) protege les points gagnes par le travail ; "
     "(3) en cas d'annulation, il faut restituer les points dans les bonnes "
     "poches. Avec un solde unique, impossible de savoir quels points "
     "rembourser."),

    ("Pourquoi un wallet separe de associations ?",
     "Separation des responsabilites : la table associations contient les "
     "donnees d'identite (nom, email, plan), tandis que point_wallets "
     "contient les donnees financieres (soldes). Cela permet d'ajouter "
     "des colonnes au wallet sans alourdir la table principale, et facilite "
     "le verrouillage selectif (SELECT ... FOR UPDATE sur le wallet "
     "uniquement)."),

    ("Pourquoi order_point_locks ?",
     "Sans cette table, en cas d'annulation, on ne saurait pas remettre "
     "les points dans les bonnes poches. Exemple : une commande de 800 pts "
     "a pris 500 de monthly et 300 de welcome. Sans order_point_locks, on "
     "pourrait rembourser 800 en monthly (erreur) ou 800 en earned (pire)."),

    ("Pourquoi balance_*_after dans le ledger ?",
     "Pour pouvoir reconstituer l'etat du wallet a n'importe quel moment "
     "dans le passe sans recalculer tous les mouvements depuis le debut. "
     "C'est un snapshot qui accelere enormement les requetes d'audit et "
     "de support client."),

    ("Comment gerer la concurrence ?",
     "Deux mecanismes complementaires : (1) SELECT ... FOR UPDATE sur le "
     "wallet avant chaque operation de debit/credit (verrouillage pessimiste) ; "
     "(2) verification de updated_at dans les UPDATE (verrouillage optimiste). "
     "L'ensemble dans une transaction ACID."),

    ("Que faire si un reset est rate ?",
     "Le CRON utilise WHERE next_monthly_reset_at <= NOW(), donc un reset "
     "en retard sera rattrape au prochain passage. Le delta sera calcule "
     "correctement (nouveau quota - ancien solde disponible). Verifier dans "
     "monthly_reset_log que l'entree a ete creee."),

    ("Une association peut-elle depasser son quota mensuel ?",
     "Temporairement oui, si des commandes etaient en cours (points bloques) "
     "au moment du reset. Le monthly_blocked survit au reset. Ce n'est pas "
     "un bug, c'est un engagement anterieur protege. Le total revient a la "
     "normale quand les commandes se finalisent ou s'annulent."),

    ("Pourquoi le handover_code est donne au buyer et non au seller ?",
     "Le code sert de preuve de remise physique. Le buyer le connait et le "
     "communique au seller lors de la remise. Si le seller peut saisir le "
     "code, cela prouve que la rencontre a eu lieu. C'est le meme principe "
     "qu'un code PIN de livraison."),
]

for question, answer in faq:
    heading(3, question)
    para(answer)
    doc.add_paragraph()

doc.add_page_break()


# ================================================================
#  16. ANNEXES
# ================================================================
heading(1, "14. Annexes")

heading(2, "14.1 Schema DBML complet")
para("Le schema DBML source est disponible dans le fichier schema.dbml "
     "a la racine du projet. Il constitue la source de verite du modele "
     "de donnees.")

heading(2, "14.2 Script SQL de creation (DDL)")

add_code_block(doc,
    "-- DDL - Systeme d'echange de produits contre points\n"
    "\n"
    "-- Types ENUM\n"
    "CREATE TYPE plan_tier AS ENUM (\n"
    "  'free', 'solidarity', 'pro', 'engaged_plus'\n"
    ");\n"
    "CREATE TYPE product_pricing_mode AS ENUM (\n"
    "  'euros_only', 'points_only', 'both'\n"
    ");\n"
    "CREATE TYPE order_status AS ENUM (\n"
    "  'REQUESTED', 'ACCEPTED',\n"
    "  'HANDOVER_CONFIRMED_BY_SELLER',\n"
    "  'RECEIPT_CONFIRMED_BY_BUYER',\n"
    "  'COMPLETED', 'CANCELLED_BY_BUYER',\n"
    "  'CANCELLED_BY_SELLER',\n"
    "  'EXPIRED', 'DISPUTED'\n"
    ");\n"
    "CREATE TYPE point_pocket AS ENUM (\n"
    "  'monthly', 'welcome', 'earned'\n"
    ");\n"
    "CREATE TYPE ledger_entry_type AS ENUM (\n"
    "  'WELCOME_CREDIT', 'MONTHLY_RESET',\n"
    "  'BLOCK', 'RELEASE', 'SPEND',\n"
    "  'EARN', 'REFUND'\n"
    ");\n"
    "\n"
    "-- Table: plans\n"
    "CREATE TABLE plans (\n"
    "  id                    SERIAL PRIMARY KEY,\n"
    "  tier                  plan_tier NOT NULL UNIQUE,\n"
    "  label                 VARCHAR(100) NOT NULL,\n"
    "  monthly_points_quota  INT NOT NULL\n"
    "    CHECK (monthly_points_quota >= 0),\n"
    "  created_at TIMESTAMP NOT NULL DEFAULT NOW(),\n"
    "  updated_at TIMESTAMP NOT NULL DEFAULT NOW()\n"
    ");\n"
    "\n"
    "-- Table: associations\n"
    "CREATE TABLE associations (\n"
    "  id          SERIAL PRIMARY KEY,\n"
    "  name        VARCHAR(255) NOT NULL,\n"
    "  email       VARCHAR(255) NOT NULL UNIQUE,\n"
    "  plan_id     INT NOT NULL\n"
    "    REFERENCES plans(id),\n"
    "  next_monthly_reset_at TIMESTAMP NOT NULL,\n"
    "  created_at  TIMESTAMP NOT NULL DEFAULT NOW(),\n"
    "  updated_at  TIMESTAMP NOT NULL DEFAULT NOW()\n"
    ");\n"
    "\n"
    "-- Table: point_wallets\n"
    "CREATE TABLE point_wallets (\n"
    "  id                SERIAL PRIMARY KEY,\n"
    "  association_id    INT NOT NULL UNIQUE\n"
    "    REFERENCES associations(id),\n"
    "  welcome_available INT NOT NULL DEFAULT 0\n"
    "    CHECK (welcome_available >= 0),\n"
    "  welcome_blocked   INT NOT NULL DEFAULT 0\n"
    "    CHECK (welcome_blocked >= 0),\n"
    "  monthly_available INT NOT NULL DEFAULT 0\n"
    "    CHECK (monthly_available >= 0),\n"
    "  monthly_blocked   INT NOT NULL DEFAULT 0\n"
    "    CHECK (monthly_blocked >= 0),\n"
    "  earned_available  INT NOT NULL DEFAULT 0\n"
    "    CHECK (earned_available >= 0),\n"
    "  earned_blocked    INT NOT NULL DEFAULT 0\n"
    "    CHECK (earned_blocked >= 0),\n"
    "  created_at TIMESTAMP NOT NULL DEFAULT NOW(),\n"
    "  updated_at TIMESTAMP NOT NULL DEFAULT NOW()\n"
    ");\n"
    "\n"
    "-- Table: products\n"
    "CREATE TABLE products (\n"
    "  id              SERIAL PRIMARY KEY,\n"
    "  association_id  INT NOT NULL\n"
    "    REFERENCES associations(id),\n"
    "  name            VARCHAR(255) NOT NULL,\n"
    "  description     TEXT,\n"
    "  price_euros     DECIMAL(10,2) NOT NULL\n"
    "    CHECK (price_euros > 0),\n"
    "  price_points    INT NOT NULL\n"
    "    CHECK (price_points > 0),\n"
    "  pricing_mode    product_pricing_mode\n"
    "    NOT NULL DEFAULT 'both',\n"
    "  accept_euros    BOOLEAN NOT NULL DEFAULT TRUE,\n"
    "  accept_points   BOOLEAN NOT NULL DEFAULT TRUE,\n"
    "  stock           INT NOT NULL DEFAULT 0\n"
    "    CHECK (stock >= 0),\n"
    "  is_active       BOOLEAN NOT NULL DEFAULT TRUE,\n"
    "  created_at TIMESTAMP NOT NULL DEFAULT NOW(),\n"
    "  updated_at TIMESTAMP NOT NULL DEFAULT NOW(),\n"
    "  CHECK (accept_euros OR accept_points)\n"
    ");\n"
    "CREATE INDEX idx_products_asso_active\n"
    "  ON products (association_id, is_active);\n"
    "\n"
    "-- Table: exchange_orders\n"
    "CREATE TABLE exchange_orders (\n"
    "  id                SERIAL PRIMARY KEY,\n"
    "  reference         VARCHAR(30) NOT NULL UNIQUE,\n"
    "  buyer_id          INT NOT NULL\n"
    "    REFERENCES associations(id),\n"
    "  seller_id         INT NOT NULL\n"
    "    REFERENCES associations(id),\n"
    "  product_id        INT NOT NULL\n"
    "    REFERENCES products(id),\n"
    "  quantity          INT NOT NULL DEFAULT 1\n"
    "    CHECK (quantity > 0),\n"
    "  unit_price_points INT NOT NULL\n"
    "    CHECK (unit_price_points > 0),\n"
    "  total_points      INT NOT NULL\n"
    "    CHECK (total_points > 0),\n"
    "  status            order_status NOT NULL\n"
    "    DEFAULT 'REQUESTED',\n"
    "  handover_code     CHAR(6),\n"
    "  status_reason     TEXT,\n"
    "  requested_at TIMESTAMP NOT NULL DEFAULT NOW(),\n"
    "  accepted_at  TIMESTAMP,\n"
    "  handover_at  TIMESTAMP,\n"
    "  receipt_at   TIMESTAMP,\n"
    "  completed_at TIMESTAMP,\n"
    "  cancelled_at TIMESTAMP,\n"
    "  expires_at   TIMESTAMP,\n"
    "  created_at   TIMESTAMP NOT NULL DEFAULT NOW(),\n"
    "  updated_at   TIMESTAMP NOT NULL DEFAULT NOW(),\n"
    "  CHECK (total_points =\n"
    "         quantity * unit_price_points),\n"
    "  CHECK (buyer_id != seller_id)\n"
    ");\n"
    "CREATE INDEX idx_orders_buyer\n"
    "  ON exchange_orders (buyer_id);\n"
    "CREATE INDEX idx_orders_seller\n"
    "  ON exchange_orders (seller_id);\n"
    "CREATE INDEX idx_orders_status\n"
    "  ON exchange_orders (status);\n"
    "\n"
    "-- Table: order_point_locks\n"
    "CREATE TABLE order_point_locks (\n"
    "  id         SERIAL PRIMARY KEY,\n"
    "  order_id   INT NOT NULL\n"
    "    REFERENCES exchange_orders(id),\n"
    "  pocket     point_pocket NOT NULL,\n"
    "  amount     INT NOT NULL CHECK (amount > 0),\n"
    "  created_at TIMESTAMP NOT NULL DEFAULT NOW(),\n"
    "  UNIQUE (order_id, pocket)\n"
    ");\n"
    "\n"
    "-- Table: point_ledger\n"
    "CREATE TABLE point_ledger (\n"
    "  id          SERIAL PRIMARY KEY,\n"
    "  association_id INT NOT NULL\n"
    "    REFERENCES associations(id),\n"
    "  order_id    INT\n"
    "    REFERENCES exchange_orders(id),\n"
    "  entry_type  ledger_entry_type NOT NULL,\n"
    "  pocket      point_pocket NOT NULL,\n"
    "  amount      INT NOT NULL\n"
    "    CHECK (amount != 0),\n"
    "  balance_available_after INT NOT NULL\n"
    "    CHECK (balance_available_after >= 0),\n"
    "  balance_blocked_after   INT NOT NULL\n"
    "    CHECK (balance_blocked_after >= 0),\n"
    "  description VARCHAR(500),\n"
    "  created_at  TIMESTAMP NOT NULL DEFAULT NOW()\n"
    ");\n"
    "CREATE INDEX idx_ledger_asso\n"
    "  ON point_ledger (association_id);\n"
    "CREATE INDEX idx_ledger_order\n"
    "  ON point_ledger (order_id);\n"
    "CREATE INDEX idx_ledger_type\n"
    "  ON point_ledger (entry_type);\n"
    "CREATE INDEX idx_ledger_created\n"
    "  ON point_ledger (created_at);\n"
    "CREATE INDEX idx_ledger_asso_date\n"
    "  ON point_ledger (association_id, created_at);\n"
    "CREATE INDEX idx_ledger_asso_type\n"
    "  ON point_ledger (association_id, entry_type);\n"
    "CREATE INDEX idx_ledger_asso_pocket\n"
    "  ON point_ledger (association_id, pocket);\n"
    "\n"
    "-- Table: monthly_reset_log\n"
    "CREATE TABLE monthly_reset_log (\n"
    "  id                 SERIAL PRIMARY KEY,\n"
    "  association_id     INT NOT NULL\n"
    "    REFERENCES associations(id),\n"
    "  plan_id            INT NOT NULL\n"
    "    REFERENCES plans(id),\n"
    "  quota_applied      INT NOT NULL\n"
    "    CHECK (quota_applied >= 0),\n"
    "  previous_available INT NOT NULL\n"
    "    CHECK (previous_available >= 0),\n"
    "  previous_blocked   INT NOT NULL\n"
    "    CHECK (previous_blocked >= 0),\n"
    "  new_available      INT NOT NULL\n"
    "    CHECK (new_available >= 0),\n"
    "  delta              INT NOT NULL,\n"
    "  reset_at     TIMESTAMP NOT NULL DEFAULT NOW(),\n"
    "  next_reset_at TIMESTAMP NOT NULL,\n"
    "  CHECK (new_available = quota_applied)\n"
    ");\n"
    "CREATE INDEX idx_reset_asso\n"
    "  ON monthly_reset_log (association_id);\n"
    "CREATE INDEX idx_reset_date\n"
    "  ON monthly_reset_log (reset_at);"
)

heading(2, "14.3 Script d'insertion de donnees de test")

add_code_block(doc,
    "-- Donnees de test\n"
    "\n"
    "-- Plans\n"
    "INSERT INTO plans\n"
    "  (tier, label, monthly_points_quota)\n"
    "VALUES\n"
    "  ('free', 'Plan Gratuit', 500),\n"
    "  ('solidarity', 'Plan Solidarite', 1000),\n"
    "  ('pro', 'Plan Professionnel', 3000),\n"
    "  ('engaged_plus', 'Plan Engage+', 5000);\n"
    "\n"
    "-- Associations\n"
    "-- (le trigger cree auto les wallets)\n"
    "INSERT INTO associations\n"
    "  (name, email, plan_id,\n"
    "   next_monthly_reset_at)\n"
    "VALUES\n"
    "  ('Les Restos du Coeur',\n"
    "   'contact@restos.org', 2,\n"
    "   '2026-03-01 00:00:00'),\n"
    "  ('Emmaus',\n"
    "   'contact@emmaus.org', 3,\n"
    "   '2026-03-01 00:00:00'),\n"
    "  ('Secours Populaire',\n"
    "   'contact@secours.org', 1,\n"
    "   '2026-03-01 00:00:00'),\n"
    "  ('Croix-Rouge',\n"
    "   'contact@croixrouge.org', 4,\n"
    "   '2026-03-01 00:00:00');\n"
    "\n"
    "-- Produits\n"
    "INSERT INTO products\n"
    "  (association_id, name, description,\n"
    "   price_euros, price_points,\n"
    "   pricing_mode, accept_euros,\n"
    "   accept_points, stock)\n"
    "VALUES\n"
    "  (1, 'Lot de conserves',\n"
    "   '12 boites variees',\n"
    "   30.00, 10, 'both',\n"
    "   TRUE, TRUE, 100),\n"
    "  (2, 'Lot vetements hiver',\n"
    "   '10 manteaux adulte',\n"
    "   120.00, 40, 'points_only',\n"
    "   FALSE, TRUE, 25),\n"
    "  (3, 'Kit hygiene',\n"
    "   'Gel douche, dentifrice',\n"
    "   15.00, 5, 'both',\n"
    "   TRUE, TRUE, 200),\n"
    "  (4, 'Lot fournitures sco.',\n"
    "   'Cahiers, stylos, etc.',\n"
    "   45.00, 15, 'euros_only',\n"
    "   TRUE, FALSE, 50);"
)

heading(2, "14.4 Glossaire")

add_table_with_header(doc,
    ["Terme", "Definition"],
    [
        ["Association", "Organisation inscrite sur la plateforme, disposant d'un compte de points"],
        ["Buyer (acheteur)", "Association qui demande un produit et paie en points"],
        ["Seller (vendeur)", "Association qui propose un produit et recoit des points"],
        ["Wallet (portefeuille)", "Compte de points d'une association, divise en 3 poches"],
        ["Poche (pocket)", "Subdivision du wallet : monthly, welcome, ou earned"],
        ["Points disponibles", "Points utilisables pour de nouvelles commandes"],
        ["Points bloques", "Points sequestres pour des commandes en cours"],
        ["Sequestre (escrow)", "Mise en attente des points le temps qu'une commande se finalise"],
        ["Ledger (journal)", "Journal immuable de tous les mouvements de points"],
        ["BLOCK", "Operation de sequestre des points (demande de commande)"],
        ["RELEASE", "Liberation des points sequestres (annulation de commande)"],
        ["SPEND", "Depense definitive des points (commande finalisee)"],
        ["EARN", "Gain de points suite a une vente finalisee"],
        ["Reset mensuel", "Remplacement du quota de points mensuels (SET, pas ADD)"],
        ["Handover code", "Code a 6 chiffres de confirmation de remise de produit"],
        ["DISPUTED (litige)", "Statut d'une commande contestee en cours de resolution"],
        ["APPEND-ONLY", "Propriete d'une table ou seuls les INSERT sont autorises"],
        ["CRON", "Job planifie execute a intervalles reguliers (expiration, reset)"],
        ["3NF", "Troisieme forme normale, standard de normalisation de base de donnees"],
        ["DDL", "Data Definition Language, instructions SQL de creation de structure"],
        ["FK", "Foreign Key, cle etrangere assurant l'integrite referentielle"],
        ["PK", "Primary Key, cle primaire identifiant de maniere unique chaque ligne"],
    ],
)

# -- Derniere page --
doc.add_page_break()
for _ in range(8):
    doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("_" * 40)
run.font.color.rgb = BLEU_MOYEN

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("Fin du document")
run.font.size = Pt(16)
run.font.bold = True
run.font.color.rgb = BLEU_FONCE

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("Version 1.0 - 6 fevrier 2026")
run.font.size = Pt(12)
run.font.color.rgb = GRIS_MOYEN

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("Auteur : Aurel AYOYIDE")
run.font.size = Pt(12)
run.font.color.rgb = GRIS_MOYEN

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("_" * 40)
run.font.color.rgb = BLEU_MOYEN


# ================================================================
#  SAUVEGARDE
# ================================================================
output_path = "/home/aurel/Rendu/pointdechangesysteme/Dossier_Conception_Systeme_Points.docx"
doc.save(output_path)
print(f"Document genere avec succes : {output_path}")
