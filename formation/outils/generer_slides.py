#!/usr/bin/env python3
"""Génère les diaporamas du kit de formation.

- formation/module-1/slides-module-1.pptx
- formation/module-2/slides-module-2.pptx

Usage : formation/outils/generer_slides.py   (depuis la racine du dépôt)
"""

from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

# ---------------------------------------------------------------- palette ---
NAVY = RGBColor(0x1F, 0x38, 0x64)
BLUE = RGBColor(0x2E, 0x75, 0xB6)
LIGHT = RGBColor(0xD9, 0xE2, 0xF3)
PALE = RGBColor(0xF2, 0xF5, 0xFB)
ORANGE = RGBColor(0xED, 0x7D, 0x31)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
GREY = RGBColor(0x59, 0x59, 0x59)
GREEN = RGBColor(0x54, 0x8A, 0x35)
RED = RGBColor(0xC0, 0x00, 0x00)
AMBER = RGBColor(0xBF, 0x8F, 0x00)

ROOT = Path(__file__).resolve().parents[2]
SW, SH = Inches(13.333), Inches(7.5)

FOOTER_1 = "Module 1 · Gestion administrative, comptable et financière simplifiée"
FOOTER_2 = "Module 2 · Gestion budgétaire, suivi et planification"


# --------------------------------------------------------------- helpers ----
def new_slide(prs):
    return prs.slides.add_slide(prs.slide_layouts[6])


def rect(slide, x, y, w, h, fill, line=None, rounded=False):
    shape = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    sp = slide.shapes.add_shape(shape, x, y, w, h)
    sp.fill.solid()
    sp.fill.fore_color.rgb = fill
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = line
        sp.line.width = Pt(1)
    sp.shadow.inherit = False
    if rounded:
        try:
            sp.adjustments[0] = 0.08
        except (IndexError, ValueError):
            pass
    return sp


def textbox(slide, x, y, w, h, anchor=MSO_ANCHOR.TOP):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = Inches(0.05)
    tf.margin_top = tf.margin_bottom = Inches(0.02)
    return tf


def write(tf, paragraphs, default_size=16, default_color=GREY, space_after=6):
    """paragraphs : liste de (texte, niveau, taille, gras, couleur) ou sous-ensembles partiels."""
    first = True
    for spec in paragraphs:
        text = spec[0]
        level = spec[1] if len(spec) > 1 else 0
        size = spec[2] if len(spec) > 2 and spec[2] else default_size
        bold = spec[3] if len(spec) > 3 else False
        color = spec[4] if len(spec) > 4 and spec[4] else default_color
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.level = level
        p.space_after = Pt(space_after)
        p.line_spacing = 1.05
        run = p.add_run()
        if not text:
            prefix = ""
        elif text.startswith(("• ", "– ")):
            prefix = ""
        elif len(text) > 1 and text[0].isdigit() and text[1] in ".)":
            prefix = ""  # déjà numérotée
        else:
            prefix = "• " if level == 0 else "– "
        run.text = prefix + text
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.color.rgb = color
        run.font.name = "Calibri"
    return tf


def header(slide, title, subtitle=None, accent=ORANGE):
    rect(slide, 0, 0, SW, Inches(1.02), NAVY)
    rect(slide, 0, Inches(1.02), SW, Inches(0.06), accent)
    tf = textbox(slide, Inches(0.45), Inches(0.12), Inches(12.4), Inches(0.8),
                 anchor=MSO_ANCHOR.MIDDLE)
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = title
    r.font.size = Pt(27)
    r.font.bold = True
    r.font.color.rgb = WHITE
    r.font.name = "Calibri"
    if subtitle:
        p2 = p.add_run()
        p2.text = "   ·  " + subtitle
        p2.font.size = Pt(14)
        p2.font.color.rgb = LIGHT
        p2.font.name = "Calibri"


def footer(slide, module, num):
    tf = textbox(slide, Inches(0.45), Inches(7.05), Inches(10.5), Inches(0.35))
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = module
    r.font.size = Pt(10)
    r.font.color.rgb = GREY
    r.font.name = "Calibri"
    tf2 = textbox(slide, Inches(12.4), Inches(7.05), Inches(0.6), Inches(0.35))
    p2 = tf2.paragraphs[0]
    p2.alignment = PP_ALIGN.RIGHT
    r2 = p2.add_run()
    r2.text = str(num)
    r2.font.size = Pt(11)
    r2.font.bold = True
    r2.font.color.rgb = NAVY
    r2.font.name = "Calibri"


def bullets_slide(prs, module, num, title, items, message=None, subtitle=None,
                  body_top=1.4, body_height=4.9, size=16):
    slide = new_slide(prs)
    header(slide, title, subtitle)
    tf = textbox(slide, Inches(0.55), Inches(body_top), Inches(12.3), Inches(body_height))
    specs = []
    for it in items:
        if isinstance(it, str):
            specs.append((it, 0, size, False, GREY))
        else:
            specs.append(tuple(it))
    write(tf, specs, default_size=size, space_after=9)
    if message:
        callout(slide, message, y=Inches(6.25))
    footer(slide, module, num)
    return slide


def callout(slide, text, y=Inches(6.25), x=Inches(0.55), w=Inches(12.3), h=Inches(0.62),
            fill=LIGHT, edge=ORANGE, size=14):
    rect(slide, x, y, w, h, fill)
    rect(slide, x, y, Inches(0.09), h, edge)
    tf = textbox(slide, x + Inches(0.2), y, w - Inches(0.3), h, anchor=MSO_ANCHOR.MIDDLE)
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = text
    r.font.size = Pt(size)
    r.font.bold = True
    r.font.color.rgb = NAVY
    r.font.name = "Calibri"


def cards_slide(prs, module, num, title, cards, message=None, subtitle=None, top=1.45):
    """cards : liste de (titre, [lignes], couleur_bande)."""
    slide = new_slide(prs)
    header(slide, title, subtitle)
    n = len(cards)
    gap = Inches(0.3)
    total_w = Inches(12.3)
    card_w = int((total_w - gap * (n - 1)) / n)
    left = Inches(0.55)
    height = Inches(3.9) if not message else Inches(3.7)
    for i, (ctitle, lines, color) in enumerate(cards):
        x = left + i * (card_w + int(gap))
        rect(slide, x, Inches(top), card_w, height, PALE, line=LIGHT, rounded=True)
        rect(slide, x, Inches(top), card_w, Inches(0.5), color, rounded=True)
        tf = textbox(slide, x + Inches(0.15), Inches(top) + Inches(0.03),
                     card_w - Inches(0.3), Inches(0.45), anchor=MSO_ANCHOR.MIDDLE)
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = ctitle
        r.font.size = Pt(15)
        r.font.bold = True
        r.font.color.rgb = WHITE
        r.font.name = "Calibri"
        tf2 = textbox(slide, x + Inches(0.18), Inches(top) + Inches(0.62),
                      card_w - Inches(0.36), height - Inches(0.7))
        write(tf2, [(ln, 0, 13, False, GREY) for ln in lines], space_after=7)
    if message:
        callout(slide, message, y=Inches(6.25))
    footer(slide, module, num)
    return slide


def table_slide(prs, module, num, title, headers, rows, col_widths=None, message=None,
                subtitle=None, top=1.5, font_size=13, row_height=0.42, header_height=0.45):
    slide = new_slide(prs)
    header(slide, title, subtitle)
    n_rows, n_cols = len(rows) + 1, len(headers)
    width = Inches(12.3)
    height = Inches(header_height + row_height * len(rows))
    shape = slide.shapes.add_table(n_rows, n_cols, Inches(0.55), Inches(top), width, height)
    tbl = shape.table
    if col_widths:
        total = sum(col_widths)
        for i, cw in enumerate(col_widths):
            tbl.columns[i].width = int(Inches(12.3) * cw / total)
    tbl.rows[0].height = Inches(header_height)
    for j, htext in enumerate(headers):
        cell = tbl.cell(0, j)
        cell.text = htext
        cell.fill.solid()
        cell.fill.fore_color.rgb = NAVY
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = cell.margin_right = Inches(0.08)
        for p in cell.text_frame.paragraphs:
            p.alignment = PP_ALIGN.CENTER
            for r in p.runs:
                r.font.size = Pt(font_size + 1)
                r.font.bold = True
                r.font.color.rgb = WHITE
                r.font.name = "Calibri"
    for i, row in enumerate(rows, start=1):
        tbl.rows[i].height = Inches(row_height)
        for j, val in enumerate(row):
            cell = tbl.cell(i, j)
            cell.text = str(val)
            cell.fill.solid()
            cell.fill.fore_color.rgb = WHITE if i % 2 else PALE
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = cell.margin_right = Inches(0.08)
            cell.margin_top = cell.margin_bottom = Inches(0.02)
            for p in cell.text_frame.paragraphs:
                p.alignment = PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER
                for r in p.runs:
                    r.font.size = Pt(font_size)
                    r.font.color.rgb = GREY
                    r.font.name = "Calibri"
                    if j == 0:
                        r.font.bold = True
                        r.font.color.rgb = NAVY
    if message:
        y = Inches(top) + height + Inches(0.25)
        callout(slide, message, y=y, h=Inches(0.6))
    footer(slide, module, num)
    return slide


def activity_slide(prs, module, num, title, duration, consignes, livrable, subtitle=None):
    slide = new_slide(prs)
    header(slide, title, subtitle, accent=ORANGE)
    # bandeau durée
    badge = rect(slide, Inches(0.55), Inches(1.45), Inches(2.2), Inches(0.62), ORANGE, rounded=True)
    tf = badge.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = f"Durée : {duration}"
    r.font.size = Pt(18)
    r.font.bold = True
    r.font.color.rgb = WHITE
    r.font.name = "Calibri"
    tf2 = textbox(slide, Inches(0.55), Inches(2.3), Inches(12.3), Inches(3.4))
    specs = [("Consigne", 0, 17, True, NAVY)]
    for i, c in enumerate(consignes, start=1):
        specs.append((f"{i}. {c}", 0, 15, False, GREY))
    write(tf2, specs, space_after=10)
    callout(slide, f"Livrable : {livrable}", y=Inches(6.0), fill=LIGHT, edge=ORANGE, h=Inches(0.7))
    footer(slide, module, num)
    return slide


def title_slide(prs, kicker, title, meta, bullets_list):
    slide = new_slide(prs)
    rect(slide, 0, 0, SW, SH, NAVY)
    rect(slide, 0, Inches(1.5), SW, Inches(0.07), ORANGE)
    tf = textbox(slide, Inches(0.9), Inches(0.55), Inches(11.5), Inches(0.9))
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = kicker
    r.font.size = Pt(20)
    r.font.bold = True
    r.font.color.rgb = ORANGE
    r.font.name = "Calibri"
    tf2 = textbox(slide, Inches(0.9), Inches(1.85), Inches(11.6), Inches(1.9))
    for i, line in enumerate(title.split("\n")):
        p2 = tf2.paragraphs[0] if i == 0 else tf2.add_paragraph()
        p2.space_after = Pt(0)
        r2 = p2.add_run()
        r2.text = line
        r2.font.size = Pt(40)
        r2.font.bold = True
        r2.font.color.rgb = WHITE
        r2.font.name = "Calibri"
    tf3 = textbox(slide, Inches(0.9), Inches(3.7), Inches(11.6), Inches(0.5))
    p3 = tf3.paragraphs[0]
    r3 = p3.add_run()
    r3.text = meta
    r3.font.size = Pt(17)
    r3.font.color.rgb = LIGHT
    r3.font.name = "Calibri"
    tf4 = textbox(slide, Inches(0.9), Inches(4.5), Inches(11.6), Inches(2.3))
    write(tf4, [(b, 0, 15, False, LIGHT) for b in bullets_list], space_after=8)
    return slide


# ============================================================ MODULE 1 ======
def build_module1():
    prs = Presentation()
    prs.slide_width, prs.slide_height = SW, SH
    M = FOOTER_1

    title_slide(
        prs, "MODULE 1 · JOUR 1 · 1 H 30",
        "Gestion administrative, comptable\net financière simplifiée",
        "Objectif : maîtriser les documents de l'entreprise et organiser la gestion courante",
        ["Classement des pièces  ·  Classification des charges  ·  Trésorerie  ·  Créances clients",
         "Public : comptables et gestionnaires  —  Méthode : apports courts + 4 activités Excel"])

    # 2 — objectifs
    bullets_slide(prs, M, 2, "Objectifs de la séance", [
        ("1. Identifier et classer les pièces administratives, comptables et justificatives", 0, 17, True, NAVY),
        ("selon une nomenclature de référence.", 1, 15),
        ("2. Catégoriser les charges (nature, destination, régularité)", 0, 17, True, NAVY),
        ("et en justifier le traitement.", 1, 15),
        ("3. Tenir un journal de trésorerie et bâtir un prévisionnel à 3 mois sur Excel", 0, 17, True, NAVY),
        ("4. Produire une balance âgée des créances et un plan de relance gradué", 0, 17, True, NAVY),
        ("À la fin : 4 outils concrets repartent avec vous, prêts à l'emploi.", 0, 15, True, ORANGE),
    ], message="Contrat pédagogique : 1 h 30, 4 blocs de 20 min, pause de 5 min, aucun jargon inutile.")

    # 3 — déroulé
    table_slide(prs, M, 3, "Déroulé de la séance",
                ["Horaire", "Bloc", "Durée", "Méthode"],
                [["00:00 – 00:05", "Ouverture & objectifs", "5 min", "Prise de contact"],
                 ["00:05 – 00:25", "Documents & classement des pièces", "20 min", "Apport + tri de pièces"],
                 ["00:25 – 00:45", "Classification des charges", "20 min", "Apport + exercice"],
                 ["00:45 – 00:50", "Pause", "5 min", "—"],
                 ["00:50 – 01:10", "Gestion de la trésorerie", "20 min", "Démo Excel + exercice"],
                 ["01:10 – 01:25", "Créances clients & paiements", "15 min", "Apport + étude de cas"],
                 ["01:25 – 01:30", "Synthèse & évaluation", "5 min", "Questionnaire"]],
                col_widths=[2.2, 4.6, 1.4, 3.2], font_size=13, row_height=0.5,
                message="4 activités · 4 outils à emporter · 1 questionnaire de 5 questions en fin de module.")

    # 4 — documents
    cards_slide(prs, M, 4, "Les documents de l'entreprise : 3 familles", [
        ("Pièces administratives", [
            "Contrats, attestations, décisions",
            "Règlements, statuts, agréments",
            "Correspondance, organigramme",
            "→ Aucune écriture comptable",
        ], BLUE),
        ("Pièces comptables", [
            "Factures, notes de frais",
            "Bulletins de paie, relevés bancaires",
            "Journaux, balances, liasses",
            "→ Support d'écriture en comptabilité",
        ], NAVY),
        ("Pièces justificatives", [
            "Bons de commande / livraison",
            "PV de réception, bons de service",
            "Règlements, virements, quittances",
            "→ Apportent la PREUVE de l'opération",
        ], ORANGE),
    ], message="Règle clé : toute pièce comptable est justificative — l'inverse n'est PAS vrai.")

    # 5 — 5 règles
    bullets_slide(prs, M, 5, "Le classement : 5 règles d'or", [
        ("1. Numéroter chaque pièce à réception (date + n° séquentiel) :", 0, 17, True, NAVY),
        ("aucune pièce sans cote = aucune pièce perdue.", 1, 15),
        ("2. Classer chronologiquement par période (mois / trimestre)", 0, 17, True, NAVY),
        ("3. Un dossier = un fournisseur OU un client (pas de mélange)", 0, 17, True, NAVY),
        ("4. Appliquer UNE nomenclature unique, connue de tous les services", 0, 17, True, NAVY),
        ("5. Archiver : 6 ans minimum pour les pièces comptables,", 0, 17, True, NAVY),
        ("10 ans pour les liasses fiscales — et ne jamais jeter sans avis.", 1, 15),
    ], message="Le classement se fait À RÉCEPTION, pas « quand on aura le temps » : c'est la règle qui évite le chaos.")

    # 6 — nomenclature
    table_slide(prs, M, 6, "Une nomenclature simple et stable",
                ["Dossier", "Contenu type", "Exemples"],
                [["01 Juridique", "Statuts, contrats, attestations", "Contrat client, assurance, Kbis"],
                 ["02 Social", "Dossiers du personnel", "Paie, contrats, CV, formations"],
                 ["03 Fournisseurs", "Dossiers d'achat par fournisseur", "Factures, commandes, livraisons"],
                 ["04 Clients", "Dossiers de vente par client", "Factures, encaissements, relances"],
                 ["05 Banque & fiscal", "Flux bancaires et déclarations", "Relevés, TVA, CIP, attestations"],
                 ["06 Locaux & matériel", "Loyers, entretien, immobilisations", "Quittances, maintenance, PV"]],
                col_widths=[2.6, 4.6, 5.1], font_size=13, row_height=0.48,
                message="Astuce : une arborescence datée — 04 Clients/2026/Wend-Kuuni/ — se retrouve en 10 secondes.")

    # 7 — activité 1
    activity_slide(prs, M, 7, "Activité 1 — À vous de trier", "10 min", [
        "En sous-groupes de 3 à 4 : trier les 10 pièces du jeu dans les 3 familles "
        "(administrative / comptable / justificative).",
        "Proposer ensuite une arborescence de rangement en vous appuyant sur la nomenclature (diapo 6).",
        "Chaque sous-groupement justifie 2 choix devant le groupe.",
    ], "10 pièces classées + 1 arborescence validée en plénière — feuille « Exercice 1 » du classeur.",
        subtitle="en sous-groupes")

    # 8 — 3 grilles
    cards_slide(prs, M, 8, "Classer les charges : 3 grilles complémentaires", [
        ("Par NATURE", [
            "OÙ VA la charge dans le résultat ?",
            "Exploitation / Financière / Exceptionnelle",
            "Usage : compte de résultat,",
            "commentaire de l'assemblée",
        ], NAVY),
        ("Par DESTINATION", [
            "QUEL centre en profite ?",
            "Production / Stocks / Vente / Générales",
            "Usage : suivi par produit ou chantier,",
            "calcul des marges",
        ], BLUE),
        ("Par RÉGULARITÉ", [
            "COMBIEN de fois, à quel rythme ?",
            "Fixes / Variables · Périodiques / Différées",
            "Usage : prévision, budgétisation,",
            "analyse du seuil de rentabilité",
        ], ORANGE),
    ], message="Une même charge change de destination selon le centre qui en profite — pas selon son montant.")

    # 9 — nature
    table_slide(prs, M, 9, "Grille par nature — où va la charge au résultat",
                ["Nature", "Définition", "Exemples"],
                [["Exploitation", "Rattachée à l'activité courante", "Salaires, achats, loyer, carburant"],
                 ["Financière", "Conséquence du financement", "Intérêts d'emprunt, frais bancaires"],
                 ["Exceptionnelle", "Fait non courant, hors activité", "Amende, pénalité, cession d'actif"],
                 ["Hors exploitation", "Résultat de participation", "Dividendes, résultat de filiale"]],
                col_widths=[2.6, 4.7, 5.0], font_size=13, row_height=0.52,
                message="Test express : « cet arrêté-t-il si l'entreprise avait 100 clients de plus ? » "
                        "→ OUI = exploitation.")

    # 10 — destination
    table_slide(prs, M, 10, "Grille par destination — qui consomme ?",
                ["Destination", "Question posée", "Exemples"],
                [["Production", "Service, chantier, produit livré", "Salaires ouvriers, matériaux, engins"],
                 ["Stocks", "Mise en réserve avant production", "Achats non encore consommés"],
                 ["Vente", "Soutien de la commercialisation", "Publicité, commissions, transport client"],
                 ["Générales", "Fonctionnement global", "Loyer bureau, honoraires, assurances"]],
                col_widths=[2.6, 4.7, 5.0], font_size=13, row_height=0.52,
                message="Exemple type : le loyer du bureau = GÉNÉRALES ; le loyer de l'entrepôt de production = PRODUCTION.")

    # 11 — activité 2
    activity_slide(prs, M, 11, "Activité 2 — Classez 12 charges", "10 min", [
        "Seul, sur la feuille « Exercice 2 » du classeur : renseigner NATURE et DESTINATION "
        "pour les 12 charges (listes déroulantes).",
        "Totaliser la colonne « Montant » et vérifier le contrôle proposé.",
        "Correction collective en plénière : on justifie chaque choix, pas seulement le résultat.",
    ], "12 charges classées — feuille « Exercice 2 » (corrigé en annexe du classeur).",
        subtitle="individuel puis corrigé")

    # 12 — trésorerie pourquoi
    bullets_slide(prs, M, 12, "La trésorerie : piloter, pas subir", [
        ("Le résultat dit si l'entreprise GAGNE — la trésorerie dit si elle SURVIT.", 0, 18, True, NAVY),
        ("Objectifs de la gestion de trésorerie :", 0, 17, True, NAVY),
        ("Anticiper les tensions (salaires, achats, échéances bancaires) avant qu'elles arrivent", 1, 15),
        ("Maintenir un solde minimum de sécurité", 1, 15),
        ("Faire travailler l'argent dormant (délais clients/fournisseurs maîtrisés)", 1, 15),
        ("Outils du module : le JOURNAL de trésorerie (constat) ", 0, 17, True, NAVY),
        ("et le PRÉVISIONNEL à 3 mois (anticipation).", 1, 15),
        ("Une entreprise bénéficiaire peut faire faillite : c'est un problème de trésorerie, "
         "pas de résultat.", 0, 15, True, ORANGE),
    ], message="Rythme conseillé : journal tenu chaque semaine, prévisionnel relancé chaque mois.")

    # 13 — journal
    table_slide(prs, M, 13, "Le journal de trésorerie",
                ["Date", "Libellé", "Encaissements", "Décaissements", "Solde"],
                [["01/03", "Solde initial", "—", "—", "1 500 000"],
                 ["02/03", "Encaissement client N°1", "1 800 000", "—", "3 300 000"],
                 ["05/03", "Paiement fournisseur", "—", "1 200 000", "2 100 000"],
                 ["10/03", "Paiement salaires", "—", "1 900 000", "200 000"],
                 ["15/03", "Encaissement client N°2", "600 000", "—", "800 000"]],
                col_widths=[1.4, 4.6, 2.3, 2.3, 2.0], font_size=13, row_height=0.46,
                message="Une ligne = un flux réel avec sa pièce justificative. Solde = solde précédent + encaissements − décaissements.")

    # 14 — prévisionnel
    bullets_slide(prs, M, 14, "Le prévisionnel de trésorerie à 3 mois", [
        ("Principe : on ne reporte pas le résultat, on décale les FLUX réels.", 0, 17, True, NAVY),
        ("1. Lister les encaissements clients attendus + leur date de règlement réelle", 0, 16, False, GREY),
        ("2. Lister les décaissements (fournisseurs, salaires, charges, échéances) + leurs dates", 0, 16),
        ("3. Décaler chaque flux selon les délais usuels (clients 30–60 j, fournisseurs 30 j)", 0, 16),
        ("4. Additionner mois par mois → solde projeté", 0, 16),
        ("5. Placer un SEUIL minimum de trésorerie → tout mois sous le seuil = alerte", 0, 16, True, NAVY),
        ("6. Écrire les actions correctives à côté de chaque mois en alerte", 0, 16),
    ], message="Format simple : Excel, 6 colonnes, 3 mois glissants — relancé le 1er de chaque mois.")

    # 15 — activité 3
    activity_slide(prs, M, 15, "Activité 3 — Complétez le journal", "10 min", [
        "Feuille « Exercice 3 » : calculer le solde après chaque opération (cellules jaunes).",
        "Repérer les dates où le solde passe sous le seuil de 500 000 FCFA.",
        "Répondre aux 3 questions : date de tension, solde minimal, décision à prendre.",
    ], "Journal complet + 3 réponses — correction collective, décision discutée en plénière.",
        subtitle="individuel puis corrigé")

    # 16 — balance âgée
    table_slide(prs, M, 16, "Les créances clients : la balance âgée",
                ["Tranche", "Signification", "Action type"],
                [["Non échue", "Délai client encore courant", "Surveiller à l'échéance"],
                 ["0 – 30 j", "En retard récent, souvent un oubli", "Rappel courtois (téléphone)"],
                 ["31 – 60 j", "Retard confirmé, BFR qui gonfle", "Relance écrite + confirmation"],
                 ["61 – 90 j", "Risque sérieux d'impayé", "Recommandé + gel des livraisons"],
                 ["Plus de 90 j", "Doute sur le recouvrement", "Mise en demeure + provision"]],
                col_widths=[2.2, 5.2, 4.9], font_size=13, row_height=0.5,
                message="1 000 000 FCFA immobilisés 60 jours = trésorerie privée de son rendement, "
                        "plus le risque d'impayé.")

    # 17 — relance + activité 4
    activity_slide(prs, M, 17, "Relance graduée & Activité 4", "7 min", [
        "Étapes de relance : ① rappel courtois à J+5 · ② relance écrite à J+15 · "
        "③ recommandé à J+30 · ④ mise en demeure à J+45 · ⑤ recouvrement / assurance.",
        "Feuille « Exercice 4 » : calculer solde, jours de retard et tranche au 31/03/2026.",
        "Pour 3 clients, rédiger l'étape de relance adaptée à sa tranche.",
    ], "Balance âgée complète + 3 actions de relance datées — feuille « Exercice 4 ».",
        subtitle="individuel puis corrigé")

    # 18 — synthèse
    bullets_slide(prs, M, 18, "Synthèse — 5 réflexes à emporter", [
        ("1. Une nomenclature unique, appliquée par tous les services", 0, 18, True, NAVY),
        ("2. Classer et numéroter À RÉCEPTION — jamais « plus tard »", 0, 18, True, NAVY),
        ("3. Une charge = 2 grilles : nature (résultat) + destination (suivi)", 0, 18, True, NAVY),
        ("4. Trésorerie suivie chaque semaine, prévisionnel 3 mois relancé chaque mois", 0, 18, True, NAVY),
        ("5. Créances vieillies chaque mois : chaque tranche a SON action", 0, 18, True, NAVY),
        ("Questionnaire de clôture : 5 questions · Module 2 après la pause → "
         "budget, indicateurs et tableaux de bord.", 0, 15, False, ORANGE),
    ], message="Vous repartez avec : 1 nomenclature · 1 journal de trésorerie · 1 prévisionnel · 1 balance âgée.")

    out = ROOT / "formation" / "module-1" / "slides-module-1.pptx"
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(out)
    return out


# ============================================================ MODULE 2 ======
def build_module2():
    prs = Presentation()
    prs.slide_width, prs.slide_height = SW, SH
    M = FOOTER_2

    title_slide(
        prs, "MODULE 2 · JOUR 1 · 1 H 30",
        "Gestion budgétaire, suivi\net planification",
        "Objectif : élaborer des outils simples de prévision et de contrôle pour piloter l'entreprise et ses chantiers",
        ["Budget & prévision  ·  Indicateurs de performance  ·  Tableaux de bord Excel",
         "Public : comptables et gestionnaires  —  Méthode : apports + atelier Excel sur 4 vues"])

    # 2 — objectifs
    bullets_slide(prs, M, 2, "Objectifs de la séance", [
        ("1. Construire un budget prévisionnel simple (charges, produits, trésorerie)", 0, 17, True, NAVY),
        ("et expliquer le principe du roulement budgétaire.", 1, 15),
        ("2. Calculer et INTERPRÉTER les indicateurs essentiels", 0, 17, True, NAVY),
        ("liquidité, activité, rentabilité, indicateurs de chantier.", 1, 15),
        ("3. Exploiter un tableau de bord Excel pour détecter les écarts", 0, 17, True, NAVY),
        ("et décider une action corrective (trésorerie, chantier, coûts, créances).", 1, 15),
        ("4. Définir SON tableau de bord minimal : 3 à 5 indicateurs + seuils d'alerte", 0, 17, True, NAVY),
    ], message="Chaque participant repart avec le classeur de 4 tableaux de bord, prêt à être adapté.")

    # 3 — déroulé
    table_slide(prs, M, 3, "Déroulé de la séance",
                ["Horaire", "Bloc", "Durée", "Méthode"],
                [["00:00 – 00:05", "Ouverture (rappel Module 1)", "5 min", "Prise de contact"],
                 ["00:05 – 00:30", "Budget & budget prévisionnel", "25 min", "Apport + atelier chiffré"],
                 ["00:30 – 00:35", "Pause", "5 min", "—"],
                 ["00:35 – 01:00", "Indicateurs de performance", "25 min", "Apport + exercice guidé"],
                 ["01:00 – 01:25", "Tableaux de bord Excel (4 vues)", "25 min", "Démonstration + post-it"],
                 ["01:25 – 01:30", "Synthèse & évaluation", "5 min", "Questionnaire"]],
                col_widths=[2.2, 4.6, 1.4, 3.2], font_size=13, row_height=0.52,
                message="Objectif annoncé : chaque repart avec un tableau de bord utilisable dès lundi matin.")

    # 4 — pourquoi budgéter
    bullets_slide(prs, M, 4, "Pourquoi budgéter ?", [
        ("Le budget transforme une stratégie en CHIFFRES et en ÉCHÉANCES.", 0, 18, True, NAVY),
        ("Arbitrer : choisir ce que l'on finance et ce que l'on reporte", 0, 16),
        ("Anticiper : connaître les mois tendus avant qu'ils n'arrivent", 0, 16),
        ("Référence de contrôle : « prévu vs réalisé » = le cœur du pilotage", 0, 16),
        ("Faire parler : un budget est le langage commun direction / chantiers / finance", 0, 16),
        ("Sans budget, la comptabilité raconte le PASSÉ ; avec budget, elle éclaire l'AVENIR.",
         0, 15, True, ORANGE),
    ], message="Un budget non suivi vaut moins que rien : il crée l'illusion du contrôle.")

    # 5 — définitions
    cards_slide(prs, M, 5, "Budget : les bonnes définitions", [
        ("Budget opérationnel", [
            "Le cadre de l'exercice courant",
            "Produits, charges, investissements",
            "Validé en début d'année",
            "Révisable en cours d'année",
        ], BLUE),
        ("Budget prévisionnel", [
            "Version révisée et projetée",
            "Réactualisé à mi-parcours",
            "Hypèses mises à jour",
            "Sert de nouvelle référence",
        ], NAVY),
        ("Plan de trésorerie", [
            "Le même budget décalé dans le temps",
            "Flux d'encaissements / décaissements",
            "Par mois, puis par semaine",
            "Détecte les tensions de liquidité",
        ], ORANGE),
    ], message="Roulement budgétaire : on budgète N+1 en N, on révise à mi-année, on compare chaque mois.")

    # 6 — 6 étapes
    bullets_slide(prs, M, 6, "Construire un budget : 6 étapes", [
        ("1. Définir le PÉRIMÈTRE : quelle activité, quel chantier, quelle période ?", 0, 17, True, NAVY),
        ("2. Poser les HYPOTHÈSES : prix, volumes, délais de règlement, inflation", 0, 17, True, NAVY),
        ("3. CHIFFRER : produits (carnet de commandes) et charges (fixes connues, variables au ratio)",
         0, 17, True, NAVY),
        ("4. Vérifier la COHÉRENCE : le plan de trésorerie doit rester au-dessus du seuil", 0, 17, True, NAVY),
        ("5. VALIDER : arbitrage de la direction, objectifs communiqués", 0, 17, True, NAVY),
        ("6. SUIVRE : comparaison prévu/réalisé chaque mois, révision si écart > 10 %",
         0, 17, True, NAVY),
    ], message="L'étape 4 est la plus souvent oubliée : un budget « gagnant » qui met l'entreprise en découvert est faux.")

    # 7 — résultat vs trésorerie
    cards_slide(prs, M, 7, "Résultat ≠ Trésorerie : les deux volets du budget", [
        ("Budget de RÉSULTAT", [
            "Répond : « allons-nous gagner ? »",
            "Produits − charges = marge attendue",
            "Logique d'engagement",
            "Période : mois / trimestre",
            "Signal : rentabilité",
        ], NAVY),
        ("Budget de TRÉSORERIE", [
            "Répond : « allons-nous tenir ? »",
            "Encaissements − décaissements = solde",
            "Logique de flux réels décalés",
            "Période : mois puis semaine",
            "Signal : liquidité / seuil minimum",
        ], ORANGE),
    ], message="Les deux se lisent ensemble : gagner 5 M sur un chantier et tomber à découvert au milieu = échec.")

    # 8 — activité 1
    activity_slide(prs, M, 8, "Activité 1 — Chiffrez un budget 3 mois", "13 min", [
        "En sous-groupes, feuille « Budget chantier » : renseigner le Budget initial de chaque poste "
        "avec les données fournies (carnet de commandes, charges fixes, ratio variable 40 %).",
        "Calculer Budget révisé = initial + avenants, puis repérer : quel mois est le plus tendu ?",
        "Restitution : 1 groupe présente son budget, la plénière tranche l'arbitrage.",
    ], "Budget 3 mois chiffré et équilibré — colonnes jaunes de la feuille « Budget chantier ».",
        subtitle="en sous-groupes")

    # 9 — règle 3 à 5
    bullets_slide(prs, M, 9, "Indicateurs : la règle des 3 à 5", [
        ("Un bon indicateur est : simple à calculer, compris par tous,", 0, 17, True, NAVY),
        ("lié à une décision, mis à jour à fréquence fixe.", 1, 15),
        ("4 familles pour ce module :", 0, 17, True, NAVY),
        ("LIQUIDITÉ — ai-je de l'argent disponible quand il le faut ?", 1, 16, True, BLUE),
        ("ACTIVITÉ — à quelle vitesse encaisse-t-on et tourne-t-on ?", 1, 16, True, BLUE),
        ("RENTABILITÉ — gagne-t-on de l'argent sur ce que l'on vend ?", 1, 16, True, BLUE),
        ("CHANTIER — reste-t-on dans les coûts et le calendrier ?", 1, 16, True, BLUE),
        ("Au-delà de 5 indicateurs sur un même écran : on ne pilote plus, on remplit des cases.",
         0, 15, True, ORANGE),
    ], message="Chaque indicateur doit avoir : une formule, un seuil (vert/orange/rouge), une fréquence, un responsable.")

    # 10 — liquidité & activité
    table_slide(prs, M, 10, "Liquidité & activité : 4 indicateurs de base",
                ["Indicateur", "Formule", "Ce qu'il dit / seuil"],
                [["Ratio de liquidité", "Actifs court terme ÷ dettes court terme",
                  "> 1 = on peut payer ses dettes à 1 an"],
                 ["BFR", "Stocks + créances − dettes fournisseurs",
                  "Combien d'avance de trésorerie l'activité exige"],
                 ["Délai moyen de paiement", "Créances ÷ CA TTC × 365",
                  "Âge moyen des créances — viser < délais contractuels"],
                 ["Taux de recouvrement", "Encaissements ÷ Facturé",
                  "> 85 % = politique client saine"]],
                col_widths=[3.0, 4.6, 4.7], font_size=13, row_height=0.52,
                message="Lecture BFR : +10 jours de délai client = 10 jours de trésorerie de plus à financer.")

    # 11 — rentabilité
    table_slide(prs, M, 11, "Rentabilité : marge et seuil",
                ["Indicateur", "Formule", "Lecture"],
                [["Marge brute", "Produits − Coûts directs", "Ce qui reste après les coûts du produit/chantier"],
                 ["Marge nette", "Résultat ÷ Produits", "Vision globale — varie beaucoup selon les secteurs"],
                 ["Taux de marge sur coût variable", "(Produits − Variables) ÷ Produits",
                  "Clé du seuil de rentabilité"],
                 ["Seuil de rentabilité", "Charges fixes ÷ Taux de marge sur C.V.",
                  "Chiffre d'affaires à atteindre pour ne pas perdre d'argent"]],
                col_widths=[3.4, 4.4, 4.5], font_size=13, row_height=0.55,
                message="Exemple : fixes 6 M, marge sur C.V. 40 % → seuil = 15 M. En dessous : perte, au-dessus : profit.")

    # 12 — indicateurs chantier
    table_slide(prs, M, 12, "Les indicateurs de chantier",
                ["Indicateur", "Formule", "Alerte type"],
                [["Coût prévisionnel vs réalisé", "Réalisé ÷ Budget révisé", "> 100 % = dépassement"],
                 ["Avancement physique", "Travaux exécutés ÷ Total", "À comparer au % décaissé"],
                 ["Reste à faire", "Budget révisé − Décaissé", "< 0 = chantier en déficit"],
                 ["Marge de chantier", "Recettes chantier − Coûts", "Sous le seuil = renégocier les avenants"]],
                col_widths=[3.6, 4.4, 4.3], font_size=13, row_height=0.55,
                message="Règle d'or : comparez % décaissé et % d'avancement — si l'argent part plus vite que le travail, "
                        "stoppez et analysez.")

    # 13 — activité 2
    activity_slide(prs, M, 13, "Activité 2 — Vert / Orange / Rouge", "13 min", [
        "Feuilles « Coûts » et « Créances » : calculer les 4 indicateurs demandés "
        "(% consommé, taux de recouvrement, solde > 60 j, marge).",
        "Attribuer un statut à chaque indicateur selon les seuils : vert < 85 %, orange 85–100 %, rouge ≥ 100 %.",
        "Vote à main levée puis débat : le seuil est-il le bon pour NOTRE activité ?",
    ], "4 indicateurs calculés + statuts attribués — correction collective en plénière.",
        subtitle="individuel puis débat")

    # 14 — 4 principes
    bullets_slide(prs, M, 14, "Tableaux de bord : 4 principes", [
        ("1. UN ÉCRAN : toute l'information tient sur une page — pas d'export comptable brut.",
         0, 17, True, NAVY),
        ("2. PEU D'INDICATEURS : 3 à 5 par tableau de bord, choisis pour leur pouvoir de décision.",
         0, 17, True, NAVY),
        ("3. VISUEL ET DATÉ : couleurs vert/orange/rouge + date de mise à jour visible.",
         0, 17, True, NAVY),
        ("4. ACTIONNABLE : chaque alerte déclenche UNE décision, un responsable, une échéance.",
         0, 17, True, NAVY),
        ("Le classeur du module contient 4 vues prêtes : Trésorerie · Budget chantier · Coûts · Créances.",
         0, 15, False, ORANGE),
    ], message="Test du tableau de bord : si personne ne sait quoi décider en le regardant, il est inutile.")

    # 15 — vue trésorerie
    bullets_slide(prs, M, 15, "Vue 1 — Trésorerie : voir venir la tension", [
        ("Ce que la vue montre :", 0, 17, True, NAVY),
        ("solde projeté mois par mois vs seuil minimum → colonne Statut = ALERTE / OK", 1, 15),
        ("graphique en ligne : la trajectoire et les mois sous le seuil", 1, 15),
        ("Dans la démo :", 0, 17, True, NAVY),
        ("repérer les 2 mois en alerte (mai et août) et lire le commentaire associé", 1, 15),
        ("décision type : décaler un décaissement, négocier un découvert, relancer les clients",
         1, 15, True, ORANGE),
        ("Fréquence : hebdomadaire · Seuil modifiable en cellule B3", 0, 15, True, BLUE),
    ], message="Question n°1 de l'exercice : quel mois est en alerte et quelle décision en découle ?")

    # 16 — vue budget chantier
    bullets_slide(prs, M, 16, "Vue 2 — Budget de chantier : garder le cap", [
        ("Chaîne de calcul : Budget initial → + avenants → Budget révisé", 0, 17, True, NAVY),
        ("→ − décaissements = Reste à faire → % décaissé → Statut automatique", 1, 15),
        ("Ce que la vue montre :", 0, 17, True, NAVY),
        ("poste en dépassement (rouge) : terrassement décaissé > budget révisé", 1, 15, True, ORANGE),
        ("poste en vigilance (orange) : gros œuvre à 86 % décaissé", 1, 15),
        ("reste à faire négatif = perte de marge à défendre (avenant à réclamer)", 1, 15),
        ("Fréquence : mensuelle ou à chaque situation de travaux", 0, 15, True, BLUE),
    ], message="Question n°2 : quel poste dépasse son budget révisé et quelle cause invoquer ?")

    # 17 — vues 3 & 4
    bullets_slide(prs, M, 17, "Vues 3 & 4 — Coûts et Créances", [
        ("Vue 3 — Coûts : budget annuel vs réalisé par rubrique", 0, 17, True, NAVY),
        ("% consommé avec seuils 85 % / 100 % → statut coloré + décision associée", 1, 15),
        ("lecture démo : carburant à 104 % → plan de réduction immédiat", 1, 15, True, ORANGE),
        ("Vue 4 — Créances : balance âgée datée", 0, 17, True, NAVY),
        ("soldes par tranche (SUMIF), jours de retard calculés automatiquement", 1, 15),
        ("taux de recouvrement + total des créances > 60 jours à relancer", 1, 15),
        ("Fréquence : mensuelle pour les deux vues", 0, 15, True, BLUE),
    ], message="Questions n°3 et n°4 : rubrique à 100 % consommé ? solde > 90 jours et action associée ?")

    # 18 — synthèse
    bullets_slide(prs, M, 18, "Synthèse — 5 réflexes à emporter", [
        ("1. Budgéter AVANT de dépenser — et vérifier le volet trésorerie, pas seulement le résultat",
         0, 17, True, NAVY),
        ("2. Comparer prévu / réalisé chaque mois, réviser si l'écart dépasse 10 %", 0, 17, True, NAVY),
        ("3. 3 à 5 indicateurs maximum — choisis pour ce qu'ils font DÉCIDER", 0, 17, True, NAVY),
        ("4. Seuils vert/orange/rouge explicites et connus de tous", 0, 17, True, NAVY),
        ("5. Une donnée à jour vaut mieux qu'un beau rapport : date de mise à jour affichée",
         0, 17, True, NAVY),
        ("Votre post-it « lundi matin » : l'action que déclenche l'alerte que vous avez identifiée "
         "aujourd'hui.", 0, 15, False, ORANGE),
    ], message="Kit complet : déroulés, diaporamas, exercices corrigés et tableau de bord Excel à personnaliser.")

    out = ROOT / "formation" / "module-2" / "slides-module-2.pptx"
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(out)
    return out


def main():
    p1 = build_module1()
    p2 = build_module2()
    print(f"OK → {p1}")
    print(f"OK → {p2}")


if __name__ == "__main__":
    main()
