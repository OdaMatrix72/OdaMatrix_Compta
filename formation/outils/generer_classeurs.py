#!/usr/bin/env python3
"""Génère les classeurs Excel du kit de formation.

- formation/module-1/exercices-module-1.xlsx      : 4 exercices + corrigés
- formation/module-2/tableaux-de-bord-module-2.xlsx : 4 tableaux de bord (trésorerie, budget de chantier, coûts, créances)

Usage : formation/outils/generer_classeurs.py   (depuis la racine du dépôt)
"""

from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

# ---------------------------------------------------------------- palette ---
NAVY = "1F3864"
BLUE = "2E75B6"
LIGHT = "D9E2F3"
ORANGE = "ED7D31"
GREEN_C = "C6EFCE"
GREEN_F = "006100"
ORANGE_C = "FFEB9C"
ORANGE_F = "9C5700"
RED_C = "FFC7CE"
RED_F = "9C0006"
INPUT_C = "FFF2CC"  # cellules à saisir par le participant
GREY = "F2F2F2"

MONEY = '#,##0 "FCFA"'
PCT = "0.0%"
DATE_FMT = "DD/MM/YYYY"

thin = Side(style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

ROOT = Path(__file__).resolve().parents[2]
OUT_M1 = ROOT / "formation" / "module-1" / "exercices-module-1.xlsx"
OUT_M2 = ROOT / "formation" / "module-2" / "tableaux-de-bord-module-2.xlsx"


# --------------------------------------------------------------- helpers ----
def sheet_title(ws, text, subtitle=None, span=6):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=span)
    c = ws.cell(row=1, column=1, value=text)
    c.font = Font(size=14, bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=NAVY)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 26
    if subtitle:
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=span)
        c2 = ws.cell(row=2, column=1, value=subtitle)
        c2.font = Font(size=10, italic=True, color=NAVY)
        c2.alignment = Alignment(vertical="center", indent=1)
        ws.row_dimensions[2].height = 18


def header_row(ws, row, headers, start_col=1, fill=BLUE):
    for i, h in enumerate(headers):
        c = ws.cell(row=row, column=start_col + i, value=h)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=fill)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
    ws.row_dimensions[row].height = 30


def set_widths(ws, widths, start_col=1):
    for i, w in enumerate(widths):
        ws.column_dimensions[get_column_letter(start_col + i)].width = w


def box(ws, row, col, value, *, fmt=None, fill=None, bold=False, wrap=False,
        align="left", italic=False, color=None, border=True):
    c = ws.cell(row=row, column=col, value=value)
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = PatternFill("solid", fgColor=fill)
    c.font = Font(bold=bold, italic=italic, color=color or "000000")
    c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    if border:
        c.border = BORDER
    return c


def note(ws, row, text, span=6, fill=LIGHT):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=span)
    c = ws.cell(row=row, column=1, value=text)
    c.fill = PatternFill("solid", fgColor=fill)
    c.font = Font(size=10, italic=True, color=NAVY)
    c.alignment = Alignment(vertical="center", wrap_text=True, indent=1)
    ws.row_dimensions[row].height = 30
    return c


# ============================================================ MODULE 1 ======
def build_module1():
    wb = Workbook()

    # ---------------------------------------------------------- consignes ---
    ws = wb.active
    ws.title = "Consignes"
    sheet_title(ws, "Module 1 — Exercices pratiques",
                "Gestion administrative, comptable et financière simplifiée · 1 h 30 · public comptables/gestionnaires", 6)
    set_widths(ws, [4, 34, 70, 14, 14, 14])
    rows = [
        ("", "Feuille", "Objectif", "Durée"),
        ("", "Exercice 1 — Classement", "Trier 10 pièces dans les 3 catégories et proposer une arborescence de classement.", "10 min"),
        ("", "Exercice 2 — Classification des charges", "Classer 12 charges selon la grille de nature et la grille de destination.", "10 min"),
        ("", "Exercice 3 — Journal de trésorerie", "Compléter les soldes, repérer la tension de trésorerie et proposer une décision.", "10 min"),
        ("", "Exercice 4 — Balance âgée", "Calculer les jours de retard, les tranches d'âge et le taux de recouvrement.", "7 min"),
    ]
    r = 4
    header_row(ws, r, ["", "Feuille", "Objectif", "Durée"])
    for row in rows[1:]:
        r += 1
        for i, v in enumerate(row):
            box(ws, r, i + 1, v, wrap=True, bold=(i == 1),
                align="center" if i == 3 else "left")
        ws.row_dimensions[r].height = 28
    r += 2
    note(ws, r, "Consigne générale : saisissez vos réponses dans les cellules jaunes. "
                "Les feuilles « Corrigé » servent à l'auto-correction en fin d'activité — ne les ouvrez qu'après avoir terminé !", 6)
    r += 2
    box(ws, r, 2, "Légende des couleurs", bold=True, color=NAVY, border=False)
    r += 1
    box(ws, r, 2, "Cellule jaune", fill=INPUT_C, align="center")
    box(ws, r, 3, "À compléter par le participant", border=False, italic=True)
    r += 1
    box(ws, r, 2, "Cellule bleue", fill=LIGHT, align="center")
    box(ws, r, 3, "Donnée fournie / calcul automatique du corrigé", border=False, italic=True)

    # --------------------------------------------- exercice 1 : classement ---
    pieces = [
        ("Facture d'achat de matériaux du fournisseur BTP « Béton Or »", "03 Fournisseurs"),
        ("Contrat de prestation signé avec le client SARL Wend-Kuuni", "01 Juridique"),
        ("Relevé bancaire du mois de mars", "05 Banque & fiscal"),
        ("Bulletin de paie d'un ouvrier pour le mois de mars", "02 Social"),
        ("Attestation d'assurance du véhicule de service", "01 Juridique"),
        ("Bon de livraison signé et daté par le client", "04 Clients"),
        ("Attestation de régularité fiscale", "05 Banque & fiscal"),
        ("Quittance de loyer du local administratif", "06 Locaux"),
        ("Procès-verbal de réception de chantier signé", "04 Clients"),
        ("Règlement intérieur de l'entreprise (affiché)", "02 Social"),
    ]
    cat_list = '"Administrative,Comptable,Justificative"'

    ws = wb.create_sheet("Exercice 1 — Classement")
    sheet_title(ws, "Exercice 1 — Classement des pièces (10 min)",
                "Classement des pièces administratives, comptables et justificatives · Objectif O1", 5)
    set_widths(ws, [5, 62, 22, 30, 8])
    note(ws, 3, "Consigne : classez chaque pièce dans la bonne catégorie, puis proposez le dossier de rangement "
                "à l'aide de la nomenclature proposée (01 Juridique, 02 Social, 03 Fournisseurs, 04 Clients, "
                "05 Banque & fiscal, 06 Locaux).", 5)
    header_row(ws, 5, ["N°", "Pièce à classer", "Catégorie", "Dossier de rangement", "OK ?"])
    dv = DataValidation(type="list", formula1=cat_list, allow_blank=True)
    dv.error = "Choisissez : Administrative, Comptable ou Justificative"
    ws.add_data_validation(dv)
    for i, (lib, _) in enumerate(pieces):
        r = 6 + i
        box(ws, r, 1, i + 1, align="center")
        box(ws, r, 2, lib, wrap=True)
        box(ws, r, 3, None, fill=INPUT_C)
        box(ws, r, 4, None, fill=INPUT_C)
        box(ws, r, 5, None, fill=GREY, align="center")
        dv.add(ws.cell(row=r, column=3))
        ws.row_dimensions[r].height = 24
    r = 17
    note(ws, r, "Question bonus : toute pièce comptable est-elle justificative ? L'inverse est-il vrai ?", 5)
    ws.cell(row=r + 1, column=2).fill = PatternFill("solid", fgColor=INPUT_C)
    ws.cell(row=r + 1, column=2).border = BORDER
    ws.merge_cells(start_row=r + 1, start_column=2, end_row=r + 1, end_column=5)

    ws = wb.create_sheet("Exercice 1 — Corrigé")
    sheet_title(ws, "Corrigé — Exercice 1 : classement des pièces", None, 5)
    set_widths(ws, [5, 58, 18, 26, 46])
    header_row(ws, 3, ["N°", "Pièce", "Catégorie", "Dossier", "Justification"])
    justifs = [
        "Justificative d'un flux d'achat et support d'écriture → pièce comptable.",
        "Engagement contractuel non encore exécuté → document administratif (aucune écriture).",
        "Preuve des flux bancaires et support du rapprochement → pièce comptable.",
        "Support de la charge de personnel et de la déclaration sociale → pièce comptable.",
        "Preuve de couverture (pas de flux) → document administratif.",
        "Preuve de la livraison qui accompagne la facture → pièce justificative.",
        "Preuve de situation fiscale → document administratif.",
        "Preuve du paiement des loyers → pièce comptable.",
        "Preuve d'achèvement du chantier (réception) → pièce justificative.",
        "Texte interne à l'entreprise → document administratif.",
    ]
    for i, ((lib, dossier), cat, just) in enumerate(zip(pieces, ["Comptable", "Administrative", "Comptable", "Comptable",
                                                                 "Administrative", "Justificative", "Administrative",
                                                                 "Comptable", "Justificative", "Administrative"], justifs)):
        r = 4 + i
        box(ws, r, 1, i + 1, align="center")
        box(ws, r, 2, lib, wrap=True)
        box(ws, r, 3, cat, fill=LIGHT, bold=True, align="center")
        box(ws, r, 4, dossier, fill=LIGHT, align="center")
        box(ws, r, 5, just, wrap=True, italic=True)
        ws.row_dimensions[r].height = 30
    note(ws, 15, "Règle : toute pièce comptable est justificative (elle prouve l'opération), mais une pièce "
                 "justificative n'est pas toujours comptable (ex. : un bon de livraison non encore facturé).", 5)
    note(ws, 16, "Question bonus : NON — toute pièce comptable est justificative ; l'inverse est FAUX. "
                 "Exemple : contrat signé ou attestation = justificatif sans écriture comptable.", 5, fill=GREEN_C)

    # ------------------------------------- exercice 2 : classification ------
    charges = [
        ("Salaires des ouvriers du chantier", 4_500_000),
        ("Loyer du bureau administratif", 600_000),
        ("Intérêts d'emprunt bancaire", 850_000),
        ("Carburant des engins de chantier", 1_250_000),
        ("Amortissement des machines de chantier", 900_000),
        ("Pénalités de retard versées à un client", 150_000),
        ("Honoraires du cabinet d'expertise comptable", 480_000),
        ("Achats de matériaux (ciment, acier)", 6_300_000),
        ("Prime d'assurance incendie de l'entrepôt", 320_000),
        ("Frais bancaires et commissions", 95_000),
        ("Amende fiscale pour déclaration tardive", 250_000),
        ("Publicité et frais de prospection", 400_000),
    ]
    natures = ["Exploitation", "Exploitation", "Financière", "Exploitation", "Exploitation", "Exceptionnelle",
               "Exploitation", "Exploitation", "Exploitation", "Financière", "Exceptionnelle", "Exploitation"]
    dests = ["Production (chantier)", "Générales", "— (hors exploitation)", "Production (chantier)",
             "Production (chantier)", "— (hors exploitation)", "Générales", "Production (et stocks)",
             "Générales", "— (hors exploitation)", "— (hors exploitation)", "Vente"]
    justifs2 = [
        "Charge de production directement imputable au chantier.",
        "Fonction de support : centre général de l'entreprise.",
        "Conséquence du financement → hors exploitation.",
        "Consommation des engins de production.",
        "Passage en charge par unités de temps (production).",
        "Fait non courant, hors activité courante.",
        "Service à la direction : charge générale.",
        "Matières consommées ou stockées pour la production.",
        "Protection des stocks/installations : générales.",
        "Rémunération du service bancaire : hors exploitation.",
        "Sanction : fait non courant, hors exploitation.",
        "Soutien des ventes.",
    ]

    ws = wb.create_sheet("Exercice 2 — Charges")
    sheet_title(ws, "Exercice 2 — Classification des charges (10 min)",
                "Grille de nature (O2) · Grille de destination · montants en FCFA", 5)
    set_widths(ws, [5, 48, 16, 24, 26])
    note(ws, 3, "Consigne : pour chaque charge, indiquez la NATURE (exploitation / financière / exceptionnelle) "
                "et la DESTINATION (production, stocks, vente, générales — ou « hors exploitation »).", 5)
    header_row(ws, 5, ["N°", "Charge", "Montant", "Nature", "Destination"])
    dv_n = DataValidation(type="list", formula1='"Exploitation,Financière,Exceptionnelle"', allow_blank=True)
    dv_d = DataValidation(type="list",
                          formula1='"Production (chantier),Production (et stocks),Vente,Générales,— (hors exploitation)"',
                          allow_blank=True)
    ws.add_data_validation(dv_n)
    ws.add_data_validation(dv_d)
    for i, (lib, montant) in enumerate(charges):
        r = 6 + i
        box(ws, r, 1, i + 1, align="center")
        box(ws, r, 2, lib, wrap=True)
        box(ws, r, 3, montant, fmt=MONEY, align="right")
        box(ws, r, 4, None, fill=INPUT_C)
        box(ws, r, 5, None, fill=INPUT_C)
        dv_n.add(ws.cell(row=r, column=4))
        dv_d.add(ws.cell(row=r, column=5))
        ws.row_dimensions[r].height = 22
    box(ws, 18, 2, "Total", bold=True, fill=LIGHT)
    box(ws, 18, 3, "=SUM(C6:C17)", fmt=MONEY, bold=True, fill=LIGHT, align="right")
    box(ws, 18, 4, None, fill=LIGHT)
    box(ws, 18, 5, None, fill=LIGHT)

    ws = wb.create_sheet("Exercice 2 — Corrigé")
    sheet_title(ws, "Corrigé — Exercice 2 : classification des charges", None, 6)
    set_widths(ws, [5, 46, 15, 16, 24, 44])
    header_row(ws, 3, ["N°", "Charge", "Montant", "Nature", "Destination", "Justification"])
    for i, (lib, montant) in enumerate(charges):
        r = 4 + i
        box(ws, r, 1, i + 1, align="center")
        box(ws, r, 2, lib, wrap=True)
        box(ws, r, 3, montant, fmt=MONEY, align="right")
        box(ws, r, 4, natures[i], fill=LIGHT, bold=True, align="center")
        box(ws, r, 5, dests[i], fill=LIGHT, align="center")
        box(ws, r, 6, justifs2[i], wrap=True, italic=True)
        ws.row_dimensions[r].height = 26
    note(ws, 17, "Mémo — Nature : exploitation (courante) / financière (endettement) / exceptionnelle (fait non courant). "
                 "Destination : la même charge peut changer de destination selon le centre qui en profite "
                 "(loyer du bureau = générales, loyer d'un entrepôt de production = production).", 6)
    note(ws, 18, "Usage : la grille de NATURE alimente le compte de résultat ; la grille de DESTINATION alimente "
                 "le suivi par produit/chantier et le calcul des marges.", 6, fill=GREEN_C)

    # ------------------------------------ exercice 3 : journal trésorerie ---
    journal = [
        ("02/03/2026", "Encaissement client N°1", 1_800_000, None),
        ("05/03/2026", "Paiement fournisseur matériaux", None, 1_200_000),
        ("10/03/2026", "Paiement salaires du mois", None, 1_900_000),
        ("15/03/2026", "Encaissement client N°2", 600_000, None),
        ("20/03/2026", "Paiement loyer du bureau", None, 350_000),
        ("25/03/2026", "Encaissement client N°3", 2_000_000, None),
        ("28/03/2026", "Paiement carburant engins", None, 450_000),
        ("30/03/2026", "Échéance crédit bancaire", None, 1_100_000),
    ]
    soldes = []
    solde = 1_500_000
    for _, _, enc, dec in journal:
        solde += (enc or 0) - (dec or 0)
        soldes.append(solde)

    ws = wb.create_sheet("Exercice 3 — Trésorerie")
    sheet_title(ws, "Exercice 3 — Journal de trésorerie (10 min)",
                "Gestion de la trésorerie · Objectif O3 · solde minimum souhaité : 500 000 FCFA", 6)
    set_widths(ws, [14, 44, 18, 18, 18, 16])
    box(ws, 3, 1, "Solde initial au 01/03/2026", bold=True, fill=LIGHT)
    box(ws, 3, 2, 1_500_000, fmt=MONEY, bold=True, fill=LIGHT, align="right")
    box(ws, 3, 4, "Seuil minimum", bold=True, fill=LIGHT)
    box(ws, 3, 5, 500_000, fmt=MONEY, bold=True, fill=LIGHT, align="right")
    note(ws, 4, "Consigne : calculez le solde après chaque opération (colonne jaune), puis répondez aux questions "
                "en bas de feuille.", 6)
    header_row(ws, 6, ["Date", "Libellé", "Encaissements", "Décaissements", "Solde", "Sous le seuil ?"])
    for i, (d, lib, enc, dec) in enumerate(journal):
        r = 7 + i
        box(ws, r, 1, d, align="center")
        box(ws, r, 2, lib, wrap=True)
        box(ws, r, 3, enc, fmt=MONEY, fill=LIGHT, align="right")
        box(ws, r, 4, dec, fmt=MONEY, fill=LIGHT, align="right")
        box(ws, r, 5, None, fmt=MONEY, fill=INPUT_C, align="right")
        box(ws, r, 6, None, fill=INPUT_C, align="center")
        ws.row_dimensions[r].height = 20
    box(ws, 15, 2, "Totaux", bold=True, fill=LIGHT)
    box(ws, 15, 3, "=SUM(C7:C14)", fmt=MONEY, bold=True, fill=LIGHT, align="right")
    box(ws, 15, 4, "=SUM(D7:D14)", fmt=MONEY, bold=True, fill=LIGHT, align="right")
    box(ws, 15, 5, None, fill=LIGHT)
    box(ws, 15, 6, None, fill=LIGHT)
    for i, q in enumerate([
        "1. À quelle date le solde passe-t-il sous le seuil de 500 000 FCFA ?",
        "2. Quel est le solde minimal atteint dans le mois ?",
        "3. Quelle décision prenez-vous (décaler un décaissement, accélérer un encaissement, découvert) ?",
    ]):
        r = 17 + i
        box(ws, r, 1, q, wrap=True, border=False, bold=True, color=NAVY)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        box(ws, r, 3, None, fill=INPUT_C)
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
        ws.row_dimensions[r].height = 22

    ws = wb.create_sheet("Exercice 3 — Corrigé")
    sheet_title(ws, "Corrigé — Exercice 3 : journal de trésorerie", None, 6)
    set_widths(ws, [14, 44, 18, 18, 18, 20])
    box(ws, 3, 1, "Solde initial au 01/03/2026", bold=True, fill=LIGHT)
    box(ws, 3, 2, 1_500_000, fmt=MONEY, bold=True, fill=LIGHT, align="right")
    box(ws, 3, 4, "Seuil minimum", bold=True, fill=LIGHT)
    box(ws, 3, 5, 500_000, fmt=MONEY, bold=True, fill=LIGHT, align="right")
    header_row(ws, 5, ["Date", "Libellé", "Encaissements", "Décaissements", "Solde", "Sous le seuil ?"])
    for i, (d, lib, enc, dec) in enumerate(journal):
        r = 6 + i
        box(ws, r, 1, d, align="center")
        box(ws, r, 2, lib, wrap=True)
        box(ws, r, 3, enc, fmt=MONEY, align="right")
        box(ws, r, 4, dec, fmt=MONEY, align="right")
        prev = "$B$3" if i == 0 else f"E{r - 1}"
        box(ws, r, 5, f"={prev}+C{r}-D{r}", fmt=MONEY, bold=True, fill=LIGHT, align="right")
        box(ws, r, 6, f'=IF(E{r}<$E$3,"OUI","non")', align="center")
    note(ws, 15, "Réponses : (1) sous le seuil le 10/03 (200 000 FCFA) puis à nouveau le 20/03 (450 000 FCFA) ; "
                 "(2) minimum = 200 000 FCFA le 10/03 ; (3) décisions possibles : décaler le paiement fournisseur, "
                 "négocier un découvert ou une échéance, relancer le client n°2 (encaissement du 15/03), "
                 "fractionner l'échéance bancaire.", 6, fill=GREEN_C)

    # ------------------------------------ exercice 4 : balance âgée ---------
    ref_date = "31/03/2026"
    factures = [
        ("Client A — SARL Bati-Faso", "F-2026-014", "15/01/2026", "14/02/2026", 1_200_000, 0),
        ("Client B — ENT Koulsa", "F-2026-021", "10/02/2026", "12/03/2026", 800_000, 800_000),
        ("Client C — SCI Wend-Kuuni", "F-2025-088", "20/12/2025", "19/01/2026", 2_500_000, 500_000),
        ("Client D — ETAS Faso Confort", "F-2026-030", "05/03/2026", "04/04/2026", 450_000, 0),
        ("Client E — Groupe Royal Place", "F-2025-075", "28/11/2025", "28/12/2025", 1_500_000, 0),
        ("Client F — SARL Djikor Sané", "F-2026-031", "02/03/2026", "01/04/2026", 300_000, 0),
    ]
    retards = [45, 0, 71, 0, 93, 0]
    tranches = ["31-60 j", "Soldé", "61-90 j", "À échoir", "Plus de 90 j", "À échoir"]

    ws = wb.create_sheet("Exercice 4 — Créances")
    sheet_title(ws, "Exercice 4 — Balance âgée des créances (7 min)",
                f"Date de référence : {ref_date} · soldes en FCFA · échéance = date de facture + 30 jours", 9)
    set_widths(ws, [30, 14, 14, 14, 16, 16, 16, 14, 14])
    note(ws, 3, "Consigne : calculez le solde, les jours de retard par rapport au 31/03/2026 "
                "(0 si la facture est soldée ou pas encore échue), puis placez chaque créance dans sa tranche "
                "(0-30 / 31-60 / 61-90 / > 90 jours).", 9)
    header_row(ws, 5, ["Client", "N° facture", "Date facture", "Échéance", "Facturé", "Encaissé",
                       "Solde", "Jours retard", "Tranche"])
    for i, (cl, nf, df, ech, fact, enca) in enumerate(factures):
        r = 6 + i
        box(ws, r, 1, cl, wrap=True)
        box(ws, r, 2, nf, align="center")
        box(ws, r, 3, df, align="center")
        box(ws, r, 4, ech, align="center", fill=LIGHT)
        box(ws, r, 5, fact, fmt=MONEY, align="right")
        box(ws, r, 6, enca, fmt=MONEY, align="right", fill=LIGHT)
        box(ws, r, 7, None, fmt=MONEY, fill=INPUT_C, align="right")
        box(ws, r, 8, None, fill=INPUT_C, align="center")
        box(ws, r, 9, None, fill=INPUT_C, align="center")
        ws.row_dimensions[r].height = 22
    box(ws, 12, 4, "Totaux", bold=True, fill=LIGHT, align="right")
    box(ws, 12, 5, "=SUM(E6:E11)", fmt=MONEY, bold=True, fill=LIGHT, align="right")
    box(ws, 12, 6, "=SUM(F6:F11)", fmt=MONEY, bold=True, fill=LIGHT, align="right")
    box(ws, 12, 7, "=SUM(G6:G11)", fmt=MONEY, bold=True, fill=LIGHT, align="right")
    box(ws, 12, 8, None, fill=LIGHT)
    box(ws, 12, 9, None, fill=LIGHT)
    r = 14
    for lab in ["Balance âgée : à échoir", "0-30 j", "31-60 j", "61-90 j", "> 90 j",
                "Total des soldes", "Taux de recouvrement (encaissé / facturé)"]:
        box(ws, r, 1, lab, bold=True, fill=LIGHT)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        box(ws, r, 4, None, fmt=MONEY, fill=INPUT_C, align="right")
        ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=5)
        if lab.startswith("Taux"):
            ws.cell(row=r, column=4).number_format = PCT
        r += 1

    ws = wb.create_sheet("Exercice 4 — Corrigé")
    sheet_title(ws, "Corrigé — Exercice 4 : balance âgée", "Date de référence : 31/03/2026", 9)
    set_widths(ws, [30, 14, 14, 14, 16, 16, 16, 14, 14])
    box(ws, 3, 1, "Date de référence", bold=True, fill=LIGHT)
    box(ws, 3, 2, "31/03/2026", bold=True, fill=LIGHT, align="center")
    ws.merge_cells(start_row=3, start_column=2, end_row=3, end_column=3)
    header_row(ws, 5, ["Client", "N° facture", "Date facture", "Échéance", "Facturé", "Encaissé",
                       "Solde", "Jours retard", "Tranche"])
    for i, (cl, nf, df, ech, fact, enca) in enumerate(factures):
        r = 6 + i
        box(ws, r, 1, cl, wrap=True)
        box(ws, r, 2, nf, align="center")
        box(ws, r, 3, df, align="center")
        box(ws, r, 4, ech, align="center")
        box(ws, r, 5, fact, fmt=MONEY, align="right")
        box(ws, r, 6, enca, fmt=MONEY, align="right")
        box(ws, r, 7, f"=E{r}-F{r}", fmt=MONEY, bold=True, fill=LIGHT, align="right")
        box(ws, r, 8, retards[i], align="center",
            fill=RED_C if retards[i] > 60 else (ORANGE_C if retards[i] > 30 else GREEN_C))
        box(ws, r, 9, tranches[i], align="center", bold=True,
            fill=RED_C if tranches[i] == "Plus de 90 j" else (ORANGE_C if tranches[i] in ("61-90 j", "31-60 j") else GREEN_C))
        ws.row_dimensions[r].height = 22
    box(ws, 12, 4, "Totaux", bold=True, fill=LIGHT, align="right")
    box(ws, 12, 5, "=SUM(E6:E11)", fmt=MONEY, bold=True, fill=LIGHT, align="right")
    box(ws, 12, 6, "=SUM(F6:F11)", fmt=MONEY, bold=True, fill=LIGHT, align="right")
    box(ws, 12, 7, "=SUM(G6:G11)", fmt=MONEY, bold=True, fill=LIGHT, align="right")
    summary = [
        ("À échoir (pas encore échu)", 750_000),
        ("0-30 j", 0),
        ("31-60 j", 1_200_000),
        ("61-90 j", 2_000_000),
        ("Plus de 90 j", 1_500_000),
        ("Total des soldes", 5_450_000),
    ]
    r = 14
    for lab, val in summary:
        box(ws, r, 1, lab, bold=True, fill=LIGHT)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        box(ws, r, 4, val, fmt=MONEY, bold=True, align="right",
            fill=RED_C if lab == "Plus de 90 j" else LIGHT)
        ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=5)
        r += 1
    box(ws, r, 1, "Taux de recouvrement", bold=True, fill=LIGHT)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
    box(ws, r, 4, "=F12/E12", fmt=PCT, bold=True, align="right", fill=LIGHT)
    ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=5)
    note(ws, r + 2,
         "Lecture et actions : plus de 90 j (1 500 000) → mise en demeure + provision pour dépréciation ; "
         "61-90 j (2 000 000) → relance recommandée et gel des nouvelles livraisons ; 31-60 j (1 200 000) → "
         "relance courtoise téléphonique ; à échoir → rien à faire, surveiller à l'échéance. "
         "Taux de recouvrement = 19,3 % : la trésorerie subit un BFR important.", 9, fill=GREEN_C)

    OUT_M1.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_M1)
    return OUT_M1


# ============================================================ MODULE 2 ======
def build_module2():
    wb = Workbook()

    # ------------------------------------------------------ mode d'emploi ---
    ws = wb.active
    ws.title = "Mode d'emploi"
    sheet_title(ws, "Tableaux de bord — Mode d'emploi",
                "Module 2 · Gestion budgétaire, suivi et planification · 4 vues pour piloter l'entreprise et ses chantiers", 6)
    set_widths(ws, [4, 26, 62, 26, 14, 14])
    header_row(ws, 4, ["", "Vue", "Ce qu'elle pilote", "Fréquence d'actualisation"])
    vues = [
        ("Trésorerie", "Encaissements / décaissements mensuels, solde face au seuil minimum → alerte de tension.", "Hebdomadaire"),
        ("Budget chantier", "Budget initial → avenants → révisé, décaissements, reste à faire, % décaissé.", "Mensuel / à chaque situation"),
        ("Coûts", "Budget annuel par rubrique vs réalisé à statuer, écart et % consommé avec seuils.", "Mensuel"),
        ("Créances", "Balance âgée des clients : soldes par tranche d'âge, taux de recouvrement.", "Mensuel"),
    ]
    r = 5
    for i, (vue, pilote, freq) in enumerate(vues):
        box(ws, r, 2, vue, bold=True, fill=LIGHT)
        box(ws, r, 3, pilote, wrap=True)
        box(ws, r, 4, freq, align="center")
        ws.row_dimensions[r].height = 32
        r += 1
    r += 1
    box(ws, r, 2, "Règles d'or", bold=True, color=NAVY, border=False)
    r += 1
    for regle in [
        "1. Peu d'indicateurs : 3 à 5 par tableau de bord, jamais un export comptable brut.",
        "2. Des seuils explicites : vert (normal) / orange (surveillance) / rouge (action immédiate).",
        "3. Une donnée à jour vaut mieux qu'un beau rapport : dates de mise à jour visibles.",
        "4. Chaque alerte déclenche UNE décision datée et un responsable.",
        "5. Les cellules jaunes = saisie ; les cellules bleues = formules, ne pas les écraser.",
    ]:
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
        c = ws.cell(row=r, column=2, value=regle)
        c.alignment = Alignment(vertical="center", indent=1, wrap_text=True)
        c.font = Font(size=10)
        ws.row_dimensions[r].height = 20
        r += 1
    r += 1
    box(ws, r, 2, "Exercice de fin de module (5 min)", bold=True, color=NAVY, border=False)
    r += 1
    for q in [
        "① Vue Trésorerie : quel mois est en alerte et quelle décision en découle ?",
        "② Vue Budget chantier : quel poste dépasse son budget révisé ?",
        "③ Vue Coûts : quelle rubrique dépasse 100 % consommé ?",
        "④ Vue Créances : quel est le solde > 90 jours et l'action associée ?",
        "→ Écrivez votre action « lundi matin » sur un post-it (Activité 3 du déroulé).",
    ]:
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
        c = ws.cell(row=r, column=2, value=q)
        c.alignment = Alignment(vertical="center", indent=1, wrap_text=True)
        c.font = Font(size=10, italic=q.startswith("→"))
        r += 1

    # --------------------------------------------------------- trésorerie ---
    ws = wb.create_sheet("Trésorerie")
    sheet_title(ws, "Vue 1 — Tableau de bord de trésorerie",
                "En FCFA · seuil minimum = cellule B3 (modifiable) · alerte automatique si solde final < seuil", 8)
    set_widths(ws, [14, 18, 18, 18, 20, 18, 16, 30])
    box(ws, 3, 1, "Seuil minimum de trésorerie", bold=True, fill=LIGHT)
    box(ws, 3, 2, 4_000_000, fmt=MONEY, bold=True, fill=INPUT_C, align="right")
    box(ws, 3, 4, "Solde initial janvier", bold=True, fill=LIGHT)
    box(ws, 3, 5, 5_000_000, fmt=MONEY, bold=True, fill=INPUT_C, align="right")
    header_row(ws, 5, ["Mois", "Solde initial", "Encaissements", "Décaissements", "Solde final",
                       "Seuil", "Statut", "Commentaire"])
    mois = ["Janvier", "Février", "Mars", "Avril", "Mai", "Juin", "Juillet", "Août",
            "Septembre", "Octobre", "Novembre", "Décembre"]
    enc = [8_200_000, 6_500_000, 9_800_000, 7_100_000, 4_900_000, 10_200_000,
           6_800_000, 5_600_000, 9_500_000, 8_700_000, 7_400_000, 11_300_000]
    dec = [7_400_000, 7_100_000, 8_300_000, 7_900_000, 8_600_000, 7_500_000,
           7_200_000, 6_900_000, 7_800_000, 8_100_000, 7_600_000, 9_200_000]
    commentaires = {
        4: "Tension : décalage des achats, accélération des encaissements",
        7: "Reprise après encaissements de septembre",
    }
    for i, m in enumerate(mois):
        r = 6 + i
        box(ws, r, 1, m, bold=True)
        box(ws, r, 2, "=$E$3" if i == 0 else f"=E{r - 1}", fmt=MONEY, align="right")
        box(ws, r, 3, enc[i], fmt=MONEY, fill=INPUT_C, align="right")
        box(ws, r, 4, dec[i], fmt=MONEY, fill=INPUT_C, align="right")
        box(ws, r, 5, f"=B{r}+C{r}-D{r}", fmt=MONEY, bold=True, align="right")
        box(ws, r, 6, "=$B$3", fmt=MONEY, align="right")
        box(ws, r, 7, f'=IF(E{r}<F{r},"ALERTE","OK")', align="center", bold=True)
        box(ws, r, 8, commentaires.get(i, ""), wrap=True, italic=True)
        ws.row_dimensions[r].height = 20
    box(ws, 18, 1, "TOTAL", bold=True, fill=LIGHT)
    box(ws, 18, 2, None, fill=LIGHT)
    box(ws, 18, 3, "=SUM(C6:C17)", fmt=MONEY, bold=True, fill=LIGHT, align="right")
    box(ws, 18, 4, "=SUM(D6:D17)", fmt=MONEY, bold=True, fill=LIGHT, align="right")
    box(ws, 18, 5, "=E17", fmt=MONEY, bold=True, fill=LIGHT, align="right")
    box(ws, 18, 6, None, fill=LIGHT)
    box(ws, 18, 7, '=IF(COUNTIF(G6:G17,"ALERTE")>0,COUNTIF(G6:G17,"ALERTE")&" mois d\'alerte","")',
        bold=True, fill=LIGHT, align="center")
    box(ws, 18, 8, "Solde de clôture = solde final décembre", fill=LIGHT, italic=True)
    # mise en forme conditionnelle : solde sous le seuil
    ws.conditional_formatting.add(
        "E6:E17",
        CellIsRule(operator="lessThan", formula=["$B$3"],
                   fill=PatternFill("solid", bgColor=RED_C), font=Font(color=RED_F, bold=True)))
    ws.conditional_formatting.add(
        "G6:G17",
        CellIsRule(operator="equal", formula=['"ALERTE"'],
                   fill=PatternFill("solid", bgColor=RED_C), font=Font(color=RED_F, bold=True)))
    ws.conditional_formatting.add(
        "G6:G17",
        CellIsRule(operator="equal", formula=['"OK"'],
                   fill=PatternFill("solid", bgColor=GREEN_C), font=Font(color=GREEN_F, bold=True)))
    note(ws, 20, "Lecture : mai (2 200 000) et août (3 200 000) passent sous le seuil de 4 000 000 → décisions : "
                 "décaler des décaissements non urgents, négocier un découvert, relancer les clients en retard.", 8)
    # graphique : solde final + seuil
    chart = LineChart()
    chart.title = "Évolution de la trésorerie vs seuil minimum"
    chart.style = 12
    chart.height, chart.width = 8, 18
    data = Reference(ws, min_col=5, max_col=6, min_row=5, max_row=17)
    cats = Reference(ws, min_col=1, min_row=6, max_row=17)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.y_axis.title = "FCFA"
    ws.add_chart(chart, "A22")

    # ------------------------------------------------- budget de chantier ---
    ws = wb.create_sheet("Budget chantier")
    sheet_title(ws, "Vue 2 — Tableau de bord de budget de chantier",
                "Chantier « Immeuble R+3 — Zone du Bois » · en FCFA · Budget révisé = initial + avenants", 8)
    set_widths(ws, [30, 16, 14, 18, 18, 18, 14, 34])
    note(ws, 3, "Activité 1 du module : chiffrez la colonne « Budget initial » pour votre propre chantier, "
                "puis comparez avec les données de démonstration.", 8)
    header_row(ws, 5, ["Poste / phase", "Budget initial", "Avenants", "Budget révisé",
                       "Décaissé à ce jour", "Reste à faire", "% décaissé", "Statut"])
    postes = [
        ("Terrassement & fondations", 4_500_000, 0, 4_650_000),
        ("Gros œuvre", 18_000_000, 1_200_000, 16_500_000),
        ("Charpente & couverture", 5_200_000, 0, 3_100_000),
        ("Second œuvre", 6_800_000, 600_000, 2_400_000),
        ("Électricité & plomberie", 4_100_000, 0, 1_900_000),
        ("Finitions", 5_900_000, 1_500_000, 1_100_000),
        ("Études & frais de chantier", 1_300_000, 0, 950_000),
        ("Imprévus (5 %)", 1_200_000, 0, 300_000),
    ]
    for i, (poste, init, av, deca) in enumerate(postes):
        r = 6 + i
        box(ws, r, 1, poste, bold=True)
        box(ws, r, 2, init, fmt=MONEY, fill=INPUT_C, align="right")
        box(ws, r, 3, av, fmt=MONEY, fill=INPUT_C, align="right")
        box(ws, r, 4, f"=B{r}+C{r}", fmt=MONEY, bold=True, align="right")
        box(ws, r, 5, deca, fmt=MONEY, fill=INPUT_C, align="right")
        box(ws, r, 6, f"=D{r}-E{r}", fmt=MONEY, align="right")
        box(ws, r, 7, f"=E{r}/D{r}", fmt=PCT, bold=True, align="center")
        box(ws, r, 8, f'=IF(G{r}>=1,"ROUGE — dépassement",IF(G{r}>=0.85,"ORANGE — à surveiller","VERT"))',
            wrap=True, align="center")
        ws.row_dimensions[r].height = 22
    box(ws, 14, 1, "TOTAL CHANTIER", bold=True, fill=LIGHT)
    for col in (2, 3, 4, 5, 6):
        L = get_column_letter(col)
        box(ws, 14, col, f"=SUM({L}6:{L}13)", fmt=MONEY, bold=True, fill=LIGHT, align="right")
    box(ws, 14, 7, "=E14/D14", fmt=PCT, bold=True, fill=LIGHT, align="center")
    box(ws, 14, 8, '=IF(F14<0,"DÉPASSEMENT GLOBAL",IF(G14>=0.85,"AVANT-DERNIÈRE ÉTAPE","SUR LA LIGNE"))',
        bold=True, fill=LIGHT, align="center", wrap=True)
    ws.conditional_formatting.add(
        "H6:H13",
        FormulaRule(formula=['ISNUMBER(SEARCH("ROUGE",H6))'],
                    fill=PatternFill("solid", bgColor=RED_C), font=Font(color=RED_F, bold=True)))
    ws.conditional_formatting.add(
        "H6:H13",
        FormulaRule(formula=['ISNUMBER(SEARCH("ORANGE",H6))'],
                    fill=PatternFill("solid", bgColor=ORANGE_C), font=Font(color=ORANGE_F, bold=True)))
    ws.conditional_formatting.add(
        "H6:H13",
        FormulaRule(formula=['ISNUMBER(SEARCH("VERT",H6))'],
                    fill=PatternFill("solid", bgColor=GREEN_C), font=Font(color=GREEN_F, bold=True)))
    ws.conditional_formatting.add(
        "F6:F14",
        CellIsRule(operator="lessThan", formula=["0"],
                   fill=PatternFill("solid", bgColor=RED_C), font=Font(color=RED_F, bold=True)))
    note(ws, 16, "Lecture : terrassement décaissé 4 650 000 > budget révisé 4 500 000 → dépassement de 150 000 "
                 "(cause : imprévu de fondations) ; gros œuvre à 86 % décaissé → dernière échéance fournisseur à "
                 "arbitrer avant de lancer les finitions.", 8)
    chart = BarChart()
    chart.type = "col"
    chart.title = "% décaissé par poste (seuil de vigilance 85 %)"
    chart.height, chart.width = 8, 18
    data = Reference(ws, min_col=7, min_row=5, max_row=13)
    cats = Reference(ws, min_col=1, min_row=6, max_row=13)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    ws.add_chart(chart, "A18")

    # -------------------------------------------------------------- coûts ---
    ws = wb.create_sheet("Coûts")
    sheet_title(ws, "Vue 3 — Tableau de bord des coûts (budget annuel)",
                "en FCFA · % consommé = réalisé / budget · seuils : vert < 85 %, orange 85–100 %, rouge ≥ 100 %", 7)
    set_widths(ws, [32, 18, 18, 18, 14, 26, 34])
    header_row(ws, 4, ["Rubrique de coût", "Budget annuel", "Réalisé à date", "Écart (disponible)",
                       "% consommé", "Statut", "Décision associée"])
    rubriques = [
        ("Main-d'œuvre directe", 42_000_000, 38_500_000, "Recrutement à geler si > 90 %"),
        ("Matériaux", 68_000_000, 55_200_000, "Négociation volume fin d'année"),
        ("Sous-traitance", 25_000_000, 22_900_000, "Contrôler les situations avant paiement"),
        ("Location de matériel", 9_500_000, 8_100_000, "Revoir les contrats de location longue durée"),
        ("Carburant & entretien", 6_200_000, 6_450_000, "DÉPASSEMENT : plan de réduction immédiat"),
        ("Charges générales", 14_000_000, 10_700_000, "Sur la ligne"),
        ("Frais financiers", 3_300_000, 2_950_000, "Réviser l'endettement au renouvellement"),
    ]
    for i, (rub, budget, real, action) in enumerate(rubriques):
        r = 5 + i
        box(ws, r, 1, rub, bold=True)
        box(ws, r, 2, budget, fmt=MONEY, fill=INPUT_C, align="right")
        box(ws, r, 3, real, fmt=MONEY, fill=INPUT_C, align="right")
        box(ws, r, 4, f"=B{r}-C{r}", fmt=MONEY, align="right")
        box(ws, r, 5, f"=C{r}/B{r}", fmt=PCT, bold=True, align="center")
        box(ws, r, 6, f'=IF(E{r}>=1,"ROUGE — dépassement",IF(E{r}>=0.85,"ORANGE — à surveiller","VERT"))',
            wrap=True, align="center")
        box(ws, r, 7, action, wrap=True, italic=True)
        ws.row_dimensions[r].height = 26
    box(ws, 12, 1, "TOTAL", bold=True, fill=LIGHT)
    box(ws, 12, 2, "=SUM(B5:B11)", fmt=MONEY, bold=True, fill=LIGHT, align="right")
    box(ws, 12, 3, "=SUM(C5:C11)", fmt=MONEY, bold=True, fill=LIGHT, align="right")
    box(ws, 12, 4, "=B12-C12", fmt=MONEY, bold=True, fill=LIGHT, align="right")
    box(ws, 12, 5, "=C12/B12", fmt=PCT, bold=True, fill=LIGHT, align="center")
    box(ws, 12, 6, '=IF(E12>=1,"GLOBAL ROUGE",IF(E12>=0.85,"GLOBAL ORANGE","GLOBAL VERT"))',
        bold=True, fill=LIGHT, align="center", wrap=True)
    box(ws, 12, 7, "Bilan annuel à date", fill=LIGHT, italic=True, wrap=True)
    ws.conditional_formatting.add(
        "E5:E12",
        CellIsRule(operator="greaterThanOrEqual", formula=["1"],
                   fill=PatternFill("solid", bgColor=RED_C), font=Font(color=RED_F, bold=True)))
    ws.conditional_formatting.add(
        "E5:E12",
        CellIsRule(operator="between", formula=["0.85", "0.9999"],
                   fill=PatternFill("solid", bgColor=ORANGE_C), font=Font(color=ORANGE_F, bold=True)))
    ws.conditional_formatting.add(
        "E5:E12",
        CellIsRule(operator="lessThan", formula=["0.85"],
                   fill=PatternFill("solid", bgColor=GREEN_C), font=Font(color=GREEN_F, bold=True)))
    ws.conditional_formatting.add(
        "F5:F12",
        FormulaRule(formula=['ISNUMBER(SEARCH("ROUGE",F5))'],
                    fill=PatternFill("solid", bgColor=RED_C), font=Font(color=RED_F, bold=True)))
    ws.conditional_formatting.add(
        "F5:F12",
        FormulaRule(formula=['ISNUMBER(SEARCH("ORANGE",F5))'],
                    fill=PatternFill("solid", bgColor=ORANGE_C), font=Font(color=ORANGE_F, bold=True)))
    ws.conditional_formatting.add(
        "F5:F12",
        FormulaRule(formula=['ISNUMBER(SEARCH("VERT",F5))'],
                    fill=PatternFill("solid", bgColor=GREEN_C), font=Font(color=GREEN_F, bold=True)))
    note(ws, 14, "Lecture : carburant & entretien à 104 % consommé → dépassement de 250 000 à arbitrer "
                 "(réduire les heures moteur, renégocier les tarifs) ; main-d'œuvre à 92 % → vigilance sur les "
                 "embauches de fin d'année ; bilan global à 86 % consommé (orange).", 7)
    chart = BarChart()
    chart.type = "col"
    chart.grouping = "clustered"
    chart.title = "Budget annuel vs réalisé à date"
    chart.height, chart.width = 8, 18
    data = Reference(ws, min_col=2, max_col=3, min_row=4, max_row=11)
    cats = Reference(ws, min_col=1, min_row=5, max_row=11)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.y_axis.title = "FCFA"
    ws.add_chart(chart, "A16")

    # ------------------------------------------------------------ créances ---
    ws = wb.create_sheet("Créances")
    sheet_title(ws, "Vue 4 — Tableau de bord des créances clients",
                "Balance âgée · date de référence en B3 (modifiable) · échéance = date de facture + 30 jours", 9)
    set_widths(ws, [26, 14, 14, 14, 16, 16, 16, 13, 13])
    box(ws, 3, 1, "Date de référence", bold=True, fill=LIGHT)
    box(ws, 3, 2, datetime(2026, 11, 30), fmt=DATE_FMT, bold=True, fill=INPUT_C, align="center")
    box(ws, 3, 4, "Délai de paiement client", bold=True, fill=LIGHT)
    box(ws, 3, 5, 30, fmt='0 "jours"', bold=True, fill=INPUT_C, align="center")
    header_row(ws, 5, ["Client", "N° facture", "Date facture", "Échéance", "Facturé", "Encaissé",
                       "Solde", "Jours retard", "Tranche"])
    factures2 = [
        ("SARL Bâti-Faso", "F-2026-142", datetime(2026, 9, 5), 3_200_000, 3_200_000),
        ("ENT Koulsa BTP", "F-2026-155", datetime(2026, 10, 12), 2_450_000, 1_000_000),
        ("SARL Immob. Wend-Kuuni", "F-2026-121", datetime(2026, 8, 28), 5_800_000, 2_000_000),
        ("SCI Royal Place", "F-2026-098", datetime(2026, 7, 15), 1_750_000, 0),
        ("SARL Djikor Sané", "F-2026-160", datetime(2026, 11, 20), 890_000, 0),
        ("ETS Faso Confort", "F-2026-158", datetime(2026, 11, 18), 1_260_000, 0),
        ("SARL Bâti-Faso", "F-2026-130", datetime(2026, 8, 20), 2_100_000, 2_100_000),
        ("Groupe Wend-Kuuni", "F-2026-110", datetime(2026, 6, 2), 4_400_000, 1_500_000),
    ]
    for i, (cl, nf, df, fact, enca) in enumerate(factures2):
        r = 6 + i
        box(ws, r, 1, cl, wrap=True)
        box(ws, r, 2, nf, align="center")
        box(ws, r, 3, df, fmt=DATE_FMT, align="center", fill=INPUT_C)
        box(ws, r, 4, f"=C{r}+$E$3", fmt=DATE_FMT, align="center")
        box(ws, r, 5, fact, fmt=MONEY, fill=INPUT_C, align="right")
        box(ws, r, 6, enca, fmt=MONEY, fill=INPUT_C, align="right")
        box(ws, r, 7, f"=E{r}-F{r}", fmt=MONEY, bold=True, align="right")
        box(ws, r, 8, f"=IF(G{r}<=0,0,MAX(0,$B$3-D{r}))", align="center")
        box(ws, r, 9,
            f'=IF(G{r}<=0,"Soldé",IF(D{r}>$B$3,"À échoir",'
            f'IF(H{r}<=30,"0-30 j",IF(H{r}<=60,"31-60 j",IF(H{r}<=90,"61-90 j","Plus de 90 j")))))',
            align="center", bold=True)
        ws.row_dimensions[r].height = 22
    box(ws, 14, 4, "TOTAUX", bold=True, fill=LIGHT, align="right")
    box(ws, 14, 5, "=SUM(E6:E13)", fmt=MONEY, bold=True, fill=LIGHT, align="right")
    box(ws, 14, 6, "=SUM(F6:F13)", fmt=MONEY, bold=True, fill=LIGHT, align="right")
    box(ws, 14, 7, "=SUM(G6:G13)", fmt=MONEY, bold=True, fill=LIGHT, align="right")
    box(ws, 14, 8, None, fill=LIGHT)
    box(ws, 14, 9, None, fill=LIGHT)
    # résumé balance âgée
    box(ws, 16, 1, "BALANCE ÂGÉE (soldes)", bold=True, fill=NAVY, color="FFFFFF")
    ws.merge_cells(start_row=16, start_column=1, end_row=16, end_column=3)
    box(ws, 16, 4, "Solde", bold=True, fill=NAVY, color="FFFFFF", align="right")
    box(ws, 16, 5, "% du total", bold=True, fill=NAVY, color="FFFFFF", align="center")
    tranches_res = ["Soldé", "À échoir", "0-30 j", "31-60 j", "61-90 j", "Plus de 90 j"]
    for i, t in enumerate(tranches_res):
        r = 17 + i
        box(ws, r, 1, t, bold=True, fill=LIGHT)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        box(ws, r, 4, f'=SUMIF($I$6:$I$13,"{t}",$G$6:$G$13)', fmt=MONEY, bold=True, align="right")
        box(ws, r, 5, f"=IF($G$14=0,0,D{r}/$G$14)", fmt=PCT, align="center")
    r = 23
    box(ws, r, 1, "Total créances ouvertes", bold=True, fill=LIGHT)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
    box(ws, r, 4, "=SUM(D18:D22)", fmt=MONEY, bold=True, fill=LIGHT, align="right")
    box(ws, r, 5, None, fill=LIGHT)
    r = 24
    box(ws, r, 1, "Taux de recouvrement (encaissé / facturé)", bold=True, fill=LIGHT)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
    box(ws, r, 4, "=F14/E14", fmt=PCT, bold=True, fill=LIGHT, align="right")
    box(ws, r, 5, None, fill=LIGHT)
    r = 25
    box(ws, r, 1, "Créances > 60 jours (à relancer)", bold=True, fill=LIGHT)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
    box(ws, r, 4, '=SUMIF($I$6:$I$13,"61-90 j",$G$6:$G$13)+SUMIF($I$6:$I$13,"Plus de 90 j",$G$6:$G$13)',
        fmt=MONEY, bold=True, fill=RED_C, align="right")
    box(ws, r, 5, None, fill=LIGHT)
    ws.conditional_formatting.add(
        "I6:I13",
        CellIsRule(operator="equal", formula=['"Plus de 90 j"'],
                   fill=PatternFill("solid", bgColor=RED_C), font=Font(color=RED_F, bold=True)))
    ws.conditional_formatting.add(
        "I6:I13",
        CellIsRule(operator="equal", formula=['"61-90 j"'],
                   fill=PatternFill("solid", bgColor=ORANGE_C), font=Font(color=ORANGE_F, bold=True)))
    ws.conditional_formatting.add(
        "I6:I13",
        CellIsRule(operator="equal", formula=['"0-30 j"'],
                   fill=PatternFill("solid", bgColor=ORANGE_C), font=Font(color=ORANGE_F, bold=True)))
    ws.conditional_formatting.add(
        "I6:I13",
        CellIsRule(operator="equal", formula=['"Soldé"'],
                   fill=PatternFill("solid", bgColor=GREEN_C), font=Font(color=GREEN_F, bold=True)))
    ws.conditional_formatting.add(
        "H6:H13",
        CellIsRule(operator="greaterThan", formula=["60"],
                   fill=PatternFill("solid", bgColor=RED_C), font=Font(color=RED_F, bold=True)))
    note(ws, 27, "Lecture : 44,9 % de taux de recouvrement et 8 450 000 de créances > 60 jours → plan de relance : "
                 "Royal Place (108 j) mise en demeure + provision ; Wend-Kuuni SCI (64 j) relance recommandée ; "
                 "Koulsa (19 j) rappel courtois avant échéance de décembre.", 9)
    chart = PieChart()
    chart.title = "Répartition des créances ouvertes par tranche"
    chart.height, chart.width = 8, 14
    data = Reference(ws, min_col=4, min_row=17, max_row=22)
    cats = Reference(ws, min_col=1, min_row=17, max_row=22)
    chart.add_data(data, titles_from_data=False)
    chart.set_categories(cats)
    ws.add_chart(chart, "A29")

    OUT_M2.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_M2)
    return OUT_M2


def main():
    p1 = build_module1()
    p2 = build_module2()
    print(f"OK → {p1}")
    print(f"OK → {p2}")


if __name__ == "__main__":
    main()
