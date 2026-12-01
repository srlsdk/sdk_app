"""
core/saisie_situation.py
-------------------------
Extraction des factures de situation (clients) depuis un PDF mensuel
SADAKA, et génération directe d'un fichier Excel "SUIVI DU CA" sans modèle externe.

Logique métier identique adaptée pour être appelée depuis Streamlit avec entrées/sorties en mémoire.
"""

import io
import base64
from pathlib import Path

import anthropic
from pypdf import PdfReader, PdfWriter
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from core.api_utils import ERROR_MARK, ExtractionError, create_message, dedupe_rows, error_summary
from core.config import HAIKU_MODEL

# ─────────────────────────────────────────────────────────────────────────────
# CONFIGURATION
# ─────────────────────────────────────────────────────────────────────────────

SHEET_NAME = "SUIVI DU CA"

MAX_TOKENS = 8192
# Un PDF envoyé en entier à l'API est limité (32 Mo par requête, et 100 pages ou moins selon
# le modèle) : au-delà de ces seuils prudents, le PDF est découpé par groupes de pages.
PAGES_PER_REQUEST = 20
MAX_PDF_BYTES = 18 * 1024 * 1024       # taille brute max d'un PDF envoyé (base64 ≈ +33 %)
OVERLAP_PAGES = 1                      # recouvrement entre deux groupes de pages

FACTURE_FIELDS = [
    "client", "affaire", "date_facture", "num_situation", "num_facture",
    "montant_ht", "tva_montant", "montant_ttc", "rg_ht", "penalites", "prorata_ht",
]

# La ligne 5 contient désormais les en-têtes détaillés, la première ligne de données est la 6
FIRST_DATA_ROW = 6

# Mapping colonnes Excel -> clés JSON (Basé sur la structure de votre PJ)
# Colonne 1: Client, 2: Affaire, 3: Date facture, 4: N° Situation/commande, 5: n°fact, etc.
COLUMN_MAPPING = {
    1: "client",
    2: "affaire",
    3: "date_facture",
    4: "num_situation",
    5: "num_facture",
    6: "montant_ht",
    7: "tva_montant",
    8: "montant_ttc",
    9: "rg_ht",
    13: "prorata_ht",
    11: "penalites", # Ajusté selon les en-têtes standard
}

SYSTEM_PROMPT = """
Tu es un expert en comptabilité BTP française. Tu analyses des factures de
situation de travaux (PDF) émises par l'entreprise SADAKA.

Pour CHAQUE facture présente dans le document, extrais les informations
demandées en appelant l'outil `enregistrer_factures` (un élément par facture).

Règles importantes :
- "montant_ht" et "tva_montant" correspondent à la situation HT du mois (colonne
  "Situation HT du mois" / dernière colonne du tableau), pas au total cumulé
  ni au montant du marché.
- "montant_ttc" correspond au net à payer / montant de la situation du mois
  (dernière colonne "MONTANT TTC NET A PAYER" ou équivalent), pas au cumulé.
- "rg_ht" = retenue de garantie du mois (situation du mois), 0 si absente.
- "prorata_ht" = part de prorata HT/TTC du mois, 0 si absente.
- "penalites" = pénalités du mois, 0 si absentes.
- Pour les factures sans tableau de situation (factures simples), utilise le
  montant HT, la TVA et le montant TTC de la facture ; rg_ht, penalites et
  prorata_ht = 0.
- Si une valeur n'est pas applicable, mets 0 pour les nombres et "N/A" pour
  num_situation si non précisé.
"""

USER_PROMPT = "Extrais toutes les factures présentes dans ce document."

EXTRACTION_TOOL = {
    "name": "enregistrer_factures",
    "description": "Enregistre la liste structurée des factures de situation extraites du document.",
    "input_schema": {
        "type": "object",
        "properties": {
            "factures": {
                "type": "array",
                "description": "Une entrée par facture présente dans le document.",
                "items": {
                    "type": "object",
                    "properties": {
                        "client": {"type": "string", "description": "Nom du destinataire (donneur d'ordre)"},
                        "affaire": {"type": "string", "description": "Nom du chantier / affaire"},
                        "date_facture": {"type": "string", "description": "Date de la facture au format DD/MM/YYYY"},
                        "num_situation": {"type": "string", "description": "Numéro de situation (ex: '13', '2', 'N/A')"},
                        "num_facture": {"type": "string", "description": "Numéro de facture (ex: '2026/34')"},
                        "montant_ht": {"type": "number", "description": "Situation HT du mois"},
                        "tva_montant": {"type": "number", "description": "TVA de la situation du mois"},
                        "montant_ttc": {"type": "number", "description": "Net à payer / montant TTC de la situation du mois"},
                        "rg_ht": {"type": "number", "description": "Retenue de garantie du mois (0 si absente)"},
                        "penalites": {"type": "number", "description": "Pénalités du mois (0 si absentes)"},
                        "prorata_ht": {"type": "number", "description": "Prorata du mois (0 si absent)"},
                    },
                    "required": FACTURE_FIELDS,
                },
            }
        },
        "required": ["factures"],
    },
}


def _factures_from_response(msg) -> list:
    for block in msg.content:
        if getattr(block, "type", None) == "tool_use" and getattr(block, "name", None) == "enregistrer_factures":
            factures = (getattr(block, "input", None) or {}).get("factures", [])
            return factures if isinstance(factures, list) else []
    return []


def _slice_pdf(reader: PdfReader, start: int, end: int) -> bytes:
    """Extrait les pages start..end (numérotées à partir de 1) dans un nouveau PDF."""
    writer = PdfWriter()
    for i in range(start - 1, end):
        writer.add_page(reader.pages[i])
    buf = io.BytesIO()
    writer.write(buf)
    return buf.getvalue()


def _extract_range(ctx: dict, start: int, end: int) -> list:
    """Envoie les pages start..end ; redécoupe si le PDF est trop gros ou la réponse tronquée."""
    nb_pages = ctx["nb_pages"]
    label = f"page {start}" if start == end else f"pages {start}-{end}"
    whole = start == 1 and end == nb_pages

    # le fichier d'origine est envoyé tel quel quand il est assez petit (meilleure fidélité)
    data = ctx["original"] if whole and len(ctx["original"]) <= MAX_PDF_BYTES else None
    if data is None:
        try:
            data = _slice_pdf(ctx["reader"], start, end)
        except Exception as e:
            ctx["errors"].append(f"{label} : découpage du PDF impossible ({type(e).__name__}: {e})")
            return []

    if len(data) > MAX_PDF_BYTES:
        if start < end:
            mid = (start + end) // 2
            ctx["log"](f"     {label} trop volumineuses ({len(data) / 1e6:.0f} Mo) → découpage en 2 parties...")
            return _extract_range(ctx, start, mid) + _extract_range(ctx, mid + 1, end)
        ctx["errors"].append(f"{label} : page trop volumineuse ({len(data) / 1e6:.0f} Mo) pour l'API")
        return []

    intro = USER_PROMPT if whole else f"{USER_PROMPT} (pages {start} à {end} sur {nb_pages} du fichier)"
    try:
        msg = create_message(
            ctx["client"],
            ctx["log"],
            model=HAIKU_MODEL,
            max_tokens=MAX_TOKENS,
            system=SYSTEM_PROMPT,
            tools=[EXTRACTION_TOOL],
            tool_choice={"type": "tool", "name": "enregistrer_factures"},
            messages=[{
                "role": "user",
                "content": [
                    {
                        "type": "document",
                        "source": {
                            "type": "base64",
                            "media_type": "application/pdf",
                            "data": base64.standard_b64encode(data).decode("ascii"),
                        },
                    },
                    {"type": "text", "text": intro},
                ],
            }],
        )
    except ExtractionError as e:
        ctx["errors"].append(f"{label} : {e}")
        return []

    if getattr(msg, "stop_reason", None) != "max_tokens":
        return _factures_from_response(msg)

    if start < end:
        mid = (start + end) // 2
        ctx["log"](f"     {label} : réponse tronquée → nouvelle lecture en {start}-{mid} et {mid + 1}-{end}...")
        return _extract_range(ctx, start, mid) + _extract_range(ctx, mid + 1, end)

    ctx["errors"].append(f"{label} : réponse tronquée malgré le découpage page par page")
    return []


def _plan_ranges(nb_pages: int, pdf_size: int) -> list:
    """Un seul envoi si le PDF est court et léger, sinon des groupes de pages qui se recouvrent."""
    if nb_pages <= PAGES_PER_REQUEST and pdf_size <= MAX_PDF_BYTES:
        return [(1, nb_pages)]
    step = max(PAGES_PER_REQUEST - OVERLAP_PAGES, 1)
    ranges, start = [], 1
    while start <= nb_pages:
        end = min(start + PAGES_PER_REQUEST - 1, nb_pages)
        ranges.append((start, end))
        if end >= nb_pages:
            break
        start += step
    return ranges


def extraire_donnees_pdf(pdf_path: str, api_key: str, log=print) -> tuple:
    """Envoie le PDF à Claude et retourne (factures, erreurs)."""
    errors = []
    original = Path(pdf_path).read_bytes()

    try:
        reader = PdfReader(io.BytesIO(original))
        if reader.is_encrypted:
            return [], ["PDF protégé par mot de passe : impossible à lire"]
        nb_pages = len(reader.pages)
    except Exception as e:
        return [], [f"PDF illisible ({type(e).__name__}: {e})"]

    if nb_pages == 0:
        return [], ["PDF vide (0 page)"]

    # max_retries réduit : les attentes et nouvelles tentatives sont gérées dans api_utils
    client = anthropic.Anthropic(api_key=api_key, timeout=120.0, max_retries=2)
    ctx = {"client": client, "reader": reader, "original": original,
           "nb_pages": nb_pages, "log": log, "errors": errors}

    ranges = _plan_ranges(nb_pages, len(original))
    if len(ranges) > 1:
        log(f"{nb_pages} pages ({len(original) / 1e6:.1f} Mo) → {len(ranges)} envois (recouvrement {OVERLAP_PAGES} page)")

    factures = []
    for i, (start, end) in enumerate(ranges, 1):
        if len(ranges) > 1:
            log(f"Envoi {i}/{len(ranges)} : pages {start}-{end}...")
        factures.extend(_extract_range(ctx, start, end))

    # une même facture vue dans deux envois (recouvrement) est fusionnée
    avant = len(factures)
    factures = dedupe_rows(factures, ("num_facture",), FACTURE_FIELDS)
    if avant > len(factures):
        log(f"{avant - len(factures)} doublon(s) fusionné(s)")

    if not factures and not errors:
        errors.append("aucune facture extraite (document vide ou non reconnu)")
    return factures, errors


def initialiser_structure_excel() -> Workbook:
    """Crée un Workbook openpyxl avec la structure exacte du fichier SUIVI fourni en PJ."""
    wb = Workbook()
    ws = wb.active
    ws.title = SHEET_NAME
    
    # Styles
    font_main_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    font_sub_header = Font(name="Calibri", size=10, italic=True)
    font_col_header = Font(name="Calibri", size=10, bold=True)
    
    fill_blue = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
    fill_light_gray = PatternFill(start_color="EFEFEF", end_color="EFEFEF", fill_type="solid")
    
    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_left = Alignment(horizontal="left", vertical="center")
    
    thin_border_side = Side(style="thin", color="D9D9D9")
    border_all = Border(left=thin_border_side, right=thin_border_side, top=thin_border_side, bottom=thin_border_side)

    # Ligne 1 : En-têtes généraux de rapprochement
    ws.cell(row=1, column=1, value="Facturation mensuelle").font = Font(name="Calibri", size=12, bold=True)
    ws.cell(row=1, column=14, value="Encaissement").font = Font(name="Calibri", size=11, bold=True)
    ws.cell(row=1, column=16, value="Solde créance TTC").font = Font(name="Calibri", size=11, bold=True)

    # Ligne 3 : Sous-catégories (ex: Dont)
    ws.cell(row=3, column=7, value="Dont").font = font_sub_header
    ws.cell(row=3, column=7).alignment = align_center

    # Ligne 5 : En-têtes de colonnes officiels
    headers = [
        "Client", "Affaire", "Date facture", "N° Situation / commande", "n°fact", 
        "HT", "Dont TVA", "TTC", "RG HT", "TVA RG", "Penalites", "TVA Prorata", 
        "Prorata HT", "Date Valeur banque", "Mode Rglmt", "STD / DGD", "RG", "TTC", "EG / PROMO"
    ]
    
    ws.row_dimensions[5].height = 28
    for col_idx, text in enumerate(headers, 1):
        cell = ws.cell(row=5, column=col_idx, value=text)
        cell.font = font_main_header if col_idx <= 13 else font_col_header
        cell.fill = fill_blue if col_idx <= 13 else fill_light_gray
        cell.alignment = align_center
        cell.border = border_all

    return wb


def generer_excel_sans_template(factures: list) -> bytes:
    """Génère le contenu du fichier Excel directement en mémoire."""
    wb = initialiser_structure_excel()
    ws = wb[SHEET_NAME]

    thin_border_side = Side(style="thin", color="E0E0E0")
    border_data = Border(left=thin_border_side, right=thin_border_side, top=thin_border_side, bottom=thin_border_side)
    
    # Formats Excel de cellule
    format_currency = '#,##0.00 €'
    format_date = 'YYYY-MM-DD'

    for i, facture in enumerate(factures):
        row_idx = FIRST_DATA_ROW + i
        ws.row_dimensions[row_idx].height = 20

        for col_idx in range(1, 20):  # Initialisation des bordures de la ligne de données
            ws.cell(row=row_idx, column=col_idx).border = border_data

        for col, key in COLUMN_MAPPING.items():
            cell = ws.cell(row=row_idx, column=col)
            value = facture.get(key)

            if col in (1, 2, 4, 5):  # Textes
                cell.value = "" if value is None else str(value)
                cell.alignment = Alignment(horizontal="left", vertical="center")
                if col == 1 and cell.value.startswith(ERROR_MARK):
                    cell.font = Font(name="Calibri", size=10, bold=True, color="9C0006")
                    cell.fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
            elif col == 3:  # Dates
                cell.value = value if value else None
                cell.number_format = format_date
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:  # Données financières (Floats)
                try:
                    cell.value = float(value) if value not in (None, "") else 0.0
                except (TypeError, ValueError):
                    cell.value = 0.0
                cell.number_format = format_currency
                cell.alignment = Alignment(horizontal="right", vertical="center")

    # Ajustement automatique de la largeur des colonnes pour la lisibilité
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.row >= 5 and cell.value:
                max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = max(max_len + 4, 12)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def traiter(pdf_path: str, api_key: str, log=print) -> tuple:
    """
    Point d'entrée principal (ne prend plus de template_path).
    Retourne (xlsx_bytes, erreurs) : le contenu xlsx complet et la liste des problèmes rencontrés.
    Si des problèmes sont survenus, une ligne rouge est ajoutée dans l'Excel.
    """
    log(f"Lecture du PDF par Claude ({HAIKU_MODEL})...")
    factures, erreurs = extraire_donnees_pdf(pdf_path, api_key, log=log)
    log(f"{len(factures)} facture(s) extraite(s).")
    for e in erreurs:
        log(f"[PROBLÈME] {e}")

    if erreurs:
        factures = factures + [{"client": error_summary(Path(pdf_path).name, erreurs)}]

    log("Génération du fichier Excel de Suivi...")
    return generer_excel_sans_template(factures), erreurs
