"""
core/saisie_facture.py
----------------------
Extraction de factures fournisseurs (BL) depuis un ou plusieurs PDF,
avec lecture visuelle par Claude en secours pour les PDF scannés,
et génération d'un fichier Excel récapitulatif.

Adapté pour Streamlit (entrées/sorties en mémoire) avec :
- 1 traitement principal par PDF (pas de découpage arbitraire tous les 15 pages)
- parallélisation sur les fichiers PDF (1 PDF = 1 fournisseur dans la grande majorité des cas)
- redécoupage automatique uniquement si `stop_reason == "max_tokens"`
- post-traitement léger : propagation de l'échéance par facture et normalisation des communes
"""

import base64
import io
import re
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path

import anthropic
import pandas as pd
import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from core.config import HAIKU_MODEL

# --- dépendances conversion PDF -> images (optionnelles) -----------------------
PDF_RENDER_AVAILABLE = False
try:
    from pdf2image import convert_from_path, pdfinfo_from_path
    PDF_RENDER_AVAILABLE = True
except ImportError:
    pass

# --- constantes ------------------------------------------------------------------
MODEL      = HAIKU_MODEL
MAX_TOKENS = 8192
RETRY_WAIT = 5

MIN_CHARS_PER_PAGE_NATIVE = 300
SAMPLE_PAGES_NATIVE       = 3
MAX_TEXT_CHARS            = 400_000
MAX_VISION_PAGES_DIRECT   = 25
VISION_SUBCHUNK_PAGES     = 8

PDF_WORKERS    = 4
RENDER_THREADS = 4
VISION_DPI     = 160

COMMUNE_ALIASES = {
    "CLICHY": "CLICHY-SOUS-BOIS",
    "93390 CLICHY": "CLICHY-SOUS-BOIS",
    "PAVILLONS": "LES PAVILLONS-SOUS-BOIS",
    "PAVILLONS-SOUS-BOIS": "LES PAVILLONS-SOUS-BOIS",
    "93320 PAVILLONS": "LES PAVILLONS-SOUS-BOIS",
    "BOIS COLOMBES": "BOIS-COLOMBES",
    "ST-CYR": "SAINT-CYR-L'ÉCOLE",
    "SAINT-CYR-L'ECOLE": "SAINT-CYR-L'ÉCOLE",
    "SAINT-CYR-L'ÉCOLE": "SAINT-CYR-L'ÉCOLE",
    "KREMLIN-BICETRE": "LE KREMLIN-BICÊTRE",
    "LE KREMLIN-BICETRE": "LE KREMLIN-BICÊTRE",
    "LE KREMLIN-BICÊTRE": "LE KREMLIN-BICÊTRE",
    "BRUYERES": "BRUYÈRES-SUR-OISE",
    "BRUYERES-SUR-OISE": "BRUYÈRES-SUR-OISE",
}

COLUMNS = [
    "Fournisseur",
    "Chantiers",
    "Bon de Livraison",
    "Date BL",
    "N° de Facture",
    "Date Facture",
    "Échéance",
    "Total H.T",
    "Total T.T.C",
]

SYSTEM_PROMPT = """Tu es un expert en extraction de données de factures françaises (secteur BTP / plomberie / chauffage).

Le document fourni correspond en général à un fournisseur unique. Extrais les bons de livraison (BL) en appelant l'outil `enregistrer_bons_livraison`.

Chaque élément de `bons_livraison` représente UN bon de livraison (BL).
Si une facture regroupe plusieurs BLs (lignes "TOTAL H.T" ou "Total du BL" distincts) → UNE entrée par BL.
Si une facture n'a qu'un seul BL → une seule entrée.

RÈGLES CRITIQUES POUR LE CHAMP 'chantier' :
- Déduis le chantier depuis l'adresse de livraison (code postal + ville).
- Tu dois TOUJOURS retourner le NOM OFFICIEL COMPLET de la commune en MAJUSCULES.
- Exemples de normalisation obligatoire :
  "93390 CLICHY" ou "CLICHY" -> "CLICHY-SOUS-BOIS"
  "93320 PAVILLONS" ou "PAVILLONS" -> "LES PAVILLONS-SOUS-BOIS"
  "92270 BOIS COLOMBES" -> "BOIS-COLOMBES"
  "95290 L'ISLE-ADAM" -> "L'ISLE-ADAM"
  "95610 ERAGNY" -> "ERAGNY"
  "92150 SURESNES" -> "SURESNES"
  "93420 VILLEPINTE" -> "VILLEPINTE"
  "93700 DRANCY" -> "DRANCY"
  "92170 VANVES" -> "VANVES"
  "92220 BAGNEUX" -> "BAGNEUX"
  "95800 CERGY" -> "CERGY"

AUTRES RÈGLES :
- Pour H-TUBE (factures multi-pages) : chaque BL a sa ligne "TOTAL H.T xxx".
  Le TTC = HT × 1,20. L'échéance en bas de la dernière page s'applique à TOUS les BLs.
  Si un BL s'étale sur 2 pages, attribue le montant à l'adresse de la 1re page.
- Si le même numéro de BL apparaît plusieurs fois, ne crée qu'UNE seule entrée.
- Si une valeur est introuvable → null.
- Si le total HT est 0,00 → null.
"""

EXTRACTION_TOOL = {
    "name": "enregistrer_bons_livraison",
    "description": "Enregistre la liste structurée des bons de livraison extraits des factures.",
    "input_schema": {
        "type": "object",
        "properties": {
            "bons_livraison": {
                "type": "array",
                "description": "Liste des bons de livraison extraits (un élément par BL).",
                "items": {
                    "type": "object",
                    "properties": {
                        "fournisseur": {
                            "type": ["string", "null"],
                            "description": "Nom commercial du fournisseur",
                        },
                        "chantier": {
                            "type": ["string", "null"],
                            "description": "Nom officiel complet de la commune en MAJUSCULES",
                        },
                        "bon_livraison": {
                            "type": ["string", "null"],
                            "description": "Numéro du BL (ou numéro de commande si pas de BL explicite)",
                        },
                        "date_bl": {
                            "type": ["string", "null"],
                            "description": "Date du BL au format DD/MM/YYYY",
                        },
                        "num_facture": {
                            "type": ["string", "null"],
                            "description": "Numéro de facture",
                        },
                        "date_facture": {
                            "type": ["string", "null"],
                            "description": "Date de la facture au format DD/MM/YYYY",
                        },
                        "echeance": {
                            "type": ["string", "null"],
                            "description": "Date d'échéance DD/MM/YYYY — cherche sur TOUTES les pages",
                        },
                        "total_ht": {
                            "type": ["number", "null"],
                            "description": "Total HT du BL en nombre décimal",
                        },
                        "total_ttc": {
                            "type": ["number", "null"],
                            "description": "Total TTC du BL en nombre décimal",
                        },
                    },
                    "required": [
                        "fournisseur",
                        "chantier",
                        "bon_livraison",
                        "date_bl",
                        "num_facture",
                        "date_facture",
                        "echeance",
                        "total_ht",
                        "total_ttc",
                    ],
                },
            }
        },
        "required": ["bons_livraison"],
    },
}


# --- extraction texte native (pdfplumber avec détection rapide de scan) -----------
def extract_pdf_text_native(pdf_path: Path) -> tuple:
    pages_text = []
    chars_par_page = []
    with pdfplumber.open(str(pdf_path)) as pdf:
        nb_pages = len(pdf.pages)
        if nb_pages == 0:
            return "", 0

        sample_count = min(SAMPLE_PAGES_NATIVE, nb_pages)
        for i in range(sample_count):
            text = pdf.pages[i].extract_text(x_tolerance=2, y_tolerance=2) or ""
            pages_text.append(f"=== PAGE {i + 1} ===\n{text}")
            chars_par_page.append(len(text.strip()))

        sample_avg = sum(chars_par_page) / sample_count
        sample_empty = sum(1 for c in chars_par_page if c < 50)
        if sample_avg < MIN_CHARS_PER_PAGE_NATIVE or sample_empty > sample_count * 0.5:
            return "", nb_pages

        for i in range(sample_count, nb_pages):
            text = pdf.pages[i].extract_text(x_tolerance=2, y_tolerance=2) or ""
            pages_text.append(f"=== PAGE {i + 1} ===\n{text}")
            chars_par_page.append(len(text.strip()))

    full = "\n".join(pages_text)
    moyenne = sum(chars_par_page) / nb_pages
    pages_vides = sum(1 for c in chars_par_page if c < 50)

    if moyenne < MIN_CHARS_PER_PAGE_NATIVE or pages_vides > nb_pages * 0.5:
        return "", nb_pages

    return full, nb_pages


# --- conversion PDF scanné -> images base64 -------------------------------------
def _render_pdf_pages_b64(pdf_path: Path, start_page: int, end_page: int) -> list:
    """Convertit une plage de pages PDF en JPEG base64 pour l'API Claude Vision."""
    images = convert_from_path(
        str(pdf_path),
        dpi=VISION_DPI,
        fmt="jpeg",
        first_page=start_page,
        last_page=end_page,
        grayscale=True,
        thread_count=RENDER_THREADS,
    )
    encoded_pages = []
    for offset, img in enumerate(images):
        buf = io.BytesIO()
        img.save(buf, format="JPEG", quality=85, optimize=True)
        b64 = base64.standard_b64encode(buf.getvalue()).decode("utf-8")
        encoded_pages.append((start_page + offset, b64))
    return encoded_pages


# --- appel Claude (1 appel global par PDF, redécoupage uniquement si max_tokens) -
def _extract_rows_from_tool_response(msg) -> list:
    """Extrait la liste `bons_livraison` depuis le bloc tool_use renvoyé par Claude."""
    for block in msg.content:
        if getattr(block, "type", None) == "tool_use" and getattr(block, "name", None) == "enregistrer_bons_livraison":
            payload = getattr(block, "input", None) or {}
            rows = payload.get("bons_livraison", [])
            return rows if isinstance(rows, list) else []
    return []


def _call_claude_once(client, user_content, log) -> tuple:
    """
    Appelle l'API Claude avec tool_choice forcé.
    Retourne (rows, truncated) où truncated=True si stop_reason == 'max_tokens'.
    """
    for attempt in range(3):
        try:
            msg = client.messages.create(
                model=MODEL,
                max_tokens=MAX_TOKENS,
                system=SYSTEM_PROMPT,
                tools=[EXTRACTION_TOOL],
                tool_choice={"type": "tool", "name": "enregistrer_bons_livraison"},
                messages=[{
                    "role": "user",
                    "content": user_content,
                }],
            )
            if getattr(msg, "stop_reason", None) == "max_tokens":
                return [], True

            rows = _extract_rows_from_tool_response(msg)
            return rows, False

        except anthropic.APIError as e:
            log(f"     Erreur API (tentative {attempt + 1}/3) : {e}")
            if attempt < 2:
                time.sleep(RETRY_WAIT * (attempt + 1))

    return [], False


def _split_text_by_pages(text: str) -> list:
    parts = re.split(r"(=== PAGE \d+ ===)", text)
    pages = [parts[i] + (parts[i + 1] if i + 1 < len(parts) else "") for i in range(1, len(parts), 2)]
    return pages if pages else [text]


def _extract_from_text_document(client, text: str, filename: str, log, depth: int = 0) -> list:
    """Envoie le document texte complet en un seul appel ; redécoupe uniquement si max_tokens."""
    if depth == 0 and len(text) > MAX_TEXT_CHARS:
        log(f"     Avertissement : texte très long ({len(text)} chars), tronqué à {MAX_TEXT_CHARS}")
        text = text[:MAX_TEXT_CHARS]

    prompt = f"Fichier : {filename}\n\n{text}"
    rows, truncated = _call_claude_once(client, prompt, log)
    if not truncated:
        return rows

    log("     Réponse tronquée (max_tokens) → redécoupage du document en 2 parties...")
    pages = _split_text_by_pages(text)
    if len(pages) > 1:
        mid = len(pages) // 2
        parts = ["".join(pages[:mid]), "".join(pages[mid:])]
    elif len(text) > 2000:
        mid = len(text) // 2
        parts = [text[:mid], text[mid:]]
    else:
        log("     Impossible de redécouper davantage le document.")
        return []

    combined = []
    for part in parts:
        combined.extend(_extract_from_text_document(client, part, filename, log, depth=depth + 1))
    return combined


def _extract_from_vision_pages(client, pdf_path: Path, start_page: int, end_page: int, nb_pages: int, log) -> list:
    """Envoie les pages scannées en un seul appel ; scinde si dépassement ou max_tokens."""
    page_count = end_page - start_page + 1
    if page_count > MAX_VISION_PAGES_DIRECT:
        combined = []
        for s in range(start_page, end_page + 1, VISION_SUBCHUNK_PAGES):
            e = min(s + VISION_SUBCHUNK_PAGES - 1, end_page)
            combined.extend(_extract_from_vision_pages(client, pdf_path, s, e, nb_pages, log))
        return combined

    encoded_pages = _render_pdf_pages_b64(pdf_path, start_page, end_page)
    content_blocks = [
        {
            "type": "text",
            "text": (
                f"Fichier : {pdf_path.name} — pages {start_page} à {end_page} sur {nb_pages}. "
                "Document complet d'un fournisseur : extrais tous les bons de livraison."
            ),
        }
    ]
    for page_num, b64 in encoded_pages:
        content_blocks.append({"type": "text", "text": f"=== PAGE {page_num} ==="})
        content_blocks.append({
            "type": "image",
            "source": {
                "type": "base64",
                "media_type": "image/jpeg",
                "data": b64,
            },
        })

    rows, truncated = _call_claude_once(client, content_blocks, log)
    if not truncated:
        return rows

    if start_page < end_page:
        mid = (start_page + end_page) // 2
        log(f"     Lot pages {start_page}-{end_page} tronqué (max_tokens) → redécoupage en {start_page}-{mid} et {mid + 1}-{end_page}...")
        left = _extract_from_vision_pages(client, pdf_path, start_page, mid, nb_pages, log)
        right = _extract_from_vision_pages(client, pdf_path, mid + 1, end_page, nb_pages, log)
        return left + right

    log(f"     Page {start_page} tronquée malgré le découpage unitaire.")
    return []


# --- post-traitement léger (échéance par facture + normalisation commune) -------
def _postprocess_rows(rows: list) -> list:
    if not rows:
        return []

    echeance_par_facture = {}
    for r in rows:
        fact = str(r.get("num_facture") or "").strip()
        ech = str(r.get("echeance") or "").strip()
        if fact and ech and fact not in echeance_par_facture:
            echeance_par_facture[fact] = ech

    cleaned = []
    for r in rows:
        item = dict(r)
        fact = str(item.get("num_facture") or "").strip()
        if fact and not item.get("echeance") and fact in echeance_par_facture:
            item["echeance"] = echeance_par_facture[fact]

        chantier = item.get("chantier")
        if isinstance(chantier, str) and chantier.strip():
            norm_key = chantier.strip().upper()
            if norm_key in COMMUNE_ALIASES:
                item["chantier"] = COMMUNE_ALIASES[norm_key]
            else:
                item["chantier"] = norm_key

        cleaned.append(item)

    return cleaned


# --- traitement d'un PDF ---------------------------------------------------------------
def process_pdf(pdf_path: Path, client: anthropic.Anthropic, log) -> list:
    """Retourne la liste des lignes (dict) extraites pour ce PDF."""
    log(f"\n  Fichier : {pdf_path.name}")

    text, nb_pages = extract_pdf_text_native(pdf_path)

    if text.strip():
        log(f"     Texte natif extrait ({nb_pages} pages, {len(text)} chars) → appel API ({MODEL})")
        rows = _extract_from_text_document(client, text, pdf_path.name, log)
    else:
        if not PDF_RENDER_AVAILABLE:
            log("     ERREUR : pdf2image / poppler indisponible pour convertir ce PDF scanné.")
            return []

        if nb_pages == 0:
            nb_pages = pdfinfo_from_path(str(pdf_path))["Pages"]

        log(f"     PDF scanné ({nb_pages} page(s)) → lecture visuelle par Claude ({MODEL}, {VISION_DPI} DPI)")
        rows = _extract_from_vision_pages(client, pdf_path, 1, nb_pages, nb_pages, log)

    rows = _postprocess_rows(rows)
    log(f"     → {len(rows)} ligne(s) extraite(s)")
    return rows


# --- export Excel ------------------------------------------------------------------------
def build_excel(rows: list) -> bytes:
    """Construit le fichier Excel récapitulatif et le retourne en bytes."""
    key_map = {
        "fournisseur":   "Fournisseur",
        "chantier":      "Chantiers",
        "bon_livraison": "Bon de Livraison",
        "date_bl":       "Date BL",
        "num_facture":   "N° de Facture",
        "date_facture":  "Date Facture",
        "echeance":      "Échéance",
        "total_ht":      "Total H.T",
        "total_ttc":     "Total T.T.C",
    }

    normalized = []
    for r in rows:
        norm = {}
        for src, dst in key_map.items():
            norm[dst] = r.get(src) or r.get(dst)
        normalized.append(norm)

    df = pd.DataFrame(normalized, columns=COLUMNS)

    wb = Workbook()
    ws = wb.active
    ws.title = "Feuil1"

    hdr_fill  = PatternFill("solid", start_color="1F4E79")
    hdr_font  = Font(bold=True, color="FFFFFF", name="Calibri", size=10)
    hdr_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin      = Side(style="thin", color="AAAAAA")
    border    = Border(left=thin, right=thin, top=thin, bottom=thin)
    col_widths = [20, 18, 22, 12, 22, 14, 12, 13, 13]

    for c_idx, (col_name, width) in enumerate(zip(COLUMNS, col_widths), 1):
        cell = ws.cell(row=1, column=c_idx, value=col_name)
        cell.fill      = hdr_fill
        cell.font      = hdr_font
        cell.alignment = hdr_align
        cell.border    = border
        ws.column_dimensions[get_column_letter(c_idx)].width = width

    ws.row_dimensions[1].height = 28
    ws.freeze_panes = "A2"

    alt_fill    = PatternFill("solid", start_color="EBF3FB")
    normal_fill = PatternFill("solid", start_color="FFFFFF")
    num_font    = Font(name="Calibri", size=10)
    num_align   = Alignment(horizontal="right")

    for r_idx, row in enumerate(df.itertuples(index=False), 2):
        fill = alt_fill if r_idx % 2 == 0 else normal_fill
        for c_idx, value in enumerate(row, 1):
            cell        = ws.cell(row=r_idx, column=c_idx, value=value)
            cell.fill   = fill
            cell.border = border
            cell.font   = num_font
            if c_idx in (8, 9):
                try:
                    cell.value         = float(value) if value is not None else None
                    cell.number_format = "#,##0.00"
                    cell.alignment     = num_align
                except (TypeError, ValueError):
                    pass

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def traiter(pdf_paths: list, api_key: str, log=print) -> bytes:
    """
    Point d'entrée principal.
    pdf_paths : liste de chemins (Path) vers des PDF sur disque (temp dir).
    Retourne le contenu xlsx en bytes.
    """
    if not pdf_paths:
        return build_excel([])

    client = anthropic.Anthropic(api_key=api_key, timeout=120.0, max_retries=5)
    results = [None] * len(pdf_paths)

    def work(idx, path):
        buf = []
        rows = process_pdf(Path(path), client, buf.append)
        return idx, rows, buf

    with ThreadPoolExecutor(max_workers=min(PDF_WORKERS, len(pdf_paths))) as ex:
        futures = [ex.submit(work, i, p) for i, p in enumerate(pdf_paths)]
        for fut in as_completed(futures):
            idx, rows, buf = fut.result()
            results[idx] = rows
            for line in buf:
                log(line)

    all_rows = [r for rows in results if rows for r in rows]
    return build_excel(all_rows)
