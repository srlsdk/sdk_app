import io
import re
from collections import defaultdict

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

SHEET_NAME = "Suivi heures"

SKIP_NAMES = {
    'Noms', 'semaine', 'jour', 'date',
    'ENT Sadaka', 'Suivi des heures',
}

# Styles partagés
HDR_FILL     = PatternFill("solid", fgColor="1F4E79")
HDR_FONT     = Font(bold=True, color="FFFFFF", name="Arial", size=10)
TOTAL_FILL   = PatternFill("solid", fgColor="D6E4F0")
TOTAL_FONT   = Font(bold=True, name="Arial", size=10)
TOTAL_R_FILL = PatternFill("solid", fgColor="BDD7EE")
GRAND_FILL   = PatternFill("solid", fgColor="9DC3E6")
NORM_FONT    = Font(name="Arial", size=10)
thin         = Side(style='thin', color="AAAAAA")
BORDER       = Border(left=thin, right=thin, top=thin, bottom=thin)
CENTER       = Alignment(horizontal='center', vertical='center')
LEFT         = Alignment(horizontal='left',   vertical='center')


def traiter(input_path: str, mois_label: str = "", log=print) -> bytes:
    """
    input_path : chemin vers le fichier xlsx source (temp dir).
    mois_label : libellé affiché dans le titre (optionnel).
    Retourne le contenu xlsx du récapitulatif en bytes.
    """
    skip_names = SKIP_NAMES | {mois_label} if mois_label else SKIP_NAMES

    wb_src = openpyxl.load_workbook(input_path, data_only=True)
    ws_src = wb_src[SHEET_NAME]

    result = defaultdict(lambda: defaultdict(int))

    for row in ws_src.iter_rows(values_only=True):
        vals = list(row)
        name = vals[1]  # colonne B = nom du salarié
        if not name or str(name).strip() in skip_names:
            continue
        name = str(name).strip()

        for i in range(2, len(vals) - 1):
            v = vals[i]
            if v == 'PRÉ':
                cha = vals[i + 1]
                if cha and str(cha).strip() not in ('X', '', 'None'):
                    result[name][str(cha).strip()] += 1
            elif v == 'CFA':
                result[name]['CFA'] += 1

    chantiers_normaux = sorted({c for emp in result.values() for c in emp if c != 'CFA'})
    all_chantiers     = chantiers_normaux + ['CFA']
    all_noms          = sorted(result.keys())
    total_col         = len(all_chantiers) + 2

    log(f"{len(all_noms)} salarié(s), {len(all_chantiers)} chantier(s) (dont CFA)")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Récap chantiers"

    CFA_HDR_FILL = PatternFill("solid", fgColor="7030A0")
    CFA_FILL     = PatternFill("solid", fgColor="E2CFED")
    CFA_FONT     = Font(bold=True, name="Arial", size=10, color="7030A0")

    def header_cell(cell, value, fill=None):
        cell.value     = value
        cell.font      = HDR_FONT
        cell.fill      = fill or HDR_FILL
        cell.alignment = CENTER
        cell.border    = BORDER

    last_col = openpyxl.utils.get_column_letter(total_col)
    ws.merge_cells(f'A1:{last_col}1')
    t = ws['A1']
    t.value     = f"Récap jours travaillés par chantier — {mois_label}"
    t.font      = Font(bold=True, name="Arial", size=13, color="1F4E79")
    t.alignment = CENTER
    ws.row_dimensions[1].height = 28

    header_cell(ws.cell(2, 1), "Salarié")
    for j, cha in enumerate(all_chantiers, 2):
        fill = CFA_HDR_FILL if cha == 'CFA' else HDR_FILL
        header_cell(ws.cell(2, j), cha, fill=fill)
    header_cell(ws.cell(2, total_col), "TOTAL")
    ws.row_dimensions[2].height = 22

    for i, nom in enumerate(all_noms, 3):
        nc = ws.cell(i, 1, nom)
        nc.font      = NORM_FONT
        nc.alignment = LEFT
        nc.border    = BORDER

        row_total = 0
        for j, cha in enumerate(all_chantiers, 2):
            val = result[nom].get(cha, 0)
            row_total += val
            cell = ws.cell(i, j, val if val > 0 else "")
            cell.alignment = CENTER
            cell.border    = BORDER

            if cha == 'CFA':
                cell.font = CFA_FONT if val > 0 else NORM_FONT
                if val > 0:
                    cell.fill = CFA_FILL
            else:
                cell.font = NORM_FONT
                if val > 0:
                    k = min(val / 22, 1.0)
                    r = int(214 - k * 100)
                    g = int(228 - k * 100)
                    b = int(255 - k * 50)
                    cell.fill = PatternFill("solid", fgColor=f"{r:02X}{g:02X}{b:02X}")

        tc = ws.cell(i, total_col, row_total)
        tc.font      = TOTAL_FONT
        tc.fill      = TOTAL_FILL
        tc.alignment = CENTER
        tc.border    = BORDER
        ws.row_dimensions[i].height = 18

    total_row = len(all_noms) + 3
    ws.cell(total_row, 1, "TOTAL").font      = TOTAL_FONT
    ws.cell(total_row, 1).fill      = TOTAL_R_FILL
    ws.cell(total_row, 1).alignment = CENTER
    ws.cell(total_row, 1).border    = BORDER

    grand_total = 0
    for j, cha in enumerate(all_chantiers, 2):
        col_total = sum(result[nom].get(cha, 0) for nom in all_noms)
        grand_total += col_total
        c = ws.cell(total_row, j, col_total)
        c.font      = TOTAL_FONT
        c.fill      = TOTAL_R_FILL
        c.alignment = CENTER
        c.border    = BORDER

    gt = ws.cell(total_row, total_col, grand_total)
    gt.font      = TOTAL_FONT
    gt.fill      = GRAND_FILL
    gt.alignment = CENTER
    gt.border    = BORDER
    ws.row_dimensions[total_row].height = 20

    ws.column_dimensions['A'].width = 26
    for j in range(2, total_col + 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = 11
    ws.freeze_panes = 'B3'

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


# ─────────────────────────────────────────────────────────────────────────────
# RÉCAP MULTI-MOIS PAR CHANTIER
# ─────────────────────────────────────────────────────────────────────────────

_MONTH_MAP = [
    (r"janv",      "Janvier"),
    (r"f[ée]v",    "Février"),
    (r"mars",      "Mars"),
    (r"avr",       "Avril"),
    (r"mai",       "Mai"),
    (r"juin",      "Juin"),
    (r"juil",      "Juillet"),
    (r"ao[uû]t",   "Août"),
    (r"sept",      "Septembre"),
    (r"oct",       "Octobre"),
    (r"nov",       "Novembre"),
    (r"d[ée]c",    "Décembre"),
]


def guess_month_label(filename: str, sheet_title: str = "") -> str:
    """
    Devine un libellé de mois à partir du nom d'onglet du fichier source
    (ex: 'Fevrier.26') ou, à défaut, du nom de fichier
    (ex: '01_recap_chantiers_janv.xlsx' -> 'Janvier').
    """
    if sheet_title and sheet_title.strip().lower() != "récap chantiers":
        return sheet_title.strip()

    name = filename.lower()
    for pattern, label in _MONTH_MAP:
        if re.search(pattern, name):
            return label
    return filename


def _read_recap_file(path: str):
    """
    Lit un fichier 'Récap chantiers' (généré par traiter()) et retourne :
      - le nom du premier onglet (pour deviner le libellé du mois)
      - une liste de chantiers (dans l'ordre des colonnes, CFA inclus)
      - un dict {salarié: {chantier: valeur}}
    """
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[wb.sheetnames[0]]
    rows = list(ws.iter_rows(values_only=True))

    header = rows[1]  # ligne 2 = en-têtes (Salarié, chantiers..., TOTAL)
    chantiers = [str(c).strip() for c in header[1:-1] if c is not None]

    data = {}
    for row in rows[2:]:
        if not row or row[0] is None:
            continue
        name = str(row[0]).strip()
        if name.upper() == "TOTAL":
            continue
        vals = {}
        for j, cha in enumerate(chantiers, 1):
            v = row[j] if j < len(row) else None
            if isinstance(v, (int, float)) and v:
                vals[cha] = v
        data[name] = vals

    return wb.sheetnames[0], chantiers, data


def traiter_multi(fichiers, log=print) -> bytes:
    """
    fichiers : liste de tuples (mois_label, chemin_fichier), dans l'ordre
               chronologique souhaité pour les colonnes.
    Retourne un classeur xlsx (bytes) avec un onglet par chantier :
      lignes = salariés, colonnes = mois, + colonne TOTAL, + ligne TOTAL.
    """
    # data[chantier][salarié][mois] = valeur
    data = defaultdict(lambda: defaultdict(dict))
    mois_labels = []

    for mois_label, path in fichiers:
        if mois_label not in mois_labels:
            mois_labels.append(mois_label)
        _, chantiers, employe_vals = _read_recap_file(path)
        for name, vals in employe_vals.items():
            for cha, v in vals.items():
                data[cha][name][mois_label] = v

    all_chantiers = sorted(data.keys(), key=lambda c: (c == "CFA", c))
    log(f"{len(mois_labels)} mois, {len(all_chantiers)} chantier(s)")

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    RESERVED_TITLES = {"history"}

    def safe_title(name: str) -> str:
        # Excel : 31 caractères max, pas de : \ / ? * [ ]
        # et un nom d'onglet ne peut pas commencer/finir par une apostrophe.
        cleaned = re.sub(r'[:\\/?*\[\]]', '-', str(name))
        cleaned = cleaned.strip().strip("'").strip()
        cleaned = cleaned[:31]
        if not cleaned or cleaned.lower() in RESERVED_TITLES:
            cleaned = "Chantier"
        return cleaned

    def clean_text(value):
        # Retire les caractères de contrôle illégaux en XML (hors \t \n \r)
        if not isinstance(value, str):
            return value
        return "".join(
            ch for ch in value
            if ch in ("\t", "\n", "\r") or ord(ch) >= 0x20
        )

    used_titles = set()

    for cha in all_chantiers:
        title = safe_title(cha)
        base_title = title
        n = 2
        while title in used_titles:
            title = f"{base_title[:28]}_{n}"
            n += 1
        used_titles.add(title)

        ws = wb.create_sheet(title=title)

        employes = sorted(data[cha].keys())
        total_col = len(mois_labels) + 2

        last_col_letter = openpyxl.utils.get_column_letter(total_col)
        ws.merge_cells(f'A1:{last_col_letter}1')
        t = ws['A1']
        t.value     = clean_text(f"Récap jours travaillés — Chantier {cha}")
        t.font      = Font(bold=True, name="Arial", size=13, color="1F4E79")
        t.alignment = CENTER
        ws.row_dimensions[1].height = 28

        def header_cell(cell, value):
            cell.value     = clean_text(value)
            cell.font      = HDR_FONT
            cell.fill      = HDR_FILL
            cell.alignment = CENTER
            cell.border    = BORDER

        header_cell(ws.cell(2, 1), "Salarié")
        for j, mois in enumerate(mois_labels, 2):
            header_cell(ws.cell(2, j), mois)
        header_cell(ws.cell(2, total_col), "TOTAL")
        ws.row_dimensions[2].height = 22

        for i, nom in enumerate(employes, 3):
            nc = ws.cell(i, 1, clean_text(nom))
            nc.font      = NORM_FONT
            nc.alignment = LEFT
            nc.border    = BORDER

            row_total = 0
            for j, mois in enumerate(mois_labels, 2):
                val = data[cha][nom].get(mois, 0)
                row_total += val
                cell = ws.cell(i, j, val if val > 0 else "")
                cell.font      = NORM_FONT
                cell.alignment = CENTER
                cell.border    = BORDER
                if val > 0:
                    k = min(val / 22, 1.0)
                    r = int(214 - k * 100)
                    g = int(228 - k * 100)
                    b = int(255 - k * 50)
                    cell.fill = PatternFill("solid", fgColor=f"{r:02X}{g:02X}{b:02X}")

            tc = ws.cell(i, total_col, row_total)
            tc.font      = TOTAL_FONT
            tc.fill      = TOTAL_FILL
            tc.alignment = CENTER
            tc.border    = BORDER
            ws.row_dimensions[i].height = 18

        total_row = len(employes) + 3
        ws.cell(total_row, 1, "TOTAL").font   = TOTAL_FONT
        ws.cell(total_row, 1).fill      = TOTAL_R_FILL
        ws.cell(total_row, 1).alignment = CENTER
        ws.cell(total_row, 1).border    = BORDER

        grand_total = 0
        for j, mois in enumerate(mois_labels, 2):
            col_total = sum(data[cha][nom].get(mois, 0) for nom in employes)
            grand_total += col_total
            c = ws.cell(total_row, j, col_total)
            c.font      = TOTAL_FONT
            c.fill      = TOTAL_R_FILL
            c.alignment = CENTER
            c.border    = BORDER

        gt = ws.cell(total_row, total_col, grand_total)
        gt.font      = TOTAL_FONT
        gt.fill      = GRAND_FILL
        gt.alignment = CENTER
        gt.border    = BORDER
        ws.row_dimensions[total_row].height = 20

        ws.column_dimensions['A'].width = 26
        for j in range(2, total_col + 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = 11
        ws.freeze_panes = 'B3'

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()
