"""
Convertisseur PDF <-> Word <-> Excel — Version Pro (Layout & Tables Avancés)
Interface moderne (sv_ttk), traitement par lots, 100% portable.
Utilise pdf2docx, PyMuPDF et tabula-py pour un rendu équivalent à MS Office.
"""

import os
import sys
import queue
import re
import shutil
import colorsys
import threading
import datetime as dtmod
import xml.etree.ElementTree as ET
from decimal import Decimal, ROUND_HALF_UP
from io import BytesIO
from pathlib import Path
from datetime import datetime

import math
import tkinter as tk
from tkinter import font as tkfont
from tkinter import ttk, filedialog, messagebox

import logging
import pandas as pd
from PIL import Image, ImageChops, ImageDraw, ImageTk

# --- Moteurs de conversion avancés ---
from pdf2docx import Converter
import tabula

import openpyxl
from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_UNDERLINE
from docx.enum.section import WD_ORIENT
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from docx.document import Document as _DocxDocument
from docx.table import Table, _Cell
from docx.text.paragraph import Paragraph
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string, get_column_letter

# --- Thème moderne (optionnel) ---
try:
    import sv_ttk

    HAS_SVTTK = True
except ImportError:
    HAS_SVTTK = False

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD

    HAS_TKINTERDND2 = True
except ImportError:
    DND_FILES = None
    TkinterDnD = None
    HAS_TKINTERDND2 = False


# ============================================================
#  IDENTITÉ ET OPTIONS
# ============================================================

APP_NAME = "KODRAX"
APP_VERSION = "0.1"

PDF_WORD_TABLE_ENGINE = True       # PDF->Word : moteur « tableaux fiables » si le PDF contient des tableaux
WORD_EXCEL_INCLUDE_TEXT = True     # Word->Excel : exporter aussi les paragraphes situés hors des tableaux
WORD_EXCEL_CONVERT_NUMBERS = True  # Word->Excel / PDF->Excel : « 1 234,50 » devient un vrai nombre Excel
DECIMAL_SEP = ","                  # Excel->Word : séparateur décimal affiché
THOUSANDS_SEP = "\u00a0"           # Excel->Word : séparateur de milliers affiché (espace insécable)
PAGE_WIDTH_IN, PAGE_HEIGHT_IN, PAGE_MARGIN_IN = 8.27, 11.69, 0.55  # Excel->Word : page A4


# ============================================================
#  GESTION DES CHEMINS — PORTABLE + COMPATIBLE PYINSTALLER
# ============================================================

def resource_path(*parts):
    if hasattr(sys, "_MEIPASS"):
        base_path = sys._MEIPASS
    else:
        base_path = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base_path, *parts)





def setup_portable_java():
    """
    Force l'utilisation du JRE portable embarqué (jre_portable/) au lieu du
    Java éventuellement installé sur la machine. Doit être appelé AVANT tout
    appel à tabula.read_pdf, pour que le sous-processus java lancé par
    tabula-py trouve ce runtime en premier dans le PATH.
    """
    try:
        jre_bin = resource_path("jre_portable", "bin")
        if os.path.isdir(jre_bin):
            os.environ["JAVA_HOME"] = resource_path("jre_portable")
            os.environ["PATH"] = jre_bin + os.pathsep + os.environ.get("PATH", "")
    except Exception:
        logging.getLogger(__name__).exception("Impossible de configurer le JRE portable")


setup_portable_java()

# Logging minimal configuration (application-wide)
logger = logging.getLogger(__name__)
if not logger.handlers:
    handler = logging.StreamHandler()
    fmt = logging.Formatter("%(asctime)s %(levelname)s %(message)s", "%H:%M:%S")
    handler.setFormatter(fmt)
    logger.addHandler(handler)
    logger.setLevel(logging.INFO)


# ============================================================
#  OUTILS COMMUNS (couleurs Excel, formats, valeurs)
# ============================================================

_DEFAULT_THEME = ["FFFFFF", "000000", "E7E6E6", "44546A", "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47"]


def _theme_palette(wb):
    """Palette du thème Excel, dans l'ordre des index de couleur : lt1, dk1, lt2, dk2, accent1..6."""
    try:
        root = ET.fromstring(wb.loaded_theme)
        ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
        scheme = root.find(".//a:clrScheme", ns)
        palette = []
        for name in ("lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6"):
            node = scheme.find(f"a:{name}", ns)[0]
            palette.append((node.get("val") if node.tag.endswith("srgbClr") else node.get("lastClr")).upper())
        return palette
    except Exception:
        return list(_DEFAULT_THEME)


def _apply_tint(hex_color, tint):
    r, g, b = (int(hex_color[i:i + 2], 16) / 255 for i in (0, 2, 4))
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    l = l * (1 + tint) if tint < 0 else l * (1 - tint) + tint
    r, g, b = colorsys.hls_to_rgb(h, min(max(l, 0.0), 1.0), s)
    return "{:02X}{:02X}{:02X}".format(round(r * 255), round(g * 255), round(b * 255))


def _resolve_color(color, theme):
    """Couleur openpyxl (rgb, thème ou indexée) -> 'RRGGBB', ou None si indéterminée."""
    if color is None:
        return None
    try:
        kind = color.type
        if kind == "rgb" and isinstance(color.rgb, str):
            return color.rgb[-6:].upper()
        if kind == "theme":
            base = theme[color.theme]
            return _apply_tint(base, color.tint) if color.tint else base
        if kind == "indexed" and color.indexed is not None and color.indexed < 64:
            from openpyxl.styles.colors import COLOR_INDEX
            return COLOR_INDEX[color.indexed][-6:].upper()
    except Exception:
        pass
    return None


# --- Formats de nombres et de dates (rendu "comme Excel") ---

_FR_MONTHS = ["janvier", "février", "mars", "avril", "mai", "juin", "juillet", "août", "septembre", "octobre",
              "novembre", "décembre"]
_FR_MONTHS_SHORT = ["janv.", "févr.", "mars", "avr.", "mai", "juin", "juil.", "août", "sept.", "oct.", "nov.", "déc."]
_FR_DAYS = ["lundi", "mardi", "mercredi", "jeudi", "vendredi", "samedi", "dimanche"]
_DATE_TOKENS = re.compile(r"yyyy|yy|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s|AM/PM|A/P", re.I)


def _split_sections(fmt):
    sections, buf, in_quote = [], "", False
    for ch in fmt:
        if ch == '"':
            in_quote = not in_quote
        if ch == ";" and not in_quote:
            sections.append(buf)
            buf = ""
        else:
            buf += ch
    sections.append(buf)
    return sections


def _format_datetime(value, fmt):
    if isinstance(value, dtmod.datetime):
        moment = value
    elif isinstance(value, dtmod.date):
        moment = dtmod.datetime.combine(value, dtmod.time())
    elif isinstance(value, dtmod.time):
        moment = dtmod.datetime.combine(dtmod.date(1900, 1, 1), value)
    else:
        return str(value)

    fmt = fmt or "General"
    if fmt.lower() in ("general", "mm-dd-yy"):
        if isinstance(value, dtmod.time):
            return moment.strftime("%H:%M:%S")
        text = moment.strftime("%d/%m/%Y")
        return text + (moment.strftime(" %H:%M:%S") if moment.time() != dtmod.time() else "")

    section = _split_sections(fmt)[0]
    parts, i = [], 0
    while i < len(section):
        ch = section[i]
        if ch == '"':
            j = section.find('"', i + 1)
            j = len(section) if j < 0 else j
            parts.append(("lit", section[i + 1:j]))
            i = j + 1
            continue
        if ch == "\\":
            parts.append(("lit", section[i + 1:i + 2]))
            i += 2
            continue
        if ch == "[":  # [Red], [$-409]... ignorés
            j = section.find("]", i)
            i = (len(section) if j < 0 else j) + 1
            continue
        if ch in "_*":
            i += 2
            continue
        match = _DATE_TOKENS.match(section, i)
        if match:
            parts.append(("tok", match.group(0)))
            i = match.end()
            continue
        parts.append(("lit", ch))
        i += 1

    twelve_hour = any(kind == "tok" and text.upper() in ("AM/PM", "A/P") for kind, text in parts)
    out = []
    for idx, (kind, text) in enumerate(parts):
        if kind == "lit":
            out.append(text)
            continue
        low = text.lower()
        if low in ("m", "mm"):
            prev_tok = next((t.lower() for k, t in reversed(parts[:idx]) if k == "tok"), "")
            next_tok = next((t.lower() for k, t in parts[idx + 1:] if k == "tok"), "")
            if prev_tok in ("h", "hh") or next_tok in ("s", "ss"):  # minutes
                out.append(f"{moment.minute:02d}" if low == "mm" else str(moment.minute))
            else:  # mois
                out.append(f"{moment.month:02d}" if low == "mm" else str(moment.month))
        elif low == "mmm":
            out.append(_FR_MONTHS_SHORT[moment.month - 1])
        elif low == "mmmm":
            out.append(_FR_MONTHS[moment.month - 1])
        elif low == "yyyy":
            out.append(f"{moment.year:04d}")
        elif low == "yy":
            out.append(f"{moment.year % 100:02d}")
        elif low == "d":
            out.append(str(moment.day))
        elif low == "dd":
            out.append(f"{moment.day:02d}")
        elif low == "ddd":
            out.append(_FR_DAYS[moment.weekday()][:3] + ".")
        elif low == "dddd":
            out.append(_FR_DAYS[moment.weekday()])
        elif low in ("h", "hh"):
            hour = (moment.hour % 12 or 12) if twelve_hour else moment.hour
            out.append(f"{hour:02d}" if low == "hh" else str(hour))
        elif low in ("s", "ss"):
            out.append(f"{moment.second:02d}" if low == "ss" else str(moment.second))
        elif low in ("am/pm", "a/p"):
            out.append(("AM" if moment.hour < 12 else "PM") if low == "am/pm" else ("A" if moment.hour < 12 else "P"))
    return "".join(out)


def _plain_number(value):
    if isinstance(value, int):
        return str(value)
    if float(value).is_integer() and abs(value) < 1e15:
        return str(int(value))
    return f"{value:.10g}".replace(".", DECIMAL_SEP)


def _format_number(value, fmt):
    """Applique un code de format Excel (#,##0.00 / 0.0% / 0 "FC" ...) à un nombre."""
    if not fmt or fmt == "General":
        return _plain_number(value)
    if fmt == "@":
        return str(value)

    sections = _split_sections(fmt)
    section = sections[0]
    negative = value < 0
    if negative and len(sections) > 1:
        section, negative = sections[1], False  # la section négative gère elle-même le signe
        value = -value
    elif value == 0 and len(sections) > 2:
        section = sections[2]

    sci = re.search(r"0(?:\.(0+))?E[+-]0+", section, re.I)
    if sci:
        return f"{value:.{len(sci.group(1) or '')}E}".replace(".", DECIMAL_SEP)
    if "/" in section and "?" in section:  # fractions : non gérées
        return _plain_number(value)

    prefix, suffix, pattern, percent = [], [], "", False
    i = 0
    while i < len(section):
        ch = section[i]
        side = suffix if pattern else prefix
        if ch == '"':
            j = section.find('"', i + 1)
            j = len(section) if j < 0 else j
            side.append(section[i + 1:j])
            i = j + 1
        elif ch == "\\":
            side.append(section[i + 1:i + 2])
            i += 2
        elif ch == "[":
            j = section.find("]", i)
            j = len(section) - 1 if j < 0 else j
            tag = section[i + 1:j]
            if tag.startswith("$"):  # [$€-407]
                side.append(tag[1:].split("-")[0])
            i = j + 1
        elif ch == "_":
            side.append(" ")
            i += 2
        elif ch == "*":
            i += 2
        elif ch in "#0?,." and not pattern:
            j = i
            while j < len(section) and section[j] in "#0?,.":
                j += 1
            pattern = section[i:j]
            i = j
        elif ch == "%":
            percent = True
            side.append("%")
            i += 1
        else:
            side.append(ch)
            i += 1

    if not pattern:  # format purement littéral
        return "".join(prefix + suffix)

    amount = abs(Decimal(value)) if isinstance(value, int) else abs(Decimal(repr(float(value))))
    if percent:
        amount *= 100
    scale = len(pattern) - len(pattern.rstrip(","))  # virgules finales : division par 1000 par virgule
    pattern = pattern.rstrip(",")
    int_part, _, dec_part = pattern.partition(".")
    if scale:
        amount /= Decimal(1000) ** scale
    decimals = sum(1 for ch in dec_part if ch in "0#?")
    amount = amount.quantize(Decimal(1).scaleb(-decimals), rounding=ROUND_HALF_UP)
    text = f"{amount:,.{decimals}f}" if "," in int_part else f"{amount:.{decimals}f}"
    ints, _, decs = text.partition(".")
    if "," not in int_part:
        ints = ints.zfill(int_part.count("0"))
    required = dec_part.count("0")
    while len(decs) > required and decs.endswith("0"):
        decs = decs[:-1]
    body = ints.replace(",", THOUSANDS_SEP) + (DECIMAL_SEP + decs if decs else "")
    return ("-" if negative and amount != 0 else "") + "".join(prefix) + body + "".join(suffix)


def _display_value(value, number_format):
    """Texte tel qu'Excel l'afficherait pour une valeur et son format."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "VRAI" if value else "FAUX"
    if isinstance(value, (dtmod.datetime, dtmod.date, dtmod.time)):
        return _format_datetime(value, number_format)
    if isinstance(value, (int, float)):
        return _format_number(value, number_format)
    return str(value)


_NUMBER_TEXT = re.compile(r"^-?(?:\d{1,3}(?:[ \u00a0\u202f]\d{3})+|\d+)(?:[.,]\d+)?$")


def _smart_value(text):
    """Texte Word -> (valeur, format Excel). '1 234,50' devient un vrai nombre ; les codes ('007') restent du texte."""
    stripped = text.strip()
    if not WORD_EXCEL_CONVERT_NUMBERS or not _NUMBER_TEXT.match(stripped):
        return text, None
    digits = re.sub(r"[ \u00a0\u202f]", "", stripped).replace(",", ".")
    integer_part = digits.lstrip("-").split(".")[0]
    if (len(integer_part) > 1 and integer_part.startswith("0")) or len(integer_part) > 15:
        return text, None
    if "." in digits:
        return float(digits), "0." + "0" * len(digits.split(".")[1])
    return int(digits), None


# ============================================================
#  CONVERSIONS PDF AVANCÉES
# ============================================================

def _import_pymupdf():
    try:
        import pymupdf as fitz  # PyMuPDF >= 1.24.3
    except ImportError:
        import fitz
    return fitz


def _overlap_ratio(inner, outer):
    """Part de la surface de `inner` (x0, y0, x1, y1) qui se trouve dans `outer`."""
    width = min(inner[2], outer[2]) - max(inner[0], outer[0])
    height = min(inner[3], outer[3]) - max(inner[1], outer[1])
    area = max((inner[2] - inner[0]) * (inner[3] - inner[1]), 1e-6)
    return max(width, 0) * max(height, 0) / area


# ------------------------------------------------------------
#  PDF -> EXCEL
# ------------------------------------------------------------

def _clean_table_rows(rows):
    """Retire lignes et colonnes entièrement vides, remplace None par une chaîne vide."""
    cleaned = [["" if cell is None else (cell.strip() if isinstance(cell, str) else cell) for cell in row]
               for row in rows]
    cleaned = [row for row in cleaned if any(cell != "" for cell in row)]
    if not cleaned:
        return []
    width = max(len(row) for row in cleaned)
    cleaned = [row + [""] * (width - len(row)) for row in cleaned]
    keep = [j for j in range(width) if any(row[j] != "" for row in cleaned)]
    return [[row[j] for j in keep] for row in cleaned]


def _extract_tables_pymupdf(pdf_path):
    """Tableaux détectés par PyMuPDF : aucun Java requis. Retourne une liste de tableaux (listes de lignes)."""
    fitz = _import_pymupdf()
    for strategy in ("lines", "text"):  # "text" = tableaux sans bordures, seulement si rien n'a été trouvé
        found = []
        with fitz.open(pdf_path) as pdf:
            for page in pdf:
                for table in page.find_tables(strategy=strategy).tables:
                    rows = _clean_table_rows(table.extract())
                    if len(rows) >= 2 and len(rows[0]) >= 2:
                        found.append(rows)
        if found:
            logger.info("PyMuPDF (%s) a extrait %s tableau(x) de %s", strategy, len(found), pdf_path)
            return found
    return []


def _extract_tables_tabula(pdf_path):
    """Repli : Tabula (nécessite Java). L'erreur est remontée au lieu d'être avalée en silence."""
    if not shutil.which("java"):
        raise RuntimeError("Java introuvable (dossier jre_portable absent ou incomplet ?)")
    tables = []
    for mode in ("lattice", "stream"):
        try:
            frames = tabula.read_pdf(pdf_path, pages="all", multiple_tables=True, silent=True,
                                     lattice=mode == "lattice", stream=mode == "stream")
        except Exception:
            logger.exception("Extraction Tabula (%s) impossible pour %s", mode, pdf_path)
            continue
        for frame in frames or []:
            frame = frame.dropna(how="all").dropna(axis=1, how="all")
            if frame.empty:
                continue
            rows = _clean_table_rows(
                [list(frame.columns)] + [[None if pd.isna(v) else v for v in row] for row in frame.values.tolist()])
            if rows:
                tables.append(rows)
        if tables:
            logger.info("Tabula (%s) a extrait %s tableau(x) de %s", mode, len(tables), pdf_path)
            return tables
    return tables


def convert_pdf_to_excel(pdf_path, excel_path, progress_cb=None):
    """Extrait les tableaux d'un PDF : PyMuPDF d'abord (sans Java), Tabula en repli."""
    if progress_cb:
        progress_cb(0, 1, "Détection des tableaux...")

    tables, errors = [], []
    try:
        tables = _extract_tables_pymupdf(pdf_path)
    except Exception as exc:
        logger.exception("Extraction PyMuPDF impossible pour %s", pdf_path)
        errors.append(f"PyMuPDF : {exc}")
    if not tables:
        try:
            tables = _extract_tables_tabula(pdf_path)
        except Exception as exc:
            logger.warning("Extraction Tabula impossible pour %s : %s", pdf_path, exc)
            errors.append(f"Tabula : {exc}")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Tableaux"
    if tables:
        row = 1
        for index, rows in enumerate(tables, start=1):
            ws.cell(row=row, column=1, value=f"--- Tableau {index} ---")
            row += 1
            for values in rows:
                for col, value in enumerate(values, start=1):
                    number_format = None
                    if isinstance(value, str):
                        value, number_format = _smart_value(value)
                    cell = ws.cell(row=row, column=col, value=value)
                    if number_format:
                        cell.number_format = number_format
                row += 1
            row += 1
    else:
        message = "Aucun tableau structuré n'a pu être détecté dans ce PDF."
        if errors:
            message += " (" + " ; ".join(errors) + ")"
        ws.cell(row=1, column=1, value=message)
        logger.warning(message)

    try:
        wb.save(excel_path)
    except PermissionError:
        raise PermissionError(f"Fermez le fichier '{Path(excel_path).name}' dans Excel avant de relancer.")

    if progress_cb:
        progress_cb(1, 1, "Terminé ✔")


# ------------------------------------------------------------
#  PDF -> WORD
# ------------------------------------------------------------

def _pdf_has_tables(pdf_path):
    fitz = _import_pymupdf()
    with fitz.open(pdf_path) as pdf:
        return any(page.find_tables().tables for page in pdf)


def _extract_pdf_layout(pdf_path):
    """Lit le PDF avec PyMuPDF et renvoie, page par page, des structures simples :
    blocs de texte (avec police/taille/gras), images et tableaux (cellules déjà extraites,
    avec les espaces entre les mots)."""
    fitz = _import_pymupdf()
    flags = (getattr(fitz, "TEXT_PRESERVE_LIGATURES", 0) | getattr(fitz, "TEXT_PRESERVE_WHITESPACE", 0)
             | getattr(fitz, "TEXT_PRESERVE_IMAGES", 0))
    pages = []
    with fitz.open(pdf_path) as pdf:
        for page in pdf:
            found = list(page.find_tables().tables)
            boxes = [tuple(t.bbox) for t in found]
            sizes = [[] for _ in boxes]
            items = []

            for block in page.get_text("dict", flags=flags, sort=True)["blocks"]:
                bbox = tuple(block["bbox"])
                inside = next((k for k, box in enumerate(boxes) if _overlap_ratio(bbox, box) > 0.5), None)
                if block.get("type") == 0:
                    lines = []
                    for line in block.get("lines", []):
                        spans = []
                        for span in line.get("spans", []):
                            if not span.get("text"):
                                continue
                            spans.append({
                                "text": span["text"], "size": span.get("size", 11),
                                "bold": bool(span.get("flags", 0) & 16) or "bold" in span.get("font", "").lower(),
                                "italic": bool(span.get("flags", 0) & 2), "color": span.get("color", 0),
                            })
                            if inside is not None:
                                sizes[inside].append(span.get("size", 11))
                        if spans:
                            lines.append({"bbox": tuple(line["bbox"]), "spans": spans})
                    if lines and inside is None:  # le texte des tableaux vient de table.extract()
                        items.append({"kind": "text", "bbox": bbox, "lines": lines})
                elif block.get("type") == 1 and block.get("image") and inside is None:
                    items.append({"kind": "image", "bbox": bbox, "data": block["image"]})

            for k, table in enumerate(found):
                rows = _clean_table_rows(table.extract())
                if not rows:
                    continue
                widths = None
                try:  # largeurs des colonnes d'après la première ligne complète
                    for table_row in table.rows:
                        if all(cell is not None for cell in table_row.cells):
                            widths = [cell[2] - cell[0] for cell in table_row.cells]
                            break
                except Exception:
                    widths = None
                size = sorted(sizes[k])[len(sizes[k]) // 2] if sizes[k] else 9
                items.append({"kind": "table", "bbox": boxes[k], "rows": rows, "widths": widths, "size": size})

            items.sort(key=lambda item: (item["bbox"][1], item["bbox"][0]))
            pages.append({"width": page.rect.width, "height": page.rect.height, "items": items})
    return pages


def _build_docx_from_layout(pages, word_path):
    """Écrit le .docx : vrais tableaux Word (avec bordures) contenant le texte, paragraphes et images
    dans l'ordre vertical d'origine, une section Word par page PDF."""
    doc = Document()
    margin = 40.0
    for number, page in enumerate(pages):
        section = doc.sections[0] if number == 0 else doc.add_section(WD_SECTION.NEW_PAGE)
        section.page_width, section.page_height = Pt(page["width"]), Pt(page["height"])
        section.left_margin = section.right_margin = Pt(margin)
        section.top_margin = section.bottom_margin = Pt(margin)
        usable = page["width"] - 2 * margin
        previous_bottom = margin

        for item in page["items"]:
            x0, y0, x1, y1 = item["bbox"]
            if item["kind"] == "table":
                rows = item["rows"]
                ncols = max(len(row) for row in rows)
                table = doc.add_table(rows=len(rows), cols=ncols)
                table.style = "Table Grid"
                table.autofit = False
                widths = item["widths"]
                if not widths or len(widths) != ncols:
                    widths = [(x1 - x0) / ncols] * ncols
                scale = min(1.0, usable / max(sum(widths), 1))
                for j, width in enumerate(widths):
                    table.columns[j].width = Pt(width * scale)
                for i, row in enumerate(rows):
                    for j in range(ncols):
                        cell = table.cell(i, j)
                        cell.width = Pt(widths[j] * scale)
                        paragraph = cell.paragraphs[0]
                        paragraph.paragraph_format.space_after = Pt(0)
                        paragraph.paragraph_format.space_before = Pt(0)
                        value = row[j] if j < len(row) else ""
                        if value != "":
                            run = paragraph.add_run(str(value))
                            run.font.size = Pt(max(6, min(item["size"], 14)))
                spacer = doc.add_paragraph()  # empêche Word de fusionner deux tableaux consécutifs
                spacer.paragraph_format.space_after = Pt(0)
                spacer.paragraph_format.space_before = Pt(0)
                spacer.paragraph_format.line_spacing = Pt(4)
                previous_bottom = y1
                continue

            paragraph = doc.add_paragraph()
            pf = paragraph.paragraph_format
            pf.space_after = Pt(0)
            pf.line_spacing = 1.0
            gap = y0 - previous_bottom
            pf.space_before = Pt(min(gap, 28)) if gap > 3 else Pt(0)
            previous_bottom = y1
            block_width = max(x1 - x0, 1)
            centered = abs((x0 + x1) / 2 - page["width"] / 2) < 0.03 * page["width"] and block_width < 0.8 * page["width"]
            if centered:
                paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            elif page["width"] - margin - x1 < 8 and x0 > page["width"] * 0.4:
                paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            elif x0 - margin > 12:
                pf.left_indent = Pt(min(x0 - margin, 0.6 * page["width"]))

            if item["kind"] == "image":
                try:
                    paragraph.add_run().add_picture(BytesIO(item["data"]), width=Pt(min(block_width, usable)))
                except Exception:
                    logger.exception("Image PDF ignorée (format non pris en charge par Word)")
                continue

            lines = item["lines"]
            for index, line in enumerate(lines):
                for span in line["spans"]:
                    run = paragraph.add_run(span["text"])
                    run.font.size = Pt(max(6, round(span["size"] * 2) / 2))
                    run.bold = span["bold"]
                    run.italic = span["italic"]
                    color = span["color"] or 0
                    if color:
                        run.font.color.rgb = RGBColor((color >> 16) & 255, (color >> 8) & 255, color & 255)
                if index < len(lines) - 1:
                    last_text = line["spans"][-1]["text"]
                    short_line = (line["bbox"][2] - line["bbox"][0]) < 0.8 * block_width
                    if short_line:
                        paragraph.add_run().add_break()
                    elif not last_text.endswith((" ", "-")):
                        paragraph.add_run(" ")
    doc.save(word_path)


def convert_pdf_to_word(pdf_path, word_path, progress_cb=None):
    """PDF -> Word. Si le PDF contient des tableaux, moteur « tableaux fiables » (vrais tableaux Word
    remplis, mots correctement séparés) ; sinon, reconstruction de la mise en page via pdf2docx."""
    if progress_cb:
        progress_cb(0, 1, "Analyse de la mise en page...")

    if PDF_WORD_TABLE_ENGINE:
        try:
            has_tables = _pdf_has_tables(pdf_path)
        except Exception:
            logger.exception("Détection des tableaux impossible, utilisation de pdf2docx")
            has_tables = False
        if has_tables:
            try:
                if progress_cb:
                    progress_cb(0, 1, "Tableaux détectés : reconstruction des tableaux...")
                _build_docx_from_layout(_extract_pdf_layout(pdf_path), word_path)
                if progress_cb:
                    progress_cb(1, 1, "Terminé ✔")
                return
            except Exception:
                logger.exception("Moteur tableaux en échec, repli sur pdf2docx")

    cv = Converter(pdf_path)
    try:
        cv.convert(word_path, start=0, end=None)
    finally:
        cv.close()

    if progress_cb:
        progress_cb(1, 1, "Terminé ✔")


def convert_word_to_pdf(word_path, pdf_path, progress_cb=None):
    try:
        from docx2pdf import convert
    except Exception as e:
        logger.exception("docx2pdf non disponible")
        raise RuntimeError("La conversion Word->PDF requiert le package 'docx2pdf' et MS Word sur Windows.") from e
    if progress_cb:
        progress_cb(0, 1, "Conversion via Word...")
    convert(word_path, pdf_path)
    if progress_cb:
        progress_cb(1, 1, "Terminé ✔")


def convert_excel_to_pdf(excel_path, pdf_path, progress_cb=None):
    try:
        import win32com.client
    except Exception as e:
        logger.exception("win32com non disponible ou non compatible")
        raise RuntimeError("La conversion Excel->PDF nécessite 'pywin32' et Microsoft Excel (Windows).") from e
    if progress_cb:
        progress_cb(0, 1, "Conversion via Excel...")
    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False
    try:
        wb = excel.Workbooks.Open(excel_path)
        wb.ExportAsFixedFormat(0, pdf_path)
        wb.Close(False)
    finally:
        excel.Quit()
    if progress_cb:
        progress_cb(1, 1, "Terminé ✔")


# ------------------------------------------------------------
#  WORD -> EXCEL
# ------------------------------------------------------------

def _iter_block_items(parent):
    """Paragraphes et tableaux d'un document ou d'une cellule, dans l'ordre de lecture
    (y compris ceux placés dans des contrôles de contenu <w:sdt>)."""
    if isinstance(parent, _DocxDocument):
        root = parent.element.body
    elif isinstance(parent, _Cell):
        root = parent._tc
    else:
        root = parent._element

    def walk(element):
        for child in element.iterchildren():
            if child.tag == qn("w:p"):
                yield Paragraph(child, parent)
            elif child.tag == qn("w:tbl"):
                yield Table(child, parent)
            elif child.tag == qn("w:sdt"):
                content = child.find(qn("w:sdtContent"))
                if content is not None:
                    yield from walk(content)

    yield from walk(root)


def _word_cell_text(cell):
    """Texte complet d'une cellule Word, tableaux imbriqués inclus (ils étaient perdus avant)."""
    lines = [paragraph.text for paragraph in cell.paragraphs]
    for nested in cell.tables:
        for row in nested.rows:
            seen, texts = set(), []
            for nested_cell in row.cells:
                if id(nested_cell._tc) not in seen:
                    seen.add(id(nested_cell._tc))
                    texts.append(_word_cell_text(nested_cell).strip())
            lines.append(" | ".join(texts))
    return "\n".join(lines).strip()


def _word_table_grid(table):
    """Lit un tableau Word en respectant fusions horizontales (gridSpan) et verticales (vMerge).
    Retourne (entrées, nombre de lignes, nombre de colonnes)."""
    entries, active, ncols = [], {}, 0
    row_elements = table._tbl.xpath("./w:tr")
    for r, tr in enumerate(row_elements):
        c = getattr(tr, "grid_before", 0) or 0
        for tc in tr.xpath("./w:tc | ./w:sdt/w:sdtContent/w:tc"):
            span = max(1, tc.grid_span or 1)
            tc_pr = tc.tcPr
            v_merge = tc_pr.find(qn("w:vMerge")) if tc_pr is not None else None
            v_value = v_merge.get(qn("w:val")) if v_merge is not None else None
            if v_merge is not None and v_value != "restart":  # suite d'une fusion verticale
                owner = active.get(c)
                if owner is not None:
                    owner["rowspan"] = r - owner["row"] + 1
                c += span
                ncols = max(ncols, c)
                continue

            cell = _Cell(tc, table)
            paragraphs = cell.paragraphs
            runs = [run for paragraph in paragraphs for run in paragraph.runs if run.text.strip()]
            fill = None
            shd = tc_pr.find(qn("w:shd")) if tc_pr is not None else None
            if shd is not None:
                candidate = shd.get(qn("w:fill"))
                if candidate and re.fullmatch(r"[0-9A-Fa-f]{6}", candidate):
                    fill = candidate.upper()
            alignment = paragraphs[0].alignment if paragraphs else None
            entry = {
                "row": r, "col": c, "rowspan": 1, "colspan": span,
                "text": _word_cell_text(cell),
                "bold": bool(runs) and all(run.bold for run in runs),
                "fill": fill,
                "align": {WD_ALIGN_PARAGRAPH.CENTER: "center", WD_ALIGN_PARAGRAPH.RIGHT: "right"}.get(alignment),
            }
            entries.append(entry)
            for k in range(c, c + span):
                active.pop(k, None)
            if v_value == "restart":
                active[c] = entry
            c += span
            ncols = max(ncols, c)
    return entries, len(row_elements), ncols


def _is_layout_wrapper(table):
    """Tableau 1x1 servant uniquement à la mise en page : son contenu doit être lu à plat."""
    rows = table._tbl.xpath("./w:tr")
    return len(rows) == 1 and len(rows[0].xpath("./w:tc")) == 1


def _safe_sheet_title(name):
    cleaned = re.sub(r"[\[\]:*?/\\]", " ", name).strip()[:31]
    return cleaned or "Feuille1"


def convert_word_to_excel(word_path, excel_path, progress_cb=None):
    """Word -> Excel : une seule feuille, contenu dans l'ordre du document. Les tableaux sont
    recopiés cellule par cellule (fusions, gras, couleurs, bordures), tableaux imbriqués compris."""
    doc = Document(word_path)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = _safe_sheet_title(Path(word_path).stem)

    thin = Side(style="thin", color="FF808080")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    state = {"row": 1, "tables": 0, "widths": {}}

    def put_paragraph(paragraph):
        text = paragraph.text.strip()
        if not text:
            return
        if "\t" in text:  # colonnes séparées par des tabulations
            pieces = [piece.strip() for piece in text.split("\t")]
            for col, piece in enumerate(pieces, start=1):
                value, number_format = _smart_value(piece)
                cell = ws.cell(row=state["row"], column=col, value=value)
                if number_format:
                    cell.number_format = number_format
        else:
            cell = ws.cell(row=state["row"], column=1, value=text)
            runs = [run for run in paragraph.runs if run.text.strip()]
            style_name = (paragraph.style.name or "") if paragraph.style is not None else ""
            if style_name.startswith(("Heading", "Title")) or (runs and all(run.bold for run in runs)):
                cell.font = Font(bold=True)
        state["row"] += 1

    def put_table(table):
        entries, nrows, ncols = _word_table_grid(table)
        if not entries:
            return
        top = state["row"]
        state["tables"] += 1
        for entry in entries:
            row, col = top + entry["row"], entry["col"] + 1
            value, number_format = _smart_value(entry["text"])
            cell = ws.cell(row=row, column=col, value=value)
            if number_format:
                cell.number_format = number_format
            cell.alignment = Alignment(wrap_text=True, vertical="top", horizontal=entry["align"])
            if entry["bold"]:
                cell.font = Font(bold=True)
            if entry["fill"]:
                cell.fill = PatternFill("solid", fgColor="FF" + entry["fill"])
            end_row, end_col = row + entry["rowspan"] - 1, col + entry["colspan"] - 1
            for r in range(row, end_row + 1):
                for c in range(col, end_col + 1):
                    ws.cell(row=r, column=c).border = border
            if end_row > row or end_col > col:
                ws.merge_cells(start_row=row, start_column=col, end_row=end_row, end_column=end_col)
            if entry["colspan"] == 1:
                longest = max((len(line) for line in entry["text"].split("\n")), default=0)
                state["widths"][col] = max(state["widths"].get(col, 0), longest)
        state["row"] = top + nrows + 1  # une ligne vide après le tableau

    def walk(parent):
        blocks = list(_iter_block_items(parent))
        has_tables = any(isinstance(block, Table) for block in blocks)
        for block in blocks:
            if isinstance(block, Paragraph):
                if WORD_EXCEL_INCLUDE_TEXT or not has_tables:
                    put_paragraph(block)
            elif _is_layout_wrapper(block):
                walk(_Cell(block._tbl.xpath("./w:tr/w:tc")[0], block))
            else:
                put_table(block)

    walk(doc)

    if state["row"] == 1:
        ws.cell(row=1, column=1, value="Ce document ne contient ni texte ni tableau.")
    for col, longest in state["widths"].items():
        ws.column_dimensions[get_column_letter(col)].width = min(max(longest + 2, 8), 60)
    if progress_cb and state["tables"] == 0:
        progress_cb(0, 1, "Aucun tableau dans ce document : texte exporté ligne par ligne")

    try:
        wb.save(excel_path)
    except PermissionError:
        raise PermissionError(f"Fermez le fichier '{Path(excel_path).name}' dans Excel avant de relancer.")
    if progress_cb:
        progress_cb(1, 1, f"Terminé ✔ ({state['tables']} tableau(x))")


# ------------------------------------------------------------
#  EXCEL -> WORD
# ------------------------------------------------------------

_BORDER_STYLES = {
    "thin": ("single", 4), "hair": ("single", 2), "medium": ("single", 12), "thick": ("single", 18),
    "dotted": ("dotted", 4), "dashed": ("dashed", 4), "dashDot": ("dotDash", 4), "dashDotDot": ("dotDotDash", 4),
    "double": ("double", 6), "mediumDashed": ("dashed", 12), "mediumDashDot": ("dotDash", 12),
    "mediumDashDotDot": ("dotDotDash", 12), "slantDashDot": ("dotDash", 12),
}
_TCPR_AFTER_BORDERS = ("w:shd", "w:noWrap", "w:tcMar", "w:textDirection", "w:tcFitText", "w:vAlign", "w:hideMark")
_UNDERLINES = {"single": WD_UNDERLINE.SINGLE, "singleAccounting": WD_UNDERLINE.SINGLE,
               "double": WD_UNDERLINE.DOUBLE, "doubleAccounting": WD_UNDERLINE.DOUBLE}
_H_ALIGN = {"center": WD_ALIGN_PARAGRAPH.CENTER, "centerContinuous": WD_ALIGN_PARAGRAPH.CENTER,
            "right": WD_ALIGN_PARAGRAPH.RIGHT, "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
            "left": WD_ALIGN_PARAGRAPH.LEFT}
_V_ALIGN = {"top": WD_CELL_VERTICAL_ALIGNMENT.TOP, "center": WD_CELL_VERTICAL_ALIGNMENT.CENTER,
            "bottom": WD_CELL_VERTICAL_ALIGNMENT.BOTTOM}


def _set_cell_borders(cell, edges):
    """Bordures de cellule, dans l'ordre exigé par le schéma Word (top, left, bottom, right)."""
    if not edges:
        return
    tc_pr = cell._tc.get_or_add_tcPr()
    for old in tc_pr.findall(qn("w:tcBorders")):
        tc_pr.remove(old)
    borders = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right"):
        if edge in edges:
            value, size, color = edges[edge]
            element = OxmlElement(f"w:{edge}")
            element.set(qn("w:val"), value)
            element.set(qn("w:sz"), str(size))
            element.set(qn("w:space"), "0")
            element.set(qn("w:color"), color)
            borders.append(element)
    tc_pr.insert_element_before(borders, *_TCPR_AFTER_BORDERS)


def _set_cell_shading(cell, fill_hex):
    tc_pr = cell._tc.get_or_add_tcPr()
    for old in tc_pr.findall(qn("w:shd")):
        tc_pr.remove(old)
    shading = OxmlElement("w:shd")
    shading.set(qn("w:val"), "clear")  # attribut obligatoire : sans lui Word ignore la couleur
    shading.set(qn("w:color"), "auto")
    shading.set(qn("w:fill"), fill_hex)
    tc_pr.insert_element_before(shading, *_TCPR_AFTER_BORDERS[1:])


def _edges_of(src, theme):
    edges = {}
    for edge in ("top", "left", "bottom", "right"):
        side = getattr(src.border, edge, None)
        if side is not None and side.style:
            value, size = _BORDER_STYLES.get(side.style, ("single", 4))
            edges[edge] = (value, size, _resolve_color(side.color, theme) or "000000")
    return edges


def _column_settings(ws, limit):
    """Largeur et visibilité de chaque colonne. Une entrée openpyxl peut couvrir plusieurs colonnes
    (min..max) : l'ancien code ne lisait que la première, d'où des largeurs fausses."""
    default = ws.sheet_format.defaultColWidth or 8.43
    settings = {}
    for key, dim in ws.column_dimensions.items():
        low = dim.min or column_index_from_string(key)
        high = min(dim.max or low, limit)
        for col in range(low, high + 1):
            settings[col] = (dim.width or default, bool(dim.hidden))
    return settings, default


def _used_bounds(ws):
    """Zone réellement utilisée : valeurs, remplissages ou bordures (ignore le formatage « fantôme »)."""
    min_r = min_c = None
    max_r = max_c = 0
    for (r, c), cell in ws._cells.items():
        used = cell.value is not None
        if not used:
            try:
                used = (cell.fill.patternType == "solid" or any(
                    getattr(cell.border, edge).style for edge in ("top", "left", "bottom", "right")))
            except AttributeError:
                used = False
        if used:
            min_r = r if min_r is None else min(min_r, r)
            min_c = c if min_c is None else min(min_c, c)
            max_r, max_c = max(max_r, r), max(max_c, c)
    if min_r is None:
        return 1, 1, 1, 1
    return min_r, min_c, max_r, max_c


def _render_sheet_as_table(doc, section, ws, ws_values, theme):
    min_r, min_c, max_r, max_c = _used_bounds(ws)

    images = []
    for image in getattr(ws, "_images", []):
        try:
            anchor = image.anchor._from
            images.append((image, anchor.row + 1, anchor.col + 1))
        except AttributeError:
            images.append((image, min_r, min_c))
    for _, image_row, image_col in images:
        max_r, max_c = max(max_r, image_row), max(max_c, image_col)

    col_settings, default_width = _column_settings(ws, max_c)
    cols = [c for c in range(min_c, max_c + 1) if not col_settings.get(c, (0, False))[1]] or [min_c]
    rows = [r for r in range(min_r, max_r + 1) if not ws.row_dimensions[r].hidden] or [min_r]
    col_index = {c: j for j, c in enumerate(cols)}
    row_index = {r: i for i, r in enumerate(rows)}

    # Largeurs : 1 unité Excel = 7 pixels + 5 pixels de marge, à 96 pixels par pouce
    raw_widths = [max(0.3, ((col_settings.get(c, (default_width, False))[0]) * 7 + 5) / 96 + 0.0625) for c in cols]  # + marges Word
    total_width = sum(raw_widths)
    portrait_usable = PAGE_WIDTH_IN - 2 * PAGE_MARGIN_IN
    landscape = total_width > portrait_usable
    page_w, page_h = (PAGE_HEIGHT_IN, PAGE_WIDTH_IN) if landscape else (PAGE_WIDTH_IN, PAGE_HEIGHT_IN)
    section.orientation = WD_ORIENT.LANDSCAPE if landscape else WD_ORIENT.PORTRAIT
    section.page_width, section.page_height = Inches(page_w), Inches(page_h)
    section.left_margin = section.right_margin = Inches(PAGE_MARGIN_IN)
    section.top_margin = section.bottom_margin = Inches(PAGE_MARGIN_IN)
    usable = page_w - 2 * PAGE_MARGIN_IN
    scale = min(1.0, usable / total_width)
    widths = [w * scale for w in raw_widths]

    table = doc.add_table(rows=len(rows), cols=len(cols))  # sans style : les bordures viennent d'Excel
    table.autofit = False
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell_margins = OxmlElement("w:tblCellMar")  # Word met 0,08" de marge de chaque côté, Excel presque rien
    for side in ("left", "right"):
        margin_element = OxmlElement(f"w:{side}")
        margin_element.set(qn("w:w"), "45")
        margin_element.set(qn("w:type"), "dxa")
        cell_margins.append(margin_element)
    table._tbl.tblPr.insert_element_before(cell_margins, "w:tblLook", "w:tblCaption", "w:tblDescription")
    for j, width in enumerate(widths):
        table.columns[j].width = Inches(width)

    # 1) Fusions d'abord (sinon le texte vide des cellules absorbées crée des paragraphes en trop)
    merges, covered = [], set()
    for merged in ws.merged_cells.ranges:
        in_rows = [row_index[r] for r in rows if merged.min_row <= r <= merged.max_row]
        in_cols = [col_index[c] for c in cols if merged.min_col <= c <= merged.max_col]
        if not in_rows or not in_cols:
            continue
        top, left, bottom, right = in_rows[0], in_cols[0], in_rows[-1], in_cols[-1]
        merges.append((merged, top, left, bottom, right))
        if (top, left) != (bottom, right):
            table.cell(top, left).merge(table.cell(bottom, right))
            covered.update((i, j) for i in range(top, bottom + 1) for j in range(left, right + 1)
                           if (i, j) != (top, left))
    merge_at = {(top, left): (merged, bottom, right) for merged, top, left, bottom, right in merges}
    grid = table._cells  # calculé une seule fois (table.cell() le recalcule à chaque appel)

    # 2) Contenu et mise en forme
    missing_results = 0
    for i, r in enumerate(rows):
        excel_height = ws.row_dimensions[r].height
        if excel_height:
            table.rows[i].height = Pt(excel_height)
            table.rows[i].height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
        for j, c in enumerate(cols):
            if (i, j) in covered:
                continue
            src = ws._cells.get((r, c))
            target = grid[i * len(cols) + j]
            span_cols = range(j, merge_at[(i, j)][2] + 1) if (i, j) in merge_at else range(j, j + 1)
            target.width = Inches(sum(widths[k] for k in span_cols))
            paragraph = target.paragraphs[0]
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(0)
            paragraph.paragraph_format.line_spacing = 1.0
            if src is None:
                continue

            value_cell = ws_values._cells.get((r, c))
            value = value_cell.value if value_cell is not None else None
            if value is None and src.data_type == "f":
                missing_results += 1  # formule jamais calculée : Excel n'a pas enregistré son résultat
            text = _display_value(value, src.number_format)
            if text:
                run = paragraph.add_run(text)
                font = src.font
                run.bold = bool(font.bold)
                run.italic = bool(font.italic)
                if font.underline:
                    run.font.underline = _UNDERLINES.get(font.underline, WD_UNDERLINE.SINGLE)
                if font.strike:
                    run.font.strike = True
                if font.name:
                    run.font.name = font.name
                if font.sz:
                    run.font.size = Pt(font.sz)
                font_color = _resolve_color(font.color, theme)
                if font_color:
                    run.font.color.rgb = RGBColor.from_string(font_color)

            alignment = src.alignment
            horizontal = alignment.horizontal
            if horizontal in (None, "general"):
                is_number = isinstance(value, (int, float, dtmod.date, dtmod.time)) and not isinstance(value, bool)
                paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT if is_number else WD_ALIGN_PARAGRAPH.LEFT
            else:
                paragraph.alignment = _H_ALIGN.get(horizontal, WD_ALIGN_PARAGRAPH.LEFT)
            if alignment.indent:
                paragraph.paragraph_format.left_indent = Pt(alignment.indent * 9)
            target.vertical_alignment = _V_ALIGN.get(alignment.vertical, WD_CELL_VERTICAL_ALIGNMENT.BOTTOM)

            if src.fill.patternType == "solid":
                fill = _resolve_color(src.fill.fgColor, theme)
                if fill:
                    _set_cell_shading(target, fill)

            if (i, j) in merge_at:  # contour d'une cellule fusionnée : pris sur les coins de la zone
                merged = merge_at[(i, j)][0]
                top_left = _edges_of(src, theme)
                bottom_left = _edges_of(ws._cells.get((merged.max_row, merged.min_col)) or src, theme)
                top_right = _edges_of(ws._cells.get((merged.min_row, merged.max_col)) or src, theme)
                edges = {k: v for k, v in top_left.items() if k in ("top", "left")}
                if "bottom" in bottom_left:
                    edges["bottom"] = bottom_left["bottom"]
                if "right" in top_right:
                    edges["right"] = top_right["right"]
            else:
                edges = _edges_of(src, theme)
            _set_cell_borders(target, edges)

    # 3) Images et tampons
    for image, image_row, image_col in images:
        try:
            i = row_index.get(image_row, 0)
            j = col_index.get(image_col, 0)
            end_col = j + 1
            anchor_to = getattr(image.anchor, "to", None)
            if anchor_to is not None and anchor_to.col + 1 in col_index:
                end_col = max(j + 1, col_index[anchor_to.col + 1])
            slot = sum(widths[j:end_col])
            display_width = min(image.width / 96, slot, usable)
            paragraph = grid[i * len(cols) + j].add_paragraph()
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            paragraph.add_run().add_picture(BytesIO(image._data()), width=Inches(display_width))
        except Exception as exc:
            raise RuntimeError(
                f"Impossible de préserver une image ou un tampon de la feuille '{ws.title}'."
            ) from exc
    return missing_results


def convert_excel_to_word(excel_path, word_path, progress_cb=None):
    """Excel -> Word : valeurs affichées comme dans Excel (dates, %, milliers, résultats des formules),
    couleurs de remplissage (y compris thèmes), bordures, fusions, alignements, largeurs et hauteurs."""
    wb = openpyxl.load_workbook(excel_path)  # mise en forme
    wb_values = openpyxl.load_workbook(excel_path, data_only=True)  # résultats des formules
    theme = _theme_palette(wb)
    doc = Document()
    sheets = [ws for ws in wb.worksheets if ws.sheet_state == "visible"] or list(wb.worksheets)
    total = len(sheets) or 1
    missing_results = 0
    for i, ws in enumerate(sheets, start=1):
        if i > 1:
            doc.add_section(WD_SECTION.NEW_PAGE)
        missing_results += _render_sheet_as_table(doc, doc.sections[-1], ws, wb_values[ws.title], theme)
        if progress_cb:
            progress_cb(i, total, f"Feuille {i}/{total}")
    if missing_results:
        logger.warning("%s formule(s) sans résultat enregistré dans %s : ouvrez et enregistrez le fichier dans "
                       "Excel avant de le convertir.", missing_results, excel_path)
    try:
        doc.save(word_path)
    except PermissionError:
        raise PermissionError(f"Fermez le fichier '{Path(word_path).name}' dans Word avant de relancer.")


CONVERSIONS = {
    "PDF -> Word (.docx) [Mise en page Avancée]": (".pdf", ".docx", convert_pdf_to_word),
    "PDF -> Excel (.xlsx) [Tableaux]": (".pdf", ".xlsx", convert_pdf_to_excel),
    "Word -> PDF": (".docx", ".pdf", convert_word_to_pdf),
    "Excel -> PDF": (".xlsx", ".pdf", convert_excel_to_pdf),
    "Word -> Excel (.xlsx)": (".docx", ".xlsx", convert_word_to_excel),
    "Excel -> Word (.docx)": (".xlsx", ".docx", convert_excel_to_word),
}

EXT_TO_CONVERSIONS = {}
for _label, (_src, _dst, _fn) in CONVERSIONS.items():
    EXT_TO_CONVERSIONS.setdefault(_src, []).append(_label)


# ============================================================
#  LOGO KODRAX (dessiné en code : aucun fichier image à fournir)
# ============================================================

LOGO_TEAL, LOGO_BLUE = (85, 214, 190), (47, 123, 255)
LOGO_NAVY_TOP, LOGO_NAVY_BOTTOM = (13, 27, 46), (8, 16, 29)
LOGO_WHITE = (244, 247, 251)


def _bezier(p0, p1, p2, p3, steps=48):
    points = []
    for i in range(steps + 1):
        t = i / steps
        points.append((
            (1 - t) ** 3 * p0[0] + 3 * (1 - t) ** 2 * t * p1[0] + 3 * (1 - t) * t ** 2 * p2[0] + t ** 3 * p3[0],
            (1 - t) ** 3 * p0[1] + 3 * (1 - t) ** 2 * t * p1[1] + 3 * (1 - t) * t ** 2 * p2[1] + t ** 3 * p3[1],
        ))
    return points


def _shield_points(scale=1.0):
    """Contour du bouclier en coordonnées 0..1 (haut légèrement anguleux)."""
    right = [(0.50, 0.035), (0.885, 0.150), (0.885, 0.500)]
    right += _bezier((0.885, 0.500), (0.885, 0.760), (0.690, 0.890), (0.50, 0.975))[1:]
    left = [(1 - x, y) for x, y in reversed(right)][1:-1]
    return [(0.5 + (x - 0.5) * scale, 0.5 + (y - 0.5) * scale) for x, y in right + left]


def _gradient(size, start, end, angle):
    """Dégradé linéaire calculé en 48x48 puis agrandi (rapide)."""
    n = 48
    a = math.radians(angle)
    dx, dy = math.cos(a), math.sin(a)
    projections = [x * dx + y * dy for x, y in ((0, 0), (n, 0), (0, n), (n, n))]
    low, high = min(projections), max(projections)
    small = Image.new("RGB", (n, n))
    pixels = []
    for y in range(n):
        for x in range(n):
            t = ((x * dx + y * dy) - low) / (high - low)
            pixels.append(tuple(int(start[k] + (end[k] - start[k]) * t) for k in range(3)))
    small.putdata(pixels)
    return small.resize(size, Image.Resampling.BICUBIC)


def _polygon_mask(size, points):
    mask = Image.new("L", size, 0)
    ImageDraw.Draw(mask).polygon([(x * size[0], y * size[1]) for x, y in points], fill=255)
    return mask


def _bar_mask(size, p1, p2, width):
    """Segment épais (rectangle) entre deux points en coordonnées 0..1."""
    w, h = size
    x1, y1, x2, y2 = p1[0] * w, p1[1] * h, p2[0] * w, p2[1] * h
    length = math.hypot(x2 - x1, y2 - y1)
    nx, ny = -(y2 - y1) / length * width * w / 2, (x2 - x1) / length * width * w / 2
    mask = Image.new("L", size, 0)
    ImageDraw.Draw(mask).polygon([(x1 + nx, y1 + ny), (x2 + nx, y2 + ny), (x2 - nx, y2 - ny), (x1 - nx, y1 - ny)],
                                 fill=255)
    return mask


def _band_mask(size, top, bottom):
    mask = Image.new("L", size, 0)
    ImageDraw.Draw(mask).rectangle([0, top * size[1], size[0], bottom * size[1]], fill=255)
    return mask


def build_emblem(px, oversample=6):
    """Emblème KODRAX : bouclier à bordure dégradée, lettre K, halo radar et point d'écho.
    Dessiné en grand puis réduit pour des bords lisses ; fond transparent."""
    side = px * oversample
    size = (side, side)
    canvas = Image.new("RGBA", size, (0, 0, 0, 0))

    # cadre dégradé turquoise -> bleu, puis intérieur marine
    canvas.paste(_gradient(size, LOGO_TEAL, LOGO_BLUE, 125), (0, 0), _polygon_mask(size, _shield_points(1.0)))
    inner = _polygon_mask(size, _shield_points(0.865))
    canvas.paste(_gradient(size, LOGO_NAVY_TOP, LOGO_NAVY_BOTTOM, 90), (0, 0), inner)

    # anneaux de radar très discrets, centrés sur la jonction du K
    rings = Image.new("L", size, 0)
    draw = ImageDraw.Draw(rings)
    cx, cy = 0.45 * side, 0.50 * side
    for radius, alpha in ((0.20, 70), (0.31, 45)):
        draw.ellipse([cx - radius * side, cy - radius * side, cx + radius * side, cy + radius * side],
                     outline=alpha, width=max(1, int(0.006 * side)))
    halo = Image.new("RGBA", size, LOGO_TEAL + (0,))
    halo.putalpha(ImageChops.multiply(rings, inner))
    canvas = Image.alpha_composite(canvas, halo)

    # lettre K : barre verticale + deux branches coupées à l'horizontale
    letter = Image.new("L", size, 0)
    ImageDraw.Draw(letter).rectangle([0.315 * side, 0.275 * side, 0.415 * side, 0.725 * side], fill=255)
    arms = _band_mask(size, 0.275, 0.725)
    upper = ImageChops.multiply(_bar_mask(size, (0.40, 0.535), (0.72, 0.195), 0.108), arms)
    lower = ImageChops.multiply(_bar_mask(size, (0.44, 0.465), (0.745, 0.785), 0.108), arms)
    letter = ImageChops.lighter(letter, ImageChops.lighter(upper, lower))
    white = Image.new("RGBA", size, LOGO_WHITE + (255,))
    white.putalpha(letter)
    canvas = Image.alpha_composite(canvas, white)

    # pointe de la branche haute en turquoise + point d'écho
    tip = _gradient(size, LOGO_TEAL, (140, 240, 220), 90).convert("RGBA")
    tip.putalpha(ImageChops.multiply(upper, _band_mask(size, 0.275, 0.40)))
    canvas = Image.alpha_composite(canvas, tip)
    dot_mask = Image.new("L", size, 0)
    ImageDraw.Draw(dot_mask).ellipse([0.665 * side, 0.305 * side, 0.725 * side, 0.365 * side], fill=255)
    dot = Image.new("RGBA", size, LOGO_TEAL + (255,))
    dot.putalpha(dot_mask)
    canvas = Image.alpha_composite(canvas, dot)

    return canvas.resize((px, px), Image.Resampling.LANCZOS)


def emblem_photo(px):
    """Emblème prêt à être affiché par Tkinter."""
    return ImageTk.PhotoImage(build_emblem(px))


# ============================================================
#  INTERFACE GRAPHIQUE
# ============================================================

PAD = 24   # marge extérieure de la fenêtre
GAP = 12   # espace vertical entre deux blocs

# Couleurs par thème (utilisées quand sv_ttk n'est pas là, et pour les éléments tk « classiques »)
PALETTES = {
    True: {"bg": "#1c1c1c", "fg": "#e8e8e8", "field": "#262626", "muted": "#9aa4b2", "border": "#3a4556",
           "accent": "#55d6be", "sel": "#2c4a7c", "ok": "#4cc38a", "err": "#ff6b6b", "run": "#6ea8ff"},
    False: {"bg": "#f5f6f8", "fg": "#1a1a1a", "field": "#ffffff", "muted": "#667085", "border": "#c9d3e0",
            "accent": "#1f9e89", "sel": "#cfe0ff", "ok": "#1a7f4b", "err": "#c62828", "run": "#2457c5"},
}


def format_size(size):
    value = float(size)
    for unit in ("o", "Ko", "Mo", "Go"):
        if value < 1024 or unit == "Go":
            return f"{value:.0f} {unit}" if unit == "o" else f"{value:.1f} {unit}".replace(".", ",")
        value /= 1024


class FileJob:
    def __init__(self, path):
        self.path = path
        self.status = "En attente"
        try:
            self.size = os.path.getsize(path)
        except OSError:
            self.size = 0


class ConverterApp(TkinterDnD.Tk if HAS_TKINTERDND2 else tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"{APP_NAME} {APP_VERSION} | Convertisseur de documents")
        self.withdraw()
        self._center_window(1020, 740)
        self.minsize(900, 650)
        self._icon_images = [emblem_photo(64), emblem_photo(32)]  # icône de fenêtre dessinée en code
        self.iconphoto(True, *self._icon_images)

        self.dark_mode = True
        self.jobs = []
        self.output_dir = None
        self.msg_queue = queue.Queue()
        self._busy = False

        self._build_ui()
        self._apply_theme(self.dark_mode)
        self._refresh_list()
        self._show_splash()
        self.after(100, self._poll_queue)
        self.after(1100, self._finish_startup)

    def _center_window(self, width, height):
        screen_w, screen_h = self.winfo_screenwidth(), self.winfo_screenheight()
        width, height = min(width, screen_w - 40), min(height, screen_h - 90)
        x, y = (screen_w - width) // 2, max((screen_h - height) // 2 - 10, 0)
        self.geometry(f"{width}x{height}+{x}+{y}")

    # ---------- écran de démarrage ----------

    def _show_splash(self):
        splash = tk.Toplevel(self)
        splash.overrideredirect(True)
        splash.configure(bg="#0d1b2e")
        width, height = 420, 240
        x = (splash.winfo_screenwidth() - width) // 2
        y = (splash.winfo_screenheight() - height) // 2
        splash.geometry(f"{width}x{height}+{x}+{y}")

        canvas = tk.Canvas(splash, width=width, height=height, bg="#0d1b2e", highlightthickness=0)
        canvas.pack(fill="both", expand=True)
        self._splash_logo = emblem_photo(92)
        canvas.create_image(width // 2, 66, image=self._splash_logo)
        brand_font = tkfont.Font(family="Segoe UI Black", size=22)
        left_width, right_width = brand_font.measure("KODRA"), brand_font.measure("X")
        start_x = (width - left_width - right_width) // 2
        canvas.create_text(start_x, 140, text="KODRA", anchor="w", fill="#f4f7fb", font=brand_font)
        canvas.create_text(start_x + left_width, 140, text="X", anchor="w", fill="#55d6be", font=brand_font)
        canvas.create_text(width // 2, 168, text="C Y B E R S E C U R I T Y   &   T E C H N O L O G I E S",
                           fill="#6f86a3", font=("Segoe UI", 7))
        canvas.create_rectangle(40, 200, width - 40, 203, fill="#26394d", outline="")
        canvas.create_rectangle(40, 200, 150, 203, fill="#55d6be", outline="")
        canvas.create_text(40, 222, text="Initialisation...", anchor="w", fill="#9aadc2", font=("Segoe UI", 9))
        self._splash = splash

    def _finish_startup(self):
        if hasattr(self, "_splash") and self._splash.winfo_exists():
            self._splash.destroy()
        self.deiconify()

    # ---------- thème ----------

    def _apply_theme(self, dark):
        self.dark_mode = dark
        colors = PALETTES[dark]
        style = ttk.Style(self)
        if HAS_SVTTK:
            sv_ttk.set_theme("dark" if dark else "light")
        else:
            style.theme_use("clam")
            self.configure(bg=colors["bg"])
            for widget_style in ("TFrame", "TLabelframe", "TLabel"):
                style.configure(widget_style, background=colors["bg"], foreground=colors["fg"])
            style.configure("TLabelframe.Label", background=colors["bg"], foreground=colors["fg"])
            style.configure("TButton", background=colors["field"], foreground=colors["fg"], padding=6)
            style.map("TButton", background=[("active", colors["accent"])])
            style.configure("TEntry", fieldbackground=colors["field"], foreground=colors["fg"])
            style.configure("TCombobox", fieldbackground=colors["field"], foreground=colors["fg"],
                            background=colors["field"])
            style.configure("Horizontal.TProgressbar", background=colors["accent"], troughcolor=colors["field"])
            style.configure("Treeview", background=colors["field"], fieldbackground=colors["field"],
                            foreground=colors["fg"])
            style.configure("Treeview.Heading", background=colors["bg"], foreground=colors["fg"])
            style.map("Treeview", background=[("selected", colors["sel"])], foreground=[("selected", colors["fg"])])

        # À refaire après chaque changement de thème (sv_ttk réinitialise les styles)
        style.configure("Treeview", rowheight=32, font=("Segoe UI", 10))
        style.configure("Treeview.Heading", font=("Segoe UI Semibold", 9))

        tree_bg = style.lookup("Treeview", "fieldbackground") or colors["field"]
        tree_fg = style.lookup("Treeview", "foreground") or colors["fg"]
        self.tree.tag_configure("ok", foreground=colors["ok"])
        self.tree.tag_configure("error", foreground=colors["err"])
        self.tree.tag_configure("running", foreground=colors["run"])
        self.drop_frame.configure(highlightbackground=colors["border"], highlightcolor=colors["accent"],
                                  bg=colors["border"])
        self.drop_hint.configure(bg=tree_bg, fg=colors["muted"])
        self.drop_hint_title.configure(bg=tree_bg, fg=tree_fg)
        self.drop_hint_box.configure(bg=tree_bg)
        self.lbl_subtitle.configure(foreground=colors["muted"])
        self.lbl_count.configure(foreground=colors["muted"])
        self.log_text.configure(bg=colors["field"], fg=colors["fg"], insertbackground=colors["fg"],
                                selectbackground=colors["sel"], selectforeground=colors["fg"])
        self.log_text.tag_configure("error", foreground=colors["err"])
        self.log_text.tag_configure("ok", foreground=colors["ok"])
        header_bg = style.lookup("TFrame", "background") or colors["bg"]
        self.lbl_brand.configure(bg=header_bg, fg=colors["fg"])
        self.lbl_brand_x.configure(bg=header_bg, fg=colors["accent"])
        self.lbl_tagline.configure(bg=header_bg, fg=colors["muted"])
        self.theme_btn.configure(text="☀  Mode clair" if dark else "🌙  Mode sombre")

    def _toggle_theme(self):
        self._apply_theme(not self.dark_mode)

    # ---------- construction de l'interface ----------

    def _build_ui(self):
        root = ttk.Frame(self, padding=(PAD, 16, PAD, 16))
        root.pack(fill="both", expand=True)
        root.columnconfigure(0, weight=1)
        root.rowconfigure(2, weight=1, minsize=220)  # la liste de fichiers prend tout l'espace libre

        # --- En-tête : logo KODRAX (dessiné en code), titre de l'application, bouton de thème ---
        header = ttk.Frame(root)
        header.grid(row=0, column=0, sticky="ew", pady=(0, GAP + 4))
        header.columnconfigure(3, weight=1)
        self._header_emblem = emblem_photo(58)
        ttk.Label(header, image=self._header_emblem).grid(row=0, column=0, sticky="w")

        brand = ttk.Frame(header)
        brand.grid(row=0, column=1, sticky="w", padx=(12, 0))
        brand_line = ttk.Frame(brand)
        brand_line.pack(anchor="w")
        label_options = {"bd": 0, "padx": 0, "pady": 0, "highlightthickness": 0}
        self.lbl_brand = tk.Label(brand_line, text="KODRA", font=("Segoe UI Black", 22), **label_options)
        self.lbl_brand.pack(side="left")
        self.lbl_brand_x = tk.Label(brand_line, text="X", font=("Segoe UI Black", 22), **label_options)
        self.lbl_brand_x.pack(side="left")
        self.lbl_tagline = tk.Label(brand, text="CYBERSECURITY & TECHNOLOGIES", font=("Segoe UI Semibold", 7),
                                    **label_options)
        self.lbl_tagline.pack(anchor="w", pady=(1, 0))

        ttk.Separator(header, orient="vertical").grid(row=0, column=2, sticky="ns", padx=22, pady=4)

        titles = ttk.Frame(header)
        titles.grid(row=0, column=3, sticky="w")
        ttk.Label(titles, text="Convertisseur de documents", font=("Segoe UI Semibold", 15)).pack(anchor="w")
        self.lbl_subtitle = ttk.Label(titles, text="PDF  ·  Word  ·  Excel   —   traitement par lots, 100 % hors ligne",
                                      font=("Segoe UI", 9))
        self.lbl_subtitle.pack(anchor="w", pady=(2, 0))
        self.theme_btn = ttk.Button(header, text="☀  Mode clair", width=15, command=self._toggle_theme)
        self.theme_btn.grid(row=0, column=4, sticky="e")

        # --- Réglages : type de conversion | dossier de sortie (côte à côte) ---
        settings = ttk.Frame(root)
        settings.grid(row=1, column=0, sticky="ew", pady=(0, GAP))
        settings.columnconfigure(0, weight=1, uniform="settings")
        settings.columnconfigure(1, weight=1, uniform="settings")

        type_frame = ttk.LabelFrame(settings, text="Type de conversion", padding=12)
        type_frame.grid(row=0, column=0, sticky="nsew", padx=(0, GAP // 2))
        type_frame.columnconfigure(0, weight=1)
        self.combo_type = ttk.Combobox(type_frame, values=list(CONVERSIONS.keys()), state="readonly",
                                       font=("Segoe UI", 10))
        self.combo_type.current(0)
        self.combo_type.grid(row=0, column=0, sticky="ew")
        self.combo_type.bind("<<ComboboxSelected>>", lambda _event: self.combo_type.selection_clear())

        out_frame = ttk.LabelFrame(settings, text="Dossier de sortie", padding=12)
        out_frame.grid(row=0, column=1, sticky="nsew", padx=(GAP // 2, 0))
        out_frame.columnconfigure(0, weight=1)
        self.entry_output = ttk.Entry(out_frame, font=("Segoe UI", 10))
        self.entry_output.insert(0, "Même dossier que le fichier source")
        self.entry_output.configure(state="readonly")
        self.entry_output.grid(row=0, column=0, sticky="ew", padx=(0, 8))
        ttk.Button(out_frame, text="Choisir…", command=self.choose_output_dir).grid(row=0, column=1)

        # --- Fichiers : barre d'outils + grande liste / zone de dépôt ---
        files_frame = ttk.LabelFrame(root, text="Fichiers à convertir", padding=12)
        files_frame.grid(row=2, column=0, sticky="nsew", pady=(0, GAP))
        files_frame.columnconfigure(0, weight=1)
        files_frame.rowconfigure(1, weight=1)

        toolbar = ttk.Frame(files_frame)
        toolbar.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        ttk.Button(toolbar, text="➕  Ajouter des fichiers", command=self.add_files).pack(side="left")
        ttk.Button(toolbar, text="🗑  Retirer la sélection", command=self.remove_selected).pack(side="left", padx=8)
        ttk.Button(toolbar, text="🧹  Vider la liste", command=self.clear_files).pack(side="left")
        self.lbl_count = ttk.Label(toolbar, text="Aucun fichier", font=("Segoe UI", 9))
        self.lbl_count.pack(side="right")

        # cadre tk à bord coloré : il sert de contour à la zone de dépôt (s'allume au survol d'un fichier)
        self.drop_frame = tk.Frame(files_frame, highlightthickness=2, bd=0)
        self.drop_frame.grid(row=1, column=0, sticky="nsew")
        self.drop_frame.columnconfigure(0, weight=1)
        self.drop_frame.rowconfigure(0, weight=1)

        columns = ("name", "type", "size", "status")
        self.tree = ttk.Treeview(self.drop_frame, columns=columns, show="headings", selectmode="extended")
        self.tree.heading("name", text="Fichier", anchor="w")
        self.tree.heading("type", text="Type", anchor="center")
        self.tree.heading("size", text="Taille", anchor="e")
        self.tree.heading("status", text="Statut", anchor="w")
        self.tree.column("name", width=460, minwidth=220, stretch=True, anchor="w")
        self.tree.column("type", width=70, minwidth=60, stretch=False, anchor="center")
        self.tree.column("size", width=90, minwidth=80, stretch=False, anchor="e")
        self.tree.column("status", width=170, minwidth=120, stretch=False, anchor="w")
        scroll = ttk.Scrollbar(self.drop_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        scroll.grid(row=0, column=1, sticky="ns")
        self.tree.bind("<Delete>", lambda _event: self.remove_selected())

        # message d'accueil centré sur la liste vide (disparaît dès qu'il y a des fichiers)
        self.drop_hint_box = tk.Frame(self.drop_frame, bd=0)
        self.drop_hint_title = tk.Label(self.drop_hint_box, text="Glissez-déposez vos fichiers ici",
                                        font=("Segoe UI Semibold", 15))
        self.drop_hint_title.pack()
        self.drop_hint = tk.Label(self.drop_hint_box, justify="center", font=("Segoe UI", 10),
                                  text="PDF  ·  Word (.docx)  ·  Excel (.xlsx)\n"
                                       "ou cliquez sur « Ajouter des fichiers »")
        self.drop_hint.pack(pady=(6, 0))

        if HAS_TKINTERDND2:
            for target in (self.drop_frame, self.tree, self.drop_hint_box, self.drop_hint_title, self.drop_hint):
                target.drop_target_register(DND_FILES)
                target.dnd_bind("<<Drop>>", self._handle_drop)
                target.dnd_bind("<<DropEnter>>", self._drop_enter)
                target.dnd_bind("<<DropLeave>>", self._drop_leave)

        # --- Actions ---
        action_frame = ttk.Frame(root)
        action_frame.grid(row=3, column=0, sticky="ew", pady=(0, GAP))
        style_name = "Accent.TButton" if HAS_SVTTK else "TButton"
        self.btn_convert = ttk.Button(action_frame, text="🚀  Lancer la conversion", command=self.run_conversion,
                                      style=style_name, padding=(22, 9))
        self.btn_convert.pack(side="left")
        self.btn_open_folder = ttk.Button(action_frame, text="📂  Ouvrir le dossier de sortie",
                                          command=self.open_output_folder, state="disabled", padding=(14, 9))
        self.btn_open_folder.pack(side="right")

        # --- Progression ---
        prog_frame = ttk.Frame(root)
        prog_frame.grid(row=4, column=0, sticky="ew", pady=(0, GAP))
        prog_frame.columnconfigure(0, weight=1)
        self.progress = ttk.Progressbar(prog_frame, mode="determinate")
        self.progress.grid(row=0, column=0, sticky="ew")
        self.lbl_status = ttk.Label(prog_frame, text="Prêt", font=("Segoe UI", 9, "italic"))
        self.lbl_status.grid(row=1, column=0, sticky="w", pady=(5, 0))

        # --- Journal ---
        log_frame = ttk.LabelFrame(root, text="Journal", padding=8)
        log_frame.grid(row=5, column=0, sticky="ew")
        log_frame.columnconfigure(0, weight=1)
        self.log_text = tk.Text(log_frame, height=4, font=("Consolas", 9), wrap="word", borderwidth=0,
                                highlightthickness=0, padx=6, pady=4)
        log_scroll = ttk.Scrollbar(log_frame, orient="vertical", command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=log_scroll.set, state="disabled")
        self.log_text.grid(row=0, column=0, sticky="ew")
        log_scroll.grid(row=0, column=1, sticky="ns")

    # ---------- gestion de la liste de fichiers ----------

    def add_files(self):
        paths = filedialog.askopenfilenames(
            filetypes=[("Documents pris en charge", "*.pdf *.docx *.xlsx"), ("PDF", "*.pdf"), ("Word", "*.docx"),
                       ("Excel", "*.xlsx")]
        )
        self._add_paths(paths)

    def _add_paths(self, paths):
        if self._busy:
            self._log("Conversion en cours : attendez la fin avant d'ajouter des fichiers.")
            return
        existing = {os.path.normcase(os.path.abspath(job.path)) for job in self.jobs}
        ignored = 0
        for p in paths:
            normalized = os.path.normcase(os.path.abspath(p))
            if Path(p).suffix.lower() in (".pdf", ".docx", ".xlsx"):
                if normalized not in existing:
                    self.jobs.append(FileJob(p))
                    existing.add(normalized)
            else:
                ignored += 1
        if ignored:
            self._log(f"{ignored} fichier(s) ignoré(s) : seuls les formats PDF, Word (.docx) et Excel (.xlsx) sont pris en charge.")
        self._refresh_list()
        self._auto_select_conversion()

    def _handle_drop(self, event):
        self._drop_leave(event)
        self._add_paths(self.tk.splitlist(event.data))
        return event.action

    def _drop_enter(self, event):
        self.drop_frame.configure(highlightbackground=PALETTES[self.dark_mode]["accent"])
        return event.action

    def _drop_leave(self, event):
        self.drop_frame.configure(highlightbackground=PALETTES[self.dark_mode]["border"])
        return event.action

    def _auto_select_conversion(self):
        if not self.jobs:
            return
        ext = os.path.splitext(self.jobs[-1].path)[1].lower()
        options = EXT_TO_CONVERSIONS.get(ext)
        if options:
            self.combo_type.set(options[0])

    def remove_selected(self):
        if self._busy:
            return
        for index in sorted((int(item) for item in self.tree.selection()), reverse=True):
            del self.jobs[index]
        self._refresh_list()

    def clear_files(self):
        if self._busy:
            return
        self.jobs.clear()
        self._refresh_list()

    @staticmethod
    def _status_tag(job):
        if job.status.startswith("✔"):
            return "ok"
        if job.status.startswith("✖"):
            return "error"
        return "running" if job.status.startswith("Conversion") else ""

    @staticmethod
    def _row_values(job):
        return (os.path.basename(job.path), Path(job.path).suffix.lstrip(".").upper(),
                format_size(job.size), job.status)

    def _refresh_list(self):
        items = self.tree.get_children()
        if len(items) != len(self.jobs):
            if items:
                self.tree.delete(*items)
            for index, job in enumerate(self.jobs):
                tag = self._status_tag(job)
                self.tree.insert("", "end", iid=str(index), values=self._row_values(job), tags=(tag,) if tag else ())
        else:  # même nombre de lignes : mise à jour en place (garde la sélection pendant la conversion)
            for index, job in enumerate(self.jobs):
                tag = self._status_tag(job)
                self.tree.item(str(index), values=self._row_values(job), tags=(tag,) if tag else ())

        if self.jobs:
            self.drop_hint_box.place_forget()
            total = sum(job.size for job in self.jobs)
            self.lbl_count.configure(text=f"{len(self.jobs)} fichier(s)  ·  {format_size(total)}")
        else:
            self.drop_hint_box.place(in_=self.tree, relx=0.5, rely=0.5, anchor="center")
            self.drop_hint_box.lift()
            self.lbl_count.configure(text="Aucun fichier")

    # ---------- dossier de sortie, journal ----------

    def choose_output_dir(self):
        d = filedialog.askdirectory()
        if d:
            self.output_dir = d
            self.entry_output.configure(state="normal")
            self.entry_output.delete(0, "end")
            self.entry_output.insert(0, d)
            self.entry_output.configure(state="readonly")

    def open_output_folder(self):
        folder = self.output_dir or (os.path.dirname(self.jobs[0].path) if self.jobs else None)
        if folder and os.path.exists(folder):
            try:
                os.startfile(folder)
            except Exception:
                # fallback cross-platform
                import subprocess, webbrowser

                try:
                    if sys.platform == "darwin":
                        subprocess.call(["open", folder])
                    elif sys.platform.startswith("linux"):
                        subprocess.call(["xdg-open", folder])
                    else:
                        webbrowser.open(folder)
                except Exception:
                    logger.exception("Impossible d'ouvrir le dossier de sortie : %s", folder)

    def _log(self, message):
        self.log_text.configure(state="normal")
        ts = datetime.now().strftime("%H:%M:%S")
        tag = "error" if message.startswith("Erreur") else ("ok" if message.startswith("Terminé") else "")
        self.log_text.insert("end", f"[{ts}] {message}\n", tag)
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    # ---------- conversion ----------

    def run_conversion(self):
        if not self.jobs:
            messagebox.showwarning("Aucun fichier", "Ajoute au moins un fichier à convertir.")
            return

        choice = self.combo_type.get()
        src_ext, dst_ext, func = CONVERSIONS[choice]

        invalid = [j for j in self.jobs if os.path.splitext(j.path)[1].lower() != src_ext]
        if invalid:
            names = ", ".join(os.path.basename(j.path) for j in invalid)
            messagebox.showerror("Fichiers incompatibles",
                                 f"Ces fichiers ne correspondent pas au type '{choice}' :\n{names}")
            return

        self._busy = True
        for job in self.jobs:
            job.status = "En attente"
        self._refresh_list()
        self.btn_convert.configure(state="disabled")
        self.btn_open_folder.configure(state="disabled")
        self.progress["value"] = 0

        thread = threading.Thread(target=self._conversion_worker, args=(dst_ext, func), daemon=True)
        thread.start()

    def _conversion_worker(self, dst_ext, func):
        total_jobs = len(self.jobs)
        for i, job in enumerate(self.jobs, start=1):
            job.status = "Conversion..."
            self.msg_queue.put(("refresh", None))
            self.msg_queue.put(("log", f"Début : {os.path.basename(job.path)}"))

            out_dir = self.output_dir or os.path.dirname(job.path)
            base_name = os.path.splitext(os.path.basename(job.path))[0]
            out_path = os.path.join(out_dir, base_name + dst_ext)

            def progress_cb(current, total, msg):
                pct = int((current / max(total, 1)) * 100)
                self.msg_queue.put(("progress", pct, msg))

            try:
                func(job.path, out_path, progress_cb)
                job.status = "✔ Terminé"
                self.msg_queue.put(("log", f"Terminé : {out_path}"))
            except PermissionError as pe:
                job.status = "✖ Erreur (permission)"
                self.msg_queue.put(("log", f"Erreur : {pe}"))
            except Exception as e:
                job.status = "✖ Erreur"
                self.msg_queue.put(("log", f"Erreur sur {os.path.basename(job.path)} : {e}"))

            self.msg_queue.put(("refresh", None))
            self.msg_queue.put(("overall", int((i / total_jobs) * 100)))

        self.msg_queue.put(("done", None))

    def _poll_queue(self):
        try:
            while True:
                item = self.msg_queue.get_nowait()
                kind = item[0]
                if kind == "log":
                    self._log(item[1])
                elif kind == "refresh":
                    self._refresh_list()
                elif kind == "progress":
                    self.progress["value"] = item[1]
                    self.lbl_status.configure(text=item[2])
                elif kind == "overall":
                    self.progress["value"] = item[1]
                elif kind == "done":
                    self._busy = False
                    self.btn_convert.configure(state="normal")
                    self.btn_open_folder.configure(state="normal")
                    self.lbl_status.configure(text="Conversion terminée ✔")
                    self._log("Toutes les conversions sont terminées.")
        except queue.Empty:
            pass
        self.after(100, self._poll_queue)


if __name__ == "__main__":
    app = ConverterApp()
    app.mainloop()