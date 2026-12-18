#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
@File    :   import_export_xlsx.py
@Version :   1.0
@Desc    :
    Export/Import d'un classeur Excel (.xlsx) vers/ depuis un format
    texte (JSON) compatible avec le diff et git.

    Principe global :
        * L'export sérialise chaque feuille dans un JSON indépendant :
          - cellules : valeurs + formules (type explicite: n/b/s/dt/d)
          - styles : police, remplissage, bordures, alignment, format nombre
          - images : PNG extrait + ancrage exact (EMU depuis l'anchor XML)
          - validations : listes déroulantes, textLength avec opérateur
          - cellules fusionnées, propriétés feuille (print_area, dims, etc.)
        * Un manifest.json indexe les feuilles et images.
        * L'import reconstruit le workbook openpyxl et écrit le XML final.

    Arborescence produite à l'export :
        <racine>/
            manifest.json
            sheets/
                <Feuille>.json
            images/
                <Feuille>_<coord>.png

    Points de vigilance (bugs évités) :
        - showDropDown / showInputMessage / showErrorMessage mis à None pour
          omettre l'attribut dans le XML (match original, dropdown visible)
        - formules "non-valides" (ex: ==> texte) protégées par apostrophe
        - images : stocke les EMU réels (cx/cy) pas recalculés depuis PNG
        - textLength : préserve operator="lessThan" (max 8 = longueur < 9)
        - styles cellules vides capturés AVANT le filtre valeur
"""

import re
import datetime
import json
import os
import shutil
import uuid

from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment, Color
from openpyxl.drawing.image import Image as XLImage
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import coordinate_from_string, column_index_from_string

# 96 dpi -> 914400 EMU / pouce / 96 = 9525 EMU par pixel.
# EMU = English Metric Unit, unité interne Office Open XML (1 pouce = 914400 EMU).
EMU_PER_PIXEL = 9525
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker, TwoCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D
from PIL import Image as PILImage


# ---------------------------------------------------------------------------
# Helpers internes
# ---------------------------------------------------------------------------

def _sheet_file_name(sheet_name):
    """
    Nom de fichier sûr pour une feuille (évite les caractères invalides).

    :param sheet_name: Nom de la feuille Excel
    :type sheet_name: str
    :return: Nom de fichier .json sécurisé
    :rtype: str
    """
    safe = "".join(c if c.isalnum() or c in (" ", "_", "-") else "_" for c in sheet_name)
    return safe.strip().replace(" ", "_") + ".json"


def _coord(col0, row0):
    """
    Coordonnée Excel à partir d'index 0 bases (col0, row0).

    :param col0: Index colonne (base 0)
    :type col0: int
    :param row0: Index ligne (base 0)
    :type row0: int
    :return: Coordonnée Excel (ex: "A1")
    :rtype: str
    """
    return f"{get_column_letter(col0 + 1)}{row0 + 1}"


def _coord_from_anchor(anchor):
    """
    Récupère la coordonnée de la cellule d'ancrage (coin supérieur gauche).

    :param anchor: Objet ancrage openpyxl (OneCellAnchor ou TwoCellAnchor)
    :type anchor: openpyxl.drawing.spreadsheet_drawing.OneCellAnchor | TwoCellAnchor
    :return: Coordonnée Excel de la cellule d'ancrage
    :rtype: str
    """
    marker = anchor._from
    return _coord(marker.col, marker.row)


def _serialize_cell(value):
    """
    Transforme une valeur de cellule en dict sérialisable JSON.

    Types supportés (champ "t") :
        n : nombre (int/float)
        b : booléen
        s : chaîne (string) - inclut les formules brutes (ex: "=SUM(A1:A2)")
        dt: datetime (ISO 8601)
        d : date (ISO 8601)
        None: cellule vide -> None (pas écrit dans le JSON)

    :param value: Valeur de la cellule (peut être None, bool, int, float, str, datetime, date)
    :type value: Any
    :return: Dict sérialisable avec type et valeur, ou None si valeur vide
    :rtype: dict | None
    """
    if value is None:
        return None
    if isinstance(value, bool):
        return {"t": "b", "v": value}
    if isinstance(value, (int, float)):
        return {"t": "n", "v": value}
    if isinstance(value, datetime.datetime):
        return {"t": "dt", "v": value.isoformat()}
    if isinstance(value, datetime.date):
        return {"t": "d", "v": value.isoformat()}
    if isinstance(value, str):
        return {"t": "s", "v": value}
    return {"t": "s", "v": str(value)}


# Caractères valides après le '=' pour détecter une vraie formule Excel.
# Exclut les chaînes comme "==>" ou "=> texte" qui ne sont pas des formules.
_FORMULA_START = set("ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789(\"-,+{")


def _looks_like_formula(s):
    """
    Une formule Excel valide commence par '=' suivi d'un caractère de départ valide.

    Filtre les faux positifs : "==>", "=> texte", "= texte" sans opérateur.

    :param s: Chaîne à tester
    :type s: str
    :return: True si ressemble à une formule Excel valide
    :rtype: bool
    """
    if not isinstance(s, str) or not s.startswith("=") or len(s) < 2:
        return False
    return s[1] in _FORMULA_START


def _deserialize_cell(data):
    """
    Reconstitue une valeur de cellule depuis son dict JSON.

    Protection critique : si une chaîne commence par '=' mais ne ressemble PAS
    à une formule (ex: "==> met à jour", "=> action"), on la force en mode texte
    en préfixant une apostrophe. Sans cela, openpyxl l'écrit comme formule invalide
    -> XML corrompu -> erreur ouverture Excel ("Formule dans la partie /xl/worksheets/...").

    :param data: Dict sérialisé avec clés "t" (type) et "v" (valeur)
    :type data: dict | None
    :return: Valeur Python native (str, int, float, bool, datetime, date) ou None
    :rtype: Any
    """
    if data is None:
        return None
    t = data.get("t")
    v = data.get("v")
    if t == "s":
        if isinstance(v, str) and v.startswith("=") and not _looks_like_formula(v):
            return "'" + v  # apostrophe force le mode texte dans Excel
        return v
    if t == "n":
        return v
    if t == "b":
        return v
    if t == "dt":
        return datetime.datetime.fromisoformat(v)
    if t == "d":
        return datetime.date.fromisoformat(v)
    return v


def _strip_none(d):
    """
    Supprime récursivement les clés à None (allège le JSON, évite bruit diff).

    :param d: Dictionnaire à nettoyer
    :type d: dict | Any
    :return: Dictionnaire sans clés None (récursif)
    :rtype: dict | Any
    """
    if isinstance(d, dict):
        return {k: _strip_none(v) for k, v in d.items() if v is not None}
    return d


_HEX_RE = re.compile(r"^[0-9A-Fa-f]{6,8}$")


def _is_hex(s):
    """
    Vérifie si une chaîne est un code hexadécimal valide (6 ou 8 caractères).

    :param s: Chaîne à tester
    :type s: str
    :return: True si hex valide (RRGGBB ou RRGGBBAA)
    :rtype: bool
    """


def _color_dict(color):
    """
    Sérialise un objet Color openpyxl en dict (rgb hex uniquement, robuste).

    Ignore les couleurs theme/indexed (non portables en RGB pur).
    Retourne {"rgb": "RRGGBB"} ou None.

    :param color: Objet Color openpyxl ou chaîne hex
    :type color: openpyxl.styles.Color | str | None
    :return: Dict {"rgb": "RRGGBB"} ou None si non convertible
    :rtype: dict | None
    """
    if color is None:
        return None
    if isinstance(color, str):
        return {"rgb": color} if _is_hex(color) else None
    try:
        rgb = color.rgb
    except Exception:
        return None
    if _is_hex(rgb):
        return {"rgb": rgb}
    return None


def _dict_color(d):
    """
    Reconstitue un Color openpyxl depuis un dict {"rgb": "RRGGBB"}.

    :param d: Dict avec clé "rgb" (hex 6 ou 8 caractères)
    :type d: dict | None
    :return: Objet Color openpyxl ou None
    :rtype: openpyxl.styles.Color | None
    """
    if d is None:
        return None
    rgb = d.get("rgb")
    if not _is_hex(rgb):
        return None
    return Color(rgb=rgb)


def _serialize_cell_style(cell):
    """
    Sérialise le style d'une cellule (font, fill, border, alignment, format).

    Capture TOUS les attributs de style, même pour cellules vides (value=None).
    L'appelant filtre après selon ses besoins (ici on garde si non-par-défaut).

    :param cell: Cellule openpyxl
    :type cell: openpyxl.cell.Cell
    :return: Dict sérialisé avec font, fill, border, alignment, number_format
    :rtype: dict
    """
    f = cell.font
    font = {
        "name": f.name, "size": f.size, "bold": f.bold, "italic": f.italic,
        "underline": f.underline, "strikethrough": f.strikethrough,
        "vertAlign": f.vertAlign, "color": _color_dict(f.color),
        "charset": f.charset, "outline": f.outline, "shadow": f.shadow,
    }
    fill = cell.fill
    if fill.patternType:
        fill_d = {
            "patternType": fill.patternType,
            "fgColor": _color_dict(fill.fgColor),
            "bgColor": _color_dict(fill.bgColor),
        }
    else:
        fill_d = None
    border = cell.border
    border_d = {}
    for side in ("left", "right", "top", "bottom", "diagonal", "vertical", "horizontal"):
        s = getattr(border, side)
        if s is None or (s.style is None and s.color is None):
            continue
        border_d[side] = _strip_none({"style": s.style, "color": _color_dict(s.color)})
    al = cell.alignment
    alignment = {
        "horizontal": al.horizontal, "vertical": al.vertical,
        "text_rotation": al.textRotation, "wrap_text": al.wrapText,
        "shrink_to_fit": al.shrinkToFit, "indent": al.indent,
        "relativeIndent": al.relativeIndent, "reading_order": al.readingOrder,
    }
    return _strip_none({
        "font": _strip_none(font),
        "fill": _strip_none(fill_d),
        "border": _strip_none(border_d),
        "alignment": _strip_none(alignment),
        "number_format": cell.number_format or None,
    })


def _apply_cell_style(cell, d):
    """
    Applique un style sérialisé à une cellule.

    Reconstruction complète Font/Fill/Border/Alignment.
    Pour Fill: si patternType présent mais pas de couleur RGB valide,
    on fournit un fallback transparent (00000000) pour éviter erreur openpyxl.

    :param cell: Cellule cible openpyxl
    :type cell: openpyxl.cell.Cell
    :param d: Dict style sérialisé (sortie de _serialize_cell_style)
    :type d: dict | None
    :return: None (modifie la cellule en place)
    :rtype: None
    """
    if not d:
        return
    fd = d.get("font")
    if fd:
        cell.font = Font(
            name=fd.get("name"), size=fd.get("size"), bold=fd.get("bold"),
            italic=fd.get("italic"), underline=fd.get("underline"),
            strikethrough=fd.get("strikethrough"), vertAlign=fd.get("vertAlign"),
            color=_dict_color(fd.get("color")), charset=fd.get("charset"),
            outline=fd.get("outline"), shadow=fd.get("shadow"),
        )
    fd = d.get("fill")
    if fd and fd.get("patternType"):
        fg = _dict_color(fd.get("fgColor"))
        bg = _dict_color(fd.get("bgColor"))
        if fg is not None or bg is not None:
            cell.fill = PatternFill(
                patternType=fd.get("patternType"),
                fgColor=fg or Color(rgb="00000000"),
                bgColor=bg or Color(rgb="00000000"),
            )
    bd = d.get("border")
    if bd:
        sides = {}
        for side in ("left", "right", "top", "bottom", "diagonal", "vertical", "horizontal"):
            sd = bd.get(side)
            if sd:
                sides[side] = Side(style=sd.get("style"), color=_dict_color(sd.get("color")))
        cell.border = Border(**sides)
    ad = d.get("alignment")
    if ad:
        cell.alignment = Alignment(
            horizontal=ad.get("horizontal"), vertical=ad.get("vertical"),
            text_rotation=ad.get("text_rotation"), wrap_text=ad.get("wrap_text"),
            shrink_to_fit=ad.get("shrink_to_fit"), indent=ad.get("indent"),
            relativeIndent=ad.get("relativeIndent"), readingOrder=ad.get("reading_order"),
        )
    nf = d.get("number_format")
    if nf:
        cell.number_format = nf


def _serialize_sheet_props(ws):
    """
    Sérialise les propriétés de mise en page / mise en forme d'une feuille.

    Capture :
      - print_area, print_options (gridLines, centrage)
      - page_setup (orientation, fitToWidth/Height, scale, paperSize, pageOrder)
      - freeze_panes (ex: "B2")
      - show_grid_lines, zoom_scale (vue)
      - tab_color (onglet)
      - dimensions colonnes (width, hidden, bestFit) non-par-défaut
      - dimensions lignes (height, hidden, customHeight) non-par-défaut

    :param ws: Feuille openpyxl
    :type ws: openpyxl.worksheet.worksheet.Worksheet
    :return: Dict propriétés sérialisées
    :rtype: dict
    """
    ps = ws.page_setup
    po = ws.print_options
    props = {
        "print_area": ws.print_area or None,
        "print_options": {
            "gridLines": po.gridLines,
            "horizontalCentered": po.horizontalCentered,
            "verticalCentered": po.verticalCentered,
        },
        "page_setup": {
            "orientation": ps.orientation,
            "fitToWidth": ps.fitToWidth,
            "fitToHeight": ps.fitToHeight,
            "scale": ps.scale,
            "paperSize": ps.paperSize,
            "pageOrder": ps.pageOrder,
        },
        "freeze_panes": ws.freeze_panes,
        "show_grid_lines": ws.sheet_view.showGridLines,
        "zoom_scale": ws.sheet_view.zoomScale,
        "tab_color": _color_dict(ws.sheet_properties.tabColor) if ws.sheet_properties.tabColor else None,
    }
    cols = {}
    for key in ws.column_dimensions:
        dim = ws.column_dimensions[key]
        if dim.width is not None or dim.hidden or dim.bestFit:
            cols[key] = _strip_none({"width": dim.width, "hidden": dim.hidden, "bestFit": dim.bestFit})
    if cols:
        props["columns"] = cols
    rows = {}
    for key in ws.row_dimensions:
        dim = ws.row_dimensions[key]
        if dim.height is not None or dim.hidden or dim.customHeight:
            rows[str(key)] = _strip_none({"height": dim.height, "hidden": dim.hidden, "customHeight": dim.customHeight})
    if rows:
        props["rows"] = rows
    return _strip_none(props)


def _apply_sheet_props(ws, p):
    """
    Applique les propriétés de mise en page à une feuille.

    Reconstitution complète page_setup, print_options, dimensions, vue, onglet.

    :param ws: Feuille cible openpyxl
    :type ws: openpyxl.worksheet.worksheet.Worksheet
    :param p: Dict propriétés sérialisées (sortie de _serialize_sheet_props)
    :type p: dict | None
    :return: None (modifie la feuille en place)
    :rtype: None
    """
    if not p:
        return
    ps = p.get("page_setup", {})
    for k in ("orientation", "fitToWidth", "fitToHeight", "scale", "paperSize", "pageOrder"):
        if k in ps and ps[k] is not None:
            setattr(ws.page_setup, k, ps[k])
    po = p.get("print_options", {})
    for k in ("gridLines", "horizontalCentered", "verticalCentered"):
        if k in po:
            setattr(ws.print_options, k, po[k])
    if p.get("print_area"):
        ws.print_area = p["print_area"]
    if p.get("freeze_panes"):
        ws.freeze_panes = p["freeze_panes"]
    sv = ws.sheet_view
    if "show_grid_lines" in p:
        sv.showGridLines = p["show_grid_lines"]
    if "zoom_scale" in p and p["zoom_scale"] is not None:
        sv.zoomScale = p["zoom_scale"]
    if p.get("tab_color"):
        ws.sheet_properties.tabColor = _dict_color(p["tab_color"])
    for key, cd in p.get("columns", {}).items():
        dim = ws.column_dimensions[key]
        if cd.get("width") is not None:
            dim.width = cd["width"]
        if cd.get("hidden"):
            dim.hidden = True
        if cd.get("bestFit") is not None:
            dim.bestFit = cd["bestFit"]
    for key, rd in p.get("rows", {}).items():
        dim = ws.row_dimensions[int(key)]
        if rd.get("height") is not None:
            dim.height = rd["height"]
        if rd.get("hidden"):
            dim.hidden = True


def _extract_image_bytes(xl_image):
    """
    Récupère les octets d'une image openpyxl (PNG par défaut).

    Utilise la méthode interne _data() qui rend l'image dans son format.

    :param xl_image: Image openpyxl
    :type xl_image: openpyxl.drawing.image.Image
    :return: Tuple (bytes image, format lowercase ex: "png")
    :rtype: tuple[bytes, str]
    """
    data = xl_image._data()
    fmt = getattr(xl_image, "format", None) or "PNG"
    return data, fmt.lower()


def _to_number(v):
    """
    Convertit une valeur de formule de validation en int quand possible.

    Pour textLength, formula1/formula2 sont des bornes numériques (ex: "9").
    On tente int -> float -> str pour préserver le type numérique dans le JSON.

    :param v: Valeur brute (str, int, float, None)
    :type v: Any
    :return: int, float, str ou None
    :rtype: int | float | str | None
    """
    if v is None:
        return None
    try:
        return int(v)
    except (ValueError, TypeError):
        try:
            return float(v)
        except (ValueError, TypeError):
            return str(v)


def _serialize_validation(dv):
    """
    Transforme une DataValidation openpyxl en dict sérialisable JSON.

    Points critiques pour fidélité XML (match original Excel) :
      - showDropDown: None -> omis du XML (Excel affiche dropdown par défaut pour type=list)
      - showInputMessage: None si False MAIS prompt/promptTitle présents (omission XML)
      - showErrorMessage: garde la valeur (True/False) pour textLength bloquant
      - operator: préserve pour textLength (ex: "lessThan" = longueur < formula1)
      - formula1/formula2: convertis en nombre si possible (borne numérique textLength)

    :param dv: DataValidation openpyxl
    :type dv: openpyxl.worksheet.datavalidation.DataValidation
    :return: Dict validation sérialisé
    :rtype: dict
    """
    show_input = dv.showInputMessage
    if show_input is False and (dv.prompt or dv.promptTitle):
        show_input = None
    # showDropDown: None = omis du XML (comportement par défaut Excel)
    show_dropdown = dv.showDropDown if dv.showDropDown else None
    return {
        "type": dv.type,
        "formula1": _to_number(dv.formula1),
        "formula2": _to_number(dv.formula2),
        "allow_blank": dv.allow_blank,
        "showDropDown": show_dropdown,
        "showInputMessage": show_input,
        "showErrorMessage": dv.showErrorMessage,
        "error": dv.error,
        "errorTitle": dv.errorTitle,
        "errorStyle": dv.errorStyle,
        "prompt": dv.prompt,
        "promptTitle": dv.promptTitle,
        "operator": dv.operator,
        "sqref": str(dv.sqref),
    }


def _deserialize_validation(data, enforce_validations=True):
    """
    Reconstitue une DataValidation depuis son dict JSON.

    Si enforce_validations=False : désactive showErrorMessage (ne bloque pas saisie).
    Utile quand validation textLength source empêche d'écrire (ex: min 9 chars).

    :param data: Dict validation sérialisé
    :type data: dict
    :param enforce_validations: Si False, désactive showErrorMessage
    :type enforce_validations: bool
    :return: DataValidation openpyxl prête à être ajoutée à la feuille
    :rtype: openpyxl.worksheet.datavalidation.DataValidation
    """
    dv_type = data.get("type")
    show_error = data.get("showErrorMessage") or False
    if not enforce_validations:
        show_error = False
    show_input = data.get("showInputMessage")
    if show_input is False and (data.get("prompt") or data.get("promptTitle")):
        show_input = None
    # showDropDown: None = omis du XML
    show_dropdown = data.get("showDropDown")
    if show_dropdown is False:
        show_dropdown = None
    kwargs = {
        "type": dv_type,
        "formula1": _to_number(data.get("formula1")),
        "formula2": _to_number(data.get("formula2")),
        "allow_blank": data.get("allow_blank") or True,
        "showErrorMessage": show_error,
        "showInputMessage": show_input,
        "showDropDown": show_dropdown,
        "error": data.get("error"),
        "errorTitle": data.get("errorTitle"),
        "errorStyle": data.get("errorStyle"),
        "operator": data.get("operator"),
        "prompt": data.get("prompt"),
        "promptTitle": data.get("promptTitle"),
    }
    dv = DataValidation(**kwargs)
    return dv


# ---------------------------------------------------------------------------
# Export : xlsx -> repertoire texte
# ---------------------------------------------------------------------------

def export_xlsx_to_dir(xlsx_path, out_dir, data_only=False):
    """
    Exporte un classeur xlsx vers un répertoire diff-friendly.

    Paramètres
    ----------
    xlsx_path : str
        Chemin du fichier .xlsx source.
    out_dir : str
        Répertoire de destination (créé s'il n'existe pas).
    data_only : bool
        Si True, exporte les valeurs calculées au lieu des formules.
        Par défaut False (on préserve les formules pour le diff).

    Retourne
    --------
    str : chemin du répertoire exporté.

    Détail du contenu exporté par feuille (JSON) :
        {
          "name": str,                    # nom de la feuille
          "max_row": int,                 # dernière ligne utilisée
          "max_column": int,              # dernière colonne utilisée
          "cells": {                      # dict coord -> {"t": type, "v": valeur}
              "A1": {"t": "s", "v": "=SUM(B1:B10)"},
              "B1": {"t": "n", "v": 42},
              ...
          },
          "styles": {                     # dict coord -> style sérialisé
              "A1": {"font": {...}, "fill": {...}, ...},
              ...
          },
          "images": {                     # dict coord -> info image
              "A1": {"file": "images/Feuille_A1.png",
                     "anchor_type": "OneCellAnchor|TwoCellAnchor",
                     "anchor_data": {"cx": 5486400, "cy": 4484850}  # EMU exacts
                    },
              ...
          },
          "merged_cells": ["A1:B2", ...], # plages fusionnées
          "validations": {                # dict sqref -> validation
              "E2:E9": {"type": "list", "formula1": '"_,DI,IS"', ...},
              "D2:D10": {"type": "textLength", "operator": "lessThan", "formula1": 9, ...},
              ...
          },
          "sheet_properties": {...}       # print_area, dims, page_setup, etc.
        }

    :param xlsx_path: Chemin du fichier .xlsx source
    :type xlsx_path: str
    :param out_dir: Répertoire de destination
    :type out_dir: str
    :param data_only: Si True, valeurs calculées au lieu des formules
    :type data_only: bool
    :return: Chemin du répertoire exporté
    :rtype: str
    """
    xlsx_path = os.path.abspath(xlsx_path)
    out_dir = os.path.abspath(out_dir)

    if os.path.exists(out_dir):
        shutil.rmtree(out_dir)
    sheets_dir = os.path.join(out_dir, "sheets")
    images_dir = os.path.join(out_dir, "images")
    os.makedirs(sheets_dir, exist_ok=True)
    os.makedirs(images_dir, exist_ok=True)

    wb = load_workbook(xlsx_path, data_only=data_only)

    manifest = {
        "version": 1,
        "source": os.path.basename(xlsx_path),
        "sheets": [],
        "images": {},
    }

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        file_name = _sheet_file_name(sheet_name)

        cells = {}
        images = {}
        validations = {}
        styles = {}
        merged = []

        # Cellules : on capture le style AVANT le filtre valeur (garde styles cellules vides).
        # Puis on sérialise la valeur si non-None (ou si image associée).
        for row in ws.iter_rows():
            for cell in row:
                cell_style = _serialize_cell_style(cell)
                if cell_style:
                    styles[cell.coordinate] = cell_style
                if cell.value is None and cell.coordinate not in images:
                    continue
                ser = _serialize_cell(cell.value)
                if ser is not None:
                    cells[cell.coordinate] = ser

        # Images associées à la feuille.
        # On extrait le PNG + l'ancre exacte (EMU depuis XML original).
        for img in getattr(ws, "_images", []):
            try:
                coord = _coord_from_anchor(img.anchor)
            except Exception:
                coord = f"img_{uuid.uuid4().hex[:8]}"
            data, fmt = _extract_image_bytes(img)
            img_file = f"{sheet_name}_{coord}.{fmt}"
            img_file = img_file.replace(" ", "_")
            img_path = os.path.join(images_dir, img_file)
            with open(img_path, "wb") as f:
                f.write(data)
            anchor_type = img.anchor.__class__.__name__
            anchor_data = {}
            if anchor_type == "OneCellAnchor":
                # Taille d'affichage exacte en EMU (cx/cy) depuis l'anchor XML.
                # NE PAS recalculer depuis taille native PNG -> périmètre différent.
                try:
                    anchor_data = {"cx": img.anchor.ext.cx, "cy": img.anchor.ext.cy}
                except Exception:
                    pass
            elif anchor_type == "TwoCellAnchor":
                # Ancre à deux cellules : coin sup-gauche (_from) + coin inf-droit (to)
                # avec offsets (colOff, rowOff) en EMU.
                try:
                    to = img.anchor.to
                    anchor_data = {
                        "to_col": to.col,
                        "to_colOff": to.colOff,
                        "to_row": to.row,
                        "to_rowOff": to.rowOff,
                    }
                except Exception:
                    pass
            images[coord] = {
                "file": os.path.join("images", img_file),
                "anchor_type": anchor_type,
                "anchor_data": anchor_data,
            }

        # Cellules fusionnées (MergeCell ranges).
        for rng in ws.merged_cells.ranges:
            merged.append(str(rng))

        # Validations de données (listes déroulantes, textLength, etc.).
        dv_container = getattr(ws, "data_validations", None)
        dv_list = getattr(dv_container, "dataValidation", []) if dv_container is not None else []
        for dv in dv_list:
            try:
                sqref = str(dv.sqref)
            except Exception:
                sqref = ""
            if not sqref:
                continue
            validations[sqref] = _serialize_validation(dv)

        sheet_data = {
            "name": sheet_name,
            "max_row": ws.max_row,
            "max_column": ws.max_column,
            "cells": cells,
            "styles": styles,
            "images": images,
            "merged_cells": merged,
            "validations": validations,
            "sheet_properties": _serialize_sheet_props(ws),
        }
        sheet_path = os.path.join(sheets_dir, file_name)
        with open(sheet_path, "w", encoding="utf-8") as f:
            json.dump(sheet_data, f, ensure_ascii=False, indent=2, sort_keys=True, default=str)

        manifest["sheets"].append({
            "name": sheet_name,
            "file": os.path.join("sheets", file_name),
        })
        if images:
            manifest["images"][sheet_name] = images

    manifest_path = os.path.join(out_dir, "manifest.json")
    with open(manifest_path, "w", encoding="utf-8") as f:
        json.dump(manifest, f, ensure_ascii=False, indent=2, sort_keys=True, default=str)

    return out_dir


# ---------------------------------------------------------------------------
# Import : repertoire texte -> xlsx
# ---------------------------------------------------------------------------

def import_dir_to_xlsx(dir_path, xlsx_path, enforce_validations=True):
    """
    Reconstitue un classeur xlsx depuis un répertoire exporté.

    Paramètres
    ----------
    dir_path : str
        Répertoire exporté (contient manifest.json, sheets/, images/).
    xlsx_path : str
        Chemin du fichier .xlsx à créer/écraser.
    enforce_validations : bool
        Si False, les validations de données sont importées avec
        showErrorMessage=False (ne bloque pas la saisie, utile si une
        validation textLength du fichier source empêche d'écrire).

    Retourne
    --------
    str : chemin du fichier xlsx créé.

    Ordre de reconstruction critique :
        1. Créer Workbook + feuilles
        2. Écrire valeurs cellules (formules protégées par _deserialize_cell)
        3. Fusionner cellules (après valeurs, car fusion ne garde que coin sup-gauche)
        4. Appliquer styles (police, remplissage, bordures, alignment, format)
        5. Insérer images (recalcul ancrage depuis EMU stockés)
        6. Appliquer validations (add_data_validation + dv.add(sqref))
        7. Appliquer propriétés feuille (print_area, dims, page_setup, vue, onglet)
        8. Sauver

    :param dir_path: Répertoire exporté (manifest.json, sheets/, images/)
    :type dir_path: str
    :param xlsx_path: Chemin du fichier .xlsx à créer
    :type xlsx_path: str
    :param enforce_validations: Si False, désactive showErrorMessage sur validations
    :type enforce_validations: bool
    :return: Chemin du fichier xlsx créé
    :rtype: str
    """
    dir_path = os.path.abspath(dir_path)
    xlsx_path = os.path.abspath(xlsx_path)

    manifest_path = os.path.join(dir_path, "manifest.json")
    with open(manifest_path, "r", encoding="utf-8") as f:
        manifest = json.load(f)

    sheets_dir = os.path.join(dir_path, "sheets")
    images_dir = os.path.join(dir_path, "images")

    wb = Workbook()
    wb.remove(wb.active)

    for entry in manifest["sheets"]:
        sheet_name = entry["name"]
        sheet_path = os.path.join(dir_path, entry["file"])
        with open(sheet_path, "r", encoding="utf-8") as f:
            sheet_data = json.load(f)

        ws = wb.create_sheet(title=sheet_name)

        # 1. Remettre les cellules (valeurs + formules protégées).
        for coord, ser in sheet_data.get("cells", {}).items():
            ws[coord] = _deserialize_cell(ser)

        # 2. Remettre les cellules fusionnées (après les valeurs, car la fusion
        # ne conserve que la valeur de la cellule supérieure-gauche).
        for rng in sheet_data.get("merged_cells", []):
            ws.merge_cells(rng)

        # 3. Remettre les styles de cellules (police, remplissage, bordures, alignment, format).
        for coord, style_d in sheet_data.get("styles", {}).items():
            _apply_cell_style(ws[coord], style_d)

        # 4. Remettre les images.
        # Reconstruction de l'ancre exacte depuis EMU stockés (cx/cy ou to-marker).
        images = sheet_data.get("images", {})
        for coord, info in images.items():
            if isinstance(info, str):
                rel_path = info
                anchor_type = "OneCellAnchor"
                anchor_data = {}
            else:
                rel_path = info["file"]
                anchor_type = info.get("anchor_type", "OneCellAnchor")
                anchor_data = info.get("anchor_data", {})
            img_path = os.path.join(dir_path, rel_path)
            if not os.path.exists(img_path):
                continue
            col0, row0 = coordinate_from_string(coord)
            col_idx = column_index_from_string(col0) - 1
            row_idx = row0 - 1

            pil = PILImage.open(img_path)
            xl_img = XLImage(pil)
            marker = AnchorMarker(col=col_idx, colOff=0, row=row_idx, rowOff=0)

            if anchor_type == "TwoCellAnchor":
                # Ancre à deux cellules : récupère le marqueur 'to' avec offsets.
                to_marker = AnchorMarker(
                    col=anchor_data.get("to_col", col_idx + 1),
                    colOff=anchor_data.get("to_colOff", 0),
                    row=anchor_data.get("to_row", row_idx + 1),
                    rowOff=anchor_data.get("to_rowOff", 0),
                )
                xl_img.anchor = TwoCellAnchor(_from=marker, to=to_marker)
            else:
                # OneCellAnchor : taille d'affichage exacte en EMU (cx, cy).
                # Si absent, fallback sur taille native PNG * EMU_PER_PIXEL.
                cx = anchor_data.get("cx")
                cy = anchor_data.get("cy")
                width_px = cx if cx is not None else pil.size[0] * EMU_PER_PIXEL
                height_px = cy if cy is not None else pil.size[1] * EMU_PER_PIXEL
                ext = XDRPositiveSize2D(cx=width_px, cy=height_px)
                xl_img.anchor = OneCellAnchor(_from=marker, ext=ext)
            ws.add_image(xl_img)

        # 5. Remettre les validations de données (listes déroulantes, textLength, etc.).
        # dv.add(sqref) attache la validation aux plages cibles.
        for sqref, data in sheet_data.get("validations", {}).items():
            dv = _deserialize_validation(data, enforce_validations=enforce_validations)
            ws.add_data_validation(dv)
            for rng in str(sqref).split():
                dv.add(rng)

        # 6. Remettre les propriétés de mise en page / mise en forme de la feuille.
        _apply_sheet_props(ws, sheet_data.get("sheet_properties"))

    wb.save(xlsx_path)
    return xlsx_path


# ---------------------------------------------------------------------------
# Demo / auto-test rapide (lancé uniquement en direct)
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    import sys

    if len(sys.argv) >= 4:
        cmd = sys.argv[1]
        if cmd == "export":
            export_xlsx_to_dir(sys.argv[2], sys.argv[3])
            print(f"Export terminé vers {sys.argv[3]}")
        elif cmd == "import":
            import_dir_to_xlsx(sys.argv[2], sys.argv[3])
            print(f"Import terminé vers {sys.argv[3]}")
        else:
            print("Usage: import_export_xlsx.py export <xlsx> <dir>")
            print("       import_export_xlsx.py import <dir> <xlsx>")
    else:
        # Mode interactif IDE (PyCharm) : round-trip complet sur simplifie.xlsx
        if "PYCHARM_HOSTED" in os.environ:
            export_xlsx_to_dir("simplifie.xlsx", "export_simplifie")
            import_dir_to_xlsx("export_simplifie", "simplifie-reimport.xlsx")
        else:
            print("Usage: import_export_xlsx.py export <xlsx> <dir>")
            print("       import_export_xlsx.py import <dir> <xlsx>")

