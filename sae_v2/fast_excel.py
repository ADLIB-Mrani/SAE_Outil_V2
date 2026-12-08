"""Lecteur XLSX rapide à mémoire bornée pour enquêtes larges.

Extraction XML en flux depuis le classeur Excel : évite le chargement openpyxl
de plusieurs millions de cellules. Aucune écriture ni envoi externe des données.
"""
from __future__ import annotations

from io import BytesIO
from xml.parsers import expat
import posixpath
import zipfile

import pandas as pd
from lxml import etree

NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
REL_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
PKG_REL_NS = "{http://schemas.openxmlformats.org/package/2006/relationships}"
MAX_CELLS = 10_000_000


def col_number(addr: str) -> int:
    n = 0
    for char in addr:
        code = ord(char)
        if 65 <= code <= 90:
            n = n * 26 + code - 64
        else:
            break
    return n - 1


def path_for_sheet(archive: zipfile.ZipFile, sheet_name: str) -> str:
    workbook = etree.fromstring(archive.read("xl/workbook.xml"))
    rid = next(
        (sheet.get(REL_NS + "id") for sheet in workbook.findall(".//" + NS + "sheet")
         if sheet.get("name") == sheet_name),
        None,
    )
    if not rid:
        raise ValueError(f"Onglet Excel introuvable : {sheet_name}")
    links = etree.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
    target = next(
        (link.get("Target", "") for link in links.findall(PKG_REL_NS + "Relationship")
         if link.get("Id") == rid),
        None,
    )
    if target is None:
        raise ValueError("Relation interne du classeur introuvable.")
    path = target.lstrip("/")
    if not path.startswith("xl/"):
        path = posixpath.join("xl", path)
    if path not in archive.namelist() or ".." in path.split("/"):
        raise ValueError("Référence de feuille Excel invalide.")
    return path


def shared_string_list(archive: zipfile.ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in archive.namelist():
        return []
    strings = []
    with archive.open("xl/sharedStrings.xml") as source:
        for _, element in etree.iterparse(
            source,
            events=("end",),
            tag=NS + "si",
            resolve_entities=False,
            no_network=True,
        ):
            strings.append("".join(element.itertext()))
            element.clear()
    return strings


def decode_value(value: str | None, kind: str, shared: list[str]):
    if value is None:
        return None
    if kind == "s":
        try:
            return shared[int(value)]
        except (ValueError, IndexError):
            return None
    if kind == "b":
        return value == "1"
    if kind == "e":
        return None
    if kind in ("n", ""):
        try:
            if value.isdigit() or (value.startswith("-") and value[1:].isdigit()):
                return int(value)
            return float(value)
        except ValueError:
            return value
    return value


def read_fast_xlsx(blob: bytes, sheet_name: str) -> pd.DataFrame:
    """Lire les réponses XLSX en flux, avec un plafond de 10 millions de cellules."""
    with zipfile.ZipFile(BytesIO(blob)) as archive:
        filepath = path_for_sheet(archive, sheet_name)
        strings = shared_string_list(archive)
        names = None
        matrix = None
        row_values = None
        cell_index = -1
        cell_type = ""
        cell_text = None
        capture = False
        segments = []
        nrows = 0

        def start(name, attrs):
            nonlocal row_values, cell_index, cell_type, cell_text, capture, segments
            if name == "row":
                row_values = {} if names is None else [None] * len(names)
            elif name == "c":
                cell_index = col_number(attrs.get("r", ""))
                cell_type = attrs.get("t", "")
                cell_text = None
            elif name == "v" or (name == "t" and cell_type == "inlineStr"):
                segments = []
                capture = True

        def characters(fragment):
            if capture:
                segments.append(fragment)

        def end(name):
            nonlocal names, matrix, row_values, cell_text, capture, nrows
            if name == "v" or (name == "t" and cell_type == "inlineStr"):
                cell_text = "".join(segments)
                capture = False
            elif name == "c" and cell_index >= 0:
                if names is None:
                    row_values[cell_index] = decode_value(cell_text, cell_type, strings)
                elif cell_index < len(names):
                    row_values[cell_index] = decode_value(cell_text, cell_type, strings)
            elif name == "row":
                if names is None:
                    if not row_values:
                        raise ValueError("En-têtes Excel manquants.")
                    width = max(row_values) + 1
                    if width > 2_500:
                        raise ValueError("Plus de 2 500 colonnes dans le fichier.")
                    names = [
                        str(row_values.get(i) or f"Unnamed: {i}").strip()
                        for i in range(width)
                    ]
                    matrix = [[] for _ in names]
                else:
                    if nrows >= 120_000 or (nrows + 1) * len(names) > MAX_CELLS:
                        raise ValueError(
                            "Le fichier dépasse la limite de cellules de la démonstration."
                        )
                    for column, value in zip(matrix, row_values):
                        column.append(value)
                    nrows += 1

        parser = expat.ParserCreate()
        parser.StartElementHandler = start
        parser.CharacterDataHandler = characters
        parser.EndElementHandler = end
        parser.SetParamEntityParsing(expat.XML_PARAM_ENTITY_PARSING_NEVER)
        with archive.open(filepath) as source:
            while True:
                chunk = source.read(1024 * 1024)
                if not chunk:
                    break
                parser.Parse(chunk, False)
            parser.Parse(b"", True)
        if not names or not matrix or not nrows:
            raise ValueError("Aucune ligne de réponse dans la feuille sélectionnée.")
        return pd.DataFrame(dict(zip(names, matrix)), copy=False)
