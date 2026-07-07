from __future__ import annotations

import posixpath
import zipfile
from pathlib import Path
from typing import Any, Iterator
from xml.etree.ElementTree import iterparse, parse

MAIN_NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
REL_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
PKG_REL_NS = "{http://schemas.openxmlformats.org/package/2006/relationships}"


def iter_xlsx_sheets(path: Path) -> Iterator[tuple[str, Iterator[tuple[Any, ...]]]]:
    """Stream worksheet rows from an xlsx without constructing cell objects."""
    with zipfile.ZipFile(path) as zf:
        shared_strings = _load_shared_strings(zf)
        for sheet_name, sheet_path in _sheet_paths(zf):
            yield sheet_name, _iter_sheet_rows(zf, sheet_path, shared_strings)


def _load_shared_strings(zf: zipfile.ZipFile) -> list[str]:
    try:
        source = zf.open("xl/sharedStrings.xml")
    except KeyError:
        return []

    strings: list[str] = []
    parts: list[str] = []
    with source:
        for _, elem in iterparse(source, events=("end",)):
            if elem.tag == MAIN_NS + "t":
                parts.append(elem.text or "")
            elif elem.tag == MAIN_NS + "si":
                strings.append("".join(parts))
                parts.clear()
                elem.clear()
    return strings


def _sheet_paths(zf: zipfile.ZipFile) -> list[tuple[str, str]]:
    workbook = parse(zf.open("xl/workbook.xml")).getroot()
    relationships = parse(zf.open("xl/_rels/workbook.xml.rels")).getroot()
    rel_targets = {
        rel.attrib["Id"]: rel.attrib["Target"]
        for rel in relationships.findall(PKG_REL_NS + "Relationship")
    }

    sheets: list[tuple[str, str]] = []
    sheets_node = workbook.find(MAIN_NS + "sheets")
    if sheets_node is None:
        return sheets

    for sheet in sheets_node.findall(MAIN_NS + "sheet"):
        name = sheet.attrib["name"]
        rel_id = sheet.attrib[REL_NS + "id"]
        target = rel_targets[rel_id].lstrip("/")
        sheet_path = target if target.startswith("xl/") else posixpath.normpath(posixpath.join("xl", target))
        sheets.append((name, sheet_path))
    return sheets


def _iter_sheet_rows(
    zf: zipfile.ZipFile,
    sheet_path: str,
    shared_strings: list[str],
) -> Iterator[tuple[Any, ...]]:
    with zf.open(sheet_path) as source:
        for _, row in iterparse(source, events=("end",)):
            if row.tag != MAIN_NS + "row":
                continue

            values: dict[int, Any] = {}
            max_column = -1
            for cell in row.findall(MAIN_NS + "c"):
                ref = cell.attrib.get("r", "")
                column = _column_index(ref)
                if column < 0:
                    continue
                max_column = max(max_column, column)
                values[column] = _cell_value(cell, shared_strings)

            yield tuple(values.get(index) for index in range(max_column + 1))
            row.clear()


def _cell_value(cell, shared_strings: list[str]) -> Any:
    cell_type = cell.attrib.get("t")
    if cell_type == "inlineStr":
        return "".join(text.text or "" for text in cell.iter(MAIN_NS + "t"))

    value_node = cell.find(MAIN_NS + "v")
    value = value_node.text if value_node is not None else ""
    if cell_type == "s" and value != "":
        return shared_strings[int(value)]
    return value


def _column_index(cell_ref: str) -> int:
    letters = ""
    for char in cell_ref:
        if char.isalpha():
            letters += char.upper()
        else:
            break
    if not letters:
        return -1

    index = 0
    for char in letters:
        index = index * 26 + (ord(char) - ord("A") + 1)
    return index - 1
