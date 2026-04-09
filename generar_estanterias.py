#!/usr/bin/env python3
from __future__ import annotations

import argparse
import re
import zipfile
from collections import Counter, defaultdict
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable
from xml.etree import ElementTree as ET


NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
UNIQUE_SHELVES = {"01", "06", "07", "18"}


def qname(namespace: str, tag: str) -> str:
    return f"{{{namespace}}}{tag}"


def normalize_text(value: str) -> str:
    cleaned = value.replace("\n", " ").replace("\r", " ")
    cleaned = re.sub(r"\s+", " ", cleaned).strip()
    cleaned = re.sub(r"^[•\-\u2022]+\s*", "", cleaned)
    return cleaned


def build_inline_cell(text: str) -> ET.Element:
    cell = ET.Element("c", {"t": "inlineStr"})
    is_node = ET.SubElement(cell, "is")
    t_node = ET.SubElement(is_node, "t")
    if text.startswith(" ") or text.endswith(" "):
        t_node.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t_node.text = text
    return cell


def column_name(index: int) -> str:
    name = ""
    while index > 0:
        index, remainder = divmod(index - 1, 26)
        name = chr(65 + remainder) + name
    return name


@dataclass
class SourceRow:
    estante: str
    front_topics: list[str]
    back_topics: list[str]


def parse_shared_strings(workbook: zipfile.ZipFile) -> list[str]:
    path = "xl/sharedStrings.xml"
    if path not in workbook.namelist():
        return []

    root = ET.fromstring(workbook.read(path))
    values: list[str] = []
    for item in root.findall(qname(NS_MAIN, "si")):
        text = "".join(node.text or "" for node in item.iter(qname(NS_MAIN, "t")))
        values.append(text)
    return values


def parse_cell_value(cell: ET.Element, shared_strings: list[str]) -> str:
    cell_type = cell.attrib.get("t")
    value_node = cell.find(qname(NS_MAIN, "v"))
    inline_node = cell.find(qname(NS_MAIN, "is"))

    if cell_type == "s" and value_node is not None:
        return shared_strings[int(value_node.text or "0")]
    if cell_type == "inlineStr" and inline_node is not None:
        return "".join(node.text or "" for node in inline_node.iter(qname(NS_MAIN, "t")))
    if value_node is not None:
        return value_node.text or ""
    return ""


def parse_sheet_rows(workbook: zipfile.ZipFile, sheet_path: str, shared_strings: list[str]) -> list[dict[str, str]]:
    root = ET.fromstring(workbook.read(sheet_path))
    sheet_data = root.find(qname(NS_MAIN, "sheetData"))
    if sheet_data is None:
        return []

    rows: list[dict[str, str]] = []
    for row in sheet_data.findall(qname(NS_MAIN, "row")):
        row_data: dict[str, str] = {}
        for cell in row.findall(qname(NS_MAIN, "c")):
            reference = cell.attrib.get("r", "")
            column = re.sub(r"\d+", "", reference)
            row_data[column] = parse_cell_value(cell, shared_strings)
        if row_data:
            rows.append(row_data)
    return rows


def workbook_sheet_paths(workbook: zipfile.ZipFile) -> list[str]:
    workbook_xml = ET.fromstring(workbook.read("xl/workbook.xml"))
    rels_xml = ET.fromstring(workbook.read("xl/_rels/workbook.xml.rels"))

    relationships = {
        rel.attrib["Id"]: rel.attrib["Target"]
        for rel in rels_xml.findall(qname(NS_PKG, "Relationship"))
    }

    sheet_paths: list[str] = []
    sheets = workbook_xml.find(qname(NS_MAIN, "sheets"))
    if sheets is None:
        return sheet_paths

    for sheet in sheets.findall(qname(NS_MAIN, "sheet")):
        rel_id = sheet.attrib.get(qname(NS_REL, "id"))
        if not rel_id:
            continue
        target = relationships[rel_id]
        sheet_paths.append(f"xl/{target}")
    return sheet_paths


def extract_rows(source_file: Path) -> list[SourceRow]:
    rows: list[SourceRow] = []
    with zipfile.ZipFile(source_file) as workbook:
        shared_strings = parse_shared_strings(workbook)
        for sheet_path in workbook_sheet_paths(workbook):
            raw_rows = parse_sheet_rows(workbook, sheet_path, shared_strings)
            if not raw_rows:
                continue

            for raw_row in raw_rows[1:]:
                estante = normalize_text(raw_row.get("A", ""))
                if not estante:
                    continue

                front_topics = [
                    normalize_text(raw_row.get(column, ""))
                    for column in ("C", "D", "E")
                    if normalize_text(raw_row.get(column, ""))
                ]
                back_topics = [
                    normalize_text(raw_row.get(column, ""))
                    for column in ("H", "I", "J")
                    if normalize_text(raw_row.get(column, ""))
                ]

                rows.append(
                    SourceRow(
                        estante=estante,
                        front_topics=front_topics,
                        back_topics=back_topics,
                    )
                )
    return rows


def transform_rows(source_rows: list[SourceRow]) -> list[list[str]]:
    estante_counts = Counter(row.estante for row in source_rows)
    estante_seen = defaultdict(int)
    transformed: list[list[str]] = []

    for row in source_rows:
        estante_seen[row.estante] += 1
        occurrence = estante_seen[row.estante]
        if row.estante in UNIQUE_SHELVES:
            size = "UNICA"
        else:
            size = "PEQUEÑA" if occurrence == 1 else "GRANDE"

        if row.front_topics:
            transformed.append([row.estante, size, "FRONTAL", ", ".join(row.front_topics)])
        if row.back_topics:
            transformed.append([row.estante, size, "TRASERA", ", ".join(row.back_topics)])

    return transformed


def build_sheet_xml(rows: Iterable[list[str]]) -> bytes:
    worksheet = ET.Element(
        "worksheet",
        {"xmlns": NS_MAIN, "xmlns:r": NS_REL},
    )

    all_rows = [["ESTANTE", "TAMAÑO", "POSICION", "TEMAS"], *rows]
    last_row = len(all_rows)
    last_col = column_name(len(all_rows[0]))
    ET.SubElement(worksheet, "dimension", {"ref": f"A1:{last_col}{last_row}"})
    sheet_data = ET.SubElement(worksheet, "sheetData")

    for row_index, values in enumerate(all_rows, start=1):
        row_node = ET.SubElement(sheet_data, "row", {"r": str(row_index)})
        for column_index, value in enumerate(values, start=1):
            cell = build_inline_cell(value)
            cell.set("r", f"{column_name(column_index)}{row_index}")
            row_node.append(cell)

    return ET.tostring(worksheet, encoding="utf-8", xml_declaration=True)


def build_workbook_xml() -> bytes:
    workbook = ET.Element(
        "workbook",
        {"xmlns": NS_MAIN, "xmlns:r": NS_REL},
    )
    sheets = ET.SubElement(workbook, "sheets")
    ET.SubElement(
        sheets,
        "sheet",
        {"name": "ESTRUCTURADO", "sheetId": "1", qname(NS_REL, "id"): "rId1"},
    )
    return ET.tostring(workbook, encoding="utf-8", xml_declaration=True)


def build_content_types_xml() -> bytes:
    types = ET.Element(
        "Types",
        {"xmlns": "http://schemas.openxmlformats.org/package/2006/content-types"},
    )
    ET.SubElement(
        types,
        "Default",
        {"Extension": "rels", "ContentType": "application/vnd.openxmlformats-package.relationships+xml"},
    )
    ET.SubElement(
        types,
        "Default",
        {"Extension": "xml", "ContentType": "application/xml"},
    )
    ET.SubElement(
        types,
        "Override",
        {
            "PartName": "/xl/workbook.xml",
            "ContentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
        },
    )
    ET.SubElement(
        types,
        "Override",
        {
            "PartName": "/xl/worksheets/sheet1.xml",
            "ContentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
        },
    )
    ET.SubElement(
        types,
        "Override",
        {
            "PartName": "/docProps/core.xml",
            "ContentType": "application/vnd.openxmlformats-package.core-properties+xml",
        },
    )
    ET.SubElement(
        types,
        "Override",
        {
            "PartName": "/docProps/app.xml",
            "ContentType": "application/vnd.openxmlformats-officedocument.extended-properties+xml",
        },
    )
    return ET.tostring(types, encoding="utf-8", xml_declaration=True)


def build_root_rels_xml() -> bytes:
    relationships = ET.Element("Relationships", {"xmlns": NS_PKG})
    ET.SubElement(
        relationships,
        "Relationship",
        {
            "Id": "rId1",
            "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
            "Target": "xl/workbook.xml",
        },
    )
    ET.SubElement(
        relationships,
        "Relationship",
        {
            "Id": "rId2",
            "Type": "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties",
            "Target": "docProps/core.xml",
        },
    )
    ET.SubElement(
        relationships,
        "Relationship",
        {
            "Id": "rId3",
            "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties",
            "Target": "docProps/app.xml",
        },
    )
    return ET.tostring(relationships, encoding="utf-8", xml_declaration=True)


def build_workbook_rels_xml() -> bytes:
    relationships = ET.Element("Relationships", {"xmlns": NS_PKG})
    ET.SubElement(
        relationships,
        "Relationship",
        {
            "Id": "rId1",
            "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
            "Target": "worksheets/sheet1.xml",
        },
    )
    return ET.tostring(relationships, encoding="utf-8", xml_declaration=True)


def build_core_props_xml() -> bytes:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
        'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        "<dc:title>Estanterias estructuradas</dc:title>"
        "<dc:creator>Codex</dc:creator>"
        "<cp:lastModifiedBy>Codex</cp:lastModifiedBy>"
        '<dcterms:created xsi:type="dcterms:W3CDTF">2026-04-08T00:00:00Z</dcterms:created>'
        '<dcterms:modified xsi:type="dcterms:W3CDTF">2026-04-08T00:00:00Z</dcterms:modified>'
        "</cp:coreProperties>"
    ).encode("utf-8")


def build_app_props_xml() -> bytes:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
        'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
        "<Application>Python</Application>"
        "<HeadingPairs><vt:vector size=\"2\" baseType=\"variant\"><vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant>"
        "<vt:variant><vt:i4>1</vt:i4></vt:variant></vt:vector></HeadingPairs>"
        "<TitlesOfParts><vt:vector size=\"1\" baseType=\"lpstr\"><vt:lpstr>ESTRUCTURADO</vt:lpstr></vt:vector></TitlesOfParts>"
        "</Properties>"
    ).encode("utf-8")


def write_xlsx(output_file: Path, rows: list[list[str]]) -> None:
    with zipfile.ZipFile(output_file, "w", compression=zipfile.ZIP_DEFLATED) as workbook:
        workbook.writestr("[Content_Types].xml", build_content_types_xml())
        workbook.writestr("_rels/.rels", build_root_rels_xml())
        workbook.writestr("docProps/core.xml", build_core_props_xml())
        workbook.writestr("docProps/app.xml", build_app_props_xml())
        workbook.writestr("xl/workbook.xml", build_workbook_xml())
        workbook.writestr("xl/_rels/workbook.xml.rels", build_workbook_rels_xml())
        workbook.writestr("xl/worksheets/sheet1.xml", build_sheet_xml(rows))


def default_input_path(base_dir: Path) -> Path:
    xlsx_files = sorted(base_dir.glob("*.xlsx"))
    if not xlsx_files:
        raise FileNotFoundError("No se encontró ningún archivo .xlsx en el directorio actual.")
    return xlsx_files[0]


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Transforma el archivo de señalización en una tabla con ESTANTE, TAMAÑO, POSICION y TEMAS."
    )
    parser.add_argument(
        "input",
        nargs="?",
        help="Ruta del archivo XLSX de origen. Si se omite, se usa el primer .xlsx del directorio actual.",
    )
    parser.add_argument(
        "-o",
        "--output",
        default="estanterias_estructuradas.xlsx",
        help="Ruta del archivo XLSX de salida.",
    )
    args = parser.parse_args()

    input_file = Path(args.input) if args.input else default_input_path(Path.cwd())
    output_file = Path(args.output)

    source_rows = extract_rows(input_file)
    transformed_rows = transform_rows(source_rows)
    write_xlsx(output_file, transformed_rows)

    print(f"Archivo generado: {output_file}")
    print(f"Filas exportadas: {len(transformed_rows)}")


if __name__ == "__main__":
    main()
