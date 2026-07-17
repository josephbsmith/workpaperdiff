#!/usr/bin/env python3
"""Accounting-significant diffs for XLSX workpapers."""

from __future__ import annotations

import argparse
import html
import posixpath
import re
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET


MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
NS = {"m": MAIN, "r": REL, "p": PKG}
DATE_IDS = set(range(14, 23)) | {45, 46, 47}


@dataclass
class Cell:
    sheet: str
    address: str
    value: str | None
    formula: str | None
    style: int
    is_date: bool

    @property
    def content(self) -> tuple[str | None, str | None]:
        return self.formula, self.value


def xml(archive: zipfile.ZipFile, member: str) -> ET.Element:
    return ET.fromstring(archive.read(member))


def shared_strings(archive: zipfile.ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in archive.namelist():
        return []
    return ["".join(node.itertext()) for node in xml(archive, "xl/sharedStrings.xml").findall("m:si", NS)]


def date_styles(archive: zipfile.ZipFile) -> set[int]:
    if "xl/styles.xml" not in archive.namelist():
        return set()
    root = xml(archive, "xl/styles.xml")
    custom = {
        int(node.attrib["numFmtId"]): node.attrib.get("formatCode", "")
        for node in root.findall("m:numFmts/m:numFmt", NS)
    }
    result = set()
    for index, node in enumerate(root.findall("m:cellXfs/m:xf", NS)):
        number = int(node.attrib.get("numFmtId", 0))
        code = custom.get(number, "").lower()
        if number in DATE_IDS or re.search(r"(?<!\[)[ymdhs]", code):
            result.add(index)
    return result


def load(path: str | Path) -> tuple[dict[tuple[str, str], Cell], dict[tuple[str, str], list[str]]]:
    with zipfile.ZipFile(path) as archive:
        workbook = xml(archive, "xl/workbook.xml")
        relationships = {
            node.attrib["Id"]: node.attrib["Target"]
            for node in xml(archive, "xl/_rels/workbook.xml.rels").findall("p:Relationship", NS)
        }
        strings, dates = shared_strings(archive), date_styles(archive)
        cells = {}
        for sheet_node in workbook.findall("m:sheets/m:sheet", NS):
            sheet = sheet_node.attrib["name"]
            target = relationships[sheet_node.attrib[f"{{{REL}}}id"]]
            member = posixpath.normpath(posixpath.join("xl", target))
            for node in xml(archive, member).findall(".//m:c", NS):
                address = node.attrib["r"]
                style = int(node.attrib.get("s", 0))
                formula_node, value_node = node.find("m:f", NS), node.find("m:v", NS)
                formula = formula_node.text if formula_node is not None else None
                value = value_node.text if value_node is not None else None
                cell_type = node.attrib.get("t")
                if cell_type == "s" and value is not None:
                    value = strings[int(value)]
                elif cell_type == "inlineStr":
                    inline = node.find("m:is", NS)
                    value = "".join(inline.itertext()) if inline is not None else ""
                cells[(sheet, address)] = Cell(sheet, address, value, formula, style, style in dates)
        named = {}
        for node in workbook.findall("m:definedNames/m:definedName", NS):
            text = node.text or ""
            match = re.fullmatch(r"'?([^']+)'?!\$?([A-Z]+)\$?(\d+)", text)
            if match:
                named.setdefault((match.group(1), match.group(2) + match.group(3)), []).append(node.attrib.get("name", ""))
        return cells, named


def analyze(before_path: str | Path, after_path: str | Path) -> list[dict[str, Any]]:
    before, before_names = load(before_path)
    after, after_names = load(after_path)
    controls = {**before_names}
    for key, names in after_names.items():
        controls.setdefault(key, []).extend(name for name in names if name not in controls.get(key, []))
    findings = []
    for key in sorted(set(before) | set(after)):
        old, new = before.get(key), after.get(key)
        categories = []
        if old is None and new is not None:
            categories.append("new_hardcode" if not new.formula else "new_formula")
        elif new is None:
            categories.append("removed_cell")
        elif old.formula != new.formula:
            categories.append("formula_replaced_by_hardcode" if old.formula and not new.formula else "formula_change")
        elif old.value != new.value:
            categories.append("date_change" if new.is_date else "hardcode_change")
        elif old.style != new.style:
            categories.append("presentation_only")
        elif new.is_date and new.value:
            categories.append("stale_date")
        if new and new.formula and "[" in new.formula and (not old or old.formula != new.formula):
            categories.append("external_workbook_link")
        if key in controls and old and new and old.content != new.content:
            categories.append("control_total_change")
        if categories:
            findings.append(
                {
                    "sheet": key[0], "cell": key[1], "categories": categories,
                    "control_names": controls.get(key, []),
                    "before": None if old is None else {"value": old.value, "formula": old.formula, "style": old.style},
                    "after": None if new is None else {"value": new.value, "formula": new.formula, "style": new.style},
                }
            )
    old_rows = {(sheet, re.search(r"\d+$", address).group()) for sheet, address in before}
    new_rows = {(sheet, re.search(r"\d+$", address).group()) for sheet, address in after}
    for sheet, row in sorted(new_rows - old_rows):
        findings.append({"sheet": sheet, "cell": f"row {row}", "categories": ["new_populated_row"], "control_names": [], "before": None, "after": None})
    return findings


def render(findings: list[dict[str, Any]], before: str, after: str) -> str:
    rows = "".join(
        f"<tr><td>{html.escape(item['sheet'])}</td><td>{html.escape(item['cell'])}</td>"
        f"<td>{html.escape(', '.join(item['categories']))}</td><td><pre>{html.escape(str(item['before']))}</pre></td>"
        f"<td><pre>{html.escape(str(item['after']))}</pre></td></tr>" for item in findings
    )
    return f"""<!doctype html><meta charset=utf-8><title>WorkpaperDiff</title><style>body{{font:14px system-ui;margin:2rem}}table{{border-collapse:collapse;width:100%}}th,td{{border-bottom:1px solid #ddd;padding:.5rem;vertical-align:top;text-align:left}}pre{{white-space:pre-wrap;margin:0}}</style><h1>WorkpaperDiff</h1><p>{html.escape(before)} → {html.escape(after)} · {len(findings)} findings</p><table><tr><th>Sheet</th><th>Cell</th><th>Finding</th><th>Before</th><th>After</th></tr>{rows}</table>"""


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__); parser.add_argument("before"); parser.add_argument("after"); parser.add_argument("--out", default="workpaper-diff.html"); args = parser.parse_args()
    findings = analyze(args.before, args.after)
    Path(args.out).write_text(render(findings, args.before, args.after), encoding="utf-8")
    print(f"wrote {len(findings)} findings to {args.out}")


if __name__ == "__main__": main()

