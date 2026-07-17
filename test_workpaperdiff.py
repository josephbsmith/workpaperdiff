#!/usr/bin/env python3
import tempfile
import zipfile
from pathlib import Path

from workpaperdiff import analyze, render


def make_xlsx(path, cells, named_value):
    cell_xml = []
    for address, value, formula, style in cells:
        formula_xml = f"<f>{formula}</f>" if formula else ""
        cell_xml.append(f'<c r="{address}" s="{style}">{formula_xml}<v>{value}</v></c>')
    workbook = f'''<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="ControlTotal">Sheet1!$B$1</definedName></definedNames></workbook>'''
    rels = '''<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>'''
    sheet = f'''<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1">{''.join(c for c in cell_xml if 'r="A1"' in c or 'r="B1"' in c or 'r="C1"' in c or 'r="D1"' in c)}</row><row r="2">{''.join(c for c in cell_xml if 'r="A2"' in c)}</row></sheetData></worksheet>'''
    styles = '''<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cellXfs count="3"><xf numFmtId="0"/><xf numFmtId="14"/><xf numFmtId="0"/></cellXfs></styleSheet>'''
    with zipfile.ZipFile(path, "w") as archive:
        archive.writestr("xl/workbook.xml", workbook); archive.writestr("xl/_rels/workbook.xml.rels", rels); archive.writestr("xl/worksheets/sheet1.xml", sheet); archive.writestr("xl/styles.xml", styles)


with tempfile.TemporaryDirectory() as tmp:
    root = Path(tmp)
    old, new = root / "old.xlsx", root / "new.xlsx"
    make_xlsx(old, [("A1", "100", "SUM(A2:A3)", 0), ("B1", "100", None, 0), ("C1", "45292", None, 1), ("D1", "5", None, 0)], "100")
    make_xlsx(new, [("A1", "100", None, 0), ("B1", "101", None, 0), ("C1", "45292", None, 1), ("D1", "5", None, 2), ("A2", "10", None, 0)], "101")
    findings = analyze(old, new)
    categories = {category for item in findings for category in item["categories"]}
    assert {"formula_replaced_by_hardcode", "control_total_change", "stale_date", "presentation_only", "new_populated_row"} <= categories
    assert "WorkpaperDiff" in render(findings, "old.xlsx", "new.xlsx")

print("WorkpaperDiff check passed")
