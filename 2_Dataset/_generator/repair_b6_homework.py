"""Repair the two B6 homework packages without round-tripping their Data Model.

Run from 2_Dataset: python _generator/repair_b6_homework.py [--check]
Only Sales worksheet formulas/caches and De_bai instructions change. All other ZIP
members, including model, queries, Pivot and Slicer parts, must stay identical.
The VBA template contains the equivalent fix for future full rebuilds.
"""
import argparse
import csv
from datetime import datetime
from decimal import Decimal
from pathlib import Path
import posixpath
import re
import shutil
import tempfile
from zipfile import ZipFile

from lxml import etree as ET

ROOT = Path(__file__).resolve().parents[2]
HOMEWORK = ROOT / "1_Sessions/B6_Dashboard/Homework"
FILES = [HOMEWORK / f"B6_BTVN_MCI_Mart_Dashboard_Marketing{s}.xlsx"
         for s in ("", "_Answer")]
NS = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
S = "{" + NS["s"] + "}"
RID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
FORMULA = "tblSales[[#This Row],[Revenue]]/SUM(tblSales[Revenue])"


def instruction():
    src = Path(__file__).with_name("b6hw_template.bas.txt").read_text(encoding="utf-8")
    return re.search(r'ws.Range\("A15"\).Value = "((?:[^"\n]|"")*)"', src)[1].replace('""', '"')


def requirements():
    src = Path(__file__).with_name("b6hw_template.bas.txt").read_text(encoding="utf-8")
    body = src.split("Private Sub MakeDeBai()", 1)[1].split("End Sub", 1)[0]
    body = re.sub(r"_\s*\n\s*", "", body)
    rows = {}
    for row, values in re.findall(r'ws.Range\("A([5-9]):E[5-9]"\).Value = Array\((.*)\)', body):
        fields = next(csv.reader([values], skipinitialspace=True))
        assert len(fields) == 5, (row, fields)
        rows[int(row)] = fields
    assert sorted(rows) == list(range(5, 10))
    assert rows[5] == ["#", "Việc cần làm", "Yêu cầu", "Kết quả kỳ vọng", "Tự kiểm tra nhanh"]
    widths = {col: Decimal(value) + Decimal("0.7109375")
              for col, value in re.findall(r'ws.Columns\("([A-E])"\).ColumnWidth = (\d+)', body)}
    assert len(widths) == 5
    return rows, widths


def sheet_paths(parts):
    rels = {r.get("Id"): r.get("Target")
            for r in ET.fromstring(parts["xl/_rels/workbook.xml.rels"])}
    return {s.get("name"): (rels[s.get(RID)].lstrip("/")
            if rels[s.get(RID)].startswith("/")
            else posixpath.normpath("xl/" + rels[s.get(RID)]))
            for s in ET.fromstring(parts["xl/workbook.xml"]).find("s:sheets", NS)}


def cells(root):
    return {c.get("r"): c for c in root.findall(".//s:sheetData/s:row/s:c", NS)}


def xml(root):
    return ET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)


def set_cell(row, ref, value, style, numeric=False):
    c = next((c for c in row if c.get("r") == ref), None)
    if c is None:
        c = ET.SubElement(row, S + "c", r=ref)
    c.set("s", style)
    for child in list(c):
        c.remove(child)
    if numeric:
        c.attrib.pop("t", None)
        ET.SubElement(c, S + "v").text = value
    else:
        c.set("t", "inlineStr")
        ET.SubElement(ET.SubElement(c, S + "is"), S + "t").text = value
    return c


def update_requirements(root):
    table, widths = requirements()
    sd = root.find("s:sheetData", NS)
    rows = {int(r.get("r")): r for r in sd}
    cs = cells(root)
    for row, values in table.items():
        r = rows[row]
        r.set("spans", "1:5")
        if row > 5:
            r.set("ht", "90")
            r.set("customHeight", "1")
        styles = {col: cs[f"{col}{row}"].get("s", "0") for col in "ABC"}
        for col, value in zip("ABCDE", values):
            set_cell(r, f"{col}{row}", value, styles.get(col, styles["C"]), numeric=col == "A" and row > 5)
    cols = root.find("s:cols", NS)
    old = [dict(c.attrib) for c in cols]
    for c in list(cols):
        cols.remove(c)
    for i, (col, width) in enumerate(widths.items(), 1):
        attrs = next(dict(c) for c in old if int(c["min"]) <= i <= int(c["max"]))
        attrs.update(min=str(i), max=str(i), width=str(width), customWidth="1")
        ET.SubElement(cols, S + "col", attrs)
    for attrs in old:
        if int(attrs["max"]) > 5:
            attrs["min"] = str(max(6, int(attrs["min"])))
            ET.SubElement(cols, S + "col", attrs)
    for merge in root.findall("s:mergeCells/s:mergeCell", NS):
        if merge.get("ref") in ("A2:C2", "A3:C3"):
            merge.set("ref", merge.get("ref").replace(":C", ":E"))
    root.find("s:dimension", NS).set("ref", "A1:E17")


def validate(parts, text):
    paths = sheet_paths(parts)
    sales = cells(ET.fromstring(parts[paths["Sales"]]))
    ratios = []
    # Use cell addresses, not row ordering or a hard-coded dataset size.
    revenue = {int(ref[1:]): Decimal(c.findtext("s:v", namespaces=NS))
               for ref, c in sales.items() if re.fullmatch(r"K\d+", ref)
               and int(ref[1:]) >= 2}
    total = sum(revenue.values())
    assert total > 0, "Sales revenue denominator must be positive"
    for row, rev in revenue.items():
        c = sales[f"L{row}"]
        assert c.findtext("s:f", namespaces=NS) == FORMULA, c.get("r")
        assert c.get("t") != "e", c.get("r")
        ratio = Decimal(c.findtext("s:v", namespaces=NS))
        assert abs(ratio - rev / total) < Decimal("1e-15"), c.get("r")
        ratios.append(ratio)
    assert abs(sum(ratios) - 1) < Decimal("1e-12")
    de_root = ET.fromstring(parts[paths["De_bai"]])
    de_cells = cells(de_root)
    de = de_cells["A15"]
    assert de.get("t") == "inlineStr"
    assert "".join(de.itertext()) == text
    table, widths = requirements()
    for row, values in table.items():
        for col, value in zip("ABCDE", values):
            assert "".join(de_cells[f"{col}{row}"].itertext()) == value, (row, col)
    actual_widths = {int(c.get("min")): Decimal(c.get("width"))
                     for c in de_root.findall("s:cols/s:col", NS)}
    assert all(actual_widths[i] == w for i, w in enumerate(widths.values(), 1))
    assert {m.get("ref") for m in de_root.findall("s:mergeCells/s:mergeCell", NS)} == {"A2:E2", "A3:E3"}
    for path in paths.values():
        assert not ET.fromstring(parts[path]).xpath('//s:c[@t="e"]', namespaces=NS), path
    if "Kiem_tra" in paths:
        shared = ["".join(si.itertext()) for si in ET.fromstring(parts["xl/sharedStrings.xml"])]
        kt = cells(ET.fromstring(parts[paths["Kiem_tra"]]))
        for row in range(5, 15):
            c = kt[f"E{row}"]
            value = c.findtext("s:v", namespaces=NS)
            assert (shared[int(value)] if c.get("t") == "s" else value) == "✔"
        settings = cells(ET.fromstring(parts[paths["Cai_dat"]]))
        assert Decimal(settings["C11"].findtext("s:v", namespaces=NS)) == Decimal("0.9")
    return len(revenue)


def repaired(original, text):
    result = dict(original)
    paths = sheet_paths(result)
    root = ET.fromstring(result[paths["Sales"]])
    cs = cells(root)
    revenue = {int(ref[1:]): Decimal(c.findtext("s:v", namespaces=NS))
               for ref, c in cs.items() if re.fullmatch(r"K\d+", ref)
               and int(ref[1:]) >= 2}
    total = sum(revenue.values())
    if total <= 0:
        raise ValueError("Sales revenue denominator must be positive")
    for row, rev in revenue.items():
        c = cs[f"L{row}"]
        f = c.find("s:f", NS)
        if f is None:
            raise ValueError(f"Expected existing Sales!L{row} formula")
        if "#REF!" not in f.text and f.text != FORMULA:
            raise ValueError(f"Unexpected Sales!L{row} formula: {f.text}")
        f.text = FORMULA
        c.attrib.pop("t", None)
        c.find("s:v", NS).text = str(rev / total)
    result[paths["Sales"]] = xml(root)
    root = ET.fromstring(result[paths["De_bai"]])
    update_requirements(root)
    c = cells(root)["A15"]
    c.set("t", "inlineStr")
    for child in list(c):
        c.remove(child)
    ET.SubElement(ET.SubElement(c, S + "is"), S + "t").text = text
    result[paths["De_bai"]] = xml(root)
    changed = {n for n in original if result[n] != original[n]}
    assert changed <= {paths["Sales"], paths["De_bai"]}, changed
    assert result["xl/model/item.data"] == original["xl/model/item.data"]
    validate(result, text)
    return result


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--check", action="store_true", help="Validate only; write nothing")
    args = parser.parse_args()
    text = instruction()
    pending = []
    for path in FILES:
        if path.with_name("~$" + path.name).exists():
            raise RuntimeError(f"Workbook is locked: {path}")
        with ZipFile(path) as z:
            infos = z.infolist()
            original = {info.filename: z.read(info.filename) for info in infos}
        if args.check:
            print(path.name, "OK:", validate(original, text), "share formulas; 5-column requirements; no cached errors")
        else:
            pending.append((path, infos, original, repaired(original, text)))
    if args.check:
        return
    backup = HOMEWORK / "_backup" / ("repair_" + datetime.now().strftime("%Y%m%d_%H%M%S_%f"))
    backup.mkdir(parents=True)
    for path, infos, original, result in pending:
        shutil.copy2(path, backup / path.name)
        with tempfile.TemporaryDirectory(dir=HOMEWORK) as td:
            out = Path(td) / path.name
            with ZipFile(out, "w") as z:
                for info in infos:
                    z.writestr(info, result[info.filename])
            with ZipFile(out) as z:
                assert z.testzip() is None
                saved = {n: z.read(n) for n in z.namelist()}
            assert saved == result
            validate(saved, text)
            out.replace(path)
        print(path.name, "repaired; only Sales/De_bai XML changed; all other parts byte-identical")
    print("Backup:", backup.relative_to(ROOT))


if __name__ == "__main__":
    main()
