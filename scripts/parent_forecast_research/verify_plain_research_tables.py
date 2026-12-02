#!/usr/bin/env python3
"""Compare the saved XLSX cells with the complete scalar tables JSON."""
import argparse
import datetime as dt
import decimal
import hashlib
import json
import pathlib
import posixpath
import re
import xml.etree.ElementTree as ET
import zipfile

NS = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
TAG = "{" + NS["s"] + "}"
ID = re.compile(r"代码|报告ID|编号|identifier|_id$", re.I)
DATE = re.compile(r"日期$|_date$", re.I)
LINK = re.compile(r"原件|本地.*PDF|pdf.*(path|link)|^PDF$", re.I)


def reference(cell):
    match = re.fullmatch(r"([A-Z]+)([0-9]+)", cell)
    if not match:
        raise ValueError(f"invalid_cell_reference: {cell}")
    col = 0
    for letter in match[1]:
        col = col * 26 + ord(letter) - 64
    return int(match[2]) - 1, col - 1


def excel_date(value, header):
    if isinstance(value, str) and DATE.search(header) and re.fullmatch(r"\d{4}-\d{2}-\d{2}", value):
        try:
            day = dt.date.fromisoformat(value)
        except ValueError:
            return None
        return (day - dt.date(1899, 12, 30)).days
    return None


def is_link(header, value):
    return (isinstance(value, str) and "\n" not in value and LINK.search(header)
            and re.search(r"\.pdf(?:#.*)?$", value, re.I))


def expected(value, header):
    if value is None:
        return "", "string"
    date = excel_date(value, header)
    if date is not None:
        return str(date), "date"
    if ID.search(header):
        return str(value), "string"
    return value, "number" if isinstance(value, (int, float)) and not isinstance(value, bool) else "string"


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("tables_json")
    parser.add_argument("workbook")
    parser.add_argument("--out")
    args = parser.parse_args()
    source = json.loads(pathlib.Path(args.tables_json).read_text())
    tables = source if isinstance(source, list) else source["tables"]
    workbook = pathlib.Path(args.workbook)
    results = []
    links = set()
    total_links = 0
    with zipfile.ZipFile(workbook) as z:
        strings = []
        if "xl/sharedStrings.xml" in z.namelist():
            shared = ET.fromstring(z.read("xl/sharedStrings.xml"))
            strings = ["".join(si.itertext()) for si in shared]
        styles = ET.fromstring(z.read("xl/styles.xml"))
        formats = styles.find("s:cellXfs", NS)
        style_fill = [int(style.get("fillId", "0")) for style in formats]
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        relationships = {r.get("Id"): r.get("Target") for r in rels}
        sheets = ET.fromstring(z.read("xl/workbook.xml")).find("s:sheets", NS)
        assert [s.get("name") for s in sheets] == [t["name"] for t in tables], "sheet_order_or_names"
        for metadata, table in zip(sheets, tables):
            target = relationships[metadata.get("{" + NS["r"] + "}id")]
            sheet_path = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join("xl", target))
            # New tables use native fixed hyperlinks; historical deliveries used
            # HYPERLINK formulas. Verify either representation against the target.
            sheet_root = ET.fromstring(z.read(sheet_path))
            rel_path = posixpath.join(posixpath.dirname(sheet_path), '_rels', posixpath.basename(sheet_path) + '.rels')
            native_rels = {}
            if rel_path in z.namelist():
                native_rels = {e.get('Id'): e.get('Target') for e in ET.fromstring(z.read(rel_path))
                               if e.get('Type', '').endswith('/hyperlink')}
            native_links = {}
            for e in sheet_root.findall('s:hyperlinks/s:hyperlink', NS):
                target = native_rels.get(e.get('{' + NS['r'] + '}id'), '')
                native_links[e.get('ref')] = target + ('#' + e.get('location') if e.get('location') else '')
            rows = [table["headers"]] + table["rows"]
            width = len(table["headers"])
            checked = 0
            seen = set()
            frozen_header_seen = False
            with z.open(sheet_path) as stream:
                for _, element in ET.iterparse(stream, events=("end",)):
                    if element.tag == TAG + "pane":
                        assert element.get("state") == "frozen" and element.get("ySplit") == "1", f"{table['name']}: freeze_header"
                        frozen_header_seen = True
                    if element.tag != TAG + "c":
                        continue
                    cell = element.get("r")
                    ri, ci = reference(cell)
                    value = element.find("s:v", NS)
                    formula = element.find("s:f", NS)
                    v = value.text or "" if value is not None else ""
                    kind = element.get("t", "n")
                    if kind == "s":
                        v = strings[int(v)]
                    elif kind == "inlineStr":
                        inline = element.find("s:is", NS)
                        v = "".join(inline.itertext()) if inline is not None else ""
                    assert kind != "e", f"{table['name']}!{cell}: formula_error {v}"
                    assert style_fill[int(element.get("s", "0"))] in (0, 1), f"{table['name']}!{cell}: background_fill"
                    if ri >= len(rows) or ci >= width:
                        assert not v and formula is None, f"{table['name']}!{cell}: unexpected_extra_content"
                        element.clear()
                        continue
                    wanted = rows[ri][ci]
                    header = table["headers"][ci]
                    seen.add((ri, ci))
                    checked += 1
                    if ri and is_link(header, wanted):
                        escaped = wanted.replace('"', '""')
                        wanted_formula = f'HYPERLINK("{escaped}","{escaped}")'
                        formula_ok = formula is not None and (formula.text or "").lstrip("=") == wanted_formula
                        native_ok = native_links.get(cell) == wanted and formula is None and v == wanted
                        assert formula_ok or native_ok, f"{table['name']}!{cell}: hyperlink"
                        total_links += 1
                        if not re.match(r"https?:", wanted, re.I):
                            links.add((workbook.parent / wanted.split("#", 1)[0]).resolve())
                    else:
                        assert formula is None, f"{table['name']}!{cell}: unexpected_formula"
                        wanted, wanted_kind = (wanted, "string") if not ri else expected(wanted, header)
                        if wanted_kind in ("number", "date"):
                            assert kind not in ("s", "inlineStr", "str"), f"{table['name']}!{cell}: numeric_or_date_saved_as_text"
                            assert decimal.Decimal(v) == decimal.Decimal(str(wanted)), f"{table['name']}!{cell}: numeric_mismatch {wanted!r} != {v!r}"
                        else:
                            assert str(wanted) == v, f"{table['name']}!{cell}: text_mismatch {wanted!r} != {v!r}"
                            if wanted != "":
                                assert kind in ("s", "inlineStr", "str"), f"{table['name']}!{cell}: source_string_was_retyped"
                    element.clear()
            assert frozen_header_seen, f"{table['name']}: missing_frozen_header"
            for ri, row in enumerate(rows):
                for ci, value in enumerate(row):
                    assert (ri, ci) in seen or value in (None, ""), f"{table['name']}: missing_nonempty_cell r{ri+1}c{ci+1}"
            results.append({"sheet": table["name"], "rows": len(table["rows"]), "columns": width, "cells_checked": checked})
        for pdf in links:
            assert pdf.is_file(), f"missing_local_pdf: {pdf}"
    result = {"sha256": hashlib.sha256(workbook.read_bytes()).hexdigest(), "sheets": results,
              "hyperlinks_checked": total_links, "distinct_local_PDFs_checked": len(links),
              "all_cells_match": True, "string_amounts_and_identifiers_preserved": True,
              "background_fills_added": False}
    if args.out:
        pathlib.Path(args.out).write_text(json.dumps(result, ensure_ascii=False, indent=2))
    print(json.dumps(result, ensure_ascii=False))


if __name__ == "__main__":
    main()
