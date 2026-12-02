#!/usr/bin/env python3
"""Preserve plain styling and add native fixed PDF links, filters and panes."""
import hashlib
import json
from pathlib import Path
import re
import zipfile
import xml.etree.ElementTree as ET

from package_profit_uncertainty_review import add_filters

ROOT = Path(__file__).resolve().parents[1]
BOOK = ROOT / '全库未明示归母报告用法_20261202.xlsx'
DATA = ROOT / '全库未明示归母/数据'
MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PKG = 'http://schemas.openxmlformats.org/package/2006/relationships'
T = '{' + MAIN + '}'
ET.register_namespace('', MAIN)
ET.register_namespace('r', REL)


def main():
    tables = json.loads((DATA / '表格输入.json').read_text())
    add_filters(BOOK, tables)
    temp = BOOK.with_suffix('.native.tmp')
    links = 0
    with zipfile.ZipFile(BOOK) as src, zipfile.ZipFile(temp, 'w', zipfile.ZIP_DEFLATED) as dst:
        extra = {}
        for item in src.infolist():
            content = src.read(item.filename)
            if not re.fullmatch(r'xl/worksheets/sheet\d+\.xml', item.filename):
                dst.writestr(item, content)
                continue
            root = ET.fromstring(content)
            rel_file = 'xl/worksheets/_rels/' + Path(item.filename).name + '.rels'
            rels = ET.fromstring(src.read(rel_file)) if rel_file in src.namelist() else ET.Element('{' + PKG + '}Relationships')
            hyperlinks = ET.Element(T + 'hyperlinks')
            for cell in root.findall('.//' + T + 'c'):
                formula = cell.find(T + 'f')
                if formula is None or not (formula.text or '').startswith('HYPERLINK('):
                    continue
                match = re.fullmatch(r'HYPERLINK\("((?:[^"]|"")*)","((?:[^"]|"")*)"\)', formula.text)
                assert match, formula.text
                target, text = (s.replace('""', '"') for s in match.groups())
                cell.remove(formula)
                for child in list(cell):
                    if child.tag in {T + 'v', T + 'is'}:
                        cell.remove(child)
                cell.set('t', 'inlineStr')
                ET.SubElement(ET.SubElement(cell, T + 'is'), T + 't').text = text
                rid = 'pdfLink' + str(links + 1)
                ET.SubElement(rels, '{' + PKG + '}Relationship', {
                    'Id': rid, 'Type': REL + '/hyperlink', 'Target': target, 'TargetMode': 'External'})
                ET.SubElement(hyperlinks, T + 'hyperlink', {'ref': cell.get('r'), '{' + REL + '}id': rid})
                links += 1
            if len(hyperlinks):
                # OpenXML: hyperlinks follow data validations/filters and precede
                # printing settings, margins, drawings and extension lists.
                before = {'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks',
                          'colBreaks', 'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags',
                          'drawing', 'legacyDrawing', 'legacyDrawingHF', 'picture', 'oleObjects',
                          'controls', 'webPublishItems', 'tableParts', 'extLst'}
                at = next((i for i, e in enumerate(root) if e.tag.removeprefix(T) in before), len(root))
                root.insert(at, hyperlinks)
                extra[rel_file] = ET.tostring(rels, encoding='utf-8', xml_declaration=True)
            dst.writestr(item, ET.tostring(root, encoding='utf-8', xml_declaration=True))
        for name, content in extra.items():
            assert name not in src.namelist(), 'Unexpected existing worksheet relationships'
            dst.writestr(name, content)
    temp.replace(BOOK)
    build_path = Path(str(BOOK) + '.build.json')
    build = json.loads(build_path.read_text())
    build['artifact_export_sha256'] = build['sha256']
    build.update(sha256=hashlib.sha256(BOOK.read_bytes()).hexdigest(), nativeFixedHyperlinks=links,
                 frozenLeadingColumns=2, nativeAutoFiltersAdded=True)
    build_path.write_text(json.dumps(build, ensure_ascii=False, indent=2) + '\n')
    print(json.dumps({'native_PDF_links': links, 'filters_and_panes': True}))


if __name__ == '__main__':
    main()
