#!/usr/bin/env python3
"""Verify delivered file hashes, all workbook cells and relative PDF links."""
import hashlib
import json
from pathlib import Path
import subprocess
import sys


def sha256(path):
    digest = hashlib.sha256()
    with path.open('rb') as stream:
        for block in iter(lambda: stream.read(1024 * 1024), b''):
            digest.update(block)
    return digest.hexdigest()


def main():
    root = Path(__file__).resolve().parents[1]
    manifest = json.loads((root / '文件清单.json').read_text(encoding='utf-8'))
    for record in manifest['files']:
        path = root / record['path']
        if not path.is_file():
            raise SystemExit('Missing file: ' + record['path'])
        if path.stat().st_size != record['bytes'] or sha256(path) != record['sha256']:
            raise SystemExit('Changed file: ' + record['path'])
    originals = list((root / '原件').rglob('*.pdf'))
    notes = list((root / '逐篇说明').glob('*.md'))
    assert len(originals) == len(notes) == 360
    assert manifest['reports'] == 360
    subprocess.run([
        sys.executable,
        str(root / 'scripts/verify_semantic_regressions.py'),
    ], check=True)
    subprocess.run([
        sys.executable,
        str(root / 'scripts/parent_forecast_research/verify_plain_research_tables.py'),
        str(root / '数据/表格输入.json'),
        str(root / '净利润研报核查_修订版_20261202.xlsx'),
    ], check=True)
    print(json.dumps({
        'status': 'PASS',
        'delivery_files_verified': len(manifest['files']),
        'complete_PDFs': len(originals),
        'per_report_notes': len(notes),
    }, ensure_ascii=False))


if __name__ == '__main__':
    main()
