#!/usr/bin/env python3
"""Finish native workbook navigation, run checks and refresh the file manifest."""
import argparse
import hashlib
import json
from pathlib import Path
import subprocess
import sys

from apply_verified_review import BASELINE, BOOK, dump, load, sha
from package_profit_uncertainty_review import add_filters


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('phase', choices=('workbook', 'manifest'))
    args = parser.parse_args()
    root = Path(__file__).resolve().parents[1]
    book = root / BOOK
    if args.phase == 'workbook':
        add_filters(book, load(root / '数据/表格输入.json'))
        metadata_path = Path(str(book) + '.build.json')
        metadata = load(metadata_path)
        metadata['artifact_export_sha256'] = metadata['sha256']
        metadata.update(sha256=sha(book), frozenLeadingColumns=2, nativeAutoFiltersAdded=True)
        dump(metadata_path, metadata)
        subprocess.run([
            sys.executable, str(root / 'scripts/parent_forecast_research/verify_plain_research_tables.py'),
            str(root / '数据/表格输入.json'), str(book), '--out', str(root / '数据/工作簿逐格核验.json'),
        ], check=True)
        subprocess.run([sys.executable, str(root / 'scripts/verify_semantic_regressions.py')], check=True)
        dump(root / '数据/交付核验.json', {
            'status': 'PASS', 'reports': 360, 'original_PDFs_unchanged': True,
            'independent_semantic_regression_tests': 13, 'workbook_sha256': sha(book),
            'baseline_commit': BASELINE,
        })
    else:
        old_manifest = root / '数据/旧版_d030272/初版文件清单.json'
        if not old_manifest.exists():
            old_manifest.write_bytes(subprocess.check_output(['git', 'show', BASELINE + ':文件清单.json'], cwd=root))
        files = []
        for path in sorted(root.rglob('*')):
            rel = path.relative_to(root)
            if any(part in ('.git', 'node_modules', '__pycache__') for part in rel.parts):
                continue
            if not path.is_file() or path.name in ('.DS_Store', '文件清单.json'):
                continue
            files.append({'path': str(rel), 'bytes': path.stat().st_size, 'sha256': sha(path)})
        dump(root / '文件清单.json', {'reports': 360, 'baseline_main_reports': 321, 'baseline_appendix_reports': 39, 'files': files})
        print(json.dumps({'manifest_files': len(files), 'reports': 360}), flush=True)


if __name__ == '__main__':
    main()
