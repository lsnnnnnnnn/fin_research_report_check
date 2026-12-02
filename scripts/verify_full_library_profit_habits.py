#!/usr/bin/env python3
"""Verify full-catalog partition, distinct counts, identity groups and originals."""
import collections
import csv
import gzip
import hashlib
import json
from pathlib import Path
import subprocess
import sys

ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / '全库未明示归母/数据'


def load(name):
    return json.loads((DATA / name).read_text())


def read(name):
    p = DATA / name
    with (gzip.open if p.suffix == '.gz' else open)(p, 'rt', encoding='utf-8-sig') as f:
        return list(csv.DictReader(f))


def normalize(broker):
    return {'UBS': '瑞银证券', 'J.P. Morgan': '摩根大通'}.get(broker, broker)


def main():
    catalog = {r['report_id']: r for r in read('全库报告目录.csv.gz')}
    records = {r['report_id']: r for r in load('完整逐篇结论.json')}
    summary, index = load('结论汇总.json'), load('原件索引.json')
    tables = {t['name']: t for t in load('表格输入.json')}
    with gzip.open(DATA / '全库逐篇筛选.jsonl.gz', 'rt') as f:
        scope = {r['report_id']: r for r in map(json.loads, f)}
    assert len(scope) == len(catalog) == 18010
    included = {rid for rid, r in scope.items() if r['remaining_nonexplicit_scope']}
    excluded = {rid for rid, r in scope.items() if r['exclude_report_as_explicit_parent']}
    assert not (included & excluded)
    assert included | excluded == set(catalog)
    assert included == set(records) == set(load('保留报告ID.json'))
    assert len(included) == 270 and len(excluded) == 17740
    assert all(r.get('exclusion_evidence') for rid, r in scope.items() if rid in excluded)
    # Traditional labels and a chart/line-break occurrence must exclude the
    # whole report, while cross-report proof cannot pretend literal wording.
    assert {'1', '750', '2327', '16272797', '16273119'} <= excluded
    assert '471' in included
    for rid, r in index.items():
        p = ROOT / r['path']
        assert p.is_file() and p.stat().st_size == r['bytes']
        assert hashlib.sha256(p.read_bytes()).hexdigest() == r['sha256']
        assert r['sha256'] == catalog[rid]['actual_pdf_sha256']
    assert included <= set(index)
    unknown = {rid for rid, r in records.items() if r['unknown']}
    with_money = {rid for rid, r in records.items() if r['profit_amount_present']}
    assert unknown <= with_money
    assert summary['unresolved_reports'] == len(unknown)
    assert set(summary['unresolved_report_ids']) == unknown
    assert summary['with_profit_amount_reports'] == len(with_money)
    assert summary['no_profit_amount_reports'] == len(included - with_money)
    assert {row[0] for row in tables['仍未确认']['rows']} == unknown
    assert len(tables['仍未确认']['rows']) == len(unknown)
    assert {row[0] for row in tables['逐篇结论']['rows']} == with_money
    assert {row[0] for row in tables['无目标公司利润金额']['rows']} == included - with_money
    for rid, r in records.items():
        assert r['unknown'] == any(row.get('unknown', False) for row in r['rows']), rid
        assert not r['unknown'] or r['unknown_reason'], rid
        for row in r['rows']:
            assert row.get('physical_page') and row.get('evidence'), (rid, row)
    assert not records['117']['unknown']
    assert {'合并税后总额（分配前）', '分摊后股东利润（本篇分配链）'} <= set(records['117']['patterns'])
    assert not records['5511538']['unknown']
    assert any('税前额相符' in p for p in records['5511538']['patterns'])
    assert not records['471']['unknown']
    for rid in ['210', '416122', '8602365']:
        assert not records[rid]['unknown'] and records[rid]['adjustment_reconciliation_unknown']
    for rid in ['1437', '1532', '1533', '4577312', '15228500', '16273442', '19917071']:
        assert records[rid]['unknown']
    assert records['2023']['profit_amount_present'] and not records['2023']['unknown']
    # Every grouped count uses distinct reports; each denominator is rebuilt
    # independently from the whole catalogue before the scope filter.
    broker_all, broker_month = collections.defaultdict(set), collections.defaultdict(set)
    for rid, r in catalog.items():
        b = normalize(r['org'])
        broker_all[b].add(rid); broker_month[b, r['report_date'][:7]].add(rid)
    edges = read('已确认人报告连接.csv.gz')
    person_all, person_month = collections.defaultdict(set), collections.defaultdict(set)
    participations = set()
    for e in edges:
        rid, key, b = e['report_id'], e['person_key'], normalize(e['broker'])
        assert e['pdf_sha256'] == catalog[rid]['actual_pdf_sha256']
        person_all[key, b].add(rid); person_month[key, b, e['report_date'][:7]].add(rid)
        participations.add((key, b, rid))
    memberships = load('分组全部报告ID.json')
    for name in ['机构用法', '已确认作者用法']:
        table = tables[name]
        for values, full_group in zip(table['rows'], memberships[name]):
            row = dict(zip(table['headers'], values))
            assert all(full_group[k] == v for k, v in row.items())
            ids = set(full_group['全部报告ID'].split('、'))
            assert len(ids) == row['出现报告数']
            assert ids <= with_money
            assert all(row['净利润怎样写'] in records[rid]['patterns'] for rid in ids)
            if name == '机构用法':
                denominator = broker_all[row['机构']]
                assert row['全库该机构报告数'] == len(denominator)
                expect = {rid for rid in with_money if records[rid]['broker'] == row['机构'] and row['净利润怎样写'] in records[rid]['patterns']}
            else:
                key = row['同人标识']
                denominator = person_all[key, row['机构']]
                assert row['全库已确认该作者在该机构报告数'] == len(denominator)
                assert all((key, row['机构'], rid) in participations for rid in ids)
                expect = {rid for rid in with_money if (key, row['机构'], rid) in participations and row['净利润怎样写'] in records[rid]['patterns']}
            assert ids == expect and ids <= denominator
            assert row['占全库同组报告百分比'] == round(len(ids) / len(denominator) * 100, 4)
            assert row['其中仍未确认报告数'] == len(ids & unknown)
            dates = [records[rid]['report_date'] for rid in ids]
            assert row['最早出现日期'] == min(dates) and row['最晚出现日期'] == max(dates)
    for name in ['机构按月', '作者按月']:
        table = tables[name]
        for values in table['rows']:
            r = dict(zip(table['headers'], values))
            ids = set(r['全部报告ID'].split('、'))
            assert len(ids) == r['出现报告数']
            assert all(records[rid]['report_date'][:7] == r['月份'] for rid in ids)
            den = (broker_month[r['机构'], r['月份']] if name == '机构按月' else person_month[r['同人标识'], r['机构'], r['月份']])
            header = '全库机构当月报告数' if name == '机构按月' else '全库已确认作者机构当月报告数'
            assert r[header] == len(den) and ids <= den
    subprocess.run([sys.executable, str(ROOT / 'scripts/parent_forecast_research/verify_plain_research_tables.py'),
                    str(DATA / '表格输入.json'), str(ROOT / '全库未明示归母报告用法_20261202.xlsx'),
                    '--out', str(DATA / '工作簿逐格核验.json')], check=True)
    result = {'status': 'PASS', 'whole_catalog_partition': True, 'whole_report_exclusion': True,
              'unique_report_counting': True, 'known_adjustment_vs_unknown_ownership_separate': True,
              'original_PDF_SHA_checks': len(index), 'full_catalog_broker_and_identity_denominators': True,
              'monthly_denominators_and_periods': True, 'snapshot_reports': len(catalog),
              'retained_reports': len(records), 'unresolved_reports': len(unknown)}
    (DATA / '交付核验.json').write_text(json.dumps(result, ensure_ascii=False, indent=2) + '\n')
    print(json.dumps(result, ensure_ascii=False))


if __name__ == '__main__':
    main()
