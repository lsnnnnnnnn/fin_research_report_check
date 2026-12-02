#!/usr/bin/env python3
"""Rebuild the plain full-catalog habit tables from delivered, adjudicated evidence.

No company database is changed or required. Report IDs, not financial cells or
coauthors, are the counting unit. Identity grouping uses maintained person keys.
"""
import collections
import csv
import gzip
import hashlib
import json
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / '全库未明示归母'
DATA = OUT / '数据'
BOOK = '全库未明示归母报告用法_20261202.xlsx'
BROKER_ALIASES = {'UBS': '瑞银证券', 'J.P. Morgan': '摩根大通'}


def broker_name(name):
    # These two single-report aliases were checked against the original legal
    # entity statement, not inferred from a shared international group brand.
    return BROKER_ALIASES.get(name, name)


def load(name):
    return json.loads((DATA / name).read_text(encoding='utf-8'))


def dump(name, value):
    (DATA / name).write_text(json.dumps(value, ensure_ascii=False, indent=2) + '\n')


def read(name):
    p = DATA / name
    with (gzip.open if p.suffix == '.gz' else open)(p, 'rt', encoding='utf-8-sig', newline='') as stream:
        return list(csv.DictReader(stream))


def join(value):
    if isinstance(value, list):
        return '\n'.join(join(v) for v in value)
    if isinstance(value, dict):
        return json.dumps(value, ensure_ascii=False)
    return '' if value is None else str(value)


def yes(value):
    return '是' if value else '否'


def evidence_text(record):
    evidence = record.get('evidence', '')
    if isinstance(evidence, list):
        return '\n'.join(f"第{e.get('physical_page', '?')}页：{e.get('original_text') or e.get('context') or join(e)}"
                         if isinstance(e, dict) else str(e) for e in evidence)
    return join(evidence)


def first_page(record):
    for row in record.get('rows', []):
        if row.get('physical_page'):
            return str(row['physical_page'])
    evidence = record.get('evidence', [])
    if isinstance(evidence, list):
        for row in evidence:
            if isinstance(row, dict) and row.get('physical_page'):
                return str(row['physical_page'])
    return '1'


def walk_evidence(value):
    if isinstance(value, dict):
        yield value
        for child in value.values():
            yield from walk_evidence(child)
    elif isinstance(value, list):
        for child in value:
            yield from walk_evidence(child)


def main():
    catalog = {r['report_id']: r for r in read('全库报告目录.csv.gz')}
    rosters = {r['report_id']: r for r in read('全库报告署名.csv.gz')}
    name_supplement_path = DATA / '补充原件署名.json'
    name_supplements = json.loads(name_supplement_path.read_text()) if name_supplement_path.exists() else {}
    edges = read('已确认人报告连接.csv.gz')
    index = load('原件索引.json')
    cohort = set(load('保留报告ID.json'))
    annual = load('年度裸名报告逐项判定.json')
    other = load('其他报告逐项判定.json')
    override_file = DATA / '最终漏项更正.json'
    overrides = json.loads(override_file.read_text()) if override_file.exists() else {}
    other = [{**r, **overrides.get(r['report_id'], {})} for r in other]
    assert len(catalog) == 18010
    assert not ({r['report_id'] for r in annual} & {r['report_id'] for r in other})
    assert {r['report_id'] for r in annual + other} == cohort
    records = []
    for raw in annual + other:
        r = dict(raw)
        rid = r['report_id']
        meta = catalog[rid]
        r.update(company=meta['stock_name'], broker=broker_name(meta['org']), broker_recorded=meta['org'], report_date=meta['report_date'],
                 title=meta['title'], authors=rosters[rid]['display_names'],
                 pdf_sha256=index[rid]['sha256'], pdf_path=index[rid]['path'])
        if rid in name_supplements:
            r['authors'] = '、'.join(name_supplements[rid]['names'])
            r['byline_supplement'] = name_supplements[rid]
        r['profit_amount_present'] = raw.get('profit_amount_present', True)
        r['shareholder_layer_unresolved'] = raw.get('shareholder_layer_unresolved', raw.get('shareholder_layer_unknown', False))
        r['original_profit_meaning_unresolved'] = raw.get('original_profit_meaning_unresolved', False)
        r['unknown'] = bool(raw['unresolved_any_relevant_profit'])
        assert r['unknown'] == bool(raw['unknown'])
        assert not r['unknown'] or r['profit_amount_present']
        types = raw.get('types', raw.get('type', []))
        r['patterns'] = sorted(set(t for t in types if not t.startswith('存在部分金额')))
        if not r['patterns']:
            raise ValueError(f'No metric pattern: {rid}')
        if r['unknown']:
            r['unknown_reason'] = raw.get('unknown_reason') or (
                raw['conclusion'] if rid in {a['report_id'] for a in annual} else
                '有利润金额，但原文未给足以确定股东层级的说明；具体原行及缺口见原文与计算表。')
        else:
            r['unknown_reason'] = ''
        records.append(r)
    records.sort(key=lambda r: (r['broker'], r['report_date'], int(r['report_id'])))
    by_id = {r['report_id']: r for r in records}
    profit = [r for r in records if r['profit_amount_present']]
    unknown = [r for r in profit if r['unknown']]
    no_amount = [r for r in records if not r['profit_amount_present']]
    known = [r for r in profit if not r['unknown']]
    broker_all = collections.defaultdict(set)
    broker_month_all = collections.defaultdict(set)
    for r in catalog.values():
        broker_all[broker_name(r['org'])].add(r['report_id'])
        broker_month_all[broker_name(r['org']), r['report_date'][:7]].add(r['report_id'])
    person_all = collections.defaultdict(set)
    person_month_all = collections.defaultdict(set)
    persons_by_report = collections.defaultdict(list)
    info = {}
    for e in edges:
        e = {**e, 'broker': broker_name(e['broker'])}
        rid, key, broker = e['report_id'], e['person_key'], e['broker']
        assert rid in catalog
        assert e['pdf_sha256'] == catalog[rid]['actual_pdf_sha256']
        person_all[key, broker].add(rid)
        person_month_all[key, broker, e['report_date'][:7]].add(rid)
        persons_by_report[rid].append(e)
        info[key, broker] = e
    groups = collections.defaultdict(set)
    month_groups = collections.defaultdict(set)
    author_groups = collections.defaultdict(set)
    author_month_groups = collections.defaultdict(set)
    for r in profit:
        rid, broker, month = r['report_id'], r['broker'], r['report_date'][:7]
        for pattern in r['patterns']:
            groups[broker, pattern].add(rid)
            month_groups[broker, month, pattern].add(rid)
            for e in persons_by_report[rid]:
                assert e['broker'] == broker, (rid, e['broker'], broker)
                author_groups[e['person_key'], broker, pattern].add(rid)
                author_month_groups[e['person_key'], broker, month, pattern].add(rid)

    def link(r):
        return r['pdf_path'] + '#page=' + first_page(r)

    def sorted_ids(ids):
        return sorted(ids, key=lambda rid: (by_id[rid]['report_date'], int(rid)))

    def group_tail(ids, denominator):
        rows = [by_id[i] for i in sorted_ids(ids)]
        roles = sorted({('财务摘要或正文' if str(row.get('table_role', '')).startswith('原文财务表/正文') else str(row.get('table_role', '')))
                        for r in rows for row in r.get('rows', []) if row.get('table_role')})
        return ['；'.join(roles), len(ids), denominator, round(len(ids) / denominator * 100, 4),
                min(r['report_date'] for r in rows), max(r['report_date'] for r in rows),
                '、'.join(sorted({r['report_date'][:7] for r in rows})),
                sum(r['unknown'] for r in rows),
                '\n'.join(f"{r['report_id']} {r['company']} {r['report_date']}" for r in rows[:3]),
                link(rows[0]), '、'.join(sorted_ids(ids))]

    group_headers = ['出现位置', '出现报告数', '全库同组报告数', '占全库同组报告百分比', '最早出现日期', '最晚出现日期',
                     '出现月份', '其中仍未确认报告数', '例子', '例子原件', '全部报告ID']
    broker_rows = [[broker, pattern] + group_tail(ids, len(broker_all[broker]))
                   for (broker, pattern), ids in sorted(groups.items(), key=lambda x: (-len(x[1]), x[0]))]
    author_rows = []
    for (key, broker, pattern), ids in sorted(author_groups.items(), key=lambda x: (-len(x[1]), x[0])):
        e = info[key, broker]
        certs = sorted({z['certificates'] for rid in ids for z in persons_by_report[rid] if z['person_key'] == key})
        author_rows.append([e['name'], broker, key, '、'.join(certs), pattern] + group_tail(ids, len(person_all[key, broker])))
    broker_month_rows = [[b, m, p, len(ids), len(broker_month_all[b, m]),
                          round(len(ids) / len(broker_month_all[b, m]) * 100, 4),
                          '、'.join(sorted_ids(ids))]
                         for (b, m, p), ids in sorted(month_groups.items())]
    author_month_rows = [[info[key, b]['name'], b, key, m, p, len(ids), len(person_month_all[key, b, m]),
                          '、'.join(sorted_ids(ids))]
                         for (key, b, m, p), ids in sorted(author_month_groups.items())]
    unlinked = []
    for r in profit:
        confirmed = {e['name'] for e in persons_by_report[r['report_id']]}
        for name in r['authors'].split('、'):
            if name and name not in confirmed and name not in {'署名未定', '未知', '未列名'}:
                unlinked.append([name, r['broker'], r['report_id'], r['company'], r['report_date'],
                                 '；'.join(r['patterns']), yes(r['unknown']),
                                 '本篇署名尚未连接已确认自然人；逐篇列示，不跨报告合并为同一人。', link(r)])
    report_headers = ['报告ID', '公司', '机构', '报告日期', '报告署名', '净利润怎样写', '利润口径是否仍有未明处',
                      '具体结论', '仍缺什么', '原件异常或适用范围', '原件', '目录原机构名']

    def report_row(r):
        return [r['report_id'], r['company'], r['broker'], r['report_date'], r['authors'],
                '；'.join(r['patterns']), '尚有未确认处' if r['unknown'] else '已能说明',
                r['conclusion'], r['unknown_reason'], join(r.get('anomaly', '')), link(r), r['broker_recorded']]

    original_rows = []
    counterpart_rows = []
    for r in profit:
        for row in r.get('rows', []):
            page = str(row.get('physical_page') or first_page(r))
            raw = row.get('source_row_text') or row.get('evidence') or row.get('original_label', '')
            explanation = row.get('explanation') or row.get('evidence') or ''
            original_rows.append([r['report_id'], r['company'], r['broker'], r['report_date'], r['authors'],
                                  page, row.get('table_role', ''), row.get('original_label', ''),
                                  row.get('period_printed') or row.get('period') or '见原文同页表头/上下文',
                                  row.get('printed_amount') or '', row.get('unit') or '', row.get('currency') or '',
                                  row.get('type', ''), yes(row.get('unknown', False)), join(raw), join(explanation),
                                  r['pdf_path'] + '#page=' + page])
        seen_counterparts = set()
        for e in walk_evidence(r):
            counterpart = str(e.get('report_id', ''))
            quote = e.get('original_text')
            if counterpart not in index or counterpart == r['report_id'] or not quote or not e.get('physical_page'):
                continue
            source = index[counterpart]
            assert catalog[counterpart]['stock_code'] == catalog[r['report_id']]['stock_code'], (r['report_id'], counterpart)
            page = str(e.get('physical_page') or '1')
            key = (counterpart, page, quote)
            if key in seen_counterparts:
                continue
            seen_counterparts.add(key)
            counterpart_rows.append([r['report_id'], r['company'], counterpart, source['broker'], source['report_date'],
                                     page, quote, e.get('context', '') or e.get('explanation', ''),
                                     '12月2日事后核对；只解释列明的公司、期间和指标，原报告仍未字面明示归母。',
                                     source['path'] + '#page=' + page])
    for rid, counterpart, page, why in [
        ('471', '4600619', '2', '同公司、同券商、同两位执业编号；后篇明示2026–28归母，整张重要指标表同向量。'),
        ('4599339', '4591407', '1', '同公司2026H1营收18.10亿元、扣非归母−3.71亿元，与本篇扣非净利实际相同。'),
        ('18150916', '16272650', '10', '同公司2026H1收入18.40亿元、归母1.01亿元，同期收入利润及21.9%增速对应。'),
    ]:
        source = index[counterpart]
        counterpart_rows.append([rid, by_id[rid]['company'], counterpart, source['broker'], source['report_date'],
                                 page, why, why, '12月2日事后核对；不把他家未来预测替代本券商预测。',
                                 source['path'] + '#page=' + page])
    tables = [
        {'name': '机构用法', 'headers': ['机构', '净利润怎样写'] +
         [('全库该机构报告数' if h == '全库同组报告数' else h) for h in group_headers], 'rows': broker_rows},
        {'name': '已确认作者用法', 'headers': ['作者', '机构', '同人标识', '执业编号', '净利润怎样写'] +
         [('全库已确认该作者在该机构报告数' if h == '全库同组报告数' else h) for h in group_headers], 'rows': author_rows},
        {'name': '仍未确认', 'headers': report_headers, 'rows': [report_row(r) for r in unknown]},
        {'name': '逐篇结论', 'headers': report_headers, 'rows': [report_row(r) for r in profit]},
        {'name': '原文与计算', 'headers': ['报告ID', '公司', '机构', '报告日期', '报告署名', '物理页', '表或正文',
                                      '原标签或原行', '期间', '金额或向量（原文为准）', '原行单位', '原行币种',
                                      '该行解释', '该行仍未确认', '原文或计算依据', '具体解释', '原件'], 'rows': original_rows},
        {'name': '跨篇对照原文', 'headers': ['报告ID', '公司', '对照报告ID', '对照机构', '对照报告日期',
                                          '物理页', '对照原文', '说明', '适用范围', '对照原件'], 'rows': counterpart_rows},
        {'name': '机构按月', 'headers': ['机构', '月份', '净利润怎样写', '出现报告数', '全库机构当月报告数',
                                     '占当月机构报告百分比', '全部报告ID'], 'rows': broker_month_rows},
        {'name': '作者按月', 'headers': ['作者', '机构', '同人标识', '月份', '净利润怎样写', '出现报告数',
                                     '全库已确认作者机构当月报告数', '全部报告ID'], 'rows': author_month_rows},
        {'name': '署名未连接身份', 'headers': ['署名', '机构', '报告ID', '公司', '报告日期', '净利润怎样写',
                                         '报告仍未确认', '为何逐篇列出', '原件'], 'rows': unlinked},
        {'name': '无目标公司利润金额', 'headers': ['报告ID', '公司', '机构', '报告日期', '报告署名', '原文情况',
                                               '结论', '原件'],
         'rows': [[r['report_id'], r['company'], r['broker'], r['report_date'], r['authors'],
                   '；'.join(r['patterns']), r['conclusion'], link(r)] for r in no_amount]},
    ]
    # Very long ID strings make a summary row hundreds of points tall. Preserve
    # complete membership in machine-readable evidence; Excel readers can filter
    # the per-report tab by the same institution and pattern.
    memberships = {}
    for t in tables[:2]:
        memberships[t['name']] = [dict(zip(t['headers'], row)) for row in t['rows']]
        t['headers'] = t['headers'][:-1]
        t['rows'] = [row[:-1] for row in t['rows']]
    dump('分组全部报告ID.json', memberships)
    for name in ['已确认作者用法', '作者按月']:
        t = next(t for t in tables if t['name'] == name)
        col = t['headers'].index('同人标识')
        t['headers'].append(t['headers'].pop(col))
        t['rows'] = [row[:col] + row[col+1:] + [row[col]] for row in t['rows']]
    for t in tables:
        t['compactRows'] = True
        t['columnWidths'] = {'同人标识': 215, '净利润怎样写': 250, '具体结论': 460, '仍缺什么': 400,
                             '原文或计算依据': 480, '具体解释': 420, '原标签或原行': 300,
                             '全部报告ID': 300, '原件异常或适用范围': 400, '对照原文': 600, '出现月份': 260}
        if t['name'] == '无目标公司利润金额':
            t['columnWidths'].update({'原文情况': 300, '结论': 400})
    dump('完整逐篇结论.json', records)
    dump('表格输入.json', tables)
    summary = {
        'snapshot_at': '2026-12-01 15:55:39 Asia/Shanghai',
        'reviewed_at': '2026-12-02',
        'scope_rule': '整篇目标公司有明示归母即排除，包括历史、季度、预测、图、归母比例及扣非归母；同业公司的归母不触发排除。',
        'catalog_reports': len(catalog), 'excluded_explicit_parent_reports': len(catalog) - len(cohort),
        'retained_reports': len(records), 'with_profit_amount_reports': len(profit),
        'no_profit_amount_reports': len(no_amount), 'explained_reports': len(known),
        'unresolved_reports': len(unknown), 'unresolved_report_ids': sorted([r['report_id'] for r in unknown], key=int),
        'unresolved_but_metric_family_known': sum(r['metric_family_known'] for r in unknown),
        'unresolved_shareholder_layer': sum(r['shareholder_layer_unresolved'] for r in unknown),
        'unresolved_by_broker': dict(collections.Counter(r['broker'] for r in unknown).most_common()),
        'with_profit_amount_by_broker': dict(collections.Counter(r['broker'] for r in profit).most_common()),
        'table_sizes': {t['name']: len(t['rows']) for t in tables},
        'counting_unit': '唯一报告ID；同篇跨年、跨表、共同署名不增加报告数；分类可以交叉，不相加为总数。',
        'author_rule': '只有已确认同人键进入个人统计；联合署名仅说明参与报告，不证明个人独立创制口径。',
        'time_rule': '月份按报告日；最早至最晚只指观测到的报告日，不表示中间所有报告均采用该写法；12月只有截至12月1日数据。',
        'unknown_rule': '本篇目标公司自身利润预测或业绩引用，任一相关金额的类别或股东层级仍不能说明即计一篇；已明确调整后且有分摊后结构依据的利润，仅历史调整桥未公开不单独计入。第三方共识字段未核单独标明，不当本分析师预测，也不扩大自家口径未知。没有目标公司利润金额、币种未明或没有年度预测也不单独计入。',
        'broker_aliases_verified_from_original_legal_entity': BROKER_ALIASES,
    }
    dump('结论汇总.json', summary)
    print(json.dumps(summary, ensure_ascii=False, indent=2))


if __name__ == '__main__':
    main()
