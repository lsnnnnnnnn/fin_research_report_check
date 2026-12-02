#!/usr/bin/env python3
"""Build the corrected 360-report delivery from PDF-checked adjudications.

The supplied review is an input, not automatic permission to adopt its values.
Only the separately recorded PDF checks supply corrected candidate values.
"""
import argparse
from collections import Counter, defaultdict
import csv
from decimal import Decimal
import gzip
import hashlib
import json
from pathlib import Path
import re
import shutil
import subprocess


BASELINE = 'd0302721d2d04444cfe9b33bb11c0deca35c01fd'
BOOK = '净利润研报核查_修订版_20261202.xlsx'
INPUT_NAME = '净利润研报核查_20261202_360篇明细.json'


def load(path):
    return json.loads(path.read_text(encoding='utf-8'))


def dump(path, data):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')


def sha(path):
    digest = hashlib.sha256()
    with path.open('rb') as stream:
        for block in iter(lambda: stream.read(1024 * 1024), b''):
            digest.update(block)
    return digest.hexdigest()


def year(value):
    found = re.findall(r'(?:19|20)\d{2}', str(value))
    if len(found) != 1:
        raise ValueError('An independently checked fiscal year is required: ' + str(value))
    return found[0]


def number(value):
    text = str(value).replace(',', '').replace('，', '').replace('−', '-').strip()
    if text.startswith('(') and text.endswith(')'):
        text = '-' + text[1:-1]
    return Decimal(text)


def scale(unit):
    if '亿' in unit:
        return Decimal('100000000')
    if '百万' in unit or 'million' in unit.lower():
        return Decimal('1000000')
    if '万' in unit:
        return Decimal('10000')
    if '元' in unit:
        return Decimal('1')
    raise ValueError('Unsupported unit: ' + unit)


def raw_value(value):
    if value.get('original_printed_amount') is not None and value.get('evidence_class') != 'calculated_candidate':
        return str(value['original_printed_amount'])
    return str(value.get('amount', value.get('printed_amount', '')))


def pages(value):
    source = value.get('physical_pages') or value.get('pages') or value.get('source_pages') or []
    return sorted({int(p) for p in source})


def label(value):
    return value.get('原标签') or value.get('original_label') or value.get('label_and_annotation') or ''


def describe(value):
    return f"{value.get('fiscal_year', '')}：{raw_value(value)}{value.get('unit', '')}（p{','.join(map(str, pages(value))) or '?'}）"


def literal_parent(text):
    return bool(re.search(r'归母|归属[于]?母公司|归属于母|母公司.*净利|Net income to shareholders', text, re.I))


def archive_baseline(root):
    legacy = root / '数据/旧版_d030272'
    if legacy.exists():
        return
    old_files = [p for p in (root / '数据').iterdir() if p.is_file()]
    legacy.mkdir()
    for path in old_files:
        shutil.move(str(path), legacy / path.name)
    for name in ['净利润未确认项核查.xlsx.build.json', '净利润未确认项核查.xlsx.inspect.ndjson']:
        path = root / name
        if path.exists():
            shutil.move(str(path), legacy / path.name)
    old_book = root / '净利润未确认项核查.xlsx'
    if old_book.exists():
        old_book.unlink()
    (legacy / '说明.md').write_text(
        '这里是初版数据，保留用于追溯，不能作为修订后的研究输入。\n\n'
        '完整初版和原Excel见固定提交：\n'
        f'https://github.com/lsnnnnnnnn/fin_research_report_check/tree/{BASELINE}\n', encoding='utf-8')


def candidate(report, check, value, kind, index):
    printed = raw_value(value)
    unit = str(value.get('unit') or '')
    normalized = format(number(printed) * scale(unit), 'f')
    fiscal_year = year(value['fiscal_year'])
    conflict_years = {year(v) for v in check.get('conflict_years', [])}
    currency_conflict_years = {year(v) for v in check.get('currency_conflict_years', [])}
    limitations = list(check.get('restrictions', []))
    currency = value.get('currency') or None
    if currency is None:
        limitations.append('币种未明示')
    if fiscal_year in conflict_years:
        limitations.append('同年来源冲突，未确定唯一采用值')
    if fiscal_year in currency_conflict_years:
        limitations.append('同篇币种标题冲突，币种尚未唯一确认')
    if kind == 'unit_inferred':
        limitations.append('单位由跨页关系推定')
    if kind in ('calculated', 'allocation_supported', 'inference'):
        limitations.append('计算或推定；不是原文明示归母')
    if kind == 'ordinary_shareholders':
        limitations.append('普通股股东口径，不等同于全体母公司权益持有人')
    if kind == 'provider_ambiguous':
        limitations.append('预测提供方未唯一确认，不纳入本券商预测')
    strict = kind == 'direct_parent' and currency is not None and fiscal_year not in conflict_years and fiscal_year not in currency_conflict_years
    if check.get('strict_block', False):
        strict = False
    method = value.get('method', '')
    if not method and kind == 'inference':
        proof = next((c for c in check.get('independent_calculations', []) if year(c['year']) == fiscal_year), None)
        if proof:
            formula = proof.get('formula') or '税前利润－所得税－少数股东损益'
            inputs = {k: v for k, v in proof.items() if k not in ('year', 'page', 'formula', 'compatible', 'rounding_error_bound')}
            method = formula + '；' + json.dumps(inputs, ensure_ascii=False)
        else:
            method = '原裸名精度值另留；归属依据见逐篇说明' if check.get('verified_proposed_values') else check['conclusion']
    return {
        'candidate_id': f"{report['report_id']}:{fiscal_year}:{kind}:{index}",
        'report_id': report['report_id'], 'company': report['company'],
        'broker_recorded': report['broker_recorded'],
        'broker': check.get('broker_verified') or report.get('broker_verified') or report['broker_recorded'],
        'fiscal_year': fiscal_year, 'period_printed': str(value.get('period_printed') or value['fiscal_year']),
        'kind': kind, 'amount': printed, 'unit': unit,
        'unit_evidence': '跨页推定' if kind == 'unit_inferred' else '见原页及核定方法',
        'currency_fact': currency, 'currency_assumption': None,
        'normalized_base_amount': normalized,
        'original_label': (value.get('原标签') or value.get('original_label') or '' ) if kind == 'calculated' else label(value),
        'label_annotation_from_input': value.get('label_and_annotation', ''),
        'physical_pages': pages(value),
        'method': method,
        'source_pdf': report['source']['pdf_repository_path'],
        'source_pdf_sha256': report['source']['pdf_sha256'],
        'source_conflict': fiscal_year in conflict_years,
        'currency_conflict': fiscal_year in currency_conflict_years,
        'strict_comparable': strict,
        'limitations': list(dict.fromkeys(limitations)),
        'verified_value_details': value,
    }


KIND_NAMES = {
    'direct_parent': '原文明示归母', 'calculated': '独立算术结果',
    'allocation_supported': '原印净利润；分配链支持归属',
    'inference': '归属推定参考值', 'unit_inferred': '单位推定参考值',
    'ordinary_shareholders': '原文普通股股东利润',
    'provider_ambiguous': '提供方未定的表内归母',
}


def build_report(report, check):
    rid = report['report_id']
    decision = report['decision_class']
    category = report['original_category']
    proposed = check.get('verified_proposed_values', [])
    old = report['current_adopted_values']
    checked_current = check.get('verified_current_values') or old
    values = []
    if category == '归母未定':
        if decision == '直接可补':
            kind = 'provider_ambiguous' if rid == '19918807' else 'direct_parent'
        elif decision == '仅可计算':
            kind = 'ordinary_shareholders' if any('普通股' in label(v) for v in proposed) else 'allocation_supported'
        else:
            kind = 'inference'
    elif category == '归属推定':
        kind = 'direct_parent' if proposed and any(literal_parent(label(v)) for v in proposed) else 'inference'
    elif category == '单位推定':
        kind = 'direct_parent' if decision == 'unit_explicit' else 'unit_inferred'
    elif category == '币种受限':
        kind = 'inference' if rid == '19923369' else 'direct_parent'
    else:
        kind = 'direct_parent'
    for i, value in enumerate(proposed or checked_current):
        values.append(candidate(report, check, value, kind, i))
    # Preserve the original bare high-precision value as a separately labelled
    # research reference when switching to a direct source of different precision.
    if category == '归属推定' and proposed and kind == 'direct_parent' and rid != '1194':
        for i, value in enumerate(checked_current):
            values.append(candidate(report, check, value, 'inference', 100 + i))
    for i, value in enumerate(check.get('verified_calculated_candidates', [])):
        values.append(candidate(report, check, value, 'calculated', 200 + i))
    direct = [v for v in values if v['kind'] == 'direct_parent']
    conflicts = sorted({year(v) for v in check.get('conflict_years', [])})
    if rid == '19918807':
        result = '归母数字可读；预测提供方未定'
    elif direct:
        result = '已找到原文明示归母'
    elif any(v['kind'] == 'ordinary_shareholders' for v in values):
        result = '原文普通股利润已找到；全体归母口径仍待界定'
    elif any(v['kind'] == 'unit_inferred' for v in values):
        result = '归母原文明示；读取单位仍靠跨页推定'
    elif any(v['kind'] in ('allocation_supported', 'calculated') for v in values):
        result = '已找到分配链；原印与计算结果分别保留'
    elif values:
        result = '原净利润可读；归属仍按研究推定保留'
    elif report.get('original_unadopted_candidates'):
        result = '原净利润可读；年度归母仍未取定'
    else:
        result = '尚无可确认的年度归母金额'
    if conflicts:
        result += '；冲突年度单列'
    return {
        'report_id': rid, 'company': report['company'],
        'broker_recorded': report['broker_recorded'],
        'broker': check.get('broker_verified') or report.get('broker_verified') or report['broker_recorded'],
        'report_date_recorded': report['report_date_recorded'],
        'baseline_category': category, 'input_review_decision': decision,
        'decision_after_review': check.get('decision_class_after_review') or decision,
        'result': result, 'conclusion': check['conclusion'],
        'review_status': check['review_status'],
        'checked_pages': check['checked_pages'], 'visual_pages': check.get('visual_pages', []),
        'conflict_years': conflicts, 'restrictions': check.get('restrictions', []),
        'currency_conflict_years': sorted({year(v) for v in check.get('currency_conflict_years', [])}),
        'attachment_differences': check.get('overrides', []),
        'superseded_or_prior_values': old,
        'candidates': values,
        'verified_alternatives': check.get('verified_alternatives', []),
        'original_unadopted_candidates': report.get('original_unadopted_candidates', []),
        'source': report['source'],
        'security_mapping': check.get('security_mapping'),
        'original_provided_review': report,
        'independent_PDF_review': check,
    }


def save_csv(path, rows):
    if not rows:
        return
    keys = list(dict.fromkeys(k for row in rows for k in row))
    with gzip.open(path, 'wt', encoding='utf-8-sig', newline='') as stream:
        writer = csv.DictWriter(stream, fieldnames=keys)
        writer.writeheader()
        writer.writerows({k: json.dumps(v, ensure_ascii=False) if isinstance(v, (list, dict)) else v for k, v in r.items()} for r in rows)


def prepare(root):
    attachment = load(root / '复核输入' / INPUT_NAME)
    assert attachment['metadata']['commit'] == BASELINE
    raw = {r['report_id']: r for r in attachment['reports']}
    assert len(raw) == 360
    checks = {}
    for path in sorted((root / '证据/逐项核对').glob('*.json')):
        for r in load(path):
            assert r['report_id'] not in checks, ('duplicate review', r['report_id'])
            checks[r['report_id']] = r
    assert checks.keys() == raw.keys(), ('missing review IDs', sorted(raw.keys() - checks.keys()))
    for rid, r in raw.items():
        assert checks[rid]['review_status'] in ('verified', 'partial', 'disagree')
        assert checks[rid]['checked_pages'], ('no checked original pages', rid)
        assert sha(root / r['source']['pdf_repository_path']) == r['source']['pdf_sha256'], rid
    archive_baseline(root)
    data = root / '数据'
    reports = [build_report(raw[rid], checks[rid]) for rid in sorted(raw, key=int)]
    candidates = [v for r in reports for v in r['candidates']]
    assert len({v['candidate_id'] for v in candidates}) == len(candidates)
    summary = {
        'reports_checked': len(reports), 'baseline_commit': BASELINE,
        'reports_with_direct_parent_sources': sum(any(v['kind'] == 'direct_parent' for v in r['candidates']) for r in reports),
        'reports_with_strict_comparable_values': sum(any(v['strict_comparable'] for v in r['candidates']) for r in reports),
        'reports_with_source_conflicts': sum(bool(r['conflict_years']) for r in reports),
        'reports_with_currency_conflicts': sum(bool(r['currency_conflict_years']) for r in reports),
        'conflict_report_years': sum(len(r['conflict_years']) for r in reports),
        'candidate_rows': len(candidates),
        'candidate_types': dict(Counter(v['kind'] for v in candidates)),
        'review_status': dict(Counter(r['review_status'] for r in reports)),
        'wrong_old_values_corrected': sum(len(r.get('money_changes', [])) for r in raw.values()),
        'wrong_old_value_reports': sum(bool(r.get('money_changes')) for r in raw.values()),
        'old_unit_conflict_values_blocked': 3,
        'input_review_overrides': [{'report_id': r['report_id'], 'changes': r['attachment_differences']} for r in reports if r['attachment_differences']],
        'original_owner_decisions': dict(Counter(r['input_review_decision'] for r in reports if r['baseline_category'] == '归母未定')),
        'scope_note': '本批360份，非重新完成全库18,010份核验；类别维度可重叠。',
    }
    dump(data / '逐篇复核结果.json', {'metadata': summary, 'reports': reports})
    save_csv(data / '年度候选与使用限制.csv.gz', candidates)
    widths = {'本次结论': 330, '核对依据': 620, '尚存限制': 400, '原值与原单位': 360, '本次核定值': 360, '更正说明': 600, '原件入口': 300, '各来源候选': 500, '原文明示归母金额': 420, '计算式或核对方法': 600, '代码映射及有效期': 460}
    main_rows, change_rows, direct_rows, reference_rows, conflict_rows, appendix_rows = [], [], [], [], [], []
    for r in reports:
        source = r['source']['pdf_repository_path']
        display_values = '\n'.join(f"{v['fiscal_year']}：{v['amount']}{v['unit']}" for v in r['candidates'] if v['kind'] == 'direct_parent')
        selected_view = [v for v in r['candidates'] if v['kind'] == 'direct_parent'] or r['candidates']
        limits = list(dict.fromkeys([x for v in selected_view for x in v['limitations']] + r['restrictions']))
        main_rows.append([r['report_id'], r['company'], r['broker'], r['report_date_recorded'], r['baseline_category'], r['result'], display_values or '见计算参考或具体缺口', '、'.join(r['conflict_years']), '；'.join(limits), r['conclusion'], '、'.join(map(str, r['checked_pages'])), source])
        before = {year(v['fiscal_year']): v for v in r['superseded_or_prior_values']}
        for v in r['candidates']:
            method = v['method']
            detail = v['verified_value_details']
            if v['kind'] == 'calculated':
                method = f"{detail.get('formula', method)}；输入{detail.get('calculation_inputs', [])} → {v['amount']}；原印参考{detail.get('printed_reference_amount', '未给')}；原印减算术值{detail.get('rounding_difference', '未给')}"
            row = [v['report_id'], v['company'], v['broker'], v['fiscal_year'], KIND_NAMES[v['kind']], v['amount'], v['unit'], v['currency_fact'] or '未明示', v['normalized_base_amount'] if v['kind'] == 'direct_parent' else method, v['original_label'], '、'.join(map(str, v['physical_pages'])), '可用' if v['strict_comparable'] else '有条件，见限制', '；'.join(v['limitations']), source]
            (direct_rows if v['kind'] == 'direct_parent' else reference_rows).append(row)
            if v['kind'] == 'direct_parent':
                old = before.get(v['fiscal_year'])
                old_norm = number(raw_value(old)) * scale(old['unit']) if old else None
                evidence_fix = r['input_review_decision'] in ('unit_explicit', 'false_conflict')
                currency_fix = old and (old.get('currency') or None) != v['currency_fact']
                if not old or old_norm != Decimal(v['normalized_base_amount']) or old['unit'] != v['unit'] or pages(old) != v['physical_pages'] or evidence_fix or currency_fix:
                    known_error_years = {str(c['year']) for c in r['original_provided_review'].get('money_changes', [])}
                    change = '补直接来源或更正证据'
                    if v['fiscal_year'] in known_error_years:
                        change = '纠正旧值：金额、年度或单位'
                    elif r['report_id'] == '1194':
                        change = '阻断旧量级；正文来源仍留差异'
                    elif v['source_conflict']:
                        change = '登记来源冲突；未确定唯一值'
                    elif old and old_norm != Decimal(v['normalized_base_amount']):
                        change = '切换来源；保留该来源印数精度'
                    elif currency_fix:
                        change = '补入原文明示币种'
                    elif r['input_review_decision'] == 'unit_explicit':
                        change = '单位原文明示；撤销推定'
                    elif r['input_review_decision'] == 'false_conflict':
                        change = '纠正候选单位；撤销伪冲突'
                    change_rows.append([r['report_id'], r['company'], v['fiscal_year'], describe(old) if old else '原未采用', f"{v['amount']}{v['unit']}（p{','.join(map(str, v['physical_pages']))}）", change, r['conclusion'], '；'.join(v['limitations']), source])
        alternatives = '\n'.join(describe(v) + ' ' + label(v) for v in r['verified_alternatives'])
        if r['conflict_years'] or not r['candidates'] or limits:
            conflict_rows.append([r['report_id'], r['company'], r['result'], '、'.join(r['conflict_years']), alternatives, r['conclusion'], '；'.join(limits), '、'.join(map(str, r['checked_pages'])), source])
        if r['baseline_category'] in ('币种受限', '证券映射'):
            mapping = r.get('security_mapping') or {}
            code_text = ''
            if mapping:
                code_text = f"{mapping['original_security']} → {mapping['canonical_security']}；临时交易有效期{mapping['temporary_trading_from']}至{mapping['temporary_trading_through']}"
            appendix_rows.append([r['report_id'], r['company'], r['baseline_category'], '、'.join(sorted({v['currency_fact'] or '未明示' for v in r['candidates']})), code_text, r['conclusion'], '；'.join(limits), source])
        notes = [f"# {r['company']}｜{r['broker']}｜报告{r['report_id']}", r['result'], r['conclusion'], '[完整原件](../' + source + ')；物理页：' + '、'.join(map(str, r['checked_pages'])) + '。']
        if r['candidates']:
            notes.append('| 财年 | 类型 | 金额与读取单位 | 币种 | 原标签 | 物理页 | 使用限制 |\n|---|---|---|---|---|---|---|')
            for v in r['candidates']:
                cells = [v['fiscal_year'], KIND_NAMES[v['kind']], v['amount'] + v['unit'], v['currency_fact'] or '未明示', v['original_label'], '、'.join(map(str, v['physical_pages'])), '；'.join(v['limitations']) or '本条可用于同币种、同口径比较']
                notes[-1] += '\n|' + '|'.join(str(c).replace('|', '／').replace('\n', ' ') for c in cells) + '|'
        if alternatives:
            notes.append('各处原数：\n\n' + alternatives)
        calculations = r['independent_PDF_review'].get('independent_calculations', []) + r['independent_PDF_review'].get('verified_calculated_candidates', [])
        if calculations:
            notes.append('计算核对（原印数与算术结果分别保留）：\n\n' + '\n\n'.join(json.dumps(c, ensure_ascii=False) for c in calculations))
        if r['attachment_differences']:
            notes.append('对本次复核输入的修正：' + json.dumps(r['attachment_differences'], ensure_ascii=False))
        if r.get('security_mapping'):
            mapping = r['security_mapping']
            notes.append(f"报告原码{mapping['original_security']}，长期代码{mapping['canonical_security']}；临时交易有效期{mapping['temporary_trading_from']}至{mapping['temporary_trading_through']}。\n\n[港交所原公告]({mapping['source_url']})。仅映射发行人，绝对利润不乘拆股倍数。")
        (root / '逐篇说明' / (r['report_id'] + '.md')).write_text('\n\n'.join(notes) + '\n', encoding='utf-8')
    headers = ['报告ID', '公司', '券商', '财年', '类型', '原印数', '原印单位', '明确币种', '单位换算后原币金额', '原标签', '物理页', '严格同口径比较', '尚存限制', '原件入口']
    reference_headers = ['参考值' if h == '原印数' else '读取单位' if h == '原印单位' else '计算式或核对方法' if h == '单位换算后原币金额' else h for h in headers]
    specs = [
        ('总表360', ['报告ID', '公司', '券商', '原库报告日期', '原分类', '本次结论', '原文明示归母金额', '冲突财年', '尚存限制', '核对依据', '核对物理页', '原件入口'], main_rows),
        ('更正与补入', ['报告ID', '公司', '财年', '原值与原单位', '本次核定值', '变动', '更正说明', '尚存限制', '原件入口'], change_rows),
        ('原文明示归母', headers, direct_rows),
        ('计算与推定参考', reference_headers, reference_rows),
        ('冲突与具体缺口', ['报告ID', '公司', '本次结论', '冲突财年', '各来源候选', '核对依据', '尚存限制', '核对物理页', '原件入口'], conflict_rows),
        ('币种与代码39', ['报告ID', '公司', '原分类', '明确币种', '代码映射及有效期', '核对依据', '尚存限制', '原件入口'], appendix_rows),
    ]
    dump(data / '表格输入.json', [{'name': name, 'headers': head, 'rows': rows, 'columnWidths': widths} for name, head, rows in specs])
    dump(data / '本次修订汇总.json', summary)
    print(json.dumps({k: v for k, v in summary.items() if k != 'input_review_overrides'}, ensure_ascii=False), flush=True)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--root', type=Path, default=Path(__file__).resolve().parents[1])
    args = parser.parse_args()
    prepare(args.root.resolve())
