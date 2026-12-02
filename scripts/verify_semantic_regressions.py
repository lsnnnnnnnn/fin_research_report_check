#!/usr/bin/env python3
"""Check the delivered values against independent, original-PDF expectations."""
from decimal import Decimal
import hashlib
import json
from pathlib import Path
import unittest

ROOT = Path(__file__).resolve().parents[1]
DATA = json.loads((ROOT / '数据/逐篇复核结果.json').read_text())
REPORTS = {r['report_id']: r for r in DATA['reports']}
ORACLE = json.loads((ROOT / '证据/回归验收基准.json').read_text())


class DeliveredSemantics(unittest.TestCase):
    def rows(self, rid, kind=None):
        return [v for v in REPORTS[rid]['candidates'] if kind is None or v['kind'] == kind]

    def assert_source(self, rid, expected, kind='direct_parent'):
        choices = [v for v in self.rows(rid, kind) if v['fiscal_year'] == expected['fiscal_year']]
        self.assertEqual(len(choices), 1, (rid, expected['fiscal_year'], choices))
        actual = choices[0]
        self.assertEqual(actual['amount'], expected['amount'])
        self.assertEqual(actual['unit'], expected['unit'])
        self.assertTrue(set(expected['physical_pages']).issubset(actual['physical_pages']))
        self.assertEqual(actual['currency_fact'], expected.get('source_currency'))
        if 'expected_normalized_base_amount' in expected:
            self.assertEqual(Decimal(actual['normalized_base_amount']), Decimal(expected['expected_normalized_base_amount']))

    def test_all_originals_and_scope(self):
        self.assertEqual(len(REPORTS), 360)
        self.assertEqual(len(list((ROOT / '原件').rglob('*.pdf'))), 360)
        for r in REPORTS.values():
            with self.subTest(report=r['report_id']):
                self.assertEqual(hashlib.sha256((ROOT / r['source']['pdf_repository_path']).read_bytes()).hexdigest(), r['source']['pdf_sha256'])
                self.assertTrue(r['checked_pages'])

    def test_seven_reports_sixteen_wrong_values(self):
        section = ORACLE['safe_source_corrections']
        self.assertEqual(len(section['reports']), 7)
        self.assertEqual(sum(len(r['affected_years']) for r in section['reports']), 16)
        for r in section['reports']:
            for value in r['expected_active_printed_values']:
                with self.subTest(report=r['report_id'], year=value['fiscal_year']):
                    self.assert_source(r['report_id'], value)

    def test_old_forecast_and_precision_are_separate(self):
        rows = self.rows('4594142', 'direct_parent')
        self.assertFalse(any(v['fiscal_year'] == '2026' and v['amount'] == '207' for v in rows))
        self.assertTrue(any(v['fiscal_year'] == '2027' and v['amount'] == allowed['amount'] and v['unit'] == allowed['unit'] and allowed['physical_page'] in v['physical_pages'] for v in rows for allowed in ORACLE['junwei_2027_precision_control']['allowed_printed_sources']))
        changes = [r for r in REPORTS['4594142']['original_provided_review']['money_changes'] if str(r['year']) == '2027']
        self.assertEqual(changes, [])

    def test_guoci_old_scale_stays_blocked(self):
        r = REPORTS['1194']
        self.assertEqual(r['conflict_years'], ['2026', '2027', '2028'])
        for expected in ORACLE['guoci_1194']['expected_active_values']:
            self.assert_source('1194', expected)
        self.assertFalse(any(v['strict_comparable'] for v in r['candidates']))
        self.assertFalse(any(v['amount'] == '933.6' and v['unit'] == '亿元' for v in r['candidates']))

    def test_conflicts_apply_only_to_the_affected_years(self):
        for expected in ORACLE['fourteen_source_numeric_conflicts']['reports']:
            rid = expected['report_id']
            self.assertEqual(REPORTS[rid]['conflict_years'], expected['expected_source_conflict_years'])
            for v in self.rows(rid):
                self.assertEqual(v['source_conflict'], v['fiscal_year'] in expected['expected_source_conflict_years'])
                if v['source_conflict']:
                    self.assertFalse(v['strict_comparable'])
        self.assertEqual(REPORTS['4592733']['conflict_years'], ['2026'])
        for rid in ('780', '1956330', '5515376'):
            self.assertEqual(REPORTS[rid]['conflict_years'], ['2026', '2027', '2028'])

    def test_unit_inference_and_original_precision(self):
        for r in ORACLE['unit_inference_must_remain']:
            for expected in r['expected_values']:
                self.assert_source(r['report_id'], expected, 'unit_inferred')
            self.assertFalse(any(v['strict_comparable'] for v in self.rows(r['report_id'])))
        for r in ORACLE['unit_inference_must_clear']:
            for expected in r['expected_values']:
                self.assert_source(r['report_id'], expected)
            self.assertFalse(self.rows(r['report_id'], 'unit_inferred'))

    def test_currency_conflicts_are_not_exchange_rates(self):
        for r in ORACLE['two_guohai_currency_conflicts']:
            self.assertEqual(REPORTS[r['report_id']]['currency_conflict_years'], r['affected_years'])
            for v in self.rows(r['report_id']):
                self.assertIsNone(v['currency_fact'])
                self.assertTrue(v['currency_conflict'])
                self.assertFalse(v['strict_comparable'])

    def test_strict_comparison_never_promotes_inference_or_unknown_currency(self):
        ids = set()
        for r in REPORTS.values():
            for v in r['candidates']:
                self.assertNotIn(v['candidate_id'], ids)
                ids.add(v['candidate_id'])
                if v['strict_comparable']:
                    self.assertEqual(v['kind'], 'direct_parent')
                    self.assertIsNotNone(v['currency_fact'])
                    self.assertFalse(v['source_conflict'] or v['currency_conflict'])

    def test_new_direct_source_and_provider_ambiguity(self):
        self.assertEqual([v['amount'] for v in self.rows('19923220', 'direct_parent')], ['920', '1153', '1310'])
        self.assertTrue(all(v['physical_pages'] == [1] and v['currency_fact'] is None for v in self.rows('19923220', 'direct_parent')))
        self.assertFalse(self.rows('19918807', 'direct_parent'))
        self.assertEqual(len(self.rows('19918807', 'provider_ambiguous')), 3)

    def test_ordinary_shareholders_remain_a_distinct_scope(self):
        for rid in ('16273182', '201168', '4083831', '1644', '16272731', '13042091'):
            self.assertEqual(len(self.rows(rid, 'ordinary_shareholders')), 3)
            self.assertFalse(any(v['strict_comparable'] for v in self.rows(rid)))
            self.assertIn('原文普通股利润', REPORTS[rid]['result'])
        self.assertEqual(REPORTS['13042091']['broker'], '群益证券（香港）有限公司')

    def test_arithmetic_results_and_printed_numbers_are_distinct(self):
        rows = [v for r in REPORTS.values() for v in r['candidates'] if v['kind'] == 'calculated']
        self.assertEqual(len(rows), 95)
        for v in rows:
            detail = v['verified_value_details']
            self.assertEqual(v['original_label'], '')
            self.assertFalse(v['strict_comparable'])
            if detail.get('printed_reference_amount') is not None:
                self.assertEqual(Decimal(detail['printed_reference_amount']) - Decimal(detail['exact_calculated_amount']), Decimal(detail['rounding_difference']))
        printed = next(v for v in self.rows('4599339', 'allocation_supported') if v['fiscal_year'] == '2026')
        computed = next(v for v in self.rows('4599339', 'calculated') if v['fiscal_year'] == '2026')
        self.assertEqual(printed['amount'], '(613)')
        self.assertEqual(computed['amount'], '-614')

    def test_financial_year_tokens_are_preserved(self):
        for rid in ('2327', '16272797', '16273119'):
            rows = self.rows(rid, 'allocation_supported')
            self.assertEqual([v['fiscal_year'] for v in rows], ['2026', '2027', '2028'])
            self.assertEqual([v['period_printed'] for v in rows], ['FY26F', 'FY27F', 'FY28F'])
        self.assertEqual(REPORTS['16272974']['conflict_years'], ['2028', '2029'])

    def test_currency_scope_and_temporary_security_mapping(self):
        for rid in ('687630', '19922924'):
            self.assertEqual({v['currency_fact'] for v in self.rows(rid)}, {'CNY'})
        mapping = REPORTS['17572626']['security_mapping']
        self.assertEqual((mapping['original_security'], mapping['canonical_security']), ('02947.HK', '02723.HK'))
        self.assertEqual(mapping['temporary_trading_through'], '2026-11-20')
        self.assertEqual([v['amount'] for v in self.rows('17572626')], ['0.2', '0.4', '1.0'])


if __name__ == '__main__':
    unittest.main(verbosity=2)
