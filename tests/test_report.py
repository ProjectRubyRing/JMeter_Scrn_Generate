# -*- coding: utf-8 -*-
"""Verify the exported Excel values, not just the presence of report sheets."""
import json
import os
import unittest
import xml.etree.ElementTree as ET
import zipfile

from support import REPORT, Workspace, run_ps, write_csv, xlsx_sheets, xlsx_text

HEADER = ['timeStamp', 'elapsed', 'label', 'responseCode', 'responseMessage', 'success']
TX = 'Number of samples in transaction : 1, number of failing samples : '
START = 1700000000000


def sheet_rows(path, sheet):
    index = xlsx_sheets(path).index(sheet) + 1
    with zipfile.ZipFile(path) as book:
        strings = [''.join(s.itertext()) for s in ET.fromstring(book.read('xl/sharedStrings.xml'))]
        root = ET.fromstring(book.read(f'xl/worksheets/sheet{index}.xml'))
    rows = []
    for row in root.findall('.//{*}row'):
        values = []
        for cell in row.findall('{*}c'):
            value = cell.findtext('{*}v')
            if value is not None:
                values.append(strings[int(value)] if cell.get('t') == 's' else float(value))
        if values:
            rows.append(values)
    return rows


class ReportTest(unittest.TestCase):
    def setUp(self):
        self.ws = Workspace('report')
        self.addCleanup(self.ws.cleanup)
        self.result = self.ws.path('results')
        self.result.mkdir()
        self.book = self.ws.path('report.xlsx')

    def report(self, *args):
        code, out = run_ps(REPORT, '-i', self.result, '-o', self.book, *args, sta=True)
        self.assertEqual(code, 0, out)
        self.assertNotIn('説明が未登録', out)
        items = xlsx_text(self.ws.path('report_Items.xlsx')).splitlines()
        self.assertFalse(any(v == '（説明が未登録です）' for v in items))
        return out

    def test_screen_counts_and_html_total(self):
        rows = [HEADER]
        for i, (elapsed, ok) in enumerate([(100, True), (101, True), (1, False), (110, False)]):
            status = str(ok).lower()
            code = '200' if ok else '500'
            rows += [[START + i, elapsed, 'S01-1_検索', code, 'HTTP', status],
                     [START + i, elapsed, 'S01_検索', code, TX + str(int(not ok)), status]]
        rows.append([START, 1, 'S01-1_検索-0', '200', 'OK', 'true'])
        write_csv(self.result / 'result.jtl', rows)
        (self.result / 'report').mkdir()
        (self.result / 'report' / 'statistics.json').write_text(
            json.dumps({'Total': {'sampleCount': 5, 'errorCount': 2}}), encoding='utf-8')
        (self.result / 'run_info.txt').write_text(
            'tx_total=4\ntx_ng=1\nreq_total=4\nreq_ng=2\n', encoding='utf-8')
        out = self.report('-ResponseTimeLimit', '100', '-Percentile', '95')
        self.assertIn('総合判定: 不合格', out)
        checks = sheet_rows(self.book, '試験情報')
        html = next(r for r in checks if 'statistics.json' in str(r[0]) and r[3] in ('一致', '差あり'))
        self.assertEqual(html[1:4], ['5 / 2', '5 / 2', '一致'])
        self.assertIn(['4 / 2', '4 / 1', '差あり'], [row[1:4] for row in checks])
        dist = sheet_rows(self.book, '応答時間分布')
        self.assertIn(['S01_検索', 4, 1, 1, 2, 0.25], dist)
        self.assertIn(['全体', 4, 1, 1, 2, 0.25], dist)
        self.assertIn('基準内で成功', out)
        self.assertIn('照合', out)

    def test_latest_run_and_label_failure_below_global_limit(self):
        old = self.result / 'old_20250101_000000'
        new = self.result / 'new_20250102_000000'
        old.mkdir()
        new.mkdir()
        write_csv(old / 'result.jtl', [HEADER, [START, 1, '過去', 200, 'OK', 'true']])
        write_csv(new / 'result.jtl', [HEADER, [START, 1, '登録', 500, 'NG', 'false'],
                                      [START, 0, '検索', 200, 'OK', 'true']])
        os.utime(old, (1800000000, 1800000000))  # an old report was regenerated
        out = self.report('-ErrorRateLimit', '50')
        self.assertIn('総合判定: 不合格', out)
        summary = sheet_rows(self.book, 'サマリー')
        self.assertTrue(any('エラー率（リクエスト別）' in r and 'NG' in r for r in summary))
        self.assertIn(['全体', 2, 1, 0, 1, 0.5], sheet_rows(self.book, '応答時間分布'))

    def test_request_spikes_use_same_samples_as_detail(self):
        rows = [HEADER]
        for second in range(40):
            for i in range(10):
                ts = START + 1000 * second + i
                elapsed = 600 if second in (5, 15, 25) else 5
                rows += [[ts, elapsed, 'S01-1_検索', 200, 'OK', 'true'],
                         [ts, 5, 'S01-2_通知', 200, 'OK', 'true']]
        # Only the completed transactions were recorded in this partial JTL.
        rows.append([START, 10, 'S01_検索', 200, TX + '0', 'true'])
        write_csv(self.result / 'result.jtl', rows)
        self.report('-SlowThreshold', '500')
        for sheet in ('周期・スパイク分析', 'サマリー'):
            self.assertTrue(any('3 回検出' in str(r) for r in sheet_rows(self.book, sheet)), sheet)

    def test_incomplete_xml_does_not_pass(self):
        (self.result / 'result.jtl').write_text(
            f'<testResults><httpSample ts="{START}" t="0" lb="確認" rc="200" s="true"/><httpSample',
            encoding='utf-8')
        out = self.report('-ResponseTimeLimit', '0')
        self.assertIn('総合判定: 要確認', out)
        self.assertIn('XML', out)
        self.assertIn(['全体', 1, 1, 0, 0, 1], sheet_rows(self.book, '応答時間分布'))

    def test_invalid_success_is_excluded_and_missing_success_is_estimated(self):
        path = self.result / 'result.jtl'
        write_csv(path, [HEADER, [START, 1, '検索', 200, 'OK', 'true'],
                         [START, 2, '検索', 200, 'OK', 'unknown']])
        out = self.report()
        self.assertIn('総合判定: 要確認', out)
        self.assertIn('読み込めない行が 1 行', out)
        self.assertIn(['全体', 1, 1, 0, 0, 1], sheet_rows(self.book, '応答時間分布'))

        write_csv(path, [HEADER[:-1], [START, 1, '検索', 302, 'Found']])
        out = self.report()
        self.assertIn('総合判定: 要確認', out)
        self.assertIn('成功と推定', out)
        self.assertIn(['全体', 1, 1, 0, 0, 1], sheet_rows(self.book, '応答時間分布'))

    def test_optional_counts_and_log_warnings(self):
        write_csv(self.result / 'result.jtl', [HEADER, [START, 1, '検索', 200, 'OK', 'true']])
        (self.result / 'run_info.txt').write_text('req_total=1\n', encoding='utf-8')
        (self.result / 'jmeter.log').write_text(
            '2026-01-01 12:00:00,000 WARN example: test warning\n', encoding='utf-8')
        out = self.report()
        self.assertIn('総合判定: 合格', out)
        self.assertIn('WARN が 1 件', out)
        self.assertIn('WARN が 1 件', str(sheet_rows(self.book, 'サマリー')))
        self.assertIn(['1', '1', '一致'], [r[1:4] for r in sheet_rows(self.book, '試験情報')])

        (self.result / 'run_info.txt').write_text('req_total=2\n', encoding='utf-8')
        self.assertIn('総合判定: 要確認', self.report())

    def test_result_log_fallback_and_invalid_row(self):
        (self.result / 'scrn_result.log').write_text(
            '日時\t種別\t結果\tステータス\t応答時間ms\t受信バイト\tラベル\tリクエスト\tスレッド\tメッセージ\n'
            '2026-01-01 12:00:00.000\tリクエスト\tOK\t200\t5\t120\tS01-1_検索\tGET /\tT 1-1\tOK\n'
            '2026-01-01 12:00:00.000\t画面操作\tOK\t200\t5\t120\tS01_検索\t\tT 1-1\t\n'
            '2026-01-01 12:00:00.000\tリクエスト\tOK\n', encoding='utf-8')
        (self.result / 'run_info.txt').write_text(
            'tx_total=1\ntx_ng=0\nreq_total=1\nreq_ng=0\n', encoding='utf-8')
        out = self.report()
        self.assertIn('総合判定: 要確認', out)
        self.assertIn('画面操作 1 件', out)
        self.assertIn('読み込めない行が 1 行', out)
        self.assertIn(['全体', 1, 1, 0, 0, 1], sheet_rows(self.book, '応答時間分布'))
        self.assertNotIn('集計に使った JTL', str(sheet_rows(self.book, 'サマリー')))
