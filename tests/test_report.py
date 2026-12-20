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
        self.assertIn('基準以内の割合（失敗を含む）', next(r for r in dist if '99.9%tile(ms)' in r))
        self.assertEqual(next(r for r in dist if 'S01_検索' in r and len(r) == 13)[-1], 0.5)
        self.assertIn('基準以内の割合（失敗を含む）', xlsx_text(self.ws.path('report_Items.xlsx')))
        self.assertIn(['S01_検索', 4, 1, 1, 2, 0.25], dist)
        self.assertIn(['全体', 4, 1, 1, 2, 0.25], dist)
        self.assertIn('基準内で成功', out)
        self.assertIn('照合', out)

    def test_screen_throughput_and_apdex(self):
        rows = [HEADER] + [[START + 1000 * i, 800, 'S01_検索', 200, TX + '0', 'true'] for i in range(4)]
        write_csv(self.result / 'result.jtl', rows)
        self.assertIn('総合判定: 合格', self.report('-ResponseTimeLimit', '3000'))
        summary = sheet_rows(self.book, 'サマリー')
        self.assertIn('件/分', next(r for r in summary if '画面操作（ラベル）' in r))
        detail = next(r for r in summary if r[0] == 'S01_検索')
        self.assertAlmostEqual(detail[6], 4 * 60 / 3.8)
        self.assertEqual(detail[7], 1)
        tile = next(i for i, r in enumerate(summary) if 'スループット（平均）' in r)
        self.assertEqual(summary[tile + 1][2], detail[6])
        self.assertIn('画面操作の基準', summary[tile + 2][-1])
        total = next(r for r in sheet_rows(self.book, '画面別統計') if r[0] == '全体（合計）')
        self.assertEqual(detail[6], total[-2])
        self.assertIn('満足 1000 ms 以下・許容 3000 ms 以下', str(sheet_rows(self.book, '試験情報')))

        self.assertIn('総合判定: 要確認', self.report('-ApdexSatisfied', 500, '-ApdexTolerated', 1500))
        summary = sheet_rows(self.book, 'サマリー')
        self.assertEqual(next(r for r in summary if r[0] == 'S01_検索')[7], 0.5)
        self.assertIn('警告', next(r for r in summary if str(r[0]).startswith('Apdex（T=')))
        self.assertIn('パラメータ', str(sheet_rows(self.book, '試験情報')))

    def test_apdex_by_unit_and_source(self):
        path = self.result / 'result.jtl'
        rows = [HEADER] + [[START + i, elapsed, 'S01-1_検索', 200, 'OK', 'true']
                           for i, elapsed in enumerate([500, 1500])]
        write_csv(path, rows)
        self.assertIn('総合判定: 合格', self.report())
        summary = sheet_rows(self.book, 'サマリー')
        self.assertIn('件/秒', next(r for r in summary if 'リクエスト（ラベル）' in r))
        request = next(r for r in summary if r[0] == 'S01-1_検索')
        self.assertAlmostEqual(request[6], 2 / 1.501)
        self.assertEqual(request[7], 0.75)
        self.assertIn('注意', next(r for r in summary if str(r[0]).startswith('Apdex（T=')))
        self.assertIn('満足 500 ms 以下・許容 1500 ms 以下', str(sheet_rows(self.book, '試験情報')))
        (self.result / 'jmeter.log').write_text(
            '2026-01-01 12:00:00,000 INFO o.a.j.JMeter: Setting JMeter property: '
            'jmeter.reportgenerator.apdex_satisfied_threshold=1600\n', encoding='utf-8')
        self.report()
        self.assertIn('満足 1600 ms 以下・許容 4800 ms 以下', str(sheet_rows(self.book, '試験情報')))
        write_csv(path, rows + [[START, 800, 'S01_検索', 200, TX + '0', 'true']])
        self.report('-ResponseTimeLimit', 2401)
        self.assertIn('満足 800 ms 以下・許容 2401 ms 以下', str(sheet_rows(self.book, '試験情報')))

    def test_cookie_warnings_are_counted_by_severity(self):
        write_csv(self.result / 'result.jtl', [HEADER, [START, 10, '検索', 200, 'OK', 'true']])
        log = self.result / 'jmeter.log'
        prefix = '2026-01-01 12:00:00,000 WARN o.a.j.p.h.s.HTTPSamplerBase: Existing CookieManager '
        lines = (prefix + 'manager1 superseded by manager1\n') * 2
        log.write_text(lines, encoding='utf-8')
        out = self.report()
        self.assertIn('総合判定: 合格', out)
        self.assertIn('セッションには影響しません', out)
        self.assertIn('HTTPSamplerBase.setCookieManager', str(sheet_rows(self.book, 'ログ分析')))
        # Different names can normalize to the same message when digits are removed.
        log.write_text(lines + prefix + 'manager1 superseded by manager2\n', encoding='utf-8')
        out = self.report()
        self.assertIn('総合判定: 合格', out)
        for text in (out, str(sheet_rows(self.book, 'サマリー'))):
            self.assertIn('情報 2 件', text)
            self.assertIn('要確認 1 件', text)

    def test_quoted_jtl_and_time_boundaries(self):
        label = 'S01_検索,"詳細"'
        rows = [HEADER]
        for offset, elapsed in [(500, 10), (999, 20), (1000, 30), (1499, 40)]:
            rows.append([START + offset, elapsed, label, 200, TX + '0\n続き', 'true'])
        write_csv(self.result / 'result.jtl', rows)
        self.report('-Interval', 1)
        summary = next(r for r in sheet_rows(self.book, 'サマリー') if r[0] == label)
        self.assertEqual(summary[1:4], [4, 0, 25])
        total = next(r for r in sheet_rows(self.book, '画面別統計') if r[0] == '全体（合計）')
        self.assertAlmostEqual(total[-3], 125 ** 0.5)
        series = sheet_rows(self.book, '時系列')
        self.assertTrue(any(15 in r and 4 in r and 2 in r for r in series), series[:12])
        self.assertTrue(any(35 in r and 4 in r and 2 in r for r in series), series[:12])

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

    def xml_sample(self, label, url, ok=True, t=4, by=20, inner=''):
        return (f'<httpSample t="{t}" ts="{START}" s="{str(ok).lower()}" lb="{label}" rc="{200 if ok else 500}" rm="OK" by="{by}">'
                f'{inner}<responseData class="java.lang.String">body</responseData><method class="java.lang.String">GET</method>'
                f'<java.net.URL>{url}</java.net.URL></httpSample>')

    def test_xml_success_samples_keep_url(self):
        nested = self.xml_sample('NESTED', 'http://app.example.com/static/nested.js')
        (self.result / 'result.jtl').write_text(
            '<?xml version="1.0" encoding="UTF-8"?>\n<testResults version="1.2">'
            + self.xml_sample('検索', 'http://app.example.com/search')
            + self.xml_sample('検索-0', 'http://app.example.com/static/app.css', inner=nested)
            + '</testResults>', encoding='utf-8')
        out = self.report()
        rows = sheet_rows(self.book, '埋め込みリソース')
        self.assertTrue(any('http://app.example.com/static/app.css' in r and 'CSS' in r for r in rows), rows)
        text = xlsx_text(self.book)
        self.assertNotIn('NESTED', text)
        self.assertNotIn('nested.js', text)
        self.assertIn('サブリクエスト 1', out.replace('件', ''))

    def test_xml_first_success_url_is_not_overwritten(self):
        (self.result / 'result.jtl').write_text(
            '<?xml version="1.0" encoding="UTF-8"?>\n<testResults version="1.2">'
            + self.xml_sample('検索', 'http://app.example.com/search')
            + self.xml_sample('検索-0', 'http://app.example.com/static/app.css')
            + self.xml_sample('検索-0', 'http://app.example.com/static/other.js', ok=False)
            + '</testResults>', encoding='utf-8')
        self.report()
        rows = sheet_rows(self.book, '埋め込みリソース')
        self.assertTrue(any('http://app.example.com/static/app.css' in r for r in rows), rows)
        self.assertFalse(any('http://app.example.com/static/other.js' in r for r in rows), rows)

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
