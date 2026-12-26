# -*- coding: utf-8 -*-
"""Verify the exported Excel values, not just the presence of report sheets."""
import json
import os
import unittest
import zipfile

from support import REPORT, Workspace, run_ps, sheet_rows, write_csv, xlsx_text

HEADER = ['timeStamp', 'elapsed', 'label', 'responseCode', 'responseMessage', 'success']
TX = 'Number of samples in transaction : 1, number of failing samples : '
START = 1700000000000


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
        self.assertIn('100 ms 以内に成功したのは 1 件（25.00%）です', out)
        self.assertIn('照合', out)

    def test_interrupted_screen_operation_with_failed_request_is_an_error(self):
        """JMeter writes success=true when the last request succeeded, even if an earlier one failed."""
        message = 'Number of samples in transaction : 2, number of failing samples : '
        rows = [[START + i, 10, 'S02_ログイン', '200' if n == '0' else '', message + n, 'true'] for i, n in enumerate(['0', '1', '10', '0'])]
        requests = [[START, 5, 'S02-1_認証', 200, 'OK', 'true'], [START, 5, 'S02-1_認証', 200, 'OK', 'false']]
        tags = ''.join('<sample t="%d" ts="%d" lb="%s" rc="%s" rm="%s" s="%s"/>' % (r[1], r[0], r[2], r[3], r[4], r[5])
                       for r in rows + requests)
        jtl = self.result / 'result.jtl'
        log = self.result / 'scrn_result.log'
        for kind in ('csv', 'xml', 'log'):
            with self.subTest(kind=kind):
                if kind == 'csv':
                    write_csv(jtl, [HEADER] + rows + requests)
                elif kind == 'xml':
                    jtl.write_text('<testResults version="1.2">' + tags + '</testResults>', encoding='utf-8')
                else:
                    jtl.unlink()
                    log.write_text(''.join('2026-01-01 12:00:00.00%d\t画面操作\tOK\t200\t10\t0\tS02_ログイン\t\tT 1-1\t%s\n' % (i, r[4])
                                           for i, r in enumerate(rows)), encoding='utf-8')
                # run_info.txt of an older JMX counted only success=false
                (self.result / 'run_info.txt').write_text('tx_total=4\ntx_ng=0\n', encoding='utf-8')
                out = self.report()
                self.assertIn('画面操作 4 件 / エラー率 50.00%', out)
                self.assertIn('総合判定: 不合格', out)
                if kind != 'log':
                    self.assertIn(['4 / 2', '4 / 2', '一致'], [r[1:4] for r in sheet_rows(self.book, '試験情報')])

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
        self.assertIn('満足 1,000 ms 以下・許容 3,000 ms 以下', str(sheet_rows(self.book, '試験情報')))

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
        self.assertIn('満足 500 ms 以下・許容 1,500 ms 以下', str(sheet_rows(self.book, '試験情報')))
        (self.result / 'jmeter.log').write_text(
            '2026-01-01 12:00:00,000 INFO o.a.j.JMeter: Setting JMeter property: '
            'jmeter.reportgenerator.apdex_satisfied_threshold=1600\n', encoding='utf-8')
        self.report()
        self.assertIn('満足 1,600 ms 以下・許容 4,800 ms 以下', str(sheet_rows(self.book, '試験情報')))
        write_csv(path, rows + [[START, 800, 'S01_検索', 200, TX + '0', 'true']])
        self.report('-ResponseTimeLimit', 2401)
        self.assertIn('満足 800 ms 以下・許容 2,401 ms 以下', str(sheet_rows(self.book, '試験情報')))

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
        self.assertTrue(any(15 in r and 240 in r and 2 in r for r in series), series[:12])
        self.assertTrue(any(35 in r and 240 in r and 2 in r for r in series), series[:12])

    def test_many_failing_labels_are_limited_and_worst_is_named(self):
        rows = [HEADER]
        for n in range(1, 21):
            for i in range(20):
                ok = i >= n
                rows.append([START + i * 100 + n, 10, 'S%02d_画面' % n, 200 if ok else 500,
                             TX + ('0' if ok else '1'), str(ok).lower()])
        write_csv(self.result / 'result.jtl', rows)
        self.report()
        summary = sheet_rows(self.book, 'サマリー')
        self.assertIn('最も高いのは「S20_画面」の 100.00%', str(summary))
        critical = [r for r in summary if r[0] == '重大']
        self.assertEqual([r[2] for r in critical if str(r[2]).startswith('S')], ['S%02d_画面' % n for n in range(6, 21)])
        self.assertIn('ほか 5 種類', [r[2] for r in critical])

    def test_resource_type_ignores_session_id_and_query(self):
        head = HEADER + ['URL']
        rows = [head, [START, 9, 'S01-1_表示', 200, 'OK', 'true', 'http://h/a.do'],
                [START, 9, 'S01_表示', 200, TX + '0', 'true', 'null']]
        for i, name in enumerate(['a.css;jsessionid=1.png', 'b.js?v=1.css', 'c.png#x.js']):
            rows.append([START, 1, 'S01-1_表示-%d' % i, 200, 'OK', 'true', 'http://h/' + name])
        write_csv(self.result / 'result.jtl', rows)
        self.report()
        kinds = {r[0]: r[1] for r in sheet_rows(self.book, '埋め込みリソース') if len(r) > 1}
        for kind in ('CSS', 'JavaScript', '画像'):
            self.assertEqual(kinds.get(kind), 1, kinds)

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

    def test_csv_resource_first_known_url_and_missing_bytes(self):
        url = 'https://example.test/app.css?v=1'
        rows = [HEADER + ['URL'], [START, 1, '検索', 200, 'OK', 'true', '/search']]
        for value in ['', 'null', url, '/other.js']:
            rows.append([START, 4, '検索-0', 200, 'OK', 'true', value])
        write_csv(self.result / 'result.jtl', rows)
        self.report()
        resources = sheet_rows(self.book, '埋め込みリソース')
        self.assertIn(['CSS', 4, 0, 0, 4, 4, '-'], resources)
        detail = next(r for r in resources if url in r)
        self.assertEqual(detail[3:5], ['CSS', 4])
        self.assertEqual(detail[-2], '-')

    def test_zero_duration_is_not_zero_throughput(self):
        write_csv(self.result / 'result.jtl', [HEADER, [START, 0, 'S01_検索', 200, TX + '0', 'true']])
        out = self.report()
        for text in (out, str(sheet_rows(self.book, 'サマリー'))):
            self.assertIn('算出不可', text)
            self.assertNotIn('0.0 件/分', text)
        self.assertNotIn('エラー率 -', out)

    def test_truncated_repeated_xml_sample_is_not_counted(self):
        sample = self.xml_sample('検索', 'https://example.test/search')
        (self.result / 'result.jtl').write_text(
            '<testResults>' + sample + sample.split('body')[0], encoding='utf-8')
        self.assertIn('総合判定: 要確認', self.report())
        self.assertIn(['全体', 1, 1, 0, 0, 1], sheet_rows(self.book, '応答時間分布'))

    def test_incomplete_secondary_files_warn_even_if_counts_match(self):
        write_csv(self.result / 'result.jtl', [HEADER, [START, 10, '検索', 200, 'OK', 'true']])
        (self.result / 'scrn_result.log').write_text(
            '日時\t種別\t結果\tステータス\t応答時間ms\t受信バイト\tラベル\tリクエスト\tスレッド\tメッセージ\n'
            '2026-01-01 12:00:00.000\tリクエスト\tOK\t200\t10\t120\t検索\tGET /\tT 1-1\tOK\n'
            '2026-01-01 12:00:00.100\tリクエスト\tNG\n', encoding='utf-8')
        (self.result / 'error_detail.xml').write_text('<testResults><httpSample', encoding='utf-8')
        out = self.report()
        self.assertIn('総合判定: 要確認', out)
        summary = str(sheet_rows(self.book, 'サマリー'))
        for filename in ('scrn_result.log', 'error_detail.xml'):
            self.assertIn(filename, summary)
        self.assertIn(['1 / 0', '1 / 0', '一致'], [r[1:4] for r in sheet_rows(self.book, '試験情報')])

    def test_headerless_multiline_first_record_and_numeric_validation(self):
        rows = [[START, 7, '検索', 200, '行1,\n行2', 'T 1-1', 'text', 'true', '', 12, 1, 1, 1, 2, 0, 1],
                [START + 1, 9, '検索', 500, 'NG', 'T 1-1', 'text', 'false', '失敗', 12, 1, 1, 1, 2, 0, 1]]
        for bad in ['-1', '', '1.2', '9223372036854775808']:
            rows.append(rows[0][:9] + [bad] + rows[0][10:])
        write_csv(self.result / 'result.jtl', rows)
        out = self.report()
        self.assertIn('読み込めない行が 4 行', out)
        self.assertIn(['全体', 2, 1, 0, 1, 0.5], sheet_rows(self.book, '応答時間分布'))

    def test_decimal_limit_and_summary_warning(self):
        # The two central values give a median of 100.5 ms, above the limit by 0.5 ms.
        rows = [HEADER] + [[START + i, 100 + i % 2, '検索', 200, 'OK', 'true'] for i in range(10)]
        rows[-1][-1] = 'false'
        write_csv(self.result / 'result.jtl', rows)
        out = self.report('-Percentile', 50, '-ResponseTimeLimit', 100, '-ErrorRateLimit', 10)
        self.assertIn('総合判定: 不合格', out)
        summary = sheet_rows(self.book, 'サマリー')
        self.assertIn('警告', next(r for r in summary if r[0] == 'エラー率（全体）'))
        self.assertTrue(any('100.5 ms' in r and 'NG' in r for r in summary))

    def test_batch_boundaries_reordered_fields_and_case_sensitive_labels(self):
        path = self.result / 'result.jtl'
        with path.open('w', encoding='utf-8', newline='') as f:
            f.write('label;success;elapsed;timeStamp;responseCode;threadName;bytes;grpThreads;allThreads\n')
            for i in range(25002):
                status = 'false' if i in (24999, 25000) else 'true'
                label = 'Search' if i % 2 else 'search'
                f.write(f'{label};{status};{i % 2 + 1};{START + i};200;Group 1-{i % 2 + 1};23;2;2\n')
        self.report()
        dist = sheet_rows(self.book, '応答時間分布')
        for label in ['Search', 'search']:
            self.assertTrue(any(r[:5] == [label, 12501, 12500, 0, 1] for r in dist))
        self.assertTrue(any(r[:5] == ['全体', 25002, 25000, 0, 2] for r in dist))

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

    def test_labels_are_listed_in_screen_order(self):
        rows = [HEADER]
        for i, n in enumerate((10, 2, 1, 11, 9)):
            rows += [[START + i, 100, f'S01-{n}_部品', '200', 'OK', 'true'],
                     [START + i, 100, f'S{n:02d}_画面', '200', TX + '0', 'true']]
        write_csv(self.result / 'result.jtl', rows)
        self.report()
        labels = [r[1] for r in sheet_rows(self.book, 'リクエスト別統計') if str(r[1:2]).startswith("['S01-")]
        self.assertEqual(labels[:5], [f'S01-{n}_部品' for n in (1, 2, 9, 10, 11)])
        labels = [r[1] for r in sheet_rows(self.book, '画面別統計') if str(r[1:2]).endswith("_画面']")]
        self.assertEqual(labels[:5], [f'S{n:02d}_画面' for n in (1, 2, 9, 10, 11)])

    def test_error_kinds_over_limit_are_noted(self):
        rows = [HEADER] + [[START + i, 100, 'S01-1_検索', '500', 'E' + ''.join(chr(97 + int(c)) for c in f'{i:03d}'), 'false']
                           for i in range(105)]
        write_csv(self.result / 'result.jtl', rows)
        self.report()
        text = str(sheet_rows(self.book, 'エラー分析'))
        self.assertIn('105 種類', text)
        self.assertIn('上位 100 種類', text)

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

    def test_result_log_only_keeps_first_error_and_separates_body_from_url(self):
        (self.result / 'scrn_result.log').write_text(
            '2026-01-01 12:00:00.000\tリクエスト\tNG\t200\t5\t120\t検索\tPOST /find\tT 1-1\tOK / 画面検証: 結果なし\n'
            '    >> リクエスト: 選択した項目\n'
            '    << レスポンス: 検索結果なし\n', encoding='utf-8')
        self.assertIn('総合判定: 不合格', self.report())
        rows = sheet_rows(self.book, 'エラー分析')
        self.assertIn(['POST /find', '選択した項目', '検索結果なし', '画面検証: 結果なし'],
                      [r[-4:] for r in rows])
        self.assertIn('エラーの例（結果ログ', str(rows))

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

    def test_ramp_up_ordering_and_oom_console_output(self):
        write_csv(self.result / 'result.jtl', [
            HEADER + ['threadName'],
            [START, 50, 'S01-1_検索', 200, 'OK', 'true', '画面テスト 1-1'],
        ])
        (self.result / 'jmeter.log').write_text(
            '2026-01-01 12:00:00,000 INFO o.a.j.t.ThreadGroup: Starting thread group... number=1 threads=10 ramp-up=30 delayedStart=false\n'
            '2026-01-01 12:00:00,005 INFO o.a.j.t.ThreadGroup: Starting 10 threads for group 画面テスト.\n'
            '2026-01-01 12:00:01,000 ERROR o.a.j.JMeter: java.lang.OutOfMemoryError: Java heap space\n',
            encoding='utf-8')
        out = self.report()
        self.assertIn('OutOfMemoryError', out)
        self.assertIn('総合判定: 不合格', out)
        req_rows = sheet_rows(self.book, 'リクエスト別統計')
        tg_row = next(r for r in req_rows if r and r[0] == '画面テスト')
        self.assertIn(30.0, tg_row)

    def test_xml_non_http_sample_preserves_connect_and_sent(self):
        (self.result / 'result.jtl').write_text(
            '<?xml version="1.0" encoding="UTF-8"?>\n<testResults version="1.2">\n'
            f'<httpSample t="120" lt="80" ct="25" ts="{START}" s="true" lb="S01-1_検索" rc="200" rm="OK" tn="T 1-1" by="500" sby="180" ng="1" na="1"><java.net.URL>http://h/search</java.net.URL></httpSample>\n'
            f'<sample t="1" ts="{START + 200}" s="true" lb="[任意] 変数確認 (Debug Sampler)" rc="200" rm="OK" tn="T 1-1" by="200"/>\n'
            '</testResults>\n', encoding='utf-8')
        self.report()
        req_rows = sheet_rows(self.book, 'リクエスト別統計')
        search_row = next(r for r in req_rows if len(r) > 1 and r[1] == 'S01-1_検索')
        self.assertIn(25.0, search_row)
        self.assertNotIn('計測不可', str(sheet_rows(self.book, 'サマリー')))

    def test_screen_only_error_analysis_and_missing_ts_in_error_xml(self):
        write_csv(self.result / 'result.jtl', [
            HEADER,
            [START, 100, 'S01_検索', '500', TX + '1', 'false'],
        ])
        (self.result / 'error_detail.xml').write_text(
            '<?xml version="1.0" encoding="UTF-8"?>\n<testResults version="1.2">\n'
            '<httpSample t="90" s="false" lb="S01-1_検索" rc="500" rm="Server Error" tn="T 1-1"/>\n'
            '</testResults>\n', encoding='utf-8')
        self.report()
        err_text = str(sheet_rows(self.book, 'エラー分析'))
        self.assertIn('S01_検索', err_text)
        self.assertNotIn('1970/', err_text)

    def test_bar_chart_orientation_merged_session_warning_and_guide_wording(self):
        rows = [
            HEADER + ['failureMessage'],
            [START, 100, 'S01-1_検索', '200', 'OK', 'false', 'セッション切れ（ログイン画面にリダイレクト）'],
            [START, 100, 'S01_検索', '200', TX + '1', 'false', ''],
            [START + 1000, 100, 'S02-1_詳細', '200', 'OK', 'true', ''],
            [START + 1000, 100, 'S02_詳細', '200', TX + '0', 'true', ''],
        ]
        write_csv(self.result / 'result.jtl', rows)
        (self.result / 'run_info.txt').write_text('tx_total=2\ntx_ng=1\nreq_total=2\nreq_ng=1\nsession_expired=1\n', encoding='utf-8')
        self.report()
        # Merged session expiry warning appears only once in サマリー findings (combining JTL ESES + run_info.txt)
        sum_rows = sheet_rows(self.book, 'サマリー')
        sess_warns = [r for r in sum_rows if r and r[0] == '警告' and any('セッション切れ' in str(c) for c in r)]
        self.assertEqual(len(sess_warns), 1, str(sess_warns))
        self.assertIn('run_info.txt のセッション切れ検出: 1 回', str(sess_warns[0]))
        # Bar chart has maxMin orientation and crosses=max so rank #1 is at top
        with zipfile.ZipFile(self.book) as z:
            bar_charts = [z.read(n).decode('utf-8') for n in z.namelist()
                          if n.startswith('xl/charts/chart') and '<c:barDir val="bar"/>' in z.read(n).decode('utf-8')]
        self.assertTrue(bar_charts)
        for xml in bar_charts:
            self.assertIn('<c:orientation val="maxMin"/>', xml)
            self.assertIn('<c:crosses val="max"/>', xml)
        # -Guide wording fixes
        guide_xlsx = self.ws.path('guide.xlsx')
        code, out = run_ps(REPORT, '-Guide', '-OutFile', guide_xlsx, sta=True)
        self.assertEqual(code, 0, out)
        gtext = xlsx_text(guide_xlsx)
        for good in ['スティッキーセッションの無効', 'CookieManager の警告について、', '最大 5 種類', 'GC による一時停止（STW）']:
            self.assertIn(good, gtext)
        for bad in ['スティッキーセッションのの無効', 'CookieManager の警告、']:
            self.assertNotIn(bad, gtext)
