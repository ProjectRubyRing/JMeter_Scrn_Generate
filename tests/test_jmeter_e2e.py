# -*- coding: utf-8 -*-
"""End-to-end: generate -> JMeter 5.6.3 (CLI) against tests/mock_webapp.py -> results folder -> jmeter_report.

The JMX is meant for the JMeter GUI; the tests run the same JMX with "jmeter -n" so that they can run unattended.
Skipped when JMeter 5.6.3 is not found (JMETER_HOME or the usual folders).
"""
import os
import re
import subprocess
import time
import unittest
import xml.etree.ElementTree as ET
from pathlib import Path

from support import (IS_WINDOWS, REPORT, ROOT, MockWebApp, Workspace, add_rows_before, decode_output,
                     edit_xlsx_cells, find_jmeter, free_port, newest_result_dir, read_csv, read_run_info, run_jmeter,
                     run_ps, set_elements, set_settings, sheet_rows, update_rows, write_controllers, write_csv,
                     xlsx_sheets, xlsx_text)

JMETER = find_jmeter()
FAST = ['THINK_TIME_RATE=0', 'RAMP_UP=1']


@unittest.skipIf(JMETER is None, 'JMeter 5.6.3 not found (set JMETER_HOME)')
class JMeterE2ETest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.ws = Workspace('e2e')
        code, out = cls.ws.tool('init')
        assert code == 0, out
        add_rows_before(cls.ws.path('input', 'scrn_definition.csv'), '/logout', [
            {'No': '7a', '画面ID': 'SC05', '画面名': 'アップロード', '操作': '初期表示', 'リクエスト名': 'アップロード画面',
             'メソッド': 'GET', 'URL': '/upload', '期待ステータス': '200', '画面検証文字列': '<title>アップロード</title>'},
            {'No': '7b', '画面ID': 'SC05', '画面名': 'アップロード', '操作': '送信ボタン押下', 'リクエスト名': 'アップロード送信',
             'メソッド': 'POST', 'URL': '/upload', '送信形式': 'multipart', '送信データ': 'comment=テスト\nupfile=@data/sample.txt',
             '期待ステータス': '200', '画面検証文字列': 'アップロード完了\nupfile=sample.txt(', '思考時間(ms)': '0'}])
        cls.mock = MockWebApp()
        cls.mock.__enter__()
        settings = cls.ws.path('input', 'scrn_definition_settings.csv')
        set_settings(settings, {'base_url': cls.mock.url()})
        code, out = cls.ws.tool('generate', '-i', 'input/scrn_definition.csv', '-o', 'output')
        assert code == 0, out
        once = cls.ws.path('input', 'once_settings.csv')
        once.write_bytes(settings.read_bytes())
        set_settings(once, {'login_mode': 'once'})
        code, out = cls.ws.tool('generate', '-i', 'input/scrn_definition.csv', '-s', 'input/once_settings.csv', '-o', 'output',
                                '-n', 'scrn_once.jmx')
        assert code == 0, out
        cls.ws.path('output', 'data', 'sample.txt').write_text('hello upload\r\n', encoding='utf-8')
        cls.out = cls.ws.path('output')
        cls.jmx = cls.out / 'scrn_test.jmx'
        cls.once_jmx = cls.out / 'scrn_once.jmx'

    @classmethod
    def tearDownClass(cls):
        cls.mock.__exit__(None, None, None)
        cls.ws.cleanup()

    def run_test(self, jmx, *props):
        time.sleep(1.1)  # RUN_ID has a resolution of 1 second
        code, out = run_jmeter(JMETER, jmx, *props)
        self.assertEqual(code, 0, out[-2000:])
        prefix = Path(jmx).stem + '_'
        d = newest_result_dir(self.out, prefix)
        self.assertIsNotNone(d, out[-2000:])
        return d, out

    def report(self, result_dir, name):
        out_xlsx = self.ws.path('reports', name + '.xlsx')
        code, out = run_ps(REPORT, '-i', str(result_dir), '-o', str(out_xlsx), sta=True)
        self.assertEqual(code, 0, out[-3000:])
        self.assertTrue(out_xlsx.is_file(), out[-3000:])
        self.assertTrue(self.ws.path('reports', name + '_Items.xlsx').is_file())
        return out_xlsx, out

    def test_1_each_mode_with_csrf_ajax_upload_and_report(self):
        before = self.mock.stats()
        d, _ = self.run_test(self.jmx, 'THREADS=2', 'LOOPS=2', *FAST)
        stats = self.mock.stats()
        for name in ['result.jtl', 'error_detail.xml', 'scrn_result.log', 'run_info.txt', 'jmeter.log']:
            self.assertTrue((d / name).is_file(), name)
        info = read_run_info(d)
        self.assertEqual(info['mode'], 'CLI')
        self.assertEqual(info['login_mode'], 'each')
        self.assertEqual(info['tx_total'], '32')      # 8 screen operations x 2 threads x 2 loops
        self.assertEqual(info['req_total'], '36')     # 9 requests
        self.assertEqual(info['tx_ng'], '0')
        self.assertEqual(info['req_ng'], '0')
        self.assertEqual(info['login_ok'], '4')
        self.assertEqual(stats.get('upload_ok', 0) - before.get('upload_ok', 0), 4)
        self.assertEqual(stats.get('csrf_ng', 0) - before.get('csrf_ng', 0), 0)
        self.assertEqual(stats.get('req GET /api/notice', 0) - before.get('req GET /api/notice', 0), 4)
        self.assertGreater(stats.get('static_200', 0) - before.get('static_200', 0), 0)
        rows = read_csv(d / 'result.jtl')
        head = rows[0]
        labels = [r[head.index('label')] for r in rows[1:]]
        self.assertTrue(any(l.startswith('S02_SC01_') for l in labels))          # screen operation
        self.assertTrue(any(l.startswith('S02-1_') and l.endswith('-0') for l in labels))  # redirect / embedded sub-result
        self.assertTrue(all(r[head.index('success')] == 'true' for r in rows[1:]))
        log = (d / 'jmeter.log').read_text(encoding='utf-8')
        self.assertIn('==== 画面テスト終了', log)
        self.assertIn('o.a.j.JMeter: Version ', log)   # JMeter start-up lines are copied with the lines of this test
        # Excel report
        x, out = self.report(d, 'each')
        sheets = xlsx_sheets(x)
        for s in ['サマリー', '画面別統計', 'リクエスト別統計', '埋め込みリソース', '時系列', '応答時間分布', 'エラー分析', 'ログ分析', '試験情報']:
            self.assertIn(s, sheets)
        self.assertIn('総合判定: 合格', out)
        text = xlsx_text(x)
        self.assertIn('S07_SC05_アップロード_送信ボタン押下', text)
        self.assertIn('毎回ログイン（each）', text)
        self.assertRegex(text, r'5\.6\.3 / \d+')        # JMeter / Java versions in the overview
        self.assertIn('ログインは 4 回すべて成功しました。', text)

    def test_bad_login_is_not_cancelled_by_notice_and_once_retries(self):
        users = self.out / 'data' / 'users.csv'
        original = users.read_bytes()
        self.addCleanup(users.write_bytes, original)
        rows = read_csv(users)
        rows[1][rows[0].index('PASSWORD')] += '_invalid'
        write_csv(users, rows)
        with MockWebApp() as m:
            d, _ = self.run_test(self.once_jmx, 'THREADS=1', 'LOOPS=2', 'PORT=%d' % m.port, *FAST)
            stats = m.stats()
        info = read_run_info(d)
        self.assertEqual((info['login_ng'], info['login_ok']), ('1', '1'))
        # the last request of the login succeeded, but the screen operation contains the failed login
        self.assertEqual((info['tx_ng'], info['req_ng']), ('1', '1'))
        self.assertIn('\t画面操作\tNG\t', (d / 'scrn_result.log').read_text(encoding='utf-8'))
        _, out = self.report(d, 'bad_login')
        self.assertIn('総合判定: 不合格', out)
        self.assertRegex(out, r'\[重大\] S02_SC01_ログイン_ログインボタン押下 エラー率')
        self.assertEqual(stats.get('req POST /login'), 2)
        self.assertEqual(stats.get('req GET /api/notice'), 2)
        self.assertEqual(stats.get('req GET /search'), 1)
        self.assertEqual(stats.get('csrf_ng', 0), 0)
        log = (d / 'jmeter.log').read_text(encoding='utf-8')
        self.assertIn('[ログイン失敗] S02-1_ログイン認証', log)

    def test_token_extraction_with_and_without_jsoup(self):
        """Exercise the generated Groovy with the JMeter jars, including the fallback parser."""
        root = ET.parse(self.jmx)
        extractor = next(e for e in root.iter('JSR223PostProcessor') if 'トークン取得' in e.get('testname'))
        script = self.ws.path('tokens.groovy')
        script.write_text(extractor.findtext("stringProp[@name='script']"), encoding='utf-8')
        check = self.ws.path('check.groovy')
        check.write_text("""
import org.apache.jmeter.protocol.http.sampler.HTTPSampleResult
def res = new HTTPSampleResult()
res.setContentType('text/html')
res.setSampleLabel('test')
def values = [:]
def shell = new GroovyShell(new Binding(prev: res, vars: values, Parameters: '__VIEWSTATE, _csrf, other'))
def extract = shell.parse(new File('tokens.groovy'))
def readPage = { html -> res.setResponseData(html, 'UTF-8'); extract.run() }
readPage('<input type="text" name="_csrf" value="typed"><input type="HIDDEN" name=" _csrf " value="hidden-token">')
assert values.SCRN_TOKEN__csrf == 'hidden-token'
readPage('<input type="submit" name="_csrf" value="submit"><input type="text" name="_csrf" value="typed">')
assert values.SCRN_TOKEN__csrf == 'hidden-token'
readPage('<input type="hidden" name="_csrf" value="first"><input type="hidden" name="_csrf" value="second">' +
         '<input type="hidden" name="_CSRF" value="wrong"><input name="__VIEWSTATE" value="state">' +
         '<meta name="other" content="x&amp;&#43;">')
assert values.SCRN_TOKEN__csrf == 'second'
assert values.CSRF_TOKEN == 'second'
assert values.SCRN_TOKEN___VIEWSTATE == 'state'
assert values.SCRN_TOKEN_other == 'x&+'
readPage('<meta name="_csrf" content="new">')
assert values.CSRF_TOKEN == 'new'
""", encoding='utf-8')
        lib = JMETER.parent.parent / 'lib'
        for jsoup in (True, False):
            jars = [str(p) for p in lib.glob('*.jar') if jsoup or not p.name.startswith('jsoup-')]
            jars.append(str(lib / 'ext' / '*'))
            with self.subTest(jsoup=jsoup):
                p = subprocess.run(['java', '-Dfile.encoding=UTF-8', '-cp', os.pathsep.join(jars),
                                    'groovy.ui.GroovyMain', check.name], cwd=self.ws.dir,
                                   capture_output=True, timeout=60)
                self.assertEqual(p.returncode, 0, decode_output(p.stderr))

    def test_session_check_compares_login_path(self):
        """;jsessionid=... and the letter case of %XX do not hide the login page."""
        root = ET.parse(self.jmx)
        check = next(e for e in root.iter('JSR223Assertion') if 'セッション切れ' in e.get('testname'))
        self.ws.path('session.groovy').write_text(check.findtext("stringProp[@name='script']"), encoding='utf-8')
        self.ws.path('session_check.groovy').write_text("""
import org.apache.jmeter.assertions.AssertionResult
import org.apache.jmeter.protocol.http.sampler.HTTPSampleResult
class T { String getThreadName() { 't 1-1' } }
class C { T getThread() { new T() } }
def expired = { String url, String loginPath ->
    def res = new HTTPSampleResult()
    res.setURL(new URL(url))
    res.setSampleLabel('S05-1_x')
    def out = new AssertionResult('a')
    new GroovyShell(new Binding(SampleResult: res, AssertionResult: out, vars: [:], props: new Properties(), ctx: new C(),
        log: org.slf4j.LoggerFactory.getLogger('x'), Parameters: 'fail|' + loginPath + '||S01-|each|')).evaluate(new File('session.groovy'))
    out.isFailure()
}
assert expired('http://h/login', '/login')
assert expired('http://h/login?timeout=1', '/login')
assert expired('http://h/login;jsessionid=0A1B.node1', '/login')
assert expired('http://h/%e3%83%ad', '/%E3%83%AD')
assert !expired('http://h/login2', '/login')
assert !expired('http://h/app/login', '/login')
""", encoding='utf-8')
        lib = JMETER.parent.parent / 'lib'
        p = subprocess.run(['java', '-Dfile.encoding=UTF-8', '-cp', os.pathsep.join([str(lib / '*'), str(lib / 'ext' / '*')]),
                            'groovy.ui.GroovyMain', 'session_check.groovy'], cwd=self.ws.dir, capture_output=True, timeout=60)
        self.assertEqual(p.returncode, 0, decode_output(p.stderr))

    def test_add_vars_script(self):
        """The addition keeps zero padding, and a value that is not an integer gives NOT_FOUND and a warning."""
        root = ET.parse(self.jmx)
        add = next(e for e in root.iter('JSR223PostProcessor') if '変数加算' in e.get('testname'))
        self.assertEqual(add.findtext("stringProp[@name='parameters']"), 'NEXT_ID=ITEM_ID+1')
        self.ws.path('add.groovy').write_text(add.findtext("stringProp[@name='script']"), encoding='utf-8')
        self.ws.path('add_check.groovy').write_text("""
class L { List w = []; void warn(String s) { w << s } }
def log = new L()
def script = new File('add.groovy')
def run = { String rule, Map vars ->
    new GroovyShell(new Binding(Parameters: rule, vars: vars, log: log, prev: [getSampleLabel: { 'S04-1_x' }])).evaluate(script)
    vars.B
}
[['101', '+1', '102'], ['9', '+1', '10'], ['0', '+1', '1'], ['100', '-1', '99'],
 ['00099', '+1', '00100'], ['099', '+1', '100'], ['0999', '+1', '1000'], ['099', '+901', '1000'], ['0100', '-1', '0099'], ['00', '+0', '00'],
 ['7', '+001', '008'], ['0007', '+01', '0008'], ['07', '+0001', '0008'], ['12', '+000', '012'],
 ['1', '-3', '-2'], ['0001', '-3', '-0002'], ['-5', '+2', '-3'], ['-005', '+10', '005'], [' 41 ', '+1', '42'],
 ['0099999999999999999999', '+1', '0100000000000000000000']].each { a, n, want ->
    def got = run('B=A' + n, [A: a])
    assert got == want: a + n + ' -> ' + got
}
assert run('A=A+1', [A: '08', B: 'x']) == 'x'
def same = [A: '08']; run('A=A+1', same); assert same.A == '09'; run('A=A+1', same); assert same.A == '10'
assert log.w.isEmpty()
[null, '', 'NOT_FOUND', '1.5', '1,000', 'A01', '12 34'].eachWithIndex { a, i ->
    assert run('B=A+1', [A: a, B: 'old']) == 'NOT_FOUND'
    assert log.w.size() == i + 1 && log.w[-1].startsWith('[変数加算] S04-1_x: A ')
}
assert log.w[0].contains('未設定')
assert run('B=A', [A: '1', B: 'old']) == 'old' && log.w[-1].contains('パラメータ欄')
""", encoding='utf-8')
        lib = JMETER.parent.parent / 'lib'
        p = subprocess.run(['java', '-Dfile.encoding=UTF-8', '-cp', os.pathsep.join([str(lib / '*'), str(lib / 'ext' / '*')]),
                            'groovy.ui.GroovyMain', 'add_check.groovy'], cwd=self.ws.dir, capture_output=True, timeout=60)
        self.assertEqual(p.returncode, 0, decode_output(p.stderr))

    def test_add_vars_is_used_by_the_next_screens(self):
        """search (101) -> +1 -> detail 102 -> zero-padded number -> +1 -> next detail; a failed extraction is explained in the report."""
        csv_path = self.ws.path('input', 'add.csv')
        csv_path.write_bytes(self.ws.path('input', 'scrn_definition.csv').read_bytes())
        self.assertEqual(update_rows(csv_path, 'リクエスト名', '商品詳細', {
            'URL': '/detail?id=${NEXT_ID}', '画面検証文字列': '商品102<', '変数加算': 'COUNT=NOTICE_COUNT+0001\nCOUNT=COUNT+1'}), 1)
        add_rows_before(csv_path, '/logout', [
            {'画面ID': 'SC06', '操作': '1 件目', 'リクエスト名': '伝票', 'メソッド': 'GET', 'URL': '/detail?id=00099', '画面検証文字列': '商品00099<',
             '正規表現抽出': 'SLIP_NO=商品([0-9]+)<\nNONE=no such text ([0-9]+)', '変数加算': 'NEXT_SLIP_NO=SLIP_NO+1\nNONE_NEXT=NONE+1'},
            {'画面ID': 'SC06', '操作': '次の伝票', 'リクエスト名': '次の伝票', 'メソッド': 'GET', 'URL': '/detail?id=${NEXT_SLIP_NO}', '画面検証文字列': '商品00100<'},
            {'画面ID': 'SC06', '操作': '件数', 'リクエスト名': '件数', 'メソッド': 'GET', 'URL': '/detail?id=${COUNT}_${NONE_NEXT}',
             '画面検証文字列': '商品0005_NOT_FOUND<'}])
        code, out = self.ws.tool('generate', '-i', 'input/add.csv', '-s', 'input/scrn_definition_settings.csv', '-o', 'output', '-n', 'scrn_add.jmx')
        self.assertEqual(code, 0, out)
        d, _ = self.run_test(self.out / 'scrn_add.jmx', 'THREADS=2', 'LOOPS=2', *FAST)
        info = read_run_info(d)
        self.assertEqual((info['req_total'], info['req_ng']), ('48', '0'), (d / 'scrn_result.log').read_text(encoding='utf-8')[-3000:])
        log = (d / 'jmeter.log').read_text(encoding='utf-8')
        self.assertEqual(log.count('[変数加算] '), 4)       # NONE only: 2 threads x 2 loops
        self.assertIn('NONE の値が整数ではないため加算できません（「NOT_FOUND」）', log)
        x, _ = self.report(d, 'scrn_add')
        self.assertTrue(any('[変数加算]' in str(r) and '加算する変数の値が整数ではないため計算できませんでした' in str(r)
                            for r in sheet_rows(x, 'ログ分析')))

    def test_async_dom_query(self):
        """Replay the iframe URL built from Ajax data, including encoded punctuation and per-session values."""
        before = self.mock.stats()
        code, out = self.ws.tool('generate', '-i', ROOT / 'input' / 'async_dom.csv',
                                 '-s', 'input/scrn_definition_settings.csv', '-e', 'input/scrn_definition_elements.csv',
                                 '-o', 'output', '-n', 'async_dom.jmx')
        self.assertEqual(code, 0, out)
        d, _ = self.run_test(self.out / 'async_dom.jmx', 'THREADS=2', 'LOOPS=2', *FAST)
        info = read_run_info(d)
        self.assertEqual((info['req_total'], info['req_ng']), ('12', '0'),
                         (d / 'scrn_result.log').read_text(encoding='utf-8'))
        self.assertEqual(self.mock.stats().get('preview_ok', 0) - before.get('preview_ok', 0), 4)

    def test_missing_ajax_value_skips_get(self):
        """A second Ajax response without label must not reuse the first value, even with on_sample_error=continue."""
        rows = read_csv(ROOT / 'input' / 'async_dom.csv')
        missing = rows[2].copy()
        missing[rows[0].index('クエリパラメータ')] += '&missing=1'
        path = self.ws.path('input', 'missing.csv')
        write_csv(path, rows + [missing, rows[3]])
        code, out = self.ws.tool('generate', '-i', path, '-s', 'input/scrn_definition_settings.csv',
                                 '-o', 'output', '-n', 'missing.jmx')
        self.assertEqual(code, 0, out)
        before = self.mock.stats()
        d, _ = self.run_test(self.out / 'missing.jmx', 'THREADS=1', 'LOOPS=2', *FAST)
        stats = self.mock.stats()
        self.assertEqual(stats.get('req GET /preview', 0) - before.get('req GET /preview', 0), 2)
        self.assertEqual(stats.get('preview_ok', 0) - before.get('preview_ok', 0), 2)
        info = read_run_info(d)
        self.assertEqual((info['req_total'], info['req_ng']), ('8', '2'))
        errors = (d / 'error_detail.xml').read_text(encoding='utf-8')
        self.assertIn('必須抽出に失敗しました: LABEL', errors)

    def test_required_extraction_stops_login_and_counts_failure(self):
        path = self.ws.path('input', 'missing_login.csv')
        path.write_bytes(self.ws.path('input', 'scrn_definition.csv').read_bytes())
        self.assertEqual(update_rows(path, 'リクエスト名', 'ログイン画面',
                                     {'正規表現抽出': '!MISSING=data-ticket="([^"]+)"'}), 1)
        code, out = self.ws.tool('generate', '-i', path, '-s', 'input/once_settings.csv',
                                 '-o', 'output', '-n', 'missing_login.jmx')
        self.assertEqual(code, 0, out)
        d, _ = self.run_test(self.out / 'missing_login.jmx', 'THREADS=1', 'LOOPS=2', *FAST)
        info = read_run_info(d)
        self.assertEqual((info['req_total'], info['req_ng']), ('2', '2'))
        self.assertEqual((info['login_ok'], info['login_ng']), ('0', '2'))

    def test_throughput_timer_counts_only_requests(self):
        """The think time (Flow Control Action) must not use up the target number of requests; symbols in a password are kept."""
        elements = self.ws.path('input', 'thr_elements.csv')
        elements.write_bytes(self.ws.path('input', 'scrn_definition_elements.csv').read_bytes())
        set_elements(elements, {'throughput_timer': ('', 'ON'), 'auth_manager': ('', 'ON')})
        settings = self.ws.path('input', 'thr_settings.csv')
        settings.write_bytes(self.ws.path('input', 'scrn_definition_settings.csv').read_bytes())
        set_settings(settings, {'throughput_per_min': '1200', 'auth_user': 'a(b', 'auth_password': 'pa)ss,x'})
        code, out = self.ws.tool('generate', '-i', 'input/scrn_definition.csv', '-s', settings, '-e', elements, '-o', 'output', '-n', 'scrn_thr.jmx')
        self.assertEqual(code, 0, out)
        d, _ = self.run_test(self.out / 'scrn_thr.jmx', 'THREADS=6', 'LOOPS=3', *FAST)
        rows = read_csv(d / 'result.jtl')
        i_label, i_time = rows[0].index('label'), rows[0].index('timeStamp')
        times = sorted(int(r[i_time]) for r in rows[1:] if re.match(r'S[0-9]+-[0-9]+_[^-]*$', r[i_label]))
        self.assertEqual(len(times), 162)       # 9 requests x 6 threads x 3 loops
        per_minute = (len(times) - 1) * 60000 / (times[-1] - times[0])
        self.assertLess(per_minute, 1260)
        self.assertGreater(per_minute, 900)     # about 700 when every think time is counted as a request

    def test_2_session_expiry_is_detected(self):
        with MockWebApp(max_req=4) as m:
            d, _ = self.run_test(self.jmx, 'THREADS=1', 'LOOPS=2', 'PORT=%d' % m.port, *FAST)
            self.assertGreater(m.stats().get('session_expired', 0), 0)
        info = read_run_info(d)
        self.assertGreater(int(info['session_expired']), 0)
        self.assertEqual(info['login_ok'], '2')        # the next iteration logs in again (each)
        self.assertIn('セッション切れ', (d / 'result.jtl').read_text(encoding='utf-8'))
        self.assertIn('[セッション切れ検出]', (d / 'jmeter.log').read_text(encoding='utf-8'))
        x, out = self.report(d, 'expired')
        self.assertIn('セッション切れ', out)
        self.assertIn('セッション切れ（ログイン画面に戻された）', xlsx_text(x))

    def test_3_once_mode_logs_in_once(self):
        with MockWebApp() as m:
            d, _ = self.run_test(self.once_jmx, 'THREADS=1', 'LOOPS=3', 'PORT=%d' % m.port, *FAST)
            stats = m.stats()
        self.assertEqual(stats.get('login_ok', 0), 1)
        self.assertEqual(stats.get('req POST /search', 0), 3)
        self.assertEqual(stats.get('req GET /logout', 0), 0)
        info = read_run_info(d)
        self.assertEqual(info['login_mode'], 'once')
        self.assertEqual(info['req_ng'], '0')

    def test_4_once_mode_logs_in_again_after_expiry(self):
        with MockWebApp(max_req=4) as m:
            d, _ = self.run_test(self.once_jmx, 'THREADS=1', 'LOOPS=4', 'PORT=%d' % m.port, *FAST)
            stats = m.stats()
        self.assertGreaterEqual(stats.get('login_ok', 0), 2)
        info = read_run_info(d)
        self.assertGreater(int(info['session_expired']), 0)

    def test_5_shutdown_runs_teardown(self):
        """LOOPS=-1 (infinite) is stopped like the GUI: the end-of-test processing still writes run_info.txt and jmeter.log."""
        with MockWebApp() as m:
            time.sleep(1.1)
            prefix = ['cmd', '/c', str(JMETER)] if IS_WINDOWS else [str(JMETER)]
            # a port of its own: the default (4445) could belong to another JMeter on this machine
            port = free_port()
            results_root = self.out / 'results'
            before_dirs = set(results_root.iterdir()) if results_root.is_dir() else set()
            stdout_log = self.ws.path('shutdown_stdout.log')
            args = prefix + ['-n', '-t', self.jmx.name, '-j', 'shutdown_run.log', '-JTHREADS=1', '-JLOOPS=-1',
                             '-JPORT=%d' % m.port, '-JTHINK_TIME_RATE=0',
                             '-Jjmeterengine.nongui.port=%d' % port, '-Jjmeterengine.nongui.maxport=%d' % port]
            with stdout_log.open('wb') as out_f:
                proc = subprocess.Popen(args, cwd=str(self.out), stdout=out_f, stderr=subprocess.STDOUT)
                try:
                    started = time.time()
                    d = None
                    while time.time() - started < 90:
                        if results_root.is_dir():
                            new_dirs = sorted(
                                (p for p in results_root.iterdir()
                                 if p.is_dir() and p.name.startswith('scrn_test_') and p not in before_dirs),
                                key=lambda p: p.name[-15:])
                            if new_dirs:
                                d = new_dirs[-1]
                        jtl = d / 'result.jtl' if d else None
                        so = decode_output(stdout_log.read_bytes()) if stdout_log.is_file() else ''
                        if (jtl and jtl.is_file() and jtl.stat().st_size > 3000
                                and m.stats().get('login_ok', 0) >= 2
                                and 'Waiting for possible Shutdown' in so):
                            break
                        time.sleep(0.5)
                    shutdown = Path(JMETER).with_name('shutdown.cmd' if IS_WINDOWS else 'shutdown.sh')
                    sd_args = (['cmd', '/c', str(shutdown)] if IS_WINDOWS else ['bash', str(shutdown)]) + [str(port)]
                    deadline = time.time() + 120
                    while proc.poll() is None and time.time() < deadline:
                        subprocess.run(sd_args, stdin=subprocess.DEVNULL, capture_output=True, timeout=60)
                        try:
                            proc.wait(timeout=15)
                        except subprocess.TimeoutExpired:
                            pass
                    if proc.poll() is None:
                        raise subprocess.TimeoutExpired(args, 120)
                finally:
                    if proc.poll() is None:
                        if IS_WINDOWS:
                            subprocess.run(['taskkill', '/T', '/F', '/PID', str(proc.pid)],
                                           stdin=subprocess.DEVNULL, capture_output=True)
                        else:
                            proc.kill()
                        proc.wait(timeout=15)
        text = decode_output(stdout_log.read_bytes())
        self.assertIn('end of run', text)
        info = read_run_info(d)
        self.assertEqual(info['loops'], '-1')
        self.assertIn('end', info)
        self.assertGreater(int(info['tx_total']), 0)
        self.assertTrue((d / 'jmeter.log').is_file())
        self.assertIn('Shutdown', (d / 'jmeter.log').read_text(encoding='utf-8'))
        x, out = self.report(d, 'shutdown')
        self.assertIn('予定どおりの終了', xlsx_text(x))

    def _base_def_without_upload(self, name):
        """Returns a clean copy of the initial 7-request definition CSV (without upload rows)."""
        src = read_csv(self.ws.path('input', 'scrn_definition.csv'))
        idx_sc = src[0].index('画面ID')
        clean = [r for i, r in enumerate(src) if i < 2 or r[idx_sc] != 'SC05']
        p = self.ws.path('input', name + '.csv')
        write_csv(p, clean)
        return p

    def test_6_loop_prop_override_nested_if_and_once_only(self):
        csv_path = self._base_def_without_upload('ctrl_loop')
        ctrl_path = self.ws.path('input', 'ctrl_loop_controllers.csv')
        write_controllers(ctrl_path, [
            {'コントローラID': 'LC_ONCE', 'コントローラ種別': 'once', 'コントローラ名': '初回のみ検索画面'},
            {'コントローラID': 'LC_LOOP', 'コントローラ種別': 'loop', 'コントローラ名': '検索〜詳細ループ',
             '設定値': '2', 'オプション': 'prop=SEARCH_LOOPS'},
            {'コントローラID': 'LC_IF', '親コントローラID': 'LC_LOOP', 'コントローラ種別': 'if',
             'コントローラ名': '商品ID取得時のみ詳細', '設定値': '${__jexl3("${ITEM_ID}" != "NOT_FOUND")}'},
        ])
        rows = read_csv(csv_path)
        idx = {h: i for i, h in enumerate(rows[0])}
        for r in rows[2:]:
            if r[idx['URL']] == '/search' and r[idx['メソッド']] == 'GET':
                r[idx['コントローラ']] = 'LC_ONCE'
            elif r[idx['URL']] == '/search' and r[idx['メソッド']] == 'POST':
                r[idx['コントローラ']] = 'LC_LOOP'
            elif r[idx['URL']] == '/detail?id=${ITEM_ID}':
                r[idx['コントローラ']] = 'LC_IF'
        write_csv(csv_path, rows)
        code, out = self.ws.tool('generate', '-i', 'input/ctrl_loop.csv', '-c', 'input/ctrl_loop_controllers.csv',
                                 '-s', 'input/scrn_definition_settings.csv', '-e', 'input/scrn_definition_elements.csv',
                                 '-o', 'output', '-n', 'scrn_loop.jmx')
        self.assertEqual(code, 0, out)
        with MockWebApp() as m:
            d, _ = self.run_test(self.out / 'scrn_loop.jmx', 'THREADS=1', 'LOOPS=2', 'SEARCH_LOOPS=3',
                                 'PORT=%d' % m.port, *FAST)
            stats = m.stats()
        self.assertEqual(stats.get('login_ok', 0), 2)
        self.assertEqual(stats.get('req GET /search', 0), 1)   # OnceOnly runs only on ThreadGroup iteration 1
        self.assertEqual(stats.get('req POST /search', 0), 6)  # 2 TG loops * 3 SEARCH_LOOPS
        self.assertEqual(stats.get('req GET /detail', 0), 6)   # Nested If evaluates true on every search
        self.assertEqual(stats.get('req GET /logout', 0), 2)
        self.assertEqual(stats.get('csrf_ng', 0), 0)
        info = read_run_info(d)
        self.assertEqual(info['tx_ng'], '0')
        self.assertEqual(info['req_ng'], '0')
        _, rep_out = self.report(d, 'ctrl_loop')
        self.assertIn('総合判定: 合格', rep_out)

    def test_7_foreach_controller_with_regex_match_all(self):
        csv_path = self._base_def_without_upload('ctrl_foreach')
        ctrl_path = self.ws.path('input', 'ctrl_foreach_controllers.csv')
        write_controllers(ctrl_path, [
            {'コントローラID': 'LC_FE', 'コントローラ種別': 'foreach', 'コントローラ名': '全商品詳細巡回',
             '設定値': 'ITEM_ID->CUR_ITEM_ID', 'オプション': 'separator=true'},
        ])
        rows = read_csv(csv_path)
        idx = {h: i for i, h in enumerate(rows[0])}
        for r in rows[2:]:
            if r[idx['URL']] == '/search' and r[idx['メソッド']] == 'POST':
                r[idx['正規表現抽出']] = r'ITEM_ID[-1]=/detail\?id=([0-9]+)'
            elif r[idx['URL']] == '/detail?id=${ITEM_ID}':
                r[idx['URL']] = '/detail?id=${CUR_ITEM_ID}'
                r[idx['コントローラ']] = 'LC_FE'
                r[idx['画面検証文字列']] = '<title>詳細</title>\n商品${CUR_ITEM_ID}'
        write_csv(csv_path, rows)
        code, out = self.ws.tool('generate', '-i', 'input/ctrl_foreach.csv', '-c', 'input/ctrl_foreach_controllers.csv',
                                 '-s', 'input/scrn_definition_settings.csv', '-e', 'input/scrn_definition_elements.csv',
                                 '-o', 'output', '-n', 'scrn_foreach.jmx')
        self.assertEqual(code, 0, out)
        with MockWebApp() as m:
            d, _ = self.run_test(self.out / 'scrn_foreach.jmx', 'THREADS=1', 'LOOPS=1', 'PORT=%d' % m.port, *FAST)
            stats = m.stats()
        self.assertEqual(stats.get('req POST /search', 0), 1)
        self.assertEqual(stats.get('req GET /detail', 0), 2)  # Extracts both id=101 and id=102 and visits both
        info = read_run_info(d)
        self.assertEqual(info['tx_ng'], '0')
        self.assertEqual(info['req_ng'], '0')
        self.assertEqual(info['req_total'], '8')  # 7 base + 1 extra detail visit

    def test_8_request_scope_loop_and_interleave_with_think_time(self):
        csv_path = self._base_def_without_upload('ctrl_req_inter')
        ctrl_path = self.ws.path('input', 'ctrl_req_inter_controllers.csv')
        write_controllers(ctrl_path, [
            {'コントローラID': 'REQ_POLL', 'コントローラ種別': 'loop', 'コントローラ名': 'お知らせ3回取得',
             '設定値': '3', '適用単位': 'リクエスト'},
            {'コントローラID': 'LC_INTER', 'コントローラ種別': 'interleave', 'コントローラ名': '検索と詳細を交互実行'},
        ])
        rows = read_csv(csv_path)
        idx = {h: i for i, h in enumerate(rows[0])}
        kept = rows[:2]
        for r in rows[2:]:
            if r[idx['URL']] == '/search' and r[idx['メソッド']] == 'POST':
                continue  # keep GET /search and GET /detail contiguous under LC_INTER
            if r[idx['URL']] == '/api/notice':
                r[idx['コントローラ']] = 'REQ_POLL'
            elif r[idx['URL']] == '/search' and r[idx['メソッド']] == 'GET':
                r[idx['コントローラ']] = 'LC_INTER'
                r[idx['思考時間(ms)']] = '100'
            elif r[idx['URL']] == '/detail?id=${ITEM_ID}':
                r[idx['URL']] = '/detail?id=101'
                r[idx['コントローラ']] = 'LC_INTER'
                r[idx['思考時間(ms)']] = '100'
            kept.append(r)
        write_csv(csv_path, kept)
        code, out = self.ws.tool('generate', '-i', 'input/ctrl_req_inter.csv', '-c', 'input/ctrl_req_inter_controllers.csv',
                                 '-s', 'input/scrn_definition_settings.csv', '-e', 'input/scrn_definition_elements.csv',
                                 '-o', 'output', '-n', 'scrn_req_inter.jmx')
        self.assertEqual(code, 0, out)
        with MockWebApp() as m:
            d, _ = self.run_test(self.out / 'scrn_req_inter.jmx', 'THREADS=1', 'LOOPS=2', 'PORT=%d' % m.port, *FAST)
            stats = m.stats()
        self.assertEqual(stats.get('req POST /login', 0), 2)
        self.assertEqual(stats.get('req GET /api/notice', 0), 6)  # Request-scoped loop 3x * 2 TG loops
        # InterleaveControl with ThinkTime auto-wrapped in Simple Controller executes branch 0 then branch 1
        self.assertEqual(stats.get('req GET /search', 0), 1)
        self.assertEqual(stats.get('req GET /detail', 0), 1)
        info = read_run_info(d)
        self.assertEqual(info['tx_ng'], '0')
        self.assertEqual(info['req_ng'], '0')

    def test_9_screen_list_debug_sampler_executes_and_reports(self):
        csv_path = self._base_def_without_upload('scrn_dbg')
        rows = read_csv(csv_path)
        idx = {h: i for i, h in enumerate(rows[0])}
        for r in rows[2:]:
            if r[idx['URL']] == '/search' and r[idx['メソッド']] == 'POST':
                r[idx['デバッグサンプラー']] = 'Y'
            elif r[idx['URL']] == '/detail?id=${ITEM_ID}':
                r[idx['デバッグサンプラー']] = '前|詳細前確認'
        write_csv(csv_path, rows)
        add_rows_before(csv_path, '/detail?id=${ITEM_ID}', [
            {'No': '5a', 'リクエスト名': '検索後単独確認', 'デバッグサンプラー': 'Y'},
        ])
        code, out = self.ws.tool('generate', '-i', 'input/scrn_dbg.csv',
                                 '-s', 'input/scrn_definition_settings.csv', '-e', 'input/scrn_definition_elements.csv',
                                 '-o', 'output', '-n', 'scrn_dbg.jmx')
        self.assertEqual(code, 0, out)
        with MockWebApp() as m:
            d, _ = self.run_test(self.out / 'scrn_dbg.jmx', 'THREADS=1', 'LOOPS=1', 'LOG_RESPONSE=all',
                                 'PORT=%d' % m.port, *FAST)
        info = read_run_info(d)
        self.assertEqual(info['tx_total'], '6')    # standalone Debug Sampler does not create a fake Transaction
        self.assertEqual(info['req_total'], '10')  # 7 HTTP requests + 3 Debug Samplers
        self.assertEqual(info['tx_ng'], '0')
        self.assertEqual(info['req_ng'], '0')
        jtl_rows = read_csv(d / 'result.jtl')
        head = jtl_rows[0]
        labels = [r[head.index('label')] for r in jtl_rows[1:]]
        self.assertIn('[任意] S04-1 変数確認 (Debug Sampler)', labels)
        self.assertIn('[任意] 検索後単独確認 (Debug Sampler)', labels)
        self.assertIn('[任意] S05-1 詳細前確認・前 (Debug Sampler)', labels)
        # Verify order: POST /search -> S04-1 debug -> standalone debug -> S05-1 before debug -> GET /detail
        i_search = labels.index('S04-1_検索実行')
        i_d1 = labels.index('[任意] S04-1 変数確認 (Debug Sampler)')
        i_d2 = labels.index('[任意] 検索後単独確認 (Debug Sampler)')
        i_d3 = labels.index('[任意] S05-1 詳細前確認・前 (Debug Sampler)')
        i_detail = labels.index('S05-1_商品詳細')
        self.assertLess(i_search, i_d1)
        self.assertLess(i_d1, i_d2)
        self.assertLess(i_d2, i_d3)
        self.assertLess(i_d3, i_detail)
        # Verify Debug Sampler actually captured extracted JMeter variables
        res_log = (d / 'scrn_result.log').read_text(encoding='utf-8')
        self.assertIn('ITEM_ID=101', res_log)
        self.assertIn('SEARCH_ID=S-', res_log)
        self.assertIn('CSRF_TOKEN=', res_log)
        # Excel report reconciles cleanly and passes
        x, rep_out = self.report(d, 'scrn_dbg')
        self.assertIn('総合判定: 合格', rep_out)
        text = xlsx_text(x)
        self.assertIn('HTTP 以外', text)
        self.assertIn('[任意] 検索後単独確認 (Debug Sampler)', text)

    def test_10_excel_async_poll_pre_wait_and_ajax_settings_e2e(self):
        """E2E: poll controller (done / fail_values / timeout), pre_wait_ms, ajax_requested_with=false, required_extract_failure_action=continue."""
        base_set = self.ws.path('input', 'async_e2e_settings.csv')
        base_set.write_bytes(self.ws.path('input', 'scrn_definition_settings.csv').read_bytes())
        set_settings(base_set, {
            'ajax_requested_with': 'false',
            'required_extract_failure_action': 'continue',
            'async_poll_interval_ms': '80',
            'async_poll_max_count': '5',
        })

        # 1. Normal poll completion (3 polls -> DONE) + pre_wait_ms + forbid_xhr=1 (proves ajax_requested_with=false)
        done_csv = self.ws.path('input', 'poll_done.csv')
        write_csv(done_csv, [
            ['No', '処理区分', 'コントローラ', '画面ID', '画面名', '操作', 'リクエスト名', '種別', 'メソッド', 'URL',
             'クエリパラメータ', 'リクエスト前待機(ms)', 'JSON抽出', '期待ステータス'],
            ['1', '業務', '', 'SC10', '非同期ジョブ', '開始', 'ジョブ開始', 'Ajax', 'POST', '/api/job/start',
             'mode=done&polls=3', '', '!JOB_ID=$.jobId', '200'],
            ['2', '業務', 'req:poll:JOB_STATUS=DONE;interval_ms=60;max=5;fail_values=ERROR;skip_first_wait=true',
             'SC10', '非同期ジョブ', '開始', '状態確認', 'Ajax', 'GET', '/api/job/status',
             'jobId=${JOB_ID}&forbid_xhr=1', '50', 'JOB_STATUS=$.status', '200'],
        ])
        code, out = self.ws.tool('generate', '-i', done_csv, '-s', base_set, '-e', 'input/scrn_definition_elements.csv',
                                 '-o', 'output', '-n', 'poll_done.jmx')
        self.assertEqual(code, 0, out)
        with MockWebApp() as m:
            t0 = time.time()
            d, _ = self.run_test(self.out / 'poll_done.jmx', 'THREADS=1', 'LOOPS=1', 'PORT=%d' % m.port, *FAST)
            elapsed_s = time.time() - t0
            stats = m.stats()
        self.assertEqual(stats.get('job_start_done', 0), 1)
        self.assertEqual(stats.get('job_poll_done', 0), 3)
        self.assertGreaterEqual(elapsed_s, 0.20)  # 3x50ms pre_wait + 2x60ms poll_timer
        info = read_run_info(d)
        self.assertEqual((info['req_total'], info['req_ng']), ('4', '0'))

        # 2. Poll detects fail_values=ERROR on 2nd poll and exits loop cleanly
        err_csv = self.ws.path('input', 'poll_err.csv')
        write_csv(err_csv, [
            ['No', '処理区分', 'コントローラ', '画面ID', '画面名', '操作', 'リクエスト名', '種別', 'メソッド', 'URL',
             'クエリパラメータ', 'JSON抽出', '期待ステータス'],
            ['1', '業務', '', 'SC11', '非同期エラー', '開始', 'ジョブ開始', 'Ajax', 'POST', '/api/job/start',
             'mode=error&polls=2', '!JOB_ID=$.jobId', '200'],
            ['2', '業務', 'req:poll:JOB_STATUS=DONE;interval_ms=30;max=5;fail_values=ERROR',
             'SC11', '非同期エラー', '開始', '状態確認', 'Ajax', 'GET', '/api/job/status',
             'jobId=${JOB_ID}', 'JOB_STATUS=$.status', '200'],
        ])
        code, out = self.ws.tool('generate', '-i', err_csv, '-s', base_set, '-e', 'input/scrn_definition_elements.csv',
                                 '-o', 'output', '-n', 'poll_err.jmx')
        self.assertEqual(code, 0, out)
        with MockWebApp() as m:
            d, _ = self.run_test(self.out / 'poll_err.jmx', 'THREADS=1', 'LOOPS=1', 'PORT=%d' % m.port, *FAST)
            stats = m.stats()
        self.assertEqual(stats.get('job_poll_error', 0), 2)
        info = read_run_info(d)
        self.assertEqual((info['req_total'], info['req_ng']), ('3', '1'))
        self.assertIn('エラー状態を検出しました: JOB_STATUS=ERROR', (d / 'error_detail.xml').read_text(encoding='utf-8'))

        # 3. Poll timeout after max=3 + required_extract_failure_action=continue allows next request to run
        to_csv = self.ws.path('input', 'poll_to.csv')
        write_csv(to_csv, [
            ['No', '処理区分', 'コントローラ', '画面ID', '画面名', '操作', 'リクエスト名', '種別', 'メソッド', 'URL',
             'クエリパラメータ', 'JSON抽出', '期待ステータス'],
            ['1', '業務', '', 'SC12', 'タイムアウト', '開始', 'ジョブ開始', 'Ajax', 'POST', '/api/job/start',
             'mode=timeout', '!JOB_ID=$.jobId\n!MISSING=$.no_such_field', '200'],
            ['2', '業務', 'req:poll:JOB_STATUS=DONE;interval_ms=20;max=3;fail_action=continue',
             'SC12', 'タイムアウト', '開始', '状態確認', 'Ajax', 'GET', '/api/job/status',
             'jobId=${JOB_ID}', 'JOB_STATUS=$.status', '200'],
        ])
        code, out = self.ws.tool('generate', '-i', to_csv, '-s', base_set, '-e', 'input/scrn_definition_elements.csv',
                                 '-o', 'output', '-n', 'poll_to.jmx')
        self.assertEqual(code, 0, out)
        with MockWebApp() as m:
            d, _ = self.run_test(self.out / 'poll_to.jmx', 'THREADS=1', 'LOOPS=1', 'PORT=%d' % m.port, *FAST)
            stats = m.stats()
        # Because required_extract_failure_action=continue, poll STILL ran 3 times despite !MISSING failing on step 1
        self.assertEqual(stats.get('job_poll_timeout', 0), 3)
        info = read_run_info(d)
        self.assertEqual((info['req_total'], info['req_ng']), ('4', '2'))
        err_xml = (d / 'error_detail.xml').read_text(encoding='utf-8')
        self.assertIn('必須抽出に失敗しました: MISSING', err_xml)
        self.assertIn('最大回数（3 回）に達しても完了しませんでした', err_xml)


if __name__ == '__main__':
    unittest.main()
