# -*- coding: utf-8 -*-
"""End-to-end: generate -> JMeter 5.6.3 (CLI) against tests/mock_webapp.py -> results folder -> jmeter_report.

The JMX is meant for the JMeter GUI; the tests run the same JMX with "jmeter -n" so that they can run unattended.
Skipped when JMeter 5.6.3 is not found (JMETER_HOME or the usual folders).
"""
import os
import subprocess
import time
import unittest
import xml.etree.ElementTree as ET
from pathlib import Path

from support import (REPORT, MockWebApp, Workspace, add_rows_before, decode_output, find_jmeter, newest_result_dir,
                     read_csv, read_run_info, run_jmeter, run_ps, set_settings, write_csv, xlsx_sheets, xlsx_text)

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
        code, out = cls.ws.tool('generate', '-i', 'input\\scrn_definition.csv', '-o', 'output')
        assert code == 0, out
        once = cls.ws.path('input', 'once_settings.csv')
        once.write_bytes(settings.read_bytes())
        set_settings(once, {'login_mode': 'once'})
        code, out = cls.ws.tool('generate', '-i', 'input\\scrn_definition.csv', '-s', 'input\\once_settings.csv', '-o', 'output',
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
            args = ['cmd', '/c', str(JMETER), '-n', '-t', self.jmx.name, '-j', 'shutdown_run.log', '-JTHREADS=1', '-JLOOPS=-1',
                    '-JPORT=%d' % m.port, '-JTHINK_TIME_RATE=0']
            proc = subprocess.Popen(args, cwd=str(self.out), stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
            try:
                started = time.time()
                d = None
                while time.time() - started < 90:
                    d = newest_result_dir(self.out, 'scrn_test_')
                    jtl = d / 'result.jtl' if d else None
                    if jtl and jtl.is_file() and jtl.stat().st_size > 3000 and m.stats().get('login_ok', 0) >= 2:
                        break
                    time.sleep(0.5)
                shutdown = Path(JMETER).with_name('shutdown.cmd')
                subprocess.run(['cmd', '/c', str(shutdown)], capture_output=True, timeout=60)
                out, _ = proc.communicate(timeout=120)
            finally:
                if proc.poll() is None:
                    proc.kill()
        text = decode_output(out)
        self.assertIn('end of run', text)
        info = read_run_info(d)
        self.assertEqual(info['loops'], '-1')
        self.assertIn('end', info)
        self.assertGreater(int(info['tx_total']), 0)
        self.assertTrue((d / 'jmeter.log').is_file())
        self.assertIn('Shutdown', (d / 'jmeter.log').read_text(encoding='utf-8'))
        x, out = self.report(d, 'shutdown')
        self.assertIn('予定どおりの終了', xlsx_text(x))


if __name__ == '__main__':
    unittest.main()
