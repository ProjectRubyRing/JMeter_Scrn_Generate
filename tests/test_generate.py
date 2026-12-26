# -*- coding: utf-8 -*-
"""init / generate / gui -DryRun of jmeter_scrn_tool (no JMeter needed)."""
import base64
import os
import re
import subprocess
import unittest
import xml.etree.ElementTree as ET
import zipfile

from support import (IS_WINDOWS, ROOT, Workspace, add_rows_before, edit_xlsx_cells, jmx_elements, read_csv,
                     set_elements, set_settings, update_rows, write_controllers, write_csv, xlsx_sheets, xlsx_text)


class GenerateTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.ws = Workspace('gen')
        code, out = cls.ws.tool('init')
        assert code == 0, out
        cls.init_out = out

    @classmethod
    def tearDownClass(cls):
        cls.ws.cleanup()

    def test_init_creates_templates(self):
        for name in ['scrn_definition.xlsx', 'scrn_definition_base64.txt', 'scrn_definition.csv',
                     'scrn_definition_controllers.csv', 'scrn_definition_settings.csv', 'scrn_definition_elements.csv']:
            self.assertTrue(self.ws.path('input', name).is_file(), name)
        self.assertEqual(xlsx_sheets(self.ws.path('input', 'scrn_definition.xlsx')),
                         ['画面一覧', 'ロジックコントローラ', '設定', '差し込み要素', '記入方法'])

    def test_template_base64_is_identical(self):
        b64 = self.ws.path('input', 'scrn_definition_base64.txt').read_bytes()
        self.assertNotIn(b'\n', b64.strip())
        self.assertEqual(base64.b64decode(b64.strip()), self.ws.path('input', 'scrn_definition.xlsx').read_bytes())

    def test_init_does_not_overwrite(self):
        code, out = self.ws.tool('init')
        self.assertEqual(code, 0, out)
        self.assertNotIn('作成しました: ' + os.path.join('input', 'scrn_definition.xlsx'), out)

    def test_generate_from_xlsx_and_csv_are_same(self):
        code, out = self.ws.tool('generate', '-i', 'input/scrn_definition.xlsx', '-o', 'out_x')
        self.assertEqual(code, 0, out)
        code, out = self.ws.tool('generate', '-i', 'input/scrn_definition.csv', '-o', 'out_c')
        self.assertEqual(code, 0, out)
        a = jmx_elements(self.ws.path('out_x', 'scrn_test.jmx'))
        b = jmx_elements(self.ws.path('out_c', 'scrn_test.jmx'))
        self.assertEqual(a, b)
        for name in ['scrn_test_gui.bat', 'scrn_test_gui_guide.txt', 'data/users.csv', 'warmup/warmup.bat',
                     'warmup/warmup.ps1', 'warmup/scrn_test_targets.txt']:
            self.assertTrue(self.ws.path('out_x', name).is_file(), name)
        for name in ['scrn_test_gui.bat', 'warmup/warmup.bat']:
            self.assertIn(b'set "ERRORLEVEL="', self.ws.path('out_x', name).read_bytes())
        # generate writes the same warmup.ps1 as the original in warmup/ (the numeric options are checked as strings)
        generated = self.ws.path('out_x', 'warmup', 'warmup.ps1').read_bytes()
        self.assertEqual(generated, (ROOT / 'warmup' / 'warmup.ps1').read_bytes())
        self.assertNotIn(b'[int]$MaxAttempts', generated)

    def test_generated_structure(self):
        code, out = self.ws.tool('generate', '-i', 'input/scrn_definition.xlsx', '-o', 'out_s')
        self.assertEqual(code, 0, out)
        els = jmx_elements(self.ws.path('out_s', 'scrn_test.jmx'))
        tcs = [n for t, n, e in els if t == 'TransactionController']
        reqs = [n for t, n, e in els if t == 'HTTPSamplerProxy']
        self.assertEqual(len(tcs), 6)
        self.assertEqual(len(reqs), 7)
        self.assertTrue(all(n.startswith('S0') and '_' in n for n in tcs), tcs)
        self.assertTrue(all('-' in n.split('_')[0] for n in reqs), reqs)
        tags = {t for t, n, e in els}
        for tag in ['CookieManager', 'CacheManager', 'HeaderManager', 'JSR223PreProcessor', 'JSR223PostProcessor',
                    'JSR223Assertion', 'CSVDataSet', 'SetupThreadGroup', 'PostThreadGroup', 'TestAction', 'UniformRandomTimer']:
            self.assertIn(tag, tags)
        names = [n for t, n, e in els]
        self.assertTrue(any(n.startswith('[必須] 集計レポート') for n in names))
        self.assertTrue(any(n.startswith('[必須] 結果ファイル出力') for n in names))
        root = ET.parse(str(self.ws.path('out_s', 'scrn_test.jmx'))).getroot()
        udv = {e.find("stringProp[@name='Argument.name']").text: e.find("stringProp[@name='Argument.value']").text
               for e in root.iter('elementProp') if e.get('elementType') == 'Argument'
               and e.find("stringProp[@name='Argument.name']") is not None}
        self.assertEqual(udv.get('LOOPS'), '${__P(LOOPS,-1)}')
        self.assertIn('THINK_TIME_RATE', udv)
        self.check_monitoring(root, 'out_s', True)
        self.assertEqual(self.common_errors(root), ['システムエラー', 'Internal Server Error'])
        requests = {}
        for tree in root.iter('hashTree'):
            for sampler, children in zip(tree, list(tree)[1:]):
                if sampler.tag == 'HTTPSamplerProxy':
                    requests[sampler.get('testname')] = children
        self.assertIn('<title>メニュー</title>', list(requests['S02-1_ログイン認証'].itertext()))
        judged = [name for name, tree in requests.items() if tree.find('JSR223Assertion') is not None]
        self.assertEqual(judged, ['S01-1_ログイン画面', 'S02-1_ログイン認証', 'S02-2_お知らせ件数'])
        for script in root.findall(".//stringProp[@name='script']"):
            self.assertNotIn('${', script.text or '')

    def common_errors(self, root):
        check = next(e for e in root.iter('ResponseAssertion') if '共通エラー' in e.get('testname'))
        return [v.text for v in check.findall('collectionProp/stringProp')]

    def check_monitoring(self, root, folder, enabled):
        graphs = {'StatVisualizer', 'RespTimeGraphVisualizer'}
        collectors = {e.get('guiclass'): e.get('enabled') for e in root.iter('ResultCollector')}
        for key in graphs | {'SummaryReport', 'SimpleDataWriter', 'ViewResultsFullVisualizer'}:
            self.assertEqual(collectors[key], 'true' if enabled or key not in graphs else 'false')
        self.assertEqual(root.find('.//JSR223Listener').get('enabled'), 'true')
        guide = self.ws.path(folder, 'scrn_test_gui_guide.txt').read_text(encoding='utf-8-sig')
        self.assertIn('長時間', guide)
        self.assertIn('gui_live_graphs', guide)
        self.assertIn('Excel レポート', guide)
        if not enabled:
            self.assertIn('統計レポート（GUI 監視） = DISABLE', guide)

    def test_long_run_and_custom_error(self):
        settings = self.ws.path('input', 'long_settings.csv')
        settings.write_bytes(self.ws.path('input', 'scrn_definition_settings.csv').read_bytes())
        set_settings(settings, {'gui_live_graphs': 'false', 'error_texts': 'Exception'})
        code, out = self.ws.tool('generate', '-i', 'input/scrn_definition.csv', '-s', settings, '-o', 'long')
        self.assertEqual(code, 0, out)
        self.assertIn('gui_live_graphs', out)
        root = ET.parse(self.ws.path('long', 'scrn_test.jmx')).getroot()
        self.check_monitoring(root, 'long', False)
        self.assertEqual(self.common_errors(root), ['Exception'])
        self.assertIn('gui_live_graphs', xlsx_text(self.ws.path('input', 'scrn_definition.xlsx')))

    def test_single_enabled_login_request(self):
        rows = read_csv(self.ws.path('input', 'scrn_definition.csv'))
        for row in rows[2:]:
            if row[rows[0].index('処理区分')] == 'ログイン' and row[rows[0].index('メソッド')] != 'POST':
                row[rows[0].index('有効')] = 'N'
        path = self.ws.path('input', 'single.csv')
        write_csv(path, rows)
        code, out = self.ws.tool('generate', '-i', path, '-s', 'input/scrn_definition_settings.csv', '-o', 'single')
        self.assertEqual(code, 0, out)
        checks = [n for t, n, e in jmx_elements(self.ws.path('single', 'scrn_test.jmx'))
                  if t == 'JSR223Assertion' and 'ログイン結果' in n]
        self.assertEqual(len(checks), 1)
        self.assertIn('S02-1', checks[0])

    def test_required_element_off_warns_and_is_removed(self):
        elements = self.ws.path('input', 'el_off.csv')
        elements.write_bytes(self.ws.path('input', 'scrn_definition_elements.csv').read_bytes())
        set_elements(elements, {'cookie_manager': ('', 'OFF'), 'cache_manager': ('', 'DISABLE'), 'embedded_resources': ('', 'OFF'),
                                'debug_sampler': ('', 'ON')})
        code, out = self.ws.tool('generate', '-i', 'input/scrn_definition.xlsx', '-e', 'input/el_off.csv', '-o', 'out_off')
        self.assertEqual(code, 0, out)
        self.assertIn('[WARN]', out)
        self.assertIn('クッキー管理', out)
        els = jmx_elements(self.ws.path('out_off', 'scrn_test.jmx'))
        tags = {t: e for t, n, e in els}
        self.assertNotIn('CookieManager', tags)
        self.assertEqual(tags.get('CacheManager'), 'false')
        self.assertEqual(tags.get('DebugSampler'), 'true')
        text = self.ws.path('out_off', 'scrn_test.jmx').read_text(encoding='utf-8')
        self.assertNotIn('<boolProp name="HTTPSampler.image_parser">true</boolProp>', text)

    def test_optional_element_class_changes_name(self):
        elements = self.ws.path('input', 'el_cls.csv')
        elements.write_bytes(self.ws.path('input', 'scrn_definition_elements.csv').read_bytes())
        set_elements(elements, {'cache_manager': ('必須', 'ON')})
        code, out = self.ws.tool('generate', '-i', 'input/scrn_definition.xlsx', '-e', 'input/el_cls.csv', '-o', 'out_cls')
        self.assertEqual(code, 0, out)
        names = [n for t, n, e in jmx_elements(self.ws.path('out_cls', 'scrn_test.jmx')) if t == 'CacheManager']
        self.assertTrue(names and names[0].startswith('[必須]'), names)

    def test_login_once(self):
        settings = self.ws.path('input', 'once_settings.csv')
        settings.write_bytes(self.ws.path('input', 'scrn_definition_settings.csv').read_bytes())
        set_settings(settings, {'login_mode': 'once'})
        code, out = self.ws.tool('generate', '-i', 'input/scrn_definition.csv', '-s', 'input/once_settings.csv', '-o', 'out_once')
        self.assertEqual(code, 0, out)
        els = jmx_elements(self.ws.path('out_once', 'scrn_test.jmx'))
        self.assertIn('IfController', {t for t, n, e in els})
        # the logout screen operation is placed under a disabled Simple Controller (not executed in once mode)
        disabled = [i for i, (t, n, e) in enumerate(els) if t == 'GenericController' and e == 'false']
        self.assertEqual(len(disabled), 1, els)
        following = [n for t, n, e in els[disabled[0] + 1:] if t == 'TransactionController']
        self.assertTrue(following and 'ログアウト' in following[0], following)

    def test_login_mode_reflects_enabled_rows_and_control(self):
        settings = self.ws.path('input', 'effective_settings.csv')
        settings.write_bytes(self.ws.path('input', 'scrn_definition_settings.csv').read_bytes())
        set_settings(settings, {'login_mode': 'once'})
        for mode, control in [('none', 'ON'), ('each', 'OFF')]:
            with self.subTest(mode=mode):
                screens = self.ws.path('input', mode + '.csv')
                screens.write_bytes(self.ws.path('input', 'scrn_definition.csv').read_bytes())
                if mode == 'none':
                    self.assertGreater(update_rows(screens, '処理区分', 'ログイン', {'有効': 'N'}), 0)
                elements = self.ws.path('input', mode + '_elements.csv')
                elements.write_bytes(self.ws.path('input', 'scrn_definition_elements.csv').read_bytes())
                set_elements(elements, {'login_control': ('必須', control)})
                code, out = self.ws.tool('generate', '-i', screens, '-s', settings, '-e', elements, '-o', mode)
                self.assertEqual(code, 0, out)
                root = ET.parse(self.ws.path(mode, 'scrn_test.jmx')).getroot()
                params = root.find(".//SetupThreadGroup/../hashTree/JSR223Sampler/stringProp[@name='parameters']")
                self.assertIn('|' + mode + '|', params.text)
                self.assertEqual(root.find(".//boolProp[@name='CookieManager.clearEachIteration']").text, 'true')
                self.assertIsNone(root.find(".//GenericController[@enabled='false']"))

    def test_multipart_file_attachment(self):
        csv_path = self.ws.path('input', 'upload.csv')
        csv_path.write_bytes(self.ws.path('input', 'scrn_definition.csv').read_bytes())
        add_rows_before(csv_path, '/logout', [
            {'No': '10', '画面ID': 'SC09', '画面名': 'アップロード', '操作': '送信', 'メソッド': 'POST', 'URL': '/upload',
             '送信形式': 'multipart', '送信データ': 'comment=テスト\nupfile=@data/sample.pdf\nimg=@C:\\work\\a.bin;type=image/png'}])
        (self.ws.path('input', 'upload_settings.csv')).write_bytes(self.ws.path('input', 'scrn_definition_settings.csv').read_bytes())
        (self.ws.path('input', 'upload_elements.csv')).write_bytes(self.ws.path('input', 'scrn_definition_elements.csv').read_bytes())
        code, out = self.ws.tool('generate', '-i', 'input/upload.csv', '-o', 'out_up')
        self.assertEqual(code, 0, out)
        root = ET.parse(str(self.ws.path('out_up', 'scrn_test.jmx'))).getroot()
        files = []
        for fa in root.iter('elementProp'):
            if fa.get('elementType') == 'HTTPFileArg':
                files.append({p.get('name'): p.text for p in fa})
        self.assertEqual(files, [
            {'File.mimetype': 'application/pdf', 'File.path': 'data/sample.pdf', 'File.paramname': 'upfile'},
            {'File.mimetype': 'image/png', 'File.path': 'C:\\work\\a.bin', 'File.paramname': 'img'}])
        sampler = [s for s in root.iter('HTTPSamplerProxy') if s.get('testname', '').endswith('_SC09 POST /upload')
                   or 'upload' in s.get('testname', '')][0]
        multipart = sampler.find("boolProp[@name='HTTPSampler.DO_MULTIPART_POST']")
        self.assertEqual(multipart.text, 'true')
        args = [e.get('name') for e in sampler.iter('elementProp') if e.get('elementType') == 'HTTPArgument']
        self.assertEqual(args, ['comment'])

    def generate_with(self, name, values, *extra):
        settings = self.ws.path('input', name + '_settings.csv')
        settings.write_bytes(self.ws.path('input', 'scrn_definition_settings.csv').read_bytes())
        set_settings(settings, values)
        code, out = self.ws.tool('generate', '-i', 'input/scrn_definition.csv', '-s', settings, '-o', name, *extra)
        self.assertEqual(code, 0, out)
        return ET.parse(self.ws.path(name, 'scrn_test.jmx')).getroot(), out

    def test_csv_header_encodings_and_headerless_data(self):
        for name, encoding, text, variables, skip in [
                ('sjis', 'cp932', '番号,部署\r\n1,営業', '', 'true'),
                ('utf16', 'utf-16', '"番号","部署"\r\n1,営業', '', 'true'),
                ('data', 'utf-8', '1,営業\r\n2,開発', '番号,部署', 'false')]:
            with self.subTest(encoding=encoding):
                path = self.ws.path(name, 'data.csv')
                path.parent.mkdir()
                path.write_bytes(text.encode(encoding))
                root, _ = self.generate_with(name, {'csv_file': 'data.csv', 'csv_variables': variables,
                                                    'csv_encoding': encoding})
                ds = root.find('.//CSVDataSet')
                self.assertEqual(ds.find("stringProp[@name='variableNames']").text, '番号,部署')
                self.assertEqual(ds.find("boolProp[@name='ignoreFirstLine']").text, skip)

    def test_embedded_include_quotes_host_for_oro_and_java(self):
        # JMeter 5.6.3 uses the ORO engine by default (jmeter.regex.engine=oro), which has no \Q...\E:
        # the host is escaped at run time with __escapeOroRegexpChars instead.
        cases = [('', {'https?://${__escapeOroRegexpChars(${HOST})}(:[0-9]+)?(/.*)?'}),
                 (r'https://cdn\.example\.com/.*', {r'https://cdn\.example\.com/.*'}),
                 ('*', {''})]
        for i, (value, expected) in enumerate(cases):
            with self.subTest(embedded_include=value):
                root, _ = self.generate_with('emb%d' % i, {'embedded_include': value})
                found = {e.text or '' for e in root.iter('stringProp') if e.get('name') == 'HTTPSampler.embedded_url_re'}
                found.discard('')  # requests without embedded resources
                self.assertEqual(found or {''}, expected)
                self.assertFalse(any('\\Q' in v for v in found), found)

    @staticmethod
    def session_params(root):
        for e in root.iter('JSR223Assertion'):
            if 'セッション切れ' in (e.get('testname') or ''):
                params = e.find("stringProp[@name='parameters']").text or ''
                script = e.find("stringProp[@name='script']").text or ''
                return params, script
        raise AssertionError('session_check not found')

    @staticmethod
    def split_session_params(raw):
        """Same reading as the session_check script: 6 fields, \\\\ and \\| unescaped in the first 5."""
        fields, cur, seps, i = [], [], 0, 0
        while i < len(raw):
            ch = raw[i]
            if seps < 5 and ch == '\\' and i + 1 < len(raw) and raw[i + 1] in '\\|':
                cur.append(raw[i + 1])
                i += 2
                continue
            if seps < 5 and ch == '|':
                fields.append(''.join(cur))
                cur, seps = [], seps + 1
            else:
                cur.append(ch)
            i += 1
        fields.append(''.join(cur))
        return fields

    def test_session_login_url_path_or_regex(self):
        cases = [('/login', '/login', ''),
                 ('/login.html', '/login.html', ''),
                 ('/login?timeout=1', '/login', ''),
                 (r'/login\?.*timeout', '', r'/login\?.*timeout'),
                 ('/login.*', '', '/login.*'),
                 ('.*(login|signin).*', '', '.*(login|signin).*')]
        for i, (value, path, regex) in enumerate(cases):
            with self.subTest(session_login_url=value):
                root, out = self.generate_with('sess%d' % i, {'session_login_url': value,
                                                             'session_expired_texts': 'セッションがタイムアウト,別\\,文言'})
                self.assertNotIn('session_login_url', out)  # no regex warning for these values
                params, script = self.session_params(root)
                fields = self.split_session_params(params)
                self.assertEqual(len(fields), 6, params)
                self.assertEqual(fields[1], path, params)
                self.assertEqual(fields[2], regex, params)
                self.assertIn(fields[4], ('each', 'once'))
                self.assertEqual(fields[5], 'セッションがタイムアウト,別\\,文言')
                self.assertNotIn("split('\\\\|', 6)", script)
                self.assertNotIn('${', script)
        params, _ = self.session_params(self.generate_with('sess_pipe', {'session_login_url': '.*(login|signin).*'})[0])
        self.assertIn(r'.*(login\|signin).*', params)

    def test_session_login_url_below_context_path(self):
        cases = [('/login', '/app/login'),            # written like the URL column of the screen list
                 ('/app/login', '/app/login'),
                 ('/sso/login', '/sso/login'),        # not in the screen list: used as it is
                 ('', '/app/login')]
        for i, (value, path) in enumerate(cases):
            with self.subTest(session_login_url=value):
                root, _ = self.generate_with('ctx%d' % i, {'base_url': 'http://localhost:8080/app/', 'session_login_url': value})
                self.assertEqual(self.split_session_params(self.session_params(root)[0])[1], path)
        root, _ = self.generate_with('ctx_ja', {'session_login_url': '/ログイン'})
        self.assertEqual(self.split_session_params(self.session_params(root)[0])[1], '/%E3%83%AD%E3%82%B0%E3%82%A4%E3%83%B3')

    def test_property_default_with_symbols(self):
        """( ) without a partner or an open ${ in a value would stop JMeter from reading the whole test plan."""
        cases = [('pa)ss', 'pa${__char(41)}ss'), ('a(b)c', 'a(b)c'), (')(', '${__char(41)}${__char(40)}'),
                 ('x\\y,z', 'x\\\\y\\,z'), ('a${b', 'a${__char(36)}{b'), ('${V}(', '${V}${__char(40)}')]
        for i, (value, expected) in enumerate(cases):
            with self.subTest(value=value):
                elements = self.ws.path('input', 'auth_elements.csv')
                elements.write_bytes(self.ws.path('input', 'scrn_definition_elements.csv').read_bytes())
                set_elements(elements, {'auth_manager': ('', 'ON')})
                root, _ = self.generate_with('sym%d' % i, {'auth_user': 'u', 'auth_password': value, 'user_variables': 'NOTE=' + value},
                                             '-e', 'input/auth_elements.csv')
                values = {e.get('name'): e.findtext("stringProp[@name='Argument.value']") for e in root.iter('elementProp')
                          if e.get('elementType') == 'Argument'}
                self.assertEqual(values['AUTH_PASSWORD'], '${__P(AUTH_PASSWORD,' + expected + ')}')
                self.assertEqual(values['NOTE'], value if '${' in value else '${__P(NOTE,' + expected + ')}')

    def test_blank_step_of_debug_row_does_not_split_login(self):
        csv_path = self.ws.path('input', 'dbg_login.csv')
        csv_path.write_bytes(self.ws.path('input', 'scrn_definition.csv').read_bytes())
        rows = read_csv(csv_path)
        idx = {h: i for i, h in enumerate(rows[0])}
        pos = next(i for i, r in enumerate(rows) if r[idx['URL']] == '/login' and r[idx['メソッド']] == 'POST')
        debug = [''] * len(rows[0])
        debug[idx['種別']], debug[idx['リクエスト名']] = 'デバッグ', 'ログイン前の確認'
        after = list(debug)
        after[idx['リクエスト名']] = '業務の前の確認'
        first_search = next(i for i, r in enumerate(rows) if r[idx['URL']] == '/search')
        rows.insert(first_search, after)
        rows.insert(pos, debug)
        write_csv(csv_path, rows)
        settings = self.ws.path('input', 'dbg_login_settings.csv')
        settings.write_bytes(self.ws.path('input', 'scrn_definition_settings.csv').read_bytes())
        set_settings(settings, {'login_mode': 'once'})
        code, out = self.ws.tool('generate', '-i', 'input/dbg_login.csv', '-s', settings, '-o', 'out_dbg_login')
        self.assertEqual(code, 0, out)
        root = ET.parse(str(self.ws.path('out_dbg_login', 'scrn_test.jmx'))).getroot()
        self.assertEqual(len(list(root.iter('IfController'))), 1)
        judges = [e.findtext("stringProp[@name='parameters']").split('|')[1] for e in root.iter('JSR223Assertion')
                  if 'ログイン判定' in e.get('testname') or 'ログイン結果' in e.get('testname')]
        self.assertEqual(judges, ['first', 'middle', 'last'])
        emap = self.element_children_map(root)
        login_tree = next(sub for (tag, _), (_, sub) in emap.items() if tag == 'IfController')
        inside = [e.get('testname') for e in login_tree.iter('DebugSampler')]
        self.assertEqual(inside, ['[任意] ログイン前の確認 (Debug Sampler)'])   # the row before 業務 stays outside

    def test_disabled_include_row_and_wave_dash_think_time(self):
        csv_path = self.ws.path('input', 'inc.csv')
        csv_path.write_bytes(self.ws.path('input', 'scrn_definition.csv').read_bytes())
        update_rows(csv_path, 'URL', '/search', {'思考時間(ms)': '1000〜3000'})
        write_controllers(self.ws.path('input', 'inc_controllers.csv'), [
            {'コントローラID': 'INC1', 'コントローラ種別': 'include', 'コントローラ名': '部品1', '設定値': 'parts/a.jmx'},
            {'コントローラID': 'INC2', 'コントローラ種別': 'include', 'コントローラ名': '部品2', '設定値': 'parts/b.jmx'}])
        add_rows_before(csv_path, '/logout', [{'有効': 'N', 'コントローラ': 'INC1'}, {'有効': 'Y', 'コントローラ': 'INC2'}])
        code, out = self.ws.tool('generate', '-i', 'input/inc.csv', '-c', 'input/inc_controllers.csv',
                                 '-s', 'input/scrn_definition_settings.csv', '-e', 'input/scrn_definition_elements.csv', '-o', 'out_inc')
        self.assertEqual(code, 0, out)
        self.assertNotIn('思考時間「', out)
        found = {n: en for t, n, en in jmx_elements(self.ws.path('out_inc', 'scrn_test.jmx')) if t == 'IncludeController'}
        self.assertEqual(found, {'部品1': 'false', '部品2': 'true'})
        timers = [''.join(e.itertext()) for e in ET.parse(str(self.ws.path('out_inc', 'scrn_test.jmx'))).getroot().iter()
                  if e.tag in ('UniformRandomTimer', 'TestAction')]
        self.assertTrue(any('1000' in t and '2000' in t for t in timers), timers)

    def test_query_uses_content_encoding(self):
        csv_path = self.ws.path('input', 'sjis_query.csv')
        csv_path.write_bytes(self.ws.path('input', 'scrn_definition.csv').read_bytes())
        add_rows_before(csv_path, '/logout', [
            {'画面ID': 'SC08', '操作': '送信', 'メソッド': 'POST', 'URL': '/帳票', 'クエリパラメータ': 'q=表示', '送信データ': 'a=1'},
            {'画面ID': 'SC08', '操作': '検索', 'メソッド': 'GET', 'URL': '/find', 'クエリパラメータ': 'q=%41表'}])
        settings = self.ws.path('input', 'sjis_settings.csv')
        settings.write_bytes(self.ws.path('input', 'scrn_definition_settings.csv').read_bytes())
        for encoding, post, get in [('UTF-8', '%E8%A1%A8%E7%A4%BA', '%41%E8%A1%A8'), ('Windows-31J', '%95%5C%8E%A6', '%41%95%5C')]:
            with self.subTest(encoding=encoding):
                set_settings(settings, {'content_encoding': encoding})
                code, out = self.ws.tool('generate', '-i', 'input/sjis_query.csv', '-s', settings, '-o', 'out_sjis')
                self.assertEqual(code, 0, out)
                root = ET.parse(str(self.ws.path('out_sjis', 'scrn_test.jmx'))).getroot()
                paths = [e.findtext("stringProp[@name='HTTPSampler.path']") for e in root.iter('HTTPSamplerProxy')]
                self.assertIn('/%E5%B8%B3%E7%A5%A8?q=' + post, paths)      # the path is always UTF-8 like in browsers
                find = next(e for e in root.iter('HTTPSamplerProxy') if e.findtext("stringProp[@name='HTTPSampler.path']") == '/find')
                self.assertEqual(find.findtext(".//stringProp[@name='Argument.value']"), get)

    def test_functions_keep_quoted_braces_and_form_ampersands(self):
        # ${...} の引用符の中の } は式の終わりではない。&& はフォームの区切りでもない。
        path = self.ws.path('input', 'brace_form.csv')
        expr = '${__jexl3("a}" == "b" && 1)}'
        groovy = "${__groovy(vars.get('A') != '}')}"
        write_csv(path, [
            ['URL', 'メソッド', '送信データ', 'クエリパラメータ'],
            ['/search', 'POST', 'cond=${__jexl3("a" == "b" && 1 < 2)}&page=1', ''],
            ['/find', 'GET', '', 'q=' + expr + '&page=1'],
            ['/p/' + groovy, 'GET', '', ''],
        ])
        code, out = self.ws.tool('generate', '-i', path, '-s', 'input/scrn_definition_settings.csv', '-o', 'out_brace_form')
        self.assertEqual(code, 0, out)
        root = ET.parse(self.ws.path('out_brace_form', 'scrn_test.jmx')).getroot()
        by_path = {e.findtext("stringProp[@name='HTTPSampler.path']"): e for e in root.iter('HTTPSamplerProxy')}

        def args_of(sampler):
            return [(e.get('name'), e.findtext("stringProp[@name='Argument.value']"))
                    for e in sampler.iter('elementProp') if e.get('elementType') == 'HTTPArgument']

        post = by_path['/search']
        self.assertIsNone(post.find("boolProp[@name='HTTPSampler.postBodyRaw']"))
        self.assertEqual(args_of(post), [('cond', '${__jexl3("a" == "b" && 1 < 2)}'), ('page', '1')])
        self.assertEqual(args_of(by_path['/find']), [('q', expr), ('page', '1')])
        self.assertIn('/p/' + groovy, by_path)
        self.assertNotIn('%7D', by_path['/p/' + groovy].findtext("stringProp[@name='HTTPSampler.path']"))

    @unittest.skipUnless(IS_WINDOWS, 'Windows cmd.exe test')
    def test_gui_batch_windows_scale(self):
        code, out = self.ws.tool('generate', '-i', 'input/scrn_definition.xlsx', '-o', 'out_scale')
        self.assertEqual(code, 0, out)
        folder = self.ws.path('out_scale')
        bat = folder / 'scrn_test_gui.bat'
        launcher = bat.read_bytes()
        self.assertEqual(launcher, (ROOT / 'output' / bat.name).read_bytes())
        # Supply a saved look and feel without reading or changing the user's Java preferences.
        query = (rb'"%SystemRoot%\System32\reg.exe" query '
                 rb'"HKCU\Software\JavaSoft\Prefs\org\apache\jmeter\gui\action" /v laf.command')
        self.assertIn(query, launcher)
        bat.write_bytes(launcher.replace(query, b'call read_laf.bat'))
        (folder / 'read_laf.bat').write_text(
            '@if not defined TEST_LAF exit /b 1\n@echo laf.command REG_SZ %TEST_LAF%\n', encoding='ascii')
        home = folder / 'jmeter'
        (home / 'bin').mkdir(parents=True)
        (home / 'bin' / 'jmeter.bat').write_text(
            '@echo OPTIONS=[%DDRAW%] [%JVM_ARGS%]\n@echo ARGS=%*\n', encoding='ascii')
        windows = 'laf:com.sun.java.swing.plaf.windows./Windows/Look/And/Feel'
        for laf, ddraw, expected in [(windows, '', '-Dsun.java2d.uiScale=1.0'),
                                     (windows, '-Dsun.java2d.uiScale=1.5', '-Dsun.java2d.uiScale=1.5'),
                                     ('laf:javax.swing.plaf.metal.MetalLookAndFeel', '', ''),
                                     ('', '', '')]:
            with self.subTest(laf=laf, ddraw=ddraw):
                env = dict(os.environ, TEST_LAF=laf, JMETER_HOME=str(home), DDRAW=ddraw, JVM_ARGS='-Dtest=1')
                p = subprocess.run(['cmd', '/d', '/c', bat.name, '-JTHREADS=2'], cwd=folder, env=env,
                                   capture_output=True, stdin=subprocess.DEVNULL, timeout=30)
                self.assertEqual(p.returncode, 0, p.stderr)
                self.assertIn(('OPTIONS=[%s] [-Dtest=1]' % expected).encode(), p.stdout)
                self.assertIn(b'-JTHREADS=2', p.stdout)

    def test_gui_dry_run(self):
        code, out = self.ws.tool('generate', '-i', 'input/scrn_definition.xlsx', '-o', 'out_g')
        self.assertEqual(code, 0, out)
        code, out = self.ws.tool('gui', '-t', 'out_g/scrn_test.jmx', '-Prop', 'THREADS=1,LOOPS=1', '-DryRun')
        if 'JMeter' in out and code != 0:
            self.skipTest('JMeter is not installed: ' + out[-200:])
        self.assertEqual(code, 0, out)
        self.assertIn('jmeter.bat', out)
        self.assertIn('-JTHREADS=1', out)
        self.assertIn('-JLOOPS=1', out)
        self.assertIn('scrn_test.jmx', out)

    def test_invalid_input_reports_error(self):
        csv_path = self.ws.path('input', 'empty.csv')
        csv_path.write_text('No,メソッド,URL\r\n#1,GET,/x\r\n', encoding='utf-8-sig')
        code, out = self.ws.tool('generate', '-i', 'input/empty.csv', '-o', 'out_e')
        self.assertEqual(code, 1, out)
        self.assertIn('有効な画面の定義が 1 行もありません', out)

    @staticmethod
    def element_children_map(root):
        """Maps (tag, testname) -> (element, child_hashTree) for every test element with testname."""
        out = {}
        for tree in root.iter('hashTree'):
            kids = list(tree)
            for i in range(0, len(kids) - 1, 2):
                el, sub = kids[i], kids[i + 1]
                if el.get('testname') is not None and sub.tag == 'hashTree':
                    out[(el.tag, el.get('testname'))] = (el, sub)
        return out

    @staticmethod
    def udv_map(root):
        return {e.findtext("stringProp[@name='Argument.name']"): e.findtext("stringProp[@name='Argument.value']")
                for e in root.iter('elementProp') if e.get('elementType') == 'Argument'
                and e.find("stringProp[@name='Argument.name']") is not None}

    def test_logic_controllers_all_15_types_and_props(self):
        csv_path = self.ws.path('input', 'all15.csv')
        ctrl_path = self.ws.path('input', 'all15_controllers.csv')
        csv_path.write_bytes(self.ws.path('input', 'scrn_definition.csv').read_bytes())
        write_controllers(ctrl_path, [
            {'コントローラID': 'C_LOOP', 'コントローラ種別': 'ループ', 'コントローラ名': '全種ループ', '設定値': '4', 'オプション': 'prop=MY_LOOPS'},
            {'コントローラID': 'C_IF', 'コントローラ種別': '条件', 'コントローラ名': '全種IF', '設定値': '${__jexl3("${FLAG}" == "1")}', 'オプション': 'use_expression=true;evaluate_all=true'},
            {'コントローラID': 'C_WHILE', 'コントローラ種別': 'while', 'コントローラ名': '全種While', '設定値': '${__jexl3("${DONE}" != "Y")}'},
            {'コントローラID': 'C_FOREACH', 'コントローラ種別': 'foreach', 'コントローラ名': '全種ForEach', '設定値': 'ITEM->CUR_ITEM', 'オプション': 'separator=true;start_index=0;end_index=5'},
            {'コントローラID': 'C_ONCE', 'コントローラ種別': 'once', 'コントローラ名': '全種OnceOnly'},
            {'コントローラID': 'C_SIMPLE', 'コントローラ種別': 'simple', 'コントローラ名': '全種Simple'},
            {'コントローラID': 'C_THRU', 'コントローラ種別': 'throughput', 'コントローラ名': '全種Throughput', '設定値': '25%', 'オプション': 'per_thread=true;prop=DETAIL_RATE'},
            {'コントローラID': 'C_SWITCH', 'コントローラ種別': 'switch', 'コントローラ名': '全種Switch', '設定値': '0', 'オプション': 'prop=SW_VAL'},
            {'コントローラID': 'C_RAND', 'コントローラ種別': 'random', 'コントローラ名': '全種Random', 'オプション': 'ignore_sub_controllers=true'},
            {'コントローラID': 'C_RORDER', 'コントローラ種別': 'random_order', 'コントローラ名': '全種RandomOrder'},
            {'コントローラID': 'C_INTER', 'コントローラ種別': 'interleave', 'コントローラ名': '全種Interleave', 'オプション': 'across_threads=true;ignore_sub_controllers=false'},
            {'コントローラID': 'C_RUN', 'コントローラ種別': 'runtime', 'コントローラ名': '全種Runtime', '設定値': '45', 'オプション': 'prop=RUN_SEC'},
            {'コントローラID': 'C_CRIT', 'コントローラ種別': 'critical', 'コントローラ名': '全種Critical', '設定値': 'order_lock'},
            {'コントローラID': 'C_TX', 'コントローラ種別': 'transaction', 'コントローラ名': '全種Tx', 'オプション': 'parent=true;include_timers=true'},
            {'コントローラID': 'C_INC', 'コントローラ種別': 'include', 'コントローラ名': '全種Include', '設定値': 'fragments/common.jmx'},
        ])
        rows = []
        for idx, cid in enumerate(['C_LOOP', 'C_IF', 'C_WHILE', 'C_FOREACH', 'C_ONCE', 'C_SIMPLE', 'C_THRU',
                                   'C_SWITCH', 'C_RAND', 'C_RORDER', 'C_INTER', 'C_RUN', 'C_CRIT', 'C_TX'], 1):
            rows.append({'No': f'20_{idx}', '画面ID': f'SC{idx:02d}', '画面名': f'試験{idx}', '操作': '実行',
                         'コントローラ': cid, 'メソッド': 'GET', 'URL': f'/p{idx}', '思考時間(ms)': '0'})
        rows.append({'No': '20_15', 'コントローラ': 'C_INC', 'URL': ''})
        add_rows_before(csv_path, '/logout', rows)
        code, out = self.ws.tool('generate', '-i', 'input/all15.csv', '-c', 'input/all15_controllers.csv',
                                 '-s', 'input/scrn_definition_settings.csv', '-e', 'input/scrn_definition_elements.csv', '-o', 'out_all15')
        self.assertEqual(code, 0, out)
        root = ET.parse(str(self.ws.path('out_all15', 'scrn_test.jmx'))).getroot()
        emap = self.element_children_map(root)
        udv = self.udv_map(root)
        self.assertEqual(udv.get('MY_LOOPS'), '${__P(MY_LOOPS,4)}')
        self.assertEqual(udv.get('DETAIL_RATE'), '${__P(DETAIL_RATE,25)}')
        self.assertEqual(udv.get('SW_VAL'), '${__P(SW_VAL,0)}')
        self.assertEqual(udv.get('RUN_SEC'), '${__P(RUN_SEC,45)}')

        el_loop, _ = emap[('LoopController', '全種ループ')]
        self.assertEqual(el_loop.findtext("boolProp[@name='LoopController.continue_forever']"), 'true')
        self.assertEqual(el_loop.findtext("stringProp[@name='LoopController.loops']"), '${MY_LOOPS}')
        el_if, _ = emap[('IfController', '全種IF')]
        self.assertEqual(el_if.findtext("boolProp[@name='IfController.useExpression']"), 'true')
        self.assertEqual(el_if.findtext("boolProp[@name='IfController.evaluateAll']"), 'true')
        el_while, _ = emap[('WhileController', '全種While')]
        self.assertIn('DONE', el_while.findtext("stringProp[@name='WhileController.condition']"))
        el_fe, _ = emap[('ForeachController', '全種ForEach')]
        self.assertEqual(el_fe.findtext("stringProp[@name='ForeachController.inputVal']"), 'ITEM')
        self.assertEqual(el_fe.findtext("stringProp[@name='ForeachController.returnVal']"), 'CUR_ITEM')
        self.assertEqual(el_fe.findtext("boolProp[@name='ForeachController.useSeparator']"), 'true')
        self.assertEqual(el_fe.findtext("stringProp[@name='ForeachController.startIndex']"), '0')
        self.assertEqual(el_fe.findtext("stringProp[@name='ForeachController.endIndex']"), '5')
        self.assertIn(('OnceOnlyController', '全種OnceOnly'), emap)
        self.assertIn(('GenericController', '全種Simple'), emap)
        el_thru, _ = emap[('ThroughputController', '全種Throughput')]
        self.assertEqual(el_thru.findtext("intProp[@name='ThroughputController.style']"), '1')
        self.assertEqual(el_thru.findtext("boolProp[@name='ThroughputController.perThread']"), 'true')
        self.assertEqual(el_thru.findtext("stringProp[@name='ThroughputController.percentThroughput']"), '${DETAIL_RATE}')
        el_sw, _ = emap[('SwitchController', '全種Switch')]
        self.assertEqual(el_sw.findtext("stringProp[@name='SwitchController.value']"), '${SW_VAL}')
        el_rand, _ = emap[('RandomController', '全種Random')]
        self.assertEqual(el_rand.findtext("intProp[@name='InterleaveControl.style']"), '0')
        self.assertIn(('RandomOrderController', '全種RandomOrder'), emap)
        el_inter, _ = emap[('InterleaveControl', '全種Interleave')]
        self.assertEqual(el_inter.findtext("intProp[@name='InterleaveControl.style']"), '1')
        self.assertEqual(el_inter.findtext("boolProp[@name='InterleaveControl.accrossThreads']"), 'true')
        el_run, _ = emap[('RunTime', '全種Runtime')]
        self.assertEqual(el_run.findtext("stringProp[@name='RunTime.seconds']"), '${RUN_SEC}')
        el_crit, _ = emap[('CriticalSectionController', '全種Critical')]
        self.assertEqual(el_crit.findtext("stringProp[@name='CriticalSectionController.lockName']"), 'order_lock')
        el_tx, _ = emap[('TransactionController', '全種Tx')]
        self.assertEqual(el_tx.findtext("boolProp[@name='TransactionController.parent']"), 'true')
        self.assertEqual(el_tx.findtext("boolProp[@name='TransactionController.includeTimers']"), 'true')
        el_inc, _ = emap[('IncludeController', '全種Include')]
        self.assertEqual(el_inc.findtext("stringProp[@name='IncludeController.includepath']"), 'fragments/common.jmx')
        guide = self.ws.path('out_all15', 'scrn_test_gui_guide.txt').read_text(encoding='utf-8-sig')
        self.assertIn('全種ループ', guide)
        self.assertIn('全種Include', guide)

    def test_logic_controllers_nesting_inline_and_cycle_warning(self):
        csv_path = self.ws.path('input', 'nest.csv')
        ctrl_path = self.ws.path('input', 'nest_controllers.csv')
        csv_path.write_bytes(self.ws.path('input', 'scrn_definition.csv').read_bytes())
        write_controllers(ctrl_path, [
            {'コントローラID': 'OUTER', 'コントローラ種別': 'loop', 'コントローラ名': '外側ループ', '設定値': '3'},
            {'コントローラID': 'INNER', '親コントローラID': 'OUTER', 'コントローラ種別': 'if', 'コントローラ名': '内側IF',
             '設定値': '${__jexl3("${ITEM_ID}" != "NOT_FOUND")}'},
            {'コントローラID': 'CYC1', '親コントローラID': 'CYC2', 'コントローラ種別': 'simple', 'コントローラ名': '循環1'},
            {'コントローラID': 'CYC2', '親コントローラID': 'CYC1', 'コントローラ種別': 'simple', 'コントローラ名': '循環2'},
        ])
        update_rows(csv_path, 'URL', '/search', {'コントローラ': 'OUTER'})
        update_rows(csv_path, 'URL', '/detail?id=${ITEM_ID}', {'コントローラ': 'INNER > loop:2|インライン2回'})
        add_rows_before(csv_path, '/logout', [
            {'No': '9a', '画面ID': 'SC99', '画面名': '簡易', '操作': '表示', 'コントローラ': 'throughput:40% > once',
             'メソッド': 'GET', 'URL': '/search', '思考時間(ms)': '0'}
        ])
        code, out = self.ws.tool('generate', '-i', 'input/nest.csv', '-c', 'input/nest_controllers.csv',
                                 '-s', 'input/scrn_definition_settings.csv', '-e', 'input/scrn_definition_elements.csv', '-o', 'out_nest')
        self.assertEqual(code, 0, out)
        self.assertIn('[WARN]', out)
        self.assertIn('循環', out)
        root = ET.parse(str(self.ws.path('out_nest', 'scrn_test.jmx'))).getroot()
        emap = self.element_children_map(root)
        _, outer_tree = emap[('LoopController', '外側ループ')]
        # INNER is directly inside OUTER's hashTree
        self.assertIn('内側IF', [e.get('testname') for e in outer_tree if e.tag == 'IfController'])
        _, inner_tree = emap[('IfController', '内側IF')]
        # Inline loop is nested inside INNER
        self.assertIn('インライン2回', [e.get('testname') for e in inner_tree if e.tag == 'LoopController'])
        # Inline shorthand throughput:40% > once generated
        thru_nodes = [el for (tag, _), (el, _) in emap.items() if tag == 'ThroughputController']
        self.assertEqual(len(thru_nodes), 1)
        self.assertEqual(thru_nodes[0].findtext("stringProp[@name='ThroughputController.percentThroughput']"), '40')

    def test_controller_below_cycle_duplicate_id_and_request_parsing(self):
        csv_path = self.ws.path('input', 'dup.csv')
        ctrl_path = self.ws.path('input', 'dup_controllers.csv')
        csv_path.write_bytes(self.ws.path('input', 'scrn_definition.csv').read_bytes())
        write_controllers(ctrl_path, [
            {'コントローラID': 'CHILD', '親コントローラID': 'CYC1', 'コントローラ種別': 'simple', 'コントローラ名': '循環の下'},
            {'コントローラID': 'CYC1', '親コントローラID': 'CYC2', 'コントローラ種別': 'simple', 'コントローラ名': '循環1'},
            {'コントローラID': 'CYC2', '親コントローラID': 'CYC1', 'コントローラ種別': 'simple', 'コントローラ名': '循環2'},
            {'コントローラID': 'DUP', 'コントローラ種別': 'loop', 'コントローラ名': '先', '設定値': '2', 'オプション': 'prop=DUP_LOOPS'},
            {'コントローラID': 'DUP', 'コントローラ種別': 'loop', 'コントローラ名': '後', '設定値': '7', 'オプション': 'prop=DUP_LOOPS'},
        ])
        update_rows(csv_path, 'URL', '/search', {
            'コントローラ': 'CHILD > DUP', 'クエリパラメータ': 'cond=${__jexl3("a" == "b" && 1 < 2)}&page=1',
            '正規表現抽出': 'PAREN=x[(]\\d+\nGROUPED=\\\\([a-z]+)\nESCAPED=f\\(\\d+\\)'})
        code, out = self.ws.tool('generate', '-i', 'input/dup.csv', '-c', 'input/dup_controllers.csv',
                                 '-s', 'input/scrn_definition_settings.csv', '-e', 'input/scrn_definition_elements.csv', '-o', 'out_dup')
        self.assertEqual(code, 0, out)
        self.assertEqual(out.count('循環参照'), 1, out)
        self.assertIn('重複しています', out)
        # Only CYC2 is unused: the parent of CYC1 was removed. The replaced DUP is not reported.
        self.assertEqual(out.count('参照されていないため'), 1, out)
        self.assertIn('ロジックコントローラ: 3 件を適用', out)
        root = ET.parse(str(self.ws.path('out_dup', 'scrn_test.jmx'))).getroot()
        emap = self.element_children_map(root)
        self.assertIn('循環の下', [e.get('testname') for e in emap[('GenericController', '循環1')][1]])
        self.assertIn(('LoopController', '後'), emap)
        self.assertNotIn(('LoopController', '先'), emap)
        text = self.ws.path('out_dup', 'scrn_test.jmx').read_text(encoding='utf-8')
        self.assertIn('${__P(DUP_LOOPS,7)}', text)
        self.assertNotIn('${__P(DUP_LOOPS,2)}', text)
        values = [e.text for e in root.iter('stringProp') if e.get('name') == 'Argument.value']
        self.assertIn('${__jexl3("a" == "b" && 1 < 2)}', values)
        templates = {e.findtext("stringProp[@name='RegexExtractor.refname']"): e.findtext("stringProp[@name='RegexExtractor.template']")
                     for e in root.iter('RegexExtractor')}
        self.assertEqual({k: templates[k] for k in ('PAREN', 'GROUPED', 'ESCAPED')},
                         {'PAREN': '$0$', 'GROUPED': '$1$', 'ESCAPED': '$0$'})

    def test_logic_controllers_request_scope_and_random_branch_wrapping(self):
        csv_path = self.ws.path('input', 'scope.csv')
        ctrl_path = self.ws.path('input', 'scope_controllers.csv')
        csv_path.write_bytes(self.ws.path('input', 'scrn_definition.csv').read_bytes())
        write_controllers(ctrl_path, [
            {'コントローラID': 'REQ_LOOP', 'コントローラ種別': 'loop', 'コントローラ名': 'Ajaxポーリング3回',
             '設定値': '3', '適用単位': 'リクエスト'},
            {'コントローラID': 'RAND_NAV', 'コントローラ種別': 'random', 'コントローラ名': 'ランダム遷移'},
        ])
        update_rows(csv_path, 'URL', '/api/notice', {'コントローラ': 'REQ_LOOP'})
        update_rows(csv_path, 'URL', '/search', {'コントローラ': 'RAND_NAV', '思考時間(ms)': '2000'})
        update_rows(csv_path, 'URL', '/detail?id=${ITEM_ID}', {'コントローラ': 'RAND_NAV', '思考時間(ms)': '1500'})
        code, out = self.ws.tool('generate', '-i', 'input/scope.csv', '-c', 'input/scope_controllers.csv',
                                 '-s', 'input/scrn_definition_settings.csv', '-e', 'input/scrn_definition_elements.csv', '-o', 'out_scope')
        self.assertEqual(code, 0, out)
        root = ET.parse(str(self.ws.path('out_scope', 'scrn_test.jmx'))).getroot()
        emap = self.element_children_map(root)
        # Request-scoped LoopController is INSIDE the Login TransactionController
        login_tx_tree = next(sub for (tag, name), (_, sub) in emap.items()
                             if tag == 'TransactionController' and 'ログインボタン押下' in name)
        self.assertIn('Ajaxポーリング3回', [e.get('testname') for e in login_tx_tree if e.tag == 'LoopController'])
        # Under RandomController, screen operations with think time are wrapped in GenericController (not loose TestAction!)
        _, rand_tree = emap[('RandomController', 'ランダム遷移')]
        direct_tags = [e.tag for e in rand_tree if e.tag != 'hashTree']
        self.assertNotIn('TestAction', direct_tags, 'ThinkTime must not be an independent branch of RandomController')
        self.assertTrue(all(t == 'GenericController' for t in direct_tags), direct_tags)
        self.assertEqual(len(direct_tags), 3)  # S03(GET /search), S04(POST /search), S05(GET /detail)

    def test_logic_controllers_off_and_warnings(self):
        csv_path = self.ws.path('input', 'warn.csv')
        ctrl_path = self.ws.path('input', 'warn_controllers.csv')
        el_path = self.ws.path('input', 'warn_elements.csv')
        csv_path.write_bytes(self.ws.path('input', 'scrn_definition.csv').read_bytes())
        el_path.write_bytes(self.ws.path('input', 'scrn_definition_elements.csv').read_bytes())
        write_controllers(ctrl_path, [
            {'コントローラID': 'UNUSED', 'コントローラ種別': 'loop', 'コントローラ名': '未使用ループ', '設定値': '2'},
            {'コントローラID': 'CROSS', 'コントローラ種別': 'loop', 'コントローラ名': '区分跨ぎ', '設定値': '2'},
            {'コントローラID': 'DUP_TX', 'コントローラ種別': 'transaction', 'コントローラ名': '重複トランザクション'},
        ])
        update_rows(csv_path, 'URL', '/login', {'コントローラ': 'CROSS'})
        update_rows(csv_path, 'URL', '/search', {'コントローラ': 'CROSS'})
        update_rows(csv_path, 'URL', '/detail?id=${ITEM_ID}', {'コントローラ': 'DUP_TX'})
        code, out = self.ws.tool('generate', '-i', 'input/warn.csv', '-c', 'input/warn_controllers.csv',
                                 '-s', 'input/scrn_definition_settings.csv', '-e', 'input/warn_elements.csv', '-o', 'out_warn')
        self.assertEqual(code, 0, out)
        self.assertIn('UNUSED', out)
        self.assertIn('区分跨ぎ', out)
        self.assertIn('またいで', out)
        self.assertIn('DUP_TX', out)
        # Turning logic_controller OFF removes all user-defined controllers cleanly
        set_elements(el_path, {'logic_controller': ('', 'OFF')})
        code, out = self.ws.tool('generate', '-i', 'input/warn.csv', '-c', 'input/warn_controllers.csv',
                                 '-s', 'input/scrn_definition_settings.csv', '-e', 'input/warn_elements.csv', '-o', 'out_lc_off')
        self.assertEqual(code, 0, out)
        names = [n for _, n, _ in jmx_elements(self.ws.path('out_lc_off', 'scrn_test.jmx'))]
        for cname in ['未使用ループ', '区分跨ぎ', '重複トランザクション']:
            self.assertNotIn(cname, names)

    def test_add_vars_column(self):
        """変数加算: one PostProcessor per line, after the extractors and before the post script; mistakes are reported with the row."""
        csv_path = self.ws.path('input', 'add.csv')
        csv_path.write_bytes(self.ws.path('input', 'scrn_definition.csv').read_bytes())
        self.assertEqual(update_rows(csv_path, 'リクエスト名', '検索実行', {
            'JSON抽出': 'ROWS[*]=$.rows',
            '変数加算': 'NEXT_ID=ITEM_ID+1\n${PREV_ID} = ${ITEM_ID} - 001\n ＮＯ２＝ITEM_ID＋１０\nNO3=NO2+-5\nBAD=ITEM_ID\nBAD=ITEM_ID+1.5\n'
                        'BAD=ITEM_ID+${STEP}\nR=ROWS+1\nR1=ROWS_1+1',
            '後処理スクリプト': "log.info(vars.get('NEXT_ID'))"}), 1)
        add_rows_before(csv_path, '/logout', [{'No': '6a', '種別': 'デバッグ', '変数加算': 'X=ITEM_ID+1'}])
        code, out = self.ws.tool('generate', '-i', 'input/add.csv', '-s', 'input/scrn_definition_settings.csv', '-o', 'out_add')
        self.assertEqual(code, 0, out)
        root = ET.parse(str(self.ws.path('out_add', 'scrn_test.jmx'))).getroot()
        sampler = next(e for e in root.iter('hashTree') if any(k.get('testname', '').startswith('[任意] S04-1 変数加算') for k in e))
        kids = [k for k in sampler if k.tag != 'hashTree']
        adds = [k for k in kids if '変数加算' in k.get('testname')]
        self.assertEqual([k.findtext("stringProp[@name='parameters']") for k in adds],
                         ['NEXT_ID=ITEM_ID+1', 'PREV_ID=ITEM_ID-001', 'NO2=ITEM_ID+10', 'NO3=NO2-5', 'R=ROWS+1', 'R1=ROWS_1+1'])
        self.assertEqual({k.tag for k in adds}, {'JSR223PostProcessor'})
        tags = [k.tag for k in kids]
        self.assertGreater(kids.index(adds[0]), max(i for i, t in enumerate(tags) if t in ('RegexExtractor', 'HtmlExtractor', 'JSONPostProcessor')))
        self.assertEqual(kids[kids.index(adds[-1]) + 1].get('testname'), '[任意] S04-1 後処理 (JSR223 PostProcessor)')
        warnings = [line for line in out.splitlines() if '変数加算' in line]
        self.assertEqual(len([w for w in warnings if '（無視します）: BAD=' in w]), 3, out)
        self.assertEqual(len([w for w in warnings if 'ROWS は全件抽出' in w and 'ROWS_1' in w]), 1, out)
        self.assertEqual(len([w for w in warnings if 'URL のある行' in w]), 1, out)
        self.assertEqual(len(warnings), 5, out)

    def test_polling_condition_is_not_truncated_in_controller_name(self):
        path = self.ws.path('input', 'poll.csv')
        condition = "${__groovy(vars.get('STATE') == 'PENDING' && vars.get('COUNT').toInteger() < 10)}"
        write_csv(path, [['URL', 'メソッド', 'コントローラ'], ['/status', 'GET', 'req:while:' + condition]])
        code, out = self.ws.tool('generate', '-i', path, '-s', 'input/scrn_definition_settings.csv', '-o', 'out_poll')
        self.assertEqual(code, 0, out)
        controller = ET.parse(self.ws.path('out_poll', 'scrn_test.jmx')).find('.//WhileController')
        self.assertIsNotNone(controller)
        self.assertNotIn('${', controller.get('testname'))
        self.assertEqual(controller.findtext("stringProp[@name='WhileController.condition']"), condition)

    def test_required_extractions(self):
        csv_path = self.ws.path('input', 'required.csv')
        write_csv(csv_path, [
            ['URL', 'メソッド', '正規表現抽出', 'CSS抽出', 'JSON抽出', '期待ステータス'],
            ['/page', 'GET', '!CODE=code=(\\d+)', '!ROW[2]=a@data-id', '', '200'],
            ['/data', 'GET', '', '', '!ID=$.id\n!LABEL=$.label\nOPTIONAL=$.other', '200'],
            ['/detail', 'GET', '', '', 'OLD=$.id', '200']])
        code, out = self.ws.tool('generate', '-i', csv_path, '-s', 'input/scrn_definition_settings.csv',
                                 '-o', 'out_required')
        self.assertEqual(code, 0, out)
        root = ET.parse(self.ws.path('out_required', 'scrn_test.jmx'))
        checks = [e for e in root.iter('JSR223Assertion') if '必須抽出' in e.get('testname')]
        self.assertEqual([e.findtext("stringProp[@name='parameters']") for e in checks],
                         ['CODE ROW', 'ID LABEL'])
        self.assertEqual(root.findtext(".//HtmlExtractor/stringProp[@name='HtmlExtractor.match_number']"), '2')
        self.assertEqual([e.findtext("stringProp[@name='JSONPostProcessor.referenceNames']")
                          for e in root.iter('JSONPostProcessor')], ['ID', 'LABEL', 'OPTIONAL', 'OLD'])
        for check in checks:
            self.assertNotIn('${', check.findtext("stringProp[@name='script']"))

    def test_invalid_required_extraction_stops_generation(self):
        path = self.ws.path('input', 'invalid_required.csv')
        for expr in ['!ID[*]=$.rows', '!ID[-1]=$.rows', '!ID=', '!bad-name=$.id', '!ID=$.id\nID=$.other']:
            with self.subTest(expr=expr):
                write_csv(path, [['URL', 'メソッド', 'JSON抽出'], ['/data', 'GET', expr]])
                code, out = self.ws.tool('generate', '-i', path, '-s', 'input/scrn_definition_settings.csv',
                                         '-o', 'out_invalid_required')
                self.assertNotEqual(code, 0, out)
                self.assertIn('2行目', out)
                self.assertIn('必須抽出', out)
                self.assertFalse(self.ws.path('out_invalid_required', 'scrn_test.jmx').exists())

    def test_definition_without_add_vars_column_still_works(self):
        rows = read_csv(self.ws.path('input', 'scrn_definition.csv'))
        i = rows[0].index('変数加算')
        write_csv(self.ws.path('input', 'old.csv'), [r[:i] + r[i + 1:] for r in rows])
        code, out = self.ws.tool('generate', '-i', 'input/old.csv', '-s', 'input/scrn_definition_settings.csv', '-o', 'out_old')
        self.assertEqual(code, 0, out)
        names = [n for _, n, _ in jmx_elements(self.ws.path('out_old', 'scrn_test.jmx'))]
        self.assertFalse([n for n in names if '変数加算' in n])
        self.assertIn('[任意] S04-1 CSS抽出 SEARCH_ID (CSS Selector Extractor)', names)

    def test_extractor_match_number_and_thread_group_options(self):
        csv_path = self.ws.path('input', 'ext.csv')
        settings_path = self.ws.path('input', 'ext_settings.csv')
        csv_path.write_bytes(self.ws.path('input', 'scrn_definition.csv').read_bytes())
        settings_path.write_bytes(self.ws.path('input', 'scrn_definition_settings.csv').read_bytes())
        update_rows(csv_path, 'メソッド', 'POST', {})  # no-op check
        rows = read_csv(csv_path)
        idx = {h: i for i, h in enumerate(rows[0])}
        for r in rows[2:]:
            if r[idx['URL']] == '/search' and r[idx['メソッド']] == 'POST':
                r[idx['正規表現抽出']] = 'ITEM_ID[-1]=/detail\\?id=([0-9]+)\nSECOND[2]=id=([0-9]+)'
                r[idx['CSS抽出']] = 'LINKS[*]=a@href'
            if r[idx['URL']] == '/api/notice':
                r[idx['JSON抽出']] = 'ANY_CNT[0]=$.count'
        write_csv(csv_path, rows)
        set_settings(settings_path, {
            'startup_delay': '15',
            'same_user_on_next_iteration': 'false',
            'delay_thread_creation': 'true',
        })
        code, out = self.ws.tool('generate', '-i', 'input/ext.csv', '-s', 'input/ext_settings.csv',
                                 '-e', 'input/scrn_definition_elements.csv', '-o', 'out_ext')
        self.assertEqual(code, 0, out)
        root = ET.parse(str(self.ws.path('out_ext', 'scrn_test.jmx'))).getroot()
        rx = {e.findtext("stringProp[@name='RegexExtractor.refname']"): e.findtext("stringProp[@name='RegexExtractor.match_number']")
              for e in root.iter('RegexExtractor')}
        self.assertEqual(rx.get('ITEM_ID'), '-1')
        self.assertEqual(rx.get('SECOND'), '2')
        css = {e.findtext("stringProp[@name='HtmlExtractor.refname']"): e.findtext("stringProp[@name='HtmlExtractor.match_number']")
               for e in root.iter('HtmlExtractor')}
        self.assertEqual(css.get('LINKS'), '-1')
        js = {e.findtext("stringProp[@name='JSONPostProcessor.referenceNames']"): e.findtext("stringProp[@name='JSONPostProcessor.match_numbers']")
              for e in root.iter('JSONPostProcessor')}
        self.assertEqual(js.get('ANY_CNT'), '0')
        udv = self.udv_map(root)
        self.assertEqual(udv.get('STARTUP_DELAY'), '${__P(STARTUP_DELAY,15)}')
        tg = root.find('.//ThreadGroup')
        self.assertEqual(tg.findtext("boolProp[@name='ThreadGroup.scheduler']"), 'true')
        self.assertEqual(tg.findtext("stringProp[@name='ThreadGroup.delay']"), '${STARTUP_DELAY}')
        self.assertEqual(tg.findtext("boolProp[@name='ThreadGroup.same_user_on_next_iteration']"), 'false')
        self.assertEqual(tg.findtext("boolProp[@name='ThreadGroup.delayedStart']"), 'true')

    def test_legacy_csv_without_controller_column_still_generates(self):
        rows = read_csv(self.ws.path('input', 'scrn_definition.csv'))
        drop = {rows[0].index('コントローラ'), rows[0].index('デバッグサンプラー')}
        legacy_rows = [[v for i, v in enumerate(r) if i not in drop] for r in rows]
        legacy_csv = self.ws.path('input', 'legacy.csv')
        write_csv(legacy_csv, legacy_rows)
        code, out = self.ws.tool('generate', '-i', 'input/legacy.csv', '-s', 'input/scrn_definition_settings.csv',
                                 '-e', 'input/scrn_definition_elements.csv', '-o', 'out_legacy')
        self.assertEqual(code, 0, out)
        reqs = [n for t, n, _ in jmx_elements(self.ws.path('out_legacy', 'scrn_test.jmx')) if t == 'HTTPSamplerProxy']
        self.assertEqual(len(reqs), 7)

    def test_view_results_tree_shows_all_by_default_and_supports_errors_only(self):
        # Default template sets view_tree_errors_only=false so both normal and error responses are shown
        settings_rows = read_csv(self.ws.path('input', 'scrn_definition_settings.csv'))
        vt_row = next(r for r in settings_rows if r and r[0] == 'view_tree_errors_only')
        self.assertEqual(vt_row[2], 'false')
        self.assertEqual(vt_row[3], 'false')
        code, out = self.ws.tool('generate', '-i', 'input/scrn_definition.xlsx', '-o', 'out_vt_default')
        self.assertEqual(code, 0, out)
        root = ET.parse(str(self.ws.path('out_vt_default', 'scrn_test.jmx'))).getroot()
        vt = next(e for e in root.iter('ResultCollector') if e.get('guiclass') == 'ViewResultsFullVisualizer')
        self.assertEqual(vt.get('enabled'), 'true')
        self.assertEqual(vt.get('testname'), '[任意] 結果ツリー・すべて (View Results Tree)')
        self.assertEqual(vt.findtext("boolProp[@name='ResultCollector.error_logging']"), 'false')
        guide = self.ws.path('out_vt_default', 'scrn_test_gui_guide.txt').read_text(encoding='utf-8-sig')
        self.assertIn('正常・エラーを含むすべて', guide)
        # Explicit view_tree_errors_only=true switches back to errors-only mode
        root_err, _ = self.generate_with('vt_err', {'view_tree_errors_only': 'true'})
        vt_err = next(e for e in root_err.iter('ResultCollector') if e.get('guiclass') == 'ViewResultsFullVisualizer')
        self.assertEqual(vt_err.get('testname'), '[任意] 結果ツリー・エラーのみ (View Results Tree)')
        self.assertEqual(vt_err.findtext("boolProp[@name='ResultCollector.error_logging']"), 'true')
        guide_err = self.ws.path('vt_err', 'scrn_test_gui_guide.txt').read_text(encoding='utf-8-sig')
        self.assertIn('view_tree_errors_only = true', guide_err)

    def test_screen_list_debug_sampler_column_and_standalone_rows(self):
        # Verify new column exists in both template CSV and template XLSX
        csv_rows = read_csv(self.ws.path('input', 'scrn_definition.csv'))
        self.assertIn('デバッグサンプラー', csv_rows[0])
        self.assertIn('デバッグサンプラー', xlsx_text(self.ws.path('input', 'scrn_definition.xlsx')))

        csv_path = self.ws.path('input', 'dbg.csv')
        ctrl_path = self.ws.path('input', 'dbg_controllers.csv')
        csv_path.write_bytes(self.ws.path('input', 'scrn_definition.csv').read_bytes())
        write_controllers(ctrl_path, [
            {'コントローラID': 'LC_DBG', 'コントローラ種別': 'simple', 'コントローラ名': 'デバッグ囲み'},
            {'コントローラID': 'REQ_RAND', 'コントローラ種別': 'random', 'コントローラ名': 'ランダムAjax', '適用単位': 'リクエスト'},
        ])
        rows = read_csv(csv_path)
        idx = {h: i for i, h in enumerate(rows[0])}
        for r in rows[2:]:
            if r[idx['URL']] == '/login' and r[idx['メソッド']] == 'GET':
                r[idx['デバッグサンプラー']] = 'N'
            elif r[idx['URL']] == '/login' and r[idx['メソッド']] == 'POST':
                r[idx['デバッグサンプラー']] = 'Y'
            elif r[idx['URL']] == '/api/notice':
                r[idx['コントローラ']] = 'REQ_RAND'
                r[idx['デバッグサンプラー']] = '前'
            elif r[idx['URL']] == '/search' and r[idx['メソッド']] == 'GET':
                r[idx['デバッグサンプラー']] = 'DISABLE'
            elif r[idx['URL']] == '/search' and r[idx['メソッド']] == 'POST':
                r[idx['デバッグサンプラー']] = '前後;props=true;sys=true|検索前後確認'
            elif r[idx['URL']] == '/detail?id=${ITEM_ID}':
                r[idx['有効']] = 'N'
                r[idx['デバッグサンプラー']] = 'Y'
        write_csv(csv_path, rows)
        add_rows_before(csv_path, '/logout', [
            {'No': '6a', 'コントローラ': 'LC_DBG', 'リクエスト名': '中間変数確認', 'デバッグサンプラー': 'Y;props=true'},
            {'No': '6b', '種別': 'デバッグ', 'リクエスト名': '種別デバッグ確認'},
            {'No': '6c', '画面ID': 'SC09', '画面名': '不正値確認', '操作': '表示', 'メソッド': 'GET', 'URL': '/search',
             'デバッグサンプラー': 'INVALID_VAL'},
        ])
        code, out = self.ws.tool('generate', '-i', 'input/dbg.csv', '-c', 'input/dbg_controllers.csv',
                                 '-s', 'input/scrn_definition_settings.csv', '-e', 'input/scrn_definition_elements.csv', '-o', 'out_dbg')
        self.assertEqual(code, 0, out)
        self.assertIn('[WARN]', out)
        self.assertIn('INVALID_VAL', out)
        self.assertIn('画面一覧のデバッグサンプラー:', out)

        root = ET.parse(str(self.ws.path('out_dbg', 'scrn_test.jmx'))).getroot()
        emap = self.element_children_map(root)

        # S01 GET /login (N): no DebugSampler inside S01 TransactionController
        s01_tree = next(sub for (tag, name), (_, sub) in emap.items()
                        if tag == 'TransactionController' and name.startswith('S01_'))
        self.assertEqual([e.tag for e in s01_tree if e.tag != 'hashTree'], ['HTTPSamplerProxy'])

        # S02 (POST /login with Y + GET /api/notice with REQ_RAND & 前)
        s02_tree = next(sub for (tag, name), (_, sub) in emap.items()
                        if tag == 'TransactionController' and name.startswith('S02_'))
        s02_direct = [(e.tag, e.get('testname'), e.get('enabled')) for e in s02_tree if e.tag != 'hashTree']
        self.assertEqual(s02_direct[0][:2], ('HTTPSamplerProxy', 'S02-1_ログイン認証'))
        self.assertEqual(s02_direct[1], ('DebugSampler', '[任意] S02-1 変数確認 (Debug Sampler)', 'true'))
        self.assertEqual(s02_direct[2][:2], ('RandomController', 'ランダムAjax'))
        # Request-scoped RandomController wraps [DebugSampler(前), HTTPSamplerProxy] in a GenericController
        _, rand_tree = emap[('RandomController', 'ランダムAjax')]
        rand_direct = [e for e in rand_tree if e.tag != 'hashTree']
        self.assertEqual([e.tag for e in rand_direct], ['GenericController'])
        _, wrap_tree = emap[('GenericController', rand_direct[0].get('testname'))]
        wrap_kids = [(e.tag, e.get('testname'), e.get('enabled')) for e in wrap_tree if e.tag != 'hashTree']
        self.assertEqual(wrap_kids, [
            ('DebugSampler', '[任意] S02-2 変数確認・前 (Debug Sampler)', 'true'),
            ('HTTPSamplerProxy', 'S02-2_お知らせ件数', 'true'),
        ])

        # S03 GET /search (DISABLE): disabled DebugSampler after request
        s03_tree = next(sub for (tag, name), (_, sub) in emap.items()
                        if tag == 'TransactionController' and name.startswith('S03_'))
        s03_kids = [(e.tag, e.get('testname'), e.get('enabled')) for e in s03_tree if e.tag != 'hashTree']
        self.assertEqual(s03_kids[1], ('DebugSampler', '[任意] S03-1 変数確認 (Debug Sampler)', 'false'))

        # S04 POST /search (前後;props=true;sys=true|検索前後確認)
        s04_tree = next(sub for (tag, name), (_, sub) in emap.items()
                        if tag == 'TransactionController' and name.startswith('S04_'))
        s04_kids = [e for e in s04_tree if e.tag != 'hashTree']
        self.assertEqual([(e.tag, e.get('testname'), e.get('enabled')) for e in s04_kids], [
            ('DebugSampler', '[任意] S04-1 検索前後確認・前 (Debug Sampler)', 'true'),
            ('HTTPSamplerProxy', 'S04-1_検索実行', 'true'),
            ('DebugSampler', '[任意] S04-1 検索前後確認・後 (Debug Sampler)', 'true'),
        ])
        for dbg_el in (s04_kids[0], s04_kids[2]):
            self.assertEqual(dbg_el.findtext("boolProp[@name='displayJMeterProperties']"), 'true')
            self.assertEqual(dbg_el.findtext("boolProp[@name='displayJMeterVariables']"), 'true')
            self.assertEqual(dbg_el.findtext("boolProp[@name='displaySystemProperties']"), 'true')

        # S05 GET /detail (有効=N, デバッグサンプラー=Y): inherits disabled
        s05_tree = next(sub for (tag, name), (_, sub) in emap.items()
                        if tag == 'TransactionController' and name.startswith('S05_'))
        s05_kids = [(e.tag, e.get('testname'), e.get('enabled')) for e in s05_tree if e.tag != 'hashTree']
        self.assertEqual(s05_kids[1], ('DebugSampler', '[任意] S05-1 変数確認 (Debug Sampler)', 'false'))

        # Standalone Debug Samplers: inside LC_DBG and at ThreadGroup level, NOT wrapped in TransactionController
        _, lc_dbg_tree = emap[('GenericController', 'デバッグ囲み')]
        lc_dbg_kids = [e for e in lc_dbg_tree if e.tag != 'hashTree']
        self.assertEqual(len(lc_dbg_kids), 1)
        self.assertEqual(lc_dbg_kids[0].tag, 'DebugSampler')
        self.assertEqual(lc_dbg_kids[0].get('testname'), '[任意] 中間変数確認 (Debug Sampler)')
        self.assertEqual(lc_dbg_kids[0].get('enabled'), 'true')
        self.assertEqual(lc_dbg_kids[0].findtext("boolProp[@name='displayJMeterProperties']"), 'true')
        self.assertIn(('DebugSampler', '[任意] 種別デバッグ確認 (Debug Sampler)'), emap)
        # Standalone rows do not create extra TransactionControllers
        tcs = [n for t, n, _ in jmx_elements(self.ws.path('out_dbg', 'scrn_test.jmx')) if t == 'TransactionController']
        self.assertEqual(len(tcs), 7)  # 6 base + SC09

        guide = self.ws.path('out_dbg', 'scrn_test_gui_guide.txt').read_text(encoding='utf-8-sig')
        self.assertIn('(Debug) 中間変数確認', guide)
        self.assertIn('(Debug) 種別デバッグ確認', guide)
        self.assertIn('デバッグサンプラーあり', guide)

        # Active screen-list Debug Sampler + view_tree_errors_only=true emits a helpful warning
        err_settings = self.ws.path('input', 'dbg_err_settings.csv')
        err_settings.write_bytes(self.ws.path('input', 'scrn_definition_settings.csv').read_bytes())
        set_settings(err_settings, {'view_tree_errors_only': 'true'})
        code, out_warn = self.ws.tool('generate', '-i', 'input/dbg.csv', '-c', 'input/dbg_controllers.csv',
                                      '-s', err_settings, '-e', 'input/scrn_definition_elements.csv', '-o', 'out_dbg_warn')
        self.assertEqual(code, 0, out_warn)
        self.assertIn('view_tree_errors_only = true', out_warn)

    def test_excel_async_settings_and_poll_controller(self):
        """Excel-native async configuration: 設定 sheet async keys, pre_wait_ms, #非同期1..3, poll, interval_ms."""
        tpl = self.ws.path('input', 'scrn_definition.xlsx')
        tpl_text = xlsx_text(tpl)
        for token in ['ajax_requested_with', 'ajax_accept', 'required_extract_failure_action',
                      'async_poll_interval_ms', 'async_poll_max_count', 'リクエスト前待機(ms)', '#非同期1']:
            self.assertIn(token, tpl_text)

        set_rows = {}
        with zipfile.ZipFile(str(tpl)) as z:
            s_idx = xlsx_sheets(tpl).index('設定') + 1
            strings = [''.join(s.itertext()) for s in ET.fromstring(z.read('xl/sharedStrings.xml'))]
            s_root = ET.fromstring(z.read(f'xl/worksheets/sheet{s_idx}.xml'))
            for row in s_root.findall('.//{*}row'):
                rn = int(row.get('r'))
                cells = row.findall('{*}c')
                if cells:
                    v = cells[0].findtext('{*}v')
                    if v is not None and cells[0].get('t') == 's':
                        set_rows[strings[int(v)]] = rn

            r_idx = xlsx_sheets(tpl).index('画面一覧') + 1
            r_root = ET.fromstring(z.read(f'xl/worksheets/sheet{r_idx}.xml'))
            r_cols = {}
            header_row = 0
            for row in r_root.findall('.//{*}row'):
                vals = {}
                for c in row.findall('{*}c'):
                    v = c.findtext('{*}v')
                    if v is not None and c.get('t') == 's':
                        m = re.match(r'^([A-Z]+)', c.get('r'))
                        n = 0
                        for ch in m.group(1):
                            n = n * 26 + (ord(ch) - 64)
                        vals[strings[int(v)]] = n
                if 'URL' in vals:
                    r_cols = vals
                    header_row = int(row.get('r'))
                    break

            c_idx = xlsx_sheets(tpl).index('ロジックコントローラ') + 1
            c_root = ET.fromstring(z.read(f'xl/worksheets/sheet{c_idx}.xml'))
            c_cols = {}
            c_header_row = 0
            for row in c_root.findall('.//{*}row'):
                vals = {}
                for c in row.findall('{*}c'):
                    v = c.findtext('{*}v')
                    if v is not None and c.get('t') == 's':
                        m = re.match(r'^([A-Z]+)', c.get('r'))
                        n = 0
                        for ch in m.group(1):
                            n = n * 26 + (ord(ch) - 64)
                        vals[strings[int(v)]] = n
                if 'コントローラID' in vals:
                    c_cols = vals
                    c_header_row = int(row.get('r'))
                    break

        edited = self.ws.path('input', 'async_excel.xlsx')
        edit_xlsx_cells(tpl, edited, {
            '設定': {
                (set_rows['ajax_requested_with'], 3): 'false',
                (set_rows['ajax_accept'], 3): '',
                (set_rows['required_extract_failure_action'], 3): 'continue',
                (set_rows['async_poll_interval_ms'], 3): '250',
                (set_rows['async_poll_max_count'], 3): '7',
            },
            '画面一覧': {
                (header_row + 4, r_cols['リクエスト前待機(ms)']): '150',
                (header_row + 4, r_cols['JSON抽出']): '!NOTICE_COUNT=$.count',
                (header_row + 7, r_cols['リクエスト前待機(ms)']): '100-300',
                (header_row + 7, r_cols['コントローラ']): 'LC_POLL',
                (header_row + 5, r_cols['コントローラ']): 'LC_WHILE',
            },
            'ロジックコントローラ': {
                (c_header_row + 8, c_cols['No']): '1',
                (c_header_row + 8, c_cols['有効']): 'Y',
                (c_header_row + 8, c_cols['コントローラID']): 'LC_POLL',
                (c_header_row + 8, c_cols['コントローラ種別']): 'poll',
                (c_header_row + 8, c_cols['コントローラ名']): 'ジョブ完了待ち',
                (c_header_row + 8, c_cols['設定値']): 'JOB_STATUS=DONE',
                (c_header_row + 8, c_cols['オプション']): 'fail_values=ERROR;skip_first_wait=true',
                (c_header_row + 8, c_cols['適用単位']): 'リクエスト',
                (c_header_row + 9, c_cols['No']): '2',
                (c_header_row + 9, c_cols['有効']): 'Y',
                (c_header_row + 9, c_cols['コントローラID']): 'LC_WHILE',
                (c_header_row + 9, c_cols['コントローラ種別']): 'while',
                (c_header_row + 9, c_cols['コントローラ名']): '待機付きWhile',
                (c_header_row + 9, c_cols['設定値']): 'LAST',
                (c_header_row + 9, c_cols['オプション']): 'interval_ms=400',
            },
        })
        code, out = self.ws.tool('generate', '-i', edited, '-o', 'out_async_xl')
        self.assertEqual(code, 0, out)
        self.assertNotIn('[WARN]', out)
        jmx_path = self.ws.path('out_async_xl', 'scrn_test.jmx')
        jmx_text = jmx_path.read_text(encoding='utf-8')
        self.assertNotIn('@@', jmx_text)
        root = ET.parse(str(jmx_path)).getroot()
        emap = self.element_children_map(root)

        _, ajax_tree = emap[('HTTPSamplerProxy', 'S02-2_お知らせ件数')]
        ajax_hdrs = {el.findtext("stringProp[@name='Header.name']"): el.findtext("stringProp[@name='Header.value']")
                     for el in ajax_tree.iter('elementProp') if el.get('elementType') == 'Header'}
        self.assertNotIn('X-Requested-With', ajax_hdrs)
        self.assertNotIn('Accept', ajax_hdrs)
        ct = next(e for e in ajax_tree if e.tag == 'ConstantTimer')
        self.assertEqual(ct.findtext("stringProp[@name='ConstantTimer.delay']"), '150')
        self.assertIn('150ms', ct.get('testname'))
        req_chk = next(e for e in ajax_tree if e.tag == 'JSR223Assertion' and '必須抽出' in e.get('testname'))
        self.assertEqual(req_chk.findtext("stringProp[@name='parameters']"), 'continue|NOTICE_COUNT')

        _, det_tree = emap[('HTTPSamplerProxy', 'S05-1_商品詳細')]
        urt = next(e for e in det_tree if e.tag == 'UniformRandomTimer')
        self.assertEqual(urt.findtext("stringProp[@name='ConstantTimer.delay']"), '100')
        self.assertEqual(urt.findtext("stringProp[@name='RandomTimer.range']"), '200')

        _, poll_wrap = emap[('GenericController', 'ジョブ完了待ち')]
        poll_direct = [e for e in poll_wrap if e.tag != 'hashTree']
        self.assertEqual([e.tag for e in poll_direct], ['JSR223Sampler', 'WhileController'])
        self.assertIn('LC_POLL', poll_direct[0].get('testname'))
        cond = poll_direct[1].findtext("stringProp[@name='WhileController.condition']")
        self.assertTrue(cond.startswith('${__groovy('))
        self.assertNotIn(',', cond)
        self.assertIn('c<7', cond)
        _, poll_while_tree = emap[('WhileController', poll_direct[1].get('testname'))]
        pw_tags = [e.tag for e in poll_while_tree if e.tag != 'hashTree']
        self.assertIn('JSR223Timer', pw_tags)
        self.assertIn('JSR223Assertion', pw_tags)
        self.assertIn('HTTPSamplerProxy', pw_tags)
        ptimer = next(e for e in poll_while_tree if e.tag == 'JSR223Timer')
        self.assertTrue(ptimer.findtext("stringProp[@name='parameters']").endswith('|250'))
        for jsr in poll_wrap.iter():
            if jsr.tag.startswith('JSR223'):
                self.assertNotIn('${', jsr.findtext("stringProp[@name='script']") or '')

        _, w_tree = emap[('WhileController', '待機付きWhile')]
        w_ct = next(e for e in w_tree if e.tag == 'ConstantTimer')
        self.assertEqual(w_ct.findtext("stringProp[@name='ConstantTimer.delay']"), '400')
        self.assertIn('LC_WHILE', w_ct.get('testname'))

    def test_bug_fixes_regression(self):
        """Regression checks: allow_empty, invalid embedded_exclude, named regex, consecutive includes, unused prop, multipart &/%20."""
        root, _ = self.generate_with('allow_empty', {'error_texts': '', 'session_expired_texts': ''})
        err_asserts = [e for e in root.iter('ResponseAssertion') if 'エラー文字列検出' in e.get('testname')]
        # Only the per-row login error check remains; global error_texts (システムエラー / Internal Server Error) were cleared
        self.assertEqual(len(err_asserts), 1)
        err_strs = [s.text for s in err_asserts[0].findall(".//collectionProp[@name='Asserion.test_strings']/stringProp")]
        self.assertNotIn('システムエラー', err_strs)
        self.assertNotIn('Internal Server Error', err_strs)
        sess = next(e for e in root.iter('JSR223Assertion') if 'セッション切れ' in e.get('testname'))
        self.assertEqual(sess.findtext("stringProp[@name='parameters']").split('|')[2], '')

        bad_set = self.ws.path('input', 'bad_emb_settings.csv')
        bad_set.write_bytes(self.ws.path('input', 'scrn_definition_settings.csv').read_bytes())
        set_settings(bad_set, {'embedded_exclude': '*invalid'})
        code, out = self.ws.tool('generate', '-i', 'input/scrn_definition.csv', '-s', bad_set, '-o', 'out_bad_emb')
        self.assertEqual(code, 0, out)
        self.assertIn('[WARN]', out)
        self.assertIn('embedded_exclude', out)
        self.assertIn('正規表現', out)

        csv_path = self.ws.path('input', 'reg.csv')
        write_csv(csv_path, [
            ['No', '処理区分', 'コントローラ', '画面ID', '画面名', '操作', 'リクエスト名', '種別', 'メソッド', 'URL', '送信形式', '送信データ', '正規表現抽出', '期待ステータス'],
            ['1', '業務', '', 'SC01', '検索', '実行', '検索', '画面', 'GET', '/search', '', '', 'ITEM=(?<id>[0-9]+)', '200'],
            ['2', '業務', '', 'SC02', '添付', '送信', '添付', '画面', 'POST', '/upload', 'multipart', 'note=A&B\nupfile=@data/my%20file.txt', '', '200'],
            ['3', '業務', 'include:fragments/a.jmx', '', '', '', '', '', '', '', '', '', '', ''],
            ['4', '業務', 'include:fragments/b.jmx', '', '', '', '', '', '', '', '', '', '', ''],
        ])
        ctrl_path = self.ws.path('input', 'reg_controllers.csv')
        write_controllers(ctrl_path, [
            {'コントローラID': 'UNUSED_LC', 'コントローラ種別': 'loop', 'コントローラ名': '未使用', '設定値': '5', 'オプション': 'prop=UNUSED_PROP'},
        ])
        code, out = self.ws.tool('generate', '-i', csv_path, '-c', ctrl_path, '-s', 'input/scrn_definition_settings.csv', '-o', 'out_reg')
        self.assertEqual(code, 0, out)
        reg_root = ET.parse(str(self.ws.path('out_reg', 'scrn_test.jmx'))).getroot()
        self.assertNotIn('UNUSED_PROP', self.udv_map(reg_root))
        inc_paths = [e.findtext("stringProp[@name='IncludeController.includepath']") for e in reg_root.iter('IncludeController')]
        self.assertEqual(inc_paths, ['fragments/a.jmx', 'fragments/b.jmx'])
        rx = next(e for e in reg_root.iter('RegexExtractor') if e.findtext("stringProp[@name='RegexExtractor.refname']") == 'ITEM')
        self.assertEqual(rx.findtext("stringProp[@name='RegexExtractor.template']"), '$1$')
        up = next(e for e in reg_root.iter('HTTPSamplerProxy') if e.get('testname').endswith('添付'))
        args = {el.findtext("stringProp[@name='Argument.name']"): el.findtext("stringProp[@name='Argument.value']")
                for el in up.iter('elementProp') if el.get('elementType') == 'HTTPArgument'}
        self.assertEqual(args.get('note'), 'A&B')
        files = [el.findtext("stringProp[@name='File.path']") for el in up.iter('elementProp') if el.get('elementType') == 'HTTPFileArg']
        self.assertEqual(files, ['data/my%20file.txt'])


if __name__ == '__main__':
    unittest.main()
