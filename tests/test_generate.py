# -*- coding: utf-8 -*-
"""init / generate / gui -DryRun of jmeter_scrn_tool (no JMeter needed)."""
import base64
import unittest
import xml.etree.ElementTree as ET

from support import Workspace, add_rows_before, jmx_elements, set_elements, set_settings, xlsx_sheets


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
                     'scrn_definition_settings.csv', 'scrn_definition_elements.csv']:
            self.assertTrue(self.ws.path('input', name).is_file(), name)
        self.assertEqual(xlsx_sheets(self.ws.path('input', 'scrn_definition.xlsx')), ['画面一覧', '設定', '差し込み要素', '記入方法'])

    def test_template_base64_is_identical(self):
        b64 = self.ws.path('input', 'scrn_definition_base64.txt').read_bytes()
        self.assertNotIn(b'\n', b64.strip())
        self.assertEqual(base64.b64decode(b64.strip()), self.ws.path('input', 'scrn_definition.xlsx').read_bytes())

    def test_init_does_not_overwrite(self):
        code, out = self.ws.tool('init')
        self.assertEqual(code, 0, out)
        self.assertNotIn('作成しました: input\\scrn_definition.xlsx', out)

    def test_generate_from_xlsx_and_csv_are_same(self):
        code, out = self.ws.tool('generate', '-i', 'input\\scrn_definition.xlsx', '-o', 'out_x')
        self.assertEqual(code, 0, out)
        code, out = self.ws.tool('generate', '-i', 'input\\scrn_definition.csv', '-o', 'out_c')
        self.assertEqual(code, 0, out)
        a = jmx_elements(self.ws.path('out_x', 'scrn_test.jmx'))
        b = jmx_elements(self.ws.path('out_c', 'scrn_test.jmx'))
        self.assertEqual(a, b)
        for name in ['scrn_test_gui.bat', 'scrn_test_gui_guide.txt', 'data/users.csv', 'warmup/warmup.bat',
                     'warmup/warmup.ps1', 'warmup/scrn_test_targets.txt']:
            self.assertTrue(self.ws.path('out_x', name).is_file(), name)
        for name in ['scrn_test_gui.bat', 'warmup/warmup.bat']:
            self.assertIn(b'set "ERRORLEVEL="', self.ws.path('out_x', name).read_bytes())

    def test_generated_structure(self):
        code, out = self.ws.tool('generate', '-i', 'input\\scrn_definition.xlsx', '-o', 'out_s')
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

    def test_required_element_off_warns_and_is_removed(self):
        elements = self.ws.path('input', 'el_off.csv')
        elements.write_bytes(self.ws.path('input', 'scrn_definition_elements.csv').read_bytes())
        set_elements(elements, {'cookie_manager': ('', 'OFF'), 'cache_manager': ('', 'DISABLE'), 'embedded_resources': ('', 'OFF'),
                                'debug_sampler': ('', 'ON')})
        code, out = self.ws.tool('generate', '-i', 'input\\scrn_definition.xlsx', '-e', 'input\\el_off.csv', '-o', 'out_off')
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
        code, out = self.ws.tool('generate', '-i', 'input\\scrn_definition.xlsx', '-e', 'input\\el_cls.csv', '-o', 'out_cls')
        self.assertEqual(code, 0, out)
        names = [n for t, n, e in jmx_elements(self.ws.path('out_cls', 'scrn_test.jmx')) if t == 'CacheManager']
        self.assertTrue(names and names[0].startswith('[必須]'), names)

    def test_login_once(self):
        settings = self.ws.path('input', 'once_settings.csv')
        settings.write_bytes(self.ws.path('input', 'scrn_definition_settings.csv').read_bytes())
        set_settings(settings, {'login_mode': 'once'})
        code, out = self.ws.tool('generate', '-i', 'input\\scrn_definition.csv', '-s', 'input\\once_settings.csv', '-o', 'out_once')
        self.assertEqual(code, 0, out)
        els = jmx_elements(self.ws.path('out_once', 'scrn_test.jmx'))
        self.assertIn('IfController', {t for t, n, e in els})
        # the logout screen operation is placed under a disabled Simple Controller (not executed in once mode)
        disabled = [i for i, (t, n, e) in enumerate(els) if t == 'GenericController' and e == 'false']
        self.assertEqual(len(disabled), 1, els)
        following = [n for t, n, e in els[disabled[0] + 1:] if t == 'TransactionController']
        self.assertTrue(following and 'ログアウト' in following[0], following)

    def test_multipart_file_attachment(self):
        csv_path = self.ws.path('input', 'upload.csv')
        csv_path.write_bytes(self.ws.path('input', 'scrn_definition.csv').read_bytes())
        add_rows_before(csv_path, '/logout', [
            {'No': '10', '画面ID': 'SC09', '画面名': 'アップロード', '操作': '送信', 'メソッド': 'POST', 'URL': '/upload',
             '送信形式': 'multipart', '送信データ': 'comment=テスト\nupfile=@data/sample.pdf\nimg=@C:\\work\\a.bin;type=image/png'}])
        (self.ws.path('input', 'upload_settings.csv')).write_bytes(self.ws.path('input', 'scrn_definition_settings.csv').read_bytes())
        (self.ws.path('input', 'upload_elements.csv')).write_bytes(self.ws.path('input', 'scrn_definition_elements.csv').read_bytes())
        code, out = self.ws.tool('generate', '-i', 'input\\upload.csv', '-o', 'out_up')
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

    def test_gui_dry_run(self):
        code, out = self.ws.tool('generate', '-i', 'input\\scrn_definition.xlsx', '-o', 'out_g')
        self.assertEqual(code, 0, out)
        code, out = self.ws.tool('gui', '-t', 'out_g\\scrn_test.jmx', '-Prop', 'THREADS=1,LOOPS=1', '-DryRun')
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
        code, out = self.ws.tool('generate', '-i', 'input\\empty.csv', '-o', 'out_e')
        self.assertEqual(code, 1, out)
        self.assertIn('有効な画面の定義が 1 行もありません', out)


if __name__ == '__main__':
    unittest.main()
