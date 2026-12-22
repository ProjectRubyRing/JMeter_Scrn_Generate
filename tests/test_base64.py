# -*- coding: utf-8 -*-
"""Usage guide (manual) and its Base64 text, and jmeter_base64_decode.ps1."""
import base64
import shutil
import unittest

from support import DECODE, ROOT, Workspace, run_ps, sheet_rows, xlsx_sheets, xlsx_text


class Base64Test(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.ws = Workspace('b64')
        code, out = cls.ws.tool('manual', '-OutDir', 'docs')
        assert code == 0, out
        cls.xlsx = cls.ws.path('docs', 'JMeter_Scrn_Usage_Guide.xlsx')
        cls.b64 = cls.ws.path('docs', 'JMeter_Scrn_Usage_Guide_base64.txt')
        cls.ctrl_xlsx = cls.ws.path('docs', 'JMeter_Manual_Controller_Guide.xlsx')
        cls.ctrl_b64 = cls.ws.path('docs', 'JMeter_Manual_Controller_Guide_base64.txt')

    @classmethod
    def tearDownClass(cls):
        cls.ws.cleanup()

    def test_manual_sheets(self):
        sheets = xlsx_sheets(self.xlsx)
        self.assertEqual(sheets[0], '表紙')
        self.assertEqual(len(sheets), 19)
        self.assertIn('8.GUIでの実行', sheets)
        self.assertIn('16.Base64からの復元', sheets)
        self.assertIn('17.ロジックコントローラ', sheets)

    def test_async_dom_in_both_guides(self):
        for book, chapter in [(self.xlsx, '18.非同期DOMと後続GET'), (self.ctrl_xlsx, '11.非同期DOMと後続GET')]:
            with self.subTest(book=book.name):
                text = '\n'.join(cell for row in sheet_rows(book, chapter) for cell in row)
                for example in ['!TICKET=#slot@data-ticket', '!ITEM_ID=$.item.id', '!LABEL=$.item.label',
                                'key=ITEM-${ITEM_ID}&label=${LABEL}', 'NOT_FOUND', 'URLDecoder.decode',
                                'req:while:', 'Selenium', 'デバッグサンプラー']:
                    self.assertIn(example, text)
                self.assertNotIn('@@', text)

    def test_manual_base64_is_identical_one_line(self):
        data = self.b64.read_bytes()
        self.assertNotIn(b'\n', data)
        self.assertEqual(base64.b64decode(data), self.xlsx.read_bytes())

    def test_controller_guide_sheets_content_and_base64(self):
        expected_sheets = [
            '表紙',
            '1.全体像と使い分け',
            '2.事前準備とバックアップ',
            '3.GUI基本操作_追加と移動',
            '4.コントローラ別設定カタログ',
            '5.実践レシピ_ループと反復',
            '6.実践レシピ_条件分岐と比率',
            '7.自動生成要素との共存と注意点',
            '8.XML直接編集リファレンス',
            '9.動作確認とトラブル対処',
            '10.definition反映とBase64復元',
            '11.非同期DOMと後続GET',
        ]
        self.assertTrue(self.ctrl_xlsx.is_file() and self.ctrl_b64.is_file())
        self.assertEqual(xlsx_sheets(self.ctrl_xlsx), expected_sheets)
        data = self.ctrl_b64.read_bytes()
        self.assertNotIn(b'\n', data)
        self.assertNotIn(b'\r', data)
        self.assertEqual(base64.b64decode(data), self.ctrl_xlsx.read_bytes())
        text = xlsx_text(self.ctrl_xlsx)
        for token in ['LoopController', 'IfController', 'WhileController', 'ForeachController',
                      'ThroughputController', 'SwitchController', 'RandomController', 'InterleaveControl',
                      'RunTime', 'CriticalSectionController', 'IncludeController', 'TransactionController',
                      'JMeter_Manual_Controller_Guide_base64.txt', 'jmeter_base64_decode']:
            self.assertIn(token, text)
        for marker in ['@@', '@CONTROLLER_COLUMNS_TABLE@', '<!-- cols:', '<!-- summary:']:
            self.assertNotIn(marker, text)

    def test_controller_guide_subcommand_standalone(self):
        self.ws.path('ctrl_only').mkdir()
        self.ws.path('ctrl_only', 'JMeter_Manual_Controller_Guide.xlsx').write_bytes(b'old')
        code, out = self.ws.tool('controller-guide', '-OutDir', 'ctrl_only')
        self.assertEqual(code, 0, out)
        x = self.ws.path('ctrl_only', 'JMeter_Manual_Controller_Guide.xlsx')
        b = self.ws.path('ctrl_only', 'JMeter_Manual_Controller_Guide_base64.txt')
        self.assertTrue(x.is_file() and b.is_file())
        self.assertEqual(base64.b64decode(b.read_bytes()), x.read_bytes())
        restored = self.ws.path('ctrl_only', 'decoded.xlsx')
        code, out = run_ps(DECODE, str(b), '-OutFile', str(restored))
        self.assertEqual(code, 0, out)
        self.assertEqual(restored.read_bytes(), x.read_bytes())

    def test_committed_docs_base64_are_identical(self):
        for stem in ['docs/JMeter_Scrn_Usage_Guide', 'docs/JMeter_Manual_Controller_Guide',
                     'docs/JMeter_Report_Metrics_Guide', 'input/scrn_definition']:
            x = ROOT / (stem + '.xlsx')
            b = ROOT / (stem + '_base64.txt')
            self.assertTrue(x.is_file() and b.is_file(), stem)
            data = b.read_bytes()
            self.assertNotIn(b'\n', data.strip(), stem)
            self.assertEqual(base64.b64decode(data.strip()), x.read_bytes(), stem)

    def test_decode_file_and_folder(self):
        work = self.ws.path('dec')
        (work / 'docs').mkdir(parents=True)
        shutil.copy(str(self.b64), str(work / 'docs'))
        code, out = run_ps(DECODE, str(work / 'docs' / self.b64.name), '-OutFile', str(work / 'one.xlsx'))
        self.assertEqual(code, 0, out)
        self.assertEqual((work / 'one.xlsx').read_bytes(), self.xlsx.read_bytes())
        # folder: the name comes from "<name>_base64.txt" and the extension from the content
        code, out = run_ps(DECODE, str(work / 'docs'), '-OutDir', str(work / 'restored'))
        self.assertEqual(code, 0, out)
        self.assertEqual((work / 'restored' / 'JMeter_Scrn_Usage_Guide.xlsx').read_bytes(), self.xlsx.read_bytes())
        # existing files are kept without -Force
        code, out = run_ps(DECODE, str(work / 'docs'), '-OutDir', str(work / 'restored'))
        self.assertEqual(code, 0, out)
        self.assertIn('[SKIP]', out)

    def test_force_only_replaces_an_output_file(self):
        work = self.ws.path('force')
        work.mkdir()
        src = work / self.b64.name
        src.write_bytes(self.b64.read_bytes())
        folder = work / 'empty'
        folder.mkdir()
        for invalid in (folder, src):
            code, out = run_ps(DECODE, src, '-OutFile', invalid, '-Force')
            self.assertEqual(code, 1, out)
            self.assertTrue(folder.is_dir())
            self.assertEqual(src.read_bytes(), self.b64.read_bytes())
        target = work / 'restored.xlsx'
        target.write_bytes(b'old')
        code, out = run_ps(DECODE, src, '-OutFile', target, '-Force')
        self.assertEqual(code, 0, out)
        self.assertEqual(target.read_bytes(), self.xlsx.read_bytes())

    def test_decode_default_folders_next_to_script(self):
        work = self.ws.path('dec_default')
        (work / 'docs').mkdir(parents=True)
        shutil.copy(str(DECODE), str(work))
        shutil.copy(str(self.b64), str(work / 'docs'))
        code, out = run_ps(work / DECODE.name)
        self.assertEqual(code, 0, out)
        self.assertEqual((work / 'docs' / 'JMeter_Scrn_Usage_Guide.xlsx').read_bytes(), self.xlsx.read_bytes())

    def test_decode_rejects_broken_text(self):
        work = self.ws.path('dec_bad')
        work.mkdir()
        text = self.b64.read_text(encoding='ascii')
        (work / 'cut_base64.txt').write_text(text[:4000], encoding='ascii')       # length is a multiple of 4: broken ZIP
        (work / 'odd_base64.txt').write_text(text[:4001], encoding='ascii')       # impossible length
        (work / 'bad_base64.txt').write_text('UEsDBBQ*AAgI', encoding='ascii')    # invalid character
        for name in ['cut_base64.txt', 'odd_base64.txt', 'bad_base64.txt']:
            code, out = run_ps(DECODE, str(work / name), '-OutFile', str(work / (name + '.xlsx')))
            self.assertEqual(code, 1, name + ': ' + out)
            self.assertFalse((work / (name + '.xlsx')).exists(), name)

    def test_unreadable_file_does_not_stop_the_others(self):
        work = self.ws.path('unreadable')
        work.mkdir()
        shutil.copyfile(self.b64, work / 'b_base64.txt')
        # a link whose target is gone is listed in the folder but cannot be read
        try:
            (work / 'a_base64.txt').symlink_to(work / 'missing.txt')
        except OSError as ex:
            self.skipTest('symbolic links are not available: %s' % ex)
        code, out = run_ps(DECODE, str(work))
        self.assertEqual(code, 1, out)
        self.assertIn('a_base64.txt', out)
        self.assertEqual((work / 'b.xlsx').read_bytes(), self.xlsx.read_bytes())

    def test_invalid_padding_cannot_overwrite_existing_file(self):
        work = self.ws.path('padding')
        work.mkdir()
        source = work / 'value_base64.txt'
        target = work / 'value.bin'
        target.write_bytes(b'original')
        for text in ('====', 'YWJj=', 'YQ===', 'Y=Q='):
            with self.subTest(text=text):
                source.write_text(text, encoding='ascii')
                code, out = run_ps(DECODE, source, '-OutFile', target, '-Force')
                self.assertEqual(code, 1, out)
                self.assertEqual(target.read_bytes(), b'original')
        for text in ('YQ', 'YQ==', 'YWI=', 'YWJj', '-_8'):
            with self.subTest(text=text):
                source.write_text(text, encoding='ascii')
                code, out = run_ps(DECODE, source, '-OutFile', target, '-Force')
                self.assertEqual(code, 0, out)
                self.assertEqual(target.read_bytes(), base64.urlsafe_b64decode(text + '=='))

    def test_decode_accepts_line_breaks_and_bom(self):
        work = self.ws.path('dec_wrap')
        work.mkdir()
        text = self.b64.read_text(encoding='ascii')
        wrapped = '\r\n'.join(text[i:i + 76] for i in range(0, len(text), 76))
        (work / 'wrapped_base64.txt').write_bytes(b'\xef\xbb\xbf' + wrapped.encode('ascii') + b'\r\n')
        code, out = run_ps(DECODE, str(work / 'wrapped_base64.txt'))
        self.assertEqual(code, 0, out)
        self.assertEqual((work / 'wrapped.xlsx').read_bytes(), self.xlsx.read_bytes())


if __name__ == '__main__':
    unittest.main()
