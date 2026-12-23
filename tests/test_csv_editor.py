# -*- coding: utf-8 -*-
"""Check distribution reports with both named credentials and ordinary data."""
import json
import secrets
import stat
import unittest
import zipfile

from support import IS_WINDOWS, ROOT, Workspace, run_ps, sheet_rows, write_csv


@unittest.skipUnless(IS_WINDOWS, 'CSV editor requires Windows PowerShell 5.1 and Windows Forms')
class CsvEditorTest(unittest.TestCase):
    def test_distribution_protects_values_but_preserves_counts(self):
        ws = Workspace('csv')
        self.addCleanup(ws.cleanup)
        source = ws.path('sample.csv')
        book = ws.path('distribution.xlsx')
        report = ws.path('distribution.json')
        marker = secrets.token_hex(12)
        number = str(100000000 + secrets.randbelow(900000000))
        write_csv(source, [['PASSWORD', 'accessToken', '地域', '件数'],
                           [marker, number, '関東', '10'],
                           [marker, number, '関西', '20']])
        original = source.read_bytes()
        book.write_bytes(b'previous workbook')
        report.write_bytes(b'previous analysis')
        code, out = run_ps(ROOT / 'jmeter_csv_editor.ps1', '-Analyze', source,
                           '-OutPath', book, '-ReportJson', report, sta=True)
        self.assertEqual(code, 0, out)
        self.assertEqual(source.read_bytes(), original)
        data = report.read_text(encoding='utf-8-sig')
        with zipfile.ZipFile(book) as z:
            xml = ''.join(z.read(n).decode('utf-8') for n in z.namelist() if n.endswith('.xml'))
        for text in (out, data, xml):
            self.assertNotIn(marker, text)
            self.assertNotIn(number, text)
        self.assertIn('関東', xml)
        columns = json.loads(data)['files'][0]['columns']
        for column in columns[:2]:
            self.assertEqual(column['modeCount'], 2)
            self.assertEqual(column['topValues'][0]['count'], 2)
            self.assertIsNone(column['numMin'])
        self.assertEqual(columns[3]['numMean'], 15)

    def test_blank_column_does_not_lower_average_unique_rate(self):
        # A column with no values has no unique rate, so the average uses only the columns that have values.
        ws = Workspace('csvavg')
        self.addCleanup(ws.cleanup)
        source = ws.path('sample.csv')
        book = ws.path('distribution.xlsx')
        write_csv(source, [['ID', '区分', '未使用'], ['U1', 'A', ''], ['U2', 'A', '']])
        code, out = run_ps(ROOT / 'jmeter_csv_editor.ps1', '-Analyze', source, '-OutPath', book, sta=True)
        self.assertEqual(code, 0, out)
        # The target is one file, so the output does not mention subfolders.
        self.assertNotIn('サブフォルダ', out)
        rows = sheet_rows(book, 'サマリー')
        i, j = next((i, row.index('平均ユニーク率')) for i, row in enumerate(rows) if '平均ユニーク率' in row)
        self.assertAlmostEqual(rows[i + 1][j], 0.75)

    def test_zero_padded_codes_of_one_length_are_codes(self):
        # 0001-2000 and 001-999 are codes, not a mixture of numbers and text; 1-500 is a number.
        ws = Workspace('csvcode')
        self.addCleanup(ws.cleanup)
        source = ws.path('codes.csv')
        report = ws.path('codes.json')
        write_csv(source, [['CODE4', 'CODE3', 'QTY', 'MIXED']]
                  + [['%04d' % i, '%03d' % ((i - 1) % 999 + 1), i % 500 + 1, 'A%d' % i if i % 3 else i] for i in range(1, 2001)])
        code, out = run_ps(ROOT / 'jmeter_csv_editor.ps1', '-Analyze', source, '-OutPath', ws.path('codes.xlsx'),
                           '-ReportJson', report, sta=True)
        self.assertEqual(code, 0, out)
        columns = json.loads(report.read_text(encoding='utf-8-sig'))['files'][0]['columns']
        self.assertEqual([c['inferredType'] for c in columns], ['コード(0埋め)', 'コード(0埋め)', '数値(整数)', '混在(数値/文字)'])
        self.assertEqual([c['numMin'] for c in columns], [None, None, 1, None])

    def test_update_column_preserves_read_only_file(self):
        ws = Workspace('readonly')
        self.addCleanup(ws.cleanup)
        path = ws.path('source.csv')
        write_csv(path, [['id', 'name'], ['aa', 'bb']])
        original = path.read_bytes()
        path.chmod(stat.S_IREAD)
        self.addCleanup(path.chmod, stat.S_IWRITE)
        code, out = run_ps(ROOT / 'jmeter_csv_editor.ps1', '-UpdateColumn', path, '-Column', 'name',
                           '-Pattern', 'fixed', '-Values', 'NEW', '-NoBackup', sta=True)
        self.assertEqual(code, 3, out)
        self.assertEqual(path.read_bytes(), original)
        self.assertEqual(list(path.parent.glob('*.tmp')), [])

    def test_update_column_refuses_number_that_is_another_column_name(self):
        # -Column is a variable name or a 1-based column number; when the two readings point to different
        # columns, nothing is written (exit code 3). Same column, or only one reading, works as before.
        ws = Workspace('csvcol')
        self.addCleanup(ws.cleanup)
        cases = [(['2', 'name'], '2', 3, None),
                 (['id', '1'], '1', 3, None),
                 (['id', 'name'], '2', 0, 'aa,NEW'),
                 (['id', 'name'], 'name', 0, 'aa,NEW'),
                 (['1', 'name'], '1', 0, 'NEW,bb')]
        for i, (header, column, expected_code, expected_row) in enumerate(cases):
            with self.subTest(header=header, column=column):
                path = ws.path('col%d.csv' % i)
                write_csv(path, [header, ['aa', 'bb']])
                original = path.read_bytes()
                code, out = run_ps(ROOT / 'jmeter_csv_editor.ps1', '-UpdateColumn', path, '-Column', column,
                                   '-Pattern', 'fixed', '-Values', 'NEW', '-NoBackup', sta=True)
                self.assertEqual(code, expected_code, out)
                if expected_row is None:
                    self.assertEqual(path.read_bytes(), original)
                    self.assertIn('両方に当たります', out)
                else:
                    self.assertEqual(path.read_text(encoding='utf-8-sig').splitlines()[1], expected_row)
