# -*- coding: utf-8 -*-
"""Check distribution reports with both named credentials and ordinary data."""
import json
import secrets
import unittest
import zipfile

from support import ROOT, Workspace, run_ps, write_csv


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
