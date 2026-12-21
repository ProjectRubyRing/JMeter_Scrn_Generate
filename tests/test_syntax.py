# -*- coding: utf-8 -*-
"""Syntax and encoding checks of the scripts (Windows PowerShell 5.1 / cmd.exe)."""
import json
import os
import subprocess
import unittest

from support import IS_WINDOWS, ROOT, run_ps_command

PS1 = ['jmeter_scrn_tool.ps1', 'jmeter_report.ps1', 'jmeter_base64_decode.ps1', 'jmeter_csv_editor.ps1',
       'warmup/warmup.ps1', 'output/warmup/warmup.ps1']
BAT = ['jmeter_scrn_tool.bat', 'jmeter_report.bat', 'jmeter_base64_decode.bat', 'jmeter_csv_editor.bat',
       'warmup/warmup.bat', 'output/warmup/warmup.bat', 'output/scrn_test_gui.bat']


class SyntaxTest(unittest.TestCase):
    @unittest.skipUnless(IS_WINDOWS, 'Windows cmd.exe test')
    def test_batch_exit_code_ignores_inherited_errorlevel(self):
        # Invalid attempts exit before warmup reads local request files or contacts any target.
        for args, expected in [(['jmeter_csv_editor.bat', '-Help'], 0),
                               ([r'warmup\warmup.bat', '-MaxAttempts', '0'], 2),
                               ([r'warmup\warmup.bat', '-MaxAttempts', 'abc'], 2),
                               ([r'warmup\warmup.bat', '-IntervalSec', '1.5'], 2)]:
            with self.subTest(args=args):
                p = subprocess.run(['cmd', '/d', '/c', *args], cwd=ROOT, capture_output=True,
                                   timeout=60, env=dict(os.environ, ERRORLEVEL='71'))
                self.assertEqual(p.returncode, expected, p.stderr)

    def test_ps1_parse_with_powershell_51(self):
        paths = [str(ROOT / p) for p in PS1 if (ROOT / p).is_file()]
        self.assertGreaterEqual(len(paths), 4)
        script = ('$r = @{}; foreach ($p in @(' + ','.join("'" + p.replace("'", "''") + "'" for p in paths) + ')) {'
                  ' $e = $null; [void][System.Management.Automation.Language.Parser]::ParseFile($p, [ref]$null, [ref]$e);'
                  ' $r[$p] = @($e | ForEach-Object { $_.Message + " (line " + $_.Extent.StartLineNumber + ")" }) };'
                  ' $r | ConvertTo-Json -Depth 3 -Compress')
        code, out = run_ps_command(script)
        self.assertEqual(code, 0, out)
        result = json.loads(out.strip().splitlines()[-1])
        for p, errors in result.items():
            self.assertFalse(errors, p + ': ' + str(errors))

    def test_ps1_with_japanese_has_bom(self):
        # Windows PowerShell 5.1 reads a BOM-less script as ANSI (CP932): Japanese text needs the UTF-8 BOM
        for p in ['jmeter_scrn_tool.ps1', 'jmeter_report.ps1', 'jmeter_csv_editor.ps1']:
            data = (ROOT / p).read_bytes()
            self.assertTrue(data.startswith(b'\xef\xbb\xbf'), p)

    def test_decode_script_is_ascii_only(self):
        data = (ROOT / 'jmeter_base64_decode.ps1').read_bytes()
        self.assertTrue(all(b < 128 for b in data), 'non-ASCII byte in jmeter_base64_decode.ps1')

    def test_bat_files_are_ascii_crlf(self):
        for p in BAT:
            f = ROOT / p
            if not f.is_file():
                continue
            data = f.read_bytes()
            self.assertTrue(all(b < 128 for b in data), p + ': non-ASCII byte')
            self.assertNotIn(b'\n', data.replace(b'\r\n', b''), p + ': LF without CR')

    def test_no_api_named_files(self):
        names = [str(p.relative_to(ROOT)) for p in ROOT.rglob('*') if p.is_file() and 'tests' not in p.parts]
        self.assertFalse([n for n in names if 'api' in n.lower().replace('\\', '/').split('/')[-1]], names)


if __name__ == '__main__':
    unittest.main()
