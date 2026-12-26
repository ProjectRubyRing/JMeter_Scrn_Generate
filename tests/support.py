# -*- coding: utf-8 -*-
"""Helpers for the tests of jmeter_scrn_tool / jmeter_report / jmeter_base64_decode (Windows 11)."""
import csv
import io
import json
import os
import re
import shutil
import socket
import subprocess
import sys
import tempfile
import time
import urllib.request
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
TESTS = Path(__file__).resolve().parent
TOOL = ROOT / 'jmeter_scrn_tool.ps1'
REPORT = ROOT / 'jmeter_report.ps1'
DECODE = ROOT / 'jmeter_base64_decode.ps1'
IS_WINDOWS = os.name == 'nt'
# This variable stops cmd.exe from finding a .bat in the current folder; the tests start them by name.
os.environ.pop('NoDefaultCurrentDirectoryInExePath', None)
POWERSHELL = (os.environ.get('POWERSHELL_BIN')
              or (shutil.which('powershell.exe') if IS_WINDOWS else None)
              or shutil.which('pwsh')
              or 'powershell.exe')


def decode_output(data):
    """Windows PowerShell 5.1 writes redirected console output in the OEM code page (CP932 on Japanese Windows)."""
    if not data:
        return ''
    for enc in ('utf-8', 'cp932'):
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            pass
    return data.decode('cp932', errors='replace')


def run_ps(script, *args, cwd=None, timeout=600, sta=False):
    """Runs a .ps1 with Windows PowerShell 5.1 (or pwsh on POSIX). Returns (exit code, stdout + stderr)."""
    cmd = [POWERSHELL, '-NoLogo', '-NoProfile', '-NonInteractive']
    if IS_WINDOWS:
        cmd += ['-ExecutionPolicy', 'Bypass']
        if sta:
            cmd.append('-STA')
    cmd += ['-File', str(script)] + [str(a) for a in args]
    p = subprocess.run(cmd, cwd=str(cwd) if cwd else None, capture_output=True, timeout=timeout)
    return p.returncode, decode_output(p.stdout) + decode_output(p.stderr)


def run_ps_command(command, timeout=300):
    p = subprocess.run([POWERSHELL, '-NoLogo', '-NoProfile', '-NonInteractive', '-Command', command],
                       capture_output=True, timeout=timeout)
    return p.returncode, decode_output(p.stdout) + decode_output(p.stderr)


def find_jmeter():
    """bin\\jmeter.bat (or bin/jmeter on POSIX) of JMeter 5.6.3, or None."""
    cands = []
    if os.environ.get('JMETER_HOME'):
        cands.append(Path(os.environ['JMETER_HOME']))
    for d in (r'C:\tools\apache-jmeter-5.6.3', r'C:\apache-jmeter-5.6.3', r'C:\jmeter\apache-jmeter-5.6.3',
              r'D:\apache-jmeter-5.6.3', str(Path.home() / 'apache-jmeter-5.6.3')):
        cands.append(Path(d))
    exe = 'jmeter.bat' if IS_WINDOWS else 'jmeter'
    for c in cands:
        if (c / 'bin' / exe).is_file():
            return c / 'bin' / exe
    return None


def free_port():
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(('127.0.0.1', 0))
        return s.getsockname()[1]


class MockWebApp:
    """tests/mock_webapp.py in a child process (context manager)."""

    def __init__(self, max_req=0):
        self.port = free_port()
        self.max_req = max_req
        self.proc = None

    def __enter__(self):
        args = [sys.executable, '-X', 'utf8', str(TESTS / 'mock_webapp.py'), str(self.port)]
        if self.max_req:
            args.append(str(self.max_req))
        self.proc = subprocess.Popen(args, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        deadline = time.time() + 20
        while time.time() < deadline:
            try:
                with urllib.request.urlopen(self.url('/login'), timeout=2) as r:
                    if r.status == 200:
                        return self
            except OSError:
                time.sleep(0.2)
        self.__exit__(None, None, None)
        raise RuntimeError('mock web app did not start')

    def __exit__(self, *exc):
        if self.proc:
            self.proc.kill()
            self.proc.wait(timeout=10)
            self.proc = None

    def url(self, path=''):
        return 'http://127.0.0.1:%d%s' % (self.port, path)

    def stats(self):
        with urllib.request.urlopen(self.url('/__stats'), timeout=5) as r:
            return json.loads(r.read().decode('utf-8'))


def read_csv(path):
    return list(csv.reader(io.StringIO(Path(path).read_text(encoding='utf-8-sig'))))


def write_csv(path, rows):
    buf = io.StringIO()
    csv.writer(buf, lineterminator='\r\n').writerows(rows)
    Path(path).write_text(buf.getvalue(), encoding='utf-8-sig', newline='')


def set_settings(path, values):
    """Sets values of the settings CSV (column 3 = 設定値) by key."""
    rows = read_csv(path)
    seen = set()
    for r in rows:
        if r and r[0] in values:
            r[2] = values[r[0]]
            seen.add(r[0])
    missing = set(values) - seen
    if missing:
        raise KeyError('settings not found: %s' % ', '.join(sorted(missing)))
    write_csv(path, rows)


def set_elements(path, values):
    """values: key -> (区分, 差し込み) for the elements CSV."""
    rows = read_csv(path)
    head = rows[0]
    i_key = next(i for i, h in enumerate(head) if h == '要素キー')
    i_cls = next(i for i, h in enumerate(head) if h == '区分')
    i_mode = next(i for i, h in enumerate(head) if h == '差し込み')
    seen = set()
    for r in rows[1:]:
        if len(r) > i_key and r[i_key] in values:
            cls, mode = values[r[i_key]]
            if cls:
                r[i_cls] = cls
            if mode:
                r[i_mode] = mode
            seen.add(r[i_key])
    missing = set(values) - seen
    if missing:
        raise KeyError('elements not found: %s' % ', '.join(sorted(missing)))
    write_csv(path, rows)


def add_rows_before(path, url_before, new_rows):
    """Inserts rows (dict: column header -> value) into the screen list CSV before the row whose URL is url_before."""
    rows = read_csv(path)
    head = rows[0]
    idx = {h: i for i, h in enumerate(head)}
    pos = next(i for i, r in enumerate(rows) if len(r) > idx['URL'] and r[idx['URL']] == url_before)
    made = []
    for d in new_rows:
        r = [''] * len(head)
        for k, v in d.items():
            r[idx[k]] = v
        made.append(r)
    rows[pos:pos] = made
    write_csv(path, rows)


def write_controllers(path, rows):
    """Writes a controllers CSV from dicts keyed by Japanese column headers."""
    head = ['No', '有効', 'コントローラID', '親コントローラID', 'コントローラ種別', 'コントローラ名', '設定値', 'オプション', '適用単位', '備考']
    out = [head]
    for i, d in enumerate(rows, 1):
        r = [str(d.get('No', i)), str(d.get('有効', 'Y')), str(d.get('コントローラID', '')),
             str(d.get('親コントローラID', '')), str(d.get('コントローラ種別', '')), str(d.get('コントローラ名', '')),
             str(d.get('設定値', '')), str(d.get('オプション', '')), str(d.get('適用単位', '')), str(d.get('備考', ''))]
        out.append(r)
    write_csv(path, out)


def update_rows(path, match_col, match_val, updates):
    """Updates rows in a CSV where match_col == match_val. Returns number of updated rows."""
    rows = read_csv(path)
    head = rows[0]
    idx = {h: i for i, h in enumerate(head)}
    cnt = 0
    for r in rows[1:]:
        if len(r) > idx[match_col] and r[idx[match_col]] == match_val:
            for k, v in updates.items():
                r[idx[k]] = v
            cnt += 1
    write_csv(path, rows)
    return cnt


def jmx_elements(path):
    """[(tag, testname, enabled)] of the JMX in document order."""
    root = ET.parse(str(path)).getroot()
    out = []
    for el in root.iter():
        if el.get('testname') is not None:
            out.append((el.tag, el.get('testname'), el.get('enabled', 'true')))
    return out


def xlsx_sheets(path):
    with zipfile.ZipFile(str(path)) as z:
        wb = z.read('xl/workbook.xml').decode('utf-8')
    return re.findall(r'<(?:\w+:)?sheet [^>]*name="([^"]+)"', wb)


def sheet_rows(path, sheet):
    """Rows of one sheet as lists of the filled cells (numbers as float)."""
    index = xlsx_sheets(path).index(sheet) + 1
    with zipfile.ZipFile(path) as book:
        strings = [''.join(s.itertext()) for s in ET.fromstring(book.read('xl/sharedStrings.xml'))]
        root = ET.fromstring(book.read(f'xl/worksheets/sheet{index}.xml'))
    rows = []
    for row in root.findall('.//{*}row'):
        values = []
        for cell in row.findall('{*}c'):
            t = cell.get('t')
            if t == 'inlineStr':
                values.append(''.join(cell.itertext()))
                continue
            value = cell.findtext('{*}v')
            if value is not None:
                values.append(strings[int(value)] if t == 's' else float(value))
        if values:
            rows.append(values)
    return rows


def col_letter(col_1based):
    n = int(col_1based)
    out = ''
    while n > 0:
        n, rem = divmod(n - 1, 26)
        out = chr(65 + rem) + out
    return out


def col_index(ref):
    m = re.match(r'^([A-Z]+)', ref)
    n = 0
    for ch in m.group(1):
        n = n * 26 + (ord(ch) - 64)
    return n


def edit_xlsx_cells(src, dst, updates_by_sheet):
    """Copies an xlsx and replaces/adds cells (sheet_name -> {(row_1based, col_1based): str}) as inlineStr."""
    NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    ET.register_namespace('', NS)
    sheets = xlsx_sheets(src)
    targets = {f'xl/worksheets/sheet{sheets.index(name) + 1}.xml': cells for name, cells in updates_by_sheet.items()}
    with zipfile.ZipFile(str(src), 'r') as zin, zipfile.ZipFile(str(dst), 'w', compression=zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            raw = zin.read(item.filename)
            if item.filename not in targets:
                zout.writestr(item, raw)
                continue
            root = ET.fromstring(raw)
            sd = root.find(f'{{{NS}}}sheetData')
            row_map = {int(r.get('r')): r for r in sd.findall(f'{{{NS}}}row')}
            by_row = {}
            for (rn, cn), val in targets[item.filename].items():
                by_row.setdefault(int(rn), {})[int(cn)] = '' if val is None else str(val)
            for rn in sorted(by_row):
                row_el = row_map.get(rn)
                if row_el is None:
                    row_el = ET.Element(f'{{{NS}}}row', {'r': str(rn)})
                    ins = 0
                    for idx, existing in enumerate(list(sd)):
                        if int(existing.get('r', '0')) < rn:
                            ins = idx + 1
                    sd.insert(ins, row_el)
                    row_map[rn] = row_el
                cell_map = {col_index(c.get('r')): c for c in row_el.findall(f'{{{NS}}}c')}
                for cn, val in sorted(by_row[rn].items()):
                    ref = f'{col_letter(cn)}{rn}'
                    c_el = cell_map.get(cn)
                    if c_el is None:
                        c_el = ET.Element(f'{{{NS}}}c', {'r': ref})
                        ins = 0
                        for idx, existing in enumerate(list(row_el)):
                            if col_index(existing.get('r', 'A1')) < cn:
                                ins = idx + 1
                        row_el.insert(ins, c_el)
                    else:
                        for child in list(c_el):
                            c_el.remove(child)
                    c_el.set('t', 'inlineStr')
                    is_el = ET.SubElement(c_el, f'{{{NS}}}is')
                    t_el = ET.SubElement(is_el, f'{{{NS}}}t')
                    t_el.text = val
            zout.writestr(item, ET.tostring(root, encoding='utf-8', xml_declaration=True))


def xlsx_text(path):
    """All cell strings of an xlsx (shared strings and inline strings)."""
    with zipfile.ZipFile(str(path)) as z:
        parts = []
        for n in z.namelist():
            if n == 'xl/sharedStrings.xml' or n.startswith('xl/worksheets/sheet'):
                parts.append(z.read(n).decode('utf-8', errors='replace'))
    text = '\n'.join(re.findall(r'<(?:\w+:)?t[^>]*>([^<]*)</(?:\w+:)?t>', '\n'.join(parts)))
    return re.sub(r'&#(\d+);', lambda m: chr(int(m.group(1))), text).replace('&lt;', '<').replace('&gt;', '>').replace('&amp;', '&')


def newest_result_dir(output_dir, prefix=''):
    """The newest results\\<JMX name>_<yyyyMMdd_HHmmss> folder (optionally of one JMX: prefix = 'scrn_test_')."""
    base = Path(output_dir) / 'results'
    if not base.is_dir():
        return None
    dirs = sorted((p for p in base.iterdir() if p.is_dir() and p.name.startswith(prefix)), key=lambda p: p.name[-15:])
    return dirs[-1] if dirs else None


def read_run_info(result_dir):
    info = {}
    for line in (Path(result_dir) / 'run_info.txt').read_text(encoding='utf-8-sig').splitlines():
        if '=' in line and not line.startswith('#'):
            k, _, v = line.partition('=')
            info[k.strip()] = v.strip()
    return info


def run_jmeter(jmeter_bat, jmx, *props, timeout=300):
    """Runs the JMX with JMeter in CLI mode (-n) in the folder of the JMX. Returns (exit code, output)."""
    jmx = Path(jmx)
    prefix = ['cmd', '/c', str(jmeter_bat)] if IS_WINDOWS else [str(jmeter_bat)]
    args = prefix + ['-n', '-t', jmx.name, '-j', 'test_run.log'] + ['-J' + p for p in props]
    p = subprocess.run(args, cwd=str(jmx.parent), capture_output=True, timeout=timeout)
    return p.returncode, decode_output(p.stdout) + decode_output(p.stderr)


class Workspace:
    """A temporary folder where the tool runs (input / output are created there)."""

    def __init__(self, name):
        self.dir = Path(tempfile.mkdtemp(prefix='scrn_' + name + '_'))

    def tool(self, *args, timeout=600):
        return run_ps(TOOL, *args, cwd=self.dir, timeout=timeout)

    def path(self, *parts):
        return self.dir.joinpath(*parts)

    def cleanup(self):
        shutil.rmtree(str(self.dir), ignore_errors=True)
