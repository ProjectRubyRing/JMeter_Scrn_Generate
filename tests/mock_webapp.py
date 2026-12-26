# -*- coding: utf-8 -*-
"""Mock web application for the tests of jmeter_scrn_tool.

login (CSRF hidden + meta, session rotation) / menu / Ajax (/api/notice) / search (POST + CSRF) /
detail / upload (multipart + CSRF) / logout / error page / static resources (ETag, Cache-Control) /
/__stats (counters as JSON).

Usage: python mock_webapp.py PORT [MAX_REQ]
  MAX_REQ > 0 expires a logged-in session after MAX_REQ requests (session-timeout simulation).
"""
import json
import secrets
import sys
import threading
import time
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlsplit, parse_qs

SESSIONS = {}
LOCK = threading.Lock()
STATS = {}
MAX_REQ = int(sys.argv[2]) if len(sys.argv) > 2 else 0


def stat(key, n=1):
    with LOCK:
        STATS[key] = STATS.get(key, 0) + n


PNG = bytes.fromhex('89504e470d0a1a0a0000000d4948445200000001000000010806000000'
                    '1f15c4890000000d49444154789c6360000002000154a24f5d0000000049454e44ae426082')


def page(title, body, token=None, extra_head=''):
    meta = '<meta name="_csrf" content="%s">' % token if token else ''
    return ('<!DOCTYPE html><html><head><meta charset="UTF-8"><title>%s</title>%s'
            '<link rel="stylesheet" href="/static/app.css"><script src="/static/app.js"></script>%s</head>'
            '<body><img src="/static/logo.png" alt="logo"><h1>%s</h1>%s</body></html>') % (title, meta, extra_head, title, body)


class H(BaseHTTPRequestHandler):
    protocol_version = 'HTTP/1.1'

    def log_message(self, *a):
        pass

    def session(self):
        ck = self.headers.get('Cookie', '')
        sid = None
        for part in ck.split(';'):
            k, _, v = part.strip().partition('=')
            if k == 'JSESSIONID':
                sid = v
        with LOCK:
            return sid, SESSIONS.get(sid)

    def send(self, code, body=b'', ctype='text/html; charset=UTF-8', headers=None):
        if isinstance(body, str):
            body = body.encode('utf-8')
        self.send_response(code)
        self.send_header('Content-Type', ctype)
        self.send_header('Content-Length', str(len(body)))
        for k, v in (headers or []):
            self.send_header(k, v)
        self.end_headers()
        if self.command != 'HEAD':
            self.wfile.write(body)

    def redirect(self, loc, headers=None):
        h = [('Location', loc)] + (headers or [])
        self.send(302, '', headers=h)

    def new_session(self):
        sid = secrets.token_hex(8)
        s = {'user': None, 'csrf': secrets.token_hex(6), 'n': 0}
        with LOCK:
            SESSIONS[sid] = s
        stat('sessions_created')
        return sid, s

    def form(self):
        n = int(self.headers.get('Content-Length', '0') or 0)
        raw = self.rfile.read(n).decode('utf-8') if n else ''
        stat('last_post_body_len', 0)
        q = parse_qs(raw, keep_blank_values=True)
        return {k: v[0] for k, v in q.items()}, raw

    def handle_req(self):
        u = urlsplit(self.path)
        path = u.path
        qs = {k: v[0] for k, v in parse_qs(u.query).items()}
        stat('req ' + self.command + ' ' + path)
        if path.startswith('/static/'):
            if self.headers.get('If-None-Match') == '"v1"':
                stat('static_304')
                self.send(304, b'', headers=[('ETag', '"v1"'), ('Cache-Control', 'max-age=3600')])
                return
            stat('static_200')
            ct = {'css': 'text/css', 'js': 'application/javascript', 'png': 'image/png'}[path.rsplit('.', 1)[1]]
            body = PNG if ct == 'image/png' else ('/* %s */' % path)
            self.send(200, body, ct, [('ETag', '"v1"'), ('Cache-Control', 'max-age=3600')])
            return
        if path == '/__stats':
            with LOCK:
                self.send(200, json.dumps(STATS, ensure_ascii=False), 'application/json')
            return
        sid, s = self.session()
        if path == '/prepare':
            if self.command == 'GET':
                self.send(200, '<form method="post"><button>表示</button></form>')
                return
            if s is None:
                sid, s = self.new_session()
            s['ticket'] = secrets.token_hex(6)
            self.send(200, """<div id="slot" data-ticket="%s"></div>
<script>
const slot = document.querySelector('#slot');
fetch('/api/selection?ticket=' + slot.dataset.ticket, {headers: {'X-Requested-With': 'XMLHttpRequest'}})
  .then(r => r.json()).then(({item}) => {
    const frame = document.createElement('iframe');
    frame.src = '/preview?' + new URLSearchParams({key: 'ITEM-' + item.id, label: item.label});
    slot.replaceChildren(frame);
  });
</script>""" % s['ticket'], headers=[('Set-Cookie', 'JSESSIONID=%s; Path=/; HttpOnly' % sid)])
            return
        if path == '/api/selection':
            if (not s or not s.get('ticket') or qs.get('ticket') != s['ticket']
                    or self.headers.get('X-Requested-With') != 'XMLHttpRequest'):
                self.send(400, '{}', 'application/json')
                return
            s['item'] = {'id': secrets.token_hex(5), 'label': '東京 A+B&C=1#%'}
            if qs.get('missing'):
                del s['item']['label']
            self.send(200, json.dumps({'item': s['item']}), 'application/json')
            return
        if path == '/preview':
            item = s and s.get('item')
            if not item or 'label' not in item or parse_qs(u.query, keep_blank_values=True) != {
                    'key': ['ITEM-' + item['id']], 'label': [item['label']]}:
                self.send(400, 'invalid query')
                return
            stat('preview_ok')
            self.send(200, 'プレビュー完了')
            return
        if path == '/api/job/start':
            hdr = []
            if s is None:
                sid, s = self.new_session()
                hdr = [('Set-Cookie', 'JSESSIONID=%s; Path=/; HttpOnly' % sid)]
            jid = 'J-' + secrets.token_hex(4)
            jobs = s.setdefault('jobs', {})
            polls = int(qs.get('polls', '3') or '3')
            mode = qs.get('mode', 'done')
            jobs[jid] = {'mode': mode, 'polls': polls, 'n': 0}
            stat('job_start_' + mode)
            self.send(200, json.dumps({'jobId': jid, 'status': 'PENDING'}), 'application/json', headers=hdr)
            return
        if path == '/api/job/status':
            if qs.get('require_xhr') == '1' and self.headers.get('X-Requested-With') != 'XMLHttpRequest':
                self.send(400, json.dumps({'error': 'missing xhr'}), 'application/json')
                return
            if qs.get('forbid_xhr') == '1' and self.headers.get('X-Requested-With'):
                self.send(400, json.dumps({'error': 'unexpected xhr'}), 'application/json')
                return
            jid = qs.get('jobId', '')
            job = s and s.get('jobs', {}).get(jid)
            if not job:
                self.send(404, json.dumps({'error': 'job not found'}), 'application/json')
                return
            job['n'] += 1
            stat('job_poll_' + job['mode'])
            if job['mode'] == 'done' and job['n'] >= job['polls']:
                st = 'DONE'
            elif job['mode'] == 'error' and job['n'] >= job['polls']:
                st = 'ERROR'
            else:
                st = 'PENDING'
            self.send(200, json.dumps({'jobId': jid, 'status': st, 'count': job['n']}), 'application/json')
            return
        if s is not None and s['user']:
            s['n'] += 1
            if MAX_REQ and s['n'] > MAX_REQ:
                with LOCK:
                    SESSIONS.pop(sid, None)
                stat('session_expired')
                s = None
        if path == '/':
            self.redirect('/login')
            return
        if path == '/login' and self.command == 'GET':
            hdr = []
            if s is None:
                sid, s = self.new_session()
                hdr = [('Set-Cookie', 'JSESSIONID=%s; Path=/; HttpOnly' % sid)]
            msg = '<p class="err">セッションがタイムアウトしました。再度ログインしてください。</p>' if qs.get('timeout') else ''
            body = page('ログイン', msg + '<form action="/login" method="post"><input type="hidden" name="_csrf" value="%s">'
                        '<input name="userId"><input type="password" name="password"><button>ログイン</button></form>' % s['csrf'], s['csrf'])
            self.send(200, body, headers=hdr)
            return
        if path == '/login' and self.command == 'POST':
            f, raw = self.form()
            if s is None or f.get('_csrf') != s['csrf']:
                stat('csrf_ng')
                self.send(403, page('エラー', '<p>CSRFトークンが不正です</p>'))
                return
            if not f.get('userId') or f.get('password') != 'Passw0rd':
                stat('login_ng')
                self.send(200, page('ログイン', '<p class="err">ユーザーIDまたはパスワードが正しくありません</p>'
                                    '<form action="/login" method="post"><input type="hidden" name="_csrf" value="%s"></form>' % s['csrf'], s['csrf']))
                return
            with LOCK:
                SESSIONS.pop(sid, None)
            sid2, s2 = self.new_session()
            s2['user'] = f['userId']
            stat('login_ok')
            self.redirect('/menu', [('Set-Cookie', 'JSESSIONID=%s; Path=/; HttpOnly' % sid2)])
            return
        if path == '/logout':
            if sid:
                with LOCK:
                    SESSIONS.pop(sid, None)
            stat('logout')
            self.redirect('/login')
            return
        if s is None or not s['user']:
            stat('no_session ' + path)
            self.redirect('/login?timeout=1')
            return
        if path == '/menu':
            self.send(200, page('メニュー', '<p>ようこそ %s さん</p><a href="/search">検索</a><a href="/logout">ログアウト</a>' % s['user'], s['csrf']))
            return
        if path == '/api/notice':
            if self.headers.get('X-Requested-With') != 'XMLHttpRequest':
                self.send(400, json.dumps({'error': 'ajax only'}), 'application/json')
                return
            self.send(200, json.dumps({'count': 3, 'user': s['user']}), 'application/json')
            return
        if path == '/search' and self.command == 'GET':
            self.send(200, page('検索', '<form action="/search" method="post"><input type="hidden" name="_csrf" value="%s">'
                                '<input name="keyword"></form>' % s['csrf'], s['csrf']))
            return
        if path == '/search' and self.command == 'POST':
            f, raw = self.form()
            if f.get('_csrf') != s['csrf']:
                stat('csrf_ng')
                self.send(403, page('エラー', '<p>CSRFトークンが不正です</p>'))
                return
            stat('search_ok')
            self.send(200, page('検索結果', '<p>「%s」の検索結果 2 件</p><a href="/detail?id=101">商品101</a>'
                                '<a href="/detail?id=102">商品102</a><input type="hidden" name="searchId" value="S-%s">'
                                % (f.get('keyword', ''), secrets.token_hex(3)), s['csrf']))
            return
        if path == '/detail':
            self.send(200, page('詳細', '<span id="itemName">商品%s</span>' % qs.get('id', '?'), s['csrf']))
            return
        if path == '/upload' and self.command == 'GET':
            self.send(200, page('アップロード', '<form action="/upload" method="post" enctype="multipart/form-data">'
                                '<input type="hidden" name="_csrf" value="%s"><input type="file" name="upfile"></form>' % s['csrf'], s['csrf']))
            return
        if path == '/upload' and self.command == 'POST':
            n = int(self.headers.get('Content-Length', '0') or 0)
            raw = self.rfile.read(n) if n else b''
            ctype = self.headers.get('Content-Type', '')
            import re as _re
            m = _re.search(r'boundary=([^;\s]+)', ctype)
            fields = {}
            files = []
            if m:
                bnd = ('--' + m.group(1).strip('"')).encode()
                for part in raw.split(bnd):
                    if b'\r\n\r\n' not in part:
                        continue
                    head, body = part.split(b'\r\n\r\n', 1)
                    body = body[:-2] if body.endswith(b'\r\n') else body
                    hd = head.decode('utf-8', 'replace')
                    nm = _re.search(r'name="([^"]*)"', hd)
                    fn = _re.search(r'filename="([^"]*)"', hd)
                    ct = _re.search(r'Content-Type:\s*(\S+)', hd, _re.I)
                    if fn:
                        files.append((nm.group(1) if nm else '', fn.group(1), len(body), ct.group(1) if ct else ''))
                    elif nm:
                        fields[nm.group(1)] = body.decode('utf-8', 'replace')
            if fields.get('_csrf') != s['csrf']:
                stat('csrf_ng')
                self.send(403, page('エラー', '<p>CSRFトークンが不正です</p>'))
                return
            stat('upload_ok')
            info = ' / '.join('%s=%s(%d bytes,%s)' % f for f in files)
            self.send(200, page('アップロード完了', '<p>uploaded: %s comment=%s</p>' % (info, fields.get('comment', '')), s['csrf']))
            return
        if path == '/error':
            self.send(200, page('エラー', '<p>システムエラーが発生しました</p>'))
            return
        self.send(404, page('Not Found', '<p>404</p>'))

    def do_GET(self):
        self.handle_req()

    def do_POST(self):
        self.handle_req()

    def do_HEAD(self):
        self.handle_req()


if __name__ == '__main__':
    port = int(sys.argv[1]) if len(sys.argv) > 1 else 18080
    srv = ThreadingHTTPServer(('127.0.0.1', port), H)
    print('listening', port, flush=True)
    srv.serve_forever()
