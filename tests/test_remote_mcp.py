"""MCP từ xa (/mcp) + OAuth + xuất báo cáo từ link Drive/OneDrive — cho Gemini, Claude web, ChatGPT."""
import base64
import hashlib
import io
import json
import os
import sys
import tempfile
import threading
import time
import types
import unittest
import urllib.error
import urllib.parse
import urllib.request

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from test_store_server import load_server, make_jpeg, make_xlsx  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


class _NoRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, *a, **k):
        return None


def _fake_linkfetch(photos):
    """Thay linkfetch thật (gọi Google/Microsoft) bằng bản giả trong bộ nhớ."""
    m = types.ModuleType('linkfetch')

    class LinkError(Exception):
        pass

    def normalize(link):
        if not str(link or '').startswith('https://drive.google.com/'):
            raise LinkError('Chỉ hỗ trợ link thư mục Google Drive, OneDrive hoặc SharePoint.')
        return link

    def list_photos(link, workdir=None):
        normalize(link)
        if 'private' in link:
            raise LinkError('Không mở được thư mục Google Drive — bật chia sẻ.')
        if 'slow' in link:
            time.sleep(1.5)
        return 'gdrive', [{'rel': rel, 'size': len(b), 'data': b} for rel, b in photos.items()]

    m.LinkError, m.normalize, m.list_photos = LinkError, normalize, list_photos
    m.fetch = lambda e: e['data']
    return m


class RemoteMcpTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.TemporaryDirectory()
        cls.S = load_server(cls.tmp.name)
        cls.S.init_db()
        con = cls.S.db()
        now = cls.S.now_iso()
        for email, role, pw in (('boss@x.vn', 'super_admin', 'adminpass1'), ('agent@x.vn', 'user', 'agentpass1')):
            con.execute('INSERT INTO users (email, name, role, pass_hash, must_change, created_at) '
                        'VALUES (?,?,?,?,0,?)', (email, email.split('@')[0], role, cls.S.hash_password(pw), now))
        con.commit()
        con.close()
        cls.srv = cls.S.ThreadingHTTPServer(('127.0.0.1', 0), cls.S.Handler)
        cls.base = f'http://127.0.0.1:{cls.srv.server_address[1]}'
        threading.Thread(target=cls.srv.serve_forever, daemon=True).start()
        threading.Thread(target=cls.S.job_worker, daemon=True).start()
        cls.admin = cls.login('boss@x.vn', 'adminpass1')
        st, d = cls.req('PUT', '/api/excel?target=all', cls.admin, make_xlsx(['LNK01', 'LNK02']),
                        {'X-File-Name': urllib.parse.quote('Link.xlsx')})
        assert st == 200, d
        cls.photos = {'Tuần 48/LNK01_1.jpg': make_jpeg(320, 240, (200, 0, 0)),
                      'Tuần 48/LNK01_2.jpg': make_jpeg(320, 240, (0, 200, 0)),
                      'Tuần 48/sub/LNK02 (1).jpg': make_jpeg(320, 240, (0, 0, 200)),
                      'Tuần 48/KHONGCO_1.jpg': make_jpeg(320, 240, (9, 9, 9))}
        cls._saved = sys.modules.get('linkfetch')
        sys.modules['linkfetch'] = _fake_linkfetch(cls.photos)

    @classmethod
    def tearDownClass(cls):
        if cls._saved is not None:
            sys.modules['linkfetch'] = cls._saved
        else:
            sys.modules.pop('linkfetch', None)
        cls.srv.shutdown()
        cls.srv.server_close()
        cls.tmp.cleanup()

    @classmethod
    def req(cls, method, path, token=None, body=None, headers=None, raw=False, form=False):
        h = dict(headers or {})
        if token:
            h['Authorization'] = 'Bearer ' + token
        data = body
        if isinstance(body, (dict, list)):
            if form:
                data = urllib.parse.urlencode(body).encode()
                h['Content-Type'] = 'application/x-www-form-urlencoded'
            else:
                data = json.dumps(body).encode()
                h['Content-Type'] = 'application/json'
        r = urllib.request.Request(cls.base + path, data=data, method=method, headers=h)
        opener = urllib.request.build_opener(_NoRedirect)
        try:
            with opener.open(r, timeout=120) as resp:
                b = resp.read()
                return (resp.status, b, resp.headers) if raw else (resp.status, json.loads(b or b'{}'))
        except urllib.error.HTTPError as e:
            b = e.read()
            if raw:
                return e.code, b, e.headers
            try:
                return e.code, json.loads(b)
            except Exception:
                return e.code, b

    @classmethod
    def login(cls, email, pw):
        st, d = cls.req('POST', '/api/login', body={'email': email, 'password': pw})
        assert st == 200, d
        return d['token']

    def mcp(self, token, method, params=None, mid=1):
        st, d = self.req('POST', '/mcp', token, {'jsonrpc': '2.0', 'id': mid, 'method': method,
                                                 'params': params or {}})
        self.assertEqual(st, 200, d)
        return d

    def tool(self, token, name, args=None):
        d = self.mcp(token, 'tools/call', {'name': name, 'arguments': args or {}})
        res = d['result']
        text = res['content'][0]['text']
        return res.get('isError', False), (text if res.get('isError') else json.loads(text))

    def oauth_connect(self, email='agent@x.vn', pw='agentpass1'):
        st, reg = self.req('POST', '/oauth/register', body={
            'client_name': 'Gemini', 'redirect_uris': ['https://gemini.example/cb'],
            'token_endpoint_auth_method': 'none'})
        self.assertEqual(st, 201, reg)
        verifier = 'v' * 50
        chal = base64.urlsafe_b64encode(hashlib.sha256(verifier.encode()).digest()).decode().rstrip('=')
        P = {'response_type': 'code', 'client_id': reg['client_id'], 'redirect_uri': 'https://gemini.example/cb',
             'state': 'xyz', 'code_challenge': chal, 'code_challenge_method': 'S256', 'scope': 'autopptx'}
        st, page, _ = self.req('GET', '/oauth/authorize?' + urllib.parse.urlencode(P), raw=True)
        self.assertEqual(st, 200)
        self.assertIn('Gemini'.encode(), page)
        self.assertIn(b'gemini.example', page)
        st, page, _ = self.req('POST', '/oauth/authorize', body={**P, 'email': email, 'password': 'sai',
                                                                  'action': 'allow'}, form=True, raw=True)
        self.assertEqual(st, 200)
        self.assertIn('Sai email'.encode(), page)
        st, _, h = self.req('POST', '/oauth/authorize', body={**P, 'email': email, 'password': pw,
                                                               'action': 'allow'}, form=True, raw=True)
        self.assertEqual(st, 302)
        q = dict(urllib.parse.parse_qsl(urllib.parse.urlsplit(h['Location']).query))
        self.assertTrue(h['Location'].startswith('https://gemini.example/cb?'))
        self.assertEqual(q['state'], 'xyz')
        tok_req = {'grant_type': 'authorization_code', 'code': q['code'], 'client_id': reg['client_id'],
                   'redirect_uri': 'https://gemini.example/cb', 'code_verifier': 'sai' * 20}
        st, d = self.req('POST', '/oauth/token', body=tok_req, form=True)
        self.assertEqual((st, d['error']), (400, 'invalid_grant'))        # PKCE sai → mã cũng bị huỷ
        return reg, P, verifier

    def full_connect(self):
        reg, P, verifier = self.oauth_connect()
        st, _, h = self.req('POST', '/oauth/authorize', body={**P, 'email': 'agent@x.vn', 'password': 'agentpass1',
                                                               'action': 'allow'}, form=True, raw=True)
        code = dict(urllib.parse.parse_qsl(urllib.parse.urlsplit(h['Location']).query))['code']
        st, tok = self.req('POST', '/oauth/token', body={
            'grant_type': 'authorization_code', 'code': code, 'client_id': reg['client_id'],
            'redirect_uri': 'https://gemini.example/cb', 'code_verifier': verifier}, form=True)
        self.assertEqual(st, 200, tok)
        self.assertTrue(tok['access_token'].startswith('apk_'))
        st, again = self.req('POST', '/oauth/token', body={
            'grant_type': 'authorization_code', 'code': code, 'code_verifier': verifier}, form=True)
        self.assertEqual((st, again['error']), (400, 'invalid_grant'))   # mã chỉ dùng 1 lần
        return reg, tok

    def test_discovery_and_unauthorized(self):
        st, d = self.req('GET', '/.well-known/oauth-protected-resource')
        self.assertEqual(st, 200)
        self.assertEqual(d['resource'], self.base + '/mcp')
        st, d2 = self.req('GET', '/.well-known/oauth-protected-resource/pptx/mcp')
        self.assertEqual(d2, d)
        st, a = self.req('GET', '/.well-known/oauth-authorization-server')
        self.assertEqual(a['token_endpoint'], self.base + '/oauth/token')
        self.assertIn('S256', a['code_challenge_methods_supported'])
        st, b, h = self.req('POST', '/mcp', body={'jsonrpc': '2.0', 'id': 1, 'method': 'initialize'}, raw=True)
        self.assertEqual(st, 401)
        self.assertIn('resource_metadata="' + self.base + '/.well-known/oauth-protected-resource"',
                      h['WWW-Authenticate'])
        self.assertEqual(h['Access-Control-Allow-Origin'], '*')
        st, _, h = self.req('OPTIONS', '/mcp', raw=True)
        self.assertEqual(st, 204)
        self.assertIn('Authorization', h['Access-Control-Allow-Headers'])
        st, _ = self.req('POST', '/oauth/register', body={'redirect_uris': ['http://evil.example/cb']})
        self.assertEqual(st, 400)
        st, page, _ = self.req('GET', '/oauth/authorize?client_id=x&redirect_uri=javascript:alert(1)', raw=True)
        self.assertEqual(st, 400)

    def test_oauth_tools_and_refresh(self):
        reg, tok = self.full_connect()
        at = tok['access_token']
        d = self.mcp(at, 'initialize', {'protocolVersion': '2025-06-18', 'capabilities': {},
                                        'clientInfo': {'name': 'gemini', 'version': '1'}})
        self.assertEqual(d['result']['protocolVersion'], '2025-06-18')
        st, b, _ = self.req('POST', '/mcp', at, {'jsonrpc': '2.0', 'method': 'notifications/initialized'}, raw=True)
        self.assertEqual(st, 202)
        names = [t['name'] for t in self.mcp(at, 'tools/list')['result']['tools']]
        self.assertIn('autopptx_export_from_link', names)
        for t in self.mcp(at, 'tools/list')['result']['tools']:
            self.assertNotIn('additionalProperties', json.dumps(t['inputSchema']))
        err, who = self.tool(at, 'autopptx_whoami')
        self.assertFalse(err, who)
        self.assertEqual((who['email'], who['file_tong']), ('agent@x.vn', 'Link.xlsx'))
        # khoá từ OAuth không tự tạo khoá / đổi mật khẩu được
        st, _ = self.req('GET', '/api/me/keys', at)
        self.assertEqual(st, 403)
        sess = self.login('agent@x.vn', 'agentpass1')
        st, keys = self.req('GET', '/api/me/keys', sess)
        self.assertIn('Gemini (kết nối)', [k['name'] for k in keys['keys'] if not k['revoked']])
        n_active = sum(not k['revoked'] for k in keys['keys'])
        # refresh: khoá mới, khoá cũ hết hiệu lực
        st, tok2 = self.req('POST', '/oauth/token', body={'grant_type': 'refresh_token',
                                                           'refresh_token': tok['refresh_token']}, form=True)
        self.assertEqual(st, 200, tok2)
        self.assertNotEqual(tok2['access_token'], at)
        st, _ = self.req('GET', '/api/me', at)
        self.assertEqual(st, 401)
        st, _ = self.req('GET', '/api/me', tok2['access_token'])
        self.assertEqual(st, 200)
        st, d = self.req('POST', '/oauth/token', body={'grant_type': 'refresh_token',
                                                        'refresh_token': tok['refresh_token']}, form=True)
        self.assertEqual(st, 400)
        # refresh thay khoá cũ, không dồn thêm khoá
        st, keys = self.req('GET', '/api/me/keys', sess)
        self.assertEqual(sum(not k['revoked'] for k in keys['keys']), n_active)

    def test_export_from_link_and_signed_download(self):
        from pptx import Presentation
        _, tok = self.full_connect()
        at = tok['access_token']
        err, chk = self.tool(at, 'autopptx_check_link', {'link': 'https://drive.google.com/drive/folders/abc'})
        self.assertFalse(err, chk)
        self.assertEqual(chk['photos'], 4)
        self.assertIn('KHONGCO', chk['codes_not_in_file_tong'])
        err, msg = self.tool(at, 'autopptx_check_link', {'link': 'https://example.com/x'})
        self.assertTrue(err)
        self.assertIn('Google Drive', msg)
        err, chk = self.tool(at, 'autopptx_check_file_names', {'file_names': ['LNK01_1.jpg', 'ZZZ_1.jpg']})
        self.assertIn('ZZZ', chk['codes_not_in_file_tong'])
        err, out = self.tool(at, 'autopptx_export_from_link', {
            'link': 'https://drive.google.com/drive/folders/abc', 'title': 'Link W48',
            'preset_id': 'builtin:SALESKIT', 'stamp_datetime': True})
        self.assertFalse(err, out)
        jid = out['job_id']
        t0 = time.time()
        while out.get('state') not in ('done', 'failed', 'cancelled') and time.time() - t0 < 240:
            err, out = self.tool(at, 'autopptx_job_status', {'job_id': jid, 'wait_seconds': 10})
            self.assertFalse(err, out)
        self.assertEqual(out['state'], 'done', out)
        self.assertEqual(out['photos'], 4)
        self.assertIn('KHONGCO', out['unmatched'])
        f = next(x for x in out['files'] if x['name'] == 'Link W48.pptx')
        url = f['download_url']
        self.assertTrue(url.startswith(self.base + '/api/dl/' + jid + '/'))
        st, b, _ = self.req('GET', url[len(self.base):], raw=True)              # không cần đăng nhập
        self.assertEqual(st, 200)
        self.assertGreaterEqual(len(Presentation(io.BytesIO(b)).slides), 2)
        st, _ = self.req('GET', url[len(self.base):].replace('&s=', '&s=0'))  # chữ ký sai
        self.assertEqual(st, 403)
        # link riêng tư → job báo lỗi rõ ràng
        err, out = self.tool(at, 'autopptx_export_from_link', {
            'link': 'https://drive.google.com/drive/folders/private', 'title': 'X'})
        if out.get('state') != 'failed':
            err, out = self.tool(at, 'autopptx_job_status', {'job_id': out['job_id'], 'wait_seconds': 10})
        self.assertEqual(out['state'], 'failed', out)
        self.assertIn('chia sẻ', out['msg'])
        err, msg = self.tool(at, 'autopptx_job_status', {'job_id': '../../etc'})
        self.assertTrue(err)


class RemoteMcpStyleTest(RemoteMcpTest):
    """AI đổi màu chữ / font / dấu ngày giờ qua settings; gửi đề xuất tính năng."""
    test_discovery_and_unauthorized = test_oauth_tools_and_refresh = None
    test_export_from_link_and_signed_download = None

    def test_style_settings_and_feature_request(self):
        _, tok = self.full_connect()
        at = tok['access_token']
        err, cat = self.tool(at, 'autopptx_list_options', {'preset_id': 'builtin:SALESKIT'})
        self.assertFalse(err, cat)
        keys = {o['key']: o for o in cat['options']}
        self.assertEqual(keys['fx.position']['choices'][0], 'bottom_right')
        self.assertIn('layout.title.color', keys)
        self.assertFalse(any('random' in k or 'fix_date' in k or 'simulate' in k for k in keys))
        err, out = self.tool(at, 'autopptx_export_from_link', {
            'link': 'https://drive.google.com/drive/folders/abc', 'title': 'Màu W48',
            'title_color': 'c00000', 'stamp_color': '#00FF00', 'font': 'Tahoma',
            'settings': '{"layout.title.size": 28, "fx.position": "top_left", "visible.avatar": "false"}'})
        self.assertFalse(err, out)
        st, d = self.req('GET', f"/api/jobs/{out['job_id']}/settings", at)
        lay, opts = d['preset']['layout'], d['preset']['opts']
        self.assertEqual((lay['title']['color'], lay['title']['size'], lay['font']['name']), ('#C00000', 28, 'Tahoma'))
        self.assertEqual((opts['fx']['text_color'], opts['fx']['position']), ('#00FF00', 'top_left'))
        self.assertIs(opts['visible']['avatar'], False)
        self.tool(at, 'autopptx_cancel_job', {'job_id': out['job_id']})
        for bad in ({'title_color': 'đỏ'}, {'settings': '{"fx.random_date": true}'},
                    {'settings': '{"layout.title.size": 500}'}, {'settings': 'không phải json'}):
            err, msg = self.tool(at, 'autopptx_export_from_link', {
                'link': 'https://drive.google.com/drive/folders/abc', 'title': 'X', **bad})
            self.assertTrue(err, bad)
        # «Đang làm việc»: thấy ai online, qua AI nào, đang xuất gì
        err, out2 = self.tool(at, 'autopptx_export_from_link', {
            'link': 'https://drive.google.com/drive/folders/abc', 'title': 'Đang chạy W48'})
        st, act = self.req('GET', '/api/activity', self.admin)
        self.assertEqual(st, 200, act)
        on = {o['name']: o for o in act['online']}
        self.assertEqual(on['agent']['via'], 'Gemini (kết nối)')
        self.assertIn('boss', on)
        j = next(x for x in act['jobs'] if x['title'] == 'Đang chạy W48')
        self.assertEqual((j['user'], j['source'], j['mine']), ('agent', 'Gemini (kết nối)', False))
        self.assertNotIn('id', j)                       # job người khác: không lộ id
        self.tool(at, 'autopptx_cancel_job', {'job_id': out2['job_id']})
        # Sửa chữ trên slide (không đổi FILE TỔNG) + bổ sung mã chưa có
        from pptx import Presentation
        err, out3 = self.tool(at, 'autopptx_export_from_link', {
            'link': 'https://drive.google.com/drive/folders/abc', 'title': 'Sửa chữ W48',
            'texts': '{"lnk01": {"Name": "Điểm Đã Sửa Tên", "Address": "99 Đường Mới"},'
                     ' "KHONGCO": {"Name": "Điểm Bổ Sung", "District": "Quận 3"}}'})
        self.assertFalse(err, out3)
        t0 = time.time()
        while out3.get('state') not in ('done', 'failed', 'cancelled') and time.time() - t0 < 240:
            err, out3 = self.tool(at, 'autopptx_job_status', {'job_id': out3['job_id'], 'wait_seconds': 10})
        self.assertEqual(out3['state'], 'done', out3)
        self.assertNotIn('KHONGCO', out3.get('unmatched', []))
        url = next(f['download_url'] for f in out3['files'] if f['name'].endswith('.pptx'))
        st, b, _ = self.req('GET', url[len(self.base):], raw=True)
        parts = []
        for sl in Presentation(io.BytesIO(b)).slides:
            for sh in sl.shapes:
                if sh.has_text_frame:
                    parts.append(sh.text_frame.text)
                if getattr(sh, 'has_table', False) and sh.has_table:
                    parts += [c.text for r in sh.table.rows for c in r.cells]
        txt = ' '.join(parts)
        for want in ('ĐIỂM ĐÃ SỬA TÊN', '99 Đường Mới', 'ĐIỂM BỔ SUNG'):
            self.assertIn(want.casefold(), txt.casefold(), want)
        # chữ địa chỉ in lên ảnh sửa theo điểm: không nhận ngày giờ (ngày giờ trên ảnh chỉ lấy từ EXIF)
        for bad in ('{"LNK01": {"Password": "x"}}', '{"LNK01": {"GP": "nhiều"}}',
                    '{"LNK01": {"StampAddress": "99 Đường Mới 29/11/2026"}}',
                    '{"LNK01": {"StampAddress": "99 Đường Mới\\n16:25"}}'):
            err, msg = self.tool(at, 'autopptx_export_from_link', {
                'link': 'https://drive.google.com/drive/folders/abc', 'title': 'X', 'texts': bad})
            self.assertTrue(err, bad)
        err, r = self.tool(at, 'autopptx_request_feature', {'description': 'Thêm cột số tầng vào bảng thông tin'})
        self.assertFalse(err, r)
        st, d = self.req('GET', '/api/admin/requests', self.admin)
        self.assertEqual(d['requests'][0]['text'], 'Thêm cột số tầng vào bảng thông tin')
        self.assertEqual(d['requests'][0]['source'], 'agent')


class RemoteMcpDefaultTest(RemoteMcpTest):
    """Mặc định riêng từng tài khoản: web đặt mẫu + nền, AI ghi nhớ «từ nay…»."""
    test_discovery_and_unauthorized = test_oauth_tools_and_refresh = None
    test_export_from_link_and_signed_download = None

    def test_agent_default_per_user(self):
        from autopptx2 import pipeline as P
        _, tok = self.full_connect()
        at = tok['access_token']
        err, d = self.tool(at, 'autopptx_get_default')
        self.assertIsNone(d['default'])
        # web: «Đặt làm mặc định cho AI» (mẫu SALESKIT, lọc kênh không được nhớ)
        sess = self.login('agent@x.vn', 'agentpass1')
        tpl = P.preset_template('SALESKIT')
        tpl['opts']['channel_filter'] = 'Coffee'
        st, r = self.req('PUT', '/api/me/agent-default', sess, {'preset': tpl, 'preset_name': 'SALESKIT',
                                                                  'background': 'shared/khongco.png'})
        self.assertEqual(st, 400)
        st, r = self.req('PUT', '/api/me/agent-default', sess, {'preset': tpl, 'preset_name': 'SALESKIT',
                                                                  'background': ''})
        self.assertEqual(st, 200, r)
        # AI: «từ nay dấu ngày giờ góc trên trái»
        err, r = self.tool(at, 'autopptx_save_default', {'settings': '{"fx.position": "top_left"}',
                                                          'notes': 'Tên báo cáo: Report W.. Tỉnh'})
        self.assertFalse(err, r)
        err, d = self.tool(at, 'autopptx_get_default')
        self.assertEqual((d['default']['preset_name'], d['default']['settings']['fx.position'], d['default']['notes']),
                         ('SALESKIT', 'top_left', 'Tên báo cáo: Report W.. Tỉnh'))
        err, bad = self.tool(at, 'autopptx_save_default', {'settings': '{"fx.random_date": true}'})
        self.assertTrue(err)
        err, out = self.tool(at, 'autopptx_export_from_link', {
            'link': 'https://drive.google.com/drive/folders/abc', 'title': 'Mặc định W48',
            'settings': '{"layout.title.color": "#123456"}'})
        self.assertFalse(err, out)
        st, js = self.req('GET', f"/api/jobs/{out['job_id']}/settings", at)
        o = js['preset']['opts']
        self.assertEqual((o['slide_style'], o['fx']['position'], js['preset']['layout']['title']['color']),
                         ('saleskit', 'top_left', '#123456'))
        self.assertNotEqual(o.get('channel_filter'), 'Coffee')
        self.tool(at, 'autopptx_cancel_job', {'job_id': out['job_id']})
        # của ai nấy dùng
        st, other = self.req('GET', '/api/me/agent-default', self.admin)
        self.assertIsNone(other['default'])
        # AI xem ảnh để đếm tivi: ảnh thu nhỏ + số màn theo FILE TỔNG
        d = self.mcp(at, 'tools/call', {'name': 'autopptx_view_photos', 'arguments': {
            'link': 'https://drive.google.com/drive/folders/abc', 'codes': ['LNK01'], 'max_images': 3}})
        content = d['result']['content']
        info = json.loads(content[0]['text'])
        self.assertEqual(info['groups'][0]['code'], 'LNK01')
        self.assertEqual(info['groups'][0]['photos_total'], 2)
        imgs = [c for c in content if c['type'] == 'image']
        self.assertEqual(len(imgs), 2)
        self.assertEqual(base64.b64decode(imgs[0]['data'])[:3], b'\xff\xd8\xff')
        # link nặng (RAR lớn): công cụ trả «đang chuẩn bị» ngay, gọi lại thì có kết quả
        self.S.MCP_WAIT, old = 0.3, self.S.MCP_WAIT
        try:
            err, r = self.tool(at, 'autopptx_check_link', {'link': 'https://drive.google.com/drive/folders/slow'})
            self.assertEqual(r['state'], 'preparing', r)
            time.sleep(2)
            err, r = self.tool(at, 'autopptx_check_link', {'link': 'https://drive.google.com/drive/folders/slow'})
            self.assertEqual(r['photos'], 4, r)
        finally:
            self.S.MCP_WAIT = old
        err, r = self.tool(at, 'autopptx_save_default', {'reset': True})
        err, d = self.tool(at, 'autopptx_get_default')
        self.assertIsNone(d['default'])


class CompanyDefaultTest(RemoteMcpTest):
    """Mặc định chung cả công ty: quản trị đặt; ai chưa đặt riêng thì AI dùng bản chung."""
    test_discovery_and_unauthorized = test_oauth_tools_and_refresh = None
    test_export_from_link_and_signed_download = None

    def test_company_default_fallback(self):
        from autopptx2 import pipeline as P
        _, tok = self.full_connect()
        at = tok['access_token']
        sess = self.login('agent@x.vn', 'agentpass1')
        tpl = P.preset_template('SALESKIT')
        # người thường / khoá API không đặt được bản chung
        st, _ = self.req('PUT', '/api/admin/agent-default', sess, {'preset': tpl})
        self.assertEqual(st, 403)
        st, _ = self.req('PUT', '/api/admin/agent-default', at, {'preset': tpl})
        self.assertEqual(st, 403)
        st, r = self.req('PUT', '/api/admin/agent-default', self.admin,
                         {'preset': tpl, 'preset_name': 'SALESKIT', 'background': 'users/2/x.png'})
        self.assertEqual(st, 400)
        st, r = self.req('PUT', '/api/admin/agent-default', self.admin, {'preset': tpl, 'preset_name': 'SALESKIT'})
        self.assertEqual(st, 200, r)
        err, d = self.tool(at, 'autopptx_get_default')
        self.assertEqual((d['scope'], d['default']['preset_name']), ('company', 'SALESKIT'))
        err, out = self.tool(at, 'autopptx_export_from_link', {
            'link': 'https://drive.google.com/drive/folders/abc', 'title': 'Chung W48'})
        st, js = self.req('GET', f"/api/jobs/{out['job_id']}/settings", at)
        self.assertEqual(js['preset']['opts']['slide_style'], 'saleskit')
        self.tool(at, 'autopptx_cancel_job', {'job_id': out['job_id']})
        # «từ nay…» → bản riêng kế thừa bản chung
        err, r = self.tool(at, 'autopptx_save_default', {'settings': '{"fx.position": "top_left"}'})
        err, d = self.tool(at, 'autopptx_get_default')
        self.assertEqual((d['scope'], d['default']['preset_name'], d['default']['settings']['fx.position']),
                         ('mine', 'SALESKIT', 'top_left'))
        st, c = self.req('GET', '/api/admin/agent-default', self.admin)
        self.assertEqual(c['default']['settings'], {})          # bản chung không bị đổi
        # bỏ bản riêng → quay về bản chung
        self.tool(at, 'autopptx_save_default', {'reset': True})
        err, d = self.tool(at, 'autopptx_get_default')
        self.assertEqual(d['scope'], 'company')
        st, _ = self.req('DELETE', '/api/admin/agent-default', self.admin)
        err, d = self.tool(at, 'autopptx_get_default')
        self.assertIsNone(d['default'])


class LinkFetchUnitTest(unittest.TestCase):
    """Phần không cần mạng của linkfetch thật."""
    def setUp(self):
        sys.path.insert(0, os.path.join(ROOT, 'server'))
        import importlib.util
        spec = importlib.util.spec_from_file_location('linkfetch_real', os.path.join(ROOT, 'server', 'linkfetch.py'))
        self.L = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(self.L)

    def test_provider_and_host_guard(self):
        L = self.L
        self.assertEqual(L.provider('https://drive.google.com/drive/folders/1AbCdEfGhIjK'), 'gdrive')
        self.assertEqual(L.provider('https://1drv.ms/f/c/abc/xyz'), 'onedrive')
        self.assertEqual(L.provider('https://cty-my.sharepoint.com/:f:/g/personal/a/b'), 'sharepoint')
        for bad in ('https://example.com/a', 'file:///etc/passwd', 'https://127.0.0.1/x',
                    'https://drive.google.com.evil.com/x'):
            with self.assertRaises(L.LinkError):
                L.normalize(bad)
        self.assertTrue(L.host_ok('https://my.microsoftpersonalcontent.com/x'))
        self.assertFalse(L.host_ok('http://drive.google.com/x'))
        self.assertFalse(L.host_ok('https://169.254.169.254/latest'))

    def test_gdrive_ids(self):
        L = self.L
        self.assertEqual(L._gdrive_folder_id('https://drive.google.com/drive/u/0/folders/1AbCdEfGhIjK?usp=sharing'),
                         '1AbCdEfGhIjK')
        self.assertEqual(L._gdrive_folder_id('https://drive.google.com/open?id=1AbCdEfGhIjK'), '1AbCdEfGhIjK')
        with self.assertRaises(L.LinkError):
            L._gdrive_folder_id('https://drive.google.com/file/d/1AbCdEfGhIjK/view')

    def test_gdrive_listing_parse(self):
        L = self.L
        page = ('<div class="flip-entries"><div class="flip-entry" id="entry-F1"><div class="flip-entry-info">'
                '<a href="https://drive.google.com/drive/folders/F1"><div class="flip-entry-title">Tuần 48</div></a>'
                '</div></div><div class="flip-entry" id="entry-A1"><div><a href="https://drive.google.com/file/d/A1/view">'
                '<div class="flip-entry-title">HLBAUCAT_1.JPG</div></a></div></div>'
                '<div class="flip-entry" id="entry-D1"><a href="https://docs.google.com/document/d/D1">'
                '<div class="flip-entry-title">Ghi chú</div></a></div></div>')
        sub = ('<div class="flip-entries"><div class="flip-entry" id="entry-B2"><a href="https://drive.google.com/file/d/B2/view">'
               '<div class="flip-entry-title">PL&amp;X_2.png</div></a></div></div>')
        L._get = lambda url, *a, **k: (sub if 'F1' in url else page).encode()
        out = L._gdrive_list('https://drive.google.com/drive/folders/ROOT123456', 100)
        self.assertEqual(sorted(e['rel'] for e in out), ['HLBAUCAT_1.JPG', 'Tuần 48/PL&X_2.png'])
        self.assertTrue(all('drive.usercontent.google.com' in e['url'] for e in out))
        L._get = lambda url, *a, **k: b'<html>sign in</html>'
        with self.assertRaises(L.LinkError):
            L._gdrive_list('https://drive.google.com/drive/folders/ROOT123456', 100)

    def test_archive_link_is_extracted_once(self):
        """Link 1 file .zip/.rar: tải về, giải nén, lấy ảnh (bỏ __MACOSX, file không phải ảnh)."""
        import zipfile
        L = self.L
        try:
            L._bsdtar()
        except L.LinkError:
            self.skipTest('máy không có bsdtar')
        with tempfile.TemporaryDirectory() as td:
            src = os.path.join(td, 'src.zip')
            with zipfile.ZipFile(src, 'w') as z:
                z.writestr('W47/Coffee/LNK01 (1).jpg', b'\xff\xd8\xff' + b'1' * 50)
                z.writestr('W47/Coffee/LNK02_1.PNG', b'\x89PNG' + b'2' * 50)
                z.writestr('__MACOSX/W47/._LNK01 (1).jpg', b'x')
                z.writestr('W47/ghi chu.txt', b'x')
            calls = []

            def fake_dl(url, dst, opener=None, limit=0):
                calls.append(url)
                import shutil as sh
                sh.copyfile(src, dst)
                return os.path.getsize(dst)
            L._download_to = fake_dl
            entry = {'rel': 'REPORT_W47.zip', 'size': 123, 'archive': True, 'key': 'abc',
                     'url': 'https://drive.usercontent.google.com/download?id=abc'}
            work = os.path.join(td, 'work')
            out = L._expand_archives([entry], work, 100)
            self.assertEqual(sorted(e['rel'] for e in out), ['W47/Coffee/LNK01 (1).jpg', 'W47/Coffee/LNK02_1.PNG'])
            self.assertEqual(L.fetch(out[0])[:3], b'\xff\xd8\xff')
            L._expand_archives([entry], work, 100)          # lần 2 (bấm xuất sau khi kiểm tra): không tải lại
            self.assertEqual(len(calls), 1)
            self.assertFalse(any(f.startswith('a-') for f in os.listdir(work)))   # file nén đã xoá sau giải nén


if __name__ == '__main__':
    unittest.main()
