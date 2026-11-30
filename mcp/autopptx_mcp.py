#!/usr/bin/env python3
"""AutoPPTX MCP server — cho AI agent (Claude, Muse, …) xuất báo cáo PPTX trên AutoPPTX Web.

Chỉ dùng thư viện chuẩn Python 3.8+. Chạy qua stdio (MCP 2024-11-05 / 2025-03-26).

Biến môi trường:
    AUTOPPTX_API_KEY   khoá apk_… (web AutoPPTX → menu tài khoản → Khoá API cho AI agent)
    AUTOPPTX_URL       mặc định https://talent.goldenasia.vn/pptx

Cấu hình Claude Desktop / Claude Code (.mcp.json):
    {"mcpServers": {"autopptx": {"command": "python",
        "args": ["<đường dẫn>/autopptx_mcp.py"],
        "env": {"AUTOPPTX_API_KEY": "apk_…"}}}}
"""
import json
import os
import sys
import threading
import time
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
from concurrent.futures import ThreadPoolExecutor

VERSION = '1.0.0'
BASE = os.environ.get('AUTOPPTX_URL', 'https://talent.goldenasia.vn/pptx').rstrip('/')
KEY = os.environ.get('AUTOPPTX_API_KEY', '').strip()
IMG_EXTS = ('.jpg', '.jpeg', '.png', '.webp')
DONE_STATES = ('done', 'failed', 'cancelled')


# ─────────────────────────── gọi API ───────────────────────────
class ApiErr(Exception):
    pass


def _url(path):
    return BASE + '/api' + path


def _quote_rel(rel):
    return '/'.join(urllib.parse.quote(p) for p in rel.split('/'))


def call(method, path, body=None, ctype=None, timeout=120, raw=False):
    if not KEY:
        raise ApiErr('Chưa đặt AUTOPPTX_API_KEY. Tạo khoá trên web AutoPPTX: menu tài khoản → '
                     '«Khoá API cho AI agent».')
    data = None
    headers = {'Authorization': 'Bearer ' + KEY, 'User-Agent': 'autopptx-mcp/' + VERSION}
    if body is not None:
        if isinstance(body, (bytes, bytearray)):
            data = bytes(body)
            headers['Content-Type'] = ctype or 'application/octet-stream'
        else:
            data = json.dumps(body, ensure_ascii=False).encode('utf-8')
            headers['Content-Type'] = 'application/json'
    req = urllib.request.Request(_url(path), data=data, method=method, headers=headers)
    for attempt in range(4):
        try:
            with urllib.request.urlopen(req, timeout=timeout) as r:
                payload = r.read()
            if raw:
                return payload
            return json.loads(payload.decode('utf-8') or '{}')
        except urllib.error.HTTPError as e:
            try:
                msg = json.loads(e.read().decode('utf-8')).get('msg')
            except Exception:
                msg = ''
            if e.code in (502, 503, 504) and attempt < 3:     # máy chủ đang khởi động lại
                time.sleep(3 * (attempt + 1))
                continue
            raise ApiErr(f'HTTP {e.code}: {msg or e.reason}')
        except (urllib.error.URLError, TimeoutError, ConnectionError) as e:
            if attempt < 3:
                time.sleep(3 * (attempt + 1))
                continue
            raise ApiErr(f'Không kết nối được {BASE}: {e}')


# ─────────────────────────── ảnh trên máy ───────────────────────────
def scan_photos(folder, recursive=True):
    folder = os.path.abspath(os.path.expanduser(folder))
    if not os.path.isdir(folder):
        raise ApiErr(f'Không có thư mục: {folder}')
    out = []
    for root, dirs, files in os.walk(folder):
        dirs[:] = sorted(d for d in dirs if not d.startswith('.'))
        for fn in sorted(files):
            if fn.lower().endswith(IMG_EXTS) and not fn.startswith('.'):
                full = os.path.join(root, fn)
                rel = unicodedata.normalize('NFC', os.path.relpath(full, folder).replace(os.sep, '/'))
                out.append((rel, full))
        if not recursive:
            break
    return folder, out


def fmt_mb(n):
    return f'{n / 1048576:.1f} MB'


# ─────────────────────────── công cụ ───────────────────────────
def t_whoami(_):
    me = call('GET', '/me')
    ex = call('GET', '/excel/meta')
    u = me.get('user') or {}
    e = ex.get('excel') or ex
    return {'email': u.get('email'), 'name': u.get('name'), 'role': u.get('role'),
            'server': BASE, 'file_tong': e.get('file_name'), 'file_tong_updated': e.get('updated_at')}


def t_list_presets(_):
    return call('GET', '/presets').get('presets', [])


def t_list_backgrounds(_):
    files = call('GET', '/manifest/backgrounds').get('files', [])
    return [{'path': f['path'], 'scope': 'chung' if f['path'].startswith('shared/') else 'của tôi'}
            for f in files]


def t_list_filters(_):
    d = call('GET', '/excel/fields')
    d.pop('ok', None)
    return d


def t_check_photos(a):
    folder, photos = scan_photos(a['folder'], a.get('recursive', True))
    if not photos:
        raise ApiErr(f'Không có ảnh .jpg/.png/.webp trong {folder}')
    body = {'files': [r for r, _ in photos]}
    if a.get('preset_id'):
        body['preset_id'] = a['preset_id']
    res = call('POST', '/analyze', body, timeout=300)
    groups = res.get('groups') or []
    no_row = [g['code'] for g in groups if g.get('kind') == 'none']
    fuzzy = [f"{g['code']} → {g.get('mcode')}" for g in groups if g.get('kind') == 'fuzzy']
    no_avatar = [g['code'] for g in groups if g.get('kind') != 'none' and not g.get('avatar')]
    return {'folder': folder, 'photos': len(photos), 'groups': len(groups), 'slides': res.get('slides'),
            'filtered_out_by_preset': res.get('filtered_out'),
            'codes_not_in_file_tong': no_row[:200], 'codes_matched_approx': fuzzy[:200],
            'codes_missing_avatar': no_avatar[:200],
            'hint': 'Tên ảnh phải bắt đầu bằng Code_RP (vd HLBAUCAT_1.jpg). Sửa tên các mã trong '
                    'codes_not_in_file_tong trước khi xuất nếu cần.'}


def _job_summary(j):
    keep = ('id', 'title', 'state', 'msg', 'photos', 'created_at', 'done', 'total')
    out = {k: j.get(k) for k in keep if j.get(k) is not None}
    if j.get('files'):
        out['files'] = [{'name': f['name'], 'size': fmt_mb(f.get('size', 0))} for f in j['files']]
    rep = j.get('report') or {}
    for k in ('unmatched', 'missing_avatars'):
        if rep.get(k):
            out[k] = rep[k][:100]
    return out


def _download(jid, files, out_dir):
    out_dir = os.path.abspath(os.path.expanduser(out_dir))
    os.makedirs(out_dir, exist_ok=True)
    saved = []
    for f in files:
        name = os.path.basename(f['name'])
        data = call('GET', f'/jobs/{jid}/files/' + urllib.parse.quote(name), timeout=600, raw=True)
        dst = os.path.join(out_dir, name)
        with open(dst, 'wb') as fh:
            fh.write(data)
        saved.append(dst)
    return saved


def _wait(jid, max_wait):
    t0 = time.time()
    while True:
        j = call('GET', f'/jobs/{jid}').get('job', {})
        if j.get('state') in DONE_STATES or time.time() - t0 > max_wait:
            return j
        time.sleep(3)


def t_export_report(a):
    folder, photos = scan_photos(a['folder'], a.get('recursive', True))
    if not photos:
        raise ApiErr(f'Không có ảnh .jpg/.png/.webp trong {folder}')
    body = {'title': a.get('title') or os.path.basename(folder.rstrip('/\\')) or 'Report'}
    for k in ('preset_id', 'background', 'overrides'):
        if a.get(k):
            body[k] = a[k]
    jid = call('POST', '/jobs', body)['id']
    try:
        total = sum(os.path.getsize(p) for _, p in photos)
        lock = threading.Lock()
        errs = []

        def up(item):
            rel, full = item
            with open(full, 'rb') as fh:
                data = fh.read()
            ct = 'image/png' if rel.lower().endswith('.png') else 'image/webp' \
                if rel.lower().endswith('.webp') else 'image/jpeg'
            try:
                call('PUT', f'/jobs/{jid}/photos/' + _quote_rel(rel), data, ct, timeout=300)
            except ApiErr as e:
                with lock:
                    errs.append(f'{rel}: {e}')
        with ThreadPoolExecutor(4) as ex:
            list(ex.map(up, photos))
        if len(errs) == len(photos):
            raise ApiErr('Không tải được ảnh nào: ' + '; '.join(errs[:3]))
        if a.get('order_list'):
            with open(os.path.expanduser(a['order_list']), 'rb') as fh:
                call('PUT', f'/jobs/{jid}/order-list', fh.read(),
                     'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
        call('POST', f'/jobs/{jid}/start')
    except Exception:
        try:
            call('POST', f'/jobs/{jid}/cancel')
        except Exception:
            pass
        raise
    out = {'job_id': jid, 'uploaded': len(photos) - len(errs), 'upload_size': fmt_mb(total)}
    if errs:
        out['upload_errors'] = errs[:20]
    if not a.get('wait', True):
        out['next'] = 'Gọi autopptx_job_status rồi autopptx_download_job khi state = done.'
        return out
    j = _wait(jid, int(a.get('max_wait_seconds') or 1500))
    out['job'] = _job_summary(j)
    if j.get('state') == 'done' and j.get('files'):
        out['saved_files'] = _download(jid, j['files'], a.get('out_dir') or folder)
    elif j.get('state') not in DONE_STATES:
        out['next'] = 'Chưa xong — gọi autopptx_job_status sau ít phút.'
    return out


def t_job_status(a):
    return _job_summary(call('GET', f"/jobs/{a['job_id']}").get('job', {}))


def t_list_jobs(_):
    return [_job_summary(j) for j in call('GET', '/jobs').get('jobs', [])]


def t_download_job(a):
    j = call('GET', f"/jobs/{a['job_id']}").get('job', {})
    if j.get('state') != 'done':
        raise ApiErr(f"Lần xuất đang ở trạng thái «{j.get('state')}»: {j.get('msg')}")
    return {'saved_files': _download(a['job_id'], j.get('files') or [], a['out_dir'])}


def t_cancel_job(a):
    call('POST', f"/jobs/{a['job_id']}/cancel")
    return {'ok': True}


S = lambda **p: {'type': 'object', 'properties': p, 'additionalProperties': False}
STR = lambda d: {'type': 'string', 'description': d}
TOOLS = [
    ('autopptx_whoami', 'Tài khoản AutoPPTX của khoá API và FILE TỔNG đang áp dụng. Gọi đầu tiên để kiểm tra kết nối.',
     S(), t_whoami),
    ('autopptx_list_presets', 'Danh sách mẫu slide (id dùng cho preset_id).', S(), t_list_presets),
    ('autopptx_list_backgrounds', 'Danh sách ảnh nền slide (path dùng cho background).', S(), t_list_backgrounds),
    ('autopptx_list_filters', 'Kênh / tỉnh / quận có trong FILE TỔNG — giá trị cho overrides.channel_filter, city_filter, district_filter.',
     S(), t_list_filters),
    ('autopptx_check_photos',
     'Kiểm tra thư mục ảnh trên máy TRƯỚC khi xuất: số slide, mã không có trong FILE TỔNG, mã ghép gần đúng, '
     'mã thiếu avatar. Chỉ gửi tên file, không tải ảnh lên.',
     {**S(folder=STR('Thư mục ảnh hiện trường trên máy (tên ảnh bắt đầu bằng Code_RP)'),
          preset_id=STR('Mẫu slide (tuỳ chọn)'),
          recursive={'type': 'boolean', 'description': 'Lấy cả thư mục con (mặc định có)'}),
      'required': ['folder']}, t_check_photos),
    ('autopptx_export_report',
     'Xuất báo cáo PPTX từ thư mục ảnh trên máy: tải ảnh lên, máy chủ dựng slide (avatar, bảng thông tin, '
     'đóng dấu ngày giờ/GPS), rồi tải file PPTX về out_dir. Mặc định chờ xong (vài phút với vài trăm ảnh).',
     {**S(folder=STR('Thư mục ảnh hiện trường'),
          title=STR('Tên báo cáo / tên file PPTX, vd «Báo cáo CF W45»'),
          preset_id=STR('Từ autopptx_list_presets; bỏ trống = mẫu mặc định'),
          background=STR('path ảnh nền từ autopptx_list_backgrounds'),
          overrides={'type': 'object', 'description': 'Ghi đè tuỳ chọn: n_per_slide (1-9), channel_filter, city_filter, district_filter, '
                                                      'slides_per_file (0/100/200…), fx {use_timestamp, stamp_location, minimap}, qty_show {LCD,DP,DS,GP}'},
          order_list=STR('Tuỳ chọn: đường dẫn file Excel .xlsx xếp thứ tự slide'),
          out_dir=STR('Nơi lưu PPTX (mặc định chính thư mục ảnh)'),
          wait={'type': 'boolean', 'description': 'Chờ xuất xong và tải về (mặc định true)'},
          max_wait_seconds={'type': 'integer', 'description': 'Chờ tối đa (mặc định 1500)'},
          recursive={'type': 'boolean'}),
      'required': ['folder']}, t_export_report),
    ('autopptx_job_status', 'Trạng thái một lần xuất.', {**S(job_id=STR('id lần xuất')), 'required': ['job_id']}, t_job_status),
    ('autopptx_list_jobs', '20 lần xuất gần nhất của tài khoản (file kết quả giữ 24 giờ).', S(), t_list_jobs),
    ('autopptx_download_job', 'Tải file kết quả của lần xuất đã xong về máy.',
     {**S(job_id=STR('id lần xuất'), out_dir=STR('Thư mục lưu')), 'required': ['job_id', 'out_dir']}, t_download_job),
    ('autopptx_cancel_job', 'Huỷ lần xuất đang tải ảnh / chờ / chạy.',
     {**S(job_id=STR('id lần xuất')), 'required': ['job_id']}, t_cancel_job),
]
BY_NAME = {t[0]: t for t in TOOLS}


# ─────────────────────────── MCP stdio ───────────────────────────
def reply(mid, result=None, error=None):
    msg = {'jsonrpc': '2.0', 'id': mid}
    if error is not None:
        msg['error'] = error
    else:
        msg['result'] = result
    sys.stdout.write(json.dumps(msg, ensure_ascii=False) + '\n')
    sys.stdout.flush()


def handle(req):
    mid, method, params = req.get('id'), req.get('method'), req.get('params') or {}
    if method == 'initialize':
        ver = params.get('protocolVersion') or '2024-11-05'
        return reply(mid, {'protocolVersion': ver, 'capabilities': {'tools': {}},
                           'serverInfo': {'name': 'autopptx', 'version': VERSION},
                           'instructions': 'Xuất báo cáo hình ảnh PPTX của Golden Asia. Quy trình: '
                                           'autopptx_whoami → autopptx_check_photos → autopptx_export_report.'})
    if method == 'ping':
        return reply(mid, {})
    if method == 'tools/list':
        return reply(mid, {'tools': [{'name': n, 'description': d, 'inputSchema': s}
                                     for n, d, s, _ in TOOLS]})
    if method == 'tools/call':
        name = params.get('name')
        if name not in BY_NAME:
            return reply(mid, error={'code': -32602, 'message': f'Không có công cụ {name}'})
        try:
            res = BY_NAME[name][3](params.get('arguments') or {})
            return reply(mid, {'content': [{'type': 'text', 'text': json.dumps(res, ensure_ascii=False, indent=1)}]})
        except (ApiErr, OSError, KeyError, ValueError) as e:
            return reply(mid, {'content': [{'type': 'text', 'text': f'Lỗi: {e}'}], 'isError': True})
    if mid is not None:                       # yêu cầu lạ; thông báo (không id) thì bỏ qua
        reply(mid, error={'code': -32601, 'message': f'Không hỗ trợ {method}'})


def main():
    for line in sys.stdin:
        line = line.strip()
        if not line:
            continue
        try:
            req = json.loads(line)
        except ValueError:
            continue
        for r in (req if isinstance(req, list) else [req]):
            try:
                handle(r)
            except Exception as e:            # không để server chết vì một yêu cầu
                if r.get('id') is not None:
                    reply(r.get('id'), error={'code': -32603, 'message': str(e)})


if __name__ == '__main__':
    if hasattr(sys.stdout, 'reconfigure'):
        sys.stdout.reconfigure(encoding='utf-8')
        sys.stdin.reconfigure(encoding='utf-8')
    main()
