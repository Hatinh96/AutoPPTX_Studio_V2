"""Lấy ảnh từ link chia sẻ công khai: Google Drive, OneDrive (cá nhân), SharePoint/OneDrive công ty.

Link có thể là THƯ MỤC ảnh (lấy cả thư mục con), một FILE NÉN (.zip/.rar/.7z — máy chủ tải về và
giải nén bằng bsdtar), hoặc một ảnh lẻ. File nén nằm trong thư mục cũng được giải nén.

Chỉ thư viện chuẩn. Chỉ gọi tới máy chủ của các dịch vụ trên (kể cả khi bị chuyển hướng),
để link người dùng dán vào không biến máy chủ thành công cụ gọi tới địa chỉ nội bộ.

    prov, entries = list_photos(link, workdir)   # [{'rel': 'Tuần 45/HLBAUCAT_1.jpg', 'size': 123, 'url'|'path': …}]
    data = fetch(entry)                          # bytes ảnh
"""
import base64
import hashlib
import html
import http.cookiejar
import json
import os
import re
import shutil
import subprocess
import sys
import threading
import urllib.error
import urllib.parse
import urllib.request

IMG_EXTS = ('.jpg', '.jpeg', '.png', '.webp')
ARCHIVE_EXTS = ('.zip', '.rar', '.7z', '.tar', '.tgz', '.tar.gz')
MAX_ARCHIVES = 10
MAX_ARCHIVE_BYTES = 4 * 1024 ** 3
UA = 'Mozilla/5.0 (compatible; AutoPPTX-link-import/1.0)'
MAX_FILES = 20000
MAX_FOLDERS = 2000
MAX_DEPTH = 10
GDRIVE_WORKERS = 8            # đọc song song nhiều thư mục Google Drive

_info = threading.local()     # thống kê lần đọc gần nhất của luồng này (thư mục, bỏ qua vì quá sâu)


def _note(**kw):
    d = getattr(_info, 'd', None)
    if d is not None:
        for k, v in kw.items():
            d[k] = d.get(k, 0) + v
ALLOWED_HOSTS = (
    'drive.google.com', 'docs.google.com', 'drive.usercontent.google.com', 'googleusercontent.com',
    '1drv.ms', 'onedrive.live.com', 'api-badgerp.svc.ms', 'microsoftpersonalcontent.com',
    'sharepoint.com',
)
# appId công khai mà trang web OneDrive dùng để xem link chia sẻ khi chưa đăng nhập.
ONEDRIVE_BADGER_APP = '5cbed6ac-a083-4e14-b191-b4ba07653de2'
ODP = 'https://my.microsoftpersonalcontent.com/_api/v2.0'


class LinkError(Exception):
    pass


def host_ok(url):
    u = urllib.parse.urlsplit(url)
    h = (u.hostname or '').lower()
    return u.scheme == 'https' and any(h == a or h.endswith('.' + a) for a in ALLOWED_HOSTS)


class _SafeRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        if not host_ok(newurl):
            raise LinkError('Link chuyển hướng tới trang không được hỗ trợ.')
        return super().redirect_request(req, fp, code, msg, headers, newurl)


def _opener(cookies=False):
    hs = [_SafeRedirect()]
    if cookies:
        hs.append(urllib.request.HTTPCookieProcessor(http.cookiejar.CookieJar()))
    return urllib.request.build_opener(*hs)


_OPENER = _opener()


def _get(url, headers=None, data=None, opener=None, timeout=60, limit=None):
    if not host_ok(url):
        raise LinkError('Chỉ hỗ trợ link Google Drive, OneDrive, SharePoint.')
    h = {'User-Agent': UA}
    h.update(headers or {})
    req = urllib.request.Request(url, data=data, headers=h, method='POST' if data is not None else 'GET')
    try:
        with (opener or _OPENER).open(req, timeout=timeout) as r:
            if limit:
                b = r.read(limit + 1)
                if len(b) > limit:
                    raise LinkError('File quá lớn.')
                return b
            return r.read()
    except urllib.error.HTTPError as e:
        raise LinkError(f'HTTP {e.code}') from None
    except urllib.error.URLError as e:
        raise LinkError(f'Không kết nối được: {e.reason}') from None


def _is_img(name):
    return name.lower().endswith(IMG_EXTS) and not name.startswith('.')


def _is_archive(name):
    return name.lower().endswith(ARCHIVE_EXTS) and not name.startswith('.')


def _clean_seg(s):
    s = re.sub(r'[\x00-\x1f/\\:*?"<>|]+', '_', str(s or '')).strip(' .')
    return s or '_'


def provider(link):
    h = (urllib.parse.urlsplit(link).hostname or '').lower()
    if h in ('drive.google.com', 'docs.google.com'):
        return 'gdrive'
    if h in ('1drv.ms', 'onedrive.live.com'):
        return 'onedrive'
    if h.endswith('.sharepoint.com'):
        return 'sharepoint'
    return None


def normalize(link):
    link = str(link or '').strip().strip('<>"\'')
    if link.startswith('http://'):
        link = 'https://' + link[7:]
    if not link.startswith('https://') or not provider(link):
        raise LinkError('Chỉ hỗ trợ link thư mục Google Drive, OneDrive hoặc SharePoint '
                        '(mở quyền «Bất kỳ ai có đường liên kết»).')
    return link


def list_photos_info(link, workdir=None, max_files=MAX_FILES):
    """Như list_photos, thêm info {'folders', 'skipped_deep'} (thư mục đã đọc, thư mục bỏ qua vì quá sâu)."""
    _info.d = {'folders': 0, 'skipped_deep': 0, 'renamed_dups': 0}
    try:
        p, out = list_photos(link, workdir, max_files)
        return p, out, dict(_info.d)
    finally:
        _info.d = None


def list_photos(link, workdir=None, max_files=MAX_FILES):
    """(nhà cung cấp, [ảnh]). File nén được tải + giải nén vào workdir (dùng lại nếu đã có)."""
    link = normalize(link)
    p = provider(link)
    out = {'gdrive': _gdrive_list, 'onedrive': _onedrive_list, 'sharepoint': _sharepoint_list}[p](link, max_files)
    if any(e.get('archive') for e in out):
        if not workdir:
            raise LinkError('Link có file nén — cần thư mục tạm để giải nén.')
        out = _expand_archives(out, workdir, max_files)
    out.sort(key=lambda e: e['rel'].lower())
    return p, _dedupe_names(out)


def _dedupe_names(entries):
    """Google Drive cho 2 file CÙNG TÊN trong một thư mục (vd ảnh tuần trước còn sót + ảnh mới). Trước đây tấm sau
    bị bỏ âm thầm; giờ giữ cả hai: tấm sau đổi thành «HL1 (1) (2).jpg» (vẫn đúng mã), ghi renamed_from."""
    seen = {e['rel'].casefold() for e in entries}
    used, out = set(), []
    for e in entries:
        key = e['rel'].casefold()
        if key in used:
            stem, dot, ext = e['rel'].rpartition('.')
            stem, ext = (stem, '.' + ext) if dot else (e['rel'], '')
            k = 2
            while f'{stem} ({k}){ext}'.casefold() in seen:
                k += 1
            new = f'{stem} ({k}){ext}'
            seen.add(new.casefold())
            e = {**e, 'rel': new, 'renamed_from': e['rel']}
            key = new.casefold()
            _note(renamed_dups=1)
        used.add(key)
        out.append(e)
    return out


def fetch(entry, limit=64 * 1024 * 1024):
    if entry.get('path'):
        with open(entry['path'], 'rb') as f:
            b = f.read(limit + 1)
        if len(b) > limit:
            raise LinkError('File quá lớn.')
        return b
    return _get(entry['url'], entry.get('headers'), opener=entry.get('opener'), timeout=180, limit=limit)


def fetch_head(entry, n=196608):
    """Chỉ đọc n byte đầu (đủ phần EXIF của ảnh JPEG) — để đếm ảnh có GPS / ngày chụp mà không tải cả ảnh."""
    if entry.get('path'):
        with open(entry['path'], 'rb') as f:
            return f.read(n)
    url = entry['url']
    if not host_ok(url):
        raise LinkError('Chỉ hỗ trợ link Google Drive, OneDrive, SharePoint.')
    h = {'User-Agent': UA, 'Range': f'bytes=0-{n - 1}'}
    h.update(entry.get('headers') or {})
    try:
        with (entry.get('opener') or _OPENER).open(urllib.request.Request(url, headers=h), timeout=30) as r:
            return r.read(n)                 # máy chủ bỏ qua Range thì vẫn chỉ đọc n byte rồi đóng
    except urllib.error.HTTPError as e:
        raise LinkError(f'HTTP {e.code}') from None
    except urllib.error.URLError as e:
        raise LinkError(f'Không kết nối được: {e.reason}') from None


DOC_EXTS = ('.xlsx', '.xlsm')


def fetch_document(link, exts=DOC_EXTS, limit=30 * 1024 * 1024):
    """Tải MỘT file tài liệu (vd Excel list bán hàng) từ link chia sẻ → (tên file, bytes).

    Google Sheets được xuất ra .xlsx. Link phải là file (không phải thư mục), chia sẻ «Bất kỳ ai có liên kết».
    """
    link = normalize(link)
    p = provider(link)
    if p == 'gdrive':
        u = urllib.parse.urlsplit(link)
        m = re.search(r'/spreadsheets/d/([A-Za-z0-9_-]{10,})', u.path)
        if m:
            data = _get(f'https://docs.google.com/spreadsheets/d/{m.group(1)}/export?format=xlsx',
                        timeout=120, limit=limit)
            if not data.startswith(b'PK'):
                raise LinkError('Không tải được Google Sheets — bật chia sẻ «Bất kỳ ai có đường liên kết».')
            return 'Google Sheets.xlsx', data
        fid = _gdrive_file_id(link)
        if not fid:
            raise LinkError('Gửi link của FILE Excel (không phải thư mục).')
        req = urllib.request.Request(_gdrive_dl(fid), headers={'User-Agent': UA})
        try:
            with _OPENER.open(req, timeout=120) as r:
                cd = r.headers.get('Content-Disposition') or ''
                data = r.read(limit + 1)
        except urllib.error.HTTPError as e:
            raise LinkError(f'Không mở được file Google Drive (HTTP {e.code}) — bật chia sẻ.') from None
        except urllib.error.URLError as e:
            raise LinkError(f'Không kết nối được: {e.reason}') from None
        mm = re.search(r"filename\*=UTF-8''([^;]+)", cd) or re.search(r'filename="([^"]+)"', cd)
        name = urllib.parse.unquote(mm.group(1)).strip() if mm else 'list.xlsx'
    elif p == 'onedrive':
        try:
            tok = _json('https://api-badgerp.svc.ms/v1.0/token', {'Content-Type': 'application/json'},
                        json.dumps({'appId': ONEDRIVE_BADGER_APP}).encode())['token']
        except (LinkError, KeyError) as e:
            raise LinkError(f'Không lấy được quyền đọc OneDrive ({e}).') from None
        h = {'Authorization': 'Badger ' + tok, 'Prefer': 'autoredeem'}
        item = _json(f'{ODP}/shares/{_share_id(link)}/driveitem', h)
        if 'file' not in item or not item.get('@content.downloadUrl'):
            raise LinkError('Gửi link của FILE Excel (không phải thư mục).')
        name = item.get('name') or 'list.xlsx'
        data = _get(item['@content.downloadUrl'], timeout=120, limit=limit)
    else:
        raise LinkError('File trên SharePoint chưa hỗ trợ — gửi file Excel trực tiếp cho AI, hoặc để trên '
                        'Google Drive / OneDrive cá nhân.')
    if len(data) > limit:
        raise LinkError('File quá lớn.')
    if not name.lower().endswith(tuple(exts)) or not data.startswith(b'PK'):
        raise LinkError(f'«{name}» không phải file Excel .xlsx.')
    return name, data


# ─────────────────────────── file nén ───────────────────────────
_locks = {}
_locks_guard = threading.Lock()


def _bsdtar():
    exe = shutil.which('bsdtar')
    if not exe and sys.platform == 'win32':         # tar.exe của Windows chính là bsdtar
        w = os.path.join(os.environ.get('SystemRoot', r'C:\Windows'), 'System32', 'tar.exe')
        exe = w if os.path.isfile(w) else None
    if not exe:
        raise LinkError('Máy chủ chưa cài bsdtar (gói libarchive-tools) để giải nén.')
    return exe


def _download_to(url, dst, opener=None, limit=MAX_ARCHIVE_BYTES):
    if not host_ok(url):
        raise LinkError('Chỉ hỗ trợ link Google Drive, OneDrive, SharePoint.')
    req = urllib.request.Request(url, headers={'User-Agent': UA})
    tmp = dst + '.part'
    n = 0
    try:
        with (opener or _OPENER).open(req, timeout=120) as r, open(tmp, 'wb') as f:
            if (r.headers.get('Content-Type') or '').startswith('text/html'):
                raise LinkError('File chưa mở quyền «Bất kỳ ai có liên kết» (trả về trang đăng nhập).')
            while True:
                chunk = r.read(1 << 20)
                if not chunk:
                    break
                n += len(chunk)
                if n > limit:
                    raise LinkError(f'File nén quá {limit // 1024 ** 3} GB.')
                f.write(chunk)
        os.replace(tmp, dst)
    except urllib.error.HTTPError as e:
        raise LinkError(f'HTTP {e.code}') from None
    except urllib.error.URLError as e:
        raise LinkError(f'Không kết nối được: {e.reason}') from None
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)
    return n


def _list_sizes(exe, arc, env):
    """Tổng dung lượng sau giải nén (chặn file nén «bom»). None nếu không đọc được."""
    p = subprocess.run([exe, '-tvf', arc], capture_output=True, env=env, timeout=300)
    total = 0
    for line in p.stdout.decode('utf-8', 'replace').splitlines():
        m = re.match(r'^\S+\s+\d+\s+\S+\s+\S+\s+(\d+)\s', line)
        if m:
            total += int(m.group(1))
    return total if p.stdout else None


def _extract(entry, workdir):
    """Tải + giải nén 1 file nén vào workdir/x-<khoá>/ (làm 1 lần; kiểm tra rồi xuất dùng lại)."""
    key = hashlib.sha256(f"{entry['rel']}|{entry.get('size')}|{entry.get('key', '')}".encode()).hexdigest()[:16]
    xdir = os.path.join(workdir, 'x-' + key)
    ok = xdir + '.ok'
    with _locks_guard:
        lock = _locks.setdefault(ok, threading.Lock())
    with lock:
        if os.path.isfile(ok):
            return xdir
        os.makedirs(workdir, exist_ok=True)
        arc = os.path.join(workdir, 'a-' + key + os.path.splitext(entry['rel'])[1].lower())
        _download_to(entry['url'], arc, entry.get('opener'))
        exe = _bsdtar()
        env = {**os.environ, 'LC_ALL': 'C.UTF-8', 'LANG': 'C.UTF-8'}
        try:
            total = _list_sizes(exe, arc, env)
            if total is not None and total > MAX_ARCHIVE_BYTES:
                raise LinkError(f"{entry['rel']}: giải nén ra quá {MAX_ARCHIVE_BYTES // 1024 ** 3} GB.")
            shutil.rmtree(xdir, ignore_errors=True)
            os.makedirs(xdir)
            p = subprocess.run([exe, '-xf', arc, '-C', xdir], capture_output=True, env=env, timeout=900)
        finally:
            try:
                os.remove(arc)
            except OSError:
                pass
        n_img = sum(1 for _, _, fs in os.walk(xdir) for f in fs if _is_img(f))
        if p.returncode and not n_img:
            err = p.stderr.decode('utf-8', 'replace').strip().splitlines()[-1:] or ['']
            raise LinkError(f"Không giải nén được {entry['rel']} (có mật khẩu hoặc file hỏng?): {err[0][:160]}")
        open(ok, 'w').close()
        return xdir


def _expand_archives(entries, workdir, max_files):
    arcs = [e for e in entries if e.get('archive')]
    if len(arcs) > MAX_ARCHIVES:
        raise LinkError(f'Quá {MAX_ARCHIVES} file nén trong link — gửi link nhỏ hơn.')
    out = [e for e in entries if not e.get('archive')]
    for e in arcs:
        xdir = _extract(e, workdir)
        parent = e['rel'].rsplit('/', 1)[0] + '/' if '/' in e['rel'] else ''
        # Nhiều file nén: thêm tên file nén làm thư mục để ảnh trùng tên không đè nhau.
        if len(arcs) > 1:
            stem = re.sub(r'(\.tar)?\.[^.]+$', '', e['rel'].rsplit('/', 1)[-1], flags=re.I)
            parent += _clean_seg(stem) + '/'
        for root, dirs, files in os.walk(xdir):
            dirs[:] = sorted(d for d in dirs if not d.startswith(('.', '__MACOSX')))
            for fn in sorted(files):
                if not _is_img(fn):
                    continue
                full = os.path.join(root, fn)
                rel = os.path.relpath(full, xdir).replace(os.sep, '/')
                rel = '/'.join(_clean_seg(x) for x in rel.split('/'))
                out.append({'rel': parent + rel, 'size': os.path.getsize(full), 'path': full})
                if len(out) > max_files:
                    raise LinkError(f'Quá {max_files} ảnh trong link — chia nhỏ báo cáo.')
    if not out:
        raise LinkError('File nén không có ảnh .jpg/.png/.webp.')
    return out


# ─────────────────────────── Google Drive ───────────────────────────
_GD_ID = re.compile(r'[A-Za-z0-9_-]{10,}')
_GD_ENTRY = re.compile(
    r'<div class="flip-entry" id="entry-([A-Za-z0-9_-]+)".*?<a href="([^"]+)".*?'
    r'<div class="flip-entry-title">(.*?)</div>', re.S)


def _gdrive_folder_id(link):
    u = urllib.parse.urlsplit(link)
    m = re.search(r'/folders/([A-Za-z0-9_-]{10,})', u.path)
    if m:
        return m.group(1)
    q = dict(urllib.parse.parse_qsl(u.query))
    if q.get('id') and _GD_ID.fullmatch(q['id']) and '/file/' not in u.path:
        return q['id']
    if '/file/d/' in u.path or '/document/' in u.path:
        raise LinkError('Đây là link một file — gửi link THƯ MỤC ảnh trên Google Drive.')
    raise LinkError('Không đọc được mã thư mục trong link Google Drive.')


def _gdrive_file_id(link):
    m = re.search(r'/file/d/([A-Za-z0-9_-]{10,})', urllib.parse.urlsplit(link).path)
    return m.group(1) if m else None


def _gdrive_dl(fid):
    return f'https://drive.usercontent.google.com/download?id={fid}&export=download&confirm=t'


def _gdrive_file(fid):
    """Link 1 file: hỏi tên + dung lượng (tải 1 byte) để biết là ảnh hay file nén."""
    req = urllib.request.Request(_gdrive_dl(fid), headers={'User-Agent': UA, 'Range': 'bytes=0-0'})
    try:
        with _OPENER.open(req, timeout=60) as r:
            cd, ct, cr = (r.headers.get('Content-Disposition') or '', r.headers.get('Content-Type') or '',
                          r.headers.get('Content-Range') or '')
    except urllib.error.HTTPError as e:
        raise LinkError('Không mở được file Google Drive — bật chia sẻ «Bất kỳ ai có đường liên kết» '
                        f'(HTTP {e.code}).') from None
    except urllib.error.URLError as e:
        raise LinkError(f'Không kết nối được: {e.reason}') from None
    m = re.search(r"filename\*=UTF-8''([^;]+)", cd) or re.search(r'filename="([^"]+)"', cd)
    if ct.startswith('text/html') or not m:
        raise LinkError('Không mở được file Google Drive — bật chia sẻ «Bất kỳ ai có đường liên kết».')
    name = urllib.parse.unquote(m.group(1)).strip()
    tail = cr.rsplit('/', 1)[-1]
    e = {'rel': _clean_seg(name), 'size': int(tail) if tail.isdigit() else None, 'url': _gdrive_dl(fid), 'key': fid}
    if _is_archive(name):
        return [{**e, 'archive': True}]
    if _is_img(name):
        return [e]
    raise LinkError(f'«{name}» không phải ảnh hay file nén (.zip/.rar/.7z).')


def _gdrive_list(link, max_files):
    fid = _gdrive_file_id(link)
    if fid:
        return _gdrive_file(fid)
    from concurrent.futures import ThreadPoolExecutor
    root = _gdrive_folder_id(link)
    try:
        page = _get(f'https://drive.google.com/embeddedfolderview?id={root}').decode('utf-8', 'replace')
    except LinkError as e:
        raise LinkError('Không mở được thư mục Google Drive — bật chia sẻ «Bất kỳ ai có đường liên kết» '
                        f'({e}).') from None
    if 'flip-entries' not in page:
        raise LinkError('Không mở được thư mục Google Drive — bật chia sẻ «Bất kỳ ai có đường liên kết».')
    out, seen = [], {root}
    pages = [(page, '', 0)]

    def read(item):
        fid, prefix, depth = item
        try:
            return _get(f'https://drive.google.com/embeddedfolderview?id={fid}').decode('utf-8', 'replace'), prefix, depth
        except LinkError:
            return None, prefix, depth

    with ThreadPoolExecutor(GDRIVE_WORKERS) as ex:
        while pages:                           # mỗi vòng = một tầng thư mục, đọc song song
            nxt = []
            for pg, prefix, depth in pages:
                if pg is None:
                    continue
                _note(folders=1)
                for eid, href, title in _GD_ENTRY.findall(pg):
                    name = html.unescape(re.sub(r'<[^>]+>', '', title)).strip()
                    if '/folders/' in href:
                        if eid in seen:
                            continue
                        if depth >= MAX_DEPTH:
                            _note(skipped_deep=1)
                            continue
                        seen.add(eid)
                        if len(seen) > MAX_FOLDERS:
                            raise LinkError(f'Quá {MAX_FOLDERS} thư mục con — gửi link thư mục nhỏ hơn '
                                            '(hoặc gửi nhiều link, mỗi link một nhóm plan).')
                        nxt.append((eid, prefix + _clean_seg(name) + '/', depth + 1))
                    elif _is_img(name) or _is_archive(name):
                        out.append({'rel': prefix + _clean_seg(name), 'size': None, 'url': _gdrive_dl(eid),
                                    'key': eid, 'archive': _is_archive(name)})
                        if len(out) > max_files:
                            raise LinkError(f'Quá {max_files} ảnh trong link — chia nhỏ báo cáo.')
            pages = list(ex.map(read, nxt))
    return out


# ─────────────────────────── OneDrive cá nhân ───────────────────────────
def _share_id(link):
    q = dict(urllib.parse.parse_qsl(urllib.parse.urlsplit(link).query))
    if q.get('redeem'):                       # onedrive.live.com/?redeem=<base64 của link 1drv.ms>
        return 'u!' + q['redeem'].rstrip('=').replace('+', '-').replace('/', '_')
    b = base64.urlsafe_b64encode(link.encode('utf-8')).decode().rstrip('=')
    return 'u!' + b


def _json(url, headers=None, data=None, opener=None):
    try:
        return json.loads(_get(url, headers, data, opener=opener).decode('utf-8'))
    except ValueError:
        raise LinkError('Phản hồi không đọc được.') from None


def _onedrive_walk(item_url, children_url, headers, opener, max_files):
    """item_url → mục gốc; children_url(drive_id, item_id) → URL danh sách con."""
    root = _json(item_url, headers, opener=opener)
    if 'folder' not in root:
        name = root.get('name', '')
        if (_is_img(name) or _is_archive(name)) and root.get('@content.downloadUrl'):
            return [{'rel': _clean_seg(name), 'size': root.get('size'), 'key': root.get('id', ''),
                     'url': root['@content.downloadUrl'], 'opener': opener, 'archive': _is_archive(name)}]
        raise LinkError(f'«{name}» không phải thư mục ảnh, ảnh hay file nén (.zip/.rar/.7z).')
    drive = (root.get('parentReference') or {}).get('driveId')
    out, n_folders = [], 0
    todo = [(root['id'], '', 0)]
    while todo:
        iid, prefix, depth = todo.pop(0)
        n_folders += 1
        _note(folders=1)
        if n_folders > MAX_FOLDERS:
            raise LinkError(f'Quá {MAX_FOLDERS} thư mục con — gửi link thư mục nhỏ hơn '
                            '(hoặc gửi nhiều link, mỗi link một nhóm plan).')
        url = children_url(drive, iid)
        while url:
            d = _json(url, headers, opener=opener)
            for it in d.get('value') or []:
                name = it.get('name') or ''
                if 'folder' in it:
                    if depth < MAX_DEPTH:
                        todo.append((it['id'], prefix + _clean_seg(name) + '/', depth + 1))
                    else:
                        _note(skipped_deep=1)
                elif (_is_img(name) or _is_archive(name)) and it.get('@content.downloadUrl'):
                    out.append({'rel': prefix + _clean_seg(name), 'size': it.get('size'), 'key': it.get('id', ''),
                                'url': it['@content.downloadUrl'], 'opener': opener,
                                'archive': _is_archive(name)})
                    if len(out) > max_files:
                        raise LinkError(f'Quá {max_files} ảnh trong link — chia nhỏ báo cáo.')
            url = d.get('@odata.nextLink')
    return out


def _onedrive_list(link, max_files):
    try:
        tok = _json('https://api-badgerp.svc.ms/v1.0/token', {'Content-Type': 'application/json'},
                    json.dumps({'appId': ONEDRIVE_BADGER_APP}).encode())['token']
    except (LinkError, KeyError) as e:
        raise LinkError(f'Không lấy được quyền đọc OneDrive ({e}).') from None
    h = {'Authorization': 'Badger ' + tok, 'Prefer': 'autoredeem'}
    sid = _share_id(link)
    try:
        return _onedrive_walk(
            f'{ODP}/shares/{sid}/driveitem',
            lambda drive, iid: f'{ODP}/drives/{drive}/items/{iid}/children?$top=500',
            h, None, max_files)
    except LinkError as e:
        raise LinkError('Không mở được thư mục OneDrive — bật chia sẻ «Bất kỳ ai có liên kết» '
                        f'(không cần đăng nhập) ({e}).') from None


# ─────────────────────────── SharePoint / OneDrive công ty ───────────────────────────
def _sharepoint_list(link, max_files):
    op = _opener(cookies=True)
    try:
        _get(link, opener=op)                 # mở link khách → nhận cookie truy cập ẩn danh
    except LinkError:
        pass
    host = urllib.parse.urlsplit(link).hostname
    m = re.search(r'/(personal|sites|teams)/([^/?#]+)', link)
    site = f'https://{host}/{m.group(1)}/{m.group(2)}' if m else f'https://{host}'
    sid = _share_id(link)
    h = {'Accept': 'application/json', 'Prefer': 'redeemSharingLink'}
    try:
        return _onedrive_walk(
            f'{site}/_api/v2.0/shares/{sid}/driveItem',
            lambda drive, iid: f'{site}/_api/v2.0/drives/{drive}/items/{iid}/children?$top=500',
            h, op, max_files)
    except LinkError as e:
        raise LinkError('Không mở được thư mục SharePoint/OneDrive công ty. Công ty có thể chặn link '
                        '«Bất kỳ ai» — thử Google Drive hoặc OneDrive cá nhân '
                        f'({e}).') from None
