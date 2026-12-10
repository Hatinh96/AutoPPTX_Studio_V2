#!/usr/bin/env python3
"""AutoPPTX Studio — máy chủ kho tài nguyên (thay Supabase).

Lưu FILE TỔNG Excel, kho avatar (ảnh theo mã RP), ảnh nền và tài khoản người dùng
trên VPS của công ty. Chỉ dùng thư viện chuẩn Python; Pillow (thu nhỏ avatar) và
openpyxl (đối chiếu mã RP ↔ avatar) là tuỳ chọn.

Chạy:
    python3 autopptx_server.py                      # phục vụ API (mặc định)
    python3 autopptx_server.py reindex              # quét lại thư mục store/ vào DB
    python3 autopptx_server.py create-admin EMAIL [TÊN]   # in mật khẩu tạm 1 lần
    python3 autopptx_server.py set-password EMAIL   # in mật khẩu tạm mới

Biến môi trường:
    AP_DATA          thư mục dữ liệu (mặc định ./data)
    AP_BIND, AP_PORT nơi lắng nghe (127.0.0.1:8780)
    AP_ACCEL_PREFIX  nếu đặt (vd /pptx-store/), file trả qua nginx X-Accel-Redirect
    AP_URL_PREFIX    tiền tố đường dẫn phía nginx (vd /pptx) — máy chủ tự bỏ đi
    AP_COOKIE_PATH   Path cookie phiên cho trang quản trị (mặc định /)
    AP_COOKIE_SECURE 1 = cookie Secure (bật khi chạy sau HTTPS)
    AP_PUBLIC_URL    địa chỉ công khai (OAuth, link tải); nhiều tên miền thì cách nhau bởi dấu cách
    AP_AVATAR_MAX_PX cạnh dài tối đa của avatar khi lưu (1600; 0 = giữ nguyên)
    AP_MAX_UPLOAD_MB giới hạn 1 file tải lên (64)

Đường dẫn API (nginx chuyển /pptx/… → /…):
    GET  /                       trang quản trị web
    GET  /api/health
    GET  /api/downloads                  bản cài app máy tính (công khai) → /download/<tên file>
    POST /api/login              {email, password} → {token, user}
    POST /api/logout
    GET  /api/me
    POST /api/me/password        {old, new}
    GET  /api/manifest/avatars   danh sách avatar (path, size, sha, src_sha, code, updated_at)
    GET  /api/manifest/backgrounds   nền chung + nền riêng của mình
    GET  /api/files/<kind>/<path>    tải file
    PUT  /api/files/<kind>/<path>    đẩy file (avatar: admin; nền: shared/ admin, users/<id>/ chủ)
    DELETE /api/files/<kind>/<path>
    GET  /api/excel/meta         FILE TỔNG đang áp cho mình (riêng nếu có, không thì chung)
    GET  /api/excel/file
    PUT  /api/excel?target=me|all|<id>   header X-File-Name (percent-encoded)
    GET  /api/admin/users        POST /api/admin/users      DELETE /api/admin/users/<id>
    POST /api/admin/users/<id>/password   → mật khẩu tạm mới
    GET  /api/admin/stats
    GET  /api/admin/report[?owner=shared|<id>]   đối chiếu mã RP ↔ avatar
"""
import base64
import datetime
import hashlib
import hmac
import html
import io
import json
import os
import re
import secrets
import shutil
import sqlite3
import sys
import threading
import time
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

HERE = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.abspath(os.environ.get('AP_DATA') or os.path.join(HERE, 'data'))
STORE = os.path.join(DATA, 'store')
JOBS = os.path.join(DATA, 'jobs')
DB_PATH = os.path.join(DATA, 'autopptx.db')
BIND = os.environ.get('AP_BIND', '127.0.0.1')
PORT = int(os.environ.get('AP_PORT', '8780'))
ACCEL_PREFIX = os.environ.get('AP_ACCEL_PREFIX', '').strip()
ACCEL_JOBS = os.environ.get('AP_ACCEL_JOBS', '').strip()       # vd /pptx-jobs/
# Xuất PPTX trên máy chủ (bản web)
JOB_MAX_GB = float(os.environ.get('AP_JOB_MAX_GB', '4'))       # tối đa ảnh 1 lần xuất
JOB_KEEP_HOURS = float(os.environ.get('AP_JOB_KEEP_HOURS', '24'))
JOB_WORKERS = max(1, int(os.environ.get('AP_JOB_WORKERS', '2')))   # số báo cáo xuất cùng lúc; còn lại xếp hàng
DISK_RESERVE_GB = float(os.environ.get('AP_DISK_RESERVE_GB', '5'))
# lần xuất kẹt ở bước tải ảnh lên (trình duyệt lỗi / đóng tab giữa chừng): tự huỷ sau từng này phút không nhận thêm ảnh
UPLOAD_STALL_MIN = float(os.environ.get('AP_UPLOAD_STALL_MIN', '20'))
RENDER_PY = os.environ.get('AP_RENDER_PYTHON') or sys.executable
URL_PREFIX = os.environ.get('AP_URL_PREFIX', '').strip().rstrip('/')
# Địa chỉ công khai — cho OAuth / link tải; trống = đoán từ Host. Nhiều tên miền thì cách nhau bởi
# dấu cách (vd «https://tos.goldenasia.vn/pptx https://pptx.example.vn/pptx»): chọn địa chỉ
# trùng Host của yêu cầu, không trùng thì lấy địa chỉ đầu.
PUBLIC_URLS = [u.rstrip('/') for u in os.environ.get('AP_PUBLIC_URL', '').split() if u.strip('/')]
COOKIE_PATH = os.environ.get('AP_COOKIE_PATH', '/') or '/'
COOKIE_SECURE = os.environ.get('AP_COOKIE_SECURE', '') == '1'
AVATAR_MAX_PX = int(os.environ.get('AP_AVATAR_MAX_PX', '1600') or 0)
MAX_UPLOAD = int(os.environ.get('AP_MAX_UPLOAD_MB', '64')) * 1024 * 1024

KINDS = ('avatars', 'backgrounds')
IMG_EXTS = ('.png', '.jpg', '.jpeg', '.webp')
ROLES = ('user', 'admin', 'super_admin')
SESSION_DAYS = 60
COOKIE_NAME = 'ap_session'
PBKDF2_ITER = 240_000
# Cùng quy tắc với app (cloud.py / datasource.py): bỏ hậu tố A, AA, _Ava → mã RP.
AVATAR_SUFFIX = re.compile(r'(_Ava|AA|A)$', re.IGNORECASE)

CTYPES = {'.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg',
          '.webp': 'image/webp',
          '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}

try:
    from PIL import Image, ImageOps
except Exception:          # Pillow là tuỳ chọn: thiếu thì lưu nguyên ảnh.
    Image = ImageOps = None


# ═══════════════════════════ tiện ích ═══════════════════════════
def now_iso():
    return datetime.datetime.now(datetime.timezone.utc).replace(microsecond=0).isoformat()


def sha256_bytes(b):
    return hashlib.sha256(b).hexdigest()


def sha256_file(path):
    h = hashlib.sha256()
    with open(path, 'rb') as f:
        for chunk in iter(lambda: f.read(1 << 20), b''):
            h.update(chunk)
    return h.hexdigest()


def hash_password(pw):
    salt = secrets.token_bytes(16)
    dk = hashlib.pbkdf2_hmac('sha256', pw.encode('utf-8'), salt, PBKDF2_ITER)
    return f'pbkdf2${PBKDF2_ITER}${salt.hex()}${dk.hex()}'


def check_password(pw, stored):
    try:
        algo, it, salt, want = (stored or '').split('$')
        if algo != 'pbkdf2':
            return False
        dk = hashlib.pbkdf2_hmac('sha256', (pw or '').encode('utf-8'),
                                 bytes.fromhex(salt), int(it))
        return hmac.compare_digest(dk.hex(), want)
    except Exception:
        return False


def new_temp_password():
    # Dễ đọc qua điện thoại: bỏ ký tự dễ nhầm (0/O, 1/l/I).
    alphabet = 'abcdefghjkmnpqrstuvwxyzABCDEFGHJKMNPQRSTUVWXYZ23456789'
    return ''.join(secrets.choice(alphabet) for _ in range(12))


def avatar_code(rel_path):
    stem = os.path.splitext(os.path.basename(rel_path))[0].strip().upper()
    return AVATAR_SUFFIX.sub('', stem).strip() or stem


def clean_rel(path, kind):
    """Chuẩn hoá đường dẫn tương đối; None nếu không an toàn / sai loại file."""
    p = unicodedata.normalize('NFC', str(path or '')).replace('\\', '/').strip('/')
    parts = [s.strip() for s in p.split('/')]
    if not parts or any(s in ('', '.', '..') for s in parts):
        return None
    if any(ch in s for s in parts for ch in '\x00:*?"<>|') or any(s.startswith('.') for s in parts):
        return None
    if len(parts) > 8 or len(p) > 400:
        return None
    if not parts[-1].lower().endswith(IMG_EXTS):
        return None
    if kind == 'backgrounds':
        if parts[0] == 'shared' and len(parts) >= 2:
            pass
        elif parts[0] == 'users' and len(parts) >= 3 and parts[1].isdigit():
            pass
        else:
            return None
    return '/'.join(parts)


def store_path(kind, rel):
    return os.path.join(STORE, kind, *rel.split('/'))


def atomic_write(path, data):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    tmp = f'{path}.{secrets.token_hex(4)}.part'
    with open(tmp, 'wb') as f:
        f.write(data)
    os.replace(tmp, path)


def shrink_avatar(data, ext):
    """Thu nhỏ avatar quá lớn (giữ định dạng). Trả bytes gốc nếu không lợi hơn."""
    if not AVATAR_MAX_PX or Image is None:
        return data
    try:
        im = Image.open(io.BytesIO(data))
        im.load()
        if max(im.size) <= AVATAR_MAX_PX and len(data) <= 900_000:
            return data
        im = ImageOps.exif_transpose(im)
        im.thumbnail((AVATAR_MAX_PX, AVATAR_MAX_PX), Image.Resampling.LANCZOS)
        out = io.BytesIO()
        e = ext.lower()
        if e in ('.jpg', '.jpeg'):
            if im.mode not in ('RGB', 'L'):
                im = im.convert('RGB')
            im.save(out, 'JPEG', quality=85, optimize=True, progressive=True)
        elif e == '.png':
            im.save(out, 'PNG', optimize=True)
        elif e == '.webp':
            im.save(out, 'WEBP', quality=85)
        else:
            return data
        b = out.getvalue()
        return b if 0 < len(b) < len(data) else data
    except Exception:
        return data


# ═══════════════════════════ cơ sở dữ liệu ═══════════════════════════
SCHEMA = """
CREATE TABLE IF NOT EXISTS users (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    email TEXT NOT NULL UNIQUE COLLATE NOCASE,
    name TEXT NOT NULL DEFAULT '',
    role TEXT NOT NULL DEFAULT 'user',
    pass_hash TEXT NOT NULL DEFAULT '',
    must_change INTEGER NOT NULL DEFAULT 1,
    disabled INTEGER NOT NULL DEFAULT 0,
    created_at TEXT NOT NULL,
    last_login TEXT
);
CREATE TABLE IF NOT EXISTS sessions (
    token_hash TEXT PRIMARY KEY,
    user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    created_at TEXT NOT NULL,
    last_seen REAL NOT NULL,
    expires REAL NOT NULL,
    client TEXT
);
CREATE TABLE IF NOT EXISTS files (
    kind TEXT NOT NULL,
    path TEXT NOT NULL,
    size INTEGER NOT NULL,
    sha TEXT NOT NULL,
    src_sha TEXT NOT NULL,
    code TEXT NOT NULL DEFAULT '',
    updated_at TEXT NOT NULL,
    updated_by INTEGER,
    PRIMARY KEY (kind, path)
);
CREATE TABLE IF NOT EXISTS excel (
    owner TEXT PRIMARY KEY,
    file_name TEXT NOT NULL,
    size INTEGER NOT NULL,
    sha TEXT NOT NULL,
    updated_at TEXT NOT NULL,
    updated_by INTEGER
);
CREATE TABLE IF NOT EXISTS audit (
    ts TEXT NOT NULL,
    user_id INTEGER,
    action TEXT NOT NULL,
    detail TEXT
);
CREATE TABLE IF NOT EXISTS presets (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    owner TEXT NOT NULL,              -- 'shared' hoặc id người dùng
    name TEXT NOT NULL,
    data TEXT NOT NULL,               -- JSON {layout, opts}
    updated_at TEXT NOT NULL,
    updated_by INTEGER,
    UNIQUE (owner, name)
);
CREATE TABLE IF NOT EXISTS api_keys (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    name TEXT NOT NULL,
    prefix TEXT NOT NULL,             -- vài ký tự đầu để nhận ra khoá, không đủ để dùng
    key_hash TEXT NOT NULL UNIQUE,    -- sha256 của khoá; khoá gốc chỉ hiện 1 lần lúc tạo
    created_at TEXT NOT NULL,
    created_by INTEGER,
    last_used TEXT,
    last_used_ts REAL,
    revoked_at TEXT
);
CREATE TABLE IF NOT EXISTS jobs (
    id TEXT PRIMARY KEY,
    user_id INTEGER NOT NULL,
    title TEXT NOT NULL DEFAULT '',
    state TEXT NOT NULL,              -- uploading | queued | running | done | failed | cancelled
    created_at TEXT NOT NULL,
    created_ts REAL NOT NULL,
    finished_ts REAL,
    photos INTEGER NOT NULL DEFAULT 0,
    bytes INTEGER NOT NULL DEFAULT 0,
    msg TEXT NOT NULL DEFAULT '',
    result TEXT                       -- JSON status cuối (files, report, stats)
);
CREATE TABLE IF NOT EXISTS oauth_clients (
    client_id TEXT PRIMARY KEY,
    name TEXT NOT NULL DEFAULT '',
    redirect_uris TEXT NOT NULL DEFAULT '[]',
    secret_hash TEXT,
    created_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS kv (
    k TEXT PRIMARY KEY,
    v TEXT NOT NULL,                  -- JSON
    updated_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS agent_defaults (
    user_id INTEGER PRIMARY KEY,
    data TEXT NOT NULL,               -- JSON {preset, preset_name, background, settings, notes}
    updated_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS feature_requests (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    user_id INTEGER,
    text TEXT NOT NULL,
    source TEXT NOT NULL DEFAULT '',
    created_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS oauth_codes (
    code_hash TEXT PRIMARY KEY,
    client_id TEXT NOT NULL,
    user_id INTEGER NOT NULL,
    redirect_uri TEXT NOT NULL,
    challenge TEXT NOT NULL,
    expires REAL NOT NULL
);
"""
# Cột thêm sau (DB cũ được bổ sung lúc khởi động).
MIGRATIONS = (
    ('api_keys', 'oauth_client', 'TEXT'),     # khoá cấp qua «Kết nối» OAuth (Gemini, Claude web…)
    ('api_keys', 'refresh_hash', 'TEXT'),
    ('jobs', 'source', "TEXT NOT NULL DEFAULT ''"),   # '' = web, còn lại = tên khoá / kết nối AI
)

_write_lock = threading.Lock()


def db():
    con = sqlite3.connect(DB_PATH, timeout=30)
    con.row_factory = sqlite3.Row
    con.execute('PRAGMA foreign_keys=ON')
    return con


def init_db():
    os.makedirs(DATA, exist_ok=True)
    for k in KINDS + ('excel', 'downloads'):
        os.makedirs(os.path.join(STORE, k), exist_ok=True)
    os.makedirs(JOBS, exist_ok=True)
    con = db()
    con.execute('PRAGMA journal_mode=WAL')
    con.executescript(SCHEMA)
    for table, col, typ in MIGRATIONS:
        cols = {r[1] for r in con.execute(f'PRAGMA table_info({table})')}
        if col not in cols:
            con.execute(f'ALTER TABLE {table} ADD COLUMN {col} {typ}')
    con.commit()
    con.close()


def audit(con, uid, action, detail=''):
    con.execute('INSERT INTO audit (ts, user_id, action, detail) VALUES (?,?,?,?)',
                (now_iso(), uid, action, str(detail)[:500]))


def user_public(u):
    return {'id': u['id'], 'email': u['email'], 'name': u['name'], 'role': u['role'],
            'must_change': bool(u['must_change']), 'disabled': bool(u['disabled']),
            'last_login': u['last_login'], 'created_at': u['created_at']}


def record_file(con, kind, rel, data, src_sha, uid):
    con.execute(
        'INSERT INTO files (kind, path, size, sha, src_sha, code, updated_at, updated_by) '
        'VALUES (?,?,?,?,?,?,?,?) ON CONFLICT(kind, path) DO UPDATE SET '
        'size=excluded.size, sha=excluded.sha, src_sha=excluded.src_sha, code=excluded.code, '
        'updated_at=excluded.updated_at, updated_by=excluded.updated_by',
        (kind, rel, len(data), sha256_bytes(data), src_sha,
         avatar_code(rel) if kind == 'avatars' else '', now_iso(), uid))


def reindex():
    """Đồng bộ bảng files với thư mục store/ (sau khi chép hàng loạt bằng scp/rsync)."""
    init_db()
    con = db()
    added = updated = removed = 0
    seen = set()
    with _write_lock:
        for kind in KINDS:
            base = os.path.join(STORE, kind)
            have = {r['path']: r for r in con.execute(
                'SELECT path, size, sha FROM files WHERE kind=?', (kind,))}
            for root, _ds, fns in os.walk(base):
                for fn in fns:
                    full = os.path.join(root, fn)
                    rel_raw = os.path.relpath(full, base).replace(os.sep, '/')
                    rel = clean_rel(rel_raw, kind)
                    if not rel:
                        continue
                    if rel != rel_raw:          # tên NFD (macOS) → NFC
                        dst = store_path(kind, rel)
                        os.makedirs(os.path.dirname(dst), exist_ok=True)
                        os.replace(full, dst)
                        full = dst
                    seen.add((kind, rel))
                    size = os.path.getsize(full)
                    old = have.get(rel)
                    if old and old['size'] == size:
                        continue
                    sha = sha256_file(full)
                    if old and old['sha'] == sha:
                        continue
                    con.execute(
                        'INSERT INTO files (kind, path, size, sha, src_sha, code, updated_at) '
                        'VALUES (?,?,?,?,?,?,?) ON CONFLICT(kind, path) DO UPDATE SET '
                        'size=excluded.size, sha=excluded.sha, src_sha=excluded.src_sha, '
                        'code=excluded.code, updated_at=excluded.updated_at',
                        (kind, rel, size, sha, sha,
                         avatar_code(rel) if kind == 'avatars' else '', now_iso()))
                    if old:
                        updated += 1
                    else:
                        added += 1
            for rel in have:
                if (kind, rel) not in seen:
                    con.execute('DELETE FROM files WHERE kind=? AND path=?', (kind, rel))
                    removed += 1
        con.commit()
    con.close()
    return {'added': added, 'updated': updated, 'removed': removed}


def apply_src_map(map_path):
    """Sau khi chép hàng loạt ảnh ĐÃ thu nhỏ: ghi sha của ảnh gốc ({kind: {path: sha}})
    để lần đẩy lại từ thư mục gốc biết ảnh nào không đổi."""
    with open(map_path, 'r', encoding='utf-8') as f:
        m = json.load(f)
    con = db()
    n = 0
    with _write_lock:
        for kind, paths in m.items():
            if kind not in KINDS:
                continue
            for rel, sha in paths.items():
                cur = con.execute('UPDATE files SET src_sha=? WHERE kind=? AND path=?',
                                  (sha, kind, unicodedata.normalize('NFC', rel)))
                n += cur.rowcount
        con.commit()
    con.close()
    return n


# ═══════════════════════════ đối chiếu mã RP ═══════════════════════════
_report_cache = {}
_report_lock = threading.Lock()


def build_report(excel_path, excel_sha):
    """Dùng chính ExcelSource/AvatarIndex của app để kết quả trùng với lúc xuất PPTX."""
    con = db()
    av_ver = con.execute(
        "SELECT COUNT(*) AS n, COALESCE(MAX(updated_at),'') AS t FROM files WHERE kind='avatars'"
    ).fetchone()
    con.close()
    key = (excel_sha, av_ver['n'], av_ver['t'])
    with _report_lock:
        if key in _report_cache:
            return _report_cache[key]
    try:
        # Trên VPS: bản sao autopptx2/ nằm cạnh file này. Chạy từ repo: ở thư mục cha.
        for d in (HERE, os.path.dirname(HERE)):
            if os.path.isdir(os.path.join(d, 'autopptx2')) and d not in sys.path:
                sys.path.insert(0, d)
        from autopptx2.datasource import ExcelSource, AvatarIndex   # noqa: E402
    except Exception as e:
        return {'ok': False, 'msg': f'Máy chủ chưa có module đối chiếu: {e}'}
    src = ExcelSource()
    try:
        ok = src.load(excel_path)
    except Exception as e:
        return {'ok': False, 'msg': f'Không đọc được FILE TỔNG: {e}'}
    if not ok and not getattr(src, 'rows', None):
        return {'ok': False, 'msg': getattr(src, 'error', '') or 'Không đọc được FILE TỔNG.'}
    idx = AvatarIndex()
    idx.set_folder(os.path.join(STORE, 'avatars'))
    codes, seen = [], set()
    for r in src.rows:
        c = str(r.get('Code_RP') or '').strip().upper()
        if c and c not in seen:
            seen.add(c)
            codes.append((c, str(r.get('Name') or '').strip(), str(r.get('Channel') or '').strip()))
    base = os.path.join(STORE, 'avatars')
    used, missing, matched = set(), [], 0
    for c, name, ch in codes:
        p = idx.find(c)
        if p:
            matched += 1
            used.add(os.path.relpath(p, base).replace(os.sep, '/'))
        else:
            missing.append({'code': c, 'name': name, 'channel': ch})
    con = db()
    rows = con.execute("SELECT path, code FROM files WHERE kind='avatars' ORDER BY path").fetchall()
    con.close()
    unused = [r['path'] for r in rows if r['path'] not in used]
    by_code = {}
    for r in rows:
        by_code.setdefault(r['code'], []).append(r['path'])
    dups = [{'code': c, 'paths': ps} for c, ps in sorted(by_code.items()) if len(ps) > 1]
    res = {'ok': True, 'codes': len(codes), 'matched': matched, 'missing': missing,
           'avatars': len(rows), 'unused': unused, 'duplicates': dups,
           'generated_at': now_iso()}
    with _report_lock:
        _report_cache.clear()
        _report_cache[key] = res
    return res


# ═══════════════════════════ xuất PPTX trên máy chủ ═══════════════════════════
_job_wake = threading.Event()
_job_proc = {}            # id → Popen đang chạy
JOB_ID_RE = re.compile(r'^[a-z0-9]{16}$')

# ── bản cài ứng dụng máy tính (tải công khai ở trang đăng nhập) ──
DL_DIR = os.path.join(STORE, 'downloads')
DL_NAME_RE = re.compile(r'^[A-Za-z0-9][A-Za-z0-9_.-]{0,120}\.(?:exe|msi|zip|dmg|pkg)$')
DL_KINDS = (  # (mã, nhãn, chú thích, nhận theo tên file) — thứ tự hiển thị
    ('windows', 'Windows', 'Windows 10/11 · 64-bit', lambda n: n.endswith(('.exe', '.msi')) or 'windows' in n),
    ('mac', 'macOS', 'Universal · Apple Silicon & Intel', lambda n: 'universal' in n),
    ('mac-arm', 'macOS Apple Silicon', 'Chip M1/M2/M3/M4', lambda n: 'applesilicon' in n or 'arm64' in n),
    ('mac-intel', 'macOS Intel', 'Mac chip Intel', lambda n: 'intel' in n),
)


def list_downloads():
    """Đọc thư mục store/downloads (+ downloads.json tuỳ chọn: version, notes)."""
    meta = {}
    try:
        with open(os.path.join(DL_DIR, 'downloads.json'), encoding='utf-8') as f:
            meta = json.load(f) or {}
    except Exception:
        pass
    files = []
    try:
        names = sorted(os.listdir(DL_DIR))
    except OSError:
        names = []
    for name in names:
        full = os.path.join(DL_DIR, name)
        if not DL_NAME_RE.match(name) or not os.path.isfile(full):
            continue
        low = name.lower()
        for i, (key, label, hint, test) in enumerate(DL_KINDS):
            if test(low):
                st = os.stat(full)
                files.append({'os': key, 'label': label, 'hint': hint, 'name': name, 'size': st.st_size,
                              'updated': int(st.st_mtime), 'url': 'download/' + urllib.parse.quote(name), '_o': i})
                break
    files.sort(key=lambda f: (f['_o'], f['name']))
    for f in files:
        f.pop('_o')
    return {'ok': True, 'version': str(meta.get('version') or ''), 'notes': str(meta.get('notes') or ''),
            'files': files}


def job_dir(jid):
    return os.path.join(JOBS, jid)


def read_status(jid):
    try:
        with open(os.path.join(job_dir(jid), 'status.json'), encoding='utf-8') as f:
            return json.load(f)
    except Exception:
        return {}


def _rm_photos(jid):
    shutil.rmtree(os.path.join(job_dir(jid), 'photos'), ignore_errors=True)
    try:
        os.remove(os.path.join(job_dir(jid), 'order.xlsx'))
    except OSError:
        pass


def _finish_job(con, jid, st, rc):
    state = st.get('state')
    if state not in ('done', 'failed', 'cancelled'):
        state = 'failed'
        st['msg'] = st.get('msg') or f'Tiến trình xuất dừng bất thường (mã {rc}).'
    keep = {k: st.get(k) for k in ('files', 'report', 'stats', 'msg', 'log')}
    with _write_lock:
        con.execute('UPDATE jobs SET state=?, msg=?, finished_ts=?, result=? WHERE id=?',
                    (state, str(st.get('msg') or '')[:500], time.time(),
                     json.dumps(keep, ensure_ascii=False), jid))
        con.commit()
    _rm_photos(jid)          # ảnh gốc chỉ cần lúc dựng slide — xoá ngay cho nhẹ ổ đĩa


def job_worker():
    """Lấy job đang chờ lâu nhất, chạy trong tiến trình con. Có JOB_WORKERS luồng như vầy chạy song song."""
    import subprocess
    render = os.path.join(HERE, 'render_job.py')
    while True:
        try:
            con = db()
        except sqlite3.Error:          # thư mục dữ liệu chưa sẵn / đã bị xoá
            time.sleep(5)
            continue
        try:
            with _write_lock:          # nhiều luồng cùng lấy việc: chọn + đánh dấu phải liền nhau
                row = con.execute("SELECT id FROM jobs WHERE state='queued' "
                                  'ORDER BY created_ts LIMIT 1').fetchone()
                if row:
                    con.execute("UPDATE jobs SET state='running', msg='Đang chuẩn bị…' "
                                "WHERE id=? AND state='queued'", (row['id'],))
                    con.commit()
            if not row:
                con.close()
                _job_wake.wait(2)
                _job_wake.clear()
                continue
            jid = row['id']
            d = job_dir(jid)
            with open(os.path.join(d, 'render.log'), 'w', encoding='utf-8') as logf:
                p = subprocess.Popen([RENDER_PY, render, d], stdout=logf, stderr=subprocess.STDOUT,
                                     cwd=d, env={**os.environ, 'PYTHONIOENCODING': 'utf-8'})
                _job_proc[jid] = p
                rc = p.wait()
                _job_proc.pop(jid, None)
            _finish_job(con, jid, read_status(jid), rc)
        except Exception:
            import traceback
            traceback.print_exc()
            time.sleep(2)
        finally:
            try:
                con.close()
            except Exception:
                pass


_upload_touch = {}            # job → lần cuối nhận ảnh tải lên (để biết lần xuất nào đang kẹt)


def cancel_stalled_uploads(con, user_id=None):
    """Lần xuất tạo xong mà ảnh không lên tiếp (trình duyệt báo lỗi, đóng tab, mất mạng) nằm mãi ở «đang tải
    ảnh lên» và chiếm chỗ giới hạn 3 lần xuất chưa xong → cả tài khoản không xuất được. Quá UPLOAD_STALL_MIN
    phút không nhận thêm ảnh thì tự huỷ. Lần xuất đang lấy ảnh từ link không tính."""
    t, n = time.time(), 0
    q = "SELECT id, created_ts FROM jobs WHERE state='uploading'" + (' AND user_id=?' if user_id else '')
    for r in con.execute(q, (user_id,) if user_id else ()).fetchall():
        jid = r['id']
        if jid in _link_busy or os.path.isfile(os.path.join(job_dir(jid), 'link.json.part')):
            continue
        if t - max(r['created_ts'] or 0, _upload_touch.get(jid, 0)) < UPLOAD_STALL_MIN * 60:
            continue
        _rm_photos(jid)
        with _write_lock:
            con.execute("UPDATE jobs SET state='cancelled', msg=?, finished_ts=? WHERE id=? AND state='uploading'",
                        (f'Tải ảnh lên bị gián đoạn quá {UPLOAD_STALL_MIN:g} phút — đã tự huỷ, chọn lại ảnh rồi xuất lại.',
                         t, jid))
            con.commit()
        _upload_touch.pop(jid, None)
        n += 1
    return n


def job_janitor():
    """Dọn job cũ: kết quả sau JOB_KEEP_HOURS, job bỏ dở (chưa bấm xuất) sau 12 giờ."""
    while True:
        try:
            con = db()
            cancel_stalled_uploads(con)
            t = time.time()
            rows = con.execute(
                "SELECT id, state, created_ts, finished_ts FROM jobs WHERE "
                "(state IN ('done','failed','cancelled') AND finished_ts < ?) OR "
                "(state='uploading' AND created_ts < ?)",
                (t - JOB_KEEP_HOURS * 3600, t - 12 * 3600)).fetchall()
            for r in rows:
                shutil.rmtree(job_dir(r['id']), ignore_errors=True)
                with _write_lock:
                    con.execute('DELETE FROM jobs WHERE id=?', (r['id'],))
                    con.commit()
            con.close()
            clean_link_cache()
        except Exception:
            pass
        time.sleep(1800)


def recover_jobs():
    """Máy chủ khởi động lại giữa lúc xuất: báo lỗi để người dùng bấm xuất lại."""
    con = db()
    with _write_lock:
        for r in con.execute("SELECT id FROM jobs WHERE state='running'").fetchall():
            _rm_photos(r['id'])
        con.execute("UPDATE jobs SET state='failed', msg='Máy chủ khởi động lại khi đang xuất — "
                    "tải ảnh lên và xuất lại.', finished_ts=? WHERE state='running'", (time.time(),))
        for r in con.execute("SELECT id FROM jobs WHERE state='uploading'").fetchall():
            if os.path.isfile(os.path.join(job_dir(r['id']), 'link.json.part')):
                _rm_photos(r['id'])
                con.execute("UPDATE jobs SET state='failed', msg='Máy chủ khởi động lại khi đang lấy ảnh "
                            "từ link — xuất lại.', finished_ts=? WHERE id=?", (time.time(), r['id']))
        con.commit()
    con.close()


# ═══════════════════════════ lấy ảnh từ link Drive / OneDrive ═══════════════════════════
_link_busy = set()            # job đang lấy ảnh từ link (không nhận ảnh / bấm xuất tay)
_IMG_MAGIC = (b'\xff\xd8\xff', b'\x89PNG')


def _linkfetch():
    if HERE not in sys.path:
        sys.path.insert(0, HERE)
    import linkfetch
    return linkfetch


LINK_CACHE_HOURS = 3


# Danh sách ảnh của link đọc nền + nhớ 15 phút: AI (Gemini…) chỉ chờ mỗi lần gọi vài giây.
MCP_WAIT = 8                  # giây tối đa một công cụ MCP được chờ trước khi trả «đang chuẩn bị»
_link_lists = {}              # link → {'state': preparing|ready|error, 'ts', 'prov', 'entries', 'error'}
_link_lists_lock = threading.Lock()
LINK_LIST_TTL = 900


def link_list_async(link, wait=0.0):
    """Bắt đầu (hoặc dùng lại) việc đọc danh sách ảnh của link; chờ tối đa `wait` giây."""
    t = time.time()
    with _link_lists_lock:
        for k in [k for k, v in _link_lists.items() if t - v['ts'] > LINK_LIST_TTL]:
            _link_lists.pop(k, None)
        st = _link_lists.get(link)
        if st is None or st['state'] == 'error':
            st = _link_lists[link] = {'state': 'preparing', 'ts': t, 'done': threading.Event()}

            def run():
                LF = _linkfetch()
                try:
                    if hasattr(LF, 'list_photos_info'):
                        prov, entries, info = LF.list_photos_info(link, link_workdir(link))
                    else:
                        (prov, entries), info = LF.list_photos(link, link_workdir(link)), {}
                    st.update(state='ready', prov=prov, entries=entries, ts=time.time(), info=info,
                              exif={'state': 'checking'}, exif_done=threading.Event(),
                              dups_done=threading.Event())
                    threading.Thread(target=exif_sample, args=(st,), daemon=True, name='exif').start()
                except LF.LinkError as e:
                    st.update(state='error', error=str(e))
                except Exception as e:
                    import traceback
                    traceback.print_exc()
                    st.update(state='error', error=f'Lỗi khi đọc link: {type(e).__name__}')
                finally:
                    st['done'].set()
            threading.Thread(target=run, daemon=True, name='link-list').start()
    if wait > 0:
        st['done'].wait(wait)
    return st


EXIF_SAMPLE = 40               # số ảnh đọc thử EXIF mỗi link (rải đều)


def exif_brief(head):
    """(có GPS, có ngày chụp) từ phần đầu file JPEG — tự tìm khối APP1 'Exif', không cần cả ảnh."""
    g, date = exif_parse(head)
    return bool(g), bool(date)


def exif_parse(head):
    """((lat, lon) | None, ngày giờ chụp «YYYY:MM:DD HH:MM:SS» | None) từ phần đầu file JPEG."""
    i, n = 2, len(head)
    if head[:2] != b'\xff\xd8':
        return None, None
    while i + 4 <= n:
        if head[i] != 0xFF:
            break
        mk, ln = head[i + 1], int.from_bytes(head[i + 2:i + 4], 'big')
        if mk == 0xDA:
            break
        if mk == 0xE1 and head[i + 4:i + 10] == b'Exif\x00\x00':
            try:
                ex = Image.Exif()
                ex.load(head[i + 4:i + 2 + ln])
                date = str(ex.get_ifd(0x8769).get(36867) or ex.get(306) or '').strip('\x00 ') or None
                g = ex.get_ifd(0x8825)
                try:
                    deg = lambda v: float(v[0]) + float(v[1]) / 60 + float(v[2]) / 3600
                    lat, lon = deg(g[2]), deg(g[4])
                    if str(g.get(1, 'N')).upper().startswith('S'):
                        lat = -lat
                    if str(g.get(3, 'E')).upper().startswith('W'):
                        lon = -lon
                    gps = (lat, lon) if (lat or lon) and -90 <= lat <= 90 and -180 <= lon <= 180 else None
                except (KeyError, TypeError, ValueError, ZeroDivisionError, IndexError):
                    gps = None
                return gps, date
            except Exception:
                return None, None
        i += 2 + ln
    return None, None


def exif_sample(st):
    """Đọc EXIF của tối đa EXIF_SAMPLE ảnh JPEG (rải đều) → số ảnh có GPS / ngày chụp, cho AI cảnh báo."""
    try:
        LF = _linkfetch()
        head = getattr(LF, 'fetch_head', None) or (lambda e, n=196608: LF.fetch(e)[:n])
        jpgs = [e for e in st.get('entries') or [] if str(e.get('rel', '')).lower().endswith(('.jpg', '.jpeg'))]
        step = max(1, len(jpgs) / EXIF_SAMPLE) if jpgs else 1
        pick = [jpgs[int(k * step)] for k in range(min(EXIF_SAMPLE, len(jpgs)))]
        res = {}

        def one(e):
            try:
                res[e['rel']] = exif_brief(head(e)) if Image is not None else (False, False)
            except Exception:
                res[e['rel']] = None

        from concurrent.futures import ThreadPoolExecutor
        with ThreadPoolExecutor(6) as ex:
            list(ex.map(one, pick))
        ok = {k: v for k, v in res.items() if v is not None}
        st['exif'] = {'state': 'ready', 'checked': len(ok), 'jpg_total': len(jpgs),
                      'other_total': len(st.get('entries') or []) - len(jpgs),
                      'with_gps': sum(1 for v in ok.values() if v[0]),
                      'with_date': sum(1 for v in ok.values() if v[1]),
                      'no_gps_examples': [k for k, v in ok.items() if not v[0]][:5]}
    except Exception as e:
        st['exif'] = {'state': 'error', 'msg': type(e).__name__}
    finally:
        if st.get('exif_done'):
            st['exif_done'].set()
    geo_prefetch(st)


DUP_MAX_DIST = 5                # dấu vân dHash 64 bit lệch ≤ 5 bit = ảnh trùng / gần giống
DUP_FULL_FETCH = 400            # ảnh không có ảnh thu nhỏ EXIF: tải cả ảnh để so, tối đa bấy nhiêu ảnh / link
_ORIENT_OPS = {2: 'FLIP_LEFT_RIGHT', 3: 'ROTATE_180', 4: 'FLIP_TOP_BOTTOM', 5: 'TRANSPOSE',
               6: 'ROTATE_270', 7: 'TRANSVERSE', 8: 'ROTATE_90'}


def _tiff_thumb(t):
    """(JPEG thu nhỏ trong IFD1 | None, hướng xoay ảnh gốc) từ khối TIFF của EXIF."""
    if len(t) < 8 or t[:2] not in (b'II', b'MM'):
        return None, 1
    bo = 'little' if t[:2] == b'II' else 'big'
    u16 = lambda o: int.from_bytes(t[o:o + 2], bo)
    u32 = lambda o: int.from_bytes(t[o:o + 4], bo)
    try:
        ifd0 = u32(4)
        cnt = u16(ifd0)
        orient = 1
        for k in range(cnt):
            e = ifd0 + 2 + 12 * k
            if u16(e) == 0x0112:
                orient = u16(e + 8)
        ifd1 = u32(ifd0 + 2 + 12 * cnt)
        if not ifd1 or ifd1 + 2 > len(t):
            return None, orient
        off = ln = None
        for k in range(u16(ifd1)):
            e = ifd1 + 2 + 12 * k
            tag = u16(e)
            if tag == 0x0201:
                off = u32(e + 8)
            elif tag == 0x0202:
                ln = u32(e + 8)
        if off and ln and off + ln <= len(t) and t[off:off + 2] == b'\xff\xd8':
            return t[off:off + ln], orient
        return None, orient
    except Exception:
        return None, 1


def exif_thumb(head):
    """Ảnh thu nhỏ (~160×120) máy ảnh nhúng sẵn trong EXIF + hướng xoay — so trùng không cần tải cả ảnh."""
    i, n = 2, len(head)
    if head[:2] != b'\xff\xd8':
        return None, 1
    while i + 4 <= n:
        if head[i] != 0xFF:
            break
        mk, ln = head[i + 1], int.from_bytes(head[i + 2:i + 4], 'big')
        if mk == 0xDA:
            break
        if mk == 0xE1 and head[i + 4:i + 10] == b'Exif\x00\x00':
            return _tiff_thumb(head[i + 10:i + 2 + ln])
        i += 2 + ln
    return None, 1


def dhash(im, orient=1):
    """Dấu vân 64 bit (dHash) — bền với nén lại, thu nhỏ, chỉnh sáng nhẹ. Bỏ viền đen (ảnh thu nhỏ có letterbox)."""
    op = _ORIENT_OPS.get(orient)
    if op:
        im = im.transpose(getattr(Image.Transpose, op))
    g = im.convert('L')
    box = g.point(lambda v: 255 if v > 18 else 0).getbbox()
    if box and (box[2] - box[0]) * (box[3] - box[1]) >= 0.5 * g.width * g.height:
        g = g.crop(box)
    px = list(g.resize((9, 8), Image.Resampling.BOX).tobytes())
    if max(px) - min(px) < 10:              # ảnh gần như một màu (đen / trắng): không so — dễ báo trùng nhầm
        return None
    v = 0
    for r in range(8):
        for c in range(8):
            v = (v << 1) | (px[r * 9 + c] < px[r * 9 + c + 1])
    return v


def _dt_sec(dt):
    try:
        return datetime.datetime.strptime(str(dt)[:19], '%Y:%m:%d %H:%M:%S').timestamp()
    except (TypeError, ValueError):
        return None


def find_duplicates(hashes, code_of, dt_of=None, max_dist=DUP_MAX_DIST):
    """{rel: hash} → nhóm ảnh trùng.

    - CÙNG MỘT TẤM ẢNH (trùng giờ chụp; hoặc mất EXIF mà dấu vân gần như y hệt): báo cả cùng điểm lẫn khác điểm.
    - CÙNG KHUNG CẢNH nhưng chụp lúc khác: cùng điểm là bình thường (chụp 1 màn hình cho nhiều chiến dịch) —
      KHÔNG báo; khác điểm → báo «nghi đặt nhầm mã» (ảnh điểm A thật ra chụp ở điểm B).
    Tìm cặp nhanh: 64 bit chia 8 khúc 8 bit — 2 dấu lệch ≤ 7 bit chắc chắn trùng ít nhất 1 khúc."""
    dt_of = dt_of or {}
    rels = list(hashes)
    buckets = {}
    for i, r in enumerate(rels):
        h = hashes[r]
        for b in range(8):
            buckets.setdefault((b, (h >> (8 * b)) & 0xFF), []).append(i)
    seen, edges = set(), []
    for ids in buckets.values():
        if len(ids) < 2 or len(ids) > 400:          # khúc quá phổ biến (ảnh gần như một màu) — bỏ qua
            continue
        for x in range(len(ids)):
            for y in range(x + 1, len(ids)):
                i, j = ids[x], ids[y]
                if (i, j) in seen:
                    continue
                seen.add((i, j))
                d = bin(hashes[rels[i]] ^ hashes[rels[j]]).count('1')
                if d > max_dist:
                    continue
                ti, tj = _dt_sec(dt_of.get(rels[i])), _dt_sec(dt_of.get(rels[j]))
                same_photo = (ti is not None and ti == tj) or ((ti is None or tj is None) and d <= 2)
                cross = (code_of.get(rels[i]) or '?') != (code_of.get(rels[j]) or '?')
                if same_photo or cross:
                    gap = abs(ti - tj) if ti is not None and tj is not None else None
                    edges.append((i, j, d, same_photo, gap))
    parent = list(range(len(rels)))

    def root(x):
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    for i, j, *_ in edges:
        parent[root(i)] = root(j)
    groups = {}
    for i, j, d, same_photo, gap in edges:
        g = groups.setdefault(root(i), {'ids': set(), 'same_photo': False, 'dmin': 64, 'gap': None})
        g['ids'] |= {i, j}
        g['same_photo'] |= same_photo
        g['dmin'] = min(g['dmin'], d)
        if gap is not None and not same_photo:
            g['gap'] = gap if g['gap'] is None else min(g['gap'], gap)
    cross, same = [], []
    for g in groups.values():
        photos = sorted(rels[i] for i in g['ids'])
        codes = sorted({code_of.get(r) or '?' for r in photos})
        item = {'codes': codes, 'photos': photos[:12], 'count': len(photos),
                'kind': 'same_photo' if g['same_photo'] else 'same_scene',
                'match': 'cùng một tấm ảnh' if g['same_photo'] else 'cùng khung cảnh, chụp lúc khác'}
        if g['gap'] is not None:
            item['seconds_apart'] = int(g['gap'])
        if len(codes) > 1:
            cross.append(item)
        elif g['same_photo']:
            same.append(item)
    cross.sort(key=lambda g: (g['kind'] != 'same_photo', -len(g['codes']), -g['count']))
    same.sort(key=lambda g: -g['count'])
    return cross, same


OFF_WEEK_DAYS = 5               # ảnh chụp lệch ≥ 5 ngày so với ngày giữa của đợt chụp → nghi lẫn ảnh tuần khác
WEEK_SEG_RE = re.compile(r'(?:WEEK|TUAN|W)\s*-?\s*(\d{1,2})(?![0-9])')    # «REPORTW47_CANTHO», «Tuần 48», «Week 5»


def _week_of_seg(seg):
    t = unicodedata.normalize('NFD', str(seg)).upper()
    t = ''.join(ch for ch in t if unicodedata.category(ch) != 'Mn').replace('Đ', 'D')
    m = WEEK_SEG_RE.search(t)
    return int(m.group(1)) if m and 1 <= int(m.group(1)) <= 53 else None


def date_outliers(dt_of, code_of=None, gap_days=OFF_WEEK_DAYS):
    """Ảnh có ngày chụp (EXIF) lệch xa đợt chụp chính → có thể lẫn ảnh tuần trước / tuần khác.

    Mỗi thư mục tuần (tên có W47 / Tuần 47 / Week 47…; không có thì cả link) là một đợt: lấy NGÀY GIỮA (trung vị)
    của mọi ảnh trong đợt, ảnh lệch ≥ gap_days ngày thì báo. Chụp Chủ nhật sang thứ Hai (vd W47: 22–23/11) không
    tính; ảnh tuần trước (lệch ~7 ngày) bị bắt. Không so hình — cùng điểm chụp mỗi tuần là bình thường."""
    code_of = code_of or {}
    batches = {}
    for rel, dt in dt_of.items():
        try:
            d = datetime.datetime.strptime(str(dt)[:10], '%Y:%m:%d').date()
        except ValueError:
            continue
        segs = rel.split('/')[:-1]
        k = next((i for i, sg in enumerate(segs) if _week_of_seg(sg)), None)
        key = '/'.join(segs[:k + 1]) if k is not None else ''
        batches.setdefault(key, []).append((rel, d))
    out = []
    for key, items in sorted(batches.items()):
        ds = sorted(d for _, d in items)
        mid = ds[len(ds) // 2]
        off = sorted(((rel, d, (d - mid).days) for rel, d in items if abs((d - mid).days) >= gap_days),
                     key=lambda x: (x[1], x[0]))
        main = [d for _, d in items if abs((d - mid).days) < gap_days]
        g = {'folder': key or '(cả link)', 'photos': len(items),
             'main_dates': f'{min(main):%d/%m/%Y} – {max(main):%d/%m/%Y}' if main else '',
             'iso_week': mid.isocalendar()[1], 'off_count': len(off),
             'off_photos': [{'rel': r, 'date': f'{d:%d/%m/%Y}', 'days_from_main': n, 'code': code_of.get(r, '')}
                            for r, d, n in off[:60]]}
        wk = _week_of_seg(key.rsplit('/', 1)[-1]) if key else None
        if wk:
            g['folder_week'] = wk
        if off:
            codes = {}
            for r, _, _ in off:
                codes[code_of.get(r) or '?'] = codes.get(code_of.get(r) or '?', 0) + 1
            g['off_codes'] = codes
        out.append(g)
    off_all = {}
    for items in batches.values():          # đủ danh sách (off_photos chỉ hiện 60 tấm mỗi đợt)
        ds = sorted(d for _, d in items)
        mid = ds[len(ds) // 2]
        off_all.update({r: f'{d:%d/%m/%Y}' for r, d in items if abs((d - mid).days) >= gap_days})
    return {'state': 'ready', 'checked': sum(len(v) for v in batches.values()),
            'off_count': sum(g['off_count'] for g in out), 'batches': out, 'off_all': off_all}


GEO_PREFETCH_MAX = 400          # số điểm (ô ~110 m) tra sẵn địa chỉ tối đa mỗi link
GEO_PREFETCH_PHOTOS = 6000      # số ảnh đọc toạ độ tối đa mỗi link


def geo_prefetch(st):
    """Chạy nền sau khi đọc link: đọc GPS mọi ảnh JPEG (phần đầu file) rồi tra SẴN địa chỉ từng điểm.
    Khi người dùng bấm xuất, dấu địa chỉ lấy ngay từ bộ nhớ — không còn chờ 1 giây / điểm."""
    try:
        LF = _linkfetch()
        _pipeline()
        from autopptx2 import effects as E
        head = getattr(LF, 'fetch_head', None) or (lambda e, n=196608: LF.fetch(e)[:n])
        jpgs = [e for e in st.get('entries') or []
                if str(e.get('rel', '')).lower().endswith(('.jpg', '.jpeg'))][:GEO_PREFETCH_PHOTOS]
        st['geo'] = {'state': 'reading', 'photos': len(jpgs)}
        st['dups'] = {'state': 'checking'}
        coords, hashes, need_full, dt_of = {}, {}, [], {}

        def one(e):
            try:
                h = head(e)
            except Exception:
                return
            try:
                g, dt = exif_parse(h)
            except Exception:
                g = dt = None
            if g:
                coords[e['rel']] = g
            if dt:
                dt_of[e['rel']] = dt
            try:
                th, orient = exif_thumb(h)
                hv = dhash(Image.open(io.BytesIO(th)), orient) if th else None
                if hv is not None:
                    hashes[e['rel']] = hv
                elif not th:
                    need_full.append(e)
            except Exception:
                need_full.append(e)

        def full(e):                           # không có ảnh thu nhỏ EXIF (vd ảnh qua Zalo): giải mã ảnh thu nhỏ
            try:
                data = open(e['path'], 'rb').read() if e.get('path') else LF.fetch(e)
                im = Image.open(io.BytesIO(data))
                try:
                    im.draft('RGB', (320, 240))
                except Exception:
                    pass
                hv = dhash(ImageOps.exif_transpose(im))
                if hv is not None:
                    hashes[e['rel']] = hv
            except Exception:
                pass

        from concurrent.futures import ThreadPoolExecutor
        with ThreadPoolExecutor(6) as ex:
            list(ex.map(one, jpgs))
            others = [e for e in st.get('entries') or [] if not str(e.get('rel', '')).lower().endswith(('.jpg', '.jpeg'))]
            list(ex.map(full, (need_full + others)[:DUP_FULL_FETCH]))
        st['coords'] = coords
        try:
            P = _pipeline()
            code_of = {r: c for c, rs in P.group_names(list(hashes)).items() for r in rs}
            cross, same = find_duplicates(hashes, code_of, dt_of)
            n_all = len(st.get('entries') or [])
            st['dups'] = {'state': 'ready', 'checked': len(hashes), 'not_checked': max(0, n_all - len(hashes)),
                          'cross_code': cross[:60], 'same_code': same[:60],
                          'cross_count': len(cross), 'same_count': len(same)}
            code_dt = {r: c for c, rs in P.group_names(list(dt_of)).items() for r in rs}
            st['dates'] = date_outliers(dt_of, code_dt)
        except Exception as e:
            st['dups'] = {'state': 'error', 'msg': type(e).__name__}
        finally:
            if st.get('dups_done'):
                st['dups_done'].set()
        cells = {}
        for g in coords.values():
            cells.setdefault(E._cell_key(*g), g)
        todo = list(cells.values())[:GEO_PREFETCH_MAX]
        st['geo'] = {'state': 'running', 'with_gps': len(coords), 'locations': len(cells), 'done': 0}
        for i, g in enumerate(todo, 1):
            E.place_name_from_coords(g[0], g[1], allow_net=True)
            st['geo']['done'] = i
        st['geo']['state'] = 'ready'
    except Exception as e:
        st['geo'] = {'state': 'error', 'msg': type(e).__name__}
        if (st.get('dups') or {}).get('state') in (None, 'checking'):
            st['dups'] = {'state': 'error', 'msg': type(e).__name__}
        if st.get('dups_done'):
            st['dups_done'].set()


BG_PREVIEW_MAX = 24            # số ảnh nền / logo gửi kèm ảnh thu nhỏ cho AI
_bg_info = {}


def _color_name(rgb):
    """Tên màu tiếng Việt gần đúng của một màu RGB."""
    import colorsys
    r, g, b = (c / 255 for c in rgb[:3])
    h, s_, v = colorsys.rgb_to_hsv(r, g, b)
    if v < 0.18:
        return 'đen'
    if s_ < 0.15:
        return 'trắng' if v > 0.88 else ('xám nhạt' if v > 0.6 else 'xám đậm')
    hd = h * 360
    name = ('đỏ' if hd < 15 or hd >= 345 else 'cam' if hd < 45 else 'vàng' if hd < 70 else 'xanh lá' if hd < 165
            else 'xanh ngọc' if hd < 195 else 'xanh dương' if hd < 255 else 'tím' if hd < 290 else 'hồng')
    return name + (' đậm' if v < 0.45 else ' nhạt' if v > 0.85 and s_ < 0.45 else '')


def bg_info(path):
    """Độ sáng, màu chủ đạo, màu chữ nên dùng + ảnh thu nhỏ (base64 JPEG) của một ảnh nền — có bộ nhớ đệm."""
    try:
        key = (path, os.path.getmtime(path))
    except OSError:
        return {'error': 'không còn file'}
    if key in _bg_info:
        return _bg_info[key]
    out = {}
    try:
        im = ImageOps.exif_transpose(Image.open(path)).convert('RGB')
        sm = im.resize((64, 36))
        raw = sm.tobytes()
        px = [tuple(raw[i:i + 3]) for i in range(0, len(raw), 3)]
        avg = tuple(sum(c[i] for c in px) / len(px) for i in range(3))
        lum = sum(0.2126 * _d_lin(c[0]) + 0.7152 * _d_lin(c[1]) + 0.0722 * _d_lin(c[2]) for c in px) / len(px)
        q = sm.quantize(colors=3)
        pal = q.getpalette()[:9]
        counts = sorted(q.getcolors(), reverse=True)
        main = [_color_name(pal[i * 3:i * 3 + 3]) for _, i in counts]
        # mảng tối (vd khung xanh đậm bên trái): chiếm bao nhiêu, nằm ở đâu
        W, H = sm.size
        dark = [(k % W, k // W) for k, c in enumerate(px)
                if 0.2126 * _d_lin(c[0]) + 0.7152 * _d_lin(c[1]) + 0.0722 * _d_lin(c[2]) < 0.12]
        share = len(dark) / len(px)
        where = ''
        if 0.08 <= share <= 0.92:
            cx = sum(d[0] for d in dark) / len(dark) / W
            cy = sum(d[1] for d in dark) / len(dark) / H
            where = ('bên trái' if cx < 0.38 else 'bên phải' if cx > 0.62 else
                     'phía trên' if cy < 0.38 else 'phía dưới' if cy > 0.62 else 'ở giữa')
        out = {'brightness': 'sáng' if lum > 0.55 else 'tối' if lum < 0.2 else 'vừa',
               'brightness_pct': round(lum * 100),
               'dark_area': (f'mảng tối chiếm {round(share * 100)}% {where}'.strip() if where
                             else 'gần như toàn bộ tối' if share > 0.92 else 'không có mảng tối'),
               'colors': list(dict.fromkeys(main)),
               'text_color': '#111827' if lum > 0.179 else '#FFFFFF',
               'size': f'{im.width}x{im.height}'}
        th = im.copy()
        th.thumbnail((320, 180))
        b = io.BytesIO()
        th.save(b, 'JPEG', quality=70)
        out['thumb'] = base64.b64encode(b.getvalue()).decode()
    except Exception as e:
        out = {'error': type(e).__name__}
    if len(_bg_info) > 300:
        _bg_info.clear()
    _bg_info[key] = out
    return out


def _d_lin(c):
    c = c / 255
    return c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4


MAX_LINKS = 20
ROOT_LABEL = '(thư mục gốc)'


def req_links(d, required=True):
    """link + links (mảng hoặc chuỗi nhiều dòng) → danh sách link đã chuẩn hoá, bỏ trùng."""
    LF = _linkfetch()
    raw = d.get('links') or []
    if isinstance(raw, str):
        raw = re.split(r'[\s,;]+', raw)
    if d.get('link'):
        raw = [d['link']] + list(raw)
    out = []
    for x in raw:
        x = str(x or '').strip()
        if not x:
            continue
        try:
            n = LF.normalize(x)
        except LF.LinkError as e:
            raise ApiError(400, f'{x[:80]}: {e}')
        if n not in out:
            out.append(n)
    if required and not out:
        raise ApiError(400, 'Cần link (hoặc links) ảnh Google Drive / OneDrive.')
    if len(out) > MAX_LINKS:
        raise ApiError(400, f'Tối đa {MAX_LINKS} link một lần.')
    return out


def _merge_exif(items):
    items = [x or {} for x in items]
    if any(x.get('state') == 'checking' for x in items):
        return {'state': 'checking'}
    ready = [x for x in items if x.get('state') == 'ready']
    if not ready:
        return items[0] if items else {}
    out = {'state': 'ready', 'no_gps_examples': []}
    for k in ('checked', 'jpg_total', 'other_total', 'with_gps', 'with_date'):
        out[k] = sum(x.get(k) or 0 for x in ready)
    for x in ready:
        out['no_gps_examples'] += x.get('no_gps_examples') or []
    out['no_gps_examples'] = out['no_gps_examples'][:5]
    return out


def links_state(links, wait):
    """Đọc (song song, có bộ nhớ) nhiều link → ảnh gộp. Nhiều link: thêm thư mục «Link 1/», «Link 2/»…"""
    sts = [link_list_async(l, 0) for l in links]
    end = time.time() + wait
    for st in sts:
        st['done'].wait(max(0.0, end - time.time()))
    for i, st in enumerate(sts, 1):
        if st['state'] == 'error':
            return {'state': 'error', 'error': (f'Link {i}: ' if len(sts) > 1 else '') + st['error']}
    if any(st['state'] != 'ready' for st in sts):
        return {'state': 'preparing', 'ready': sum(st['state'] == 'ready' for st in sts), 'total': len(sts)}
    if len(sts) == 1:
        entries = sts[0]['entries']
    else:
        entries = [{**e, 'rel': f'Link {i}/' + e['rel']} for i, st in enumerate(sts, 1) for e in st['entries']]
    info = {k: sum((st.get('info') or {}).get(k, 0) for st in sts) for k in ('folders', 'skipped_deep', 'renamed_dups')}
    return {'state': 'ready', 'prov': ','.join(dict.fromkeys(st['prov'] for st in sts)), 'entries': entries,
            'info': info, 'exif': _merge_exif([st.get('exif') for st in sts]), 'sts': sts}


def branch_base(rels):
    """Các lớp thư mục mà MỌI ảnh cùng nằm trong (vd «Tuần 48/») — plan là tầng phân nhánh ngay dưới."""
    parts = [r.split('/') for r in rels]
    base = []
    while parts:
        k = len(base)
        if any(len(p) <= k + 1 for p in parts):
            break
        heads = {p[k] for p in parts}
        if len(heads) != 1:
            break
        base.append(heads.pop())
    return '/'.join(base) + '/' if base else ''


def folder_summary(rels, limit=300):
    """Plan / thư mục con (tầng phân nhánh đầu tiên): số ảnh, số mã, số thư mục con bên trong."""
    P = _pipeline()
    base = branch_base(rels)
    groups = {}
    for r in rels:
        rest = r[len(base):]
        top = rest.split('/', 1)[0] if '/' in rest else ''
        groups.setdefault(top, []).append(r)
    out = []
    for top in sorted(groups, key=lambda t: (t == '', t.casefold())):
        rs = groups[top]
        subs = {}
        for x in rs:
            tail = x[len(base) + len(top) + 1:] if top else ''
            if top and '/' in tail:
                subs.setdefault(tail.split('/', 1)[0], []).append(x)
        row = {'folder': top or ROOT_LABEL, 'photos': len(rs), 'codes': len(P.group_names(rs)),
               'subfolders': len(subs)}
        if subs:            # tên thư mục con (vd chiến dịch trong kênh) — truyền nguyên «folder» vào folders để chỉ lấy nó
            row['children'] = [{'folder': f'{top}/{n}', 'photos': len(subs[n]), 'codes': len(P.group_names(subs[n]))}
                               for n in sorted(subs, key=str.casefold)[:40]]
        out.append(row)
    return {'base': base.rstrip('/'), 'count': len(out), 'folders': out[:limit], 'more': max(0, len(out) - limit)}


def filter_folders(entries, folders):
    """Chỉ giữ ảnh trong các thư mục / plan đã chọn (tên như folder_summary, hoặc đường dẫn đầy đủ)."""
    norm = lambda x: unicodedata.normalize('NFC', str(x)).strip().strip('/').casefold()
    want = [norm(f) for f in folders or [] if str(f).strip()]
    if not want:
        return entries
    base = branch_base([e['rel'] for e in entries])
    root = norm(ROOT_LABEL)
    out = []
    for e in entries:
        full = norm(e['rel'])
        rest = norm(e['rel'][len(base):])
        for w in want:
            if (w == root and '/' not in rest) or rest.startswith(w + '/') or full.startswith(w + '/'):
                out.append(e)
                break
    return out


PLAN_PCT_RE = re.compile(r'(\d{1,3}(?:[.,]\d+)?)\s*%')
PLAN_TYPE_RE = re.compile(r'(?<![A-Z0-9])(DP|LCD|GP|DS|LED)(?![A-Z0-9])')


def plan_checks(rels, list_rows, master, merged, old=None, gp_full=False):
    """Ảnh chia theo thư mục CHIẾN DỊCH (vd «Kênh/DP LCD/Rohto_V.Rohto - Ms. Mai - 100%/MÃ (1).jpg»).

    Tên thư mục có «N%» = tỉ lệ điểm phải chụp nghiệm thu tuần đó: 100% → mọi điểm trong list cùng kênh (và cùng
    loại màn nếu thư mục cha ghi DP / LCD / GP…) phải có ảnh trong thư mục; 10%, 30%… → chỉ cần khoảng N% số điểm.
    Không có % → không rõ tỉ lệ (hỏi người dùng). Trả None khi ảnh không chia theo chiến dịch.
    `old` {rel: ngày}: ảnh chụp lệch đợt chụp chính (lẫn tuần cũ) — KHÔNG tính là đã có ảnh, ghi vào old_photos.
    """
    old = old or {}
    import math
    from autopptx2.datasource import match_row, clean, required_photos, plan_rule, plan_percent
    P = _pipeline()
    by_dir = {}
    for r in rels:
        by_dir.setdefault(r.rpartition('/')[0], []).append(r)
    if not any(PLAN_PCT_RE.search(d.rsplit('/', 1)[-1]) for d in by_dir):
        return None
    pts = {}
    for rec in list_rows or []:
        c = str((rec or {}).get('Code_RP') or '').strip().upper()
        row, mc, kind = match_row(c, master, merged) if c else (None, None, 'none')
        if c and row and kind != 'none':
            pts.setdefault(str(mc or c).upper(), row)
    chan = lambda row: str(clean((row or {}).get('Channel')) or '').strip()

    def brand(row):       # chuỗi / thương hiệu = chữ đầu tên điểm (Highlands, Phúc Long, KFC…) — FILE TỔNG không có cột riêng
        w = unicodedata.normalize('NFD', str(clean((row or {}).get('Name')) or '')).casefold().split()
        return ''.join(ch for ch in (w[0] if w else '') if unicodedata.category(ch) != 'Mn')
    plans = []
    for d in sorted(by_dir, key=lambda x: x.casefold()):
        rs = by_dir[d]
        name = d.rsplit('/', 1)[-1]
        # tỉ lệ (kể cả riêng từng loại màn «100% DP, LCD, 20% GP») + loại màn phải đủ + GP đủ từng khung?
        pct, types, gpf = plan_rule(d, gp_full)
        have, scope, olds = {}, set(), []
        for code, fs in P.group_names(rs).items():
            row, mc, kind = match_row(code, master, merged)
            key = str(mc or code).upper() if row and kind != 'none' else code.upper()
            new = [f for f in fs if f not in old]
            olds += [{'code': key, 'date': old[f], 'rel': f} for f in fs if f in old]
            if new:
                have[key] = have.get(key, 0) + len(new)
            if row and kind != 'none':
                scope.add((chan(row), brand(row)))
        # số ảnh cần: tivi mỗi màn 1 ảnh; GP (khung poster) chụp đại diện 1 ảnh / điểm trừ khi gpf
        n_type = lambda row: required_photos(row, types, gpf)
        # điểm của list mà chiến dịch này phải phủ: cùng kênh + cùng chuỗi với điểm đã có ảnh trong thư mục,
        # (và có loại màn của thư mục) — chiến dịch chỉ chạy Phúc Long thì không bắt điểm Highlands
        targets = [c for c, row in pts.items() if (chan(row), brand(row)) in scope and (not types or n_type(row) > 0)]
        with_ph = [c for c in targets if have.get(c)]
        item = {'folder': d, 'plan': name, 'percent': pct, 'screen_type': ' '.join(types), 'photos': len(rs),
                'percent_by_type': plan_percent(name)[1] or None, 'gp_full': gpf,
                'points_with_photos': len(have), 'list_points': len(targets),
                'list_points_with_photos': len(with_ph), 'points_outside_list': len([c for c in have if c not in pts])}
        if olds:     # ảnh lẫn tuần cũ: không tính; điểm CHỈ có ảnh cũ → coi như chưa có ảnh tuần này
            item['old_photos'] = olds[:30]
            only = sorted({o['code'] for o in olds} - set(have))
            if only:
                item['only_old_photo_codes'] = only[:50]
        if pct is None:
            item['status'] = 'unknown_percent'
        elif not targets:
            item['status'] = 'no_list_points'
        else:
            item['need_points'] = max(1, math.ceil(pct * len(targets) / 100 - 1e-9))
            # chụp mẫu (< 100%): đủ khi đủ số điểm có ảnh, kể cả điểm ngoài list; 100%: từng điểm của list
            got = len(with_ph) if pct >= 100 else len(have)
            item['status'] = 'ok' if got >= item['need_points'] else 'missing'
            if pct >= 100:
                item['missing_codes'] = [c for c in targets if not have.get(c)][:50]
                # 100%: điểm có ảnh nhưng ít ảnh hơn số màn (loại màn của thư mục) → AI xem ảnh đếm màn
                under = [{'code': c, 'photos': have[c], 'screens': int(n_type(pts[c]))} for c in with_ph
                         if n_type(pts[c]) > have[c]]
                if under:
                    item['fewer_photos_than_screens'] = under[:50]
        plans.append(item)
    return plans


def _code_norm(c):
    return re.sub(r'[^A-Z0-9]', '', unicodedata.normalize('NFD', str(c or '')).upper())


def _gps_m(a, b):
    import math
    la1, lo1, la2, lo2 = map(math.radians, (a[0], a[1], b[0], b[1]))
    h = math.sin((la2 - la1) / 2) ** 2 + math.cos(la1) * math.cos(la2) * math.sin((lo2 - lo1) / 2) ** 2
    return 6371000 * 2 * math.asin(min(1.0, math.sqrt(h)))


def _gps_mid(pts):
    pts = [p for p in pts if p]
    if not pts:
        return None
    return (sorted(p[0] for p in pts)[len(pts) // 2], sorted(p[1] for p in pts)[len(pts) // 2])


def _plain(t):
    t = unicodedata.normalize('NFD', str(t or '')).replace('đ', 'd').replace('Đ', 'D')
    return re.sub(r'\s+', ' ', ''.join(ch for ch in t if unicodedata.category(ch) != 'Mn').lower()).strip()


def _place_check(place, row):
    """(+1 cùng đường / 0 không rõ / -1 khác tỉnh, mô tả) — địa chỉ ảnh (từ GPS) so với dòng FILE TỔNG."""
    if not place or not row:
        return 0, ''
    pl = _plain(place)
    city = re.sub(r'^(thanh pho|tp\.?|tinh)\s+', '', _plain(row.get('City')))
    street = re.sub(r'^[\d/\-a-z]*\d[\d/\-a-z]*\s+', '', _plain(row.get('Address')).split(',')[0]).strip()
    street = re.sub(r'^(duong|d\.)\s+', '', street)
    if city and len(city) >= 3 and city not in pl:
        return -1, f'ảnh chụp ở {place.splitlines()[-1].strip()}, điểm này ở {row.get("City")}'
    if street and len(street) >= 4 and street in pl:
        return 1, f'ảnh chụp đúng đường, khớp địa chỉ «{str(row.get("Address") or "").split(",")[0].strip()}»'
    return 0, ''


def suggest_codes(groups, master, merged, missing=(), coords=None, limit=3):
    """Ảnh có mã KHÔNG có trong FILE TỔNG → gợi ý Code_RP đúng.

    Dựa vào: tên gõ thiếu / dư chữ (HLBAUCA → HLBAUCAT), tên gần giống, điểm trong list đang THIẾU ẢNH (rất có thể
    chính là ảnh đó bị đặt sai tên) và GPS ảnh so với ảnh đúng mã của các điểm khác trong link (≤ 150 m).
    Trả [{code, photos, examples, suggestions: [{code, name, why, score, gps_m?, list_missing?}]}]."""
    import difflib
    from autopptx2.datasource import match_row, clean
    coords = coords or {}
    missing = {str(c).upper() for c in missing}
    bad, ref = {}, {}
    for code, rels in groups.items():
        row, mc, kind = match_row(code, master, merged)
        if kind == 'none':
            bad[code] = rels
        else:
            ref.setdefault(str(mc or code).upper(), []).extend(coords.get(r) for r in rels)
    if not bad:
        return []
    ref = {c: _gps_mid(v) for c, v in ref.items()}
    ref = {c: v for c, v in ref.items() if v}
    by_norm = {}
    for c in master:
        by_norm.setdefault(_code_norm(c), str(c))
    norms = list(by_norm)
    out = []
    for code, rels in sorted(bad.items()):
        nb = _code_norm(code)
        cand = {}

        def put(c, score, why):
            c = str(c).upper()
            if score > cand.get(c, (0, ''))[0]:
                cand[c] = (score, why)
        if len(nb) >= 4:
            for nc in norms:
                if nc != nb and nc.startswith(nb):
                    put(by_norm[nc], 0.9 + 0.09 * len(nb) / len(nc), f'gõ thiếu {len(nc) - len(nb)} ký tự cuối')
                elif len(nc) >= 5 and nb.startswith(nc):
                    put(by_norm[nc], 0.86, f'gõ dư {len(nb) - len(nc)} ký tự cuối')
        for nc in difflib.get_close_matches(nb, norms, n=5, cutoff=0.75):
            put(by_norm[nc], round(difflib.SequenceMatcher(None, nb, nc).ratio(), 2), 'tên gần giống')
        here = _gps_mid([coords.get(r) for r in rels])
        place = None
        if here:
            try:                          # địa chỉ chỗ chụp (đã tra sẵn khi đọc link; không gọi mạng ở đây)
                from autopptx2 import effects as E
                place = E.place_name_from_coords(here[0], here[1], allow_net=False)
            except Exception:
                place = None
            for c, pos in ref.items():
                dm = _gps_m(here, pos)
                if dm <= 150 and c not in cand:
                    put(c, 0.6, f'chụp cách ảnh của điểm này ~{int(dm)} m')
        tail = re.search(r'[A-Z]{0,2}\d+[A-Z]?$', nb)      # đuôi phân biệt cơ sở / block: CS2, CS5, T8, B2…
        sug = []
        for c, (score, why) in cand.items():
            row = master.get(c) or {}
            if tail and score >= 0.75:
                if _code_norm(c).endswith(tail.group(0)):
                    score += 0.06
                    why += f', cùng đuôi {tail.group(0)}'
                else:
                    score -= 0.03
            it = {'code': c, 'name': str(clean(row.get('Name')) or '')[:80], 'why': why, 'score': round(score, 2)}
            if here and c in ref:
                it['gps_m'] = int(_gps_m(here, ref[c]))
                if it['gps_m'] <= 150:
                    score += 0.05
            if c in missing:
                it['list_missing'] = True
                score += 0.05
            ok, why_place = _place_check(place, row)
            if ok < 0:                    # ảnh chụp ở tỉnh khác → không phải điểm này
                continue
            if ok > 0:
                score += 0.08
                it['place_match'] = why_place
            it['score'] = round(score, 2)
            sug.append((score, it))
        sug.sort(key=lambda x: -x[0])
        item = {'code': code, 'photos': len(rels), 'examples': list(rels)[:3],
                'suggestions': [it for _, it in sug[:limit]]}
        if place:
            item['photo_place'] = ', '.join(x.strip() for x in place.splitlines() if x.strip())
        out.append(item)
    return out


def apply_code_fixes(entries, fixes):
    """Đổi mã ảnh khi xuất: {mã sai: mã đúng} → «HLBAUCA (1).jpg» thành «HLBAUCAT (1).jpg» (thư mục giữ nguyên)."""
    from autopptx2.datasource import image_group_code
    fx = {str(k).strip().upper(): str(v).strip() for k, v in (fixes or {}).items() if str(k).strip() and str(v).strip()}
    if not fx:
        return entries, 0
    out, n = [], 0
    for e in entries:
        d, _, base = e['rel'].rpartition('/')
        code = image_group_code(base)
        good = fx.get(str(code).upper())
        if good and base.startswith(code):
            e = {**e, 'rel': (d + '/' if d else '') + good + base[len(code):], 'renamed_from': e['rel']}
            n += 1
        out.append(e)
    return out, n


_CH_STOP = {'shop', 'channel', 'kenh', 'and', 'va', 'cua', 'hang', 'chain', 'the'}


def _ch_key(name):
    """«Coffee Shop & Milktea» / «Coffee & Milk Tea» → «coffeemilktea» (bỏ dấu, ký tự lạ, chữ chung chung)."""
    t = re.sub(r'\([^)]*\)', ' ', _plain(name))
    return ''.join(w for w in re.split(r'[^a-z0-9]+', t) if w and w not in _CH_STOP)


def channel_mixups(rels, master, merged, max_depth=3):
    """Ảnh có Code_RP thuộc KÊNH KHÁC với thư mục kênh chứa nó → [{code, name, channel, folder, folder_channel,
    photos, examples}].

    Thư mục kênh = tầng thư mục có tên khớp tên kênh trong FILE TỔNG («Coffee Shop & Milktea» ↔ «Coffee & Milk
    Tea»; «Beauty Channel» ↔ mọi kênh «Beauty Salon…»; «Building» KHÁC «Building Premium»). Thư mục đặt tên tự do
    (không khớp kênh nào) thì lấy kênh chiếm ≥ 80% ảnh trong thư mục làm chuẩn. Mã không có trong FILE TỔNG bỏ qua
    (đã có gợi ý mã đúng)."""
    from autopptx2.datasource import match_row, clean
    P = _pipeline()
    chans = sorted({str(clean(r.get('Channel')) or '').strip() for r in master.values()} - {''})
    keys = {c: _ch_key(c) for c in chans}

    def allowed_for(seg):
        k = _ch_key(seg)
        if len(k) < 3:
            return None
        exact = [c for c in chans if keys[c] == k]
        if exact:
            return set(exact)
        fam = [c for c in chans if keys[c] and (keys[c].startswith(k) or k.startswith(keys[c]))]
        return set(fam) or None

    code_of = {r: c for c, rs in P.group_names(rels).items() for r in rs}
    info = {}
    for code in set(code_of.values()):
        row, mc, kind = match_row(code, master, merged)
        if row and kind != 'none':
            info[code] = (str(mc or code).upper(), str(clean(row.get('Channel')) or '').strip(),
                          str(clean(row.get('Name')) or '')[:80])
    # chọn tầng thư mục kênh: tầng có nhiều thư mục khớp tên kênh nhất
    best_d, best_n = None, 0
    for d in range(max_depth):
        segs = {r.split('/')[d] for r in rels if r.count('/') > d}
        n = sum(1 for sg in segs if allowed_for(sg))
        if n > best_n:
            best_d, best_n = d, n
    groups = {}
    for r in rels:
        code = code_of.get(r)
        if code not in info:
            continue
        parts = r.split('/')
        if best_d is not None and len(parts) > best_d + 1:
            key = '/'.join(parts[:best_d + 1])
        elif len(parts) > 2:
            key = '/'.join(parts[:2])
        else:
            continue
        groups.setdefault(key, []).append((r, code))
    out = {}
    for key, items in groups.items():
        seg = key.rsplit('/', 1)[-1]
        allowed = allowed_for(seg)
        expect = ', '.join(sorted(allowed)) if allowed else ''
        if not allowed:                      # tên tự do: kênh chiếm đa số
            cnt = {}
            for _r, code in items:
                cnt[info[code][1]] = cnt.get(info[code][1], 0) + 1
            top, n = max(cnt.items(), key=lambda x: x[1])
            if n / len(items) < 0.8 or len(cnt) < 2:
                continue
            allowed, expect = {top}, f'{top} (kênh chiếm đa số trong thư mục)'
        for r, code in items:
            canon, ch, name = info[code]
            if ch and ch not in allowed:
                o = out.setdefault((key, canon), {'code': canon, 'name': name, 'channel': ch, 'folder': key,
                                                 'folder_channel': expect, 'photos': 0, 'examples': []})
                o['photos'] += 1
                if len(o['examples']) < 3:
                    o['examples'].append(r)
    return sorted(out.values(), key=lambda x: (x['folder'], x['code']))


def parse_list_order(v):
    """List bán hàng AI gửi khi xuất → [{'code','no','group'}] đúng thứ tự.

    Nhận: mảng JSON [{"no": 23, "code": "HLCALMETTE", "group": "COFFEE … HCM"}, …] (hoặc mảng mã), hoặc chữ mỗi
    dòng «23 HLCALMETTE» / «HLCALMETTE». Số No. giữ nguyên như list (mỗi nhóm có thể đánh lại từ 1)."""
    if v in (None, '', []):
        return []
    if isinstance(v, str):
        t = v.strip()
        if t.startswith('['):
            try:
                v = json.loads(t)
            except ValueError:
                raise ApiError(400, 'list_order phải là JSON [{"no": 1, "code": "MÃ", "group": "nhóm"}] hoặc mỗi dòng «số MÃ».')
        else:
            items = []
            for line in t.splitlines():
                m = re.match(r'^\s*(\d+)?[\s.)\-:]*([A-Za-z0-9][A-Za-z0-9_\-]*)\s*$', line)
                if m:
                    items.append({'no': int(m.group(1)) if m.group(1) else None, 'code': m.group(2)})
            v = items
    out, seen = [], set()
    for x in (v if isinstance(v, list) else [])[:20000]:
        if isinstance(x, str):
            x = {'code': x}
        if not isinstance(x, dict):
            continue
        code = re.sub(r'\s+', '', str(x.get('code') or x.get('Code_RP') or x.get('ma') or '')).upper()
        if not code or code in seen:
            continue
        seen.add(code)
        no = x.get('no', x.get('No', x.get('stt')))
        if isinstance(no, str) and no.strip().isdigit():
            no = int(no.strip())
        if isinstance(no, float) and no.is_integer():
            no = int(no)
        if isinstance(no, str):                 # người dùng bảo đánh theo cột khác (vd BD Code «HCM-023») → giữ chữ
            no = no.strip()[:24] or None
        out.append({'code': code, 'no': no if isinstance(no, (int, float, str)) else None,
                    'group': str(x.get('group') or x.get('nhom') or '')[:120]})
    return out


def dup_summary(items, multi=False):
    """Tóm tắt ảnh trùng cho AI. Nhiều link: so trong từng link (chưa so chéo giữa các link)."""
    if any((x or {}).get('state') in (None, 'checking') for x in items):
        return {'state': 'checking', 'note': 'Đang so ảnh trùng — gọi lại autopptx_check_link sau vài giây.'}
    ready = [x for x in items if x.get('state') == 'ready']
    if not ready:
        return {'state': 'error'}
    cross = [g for x in ready for g in x.get('cross_code') or []]
    same = [g for x in ready for g in x.get('same_code') or []]
    out = {'state': 'ready', 'checked': sum(x.get('checked') or 0 for x in ready),
           'not_checked': sum(x.get('not_checked') or 0 for x in ready),
           'cross_code_groups': sum(x.get('cross_count') or 0 for x in ready),
           'same_code_groups': sum(x.get('same_count') or 0 for x in ready),
           'cross_code': cross[:30], 'same_code': same[:20]}
    notes = []
    if cross:
        notes.append(f'⚠️ {out["cross_code_groups"]} nhóm ảnh ở CÁC ĐIỂM KHÁC NHAU nhưng là cùng một tấm ảnh (kind=same_photo) '
                     'hoặc cùng khung cảnh chụp cách nhau vài giây (kind=same_scene, seconds_apart) — nghi đặt nhầm '
                     'mã / dùng lại ảnh. Báo người dùng kiểm tra từng nhóm trước khi xuất.')
    if same:
        notes.append(f'{out["same_code_groups"]} nhóm cùng một tấm ảnh bị chép nhiều lần trong cùng điểm — báo nhẹ.')
    out['note'] = ' '.join(notes) or ('Không thấy ảnh trùng (ảnh cùng một màn hình chụp cho nhiều chiến dịch là bình '
                                      'thường, không tính).')
    if multi:
        out['note'] += ' (So trùng trong từng link.)'
    return out


def exif_summary(ex):
    """Tóm tắt GPS / ngày chụp cho AI đọc lại người dùng."""
    ex = ex or {}
    if ex.get('state') != 'ready':
        return {'state': ex.get('state') or 'unknown',
                'note': 'Đang đọc EXIF ảnh — gọi lại autopptx_check_link sau vài giây nếu cần số ảnh có GPS.'}
    n, g, d = ex.get('checked') or 0, ex.get('with_gps') or 0, ex.get('with_date') or 0
    out = {'state': 'ready', 'checked': n, 'with_gps': g, 'with_date': d, 'jpg_total': ex.get('jpg_total'),
           'non_jpg': ex.get('other_total'), 'no_gps_examples': ex.get('no_gps_examples')}
    if not n:
        out['note'] = 'Không có ảnh JPEG để đọc EXIF (PNG/WEBP thường không có GPS, ngày chụp).'
    else:
        out['note'] = (f'Đọc thử {n} ảnh: {g} ảnh có GPS ({round(100 * g / n)}%), {d} ảnh có ngày chụp. '
                       + ('Ảnh không có GPS sẽ không in được địa chỉ (thường do gửi qua Zalo/Messenger hoặc tắt '
                          'định vị) — báo người dùng.' if g < n else 'Đủ GPS để in địa chỉ.'))
    return out


def warm_sources():
    """Đọc sẵn FILE TỔNG chung + kho avatar lúc khởi động: lần «kiểm tra» đầu tiên không phải chờ."""
    try:
        con = db()
        row = con.execute("SELECT * FROM excel WHERE owner='shared'").fetchone()
        if row:
            sources_cached(con, row)
        con.close()
    except Exception:
        pass


def link_workdir(link):
    """Thư mục tạm giải nén file nén của 1 link — «kiểm tra» rồi «xuất» chỉ tải 1 lần."""
    return os.path.join(DATA, 'linkcache', hashlib.sha256(link.strip().encode('utf-8')).hexdigest()[:24])


def dir_bytes(path):
    """Tổng dung lượng thư mục (byte)."""
    n = 0
    for root, _, files in os.walk(path):
        for f in files:
            try:
                n += os.path.getsize(os.path.join(root, f))
            except OSError:
                pass
    return n


FINISHED = ('done', 'failed', 'cancelled')


def delete_jobs(con, rows):
    """Xoá hẳn lần xuất (file kết quả + ảnh + dòng CSDL). Trả (số lần, byte giải phóng)."""
    freed, n = 0, 0
    for r in rows:
        d = job_dir(r['id'])
        freed += dir_bytes(d)
        shutil.rmtree(d, ignore_errors=True)
        with _write_lock:
            con.execute('DELETE FROM jobs WHERE id=?', (r['id'],))
            con.commit()
        n += 1
    return n, freed


def clean_link_cache():
    root = os.path.join(DATA, 'linkcache')
    t = time.time()
    for name in (os.listdir(root) if os.path.isdir(root) else []):
        d = os.path.join(root, name)
        try:
            if t - os.path.getmtime(d) > LINK_CACHE_HOURS * 3600:
                shutil.rmtree(d, ignore_errors=True)
        except OSError:
            pass


def _looks_like_image(b):
    return b.startswith(_IMG_MAGIC) or (b[:4] == b'RIFF' and b[8:12] == b'WEBP')


def filter_entries_by_codes(con, uid, entries, codes):
    """Chỉ giữ ảnh của các mã trong `codes` (vd list bán hàng). Mã ảnh ghép gần đúng với FILE TỔNG cũng tính."""
    want = {re.sub(r'\s+', '', str(c)).upper() for c in codes or [] if str(c).strip()}
    if not want:
        return entries
    P = _pipeline()
    from autopptx2.datasource import image_group_code, match_row
    src = None
    row_x = Handler.excel_for(con, uid) if uid else None
    if row_x:
        try:
            src = sources_cached(con, row_x)
        except Exception:
            src = None
    keep, memo = [], {}
    for e in entries:
        code = str(image_group_code(e['rel']) or '').upper()
        if code not in memo:
            ok = code in want
            if not ok and src is not None and code:
                _r, mc, kind = match_row(code, src.by_code, src.merged)
                ok = kind != 'none' and str(mc or '').upper() in want
            memo[code] = ok
        if memo[code]:
            keep.append(e)
    return keep


def mark_missing_add(con, jid, uid, rels, codes):
    """Ô trống báo thiếu + list: với mỗi thư mục chiến dịch 100%, các điểm trong list (cùng kênh, chuỗi, loại màn)
    chưa có ảnh → ghi vào job.json để render_job thêm slide toàn ô «THIẾU ẢNH»."""
    jp = os.path.join(job_dir(jid), 'job.json')
    with open(jp, encoding='utf-8') as f:
        spec = json.load(f)
    if not spec.get('mark_missing') or not uid:
        return
    row_x = Handler.excel_for(con, uid)
    if not row_x:
        return
    from autopptx2.datasource import build_merged_groups
    src = sources_cached(con, row_x)
    master = src.excel.by_code(None)
    plans = plan_checks(rels, [{'Code_RP': c} for c in codes], master, build_merged_groups(master),
                        gp_full=bool(spec.get('gp_full'))) or []
    add = {p['folder']: p['missing_codes'] for p in plans if (p.get('percent') or 0) >= 100 and p.get('missing_codes')}
    spec['mark_missing_add'] = add
    atomic_write(jp, json.dumps(spec, ensure_ascii=False).encode('utf-8'))


def link_import(jid, links, start, codes=None, folders=None, fixes=None):
    """Chạy nền: đọc thư mục chia sẻ → tải ảnh vào job → (tuỳ chọn) đưa vào hàng đợi xuất."""
    from concurrent.futures import ThreadPoolExecutor
    LF = _linkfetch()
    con = db()
    d = job_dir(jid)

    def state():
        r = con.execute('SELECT state FROM jobs WHERE id=?', (jid,)).fetchone()
        return r['state'] if r else None

    def update(sql, args):
        with _write_lock:
            con.execute(sql, args)
            con.commit()

    def fail(msg):
        _rm_photos(jid)
        update("UPDATE jobs SET state='failed', msg=?, finished_ts=? WHERE id=? AND state='uploading'",
               (msg[:500], time.time(), jid))

    try:
        update('UPDATE jobs SET msg=? WHERE id=?', ('Đang đọc danh sách ảnh trong link…', jid))
        if isinstance(links, str):
            links = [links]
        stt = links_state(links, 3600)
        if stt['state'] == 'error':
            return fail(stt['error'])
        if stt['state'] != 'ready':
            return fail('Đọc link quá lâu — gửi link nhỏ hơn hoặc chia thành nhiều link.')
        prov, entries = stt['prov'], list(stt['entries'])
        if not entries:
            return fail('Không có ảnh .jpg/.png/.webp trong link (kể cả thư mục con).')
        if folders:
            entries = filter_folders(entries, folders)
            if not entries:
                return fail('Không có ảnh nào trong các thư mục / plan đã chọn.')
        n_fixed = 0
        if fixes:                   # ảnh đặt sai Code_RP → đổi sang mã đúng (người dùng đã xác nhận)
            entries, n_fixed = apply_code_fixes(entries, fixes)
        if codes:
            r0 = con.execute('SELECT user_id FROM jobs WHERE id=?', (jid,)).fetchone()
            entries = filter_entries_by_codes(con, r0['user_id'] if r0 else None, entries, codes)
            if not entries:
                return fail('Không có ảnh nào thuộc các mã đã chọn trong link.')
            try:
                mark_missing_add(con, jid, r0['user_id'] if r0 else None, [e['rel'] for e in entries], codes)
            except Exception as x:          # không chặn việc xuất
                print('mark_missing_add', type(x).__name__, x, file=sys.stderr)
        known = sum(e.get('size') or 0 for e in entries)
        if known > JOB_MAX_GB * 1024 ** 3:
            return fail(f'Ảnh trong link quá {JOB_MAX_GB:g} GB — chia nhỏ báo cáo.')
        if shutil.disk_usage(DATA).free - known < DISK_RESERVE_GB * 1024 ** 3:
            return fail('Máy chủ sắp đầy ổ đĩa — báo quản trị dọn bớt.')
        lock = threading.Lock()
        got, errs, stop = {}, [], [False]

        def one(e):
            if stop[0]:
                return
            rel = clean_rel(e['rel'], 'avatars')
            if not rel:
                with lock:
                    errs.append(e['rel'])
                return
            try:
                data = LF.fetch(e)
            except LF.LinkError as x:
                with lock:
                    errs.append(f"{e['rel']} ({x})")
                return
            if not _looks_like_image(data):
                with lock:
                    errs.append(f"{e['rel']} (không phải ảnh)")
                return
            if stop[0]:
                return
            atomic_write(os.path.join(d, 'photos', *rel.split('/')), data)
            with lock:
                got[rel] = len(data)

        n = len(entries)
        with ThreadPoolExecutor(6) as ex:
            for i, _ in enumerate(ex.map(one, entries), 1):
                if i % 20 == 0 or i == n:
                    if state() != 'uploading':
                        stop[0] = True
                        continue
                    with lock:
                        k, b = len(got), sum(got.values())
                    if b > JOB_MAX_GB * 1024 ** 3:
                        stop[0] = True
                    update('UPDATE jobs SET photos=?, bytes=?, msg=? WHERE id=?',
                           (k, b, f'Đang tải ảnh từ link: {i}/{n}', jid))
        if state() != 'uploading':
            return
        k, b = len(got), sum(got.values())
        if b > JOB_MAX_GB * 1024 ** 3:
            return fail(f'Ảnh trong link quá {JOB_MAX_GB:g} GB — chia nhỏ báo cáo.')
        if not k:
            return fail('Không tải được ảnh nào từ link: ' + '; '.join(errs[:3]))
        note = f'Đã lấy {k} ảnh từ link' + (f' (bỏ qua {len(errs)} file lỗi)' if errs else '') + (
            f' · đổi mã {n_fixed} ảnh đặt sai Code_RP' if n_fixed else '')
        with open(os.path.join(d, 'link.json'), 'w', encoding='utf-8') as f:
            json.dump({'links': links, 'provider': prov, 'photos': k, 'errors': errs[:200]}, f, ensure_ascii=False)
        if start:
            update("UPDATE jobs SET photos=?, bytes=?, state='queued', msg=? WHERE id=? AND state='uploading'",
                   (k, b, note + ' — đang chờ tới lượt xuất…', jid))
            with _write_lock:
                r = con.execute('SELECT user_id FROM jobs WHERE id=?', (jid,)).fetchone()
                audit(con, r['user_id'] if r else None, 'job', f'{jid} {k} ảnh từ link {prov} {b // 1048576} MB')
                con.commit()
            _job_wake.set()
        else:
            update('UPDATE jobs SET photos=?, bytes=?, msg=? WHERE id=?', (k, b, note + '.', jid))
    except LF.LinkError as e:
        fail(str(e))
    except Exception as e:
        import traceback
        traceback.print_exc()
        fail(f'Lỗi khi lấy ảnh từ link: {type(e).__name__}')
    finally:
        _link_busy.discard(jid)
        try:
            os.remove(os.path.join(d, 'link.json.part'))
        except OSError:
            pass
        con.close()


def job_public(r, with_result=True):
    d = {'id': r['id'], 'title': r['title'], 'state': r['state'], 'created_at': r['created_at'],
         'photos': r['photos'], 'bytes': r['bytes'], 'msg': r['msg']}
    if r['state'] == 'running':
        st = read_status(r['id'])
        d.update({'done': st.get('done', 0), 'total': st.get('total', 0),
                  'msg': st.get('msg') or r['msg'], 'stats': st.get('stats'),
                  'log': (st.get('log') or [])[-5:]})
    elif with_result and r['result']:
        try:
            d.update(json.loads(r['result']))
        except Exception:
            pass
        d['msg'] = r['msg'] or d.get('msg', '')
    if r['state'] == 'queued':
        d['msg'] = 'Đang chờ tới lượt xuất…'
    d['created_ts'] = r['created_ts']
    d['finished_ts'] = r['finished_ts']
    if r['state'] in ('done', 'failed', 'cancelled') and r['finished_ts']:
        d['expires_ts'] = r['finished_ts'] + JOB_KEEP_HOURS * 3600
    d['meta'] = job_meta(r['id'])
    d['disk'] = dir_bytes(job_dir(r['id']))
    return d


def job_meta(jid):
    """Mẫu / kênh / tỉnh của lần xuất — để Lịch sử ghi rõ và «Mở lại cài đặt»."""
    try:
        with open(os.path.join(job_dir(jid), 'job.json'), encoding='utf-8') as f:
            spec = json.load(f)
    except Exception:
        return {}
    o = (spec.get('preset') or {}).get('opts') or {}
    return {'preset_name': spec.get('preset_name') or '', 'dept': o.get('dept') or '',
            'style': o.get('slide_style') or '', 'channel': o.get('channel_filter') or '',
            'city': o.get('city_filter') or '', 'district': o.get('district_filter') or ''}


# ── ai đang làm việc (hiện trên web) ──
ONLINE_SECONDS = 300
_presence = {}            # user_id → (lần cuối gọi API, '' = web | tên khoá / kết nối AI)
_presence_lock = threading.Lock()


def touch_presence(uid, via=''):
    with _presence_lock:
        _presence[uid] = (time.time(), via or '')


def online_users(con):
    t = time.time()
    with _presence_lock:
        live = {uid: v for uid, v in _presence.items() if t - v[0] <= ONLINE_SECONDS}
    if not live:
        return []
    q = ','.join('?' * len(live))
    names = {r['id']: r for r in con.execute(f'SELECT id, name, email FROM users WHERE id IN ({q})', list(live))}
    out = []
    for uid, (ts, via) in sorted(live.items(), key=lambda kv: -kv[1][0]):
        r = names.get(uid)
        if r:
            out.append({'user_id': uid, 'name': r['name'] or r['email'].split('@')[0],
                        'via': via, 'ago': int(t - ts)})
    return out


def queue_ahead(con, jid):
    """Tên người có báo cáo đang chạy / chờ trước job này."""
    rows = con.execute("SELECT j.id, u.name, u.email FROM jobs j LEFT JOIN users u ON u.id=j.user_id "
                       "WHERE j.state IN ('queued','running') ORDER BY j.created_ts").fetchall()
    ids = [r['id'] for r in rows]
    if jid not in ids:
        return []
    return [(r['name'] or (r['email'] or '').split('@')[0] or '?') for r in rows[:ids.index(jid)]]


def queue_position(con, jid):
    rows = con.execute("SELECT id FROM jobs WHERE state IN ('queued','running') "
                       'ORDER BY created_ts').fetchall()
    ids = [r['id'] for r in rows]
    return ids.index(jid) if jid in ids else -1


_fields_cache = {}
_sources_cache = {}
_sources_lock = threading.Lock()


def _pipeline():
    for d in (HERE, os.path.dirname(HERE)):
        if os.path.isdir(os.path.join(d, 'autopptx2')) and d not in sys.path:
            sys.path.insert(0, d)
    from autopptx2 import pipeline as P
    return P


def _design():
    _pipeline()
    from autopptx2 import design as D
    return D


def _slide_wh(preset):
    from autopptx2.constants import slide_inches
    return slide_inches(((preset or {}).get('opts') or {}).get('slide_size') or '16:9')


def design_image_ok(rel, uid, shared_only=False):
    """Ảnh dùng trong phần tử tự do: kho «backgrounds», ảnh chung hoặc của chính người dùng."""
    rel = clean_rel(rel, 'backgrounds')
    if not rel or not (rel.startswith('shared/') or (not shared_only and rel.startswith(f'users/{uid}/'))):
        return None
    return rel if os.path.isfile(store_path('backgrounds', rel)) else None


def fields_note(fr):
    """Báo cáo điền ô của một lần xuất + lời dặn cho AI."""
    out = {k: list(fr.get(k) or [])[:60] for k in ('filled', 'unfilled', 'unmatched', 'invalid_images')}
    bits = []
    if out['unfilled']:
        bits.append('Mẫu có ô {' + '}, {'.join(out['unfilled'][:12]) + '} CHƯA có giá trị → slide để trống chỗ đó: '
                    'hỏi người dùng giá trị rồi xuất lại với fields.')
    if out['unmatched']:
        bits.append('Tên «' + '», «'.join(out['unmatched'][:12]) + '» KHÔNG khớp ô nào của mẫu (sai tên, hoặc mẫu '
                    'chưa có ô đó) — xem autopptx_design action=get → fields; cần thì thêm ô bằng ops.')
    if out['invalid_images']:
        bits.append('Ảnh của ô «' + '», «'.join(out['invalid_images'][:12]) + '» không dùng được (phải là path trong '
                    'autopptx_list_backgrounds) — giữ ảnh cũ.')
    out['note'] = ' '.join(bits) or 'Mọi ô đã điền khớp mẫu.'
    return out


def resolve_design_assets(preset, uid):
    """Làm sạch phần tử tự do của preset; gắn đường dẫn ảnh thật (_path), bỏ ảnh không dùng được."""
    lay = (preset or {}).get('layout') or {}
    if 'extras' not in lay and 'order' not in lay:
        return preset
    D = _design()
    lay = D.normalize_layout(lay)
    keep = []
    for e in lay.get('extras') or []:
        e.pop('_path', None)
        if e['type'] == 'image':
            rel = design_image_ok(e.get('src'), uid)
            if not rel:
                continue
            e['src'], e['_path'] = rel, store_path('backgrounds', rel)
        keep.append(e)
    lay['extras'] = keep
    lay['order'] = D.draw_order(lay)
    preset['layout'] = lay
    return preset


_geo_net_lock = threading.Lock()
BRAND_DEFAULT = {'name': '', 'colors': ['#1774D2', '#E8B83C', '#1B2430', '#FFFFFF'], 'fonts': [], 'logos': []}


def brand_kit(con):
    r = con.execute("SELECT v, updated_at FROM kv WHERE k='brand'").fetchone()
    try:
        b = {**BRAND_DEFAULT, **json.loads(r['v'])} if r else dict(BRAND_DEFAULT)
    except ValueError:
        b = dict(BRAND_DEFAULT)
    b['logos'] = [x for x in b.get('logos') or [] if design_image_ok(x, 0, shared_only=True)]
    b['updated_at'] = r['updated_at'] if r else None
    return b


def sources_cached(con, excel_row):
    """FILE TỔNG + kho avatar đọc sẵn, làm mới khi Excel hoặc kho avatar đổi."""
    av = con.execute("SELECT COUNT(*) n, COALESCE(MAX(updated_at),'') t FROM files "
                     "WHERE kind='avatars'").fetchone()
    key = (excel_row['owner'], excel_row['sha'], av['n'], av['t'])
    with _sources_lock:
        if key not in _sources_cache:
            P = _pipeline()
            src = P.Sources(os.path.join(STORE, 'excel', f'{excel_row["owner"]}.xlsx'),
                            os.path.join(STORE, 'avatars'))
            # Giữ tối đa 3 bản (bản chung + vài bản riêng).
            while len(_sources_cache) >= 3:
                _sources_cache.pop(next(iter(_sources_cache)))
            _sources_cache[key] = src
        return _sources_cache[key]


def excel_fields_cached(path, sha):
    if sha in _fields_cache:
        return _fields_cache[sha]
    for d in (HERE, os.path.dirname(HERE)):
        if os.path.isdir(os.path.join(d, 'autopptx2')) and d not in sys.path:
            sys.path.insert(0, d)
    from autopptx2 import pipeline as P
    res = P.excel_fields(path)
    _fields_cache.clear()
    _fields_cache[sha] = res
    return res


def builtin_presets():
    for d in (HERE, os.path.dirname(HERE)):
        if os.path.isdir(os.path.join(d, 'autopptx2')) and d not in sys.path:
            sys.path.insert(0, d)
    from autopptx2 import pipeline as P
    return {name: P.preset_template(name) for name in P.PRESET_NAMES}


# ═══════════════════════════ khoá API cho AI agent ═══════════════════════════
API_KEY_PREFIX = 'apk_'
API_KEY_MAX = 10                       # khoá còn hiệu lực / người
# Khoá API làm thay người dùng mọi việc xuất báo cáo, nhưng không được quản trị,
# đổi mật khẩu hay tự tạo khoá mới (lộ khoá không leo thang được).
API_KEY_BLOCKED = ('/admin/', '/me/password', '/me/keys', '/logout')


def new_api_key():
    return API_KEY_PREFIX + secrets.token_urlsafe(32)


def api_key_public(r):
    return {'id': r['id'], 'name': r['name'], 'prefix': r['prefix'] + '…',
            'created_at': r['created_at'], 'last_used': r['last_used'],
            'revoked': bool(r['revoked_at']), 'revoked_at': r['revoked_at']}


def key_blocked(p):
    for b in API_KEY_BLOCKED:
        root = b.rstrip('/')
        if p == root or p.startswith(root + '/'):
            return True
    return False


def openapi_spec():
    """OpenAPI 3.1 rút gọn cho AI agent: đủ để xuất báo cáo bằng khoá API."""
    def op(summary, desc='', body=None, params=None, resp='JSON {ok: true, …}'):
        o = {'summary': summary, 'responses': {'200': {'description': resp}}}
        if desc:
            o['description'] = desc
        if params:
            o['parameters'] = params
        if body:
            o['requestBody'] = body
        return o
    jid = {'name': 'id', 'in': 'path', 'required': True, 'schema': {'type': 'string', 'pattern': '^[a-z0-9]{16}$'}}
    path_p = {'name': 'path', 'in': 'path', 'required': True,
              'schema': {'type': 'string'}, 'description': 'Đường dẫn tương đối của ảnh, vd «Tuần 45/HLBAUCAT_1.jpg»'}
    js = lambda props, req=(): {'required': True, 'content': {'application/json': {'schema': {
        'type': 'object', 'properties': props, 'required': list(req)}}}}
    binary = lambda ct: {'required': True, 'content': {ct: {'schema': {'type': 'string', 'format': 'binary'}}}}
    return {
        'openapi': '3.1.0',
        'info': {'title': 'AutoPPTX Web API', 'version': '1.0',
                 'description': 'Xuất báo cáo hình ảnh PPTX của Golden Asia. Xác thực: '
                                'Authorization: Bearer apk_… (khoá API tạo trên web, menu tài khoản → '
                                'Khoá API cho AI agent). Hướng dẫn từng bước: GET /api/agent.'},
        'servers': [{'url': (URL_PREFIX or '') + '/api'}],
        'components': {'securitySchemes': {'apiKey': {'type': 'http', 'scheme': 'bearer'}}},
        'security': [{'apiKey': []}],
        'paths': {
            '/me': {'get': op('Tài khoản đang dùng khoá')},
            '/presets': {'get': op('Danh sách mẫu slide', 'id dạng «builtin:Báo cáo» hoặc số.')},
            '/manifest/backgrounds': {'get': op('Ảnh nền dùng được', 'path dùng cho trường background khi tạo lần xuất.')},
            '/excel/meta': {'get': op('FILE TỔNG đang áp dụng')},
            '/excel/fields': {'get': op('Kênh / tỉnh / quận có trong FILE TỔNG', 'Giá trị cho overrides.channel_filter, city_filter, district_filter.')},
            '/analyze': {'post': op('Thử khớp tên ảnh với FILE TỔNG trước khi tải ảnh',
                                    'Chỉ gửi TÊN file; trả nhóm theo mã, mã không có trong FILE TỔNG, mã thiếu avatar.',
                                    js({'files': {'type': 'array', 'items': {'type': 'string'}},
                                        'preset_id': {'type': 'string'}}, ['files']))},
            '/jobs': {
                'get': op('20 lần xuất gần nhất'),
                'post': op('Tạo lần xuất (trạng thái uploading)', 'Trả {id}. Tối đa 3 lần xuất chưa xong / người.',
                           js({'title': {'type': 'string', 'description': 'Tên file PPTX'},
                               'preset_id': {'type': 'string', 'description': 'Từ GET /presets; bỏ trống = mẫu mặc định'},
                               'background': {'type': 'string', 'description': 'path từ GET /manifest/backgrounds'},
                               'overrides': {'type': 'object', 'description': 'Ghi đè tuỳ chọn mẫu: n_per_slide, sort_mode, channel_filter, city_filter, district_filter, slides_per_file, fx{use_timestamp, stamp_location, stamp_address, minimap…}, qty_show{LCD,DP,DS,GP}'}}))},
            '/jobs/{id}': {
                'get': op('Trạng thái lần xuất', 'state: uploading → queued → running → done | failed | cancelled. Khi done có files[{name,size}] và report.', params=[jid]),
                'delete': op('Xoá lần xuất đã xong', params=[jid])},
            '/jobs/{id}/photos/{path}': {'put': op('Tải 1 ảnh lên (thân = byte ảnh)', 'Tên file ảnh phải bắt đầu bằng Code_RP (vd HLBAUCAT_2.jpg); thư mục con được giữ.',
                                                   binary('image/jpeg'), [jid, path_p])},
            '/jobs/{id}/order-list': {'put': op('Tuỳ chọn: list Excel xếp thứ tự slide', body=binary('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'), params=[jid])},
            '/jobs/{id}/link': {'post': op('Thay cho tải ảnh: máy chủ tự lấy ảnh từ link thư mục Google Drive / OneDrive',
                                           'Link chia sẻ «Bất kỳ ai có liên kết»; lấy cả thư mục con. start=true (mặc định) tự bắt đầu xuất.',
                                           js({'link': {'type': 'string'}, 'start': {'type': 'boolean'}}, ['link']), [jid])},
            '/link/list': {'post': op('Liệt kê tên ảnh trong link thư mục (để gửi vào /analyze trước khi xuất)',
                                      body=js({'link': {'type': 'string'}}, ['link']))},
            '/jobs/{id}/start': {'post': op('Bắt đầu xuất sau khi tải đủ ảnh', params=[jid])},
            '/jobs/{id}/cancel': {'post': op('Huỷ', params=[jid])},
            '/jobs/{id}/files/{name}': {'get': op('Tải file kết quả (PPTX/Excel)', params=[jid, {'name': 'name', 'in': 'path', 'required': True, 'schema': {'type': 'string'}}],
                                                  resp='File; giữ 24 giờ')},
        },
    }


# ═══════════════════════════ MCP từ xa + OAuth (Gemini, Claude web, ChatGPT…) ═══════════════════════════
OAUTH_SCOPE = 'autopptx'
OAUTH_TOKEN_DAYS = 90
OAUTH_PARAMS = ('response_type', 'client_id', 'redirect_uri', 'state', 'code_challenge',
                'code_challenge_method', 'scope', 'resource')
MCP_VERSIONS = ('2025-06-18', '2025-03-26', '2024-11-05')
_LOOP_OPENER = urllib.request.build_opener(urllib.request.ProxyHandler({}))
_dl_key = None


def redirect_ok(uri):
    """redirect_uri của ứng dụng AI: https://…, hoặc http://localhost cho app máy tính."""
    try:
        u = urllib.parse.urlsplit(uri)
    except ValueError:
        return False
    if u.fragment or not u.hostname:
        return False
    return u.scheme == 'https' or (u.scheme == 'http' and u.hostname in ('localhost', '127.0.0.1', '::1'))


def dl_sign(jid, name, exp):
    global _dl_key
    if _dl_key is None:
        fp = os.path.join(DATA, 'dl_secret.key')
        try:
            with open(fp, 'rb') as f:
                _dl_key = f.read()
        except OSError:
            k = secrets.token_bytes(32)
            try:
                fd = os.open(fp, os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600)
                with os.fdopen(fd, 'wb') as f:
                    f.write(k)
                _dl_key = k
            except FileExistsError:
                with open(fp, 'rb') as f:
                    _dl_key = f.read()
    return hmac.new(_dl_key, f'{jid}\n{name}\n{exp}'.encode('utf-8'), hashlib.sha256).hexdigest()[:40]


def dl_url(base, jid, name, exp):
    return f'{base}/api/dl/{jid}/{urllib.parse.quote(name)}?e={exp}&s={dl_sign(jid, name, exp)}'


REMOTE_MCP_INSTRUCTIONS = (
    'AutoPPTX xuất báo cáo hình ảnh PPTX (Golden Asia) từ ảnh hiện trường. Tên ảnh bắt đầu bằng Code_RP '
    '(vd HLBAUCAT_1.jpg); máy chủ ghép mã với FILE TỔNG để điền tên, địa chỉ, số màn, avatar. '
    'Quy trình: người dùng gửi link Google Drive / OneDrive (chia sẻ «Bất kỳ ai có liên kết») tới thư mục ảnh '
    'hoặc file nén .zip/.rar/.7z → '
    'autopptx_check_link (báo mã lạ / thiếu avatar) → hỏi người dùng tên báo cáo, mẫu → autopptx_export_from_link → '
    'autopptx_job_status (wait_seconds=8, gọi lại nhiều lần) tới khi state=done → gửi người dùng download_url. '
    'Đổi màu chữ, font, vị trí dấu ngày giờ…: autopptx_list_options rồi truyền settings. Sửa chữ trên slide '
    '(tên, địa chỉ, số màn… của từng mã) hoặc bổ sung mã thiếu trong FILE TỔNG: tham số texts. Muốn tính năng chưa có: '
    'autopptx_request_feature. Mỗi người dùng có mặc định riêng (mẫu, nền, tuỳ chọn, ghi chú): đọc bằng '
    'autopptx_get_default khi bắt đầu; người dùng nói «từ nay / mặc định…» thì autopptx_save_default. '
    'Muốn thêm chữ / logo / khung / đổi vị trí, màu trên slide (như Canva) thì dùng autopptx_design. '
    'Mẫu có Ô ĐỂ ĐIỀN (autopptx_design get → fields.need_values, vd {chien_dich}, {khach}): TRƯỚC khi xuất hỏi '
    'người dùng giá trị (hoặc lấy từ tên thư mục chiến dịch / list họ gửi) rồi truyền fields; xuất xong đọc '
    'fields_check (ô chưa điền, tên không khớp) và text_overflow (chữ tràn khung) để báo / sửa. '
    'Người dùng gửi LIST BÁN HÀNG (Excel) để so với tool / FILE TỔNG / ảnh: autopptx_compare_list; điểm bị báo thiếu '
    'mà đã có ảnh thì xem ảnh bằng autopptx_view_photos (theo next.calls) đếm số tivi thật — 1 ảnh có thể chụp 2 màn. '
    'Mã RP nằm nhầm THƯ MỤC KÊNH khác (vd điểm Fastfood trong thư mục Coffee): check_link / compare_list trả '
    'wrong_channel — báo và hỏi người dùng trước khi xuất. '
    'Ảnh đặt SAI Code_RP: autopptx_check_link / autopptx_compare_list tự gợi ý mã đúng (code_suggestions, '
    'wrong_codes) — hỏi người dùng rồi xuất với code_fixes để ảnh vào đúng slide. '
    'Ảnh thường chia thư mục theo chiến dịch, tên có tỉ lệ chụp nghiệm thu («… - 100%», «… - 10%»): ĐỌC TÊN THƯ MỤC — '
    '100% thì mọi điểm phải có ảnh, 10% / 30% chỉ chụp mẫu nên không báo từng điểm thiếu (xem plans trong kết quả); '
    'tivi (DP / LCD) mỗi màn 1 ảnh, màn GP (khung poster) chỉ cần 1 ảnh đại diện / điểm trừ khi ghi «100% GP» hoặc '
    'người dùng yêu cầu (gp_full=true). '
    'Người dùng GỬI LIST BÁN HÀNG (Excel) rồi bảo xuất: truyền list_order (thứ tự + số No. + nhóm đúng như file) '
    'hoặc list_link — slide ra ĐÚNG thứ tự list, tiêu đề slide và trang «List cửa hàng» đánh số như list, số STT '
    'cũng đóng lên góc từng ảnh («20», nhiều ảnh «20-1», «20-2»; tắt bằng photo_number=false). '
    'Người dùng TUỲ CHỈNH CÁCH ĐÁNH SỐ («đánh STT theo cột A», «theo cột BD Code», «đánh liên tục 1, 2, 3», «đánh lại '
    'từ 1 mỗi thành phố», «không đánh số»): làm đúng yêu cầu bằng list_number — với list_order thì ghi vào no đúng '
    'giá trị ô ở cột người dùng chỉ (số hoặc chữ), với list_link thì truyền list_number = chữ cột / tên cột; không '
    'tự đổi sang cách khác, không rõ cột nào thì hỏi lại. '
    'Người dùng bảo ĐÁNH SỐ STT LÊN SLIDE / LÊN ẢNH mà KHÔNG gửi list: vẫn làm được — xuất với list_number="export" '
    '(1, 2, 3… theo thứ tự slide, đóng lên tiêu đề và góc từng ảnh); đừng trả lời «không đánh được». '
    'Người dùng muốn NHÌN SLIDE LÀ THẤY CHỖ THIẾU: xuất với mark_missing=true (+ codes = list): mỗi chiến dịch 1 file, '
    'chiến dịch 100% có ô «THIẾU ẢNH»; xong báo missing_slides (file, slide số mấy, điểm, thiếu mấy màn). '
    'Nhiều link (vd mỗi khu vực một link): truyền links=[…] để gộp. Link có nhiều plan / thư mục con: '
    'autopptx_check_link trả folders — hỏi xuất chung, mỗi plan một file (split_by_folder) hay chỉ vài plan (folders). '
    'XÁC NHẬN MỘT LẦN: trước lần xuất ĐẦU TIÊN trong cuộc trò chuyện, gọi autopptx_get_default + '
    'autopptx_check_link rồi tóm tắt trong MỘT tin nhắn ngắn: số ảnh / số mã, mẫu, ảnh nền, đóng ngày giờ '
    '(bật/tắt), in địa chỉ GPS (bật/tắt + số ảnh không có GPS theo exif), mã lạ / thiếu avatar — rồi hỏi '
    '«Xuất luôn hay đổi gì?». Người dùng đã nói rõ tuỳ chọn hoặc đã xác nhận thì KHÔNG hỏi lại; các lần xuất '
    'sau trong cùng cuộc trò chuyện (vd nhiều kênh, nhiều tuần) dùng lại lựa chọn đó, không hỏi nữa. '
    'Người dùng muốn đổi hẳn thì autopptx_save_default. Ngày giờ / địa chỉ luôn lấy từ EXIF thật của ảnh — '
    'không bịa. Không tự xuất khi người dùng chưa đồng ý.')

_O = lambda required=(), **props: dict({'type': 'object', 'properties': props},
                                       **({'required': list(required)} if required else {}))
_T = lambda d: {'type': 'string', 'description': d}
_B = lambda d: {'type': 'boolean', 'description': d}
_I = lambda d: {'type': 'integer', 'description': d}
_LINK = _T('Link chia sẻ Google Drive / OneDrive / SharePoint (quyền «Bất kỳ ai có liên kết»): THƯ MỤC ảnh '
           '(lấy cả thư mục con), FILE NÉN .zip / .rar / .7z chứa ảnh (máy chủ tự giải nén), hoặc 1 ảnh.')
REMOTE_TOOLS = [
    ('autopptx_whoami', 'Tài khoản AutoPPTX đang kết nối và FILE TỔNG đang dùng. Gọi đầu tiên để kiểm tra.',
     _O(), 'mt_whoami'),
    ('autopptx_list_presets', 'Danh sách mẫu slide (id dùng cho preset_id, vd builtin:SALESKIT).',
     _O(), 'mt_presets'),
    ('autopptx_list_backgrounds',
     'Ảnh nền slide + logo trong kho, KÈM ẢNH THU NHỎ để xem: path (dùng cho background / src của logo), '
     'độ sáng (sáng / vừa / tối), màu chủ đạo, màu chữ nên dùng. Dùng để gợi ý nền theo ý người dùng '
     '(vd «nền sáng hơn», «nền màu vàng»).', _O(), 'mt_backgrounds'),
    ('autopptx_list_filters', 'Kênh / tỉnh / quận có trong FILE TỔNG (giá trị cho channel, city, district).',
     _O(), 'mt_filters'),
    ('autopptx_check_link',
     'Kiểm tra link thư mục ảnh TRƯỚC khi xuất: số ảnh, số slide, mã không có trong FILE TỔNG, mã ghép gần đúng, '
     'mã thiếu avatar, duplicates (ảnh trùng / gần giống — nhất là cùng ảnh ở 2 điểm khác nhau), '
     'exif (bao nhiêu ảnh có GPS để in địa chỉ / có ngày chụp), folders (các plan / thư mục con: '
     'số ảnh, số mã). Nhận nhiều link (links). Không xuất gì.',
     _O(link=_LINK, links={'type': 'array', 'items': {'type': 'string'},
               'description': 'NHIỀU link (thư mục / file nén) gộp chung một lần — dùng thay hoặc cùng link'},
        folders={'type': 'array', 'items': {'type': 'string'},
                 'description': 'Chỉ lấy các thư mục con / plan này (tên trong folders của autopptx_check_link)'},
        preset_id=_T('Mẫu slide (tuỳ chọn)')), 'mt_check_link'),
    ('autopptx_compare_list',
     'SO SÁNH LIST BÁN HÀNG (list điểm đã bán / cần nghiệm thu) với FILE TỔNG và ảnh trong link: theo từng kênh — '
     'điểm đủ ảnh, điểm THIẾU ẢNH (cần bao nhiêu theo số màn, đang có bao nhiêu), mã KHÔNG CÓ TRONG FILE TỔNG, '
     'điểm tạm off, và mã CÓ ẢNH NHƯNG KHÔNG NẰM TRONG LIST. Người dùng gửi file Excel: tự đọc cột Code_RP / mã '
     'điểm trong file rồi truyền codes; hoặc file nằm trên Drive / OneDrive thì truyền list_link. Không xuất gì. '
     '«Thiếu ảnh» ở đây đếm theo SỐ TẤM ẢNH — 1 ảnh có thể chụp 2 tivi: có link ảnh thì gọi tiếp autopptx_view_photos '
     'theo next.calls để nhìn ảnh, đếm số màn thật rồi mới kết luận thiếu. Ảnh chia thư mục chiến dịch có tỉ lệ '
     '(«- 100%», «- 10%») thì kết quả có plans: đánh giá thiếu theo từng plan (10% chỉ cần chụp mẫu).',
     _O(codes={'type': 'array', 'items': {'type': 'string'},
               'description': 'Mã điểm (Code_RP) trong list bán hàng, đọc từ file người dùng gửi'},
        list_link=_T('Link file Excel list bán hàng trên Google Drive / OneDrive / Google Sheets (thay cho codes)'),
        link=_T('Link thư mục / file nén ẢNH để kiểm tra thiếu ảnh (tuỳ chọn; bỏ trống = chỉ đối chiếu mã)'),
        links={'type': 'array', 'items': {'type': 'string'},
               'description': 'NHIỀU link (thư mục / file nén) gộp chung một lần — dùng thay hoặc cùng link'},
        folders={'type': 'array', 'items': {'type': 'string'},
                 'description': 'Chỉ lấy các thư mục con / plan này (tên trong folders của autopptx_check_link)'},
        gp_full=_B('Màn GP phải có ảnh từng khung (mặc định GP chỉ cần 1 ảnh đại diện / điểm)')),
     'mt_compare_list'),
    ('autopptx_check_file_names',
     'Kiểm tra danh sách TÊN file ảnh (không cần ảnh): mã không có trong FILE TỔNG, mã thiếu avatar, số slide.',
     _O(['file_names'], file_names={'type': 'array', 'items': {'type': 'string'},
                                    'description': 'Tên file ảnh, vd ["HLBAUCAT_1.jpg", "PLHOANGDIEU_2.jpg"]'},
        preset_id=_T('Mẫu slide (tuỳ chọn)')), 'mt_check_names'),
    ('autopptx_export_from_link',
     'Xuất báo cáo PPTX từ link thư mục ảnh: máy chủ tự tải ảnh từ link, dựng slide (avatar, bảng thông tin, '
     'đóng dấu ngày giờ/địa điểm) và trả link tải. Chạy nền vài phút — theo dõi bằng autopptx_job_status.',
     _O(['title'], link=_LINK, links={'type': 'array', 'items': {'type': 'string'},
               'description': 'NHIỀU link (thư mục / file nén) gộp chung một lần — dùng thay hoặc cùng link'},
        folders={'type': 'array', 'items': {'type': 'string'},
                 'description': 'Chỉ lấy các thư mục con / plan này (tên trong folders của autopptx_check_link)'},
        split_by_folder=_B('true = MỖI PLAN / thư mục con MỘT FILE PPTX riêng (trong cùng một lần xuất)'),
        gp_full=_B('Màn GP (khung poster) phải có ảnh TỪNG khung. Mặc định GP chỉ cần 1 ảnh đại diện / điểm (thực tế '
                   'nghiệm thu), màn tivi DP / LCD vẫn đếm từng màn. Chỉ bật khi người dùng / khách yêu cầu ảnh từng '
                   'khung GP; tên thư mục ghi «100% GP» thì tự tính đủ.'),
        mark_missing=_B('Ô TRỐNG BÁO THIẾU: mỗi thư mục chiến dịch một file; chiến dịch «… - 100%» chèn ô «THIẾU ẢNH» '
                        'cho đủ số màn (tivi mỗi màn 1 ô; GP chỉ cần 1 ảnh / điểm trừ gp_full), điểm trong list (codes) chưa có ảnh '
                        'thì có slide toàn ô trống; chiến dịch 10% / 30% không chèn. Xong trả missing_slides (file, '
                        'số slide). Dùng khi người dùng muốn nhìn slide là thấy chỗ thiếu.'),
        code_fixes=_T('Ảnh đặt SAI Code_RP → gắn vào đúng điểm khi xuất, JSON {"MÃ_SAI": "MÃ_ĐÚNG"} (vd '
                      '{"HLBAUCA": "HLBAUCAT"}). CHỈ dùng gợi ý trong code_suggestions / wrong_codes mà người dùng '
                      'đã đồng ý.'),
        title=_T('Tên báo cáo / tên file PPTX, vd «Báo cáo CF W48»'),
        preset_id=_T('Mẫu slide từ autopptx_list_presets; bỏ trống = mẫu mặc định «Báo cáo»'),
        background=_T('path ảnh nền từ autopptx_list_backgrounds (tuỳ chọn)'),
        channel=_T('Chỉ xuất kênh này (tuỳ chọn, xem autopptx_list_filters)'),
        city=_T('Chỉ xuất tỉnh/thành này (tuỳ chọn)'),
        district=_T('Chỉ xuất quận/huyện này (tuỳ chọn)'),
        per_slide=_I('Số ảnh mỗi slide 1–9 (tuỳ chọn, mặc định theo mẫu)'),
        output=_T('pptx (mặc định: báo cáo PowerPoint) | images (CHỈ ảnh gốc đã đóng dấu ngày giờ / địa chỉ, '
                  'gói ZIP theo thư mục mã — không làm slide)'),
        codes={'type': 'array', 'items': {'type': 'string'},
               'description': 'CHỈ xuất ảnh của các mã này (vd các điểm trong list bán hàng sau autopptx_compare_list); '
                              'bỏ trống = mọi ảnh trong link'},
        list_order=_T('LIST BÁN HÀNG người dùng gửi (Excel đính kèm): slide xuất ĐÚNG thứ tự list và ĐÁNH SỐ như list. '
                      'JSON [{"no": 23, "code": "HLCALMETTE", "group": "COFFEE SHOP AND MILK TEA IN HO CHI MINH"}, …] '
                      'theo đúng thứ tự dòng trong file; no = số ở cột No./STT (list thường đánh lại từ 1 mỗi nhóm / '
                      'thành phố — giữ nguyên), group = dòng tiêu đề nhóm phía trên. Điểm nhiều dòng (mỗi khu một '
                      'dòng) chỉ ghi 1 lần.'),
        list_link=_T('Hoặc link file Excel list bán hàng trên Drive / OneDrive / Google Sheets — máy chủ tự đọc thứ '
                     'tự + số No. + nhóm (thay cho list_order).'),
        list_number=_T('Cách ĐÁNH SỐ slide theo list (người dùng tuỳ chỉnh): "no" (mặc định: cột No./STT của list) | '
                       'chữ cột Excel "A", "B"… hoặc tên cột tiêu đề (vd "BD Code") — lấy giá trị ô ở cột đó | '
                       '"export" (1, 2, 3… LIÊN TỤC chỉ các điểm ĐƯỢC XUẤT, không nhảy số — dùng khi người dùng bảo '
                       '«đánh số liên tục 1, 2, 3») | "seq" (vị trí của điểm trong CẢ list, đếm xuyên các nhóm: điểm '
                       'chưa có ảnh vẫn chiếm số nên slide có thể nhảy số) | "group" (vị trí trong list, đánh lại từ 1 '
                       'mỗi nhóm / thành phố) | "none" (không đánh số). Chữ cột / tên cột chỉ máy chủ tự đọc được khi '
                       'dùng list_link; với list_order thì bạn ghi sẵn giá trị ô cột đó vào no của từng dòng (và vẫn '
                       'truyền list_number để ghi nhận). "export" / "seq" / "group" / "none" dùng được cho cả hai. '
                       'KHÔNG CÓ LIST mà người dùng vẫn bảo «đánh số STT lên slide / lên ảnh»: truyền "export" — máy chủ '
                       'đánh 1, 2, 3… theo thứ tự slide (tiêu đề slide + góc từng ảnh, trùng STT trang «List cửa hàng»); '
                       'các kiểu "no" / chữ cột / "group" cần có list mới đánh được. '
                       'Xong, autopptx_job_status trả list_check (điểm có ảnh nhưng không có trong list).'),
        list_sheets={'type': 'array', 'items': {'type': 'string'},
                     'description': 'Chỉ đọc các sheet này của file list (vd ["F&B List"]); bỏ trống = mọi sheet có cột mã RP'},
        fields=_T('ĐIỀN Ô CỦA MẪU cho riêng lần xuất này — JSON object {tên ô: giá trị}, vd {"chien_dich": "FPT '
                  'Macbook", "khach": "VCB", "logo_khach": "shared/logo/vcb.png"}. Tên ô = biến tự đặt {…} trong chữ, '
                  'hoặc name của phần tử (chữ: thay cả nội dung; ảnh: đổi src). Xem các ô của mẫu ở autopptx_design '
                  'action=get → fields. Kết quả trả fields_check: unfilled (ô chưa có giá trị, slide để trống), '
                  'unmatched (tên không khớp ô nào), invalid_images.'),
        photo_number=_B('Đóng SỐ STT CỦA LIST lên góc trên-trái TỪNG ẢNH trên slide (điểm 1 ảnh: «20»; nhiều ảnh: '
                        '«20-1», «20-2»… — ô «THIẾU ẢNH» cũng mang số). Mặc định BẬT khi xuất theo list hoặc khi '
                        'list_number="export" không có list; người dùng '
                        'bảo «không đóng số lên ảnh» thì truyền false.'),
        slides_per_file=_I('Tách file mỗi N slide, vd 200 (0 = một file)'),
        stamp_datetime=_B('Đóng dấu ngày giờ chụp (EXIF) lên ảnh. Ảnh không có ngày chụp trong EXIF thì để trống '
                          '(kết quả có no_exif_date). Bỏ trống = theo mặc định (autopptx_get_default.stamps)'),
        stamp_location=_B('In địa chỉ theo GPS (EXIF) của ảnh. Bỏ trống = theo mặc định'),
        stamp_address=_B('In ĐỊA CHỈ ĐIỂM lấy từ FILE TỔNG lên ảnh, chỉ địa chỉ + quận, không kèm nhãn (địa chỉ của điểm, KHÔNG '
                         'phải nơi chụp). Dùng khi ảnh không có GPS (gửi qua Zalo / Messenger) mà người dùng vẫn muốn '
                         'thấy địa chỉ trên ảnh. Bật cùng stamp_location thì ảnh có GPS in nơi chụp thật, ảnh không có '
                         'GPS mới in địa chỉ điểm. Bỏ trống = theo mặc định'),
        minimap=_B('Mini-map góc ảnh'),
        text_color=_T('Màu chữ chung #RRGGBB (tuỳ chọn)'),
        title_color=_T('Màu tiêu đề #RRGGBB (tuỳ chọn)'),
        stamp_color=_T('Màu chữ dấu ngày giờ #RRGGBB (tuỳ chọn)'),
        font=_T('Font chữ, vd Arial, Tahoma (tuỳ chọn)'),
        watermark=_T('Chữ watermark chìm trên ảnh (tuỳ chọn)'),
        settings=_T('Tuỳ chọn khác dạng JSON {key: giá trị}, key lấy từ autopptx_list_options, '
                    'vd {"layout.title.size": 28, "fx.position": "top_left", "visible.avatar": false}'),
        texts=_T('Sửa CHỮ trên slide cho lần xuất này (FILE TỔNG không đổi), JSON {Code_RP: {cột: giá trị}}. '
                 'Cột: Name, Address, District, City, Channel, Location, Note, Size, LCD, DP, DS, GP, GP_Inside, '
                 'GP_Ground, GP_Parking, TrafficDay, TrafficWeek… Mã chưa có trong FILE TỔNG thì thêm thông tin '
                 'mới, vd {"HLBAUCAT": {"Name": "Highlands Bàu Cát", "Address": "12 Bàu Cát, Tân Bình"}}')),
     'mt_export_link'),
    ('autopptx_list_options',
     'Mọi tuỳ chọn trình bày AI được đổi khi xuất (màu chữ, font, cỡ chữ, căn lề, ẩn/hiện phần, vị trí / màu / '
     'định dạng dấu ngày giờ, watermark, mini-map, khổ slide, thứ tự, tách file…) kèm giá trị hiện tại của mẫu. '
     'Dùng key trong settings của autopptx_export_from_link.',
     _O(preset_id=_T('Mẫu để xem giá trị hiện tại (tuỳ chọn)')), 'mt_options'),
    ('autopptx_get_default',
     'Mặc định riêng của người dùng này (mẫu, ảnh nền, tuỳ chọn, ghi chú đã nhớ). Gọi khi bắt đầu để biết '
     'người dùng thích gì; autopptx_export_from_link tự dùng mặc định này khi không truyền preset_id / background.',
     _O(), 'mt_get_default'),
    ('autopptx_save_default',
     'GHI NHỚ lựa chọn cho các lần xuất sau của người dùng này (mỗi tài khoản một bản riêng). Dùng khi người dùng '
     'nói «từ nay», «mặc định», «lần sau luôn…». settings được GỘP với cái đã nhớ.',
     _O(settings=_T('JSON {key: giá trị} từ autopptx_list_options, vd {"fx.position": "top_left"}'),
        preset_id=_T('Mẫu mặc định mới (tuỳ chọn)'),
        background=_T('path ảnh nền mặc định; chuỗi rỗng = nền trắng (tuỳ chọn)'),
        notes=_T('Ghi chú AI cần nhớ, vd «tên báo cáo dạng Report W.. Tỉnh»; thay ghi chú cũ'),
        reset=_B('true = xoá mặc định, quay về mẫu «Báo cáo» nền trắng')), 'mt_save_default'),
    ('autopptx_view_photos',
     'XEM ảnh trong link (ảnh thu nhỏ) kèm số màn theo FILE TỔNG của từng mã — để AI đếm số tivi / màn hình trong '
     'ảnh và xác nhận ảnh đã đủ (vd điểm có 2 tivi thì cần thấy đủ 2 màn). Mỗi lần tối đa 24 ảnh; chọn codes để '
     'xem từng mã.',
     _O(['link'], link=_LINK,
        codes={'type': 'array', 'items': {'type': 'string'}, 'description': 'Chỉ xem các Code_RP này (tuỳ chọn)'},
        max_images=_I('Tổng số ảnh trả về, 1–24 (mặc định 8 — ít ảnh thì AI phân tích nhanh hơn)'),
        max_per_code=_I('Số ảnh mỗi mã, 1–24 (mặc định 3; kiểm tra thiếu ảnh thì 24 để xem hết)'),
        offset=_I('Bỏ qua N ảnh đầu của mỗi mã — xem tiếp khi kết quả báo photos_more (dùng next trong kết quả)')),
     'mt_view_photos'),
    ('autopptx_design',
     'THIẾT KẾ slide kiểu Canva cho các lần xuất của người dùng này: xem (action=get) và thêm / sửa / xoá phần tử '
     '(action=apply): chữ (có biến {ten_diem}, {dia_chi}, {ngay}, {tuan}…), hình chữ nhật / bo góc / tròn, đường kẻ, '
     'logo / ảnh; đổi vị trí, màu, cỡ của tiêu đề, bảng thông tin, ảnh hiện trường. Ví dụ ops: '
     '[{"op":"add","type":"text","text":"BÁO CÁO {tuan}","position":"top_right","w":3,"h":0.5,"color":"#FFFFFF",'
     '"fill":"#1774D2","radius":30,"bold":true,"size":16}, {"op":"update","id":"title","color":"auto"}, '
     '{"op":"add","type":"image","src":"shared/logo/ga.png","position":"top_left","w":1.2,"h":0.6}, '
     '{"op":"delete","id":"x1a2b3"}]. Gọi get trước để biết id, khổ slide và vị trí đang có. Ô ĐỂ ĐIỀN MỖI LẦN XUẤT: '
     'đặt biến riêng trong chữ («CHIẾN DỊCH {chien_dich}») hoặc đặt name cho phần tử chữ / ảnh, rồi khi xuất truyền '
     'fields = {"chien_dich": "…"}; get trả fields.need_values (ô cần giá trị) và fields.named.',
     _O(action=_T('get (xem) | apply (áp ops) | reset (xoá mọi phần tử tự do)'),
        ops=_T('JSON mảng lệnh: op = add | update | delete | order | clear; type = text | rect | ellipse | '
               'line | image; x, y, w, h (inch), position (top_left, top_center, top_right, middle_left, center, '
               'middle_right, bottom_left, bottom_center, bottom_right), text, size, color, fill, stroke, '
               'stroke_w, radius (0–50), opacity, rot, bold, italic, align, valign, src, fit (contain = vừa khung, '
               'không cắt | cover = phủ kín khung, cắt viền — dùng cho ảnh / logo tự thêm và cả id "image" (ảnh hiện '
               'trường), "avatar"), name (ĐẶT TÊN Ô để điền khi xuất), autofit (chữ tự co vừa khung, mặc định bật), '
               'min_size (cỡ nhỏ nhất khi co), max_lines, to (front|back|up|down)')), 'mt_design'),
    ('autopptx_request_feature',
     'Gửi đề xuất tính năng mới / góp ý cho quản trị AutoPPTX khi người dùng muốn thứ chưa có trong '
     'autopptx_list_options (vd thêm cột thông tin, kiểu slide mới).',
     _O(['description'], description=_T('Mô tả rõ tính năng / lỗi người dùng muốn')), 'mt_feature'),
    ('autopptx_job_status',
     'Trạng thái một lần xuất; khi state=done có files[].download_url (tải không cần đăng nhập, hết hạn sau 24 giờ).',
     _O(['job_id'], job_id=_T('job_id từ autopptx_export_from_link'),
        wait_seconds=_I('Chờ tối đa bấy nhiêu giây (0–8). Chưa xong thì gọi lại sau vài giây')), 'mt_job_status'),
    ('autopptx_list_jobs', '20 lần xuất gần nhất của tài khoản (kèm link tải nếu còn hạn).', _O(), 'mt_list_jobs'),
    ('autopptx_cancel_job', 'Huỷ lần xuất đang lấy ảnh / chờ / chạy.',
     _O(['job_id'], job_id=_T('job_id')), 'mt_cancel'),
    ('autopptx_delete_jobs',
     'XOÁ HẲN file kết quả của lần xuất đã xong để giải phóng bộ nhớ máy chủ (link tải sẽ hết dùng được). '
     'Chỉ gọi khi người dùng yêu cầu xoá, sau khi họ đã tải file về.',
     _O(job_id=_T('Xoá một lần xuất (job_id)'),
        all_finished=_B('true = xoá mọi lần xuất đã xong / lỗi / huỷ của người dùng này')), 'mt_delete_jobs'),
]
REMOTE_TOOLS_BY_NAME = {t[0]: t for t in REMOTE_TOOLS}

# ═══════════════════════════ tuỳ chọn trình bày cho AI agent ═══════════════════════════
# (khoá dạng chấm, kiểu, mô tả, ràng buộc). Chỉ các tuỳ chọn trình bày an toàn: KHÔNG có các mục
# sửa / giả ngày giờ hoặc GPS của ảnh (fix_date, random_*, simulate_*) — ảnh báo cáo phải đúng thật.
_POS = ['bottom_right', 'bottom_left', 'top_right', 'top_left']
STYLE_OPTIONS = [
    ('layout.font.name', 'text', 'Font chữ chung (tiêu đề, bảng thông tin) — PowerPoint của người xem '
                                 'phải có font này; nên dùng Arial, Tahoma, Segoe UI, Times New Roman', None),
    ('layout.font.color', 'color', 'Màu chữ chung (#RRGGBB; auto = tự đen / trắng theo ảnh nền)', None),
    ('layout.font.bold', 'bool', 'Chữ đậm', None),
    ('layout.font.italic', 'bool', 'Chữ nghiêng', None),
    ('layout.title.color', 'color', 'Màu tiêu đề (tên điểm); trống = màu chữ chung; auto = tự theo nền', None),
    ('layout.title.size', 'number', 'Cỡ chữ tiêu đề (pt)', (8, 60)),
    ('layout.title.align', 'choice', 'Căn tiêu đề', ['left', 'center', 'right']),
    ('layout.title.upper', 'bool', 'VIẾT HOA tiêu đề', None),
    ('layout.title.font', 'text', 'Font riêng cho tiêu đề (trống = font chung)', None),
    ('layout.info.size', 'number', 'Cỡ chữ bảng thông tin (pt)', (6, 40)),
    ('layout.info.accent_color', 'color', 'Màu nhấn bảng thông tin (nhãn, đường kẻ); trống = mặc định', None),
    ('layout.info.align', 'choice', 'Căn chữ bảng thông tin', ['left', 'center', 'right']),
    ('layout.info.font', 'text', 'Font riêng cho bảng thông tin (trống = font chung)', None),
    ('layout.channel.color', 'color', 'Màu dòng kênh (góc dưới slide); auto = tự theo nền', None),
    ('layout.channel.size', 'number', 'Cỡ chữ dòng kênh (pt)', (6, 40)),
    ('layout.image.fit_mode', 'choice', 'fill = ảnh lấp đầy khung (cắt mép), fit = vừa khung (không cắt)',
     ['fill', 'fit']),
    ('layout.image.gap', 'number', 'Khoảng cách giữa các ảnh (inch)', (0, 1)),
    ('channel_enabled', 'bool', 'Hiện dòng kênh', None),
    ('channel_template', 'text', 'Nội dung dòng kênh; {channel} = tên kênh, vd «Report {channel} 2026»', None),
    ('visible.image', 'bool', 'Hiện ảnh hiện trường', None),
    ('visible.avatar', 'bool', 'Hiện avatar điểm', None),
    ('visible.title', 'bool', 'Hiện tiêu đề', None),
    ('visible.info', 'bool', 'Hiện bảng thông tin', None),
    ('visible.channel', 'bool', 'Hiện dòng kênh', None),
    ('slide_size', 'choice', 'Khổ slide', ['16:9', '4:3']),
    ('sort_mode', 'choice', 'Thứ tự điểm: city = theo tỉnh Bắc → Nam; list = theo thứ tự FILE TỔNG', ['city', 'list']),
    ('split_export_by', 'choice', 'Tách thành nhiều file theo tỉnh / quận', ['none', 'city', 'district']),
    ('n_per_slide', 'int', 'Số ảnh mỗi slide (0 = theo mẫu)', (0, 9)),
    ('slides_per_file', 'int', 'Tách file mỗi N slide (0 = một file)', (0, 2000)),
    ('write_checklist', 'bool', 'Kèm file Excel checklist', None),
    ('store_index', 'bool', 'Kèm file Excel danh sách điểm', None),
    ('qty_show.LCD', 'bool', 'Tính màn LCD vào Quantity', None),
    ('qty_show.DP', 'bool', 'Tính DP vào Quantity', None),
    ('qty_show.DS', 'bool', 'Tính DS vào Quantity', None),
    ('qty_show.GP', 'bool', 'Tính GP vào Quantity', None),
    ('fx.use_timestamp', 'bool', 'Đóng dấu ngày giờ chụp (EXIF thật của ảnh)', None),
    ('fx.text_color', 'color', 'Màu chữ dấu ngày giờ / địa điểm', None),
    ('fx.font_scale', 'number', 'Cỡ chữ dấu ngày giờ (% chiều cao ảnh)', (1, 12)),
    ('fx.position', 'choice', 'Vị trí dấu ngày giờ: 4 góc, hoặc "custom" = đặt tuỳ ý theo fx.stamp_x / fx.stamp_y',
     _POS + ['custom']),
    ('fx.stamp_x', 'number', 'Khi fx.position = "custom": vị trí ngang của chữ dấu (%), 0 = sát trái, 100 = sát phải',
     (0, 100)),
    ('fx.stamp_y', 'number', 'Khi fx.position = "custom": vị trí dọc của chữ dấu (%), 0 = sát trên, 100 = sát dưới',
     (0, 100)),
    ('fx.display_mode', 'choice', 'Nội dung dấu', ['Ngày + Giờ', 'Chỉ ngày', 'Chỉ giờ']),
    ('fx.date_format', 'choice', 'Định dạng ngày', ['DD/MM/YYYY', 'MM/DD/YYYY', 'YYYY-MM-DD', 'YYYY/MM/DD']),
    ('fx.time_format', 'choice', 'Định dạng giờ', ['24h', '24h + giây', '12h AM/PM', '12h + giây']),
    ('fx.add_background', 'bool', 'Nền mờ sau chữ dấu', None),
    ('fx.bg_opacity', 'int', 'Độ đậm nền sau chữ dấu (%)', (0, 100)),
    ('fx.shadow', 'bool', 'Đổ bóng chữ dấu', None),
    ('fx.line_spacing', 'number', 'Giãn dòng chữ dấu', (0.8, 3)),
    ('fx.stamp_margin_pct', 'number', 'Lề chữ dấu (% cạnh ảnh)', (0, 20)),
    ('fx.stamp_location', 'bool', 'In địa điểm theo GPS thật của ảnh', None),
    ('fx.stamp_address', 'bool', 'In địa chỉ điểm theo FILE TỔNG, không kèm nhãn (ảnh có GPS và đang bật '
                                 'stamp_location thì in nơi chụp thật)', None),
    ('fx.show_gps', 'bool', 'In toạ độ GPS', None),
    ('fx.minimap', 'bool', 'Mini-map góc ảnh (theo GPS thật)', None),
    ('fx.minimap_opacity', 'int', 'Độ đậm mini-map (%)', (0, 100)),
    ('fx.watermark', 'text', 'Chữ watermark chìm trên ảnh (trống = không có)', None),
    ('fx.auto_enhance', 'bool', 'Tự tăng sáng / tương phản ảnh', None),
]
STYLE_BY_KEY = {o[0]: o for o in STYLE_OPTIONS}
_COLOR_RE = re.compile(r'^#?([0-9A-Fa-f]{6})$')


def _dot_get(d, path):
    for k in path.split('.'):
        if not isinstance(d, dict) or k not in d:
            return None
        d = d[k]
    return d


_NUM_FIELDS = ('DP', 'LCD', 'GP', 'GP_Inside', 'GP_Ground', 'GP_Facilities', 'GP_Parking', 'GP_Study',
               'GP_Floor', 'DS', 'DPS', 'DPF', 'LED', 'TrafficDay', 'TrafficWeek')


# giờ phút (16:25, 16h25) hoặc ngày đủ năm (29/11/2026, 2026-11-29) — không cho gõ vào chữ địa chỉ in lên ảnh
STAMP_DATETIME_RE = re.compile(r'(?<!\d)\d{1,2}\s*(?::|h)\s*\d{2}(?!\d)|(?<!\d)\d{1,2}[/.\-]\d{1,2}[/.\-]\d{4}(?!\d)'
                               r'|(?<!\d)\d{4}[/.\-]\d{1,2}[/.\-]\d{1,2}(?!\d)', re.I)


def clean_texts(texts):
    """{Code_RP: {cột: giá trị}} người dùng / AI sửa chữ cho 1 lần xuất → đã kiểm tra."""
    if isinstance(texts, str):
        try:
            texts = json.loads(texts or '{}')
        except ValueError:
            raise ValueError('texts phải là JSON object, vd {"HLBAUCAT": {"Name": "Highlands Bàu Cát"}}') from None
    if not isinstance(texts, dict):
        raise ValueError('texts phải là object {Code_RP: {cột: giá trị}}')
    if len(texts) > 3000:
        raise ValueError('Tối đa 3000 mã mỗi lần xuất.')
    allowed = _pipeline().TEXT_OVERRIDE_FIELDS
    out, errs = {}, []
    for code, fields in texts.items():
        c = re.sub(r'\s+', '', str(code or '')).upper()
        if not re.fullmatch(r'[A-Z0-9_.\-]{2,80}', c) or not isinstance(fields, dict):
            errs.append(f'mã «{code}» không hợp lệ')
            continue
        row = {}
        for k, v in fields.items():
            if k not in allowed:
                errs.append(f'{c}: không sửa được cột «{k}» (được: {", ".join(allowed)})')
                continue
            if k in _NUM_FIELDS:
                try:
                    v = float(str(v).replace(',', '')) if str(v).strip() else 0
                    v = int(v) if v == int(v) else v
                except ValueError:
                    errs.append(f'{c}.{k}: cần số')
                    continue
            elif k == 'StampAddress':
                # chữ địa chỉ in lên ảnh: giữ xuống dòng (tối đa 3 dòng); không nhận ngày giờ — ngày giờ chỉ lấy từ EXIF
                lines = [re.sub(r'[\x00-\x1f]+', ' ', x).strip()[:120]
                         for x in str(v if v is not None else '').splitlines()]
                v = '\n'.join([x for x in lines if x][:3])
                if STAMP_DATETIME_RE.search(v):
                    errs.append(f'{c}.StampAddress: chữ địa chỉ không được chứa ngày giờ (ngày giờ trên ảnh chỉ lấy '
                                f'từ EXIF của ảnh)')
                    continue
            else:
                v = re.sub(r'[\x00-\x1f]+', ' ', str(v if v is not None else '')).strip()[:300]
            row[k] = v
        if row:
            out[c] = row
    if errs:
        raise ValueError('Sửa chữ không hợp lệ: ' + '; '.join(errs[:8]))
    return out


def match_row_cached(src, code):
    from autopptx2.datasource import match_row
    return match_row(code, src.by_code, src.merged)


COMPANY_DEFAULT_UID = 0          # dòng agent_defaults dùng chung cả công ty (quản trị đặt)


def agent_default(con, uid, fallback=True):
    """Mặc định riêng của người dùng; chưa đặt riêng thì (fallback) dùng mặc định chung công ty."""
    r = con.execute('SELECT data FROM agent_defaults WHERE user_id=?', (uid,)).fetchone()
    if not r and fallback and uid != COMPANY_DEFAULT_UID:
        r = con.execute('SELECT data FROM agent_defaults WHERE user_id=?', (COMPANY_DEFAULT_UID,)).fetchone()
    try:
        return json.loads(r['data']) if r else None
    except ValueError:
        return None


def style_catalog(preset):
    """Danh sách tuỳ chọn + giá trị hiện tại của mẫu (cho autopptx_list_options)."""
    P = _pipeline()
    layout, opts = P.resolve_preset(preset)
    out = []
    for key, typ, desc, extra in STYLE_OPTIONS:
        cur = _dot_get({'layout': layout}, key) if key.startswith('layout.') else _dot_get(opts, key)
        o = {'key': key, 'type': typ, 'desc': desc, 'current': cur}
        if typ == 'choice':
            o['choices'] = extra
        elif extra:
            o['min'], o['max'] = extra
        out.append(o)
    return out


def _coerce_style(key, v):
    typ, extra = STYLE_BY_KEY[key][1], STYLE_BY_KEY[key][3]
    if typ == 'color':
        s = str(v or '').strip()
        if s == '' and key in ('layout.title.color', 'layout.info.accent_color', 'layout.channel.color'):
            return ''
        if s.lower() == 'auto' and key in ('layout.title.color', 'layout.channel.color', 'layout.font.color'):
            return 'auto'       # tự chọn đen / trắng theo ảnh nền
        m = _COLOR_RE.match(s)
        if not m:
            raise ValueError('cần mã màu #RRGGBB, vd #FF0000')
        return '#' + m.group(1).upper()
    if typ == 'bool':
        if isinstance(v, bool):
            return v
        s = str(v).strip().lower()
        if s in ('true', '1', 'yes', 'có', 'bật', 'on'):
            return True
        if s in ('false', '0', 'no', 'không', 'tắt', 'off'):
            return False
        raise ValueError('cần true/false')
    if typ in ('int', 'number'):
        try:
            n = float(v)
        except (TypeError, ValueError):
            raise ValueError('cần số') from None
        if extra and not extra[0] <= n <= extra[1]:
            raise ValueError(f'trong khoảng {extra[0]}–{extra[1]}')
        return int(round(n)) if typ == 'int' else round(n, 3)
    if typ == 'choice':
        if v not in extra:
            raise ValueError('chọn một trong ' + ', '.join(map(str, extra)))
        return v
    s = re.sub(r'[\x00-\x1f]+', ' ', str(v if v is not None else '')).strip()
    if len(s) > 120:
        raise ValueError('tối đa 120 ký tự')
    return s


def apply_style(preset, settings):
    """Áp {khoá chấm: giá trị} vào preset {'layout','opts'}. Sai khoá / giá trị → ValueError ghi rõ."""
    if isinstance(settings, str):
        try:
            settings = json.loads(settings or '{}')
        except ValueError:
            raise ValueError('settings phải là JSON object, vd {"layout.title.color": "#FF0000"}') from None
    if not isinstance(settings, dict):
        raise ValueError('settings phải là object {khoá: giá trị}')
    errs = []
    for key, v in settings.items():
        if key not in STYLE_BY_KEY:
            errs.append(f'«{key}»: không có tuỳ chọn này (xem autopptx_list_options)')
            continue
        try:
            val = _coerce_style(key, v)
        except ValueError as e:
            errs.append(f'«{key}»: {e}')
            continue
        parts = key.split('.')
        d = preset.setdefault('layout', {}) if parts[0] == 'layout' else preset.setdefault('opts', {})
        if parts[0] == 'layout':
            parts = parts[1:]
        for k in parts[:-1]:
            if not isinstance(d.get(k), dict):
                d[k] = {}
            d = d[k]
        d[parts[-1]] = val
    if errs:
        raise ValueError('Tuỳ chọn không hợp lệ: ' + '; '.join(errs[:10]))
    return preset

# ═══════════════════════════ chặn dò mật khẩu ═══════════════════════════
_fail_lock = threading.Lock()
_fails = {}           # email → [số lần sai liên tiếp, thời điểm sai gần nhất]
# Không khoá tài khoản: 10 lần sai đầu nhập lại ngay; sau đó phải chờ 15 giây, rồi 30 giây, rồi 5 phút
# (5 phút cho mỗi lần sai tiếp theo). Đăng nhập đúng, hoặc 30 phút không sai, thì đếm lại từ đầu.
LOGIN_FREE_TRIES = 10
LOGIN_WAITS = (15, 30, 300)
LOGIN_FAIL_RESET = 1800


def login_wait(email):
    """Số giây còn phải chờ trước khi được thử mật khẩu tiếp (0 = thử được ngay)."""
    t = time.time()
    with _fail_lock:
        n, last = _fails.get(email, (0, 0.0))
        if n and t - last > LOGIN_FAIL_RESET:
            _fails.pop(email, None)
            return 0
        if n < LOGIN_FREE_TRIES:
            return 0
        wait = LOGIN_WAITS[min(n - LOGIN_FREE_TRIES, len(LOGIN_WAITS) - 1)]
        return max(0, int(last + wait - t + 0.999))


def login_failed(email):
    with _fail_lock:
        n, _ = _fails.get(email, (0, 0.0))
        _fails[email] = (n + 1, time.time())


def login_ok(email):
    with _fail_lock:
        _fails.pop(email, None)


def wait_text(sec):
    return f'{sec} giây' if sec < 60 else f'{(sec + 59) // 60} phút'


# ═══════════════════════════ HTTP ═══════════════════════════
class ApiError(Exception):
    def __init__(self, status, msg, retry_after=None):
        super().__init__(msg)
        self.status = status
        self.msg = msg
        self.retry_after = retry_after


class Handler(BaseHTTPRequestHandler):
    server_version = 'AutoPPTXStore/1.0'
    protocol_version = 'HTTP/1.1'

    def log_message(self, fmt, *args):
        sys.stderr.write('%s %s\n' % (self.headers.get('X-Real-IP') or self.client_address[0],
                                      fmt % args))

    # ── phản hồi ──
    def send_json(self, obj, status=200, headers=None):
        body = json.dumps(obj, ensure_ascii=False, default=str).encode('utf-8')
        self.send_response(status)
        self.send_header('Content-Type', 'application/json; charset=utf-8')
        self.send_header('Content-Length', str(len(body)))
        self.send_header('Cache-Control', 'no-store')
        for k, v in (headers or {}).items():
            self.send_header(k, v)
        self.end_headers()
        if self.command != 'HEAD':
            self.wfile.write(body)

    def send_file(self, kind_dir, rel, ctype, download_name=None):
        full = os.path.join(STORE, kind_dir, *rel.split('/'))
        if not os.path.isfile(full):
            raise ApiError(404, 'Không có file.')
        if ACCEL_PREFIX:
            uri = ACCEL_PREFIX.rstrip('/') + '/' + kind_dir + '/' + urllib.parse.quote(rel)
            self.send_response(200)
            self.send_header('X-Accel-Redirect', uri)
            self.send_header('Content-Type', ctype)
            if download_name:
                self.send_header('Content-Disposition', "attachment; filename*=UTF-8''"
                                 + urllib.parse.quote(download_name))
            self.send_header('Content-Length', '0')
            self.end_headers()
            return
        size = os.path.getsize(full)
        self.send_response(200)
        self.send_header('Content-Type', ctype)
        self.send_header('Content-Length', str(size))
        self.send_header('Cache-Control', 'private, no-cache')
        if download_name:
            self.send_header('Content-Disposition', "attachment; filename*=UTF-8''"
                             + urllib.parse.quote(download_name))
        self.end_headers()
        if self.command == 'HEAD':
            return
        with open(full, 'rb') as f:
            shutil.copyfileobj(f, self.wfile, 1 << 16)

    # ── đọc yêu cầu ──
    def read_body(self, limit=MAX_UPLOAD):
        n = int(self.headers.get('Content-Length') or 0)
        if n > limit:
            raise ApiError(413, f'File quá lớn (giới hạn {limit // (1024 * 1024)} MB).')
        buf = bytearray()
        while len(buf) < n:
            chunk = self.rfile.read(min(1 << 20, n - len(buf)))
            if not chunk:
                break
            buf += chunk
        if len(buf) != n:
            raise ApiError(400, 'Tải lên bị ngắt giữa chừng.')
        return bytes(buf)

    def read_json(self):
        raw = self.read_body(limit=64 * 1024)
        try:
            return json.loads(raw.decode('utf-8') or '{}')
        except Exception:
            raise ApiError(400, 'Dữ liệu gửi lên không hợp lệ.')

    def token(self):
        auth = self.headers.get('Authorization') or ''
        if auth.lower().startswith('bearer '):
            return auth[7:].strip(), False
        for part in (self.headers.get('Cookie') or '').split(';'):
            k, _, v = part.strip().partition('=')
            if k == COOKIE_NAME and v:
                return v, True
        return '', False

    def current_user(self, con, required=True):
        tok, via_cookie = self.token()
        u = None
        self.via_key = None
        self.via_key_name = ''
        if tok.startswith(API_KEY_PREFIX) and not via_cookie:
            kh = sha256_bytes(tok.encode())
            row = con.execute(
                'SELECT k.id AS key_id, k.name AS key_name, k.last_used_ts, u.* FROM api_keys k '
                'JOIN users u ON u.id=k.user_id '
                'WHERE k.key_hash=? AND k.revoked_at IS NULL', (kh,)).fetchone()
            if row and not row['disabled']:
                self.via_key = row['key_id']
                self.via_key_name = row['key_name']
                if self.headers.get('User-Agent') != 'autopptx-remote-mcp':   # gọi vòng của MCP: đã đếm
                    touch_presence(row['id'], row['key_name'])
                t = time.time()
                if t - (row['last_used_ts'] or 0) > 600:   # ghi tối đa 1 lần/10 phút
                    with _write_lock:
                        con.execute('UPDATE api_keys SET last_used=?, last_used_ts=? WHERE id=?',
                                    (now_iso(), t, row['key_id']))
                        con.commit()
                return row
            if required:
                raise ApiError(401, 'Khoá API không đúng, đã bị thu hồi, hoặc tài khoản đã bị khoá.')
            return None
        if tok:
            th = sha256_bytes(tok.encode())
            row = con.execute(
                'SELECT s.last_seen, s.expires, u.* FROM sessions s JOIN users u ON u.id=s.user_id '
                'WHERE s.token_hash=?', (th,)).fetchone()
            t = time.time()
            if row and row['expires'] > t and not row['disabled']:
                u = row
                if t - row['last_seen'] > 3600:      # gia hạn trượt, ghi tối đa 1 lần/giờ
                    with _write_lock:
                        con.execute('UPDATE sessions SET last_seen=?, expires=? WHERE token_hash=?',
                                    (t, t + SESSION_DAYS * 86400, th))
                        con.commit()
        if u is None:
            if required:
                raise ApiError(401, 'Phiên đăng nhập đã hết. Đăng nhập lại.')
            return None
        touch_presence(u['id'])
        # Cookie chỉ dùng cho trang quản trị; yêu cầu ghi phải kèm header riêng (chống CSRF).
        if via_cookie and self.command not in ('GET', 'HEAD') \
                and self.headers.get('X-Requested-With') != 'autopptx':
            raise ApiError(403, 'Thiếu header bảo vệ.')
        return u

    @staticmethod
    def need_admin(u):
        if u['role'] not in ('admin', 'super_admin'):
            raise ApiError(403, 'Chỉ quản trị viên mới làm được việc này.')

    # ── định tuyến ──
    def do_GET(self):
        self.route()

    def do_HEAD(self):
        self.route()

    def do_POST(self):
        self.route()

    def do_PUT(self):
        self.route()

    def do_DELETE(self):
        self.route()

    def do_OPTIONS(self):
        self.route()

    def do_PATCH(self):
        self.route()

    def end_headers(self):
        if getattr(self, '_cors', False):
            self.send_header('Access-Control-Allow-Origin', '*')
            self.send_header('Access-Control-Expose-Headers', 'WWW-Authenticate, Mcp-Session-Id')
        super().end_headers()

    def route(self):
        raw_path = self.path
        # nginx chuyển nguyên URI (không viết lại, để giữ đúng tên file tiếng Việt);
        # bỏ tiền tố /pptx ở đây.
        if URL_PREFIX and (raw_path == URL_PREFIX or raw_path.startswith(URL_PREFIX + '/')
                           or raw_path.startswith(URL_PREFIX + '?')):
            raw_path = raw_path[len(URL_PREFIX):] or '/'
            if raw_path.startswith('?'):
                raw_path = '/' + raw_path
        url = urllib.parse.urlsplit(raw_path)
        path = urllib.parse.unquote(url.path)
        q = dict(urllib.parse.parse_qsl(url.query))
        m = self.command
        self._cors = False
        con = db()
        try:
            # MCP từ xa + OAuth (Gemini, Claude web, ChatGPT… gọi từ máy chủ của họ)
            if path.startswith('/.well-known/') or path.startswith('/oauth/') \
                    or path in ('/mcp', '/mcp/'):
                self._cors = True
                if m == 'OPTIONS':
                    return self.send_preflight()
                if path.startswith('/.well-known/'):
                    return self.oauth_metadata(path)
                if path.startswith('/oauth/'):
                    return self.oauth_route(con, path[len('/oauth'):])
                return self.mcp_http(con)
            if m == 'OPTIONS':
                raise ApiError(405, 'Phương thức không hỗ trợ.')
            if path in ('/', '/index.html') and m in ('GET', 'HEAD'):
                return self.serve_ui('editor.html')
            if path in ('/admin', '/quick') and m in ('GET', 'HEAD'):
                self.send_response(301)
                self.send_header('Location', URL_PREFIX + path + '/')
                self.send_header('Content-Length', '0')
                self.end_headers()
                return
            if path in ('/favicon.ico', '/favicon.png', '/icon.png', '/apple-touch-icon.png') and m in ('GET', 'HEAD'):
                return self.serve_static('mcp-icon.png')   # ChatGPT / Claude lấy icon kết nối từ đây
            mm = re.match(r'^/static/([a-z0-9_.-]+\.(?:png|svg|ico|css|js|html))$', path)
            if mm and m in ('GET', 'HEAD'):
                return self.serve_static(mm.group(1))
            mm = re.match(r'^/download/([^/]+)$', path)
            if mm and m in ('GET', 'HEAD'):
                name = mm.group(1)
                if not DL_NAME_RE.match(name):
                    raise ApiError(404, 'Không có file.')
                ctype = 'application/zip' if name.lower().endswith('.zip') else 'application/octet-stream'
                return self.send_file('downloads', name, ctype, name)
            if path in ('/admin/', '/admin/index.html') and m in ('GET', 'HEAD'):
                return self.serve_ui('admin.html')
            if path in ('/quick/', '/quick/index.html') and m in ('GET', 'HEAD'):
                return self.serve_ui('report.html')
            if not path.startswith('/api/'):
                raise ApiError(404, 'Không có trang này.')
            p = path[4:]
            if p == '/health':
                return self.send_json({'ok': True, 'time': now_iso()})
            if p == '/downloads' and m == 'GET':
                return self.send_json(list_downloads())
            if p == '/agent' and m in ('GET', 'HEAD'):
                return self.serve_agent_doc()
            if p == '/openapi.json' and m in ('GET', 'HEAD'):
                return self.send_json(openapi_spec())
            if p == '/login' and m == 'POST':
                return self.api_login(con)
            if p == '/logout' and m == 'POST':
                return self.api_logout(con)
            mm = re.match(r'^/dl/([a-z0-9]{16})/([^/]+)$', p)
            if mm and m in ('GET', 'HEAD'):
                return self.signed_download(con, mm.group(1), mm.group(2), q)
            u = self.current_user(con)
            if self.via_key and key_blocked(p):
                raise ApiError(403, 'Khoá API không dùng được cho việc này — đăng nhập web để làm.')
            if p == '/me' and m == 'GET':
                out = {'user': user_public(u)}
                if self.via_key:
                    out['via_api_key'] = self.via_key
                return self.send_json(out)
            if p == '/me/agent-default':
                return self.api_agent_default(con, u, q=q)
            if p == '/geo/reverse' and m == 'GET':
                return self.api_geo_reverse(q)
            if p == '/brand' and m == 'GET':
                return self.send_json({'ok': True, 'brand': brand_kit(con)})
            if p == '/design/import' and m == 'POST':
                return self.api_design_import(con, u, q)
            if p == '/me/keys' or p.startswith('/me/keys/'):
                return self.api_keys(con, u, p[len('/me/keys'):], own=True)
            if p == '/me/password' and m == 'POST':
                return self.api_change_password(con, u)
            mm = re.match(r'^/manifest/(avatars|backgrounds)$', p)
            if mm and m == 'GET':
                return self.api_manifest(con, u, mm.group(1))
            mm = re.match(r'^/files/(avatars|backgrounds)/(.+)$', p)
            if mm:
                return self.api_file(con, u, mm.group(1), mm.group(2))
            if p == '/excel/meta' and m == 'GET':
                return self.api_excel_meta(con, u)
            if p == '/excel/file' and m in ('GET', 'HEAD'):
                return self.api_excel_file(con, u, q)
            if p == '/excel' and m == 'PUT':
                return self.api_excel_put(con, u, q)
            if p == '/excel/fields' and m == 'GET':
                return self.api_excel_fields(con, u)
            if p == '/analyze' and m == 'POST':
                return self.api_analyze(con, u)
            if p == '/presets' or p.startswith('/presets/'):
                return self.api_presets(con, u, p[len('/presets'):])
            if p == '/jobs' or p.startswith('/jobs/'):
                return self.api_jobs(con, u, p[len('/jobs'):], q)
            if p == '/link/list' and m == 'POST':
                return self.api_link_list()
            if p == '/compare/list' and m == 'POST':
                return self.api_compare_list(con, u)
            if p == '/link/photos' and m == 'POST':
                return self.api_link_photos(con, u)
            if p == '/activity' and m == 'GET':
                return self.api_activity(con, u)
            if p == '/options' and m == 'GET':
                return self.send_json({'ok': True, 'options': style_catalog(
                    self.load_preset(con, u, q.get('preset_id')))})
            if p == '/feedback' and m == 'POST':
                return self.api_feedback(con, u)
            if p.startswith('/admin/'):
                self.need_admin(u)
                return self.api_admin(con, u, p[6:], q)
            raise ApiError(404, 'Không có API này.')
        except ApiError as e:
            if e.retry_after:
                self.send_json({'ok': False, 'msg': e.msg, 'retry_after': e.retry_after}, status=e.status,
                               headers={'Retry-After': str(e.retry_after)})
            else:
                self.send_json({'ok': False, 'msg': e.msg}, status=e.status)
        except (BrokenPipeError, ConnectionResetError):
            pass
        except Exception as e:      # lỗi lạ: ghi log, không lộ chi tiết
            import traceback
            traceback.print_exc()
            try:
                self.send_json({'ok': False, 'msg': f'Lỗi máy chủ: {type(e).__name__}'}, status=500)
            except Exception:
                pass
        finally:
            con.close()

    # ── trang quản trị ──
    def serve_static(self, name):
        fp = os.path.join(HERE, 'static', name)
        if not os.path.isfile(fp):
            raise ApiError(404, 'Không có file.')
        with open(fp, 'rb') as f:
            body = f.read()
        self.send_response(200)
        self.send_header('Content-Type', {'png': 'image/png', 'svg': 'image/svg+xml', 'ico': 'image/x-icon',
                                          'css': 'text/css; charset=utf-8', 'js': 'text/javascript; charset=utf-8',
                                          'html': 'text/html; charset=utf-8'}[name.rsplit('.', 1)[1]])
        self.send_header('Content-Length', str(len(body)))
        self.send_header('Cache-Control', 'public, max-age=86400')
        self.end_headers()
        if self.command != 'HEAD':
            self.wfile.write(body)

    def serve_ui(self, name):
        fp = os.path.join(HERE, name)
        try:
            with open(fp, 'rb') as f:
                body = f.read()
        except OSError:
            raise ApiError(404, f'Thiếu {name}')
        self.send_response(200)
        self.send_header('Content-Type', 'text/html; charset=utf-8')
        self.send_header('Content-Length', str(len(body)))
        self.send_header('Cache-Control', 'no-cache')
        self.send_header('X-Frame-Options', 'DENY')
        self.send_header('X-Robots-Tag', 'noindex')
        self.end_headers()
        if self.command != 'HEAD':
            self.wfile.write(body)

    # ── đăng nhập ──
    def api_login(self, con):
        d = self.read_json()
        email = str(d.get('email') or '').strip().lower()
        pw = str(d.get('password') or '')
        client = str(d.get('client') or self.headers.get('User-Agent') or '')[:120]
        if not email or not pw:
            raise ApiError(400, 'Nhập email và mật khẩu.')
        wait = login_wait(email)
        if wait:
            raise ApiError(429, f'Sai mật khẩu nhiều lần. Thử lại sau {wait_text(wait)}.', retry_after=wait)
        u = con.execute('SELECT * FROM users WHERE email=?', (email,)).fetchone()
        if not u or u['disabled'] or not check_password(pw, u['pass_hash']):
            login_failed(email)
            why = 'không có tài khoản' if not u else 'tài khoản bị khoá' if u['disabled'] else 'sai mật khẩu'
            # Ghi lý do vào journal để hỗ trợ người dùng (không bao giờ ghi mật khẩu).
            print(f'login thất bại: {email[:80]} · {why} · {client[:80]}', file=sys.stderr, flush=True)
            time.sleep(0.8)
            raise ApiError(401, 'Sai email hoặc mật khẩu.')
        login_ok(email)
        tok = secrets.token_urlsafe(32)
        t = time.time()
        with _write_lock:
            con.execute('DELETE FROM sessions WHERE expires < ?', (t,))
            con.execute('INSERT INTO sessions (token_hash, user_id, created_at, last_seen, expires, client) '
                        'VALUES (?,?,?,?,?,?)',
                        (sha256_bytes(tok.encode()), u['id'], now_iso(), t,
                         t + SESSION_DAYS * 86400, client))
            con.execute('UPDATE users SET last_login=? WHERE id=?', (now_iso(), u['id']))
            audit(con, u['id'], 'login', client)
            con.commit()
        headers = {}
        if d.get('cookie'):
            c = (f'{COOKIE_NAME}={tok}; Path={COOKIE_PATH}; HttpOnly; SameSite=Strict; '
                 f'Max-Age={SESSION_DAYS * 86400}')
            if COOKIE_SECURE:
                c += '; Secure'
            headers['Set-Cookie'] = c
        self.send_json({'ok': True, 'token': None if d.get('cookie') else tok,
                        'user': user_public(u)}, headers=headers)

    def api_logout(self, con):
        tok, _ = self.token()
        if tok:
            with _write_lock:
                con.execute('DELETE FROM sessions WHERE token_hash=?', (sha256_bytes(tok.encode()),))
                con.commit()
        c = f'{COOKIE_NAME}=; Path={COOKIE_PATH}; HttpOnly; SameSite=Strict; Max-Age=0'
        self.send_json({'ok': True}, headers={'Set-Cookie': c})

    def api_change_password(self, con, u):
        d = self.read_json()
        old, new = str(d.get('old') or ''), str(d.get('new') or '')
        if not check_password(old, u['pass_hash']):
            time.sleep(0.8)
            raise ApiError(400, 'Mật khẩu hiện tại không đúng.')
        if len(new) < 8:
            raise ApiError(400, 'Mật khẩu mới cần ít nhất 8 ký tự.')
        with _write_lock:
            con.execute('UPDATE users SET pass_hash=?, must_change=0 WHERE id=?',
                        (hash_password(new), u['id']))
            tok, _ = self.token()
            con.execute('DELETE FROM sessions WHERE user_id=? AND token_hash<>?',
                        (u['id'], sha256_bytes(tok.encode())))
            audit(con, u['id'], 'password')
            con.commit()
        self.send_json({'ok': True, 'msg': 'Đã đổi mật khẩu.'})

    # ── kho file ──
    def api_manifest(self, con, u, kind):
        if kind == 'backgrounds':
            rows = con.execute(
                "SELECT * FROM files WHERE kind='backgrounds' AND (path LIKE 'shared/%' OR path LIKE ?) "
                'ORDER BY path', (f'users/{u["id"]}/%',)).fetchall()
        else:
            rows = con.execute("SELECT * FROM files WHERE kind='avatars' ORDER BY path").fetchall()
        files = [{'path': r['path'], 'size': r['size'], 'sha': r['sha'], 'src_sha': r['src_sha'],
                  'code': r['code'], 'updated_at': r['updated_at']} for r in rows]
        self.send_json({'ok': True, 'kind': kind, 'count': len(files),
                        'bytes': sum(f['size'] for f in files), 'files': files})

    def can_write_bg(self, u, rel):
        if rel.startswith('shared/'):
            return u['role'] in ('admin', 'super_admin')
        return rel.startswith(f'users/{u["id"]}/') or u['role'] in ('admin', 'super_admin')

    def api_file(self, con, u, kind, raw):
        rel = clean_rel(raw, kind)
        if not rel:
            raise ApiError(400, 'Tên/đường dẫn file không hợp lệ (chỉ ảnh png/jpg/jpeg/webp).')
        m = self.command
        if m in ('GET', 'HEAD'):
            if kind == 'backgrounds' and rel.startswith('users/') \
                    and not self.can_write_bg(u, rel):
                raise ApiError(403, 'Không xem được ảnh nền riêng của người khác.')
            ext = os.path.splitext(rel)[1].lower()
            return self.send_file(kind, rel, CTYPES.get(ext, 'application/octet-stream'))
        if m == 'PUT':
            if kind == 'avatars':
                self.need_admin(u)
            elif not self.can_write_bg(u, rel):
                raise ApiError(403, 'Chỉ quản trị viên được đẩy ảnh nền chung.')
            data = self.read_body()
            if not data:
                raise ApiError(400, 'File rỗng.')
            src_sha = sha256_bytes(data)
            old = con.execute('SELECT src_sha FROM files WHERE kind=? AND path=?',
                              (kind, rel)).fetchone()
            if old and old['src_sha'] == src_sha and os.path.isfile(store_path(kind, rel)):
                return self.send_json({'ok': True, 'path': rel, 'unchanged': True})
            ext = os.path.splitext(rel)[1]
            if kind == 'avatars':
                data = shrink_avatar(data, ext)
            atomic_write(store_path(kind, rel), data)
            with _write_lock:
                record_file(con, kind, rel, data, src_sha, u['id'])
                con.commit()
            return self.send_json({'ok': True, 'path': rel, 'size': len(data),
                                   'sha': sha256_bytes(data), 'unchanged': False})
        if m == 'DELETE':
            if kind == 'avatars':
                self.need_admin(u)
            elif not self.can_write_bg(u, rel):
                raise ApiError(403, 'Không xoá được ảnh này.')
            try:
                os.remove(store_path(kind, rel))
            except FileNotFoundError:
                pass
            with _write_lock:
                con.execute('DELETE FROM files WHERE kind=? AND path=?', (kind, rel))
                audit(con, u['id'], f'delete-{kind}', rel)
                con.commit()
            return self.send_json({'ok': True})
        raise ApiError(405, 'Phương thức không hỗ trợ.')

    # ── FILE TỔNG ──
    @staticmethod
    def excel_for(con, uid):
        row = con.execute('SELECT * FROM excel WHERE owner=?', (str(uid),)).fetchone()
        return row or con.execute("SELECT * FROM excel WHERE owner='shared'").fetchone()

    @staticmethod
    def excel_public(row):
        return {'owner': row['owner'], 'file_name': row['file_name'], 'size': row['size'],
                'sha': row['sha'], 'updated_at': row['updated_at']}

    def api_excel_meta(self, con, u):
        row = self.excel_for(con, u['id'])
        if not row:
            raise ApiError(404, 'Chưa có FILE TỔNG trên máy chủ cho tài khoản này.')
        self.send_json({'ok': True, 'excel': self.excel_public(row)})

    def api_excel_file(self, con, u, q):
        owner = q.get('owner')
        if owner:
            self.need_admin(u)
            row = con.execute('SELECT * FROM excel WHERE owner=?', (owner,)).fetchone()
        else:
            row = self.excel_for(con, u['id'])
        if not row:
            raise ApiError(404, 'Chưa có FILE TỔNG.')
        self.send_file('excel', f'{row["owner"]}.xlsx', CTYPES['.xlsx'],
                       download_name=row['file_name'])

    def api_excel_put(self, con, u, q):
        target = (q.get('target') or 'me').strip()
        if target == 'me':
            owner = str(u['id'])
        elif target == 'all':
            self.need_admin(u)
            owner = 'shared'
        elif target.isdigit():
            self.need_admin(u)
            if not con.execute('SELECT 1 FROM users WHERE id=?', (int(target),)).fetchone():
                raise ApiError(404, 'Không có tài khoản này.')
            owner = target
        else:
            raise ApiError(400, 'target không hợp lệ.')
        name = urllib.parse.unquote(self.headers.get('X-File-Name') or '') or 'FILE_TONG.xlsx'
        name = os.path.basename(unicodedata.normalize('NFC', name).replace('\\', '/'))[:200]
        data = self.read_body()
        if not data.startswith(b'PK'):
            raise ApiError(400, 'File không phải Excel .xlsx.')
        atomic_write(os.path.join(STORE, 'excel', f'{owner}.xlsx'), data)
        sha = sha256_bytes(data)
        with _write_lock:
            con.execute(
                'INSERT INTO excel (owner, file_name, size, sha, updated_at, updated_by) VALUES (?,?,?,?,?,?) '
                'ON CONFLICT(owner) DO UPDATE SET file_name=excluded.file_name, size=excluded.size, '
                'sha=excluded.sha, updated_at=excluded.updated_at, updated_by=excluded.updated_by',
                (owner, name, len(data), sha, now_iso(), u['id']))
            cleared = 0
            if owner == 'shared':
                # «Đẩy cho TẤT CẢ»: bỏ các bản riêng để mọi tài khoản cùng nhận file chung.
                for r in con.execute("SELECT owner FROM excel WHERE owner<>'shared'").fetchall():
                    try:
                        os.remove(os.path.join(STORE, 'excel', f'{r["owner"]}.xlsx'))
                    except FileNotFoundError:
                        pass
                    cleared += 1
                con.execute("DELETE FROM excel WHERE owner<>'shared'")
            audit(con, u['id'], 'excel', f'{owner} {name} {len(data)}B')
            con.commit()
        row = con.execute('SELECT * FROM excel WHERE owner=?', (owner,)).fetchone()
        msg = ('Đã đẩy FILE TỔNG cho tất cả tài khoản.' if owner == 'shared'
               else 'Đã đẩy FILE TỔNG lên máy chủ.')
        self.send_json({'ok': True, 'msg': msg, 'excel': self.excel_public(row),
                        'cleared_personal': cleared})

    def api_excel_fields(self, con, u):
        row = self.excel_for(con, u['id'])
        if not row:
            raise ApiError(404, 'Chưa có FILE TỔNG trên máy chủ cho tài khoản này.')
        res = excel_fields_cached(os.path.join(STORE, 'excel', f'{row["owner"]}.xlsx'), row['sha'])
        self.send_json({'ok': True, 'excel': self.excel_public(row), **res})

    def api_analyze(self, con, u):
        """Trang biên tập gửi danh sách tên ảnh (chưa tải lên) → nhóm, thứ tự, dữ liệu slide."""
        d = self.read_json_big()
        files = [str(f) for f in (d.get('files') or []) if isinstance(f, str)][:20000]
        row = self.excel_for(con, u['id'])
        if not row:
            raise ApiError(404, 'Chưa có FILE TỔNG trên máy chủ cho tài khoản này.')
        P = _pipeline()
        preset = d.get('preset') if isinstance(d.get('preset'), dict) else             self.load_preset(con, u, d.get('preset_id'))
        src = sources_cached(con, row)
        res = P.analyze(src, files, preset)
        self.send_json({'ok': True, **res})

    # ── mẫu bố cục (preset) ──
    def api_presets(self, con, u, rest):
        m = self.command
        is_admin = u['role'] in ('admin', 'super_admin')
        if rest in ('', '/') and m == 'GET':
            out = [{'id': f'builtin:{n}', 'name': n, 'kind': 'builtin'} for n in builtin_presets()]
            for r in con.execute("SELECT id, owner, name, updated_at FROM presets WHERE owner='shared' "
                                 'OR owner=? ORDER BY owner<>\'shared\', name COLLATE NOCASE',
                                 (str(u['id']),)):
                out.append({'id': str(r['id']), 'name': r['name'], 'updated_at': r['updated_at'],
                            'kind': 'shared' if r['owner'] == 'shared' else 'mine'})
            return self.send_json({'ok': True, 'presets': out})
        if rest in ('', '/') and m == 'PUT':
            d = self.read_json_big()
            name = str(d.get('name') or '').strip()[:80]
            data = d.get('data')
            if not name or not isinstance(data, dict) or not isinstance(data.get('layout'), dict):
                raise ApiError(400, 'Thiếu tên mẫu hoặc dữ liệu bố cục.')
            owner = 'shared' if d.get('shared') else str(u['id'])
            if owner == 'shared' and not is_admin:
                raise ApiError(403, 'Chỉ quản trị viên được lưu mẫu chung.')
            with _write_lock:
                con.execute(
                    'INSERT INTO presets (owner, name, data, updated_at, updated_by) VALUES (?,?,?,?,?) '
                    'ON CONFLICT(owner, name) DO UPDATE SET data=excluded.data, '
                    'updated_at=excluded.updated_at, updated_by=excluded.updated_by',
                    (owner, name, json.dumps(data, ensure_ascii=False), now_iso(), u['id']))
                audit(con, u['id'], 'preset', f'{owner} {name}')
                con.commit()
            return self.send_json({'ok': True, 'msg': f'Đã lưu mẫu «{name}» lên máy chủ.'})
        mm = re.match(r'^/(builtin:.+|\d+)$', rest)
        if not mm:
            raise ApiError(404, 'Không có mẫu này.')
        pid = mm.group(1)
        if pid.startswith('builtin:'):
            data = builtin_presets().get(pid[8:])
            if not data or m != 'GET':
                raise ApiError(404, 'Không có mẫu này.')
            return self.send_json({'ok': True, 'name': pid[8:], 'data': data})
        r = con.execute('SELECT * FROM presets WHERE id=?', (int(pid),)).fetchone()
        if not r or (r['owner'] != 'shared' and r['owner'] != str(u['id']) and not is_admin):
            raise ApiError(404, 'Không có mẫu này.')
        if m == 'GET':
            return self.send_json({'ok': True, 'name': r['name'], 'data': json.loads(r['data'])})
        if m == 'DELETE':
            if r['owner'] == 'shared' and not is_admin:
                raise ApiError(403, 'Chỉ quản trị viên xoá được mẫu chung.')
            with _write_lock:
                con.execute('DELETE FROM presets WHERE id=?', (r['id'],))
                con.commit()
            return self.send_json({'ok': True})
        raise ApiError(405, 'Phương thức không hỗ trợ.')

    def read_json_big(self):
        raw = self.read_body(limit=2 * 1024 * 1024)
        try:
            return json.loads(raw.decode('utf-8') or '{}')
        except Exception:
            raise ApiError(400, 'Dữ liệu gửi lên không hợp lệ.')

    def load_preset(self, con, u, pid):
        if not pid:
            return builtin_presets()['Báo cáo']
        if str(pid).startswith('builtin:'):
            data = builtin_presets().get(str(pid)[8:])
            if not data:
                raise ApiError(400, 'Mẫu có sẵn không tồn tại.')
            return data
        r = con.execute('SELECT * FROM presets WHERE id=?', (int(pid),)).fetchone() \
            if str(pid).isdigit() else None
        if not r or (r['owner'] not in ('shared', str(u['id']))):
            raise ApiError(400, 'Không tìm thấy mẫu đã chọn.')
        return json.loads(r['data'])

    # ── xuất PPTX trên máy chủ ──
    def api_jobs(self, con, u, rest, q):
        m = self.command
        is_admin = u['role'] in ('admin', 'super_admin')
        if rest in ('', '/') and m == 'GET':
            if q.get('all') and is_admin:
                rows = con.execute('SELECT j.*, u.email FROM jobs j LEFT JOIN users u ON u.id=j.user_id '
                                   'ORDER BY created_ts DESC LIMIT 50').fetchall()
            else:
                rows = con.execute('SELECT * FROM jobs WHERE user_id=? ORDER BY created_ts DESC LIMIT 20',
                                   (u['id'],)).fetchall()
            out = []
            for r in rows:
                d = job_public(r)
                if 'email' in r.keys():
                    d['email'] = r['email']
                out.append(d)
            return self.send_json({'ok': True, 'jobs': out})
        if rest in ('', '/') and m == 'POST':
            return self.job_create(con, u)
        if rest == '/zip' and m == 'GET':
            return self.jobs_zip(con, u, q)
        if rest == '/cleanup' and m == 'POST':
            return self.jobs_cleanup(con, u, is_admin)
        mm = re.match(r'^/([a-z0-9]{16})(/.*)?$', rest)
        if not mm:
            raise ApiError(404, 'Không có lần xuất này.')
        jid, sub = mm.group(1), mm.group(2) or ''
        r = con.execute('SELECT * FROM jobs WHERE id=?', (jid,)).fetchone()
        if not r or (r['user_id'] != u['id'] and not is_admin):
            raise ApiError(404, 'Không có lần xuất này.')
        d = job_dir(jid)
        if sub == '' and m == 'GET':
            out = job_public(r)
            if r['state'] == 'queued':
                ahead = queue_ahead(con, jid)
                if ahead:
                    who = ', '.join(dict.fromkeys(ahead))
                    out['msg'] = (f'Đang chờ: còn {len(ahead)} báo cáo phía trước ({who}). '
                                  f'Máy chủ xuất {JOB_WORKERS} báo cáo một lúc — không cần bấm xuất lại.')
                    out['queue_ahead'] = ahead
            return self.send_json({'ok': True, 'job': out})
        if sub == '/settings' and m == 'GET':
            try:
                with open(os.path.join(d, 'job.json'), encoding='utf-8') as f:
                    spec = json.load(f)
            except Exception:
                raise ApiError(404, 'Không còn cài đặt của lần xuất này.')
            return self.send_json({'ok': True, 'preset': spec.get('preset') or {},
                                   'preset_name': spec.get('preset_name') or '',
                                   'background': spec.get('bg_rel') or '', 'title': r['title']})
        if sub == '' and m == 'DELETE':
            if r['state'] in ('queued', 'running'):
                raise ApiError(400, 'Huỷ lần xuất trước khi xoá.')
            if r['state'] == 'uploading' and time.time() - (r['created_ts'] or 0) < 3600 and jid in _link_busy:
                raise ApiError(400, 'Lần xuất đang lấy ảnh từ link — huỷ trước khi xoá.')
            n, freed = delete_jobs(con, [r])
            with _write_lock:
                audit(con, u['id'], 'delete-job', f'{jid} · {r["title"]} · {freed // 1048576} MB')
                con.commit()
            return self.send_json({'ok': True, 'freed': freed})
        if sub == '/link' and m == 'POST':
            if r['state'] != 'uploading' or r['photos'] or jid in _link_busy:
                raise ApiError(400, 'Chỉ lấy ảnh từ link cho lần xuất mới tạo, chưa có ảnh.')
            body = self.read_json_big()
            links = req_links(body)
            folders = [str(f) for f in (body.get('folders') or []) if str(f).strip()][:500]
            codes = body.get('codes') or []
            if isinstance(codes, str):
                codes = re.split(r'[\s,;|]+', codes)
            codes = [str(c) for c in codes if str(c).strip()][:20000]
            fixes = body.get('code_fixes') or {}
            if not isinstance(fixes, dict):
                raise ApiError(400, 'code_fixes phải là object {"MÃ_SAI": "MÃ_ĐÚNG"}.')
            fixes = {str(k)[:80]: str(v)[:80] for k, v in list(fixes.items())[:500]}
            _link_busy.add(jid)
            with open(os.path.join(d, 'link.json.part'), 'w', encoding='utf-8') as f:
                json.dump({'links': links, 'codes': len(codes), 'folders': folders}, f, ensure_ascii=False)
            threading.Thread(target=link_import, args=(jid, links, body.get('start', True) is not False, codes,
                                                       folders, fixes), daemon=True, name=f'link-{jid}').start()
            return self.send_json({'ok': True, 'msg': 'Đang lấy ảnh từ link…'})
        if jid in _link_busy and m in ('PUT', 'POST') and sub != '/cancel':
            raise ApiError(400, 'Đang lấy ảnh từ link — chờ xong hoặc huỷ.')
        if sub.startswith('/photos/') and m == 'PUT':
            if r['state'] != 'uploading':
                raise ApiError(400, 'Lần xuất này đã bắt đầu — không nhận thêm ảnh.')
            rel = clean_rel(sub[len('/photos/'):], 'avatars')
            if not rel:
                raise ApiError(400, 'Tên ảnh không hợp lệ (chỉ png/jpg/jpeg/webp).')
            n = int(self.headers.get('Content-Length') or 0)
            if r['bytes'] + n > JOB_MAX_GB * 1024 ** 3:
                raise ApiError(413, f'Quá {JOB_MAX_GB:g} GB ảnh cho một lần xuất — chia nhỏ báo cáo.')
            if shutil.disk_usage(DATA).free - n < DISK_RESERVE_GB * 1024 ** 3:
                raise ApiError(507, 'Máy chủ sắp đầy ổ đĩa — báo quản trị dọn bớt.')
            _upload_touch[jid] = time.time()
            data = self.read_body()
            fp = os.path.join(d, 'photos', *rel.split('/'))
            existed = os.path.isfile(fp)
            atomic_write(fp, data)
            _upload_touch[jid] = time.time()
            with _write_lock:
                if not existed:
                    con.execute('UPDATE jobs SET photos=photos+1, bytes=bytes+? WHERE id=?',
                                (len(data), jid))
                con.commit()
            return self.send_json({'ok': True})
        if sub == '/order-list' and m == 'PUT':
            if r['state'] != 'uploading':
                raise ApiError(400, 'Lần xuất này đã bắt đầu.')
            data = self.read_body()
            if not data.startswith(b'PK'):
                raise ApiError(400, 'List xếp slide phải là file Excel .xlsx.')
            atomic_write(os.path.join(d, 'order.xlsx'), data)
            return self.send_json({'ok': True})
        if sub == '/start' and m == 'POST':
            if r['state'] != 'uploading':
                raise ApiError(400, 'Lần xuất này đã bắt đầu rồi.')
            if not r['photos']:
                raise ApiError(400, 'Chưa tải ảnh nào lên.')
            with _write_lock:
                con.execute("UPDATE jobs SET state='queued', msg='Đang chờ tới lượt xuất…' "
                            'WHERE id=?', (jid,))
                audit(con, u['id'], 'job', f'{jid} {r["photos"]} ảnh {r["bytes"] // 1048576} MB')
                con.commit()
            _job_wake.set()
            return self.send_json({'ok': True})
        if sub == '/cancel' and m == 'POST':
            if r['state'] in ('uploading', 'queued'):
                _rm_photos(jid)
                with _write_lock:
                    con.execute("UPDATE jobs SET state='cancelled', msg='Đã huỷ.', finished_ts=? "
                                'WHERE id=?', (time.time(), jid))
                    con.commit()
            elif r['state'] == 'running':
                with open(os.path.join(d, 'CANCEL'), 'w') as f:
                    f.write('1')
            return self.send_json({'ok': True})
        if sub.startswith('/files/') and m in ('GET', 'HEAD'):
            name = os.path.basename(sub[len('/files/'):])
            res = json.loads(r['result'] or '{}')
            if name not in {f['name'] for f in res.get('files') or []}:
                raise ApiError(404, 'Không có file này (kết quả chỉ giữ '
                                    f'{JOB_KEEP_HOURS:g} giờ).')
            ext = os.path.splitext(name)[1].lower()
            ctype = ('application/vnd.openxmlformats-officedocument.presentationml.presentation'
                     if ext == '.pptx' else CTYPES.get(ext, 'application/octet-stream'))
            return self.send_path(os.path.join(d, 'out', name),
                                  (ACCEL_JOBS.rstrip('/') + f'/{jid}/out/' + urllib.parse.quote(name))
                                  if ACCEL_JOBS else '', ctype, name)
        raise ApiError(404, 'Không có API này.')

    def api_keys(self, con, u, rest, own):
        """Khoá API: own=True → khoá của mình; own=False (quản trị) → mọi khoá."""
        m = self.command
        if rest in ('', '/') and m == 'GET':
            if own:
                rows = con.execute('SELECT * FROM api_keys WHERE user_id=? ORDER BY id DESC',
                                   (u['id'],)).fetchall()
                return self.send_json({'ok': True, 'keys': [api_key_public(r) for r in rows]})
            rows = con.execute('SELECT k.*, u.email FROM api_keys k JOIN users u ON u.id=k.user_id '
                               'ORDER BY k.id DESC').fetchall()
            return self.send_json({'ok': True, 'keys': [{**api_key_public(r), 'email': r['email']}
                                                        for r in rows]})
        if rest in ('', '/') and m == 'POST':
            d = self.read_json()
            name = re.sub(r'\s+', ' ', str(d.get('name') or '')).strip()[:60]
            if not name:
                raise ApiError(400, 'Đặt tên cho khoá (vd «Claude máy Tài», «Muse báo cáo tuần»).')
            uid = u['id']
            if not own and d.get('user_id'):
                uid = int(d.get('user_id'))
                if not con.execute('SELECT 1 FROM users WHERE id=?', (uid,)).fetchone():
                    raise ApiError(404, 'Không có người dùng này.')
            n = con.execute('SELECT COUNT(*) FROM api_keys WHERE user_id=? AND revoked_at IS NULL',
                            (uid,)).fetchone()[0]
            if n >= API_KEY_MAX:
                raise ApiError(400, f'Tối đa {API_KEY_MAX} khoá còn hiệu lực — thu hồi bớt khoá cũ.')
            key = new_api_key()
            with _write_lock:
                cur = con.execute(
                    'INSERT INTO api_keys (user_id, name, prefix, key_hash, created_at, created_by) '
                    'VALUES (?,?,?,?,?,?)',
                    (uid, name, key[:len(API_KEY_PREFIX) + 6], sha256_bytes(key.encode()),
                     now_iso(), u['id']))
                audit(con, u['id'], 'api-key-create', f'#{cur.lastrowid} {name} → user {uid}')
                con.commit()
            r = con.execute('SELECT * FROM api_keys WHERE id=?', (cur.lastrowid,)).fetchone()
            return self.send_json({'ok': True, 'key': key, 'info': api_key_public(r)})
        mm = re.match(r'^/(\d+)$', rest)
        if mm and m == 'DELETE':
            kid = int(mm.group(1))
            r = con.execute('SELECT * FROM api_keys WHERE id=?', (kid,)).fetchone()
            if not r or (own and r['user_id'] != u['id']):
                raise ApiError(404, 'Không có khoá này.')
            if not r['revoked_at']:
                with _write_lock:
                    con.execute('UPDATE api_keys SET revoked_at=? WHERE id=?', (now_iso(), kid))
                    audit(con, u['id'], 'api-key-revoke', f'#{kid} {r["name"]}')
                    con.commit()
            return self.send_json({'ok': True})
        raise ApiError(405, 'Phương thức không hỗ trợ.')

    def serve_agent_doc(self):
        try:
            with open(os.path.join(HERE, 'agent_api.md'), 'rb') as f:
                data = f.read()
        except OSError:
            raise ApiError(404, 'Chưa có tài liệu cho agent.')
        self.send_response(200)
        self.send_header('Content-Type', 'text/markdown; charset=utf-8')
        self.send_header('Content-Length', str(len(data)))
        self.send_header('Cache-Control', 'no-cache')
        self.end_headers()
        if self.command != 'HEAD':
            self.wfile.write(data)

    def job_create(self, con, u):
        d = self.read_json_big()
        row = self.excel_for(con, u['id'])
        if not row:
            raise ApiError(400, 'Chưa có FILE TỔNG trên máy chủ cho tài khoản này — báo quản trị.')
        cancel_stalled_uploads(con, u['id'])     # lần xuất kẹt ở bước tải ảnh không được chặn lần xuất mới
        busy = con.execute("SELECT COUNT(*) FROM jobs WHERE user_id=? AND state IN "
                           "('uploading','queued','running')", (u['id'],)).fetchone()[0]
        if busy >= 3:
            raise ApiError(429, 'Tài khoản đang có 3 lần xuất chưa xong (người dùng chung tài khoản tính chung) — '
                                'mở «Lần xuất» để chờ xong hoặc bấm Huỷ lần đang kẹt, rồi xuất lại.')
        if shutil.disk_usage(DATA).free < DISK_RESERVE_GB * 1024 ** 3:
            raise ApiError(507, 'Máy chủ sắp đầy ổ đĩa — báo quản trị dọn bớt.')
        for k in (HERE, os.path.dirname(HERE)):
            if os.path.isdir(os.path.join(k, 'autopptx2')) and k not in sys.path:
                sys.path.insert(0, k)
        from autopptx2 import pipeline as P
        dflt = agent_default(con, u['id']) if d.get('use_default') else None
        if isinstance(d.get('preset'), dict):
            preset = d['preset']
        elif d.get('preset_id') or not dflt:
            preset = self.load_preset(con, u, d.get('preset_id'))
        else:
            preset = json.loads(json.dumps(dflt['preset']))
            d.setdefault('preset_name', dflt.get('preset_name') or 'Mặc định của tôi')
        preset = {'layout': preset.get('layout') or {}, 'opts': dict(preset.get('opts') or {})}
        if dflt and 'background' not in d:
            d['background'] = dflt.get('background') or ''
        if dflt and dflt.get('settings'):
            req = d.get('settings') or {}
            if isinstance(req, str):
                try:
                    req = json.loads(req or '{}')
                except ValueError:
                    raise ApiError(400, 'settings phải là JSON object.')
            d['settings'] = {**dflt['settings'], **(req if isinstance(req, dict) else {})}
        for k, v in (d.get('overrides') or {}).items():
            if k in P.PORTABLE_OPTS:
                if k in ('fx', 'visible', 'qty_show') and isinstance(v, dict):
                    preset['opts'][k] = {**(preset['opts'].get(k) or {}), **v}
                else:
                    preset['opts'][k] = v
        if d.get('settings'):
            try:
                apply_style(preset, d['settings'])
            except ValueError as e:
                raise ApiError(400, str(e))
        # ô đặt tên của mẫu: điền giá trị cho RIÊNG lần xuất này, báo ô chưa điền / tên không khớp
        fields = d.get('fields') if d.get('fields') is not None else preset['opts'].get('fields')
        if isinstance(fields, str):
            try:
                fields = json.loads(fields) if fields.strip() else {}
            except ValueError:
                raise ApiError(400, 'fields phải là JSON object, vd {"chien_dich": "FPT Macbook", "khach": "VCB"}.')
        if fields is not None and not isinstance(fields, dict):
            raise ApiError(400, 'fields phải là JSON object {tên ô: giá trị}.')
        fields_check = None
        if (preset['layout'].get('extras') or fields):
            if len(fields or {}) > 60:
                raise ApiError(400, 'Tối đa 60 ô một lần xuất.')
            D = _design()
            preset['layout'], fr = D.fill_fields(preset['layout'], fields or {},
                                                 lambda rel: bool(design_image_ok(rel, u['id'])))
            if fields or fr['unfilled']:
                fields_check = fr
        preset['opts'].pop('fields', None)
        try:
            preset = resolve_design_assets(preset, u['id'])
        except ValueError as e:
            raise ApiError(400, str(e))
        row_overrides = None
        if d.get('texts'):
            try:
                row_overrides = clean_texts(d['texts'])
            except ValueError as e:
                raise ApiError(400, str(e))
        bg_image = None
        bg = str(d.get('background') or '').strip()
        if bg:
            rel = clean_rel(bg, 'backgrounds')
            if not rel or not (rel.startswith('shared/') or rel.startswith(f'users/{u["id"]}/')):
                raise ApiError(400, 'Ảnh nền không hợp lệ.')
            bg_image = store_path('backgrounds', rel)
            if not os.path.isfile(bg_image):
                raise ApiError(400, 'Ảnh nền không còn trên máy chủ.')
        title = str(d.get('title') or '').strip()[:120] or 'Report'
        safe = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', '_', title).strip(' ._') or 'Report'
        # list bán hàng gửi khách: slide xuất ĐÚNG thứ tự list, đánh số «No.» như list
        list_order, list_name = parse_list_order(d.get('list_order')), str(d.get('list_name') or '')[:120]
        # đánh số: 'no' (cột No./STT của list) | cột Excel 'A'… / tên cột | 'seq' liên tục | 'group' | 'none'
        list_number = str(d.get('list_number') or preset['opts'].get('list_number') or 'no').strip()[:40]
        list_sheets = [str(x)[:80] for x in (d.get('list_sheets') or preset['opts'].get('list_sheets') or [])
                       if str(x).strip()][:20]
        # đóng số STT của list lên góc từng ảnh (mặc định bật khi xuất theo list)
        lpn = d.get('photo_number') if d.get('photo_number') is not None else preset['opts'].get('list_photo_number')
        list_photo_number = True if lpn is None else str(lpn).strip().lower() not in ('false', '0', 'no', 'off', '')
        if d.get('list_link') and not list_order:
            LF = _linkfetch()
            try:
                list_name, ldata = LF.fetch_document(d['list_link'])
            except LF.LinkError as e:
                raise ApiError(400, f'List bán hàng: {e}')
            import tempfile
            from autopptx2.datasource import read_order_list
            fd, tmp = tempfile.mkstemp(suffix='.xlsx')
            try:
                with os.fdopen(fd, 'wb') as f:
                    f.write(ldata)
                list_order = read_order_list(tmp, list_sheets, list_number)
            except Exception:
                raise ApiError(400, 'Không đọc được file list bán hàng (cần Excel có cột Report Code / Code_RP).')
            finally:
                try:
                    os.remove(tmp)
                except OSError:
                    pass
        if not list_order and d.get('codes_order'):
            list_order = parse_list_order(d['codes_order'])
        jid = secrets.token_hex(8)
        jd = job_dir(jid)
        os.makedirs(os.path.join(jd, 'photos'), exist_ok=True)
        shutil.copyfile(os.path.join(STORE, 'excel', f'{row["owner"]}.xlsx'),
                        os.path.join(jd, 'excel.xlsx'))
        spec = {'preset': preset, 'bg_image': bg_image, 'bg_rel': bg or '',
                'avatar_dir': os.path.join(STORE, 'avatars'),
                'preset_name': str(d.get('preset_name') or '')[:80],
                'out_name': safe + '.pptx', 'excel_name': row['file_name'], 'user': u['email'],
                'output': 'images' if str(d.get('output') or '').lower() in ('images', 'image', 'anh', 'ảnh') else 'pptx',
                'split_by_folder': bool(d.get('split_by_folder')),
                'mark_missing': bool(d.get('mark_missing') or preset['opts'].get('mark_missing')),
                'gp_full': bool(d.get('gp_full') or preset['opts'].get('gp_full')),
                'list_order': list_order, 'list_name': list_name,
                'list_number': list_number, 'list_sheets': list_sheets,
                'list_photo_number': list_photo_number, 'fields_check': fields_check,
                'row_overrides': row_overrides}
        with open(os.path.join(jd, 'job.json'), 'w', encoding='utf-8') as f:
            json.dump(spec, f, ensure_ascii=False)
        t = time.time()
        with _write_lock:
            con.execute("INSERT INTO jobs (id, user_id, title, state, created_at, created_ts, msg, source) "
                        "VALUES (?,?,?,'uploading',?,?,'Đang tải ảnh lên…',?)",
                        (jid, u['id'], title, now_iso(), t, (self.via_key_name or '')[:60] if self.via_key else ''))
            con.commit()
        self.send_json({'ok': True, 'id': jid, 'excel': self.excel_public(row),
                        'max_gb': JOB_MAX_GB, 'fields_check': fields_check})

    def jobs_cleanup(self, con, u, is_admin):
        """Xoá mọi lần xuất ĐÃ XONG / lỗi / huỷ (và lần tải ảnh bỏ dở > 1 giờ) để giải phóng ổ đĩa.
        all=true (quản trị): của mọi người + bộ nhớ tạm ảnh từ link Drive / OneDrive."""
        d = self.read_json()
        every = bool(d.get('all')) and is_admin
        old = time.time() - 3600
        q = ("SELECT id, title FROM jobs WHERE (state IN ('done','failed','cancelled') OR "
             "(state='uploading' AND created_ts < ?))")
        rows = con.execute(q, (old,)).fetchall() if every else \
            con.execute(q + ' AND user_id=?', (old, u['id'])).fetchall()
        rows = [r for r in rows if r['id'] not in _link_busy]
        n, freed = delete_jobs(con, rows)
        cache = 0
        if every and d.get('link_cache', True):
            root = os.path.join(DATA, 'linkcache')
            busy = {link_workdir(k) for k, v in list(_link_lists.items()) if v.get('state') == 'preparing'}
            for name in (os.listdir(root) if os.path.isdir(root) else []):
                path = os.path.join(root, name)
                if path in busy:
                    continue
                cache += dir_bytes(path)
                shutil.rmtree(path, ignore_errors=True)
            with _link_lists_lock:
                for k in [k for k, v in _link_lists.items() if v.get('state') != 'preparing']:
                    _link_lists.pop(k, None)
        with _write_lock:
            audit(con, u['id'], 'cleanup-jobs', f'{"tất cả" if every else "của tôi"}: {n} lần xuất · '
                                                f'{(freed + cache) // 1048576} MB')
            con.commit()
        du = shutil.disk_usage(DATA)
        return self.send_json({'ok': True, 'deleted': n, 'freed': freed + cache, 'link_cache': cache,
                               'disk_free': du.free, 'disk_total': du.total,
                               'msg': f'Đã xoá {n} lần xuất, giải phóng {round((freed + cache) / 1048576)} MB.'})

    def jobs_zip(self, con, u, q):
        """Tải nhiều kết quả còn hạn thành một .zip (ghi luồng, không nén lại PPTX)."""
        import zipfile
        ids = [x for x in (q.get('ids') or '').split(',') if JOB_ID_RE.match(x)][:30]
        rows = []
        for jid in ids:
            r = con.execute("SELECT * FROM jobs WHERE id=? AND state='done'", (jid,)).fetchone()
            if r and (r['user_id'] == u['id'] or u['role'] in ('admin', 'super_admin')):
                rows.append(r)
        if not rows:
            raise ApiError(404, 'Không còn file nào để tải.')
        files = []
        for r in rows:
            folder = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', '_', r['title']).strip(' ._') or r['id']
            for f in (json.loads(r['result'] or '{}').get('files') or []):
                fp = os.path.join(job_dir(r['id']), 'out', os.path.basename(f['name']))
                if os.path.isfile(fp):
                    files.append((fp, f'{folder}/{os.path.basename(f["name"])}'))
        if not files:
            raise ApiError(404, 'File đã hết hạn.')
        name = 'AutoPPTX_' + time.strftime('%Y%m%d_%H%M') + '.zip'
        self.send_response(200)
        self.send_header('Content-Type', 'application/zip')
        self.send_header('Content-Disposition', "attachment; filename*=UTF-8''" + urllib.parse.quote(name))
        self.send_header('Connection', 'close')
        self.end_headers()
        self.close_connection = True

        class _W:
            def __init__(self, w):
                self.w, self.n = w, 0
            def write(self, b):
                self.w.write(b)
                self.n += len(b)
                return len(b)
            def tell(self):
                return self.n
            def flush(self):
                self.w.flush()

        with zipfile.ZipFile(_W(self.wfile), 'w', zipfile.ZIP_STORED, allowZip64=True) as z:
            for fp, arc in files:
                z.write(fp, arc)

    def send_path(self, full, accel_uri, ctype, download_name):
        if not os.path.isfile(full):
            raise ApiError(404, 'Không có file.')
        if accel_uri:
            self.send_response(200)
            self.send_header('X-Accel-Redirect', accel_uri)
            self.send_header('Content-Type', ctype)
            self.send_header('Content-Disposition', "attachment; filename*=UTF-8''"
                             + urllib.parse.quote(download_name))
            self.send_header('Content-Length', '0')
            self.end_headers()
            return
        size = os.path.getsize(full)
        self.send_response(200)
        self.send_header('Content-Type', ctype)
        self.send_header('Content-Length', str(size))
        self.send_header('Content-Disposition', "attachment; filename*=UTF-8''"
                         + urllib.parse.quote(download_name))
        self.end_headers()
        if self.command == 'HEAD':
            return
        with open(full, 'rb') as f:
            shutil.copyfileobj(f, self.wfile, 1 << 16)

    def api_activity(self, con, u):
        """Ai đang online, ai đang xuất báo cáo gì (kể cả qua AI agent) — cho thanh «Đang làm việc»."""
        t = time.time()
        rows = con.execute(
            "SELECT j.*, us.name AS uname, us.email AS uemail FROM jobs j LEFT JOIN users us ON us.id=j.user_id "
            "WHERE j.state IN ('uploading','queued','running') OR (j.state='done' AND j.finished_ts > ?) "
            'ORDER BY j.created_ts', (t - 900,)).fetchall()
        jobs, qpos = [], 0
        for r in rows:
            d = {'user': r['uname'] or (r['uemail'] or '').split('@')[0], 'mine': r['user_id'] == u['id'],
                 'title': r['title'], 'state': r['state'], 'source': r['source'] or '',
                 'photos': r['photos'], 'since': int(t - r['created_ts'])}
            if r['state'] == 'running':
                st = read_status(r['id'])
                d.update({'done': st.get('done', 0), 'total': st.get('total', 0)})
            elif r['state'] == 'queued':
                qpos += 1
                d['queue'] = qpos
            elif r['state'] == 'uploading':
                d['msg'] = r['msg']
            else:
                d['ago'] = int(t - (r['finished_ts'] or t))
            if d['mine']:
                d['id'] = r['id']
            jobs.append(d)
        return self.send_json({'ok': True, 'online': online_users(con), 'jobs': jobs, 'me': u['id']})

    def api_agent_default(self, con, u, company=False, q=None):
        """Mặc định cho AI agent: mẫu + nền + tuỳ chọn + ghi chú AI cần nhớ.

        company=False: của từng tài khoản (/api/me/agent-default); company=True: chung cả công ty
        (/api/admin/agent-default, quản trị đặt) — ai chưa đặt riêng thì AI dùng bản chung.
        PUT (web «Đặt làm mặc định…»): thay mẫu / nền, xoá tuỳ chọn AI đã ghi đè (bản web là chuẩn).
        PATCH (AI «từ nay…»): gộp thêm settings / đổi mẫu, nền / ghi chú. DELETE: bỏ bản này.
        """
        m = self.command
        target = COMPANY_DEFAULT_UID if company else u['id']
        cur = agent_default(con, target, fallback=False)
        comp = agent_default(con, COMPANY_DEFAULT_UID, fallback=False)
        pick = lambda x: {k: x.get(k) for k in ('preset_name', 'background', 'settings', 'notes')} if x else None
        when = lambda uid: (con.execute('SELECT updated_at FROM agent_defaults WHERE user_id=?', (uid,)).fetchone()
                            or {'updated_at': None})['updated_at']
        if m == 'GET':
            full = str((q or {}).get('full') or '') in ('1', 'true')
            if company:
                out = {'ok': True, 'default': pick(comp), 'scope': 'company' if comp else None,
                       'updated_at': when(COMPANY_DEFAULT_UID)}
                if full:
                    out['preset'] = comp['preset'] if comp else builtin_presets()['Báo cáo']
                return self.send_json(out)
            use = cur or comp
            out = {'ok': True, 'default': pick(use),
                   'scope': 'mine' if cur else ('company' if comp else None),
                   'updated_at': when(u['id'] if cur else COMPANY_DEFAULT_UID),
                   'company': pick(comp)}
            if full:
                out['preset'] = use['preset'] if use else builtin_presets()['Báo cáo']
            return self.send_json(out)
        if m == 'DELETE':
            with _write_lock:
                con.execute('DELETE FROM agent_defaults WHERE user_id=?', (target,))
                audit(con, u['id'], 'agent-default', 'DELETE chung' if company else 'DELETE')
                con.commit()
            if company:
                return self.send_json({'ok': True, 'msg': 'Đã bỏ mặc định chung: ai chưa đặt riêng sẽ dùng '
                                                          'mẫu «Báo cáo», nền trắng.'})
            return self.send_json({'ok': True, 'msg': 'AI sẽ dùng mặc định chung của công ty.' if comp else
                                   'AI sẽ dùng lại mẫu «Báo cáo», nền trắng.'})
        if m not in ('PUT', 'PATCH'):
            raise ApiError(405, 'Phương thức không hỗ trợ.')
        d = self.read_json_big()
        base = cur or (None if company else comp) or {
            'preset': builtin_presets()['Báo cáo'], 'preset_name': 'Báo cáo', 'background': '',
            'settings': {}, 'notes': ''}
        new = json.loads(json.dumps(base))
        if isinstance(d.get('preset'), dict):
            new['preset'] = {'layout': dict(d['preset'].get('layout') or {}),
                             'opts': dict(d['preset'].get('opts') or {})}
            new['preset_name'] = str(d.get('preset_name') or 'Mặc định của tôi')[:80]
        elif d.get('preset_id'):
            new['preset'] = self.load_preset(con, u, d['preset_id'])
            pid = str(d['preset_id'])
            new['preset_name'] = pid[8:] if pid.startswith('builtin:') else str(d.get('preset_name') or pid)[:80]
        o = new['preset'].setdefault('opts', {})
        for k in ('channel_filter', 'city_filter', 'district_filter'):   # lọc theo phiên làm việc, không nhớ
            o.pop(k, None)
        if 'background' in d:
            bg = str(d.get('background') or '').strip()
            if bg:
                rel = clean_rel(bg, 'backgrounds')
                ok_scope = rel and (rel.startswith('shared/') or (not company and rel.startswith(f'users/{u["id"]}/')))
                if not ok_scope or not os.path.isfile(store_path('backgrounds', rel)):
                    raise ApiError(400, 'Mặc định chung chỉ dùng được ảnh nền chung (shared/).' if company and rel
                                   else 'Ảnh nền không hợp lệ (xem autopptx_list_backgrounds).')
                bg = rel
            new['background'] = bg
        if m == 'PUT':
            new['settings'] = {}
        if d.get('settings'):
            st = d['settings']
            if isinstance(st, str):
                try:
                    st = json.loads(st)
                except ValueError:
                    raise ApiError(400, 'settings phải là JSON object.')
            try:
                apply_style({'layout': {}, 'opts': {}}, st)       # kiểm tra khoá / giá trị
            except ValueError as e:
                raise ApiError(400, str(e))
            new['settings'] = {**(new.get('settings') or {}), **st}
        if 'notes' in d:
            new['notes'] = re.sub(r'[\x00-\x08\x0b-\x1f]+', ' ', str(d.get('notes') or '')).strip()[:1500]
        D = _design()
        notes = []
        if d.get('design_ops'):
            ops = d['design_ops']
            if isinstance(ops, str):
                try:
                    ops = json.loads(ops)
                except ValueError:
                    raise ApiError(400, 'design_ops phải là JSON (mảng lệnh).')
            try:
                new['preset'], notes = D.apply_ops(new['preset'], ops, *_slide_wh(new['preset']))
            except ValueError as e:
                raise ApiError(400, str(e))
        lay = new['preset'].get('layout') or {}
        if 'extras' in lay:
            lay = D.normalize_layout(lay)
            for e in lay.get('extras') or []:
                e.pop('_path', None)
                if e['type'] == 'image':
                    rel = design_image_ok(e.get('src'), u['id'], shared_only=company)
                    if not rel:
                        raise ApiError(400, ('Mặc định chung chỉ dùng được ảnh / logo chung (shared/): '
                                             if company else 'Ảnh / logo không hợp lệ: ') + str(e.get('src'))[:80])
                    e['src'] = rel
            new['preset']['layout'] = lay
        raw = json.dumps(new, ensure_ascii=False)
        if len(raw) > 400_000:
            raise ApiError(413, 'Mặc định quá lớn.')
        with _write_lock:
            con.execute('INSERT INTO agent_defaults (user_id, data, updated_at) VALUES (?,?,?) '
                        'ON CONFLICT(user_id) DO UPDATE SET data=excluded.data, updated_at=excluded.updated_at',
                        (target, raw, now_iso()))
            audit(con, u['id'], 'agent-default', f'{m}{" chung" if company else ""} {new.get("preset_name")} · '
                                                 f'{new.get("background") or "nền trắng"}')
            con.commit()
        return self.send_json({'ok': True, 'default': pick(new), 'scope': 'company' if company else 'mine',
                               'notes': notes,
                               'msg': 'Đã lưu mặc định chung cho cả công ty.' if company else
                               'Đã lưu mặc định cho AI.'})

    # ── so sánh list bán hàng với FILE TỔNG + ảnh (giống «FILE SO SÁNH CODE» của app máy tính) ──
    def api_compare_list(self, con, u):
        """codes (mảng / chuỗi) hoặc list_link (Excel trên Drive / OneDrive) + link ảnh (tuỳ chọn).

        Trả theo kênh: đủ ảnh / thiếu ảnh / không có trong FILE TỔNG / tạm off; thêm mã có ảnh nhưng
        không nằm trong list. Chưa có ảnh (không truyền link) thì chỉ đối chiếu mã với FILE TỔNG.
        """
        d = self.read_json_big()
        P = _pipeline()
        from autopptx2.datasource import (ExcelSource, compare_list_with_master, build_merged_groups, match_row,
                                          filter_groups_by_geo)
        row_x = self.excel_for(con, u['id'])
        if not row_x:
            raise ApiError(400, 'Chưa có FILE TỔNG trên máy chủ cho tài khoản này — báo quản trị.')
        src = sources_cached(con, row_x)
        ex = src.excel
        master = ex.by_code(None)
        merged = build_merged_groups(master)
        list_name = ''

        def read_list(data, name):
            import tempfile
            ext = os.path.splitext(str(name or ''))[1].lower()
            fd, tmp = tempfile.mkstemp(suffix=ext if ext in ('.xlsx', '.xlsm', '.xls', '.csv') else '.xlsx')
            try:
                with os.fdopen(fd, 'wb') as f:
                    f.write(data)
                ls = ExcelSource()
                if not ls.load_compare_list(tmp):
                    raise ApiError(400, f'Không đọc được list: {ls.error or "không thấy cột Code_RP"}.')
                return list(ls.rows) + list(getattr(ls, 'off_rows', None) or [])
            finally:
                try:
                    os.remove(tmp)
                except OSError:
                    pass

        if d.get('list_link'):
            LF = _linkfetch()
            try:
                list_name, data = LF.fetch_document(d['list_link'])
            except LF.LinkError as e:
                raise ApiError(400, str(e))
            list_rows = read_list(data, list_name)
        elif d.get('list_b64'):                       # trang web: file Excel list tải lên từ máy
            try:
                data = base64.b64decode(str(d['list_b64']), validate=False)
            except (ValueError, TypeError):
                raise ApiError(400, 'File list không hợp lệ.')
            list_name = os.path.basename(str(d.get('list_name') or 'list.xlsx'))[:120]
            list_rows = read_list(data, list_name)
        elif d.get('use_file_tong'):                  # không có list riêng: mọi điểm trong FILE TỔNG theo bộ lọc
            P_ = _pipeline()
            rows_by = {}
            for r in ex.rows or []:
                c = str(r.get('Code_RP') or '').strip().upper()
                if c:
                    rows_by.setdefault(c, [r])
            keep = filter_groups_by_geo(rows_by, master, merged, city=d.get('city') or P_.ALL_CITIES,
                                        district=d.get('district') or P_.ALL_DISTRICTS,
                                        channel=d.get('channel') or P_.ALL_CHANNELS, all_cities=P_.ALL_CITIES,
                                        all_districts=P_.ALL_DISTRICTS, all_channels=P_.ALL_CHANNELS)
            list_rows = [rs[0] for rs in keep.values()]
            list_name = 'FILE TỔNG' + ''.join(f' · {v}' for v in (d.get('channel'), d.get('city'), d.get('district'))
                                              if v and v not in (P_.ALL_CHANNELS, P_.ALL_CITIES, P_.ALL_DISTRICTS))
            if not list_rows:
                raise ApiError(400, 'FILE TỔNG không có điểm nào theo bộ lọc đang chọn.')
        else:
            raw = d.get('codes') or []
            if isinstance(raw, str):
                raw = re.split(r'[\s,;|]+', raw)
            codes = [re.sub(r'\s+', '', str(c)).upper() for c in raw if str(c).strip()][:20000]
            if not codes:
                raise ApiError(400, 'Cần codes (danh sách Code_RP trong list bán hàng) hoặc list_link (file Excel).')
            list_rows = [{'Code_RP': c} for c in codes]
        groups, photos_state, rels, date_info, coords = {}, 'none', [], None, {}
        links = req_links(d, required=False)
        if links:
            try:
                wait = max(0.0, min(600.0, float(d.get('wait', 600))))
            except (TypeError, ValueError):
                wait = 600.0
            st = links_state(links, wait)
            if st['state'] == 'error':
                raise ApiError(400, st['error'])
            if st['state'] != 'ready':
                return self.send_json({'ok': True, 'state': 'preparing',
                                       'msg': 'Đang tải / giải nén ảnh trong link — gọi lại sau khoảng 10 giây.'})
            rels = [e['rel'] for e in filter_folders(st['entries'], d.get('folders'))]
            groups = P.group_names(rels)
            photos_state = 'checked'
            sts = st.get('sts') or []
            t_end = time.time() + 8                      # ngày chụp đọc nền sau khi liệt kê link (thường xong ngay)
            for s_ in sts:
                if s_.get('dups_done'):
                    s_['dups_done'].wait(max(0.0, t_end - time.time()))
            for i, s_ in enumerate(sts, 1):
                pre = f'Link {i}/' if len(sts) > 1 else ''
                coords.update({pre + r: g for r, g in (s_.get('coords') or {}).items()})
            if sts and all(s_.get('dates') for s_ in sts):
                old = {}
                for i, s_ in enumerate(sts, 1):
                    pre = f'Link {i}/' if len(sts) > 1 else ''
                    old.update({pre + r: dt for r, dt in (s_['dates'].get('off_all') or {}).items()})
                date_info = {'state': 'ready', 'old': old}
            else:
                date_info = {'state': 'checking'}
        elif isinstance(d.get('files'), list):          # trang web: tên ảnh trên máy người dùng (chưa tải lên)
            rels = [str(f) for f in d['files'] if isinstance(f, str)][:20000]
            groups = P.group_names(rels)
            photos_state = 'checked'
            if isinstance(d.get('dates'), dict):        # web đọc ngày chụp EXIF trên máy, gửi kèm
                dd = {str(k): str(v) for k, v in d['dates'].items() if isinstance(v, str)}
                date_info = {'state': 'ready', 'old': date_outliers({r: dd[r] for r in rels if r in dd})['off_all']}
        off = {}
        for r in getattr(ex, 'off_rows', None) or []:
            off.setdefault(str(r.get('Code_RP') or '').strip().upper(), r)
        rep_ = compare_list_with_master(list_rows, master, groups, merged, check_images=photos_state == 'checked',
                                        off_by_code=off)
        # mã nhóm ảnh của từng điểm — để AI mở ảnh đếm màn (1 ảnh có thể chụp 2 tivi), web hiện ảnh thu nhỏ
        photo_codes_of = {}
        for code in groups:
            _r, mc, _k = match_row(code, master, merged)
            for k in dict.fromkeys(x for x in (code.upper(), str(mc or '').upper()) if x):
                photo_codes_of.setdefault(k, []).append(code)
        for r in rep_['rows']:
            if r['status'] == 'missing' and r.get('photos'):
                pc = photo_codes_of.get(r['code'].upper()) or photo_codes_of.get(str(r.get('matched_code') or '').upper())
                if pc:
                    r['photo_codes'] = list(dict.fromkeys(pc))
                    if isinstance(d.get('files'), list):     # web: tên ảnh để hiện ảnh thu nhỏ (ảnh vẫn ở máy)
                        r['photo_files'] = [f for c in r['photo_codes'] for f in groups.get(c) or []][:8]
        in_list = set()
        for r in rep_['rows']:
            in_list.add(r['code'].upper())
            if r.get('matched_code'):
                in_list.add(r['matched_code'].upper())
        extra = []
        for code, files in groups.items():
            _r, mc, kind = match_row(code, master, merged)
            if code.upper() not in in_list and str(mc or '').upper() not in in_list:
                extra.append({'code': code, 'photos': len(files),
                              'in_file_tong': kind != 'none', 'name': str((_r or {}).get('Name') or '')[:80]})
        lim = 300
        pick = lambda st_: [{k: r[k] for k in ('code', 'matched_code', 'name', 'district', 'channel', 'required',
                                                 'photos', 'missing', 'photo_codes', 'photo_files')
                              if r.get(k) not in (None, '')}
                            for r in rep_['rows'] if r['status'] == st_]
        miss, nim, offl, okl = pick('missing'), pick('not_in_master'), pick('off'), pick('ok')
        verify = list(dict.fromkeys(c for r in miss for c in r.get('photo_codes') or []))
        out = {'ok': True, 'state': 'ready', 'list_name': list_name, 'file_tong': row_x['file_name'],
               'photos_checked': photos_state == 'checked',
               'summary': {k: rep_[k] for k in ('n_list', 'n_master_matches', 'n_not_in_master', 'n_off',
                                                'n_ok_sites', 'n_missing_sites', 'n_required', 'n_photos',
                                                'n_missing_images')},
               'extra_photo_codes_count': len(extra),
               'channels': rep_['channels'],
               'missing_photos': miss[:lim], 'not_in_file_tong': nim[:lim], 'off': offl[:lim],
               'extra_photo_codes': extra[:lim], 'ok_codes': [r['code'] for r in okl][:2000],
               'verify_codes': verify[:200], 'verify_sites': sum(1 for r in miss if r.get('photo_codes')),
               'plans': plan_checks(rels, list_rows, master, merged, (date_info or {}).get('old'),
                                    bool(d.get('gp_full'))) if rels else None,
               'truncated': any(len(x) > lim for x in (miss, nim, offl, extra))}
        if rels:
            mx = channel_mixups(rels, master, merged)
            if mx:
                out['wrong_channel'] = mx[:100]
        if photos_state == 'checked':
            miss_codes = [r.get('matched_code') or r['code'] for r in rep_['rows'] if r['status'] == 'missing']
            sug = suggest_codes(groups, master, merged, miss_codes, coords)
            if sug:
                out['wrong_codes'] = sug[:100]
                top = {}
                for w in sug:
                    if w['suggestions']:
                        top.setdefault(w['suggestions'][0]['code'], []).append(w['code'])
                for r in out['missing_photos']:
                    k = str(r.get('matched_code') or r['code']).upper()
                    if top.get(k):
                        r['maybe_wrong_named_photos'] = top[k]
                for p_ in out.get('plans') or []:
                    mc = [c for c in p_.get('missing_codes') or [] if top.get(c)]
                    if mc:
                        p_['maybe_wrong_named'] = {c: top[c] for c in mc}
        if date_info:
            code_r = {r: c for c, rs in groups.items() for r in rs}
            oldm = date_info.get('old') or {}
            out['date_check'] = {'state': date_info['state'], 'off_count': len(oldm),
                                 'off_photos': [{'rel': r, 'date': v, 'code': code_r.get(r, '')}
                                                for r, v in sorted(oldm.items())][:60]}
        with _write_lock:
            audit(con, u['id'], 'compare-list', f'{rep_["n_list"]} mã · {rep_["n_missing_sites"]} thiếu ảnh · '
                                               f'{rep_["n_not_in_master"]} ngoài FILE TỔNG')
            con.commit()
        return self.send_json(out)

    # ── toạ độ GPS → địa chỉ (trang web xem trước dấu địa điểm; cùng cache với lúc xuất) ──
    def api_geo_reverse(self, q):
        try:
            lat, lon = float(q.get('lat')), float(q.get('lon'))
        except (TypeError, ValueError):
            raise ApiError(400, 'Cần lat, lon.')
        if not (-90 <= lat <= 90 and -180 <= lon <= 180):
            raise ApiError(400, 'Toạ độ không hợp lệ.')
        _pipeline()
        from autopptx2 import effects as E
        with _geo_net_lock:            # dịch vụ OSM: tối đa ~1 yêu cầu / giây cho cả máy chủ
            name = E.place_name_from_coords(lat, lon, allow_net=True)
        return self.send_json({'ok': True, 'address': name})

    # ── bộ nhận diện công ty (màu, font, logo dùng chung) ──
    def api_brand_put(self, con, u):
        d = self.read_json()
        D = _design()
        out = {'name': re.sub(r'[\x00-\x1f]+', ' ', str(d.get('name') or '')).strip()[:80]}
        try:
            cols = [D.color(c) for c in (d.get('colors') or [])][:24]
        except ValueError as e:
            raise ApiError(400, str(e))
        out['colors'] = [c for i, c in enumerate(cols) if c and c not in cols[:i]]
        out['fonts'] = [re.sub(r'[^\w .\-]+', '', str(f), flags=re.U).strip()[:60]
                        for f in (d.get('fonts') or [])][:12]
        out['fonts'] = [f for f in out['fonts'] if f]
        logos = []
        for x in (d.get('logos') or [])[:40]:
            rel = design_image_ok(x, u['id'], shared_only=True)
            if not rel:
                raise ApiError(400, f'Logo chung phải là ảnh chung (shared/): {str(x)[:80]}')
            logos.append(rel)
        out['logos'] = logos
        with _write_lock:
            con.execute("INSERT INTO kv (k, v, updated_at) VALUES ('brand', ?, ?) ON CONFLICT(k) DO UPDATE "
                        'SET v=excluded.v, updated_at=excluded.updated_at',
                        (json.dumps(out, ensure_ascii=False), now_iso()))
            audit(con, u['id'], 'brand', f'{len(out["colors"])} màu · {len(out["fonts"])} font · {len(logos)} logo')
            con.commit()
        return self.send_json({'ok': True, 'brand': brand_kit(con), 'msg': 'Đã lưu bộ nhận diện công ty.'})

    # ── nhập mẫu từ một slide PPTX ──
    def api_design_import(self, con, u, q):
        data = self.read_body(limit=80 * 1024 * 1024)
        if not data.startswith(b'PK'):
            raise ApiError(400, 'Chọn file .pptx (PowerPoint).')
        D = _design()
        saved = []

        def save_image(blob, ext, hint):
            ext = str(ext or '').lower().lstrip('.')
            if ext == 'jpeg':
                ext = 'jpg'
            if ext not in ('png', 'jpg', 'webp'):
                try:                        # gif / tiff / bmp… → PNG
                    im = Image.open(io.BytesIO(blob))
                    b = io.BytesIO()
                    im.convert('RGBA').save(b, 'PNG')
                    blob, ext = b.getvalue(), 'png'
                except Exception:
                    return ''
            sha = sha256_bytes(blob)
            folder = f'users/{u["id"]}' if hint == 'nen' else f'users/{u["id"]}/logo'
            rel = f'{folder}/mau-{hint}-{sha[:10]}.{ext}'
            if not os.path.isfile(store_path('backgrounds', rel)):
                atomic_write(store_path('backgrounds', rel), blob)
                with _write_lock:
                    record_file(con, 'backgrounds', rel, blob, sha, u['id'])
                    con.commit()
            saved.append(rel)
            return rel

        try:
            slide_no = int(q.get('slide') or 1)
        except ValueError:
            slide_no = 1
        try:
            res = D.import_pptx(data, slide_no, save_image, map_photo=str(q.get('photo', '1')) != '0')
        except ValueError as e:
            raise ApiError(400, str(e))
        except Exception as e:
            import traceback
            traceback.print_exc()
            raise ApiError(400, f'Không đọc được file PPTX ({type(e).__name__}).')
        with _write_lock:
            audit(con, u['id'], 'design-import', f'slide {res["slide_no"]}/{res["slides"]} · '
                                                 f'{len(res["extras"])} phần tử · {len(saved)} ảnh')
            con.commit()
        return self.send_json({'ok': True, **res})

    def api_feedback(self, con, u):
        """Góp ý / đề xuất tính năng (AI agent gửi thay người dùng) — quản trị xem ở /api/admin/requests."""
        d = self.read_json()
        text = re.sub(r'[\x00-\x08\x0b-\x1f]+', ' ', str(d.get('text') or '')).strip()[:2000]
        if len(text) < 5:
            raise ApiError(400, 'Mô tả tính năng / góp ý (ít nhất vài từ).')
        since = (datetime.datetime.now(datetime.timezone.utc)
                 - datetime.timedelta(days=1)).replace(microsecond=0).isoformat()
        with _write_lock:
            n = con.execute('SELECT COUNT(*) FROM feature_requests WHERE user_id=? AND created_at > ?',
                            (u['id'], since)).fetchone()[0]
            if n >= 30:
                raise ApiError(429, 'Đã gửi nhiều góp ý hôm nay — thử lại mai.')
            cur = con.execute('INSERT INTO feature_requests (user_id, text, source, created_at) VALUES (?,?,?,?)',
                              (u['id'], text, 'agent' if self.via_key else 'web', now_iso()))
            con.commit()
        return self.send_json({'ok': True, 'id': cur.lastrowid,
                               'msg': 'Đã ghi đề xuất — quản trị AutoPPTX sẽ xem và phản hồi.'})

    # ── lấy ảnh từ link ──
    def api_link_list(self):
        """wait (giây, mặc định 600): chờ đọc xong; hết giờ → state=preparing, gọi lại sau."""
        d = self.read_json_big()
        links = req_links(d)
        try:
            wait = max(0.0, min(600.0, float(d.get('wait', 600))))
        except (TypeError, ValueError):
            wait = 600.0
        st = links_state(links, wait)
        if st['state'] == 'error':
            raise ApiError(400, st['error'])
        if st['state'] != 'ready':
            return self.send_json({'ok': True, 'state': 'preparing',
                                   'msg': (f'Đã đọc {st["ready"]}/{st["total"]} link. ' if st['total'] > 1 else '')
                                   + 'Đang tải / giải nén ảnh trong link — gọi lại sau khoảng 10 giây.'})
        entries = st['entries']
        folders = folder_summary([e['rel'] for e in entries])
        if d.get('folders'):
            entries = filter_folders(entries, d['folders'])
        return self.send_json({'ok': True, 'state': 'ready', 'provider': st['prov'], 'links': len(links),
                               'count': len(entries), 'files': [e['rel'] for e in entries],
                               'size': sum(e.get('size') or 0 for e in entries),
                               'folders': folders, 'info': st['info'], 'exif': st.get('exif')})

    def api_link_photos(self, con, u):
        """Ảnh thu nhỏ theo mã + số màn theo FILE TỔNG — để AI (nhìn được ảnh) đếm tivi, xác nhận ảnh đủ."""
        if Image is None:
            raise ApiError(501, 'Máy chủ thiếu Pillow để thu nhỏ ảnh.')
        d = self.read_json()
        LF = _linkfetch()
        P = _pipeline()
        from autopptx2.datasource import screen_qty, _quantity_text, expected_photo_count, to_qty
        st = links_state(req_links(d), float(d.get('wait', 600) or 0))
        if st['state'] == 'error':
            raise ApiError(400, st['error'])
        if st['state'] != 'ready':
            return self.send_json({'ok': True, 'state': 'preparing', 'groups': [],
                                   'msg': 'Đang tải / giải nén ảnh trong link — gọi lại sau khoảng 10 giây.'})
        entries = filter_folders(st['entries'], d.get('folders'))
        by_rel = {e['rel']: e for e in entries}
        groups = P.group_names(list(by_rel))
        want = [re.sub(r'\s+', '', str(c)).upper() for c in (d.get('codes') or []) if str(c).strip()]
        per = max(1, min(24, int(d.get('max_per_code') or 4)))
        total = max(1, min(24, int(d.get('max_images') or 8)))
        offset = max(0, int(d.get('offset') or 0))          # xem tiếp: bỏ qua N ảnh đầu của mỗi mã
        size = max(256, min(1280, int(d.get('size') or 640)))
        codes = [c for c in groups if not want or c.upper() in want]
        # xem trong thư mục chiến dịch có loại màn (vd «…/DP LCD/…»): số màn cần chỉ tính loại đó
        ftypes = sorted({t for f in d.get('folders') or [] for seg in str(f).split('/')[:-1]
                         for t in PLAN_TYPE_RE.findall(seg.upper())})
        row_x = self.excel_for(con, u['id'])
        src = sources_cached(con, row_x) if row_x else None
        out, used = [], 0
        for code in codes:
            if used >= total:
                break
            row = {}
            if src:
                row, _, _ = match_row_cached(src, code)
            files = groups[code]
            imgs = []
            part = files[offset:offset + min(per, total - used)]
            for rel in part:
                try:
                    im = Image.open(io.BytesIO(LF.fetch(by_rel[rel])))
                    im = ImageOps.exif_transpose(im)
                    im.thumbnail((size, size))
                    if im.mode not in ('RGB', 'L'):
                        im = im.convert('RGB')
                    b = io.BytesIO()
                    im.save(b, 'JPEG', quality=72)
                    imgs.append({'rel': rel, 'data': base64.b64encode(b.getvalue()).decode()})
                    used += 1
                except Exception as e:      # ảnh hỏng / không tải được: ghi chú, bỏ qua
                    imgs.append({'rel': rel, 'error': type(e).__name__})
            out.append({'code': code, 'name': str((row or {}).get('Name') or ''),
                        'screens': screen_qty(row) if row else None,
                        'required': (sum(to_qty(row.get(t)) for t in ftypes) if ftypes else expected_photo_count(row))
                        if row else None,
                        'screen_type': ' '.join(ftypes),
                        'screens_text': _quantity_text(row, len(files)) if row else '',
                        'photos_total': len(files), 'shown_from': offset + 1 if part else 0,
                        'shown_to': offset + len(part), 'photos_more': max(0, len(files) - offset - len(part)),
                        'images': imgs})
        return self.send_json({'ok': True, 'groups': out, 'codes_total': len(groups),
                               'codes_not_shown': [c for c in codes if c not in {g['code'] for g in out}][:200]})

    # ── link tải có chữ ký: AI agent đưa người dùng bấm tải, không cần đăng nhập ──
    def signed_download(self, con, jid, name, q):
        name = os.path.basename(name)
        try:
            exp = int(q.get('e') or 0)
        except ValueError:
            exp = 0
        if exp < time.time() or not hmac.compare_digest(dl_sign(jid, name, exp), str(q.get('s') or '')):
            raise ApiError(403, 'Link tải đã hết hạn hoặc không đúng.')
        r = con.execute("SELECT * FROM jobs WHERE id=? AND state='done'", (jid,)).fetchone()
        res = json.loads((r['result'] if r else None) or '{}')
        if not r or name not in {f['name'] for f in res.get('files') or []}:
            raise ApiError(404, f'Không còn file này (kết quả chỉ giữ {JOB_KEEP_HOURS:g} giờ).')
        ext = os.path.splitext(name)[1].lower()
        ctype = ('application/vnd.openxmlformats-officedocument.presentationml.presentation'
                 if ext == '.pptx' else CTYPES.get(ext, 'application/octet-stream'))
        return self.send_path(os.path.join(job_dir(jid), 'out', name),
                              (ACCEL_JOBS.rstrip('/') + f'/{jid}/out/' + urllib.parse.quote(name))
                              if ACCEL_JOBS else '', ctype, name)

    def public_base(self):
        host = (self.headers.get('Host') or f'127.0.0.1:{PORT}').strip()
        if PUBLIC_URLS:
            h = host.lower().rstrip('.')
            for u in PUBLIC_URLS:
                if urllib.parse.urlsplit(u).netloc.lower() == h:
                    return u
            return PUBLIC_URLS[0]
        scheme = 'http' if host.split(':')[0] in ('127.0.0.1', 'localhost') else 'https'
        return f'{scheme}://{host}{URL_PREFIX}'

    # ── OAuth 2.1 cho «kết nối» MCP từ xa ──
    def send_preflight(self):
        self.send_response(204)
        self.send_header('Access-Control-Allow-Methods', 'GET, POST, DELETE, OPTIONS')
        self.send_header('Access-Control-Allow-Headers', 'Authorization, Content-Type, Accept, '
                                                         'Mcp-Session-Id, MCP-Protocol-Version, Last-Event-ID')
        self.send_header('Access-Control-Max-Age', '86400')
        self.send_header('Content-Length', '0')
        self.end_headers()

    def oauth_metadata(self, path):
        if self.command not in ('GET', 'HEAD'):
            raise ApiError(405, 'Phương thức không hỗ trợ.')
        base = self.public_base()
        kind = (path.split('/') + ['', ''])[2]
        if kind == 'oauth-protected-resource':
            return self.send_json({
                'resource': base + '/mcp', 'authorization_servers': [base],
                'bearer_methods_supported': ['header'], 'scopes_supported': [OAUTH_SCOPE],
                'resource_name': 'AutoPPTX', 'resource_documentation': base + '/api/agent'})
        if kind in ('oauth-authorization-server', 'openid-configuration'):
            return self.send_json({
                'issuer': base,
                'authorization_endpoint': base + '/oauth/authorize',
                'token_endpoint': base + '/oauth/token',
                'registration_endpoint': base + '/oauth/register',
                'response_types_supported': ['code'],
                'grant_types_supported': ['authorization_code', 'refresh_token'],
                'code_challenge_methods_supported': ['S256'],
                'token_endpoint_auth_methods_supported': ['none', 'client_secret_post', 'client_secret_basic'],
                'scopes_supported': [OAUTH_SCOPE],
                'service_documentation': base + '/api/agent'})
        raise ApiError(404, 'Không có trang này.')

    def oauth_route(self, con, rest):
        m = self.command
        if rest == '/register' and m == 'POST':
            return self.oauth_register(con)
        if rest == '/authorize' and m in ('GET', 'POST'):
            return self.oauth_authorize(con)
        if rest == '/token' and m == 'POST':
            return self.oauth_token(con)
        raise ApiError(404, 'Không có trang này.')

    def oauth_error(self, status, err, desc):
        return self.send_json({'error': err, 'error_description': desc}, status=status)

    def oauth_register(self, con):
        try:
            d = self.read_json()
        except ApiError:
            return self.oauth_error(400, 'invalid_client_metadata', 'JSON không hợp lệ.')
        uris = d.get('redirect_uris')
        if not isinstance(uris, list) or not 0 < len(uris) <= 10 \
                or not all(isinstance(x, str) and redirect_ok(x) for x in uris):
            return self.oauth_error(400, 'invalid_redirect_uri',
                                    'redirect_uris phải là https:// (hoặc http://localhost).')
        name = re.sub(r'\s+', ' ', str(d.get('client_name') or '')).strip()[:60] or 'AI agent'
        method = d.get('token_endpoint_auth_method') or 'none'
        if method not in ('none', 'client_secret_post', 'client_secret_basic'):
            method = 'none'
        cid = 'apc_' + secrets.token_urlsafe(18)
        secret = 'aps_' + secrets.token_urlsafe(32) if method != 'none' else None
        with _write_lock:
            con.execute('INSERT INTO oauth_clients (client_id, name, redirect_uris, secret_hash, created_at) '
                        'VALUES (?,?,?,?,?)',
                        (cid, name, json.dumps(uris), sha256_bytes(secret.encode()) if secret else None, now_iso()))
            con.commit()
        out = {'client_id': cid, 'client_name': name, 'redirect_uris': uris,
               'grant_types': ['authorization_code', 'refresh_token'], 'response_types': ['code'],
               'token_endpoint_auth_method': method, 'client_id_issued_at': int(time.time()),
               'scope': OAUTH_SCOPE}
        if secret:
            out.update({'client_secret': secret, 'client_secret_expires_at': 0})
        return self.send_json(out, status=201)

    def oauth_authorize(self, con):
        if self.command == 'POST':
            raw = self.read_body(limit=16 * 1024).decode('utf-8', 'replace')
            form = dict(urllib.parse.parse_qsl(raw, keep_blank_values=True))
        else:
            form = dict(urllib.parse.parse_qsl(urllib.parse.urlsplit(self.path).query, keep_blank_values=True))
        P = {k: str(form.get(k) or '')[:2000] for k in OAUTH_PARAMS}
        client = con.execute('SELECT * FROM oauth_clients WHERE client_id=?', (P['client_id'],)).fetchone() \
            if P['client_id'] else None
        if not P['client_id'] or not redirect_ok(P['redirect_uri']) \
                or (client and P['redirect_uri'] not in json.loads(client['redirect_uris'])):
            return self.oauth_page(P, '', fatal='Link kết nối không hợp lệ (client_id / redirect_uri). '
                                                'Xoá kết nối trong ứng dụng AI rồi thêm lại.')
        if P['response_type'] != 'code' or not P['code_challenge'] or P['code_challenge_method'] != 'S256':
            return self.oauth_redirect(P, error='invalid_request',
                                       desc='Cần response_type=code và PKCE (code_challenge_method=S256).')
        name = client['name'] if client else P['client_id'][:60]
        if self.command == 'GET':
            return self.oauth_page(P, name)
        if form.get('action') == 'deny':
            return self.oauth_redirect(P, error='access_denied', desc='Người dùng không cho phép.')
        email = str(form.get('email') or '').strip().lower()[:200]
        pw = str(form.get('password') or '')
        if not email or not pw:
            return self.oauth_page(P, name, error='Nhập email và mật khẩu AutoPPTX.', email=email)
        wait = login_wait(email)
        if wait:
            return self.oauth_page(P, name, error=f'Sai mật khẩu nhiều lần. Thử lại sau {wait_text(wait)}.',
                                   email=email)
        u = con.execute('SELECT * FROM users WHERE email=?', (email,)).fetchone()
        if not u or u['disabled'] or not check_password(pw, u['pass_hash']):
            login_failed(email)
            print(f'oauth login thất bại: {email[:80]} · {name[:40]}', file=sys.stderr, flush=True)
            time.sleep(0.8)
            return self.oauth_page(P, name, error='Sai email hoặc mật khẩu.', email=email)
        login_ok(email)
        code = secrets.token_urlsafe(32)
        t = time.time()
        with _write_lock:
            con.execute('DELETE FROM oauth_codes WHERE expires < ?', (t,))
            con.execute('INSERT INTO oauth_codes (code_hash, client_id, user_id, redirect_uri, challenge, expires) '
                        'VALUES (?,?,?,?,?,?)',
                        (sha256_bytes(code.encode()), P['client_id'], u['id'], P['redirect_uri'],
                         P['code_challenge'], t + 600))
            audit(con, u['id'], 'oauth-allow',
                  f'{name} → {urllib.parse.urlsplit(P["redirect_uri"]).hostname}')
            con.commit()
        return self.oauth_redirect(P, code=code)

    def oauth_redirect(self, P, code=None, error=None, desc=None):
        params = {}
        if code:
            params['code'] = code
        if error:
            params['error'] = error
            if desc:
                params['error_description'] = desc
        if P.get('state'):
            params['state'] = P['state']
        params['iss'] = self.public_base()
        uri = P['redirect_uri']
        loc = uri + ('&' if '?' in uri else '?') + urllib.parse.urlencode(params)
        self.send_response(302)
        self.send_header('Location', loc)
        self.send_header('Cache-Control', 'no-store')
        self.send_header('Content-Length', '0')
        self.end_headers()

    def oauth_page(self, P, name, error='', email='', fatal=''):
        e = html.escape
        host = urllib.parse.urlsplit(P.get('redirect_uri') or '').hostname or ''
        if fatal:
            body = f'<h1>Không kết nối được</h1><p class="err">{e(fatal)}</p>'
        else:
            hidden = ''.join(f'<input type="hidden" name="{k}" value="{e(P[k])}">' for k in OAUTH_PARAMS)
            body = f'''<h1>Kết nối «{e(name)}» với AutoPPTX</h1>
<p>Ứng dụng AI này sẽ dùng tài khoản AutoPPTX của bạn để: xem FILE TỔNG, mẫu slide, ảnh nền;
lấy ảnh từ link Google Drive / OneDrive và <b>xuất báo cáo PPTX</b>.
Không vào được trang quản trị, không đổi được mật khẩu.</p>
<p class="muted">Sau khi cho phép sẽ quay về <b>{e(host)}</b>. Thu hồi bất cứ lúc nào: web AutoPPTX →
menu tài khoản → «Khoá API cho AI agent».</p>
{f'<p class="err">{e(error)}</p>' if error else ''}
<form method="post" action="authorize" autocomplete="on">{hidden}
<label>Email<input name="email" type="email" value="{e(email)}" required autofocus autocomplete="username"></label>
<label>Mật khẩu<input name="password" type="password" required autocomplete="current-password"></label>
<div class="row"><button name="action" value="allow" type="submit">Cho phép</button>
<button name="action" value="deny" type="submit" class="ghost" formnovalidate>Không</button></div>
</form>'''
        page = f'''<!doctype html><html lang="vi"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>Kết nối AutoPPTX</title>
<link rel="icon" type="image/png" href="../static/mcp-icon.png">
<style>body{{font:15px/1.5 system-ui,Segoe UI,Arial,sans-serif;background:#0f1115;color:#e8e8ea;margin:0;
display:flex;min-height:100vh;align-items:center;justify-content:center}}
main{{background:#1a1d24;border:1px solid #2c3040;border-radius:14px;padding:28px;max-width:440px;width:calc(100% - 32px)}}
h1{{font-size:20px;margin:0 0 12px}}.logo{{display:flex;align-items:center;gap:10px;margin:0 0 16px;font-weight:700;font-size:16px}}
.logo img{{width:36px;height:36px}}.logo em{{font-style:normal;color:#f2b630}}.muted{{color:#9aa0ad;font-size:13px}}.err{{color:#ff7b7b}}
label{{display:block;margin:12px 0 0;font-size:13px;color:#b9bec9}}
input[type=email],input[type=password]{{display:block;width:100%;box-sizing:border-box;margin-top:4px;padding:10px;
border-radius:8px;border:1px solid #39405a;background:#11141a;color:#fff;font-size:15px}}
.row{{display:flex;gap:10px;margin-top:18px}}button{{flex:1;padding:11px;border:0;border-radius:8px;background:#1f6feb;
color:#fff;font-size:15px;font-weight:600;cursor:pointer}}button.ghost{{background:#2a2f3d;color:#d5d8df}}</style>
</head><body><main><div class="logo"><img src="../static/mcp-icon.png" alt=""><span>Auto<em>PPTX</em></span></div>{body}</main></body></html>'''.encode('utf-8')
        self.send_response(400 if fatal else 200)
        self.send_header('Content-Type', 'text/html; charset=utf-8')
        self.send_header('Content-Length', str(len(page)))
        self.send_header('Cache-Control', 'no-store')
        self.send_header('X-Frame-Options', 'DENY')
        self.send_header('Referrer-Policy', 'no-referrer')
        self.send_header('Content-Security-Policy', "default-src 'none'; style-src 'unsafe-inline'; img-src 'self'; "
                                                    "form-action 'self' https: http://localhost:* "
                                                    "http://127.0.0.1:*; frame-ancestors 'none'")
        self.end_headers()
        if self.command != 'HEAD':
            self.wfile.write(page)

    def oauth_token(self, con):
        raw = self.read_body(limit=16 * 1024)
        f = {}
        if 'json' in (self.headers.get('Content-Type') or ''):
            try:
                f = json.loads(raw.decode('utf-8') or '{}')
            except ValueError:
                pass
        else:
            f = dict(urllib.parse.parse_qsl(raw.decode('utf-8', 'replace')))
        f = {k: str(v) for k, v in (f.items() if isinstance(f, dict) else [])}
        cid, csec = f.get('client_id', ''), f.get('client_secret', '')
        auth = self.headers.get('Authorization') or ''
        if auth.lower().startswith('basic '):
            try:
                a, _, b = base64.b64decode(auth[6:].strip()).decode('utf-8').partition(':')
                cid, csec = urllib.parse.unquote(a), urllib.parse.unquote(b)
            except Exception:
                return self.oauth_error(401, 'invalid_client', 'Header Basic không hợp lệ.')
        client = con.execute('SELECT * FROM oauth_clients WHERE client_id=?', (cid,)).fetchone() if cid else None
        if client and client['secret_hash'] and \
                not hmac.compare_digest(sha256_bytes(csec.encode()), client['secret_hash']):
            return self.oauth_error(401, 'invalid_client', 'client_secret sai.')
        gt = f.get('grant_type')
        if gt == 'authorization_code':
            ch = sha256_bytes(f.get('code', '').encode())
            with _write_lock:
                row = con.execute('SELECT * FROM oauth_codes WHERE code_hash=?', (ch,)).fetchone()
                con.execute('DELETE FROM oauth_codes WHERE code_hash=?', (ch,))   # mã chỉ dùng 1 lần
                con.commit()
            if not row or row['expires'] < time.time():
                return self.oauth_error(400, 'invalid_grant', 'Mã cấp quyền sai hoặc đã hết hạn — kết nối lại.')
            if (cid and cid != row['client_id']) or \
                    (f.get('redirect_uri') and f['redirect_uri'] != row['redirect_uri']):
                return self.oauth_error(400, 'invalid_grant', 'client_id / redirect_uri không khớp.')
            ver = f.get('code_verifier', '')
            chal = base64.urlsafe_b64encode(hashlib.sha256(ver.encode()).digest()).decode().rstrip('=')
            if not ver or not hmac.compare_digest(chal, row['challenge']):
                return self.oauth_error(400, 'invalid_grant', 'code_verifier (PKCE) sai.')
            u = con.execute('SELECT * FROM users WHERE id=?', (row['user_id'],)).fetchone()
            if not u or u['disabled']:
                return self.oauth_error(400, 'invalid_grant', 'Tài khoản đã bị khoá.')
            return self.oauth_issue(con, u, row['client_id'])
        if gt == 'refresh_token':
            k = con.execute('SELECT * FROM api_keys WHERE refresh_hash=? AND revoked_at IS NULL',
                            (sha256_bytes(f.get('refresh_token', '').encode()),)).fetchone()
            u = con.execute('SELECT * FROM users WHERE id=?', (k['user_id'],)).fetchone() if k else None
            if not k or not u or u['disabled'] or (cid and k['oauth_client'] and cid != k['oauth_client']):
                return self.oauth_error(400, 'invalid_grant', 'Kết nối đã bị thu hồi — kết nối lại.')
            return self.oauth_issue(con, u, k['oauth_client'], replace=k['id'])
        return self.oauth_error(400, 'unsupported_grant_type', 'Chỉ hỗ trợ authorization_code, refresh_token.')

    def oauth_issue(self, con, u, client_id, replace=None):
        """Mỗi kết nối = 1 khoá apk_ (thấy và thu hồi được trong «Khoá API cho AI agent»)."""
        c = con.execute('SELECT name FROM oauth_clients WHERE client_id=?', (client_id,)).fetchone()
        cname = re.sub(r'\s+', ' ', (c['name'] if c else '') or 'AI agent').strip()[:44]
        key, rt = new_api_key(), 'apr_' + secrets.token_urlsafe(32)
        t = now_iso()
        with _write_lock:
            if replace:
                con.execute('UPDATE api_keys SET revoked_at=? WHERE id=?', (t, replace))
            else:
                con.execute('UPDATE api_keys SET revoked_at=? WHERE user_id=? AND oauth_client=? '
                            'AND revoked_at IS NULL', (t, u['id'], client_id))
            n = con.execute('SELECT COUNT(*) FROM api_keys WHERE user_id=? AND revoked_at IS NULL',
                            (u['id'],)).fetchone()[0]
            if n >= API_KEY_MAX:      # nhường chỗ: thu hồi kết nối OAuth cũ nhất
                old = [r[0] for r in con.execute(
                    'SELECT id FROM api_keys WHERE user_id=? AND revoked_at IS NULL AND oauth_client IS NOT NULL '
                    'ORDER BY id LIMIT ?', (u['id'], n - API_KEY_MAX + 1))]
                if len(old) < n - API_KEY_MAX + 1:
                    con.rollback()
                    return self.oauth_error(400, 'invalid_grant', f'Tài khoản đã có {API_KEY_MAX} khoá API — '
                                                                  'thu hồi bớt trên web rồi kết nối lại.')
                con.executemany('UPDATE api_keys SET revoked_at=? WHERE id=?', [(t, i) for i in old])
            cur = con.execute(
                'INSERT INTO api_keys (user_id, name, prefix, key_hash, created_at, created_by, oauth_client, '
                'refresh_hash) VALUES (?,?,?,?,?,?,?,?)',
                (u['id'], f'{cname} (kết nối)', key[:len(API_KEY_PREFIX) + 6], sha256_bytes(key.encode()),
                 t, u['id'], client_id, sha256_bytes(rt.encode())))
            if not replace:
                audit(con, u['id'], 'api-key-oauth', f'#{cur.lastrowid} {cname}')
            con.commit()
        return self.send_json({'access_token': key, 'token_type': 'Bearer', 'expires_in': OAUTH_TOKEN_DAYS * 86400,
                               'refresh_token': rt, 'scope': OAUTH_SCOPE})

    # ── MCP từ xa (Streamable HTTP, trả JSON) ──
    def mcp_http(self, con):
        if self.command != 'POST':
            self.send_response(405)
            self.send_header('Allow', 'POST, OPTIONS')
            self.send_header('Content-Length', '0')
            self.end_headers()
            return
        tok, via_cookie = self.token()
        u = self.current_user(con, required=False) if tok and not via_cookie else None
        if not u:
            base = self.public_base()
            return self.send_json(
                {'jsonrpc': '2.0', 'id': None,
                 'error': {'code': -32001, 'message': 'Cần đăng nhập AutoPPTX (OAuth) hoặc khoá API apk_….'}},
                status=401, headers={'WWW-Authenticate': f'Bearer realm="autopptx", '
                                                         f'resource_metadata="{base}/.well-known/oauth-protected-resource"'})
        try:
            req = json.loads(self.read_body(limit=2 * 1024 * 1024).decode('utf-8'))
        except (ApiError, ValueError):
            return self.send_json({'jsonrpc': '2.0', 'id': None,
                                   'error': {'code': -32700, 'message': 'JSON không hợp lệ.'}}, status=400)
        self._mcp_token = tok
        self._mcp_con, self._mcp_uid = con, u['id']
        if self.via_key:
            touch_presence(u['id'], self.via_key_name)
        reqs = req if isinstance(req, list) else [req]
        out = [x for x in (self.mcp_one(r) for r in reqs if isinstance(r, dict)) if x is not None]
        if not out:
            self.send_response(202)
            self.send_header('Content-Length', '0')
            self.end_headers()
            return
        return self.send_json(out if isinstance(req, list) else out[0])

    def mcp_one(self, r):
        mid, method, params = r.get('id'), r.get('method'), r.get('params') or {}
        if method is None or mid is None:           # thông báo / phản hồi từ phía client
            return None
        ok = lambda res: {'jsonrpc': '2.0', 'id': mid, 'result': res}
        if method == 'initialize':
            ver = params.get('protocolVersion')
            return ok({'protocolVersion': ver if ver in MCP_VERSIONS else MCP_VERSIONS[0],
                       'capabilities': {'tools': {'listChanged': False}},
                       'serverInfo': {'name': 'autopptx', 'title': 'AutoPPTX', 'version': '1.1.0'},
                       'instructions': REMOTE_MCP_INSTRUCTIONS})
        if method == 'ping':
            return ok({})
        if method == 'tools/list':
            return ok({'tools': [{'name': n, 'description': d, 'inputSchema': s} for n, d, s, _ in REMOTE_TOOLS]})
        if method == 'resources/list':
            return ok({'resources': []})
        if method == 'prompts/list':
            return ok({'prompts': []})
        if method == 'tools/call':
            t = REMOTE_TOOLS_BY_NAME.get(params.get('name'))
            if not t:
                return {'jsonrpc': '2.0', 'id': mid,
                        'error': {'code': -32602, 'message': f'Không có công cụ {params.get("name")}'}}
            try:
                res = getattr(self, t[3])(params.get('arguments') or {})
                if isinstance(res, dict) and '_content' in res:
                    return ok({'content': res['_content']})
                return ok({'content': [{'type': 'text', 'text': json.dumps(res, ensure_ascii=False, indent=1)}]})
            except (ApiError, ValueError, KeyError, TypeError) as e:
                msg = e.msg if isinstance(e, ApiError) else f'{type(e).__name__}: {e}'
                return ok({'content': [{'type': 'text', 'text': 'Lỗi: ' + msg}], 'isError': True})
        return {'jsonrpc': '2.0', 'id': mid, 'error': {'code': -32601, 'message': f'Không hỗ trợ {method}'}}

    def loop(self, method, path, body=None, timeout=120):
        """Gọi chính API của máy chủ này bằng khoá của người dùng (cùng quyền, cùng kiểm tra)."""
        host, port = self.server.server_address[:2]
        if host in ('', '0.0.0.0', '::'):
            host = '127.0.0.1'
        h = {'Authorization': 'Bearer ' + self._mcp_token, 'User-Agent': 'autopptx-remote-mcp'}
        data = None
        if body is not None:
            data = json.dumps(body, ensure_ascii=False).encode('utf-8')
            h['Content-Type'] = 'application/json'
        req = urllib.request.Request(f'http://{host}:{port}/api{path}', data=data, method=method, headers=h)
        try:
            with _LOOP_OPENER.open(req, timeout=timeout) as resp:
                return json.loads(resp.read().decode('utf-8') or '{}')
        except urllib.error.HTTPError as e:
            try:
                msg = json.loads(e.read().decode('utf-8')).get('msg')
            except Exception:
                msg = ''
            raise ApiError(e.code, msg or f'HTTP {e.code}')

    @staticmethod
    def _jid(a):
        jid = str(a.get('job_id') or '').strip()
        if not JOB_ID_RE.match(jid):
            raise ApiError(400, 'job_id không hợp lệ (16 ký tự a-z0-9).')
        return jid

    def mt_whoami(self, a):
        u = self.loop('GET', '/me').get('user') or {}
        try:
            ex = self.loop('GET', '/excel/meta')
            e = ex.get('excel') or ex
        except ApiError:
            e = {}
        return {'email': u.get('email'), 'name': u.get('name'), 'web': self.public_base() + '/',
                'file_tong': e.get('file_name'), 'file_tong_updated': e.get('updated_at')}

    def mt_presets(self, a):
        return self.loop('GET', '/presets').get('presets', [])

    def mt_backgrounds(self, a):
        files = self.loop('GET', '/manifest/backgrounds').get('files', [])
        dflt = agent_default(self._mcp_con, self._mcp_uid) if getattr(self, '_mcp_uid', None) else None
        cur = (dflt or {}).get('background') or ''
        items, content = [], []
        for n, f in enumerate(files[:BG_PREVIEW_MAX], 1):
            rel = f['path']
            info = bg_info(store_path('backgrounds', rel))
            items.append({'no': n, 'path': rel, 'name': os.path.basename(rel) if len(os.path.basename(rel)) <= 40
                          else os.path.basename(rel)[:18] + '…' + os.path.splitext(rel)[1],
                          'kind': 'logo' if '/logo/' in rel else 'nền',
                          'scope': 'chung' if rel.startswith('shared/') else 'của tôi',
                          'in_use': rel == cur, **{k: v for k, v in info.items() if k != 'thumb'}})
            if info.get('thumb'):
                content += [{'type': 'text', 'text': f"#{n} · {rel}{' (đang dùng)' if rel == cur else ''}"},
                            {'type': 'image', 'data': info['thumb'], 'mimeType': 'image/jpeg'}]
        head = {'current_background': cur or 'nền trắng', 'items': items,
                'more': max(0, len(files) - BG_PREVIEW_MAX),
                'how': 'Ảnh thu nhỏ bên dưới theo số #. Gợi ý nền theo độ sáng / màu người dùng muốn; '
                       'truyền path vào background (export / save_default) hoặc src (logo trong autopptx_design).'}
        return {'_content': [{'type': 'text', 'text': json.dumps(head, ensure_ascii=False, indent=1)}] + content}

    def mt_filters(self, a):
        d = self.loop('GET', '/excel/fields')
        return {k: d.get(k) for k in ('channels', 'cities', 'districts') if k in d} or \
            {k: v for k, v in d.items() if k not in ('ok', 'excel')}

    def _check(self, files, preset_id=None):
        body = {'files': files}
        if preset_id:
            body['preset_id'] = preset_id
        else:
            dflt = agent_default(self._mcp_con, self._mcp_uid) if getattr(self, '_mcp_uid', None) else None
            if dflt:
                body['preset'] = {'layout': {}, 'opts': dflt['preset'].get('opts') or {}}
        res = self.loop('POST', '/analyze', body, timeout=300)
        groups = res.get('groups') or []
        return {'groups': len(groups), 'slides': res.get('slides'),
                'filtered_out_by_preset': res.get('filtered_out'),
                'codes_not_in_file_tong': [g['code'] for g in groups if g.get('kind') == 'none'][:200],
                'codes_matched_approx': [f"{g['code']} → {g.get('mcode')}" for g in groups
                                         if g.get('kind') == 'fuzzy'][:200],
                'codes_missing_avatar': [g['code'] for g in groups
                                         if g.get('kind') != 'none' and not g.get('avatar')][:200],
                'hint': 'Tên ảnh phải bắt đầu bằng Code_RP (vd HLBAUCAT_1.jpg). Mã trong codes_not_in_file_tong '
                        'sẽ ra slide thiếu thông tin — báo người dùng sửa tên ảnh nếu cần.'}

    def mt_check_link(self, a):
        body = {k: a[k] for k in ('link', 'links', 'folders') if a.get(k)}
        if not body.get('link') and not body.get('links'):
            raise ApiError(400, 'Cần link (hoặc links) ảnh Google Drive / OneDrive.')
        lst = self.loop('POST', '/link/list', {**body, 'wait': MCP_WAIT}, timeout=60)
        if lst.get('state') == 'preparing':
            return {'state': 'preparing', 'msg': lst.get('msg'),
                    'next': 'Gọi lại autopptx_check_link với cùng link sau khoảng 10 giây.'}
        out = {'provider': lst.get('provider'), 'photos': lst.get('count'),
               'size_mb': round((lst.get('size') or 0) / 1048576, 1)}
        out.update(self._check(lst.get('files') or [], a.get('preset_id')))
        ex = lst.get('exif') or {}
        if ex.get('state') == 'checking':
            try:
                sts = [_link_lists.get(l) for l in req_links(body)]
                t_end = time.time() + 4
                for st in sts:
                    if st and st.get('exif_done'):
                        st['exif_done'].wait(max(0.0, t_end - time.time()))
                ex = _merge_exif([(st or {}).get('exif') for st in sts]) or ex
            except ApiError:
                pass
        out['exif'] = exif_summary(ex)
        try:
            row_x = self.excel_for(self._mcp_con, self._mcp_uid)
            src = sources_cached(self._mcp_con, row_x) if row_x else None
            if src:
                from autopptx2.datasource import build_merged_groups
                mx = channel_mixups(lst.get('files') or [], src.excel.by_code(None), build_merged_groups(src.excel.by_code(None)))
                if mx:
                    out['wrong_channel'] = mx[:100]
                    out['wrong_channel_note'] = (
                        f'⚠️ {len(mx)} mã nằm trong thư mục KÊNH KHÁC với kênh của nó trong FILE TỔNG (vd ảnh điểm '
                        'Fastfood bỏ nhầm vào thư mục Coffee) — báo người dùng: mã, tên điểm, kênh thật, thư mục đang '
                        'chứa. Có thể chụp đúng nhưng bỏ nhầm thư mục (dời ảnh sang đúng thư mục kênh) hoặc đặt nhầm '
                        'mã (sửa tên ảnh). Hỏi trước khi xuất.')
        except ApiError:
            pass
        if out.get('codes_not_in_file_tong'):
            try:
                row_x = self.excel_for(self._mcp_con, self._mcp_uid)
                src = sources_cached(self._mcp_con, row_x) if row_x else None
                if src:
                    from autopptx2.datasource import build_merged_groups
                    master = src.excel.by_code(None)
                    coords = {}
                    sts = [_link_lists.get(l) or {} for l in req_links(body)]
                    for i, s_ in enumerate(sts, 1):
                        pre = f'Link {i}/' if len(sts) > 1 else ''
                        coords.update({pre + r: g for r, g in (s_.get('coords') or {}).items()})
                    sug = suggest_codes(_pipeline().group_names(lst.get('files') or []), master,
                                        build_merged_groups(master), (), coords)
                    if sug:
                        out['code_suggestions'] = sug[:50]
                        out['hint'] = ('Mã trong codes_not_in_file_tong KHÔNG có trong FILE TỔNG — thường do đặt sai tên '
                                       'ảnh. code_suggestions gợi ý mã đúng (why: gõ thiếu / dư chữ, tên gần giống, gần '
                                       'vị trí GPS; place_match = ảnh chụp đúng đường của điểm; điểm khác tỉnh với nơi '
                                       'chụp đã bị loại; photo_place = nơi chụp). Nêu bằng chứng (nơi chụp ↔ địa chỉ '
                                       'điểm) khi hỏi người dùng xác nhận từng mã, rồi khi xuất truyền code_fixes '
                                       '{"MÃ_SAI": "MÃ_ĐÚNG"} để ảnh vào đúng slide của điểm. Không có gợi ý thì ảnh ra '
                                       'slide riêng thiếu thông tin.')
            except ApiError:
                pass
        try:
            geos = [(_link_lists.get(l) or {}).get('geo') or {} for l in req_links(body)]
            n_loc = sum(g.get('locations') or 0 for g in geos)
            n_done = sum(g.get('done') or 0 for g in geos)
            if n_loc:
                out['address_prefetch'] = {'locations': n_loc, 'done': n_done,
                                           'note': f'Máy chủ đang tra sẵn địa chỉ {n_done}/{n_loc} điểm (~1 giây / điểm) — '
                                                   'xuất sau khi xong thì dấu địa chỉ in ngay.'}
        except ApiError:
            pass
        try:
            sts = [_link_lists.get(l) or {} for l in req_links(body)]
            t_end = time.time() + 4
            for st_ in sts:
                if st_.get('dups_done'):
                    st_['dups_done'].wait(max(0.0, t_end - time.time()))
            out['duplicates'] = dup_summary([st_.get('dups') or {} for st_ in sts], len(sts) > 1)
        except ApiError:
            pass
        fs = lst.get('folders') or {}
        out['folders'] = fs
        out['links'] = lst.get('links')
        try:
            sts = [_link_lists.get(l) or {} for l in req_links(body)]
            dd = [st_.get('dates') for st_ in sts]
            if all(dd):
                n_off = sum(x['off_count'] for x in dd)
                out['date_check'] = {'checked': sum(x['checked'] for x in dd), 'off_count': n_off,
                                     'batches': [dict(b, link=i) if len(dd) > 1 else b
                                                 for i, x in enumerate(dd, 1) for b in x['batches']][:20]}
                out['date_check']['note'] = (
                    f'⚠️ {n_off} ảnh có ngày chụp lệch ≥ {OFF_WEEK_DAYS} ngày so với đợt chụp chính (main_dates) — có '
                    'thể LẪN ẢNH TUẦN TRƯỚC / tuần khác. Báo người dùng (mã, ngày chụp) và hỏi giữ hay bỏ trước khi '
                    'xuất. Cùng điểm chụp mỗi tuần là bình thường — chỉ ngày chụp lệch mới đáng ngờ.' if n_off else
                    'Ngày chụp các ảnh khớp một đợt chụp (không thấy ảnh tuần khác).')
        except ApiError:
            pass
        info = lst.get('info') or {}
        if info.get('renamed_dups'):
            out['same_name_note'] = (f'{info["renamed_dups"]} ảnh TRÙNG TÊN với ảnh khác trong cùng thư mục Drive (vd ảnh '
                                     'tuần trước còn sót) — máy chủ giữ cả hai, tấm sau đổi tên thêm « (2)». Báo người '
                                     'dùng kiểm tra, xem date_check để biết tấm nào khác ngày.')
        if info.get('skipped_deep'):
            out['warning'] = (f'{info["skipped_deep"]} thư mục nằm sâu quá 10 cấp nên KHÔNG được đọc — báo người dùng '
                              'gửi link thư mục con sâu hơn.')
        if (fs.get('count') or 0) > 1:
            out['plans_note'] = (f'Link có {fs["count"]} thư mục con / plan (tầng «{fs.get("base") or "gốc"}»). Hỏi người '
                                 'dùng: xuất CHUNG một file, MỖI PLAN MỘT FILE (split_by_folder=true), hay CHỈ VÀI '
                                 'plan (folders=[tên]). Mỗi thư mục có children = thư mục con bên trong (vd từng '
                                 'CHIẾN DỊCH của kênh, tên có tỉ lệ nghiệm thu «100%» / «10%»): người dùng chỉ muốn 1 '
                                 'chiến dịch thì truyền folders=[đúng chuỗi folder của children đó].')
        return out

    def mt_compare_list(self, a):
        body = {k: a[k] for k in ('codes', 'list_link', 'link', 'links', 'folders', 'gp_full') if a.get(k)}
        if isinstance(body.get('codes'), str):
            body['codes'] = [c for c in re.split(r'[\s,;|]+', body['codes']) if c]
        body['wait'] = MCP_WAIT
        d = self.loop('POST', '/compare/list', body, timeout=120)
        if d.get('state') == 'preparing':
            return {'state': 'preparing', 'msg': d.get('msg'),
                    'next': 'Gọi lại autopptx_compare_list với cùng tham số sau khoảng 10 giây.'}
        d.pop('ok', None)
        d['how'] = ('Báo người dùng theo từng kênh (channels): số điểm, đủ ảnh, thiếu ảnh, ngoài FILE TỔNG, off. Liệt kê '
                    'mã thiếu ảnh (cần / có), mã không có trong FILE TỔNG (có thể sai mã), mã có ảnh mà không thuộc '
                    'list (chụp thừa / sai điểm). Rồi hỏi có muốn xuất báo cáo không.')
        if d.get('verify_codes') and (body.get('link') or body.get('links')):
            # chia mã thành từng lượt ≤ 24 ảnh (giới hạn mỗi lần autopptx_view_photos)
            batches, cur, n = [], [], 0
            for r in d.get('missing_photos') or []:
                k = min(int(r.get('photos') or 0), 24)
                pcs = [c for c in r.get('photo_codes') or [] if not any(c in b for b in batches) and c not in cur]
                if not pcs:
                    continue
                if cur and n + k * len(pcs) > 24:
                    batches.append(cur)
                    cur, n = [], 0
                cur += pcs
                n += k * len(pcs)
            if cur:
                batches.append(cur)
            base = {k: body[k] for k in ('link', 'links', 'folders') if body.get(k)}
            d['how'] = ('«Thiếu ảnh» đang đếm theo SỐ TẤM ẢNH, nhưng 1 ảnh có thể chụp 2–3 tivi cùng lúc. TRƯỚC KHI báo, '
                        f'với {d.get("verify_sites")} điểm có ảnh mà chưa đủ số tấm: gọi autopptx_view_photos lần lượt '
                        f'theo {len(batches)} lượt trong next.calls — đếm số màn KHÁC NHAU thấy rõ trong các ảnh của mỗi '
                        'điểm: ≥ cần → đủ («1 ảnh chụp 2 màn»); vẫn thiếu → thiếu bao nhiêu màn; ảnh mờ / màn tắt → ghi '
                        'rõ. Điểm 0 ảnh thì chắc chắn thiếu, không cần xem. Báo kết quả SAU KHI đã đếm. ' + d['how'])
            d['next'] = {'tool': 'autopptx_view_photos',
                         'calls': [{**base, 'codes': b, 'max_per_code': 24, 'max_images': 24} for b in batches[:20]]}
        dc = d.get('date_check') or {}
        if dc.get('off_count') and not d.get('plans'):
            d['how'] = (f'⚠️ {dc["off_count"]} ảnh có ngày chụp lệch đợt chụp chính ≥ 5 ngày (date_check) — có thể lẫn '
                        'ảnh tuần cũ: báo mã + ngày chụp, hỏi giữ hay bỏ. ' + d['how'])
        plans = d.get('plans')
        if plans:
            # ảnh chia theo thư mục chiến dịch: tỉ lệ chụp nằm trong tên thư mục — đánh giá theo từng plan
            cnt = {}
            for p in plans:
                cnt[p['status']] = cnt.get(p['status'], 0) + 1
            d['plans_summary'] = cnt
            base = {k: body[k] for k in ('link', 'links') if body.get(k)}
            calls = [{**base, 'folders': [p['folder']], 'codes': [x['code'] for x in p['fewer_photos_than_screens']][:24],
                      'max_per_code': 24, 'max_images': 24}
                     for p in plans if p.get('fewer_photos_than_screens')]
            d['how'] = (
                'ẢNH CHIA THEO THƯ MỤC CHIẾN DỊCH (plans) — tên thư mục có «N%» là tỉ lệ điểm phải chụp nghiệm thu '
                'tuần đó. ĐÁNH GIÁ THIẾU THEO plans, KHÔNG theo missing_photos (missing_photos cộng ảnh của mọi '
                'chiến dịch rồi so với tổng số màn — chỉ để tham khảo). Từng plan: percent=100 → mọi điểm trong list '
                'cùng kênh + cùng chuỗi (+ cùng loại màn screen_type) phải có ảnh trong thư mục: báo missing_codes; '
                'fewer_photos_than_screens = điểm có ít ảnh hơn số màn loại đó → '
                + (f'xem ảnh theo {len(calls)} lượt trong next.calls, đếm số màn khác nhau (1 ảnh có thể chụp 2 tivi; '
                   'chụp lại cùng 1 màn chỉ tính 1) rồi mới kết luận; ' if calls else 'xem ảnh đếm màn trước khi kết '
                   'luận; ') +
                'percent < 100 (10%, 30%…) → CHỤP MẪU: chỉ cần need_points điểm có ảnh, KHÔNG báo từng điểm thiếu; '
                'ẢNH LẪN TUẦN CŨ (date_check, old_photos — ngày chụp lệch đợt chính ≥ 5 ngày) ĐÃ BỊ TRỪ khỏi số điểm '
                'có ảnh: only_old_photo_codes = điểm chỉ có ảnh cũ, coi như chưa chụp tuần này — nói rõ «thiếu vì '
                'ảnh có ngày …» (có thể do máy sai giờ) và hỏi giữ hay bỏ; '
                'status=missing → báo plan đó thiếu mẫu (có / cần). status=unknown_percent (tên không ghi %) → hỏi '
                'người dùng tỉ lệ của plan. status=no_list_points → plan chạy ở điểm ngoài list (chuỗi khác) — nhắc '
                'nhẹ. Báo ngắn gọn: bao nhiêu plan đủ / thiếu, liệt kê plan thiếu kèm điểm thiếu của plan 100%; '
                'thêm mã không có trong FILE TỔNG. Rồi hỏi có muốn xuất báo cáo không — gợi ý xuất mark_missing=true '
                '(kèm codes) để slide điểm thiếu có ô «THIẾU ẢNH» và biết slide số mấy còn thiếu.')
            d.pop('next', None)
            if calls:
                d['next'] = {'tool': 'autopptx_view_photos', 'calls': calls[:20]}
        if d.get('wrong_channel'):
            d['how'] = (f'⚠️ LỘN KÊNH: wrong_channel = {len(d["wrong_channel"])} mã nằm trong thư mục kênh khác với kênh '
                        'của nó trong FILE TỔNG — báo người dùng (mã, tên, kênh thật, thư mục) và hỏi: bỏ nhầm thư mục hay '
                        'đặt nhầm mã. ' + d['how'])
        if d.get('wrong_codes'):
            d['how'] = ('ẢNH SAI MÃ: wrong_codes = ảnh có mã không có trong FILE TỔNG kèm gợi ý mã đúng; điểm thiếu ảnh có '
                        'maybe_wrong_named_photos (plan: maybe_wrong_named) thì RẤT CÓ THỂ ảnh đã chụp nhưng đặt sai tên — '
                        'đừng báo thiếu ngay: nói «điểm X có thể là ảnh <mã sai>», hỏi người dùng xác nhận, rồi khi xuất '
                        'truyền code_fixes {"MÃ_SAI": "MÃ_ĐÚNG"}. ' + d['how'])
        return d

    def mt_check_names(self, a):
        names = [str(x) for x in (a.get('file_names') or []) if str(x).strip()][:20000]
        if not names:
            raise ApiError(400, 'Cần file_names (danh sách tên file ảnh).')
        return {'photos': len(names), **self._check(names, a.get('preset_id'))}

    def mt_export_link(self, a):
        if not a.get('link') and not a.get('links'):
            raise ApiError(400, 'Cần link (hoặc links) thư mục ảnh Google Drive / OneDrive.')
        ov = {}
        for k, src in (('channel_filter', 'channel'), ('city_filter', 'city'), ('district_filter', 'district'),
                       ('n_per_slide', 'per_slide'), ('slides_per_file', 'slides_per_file')):
            if a.get(src) not in (None, ''):
                ov[k] = a[src]
        for k, src in (('use_timestamp', 'stamp_datetime'), ('stamp_location', 'stamp_location'),
                       ('stamp_address', 'stamp_address'), ('minimap', 'minimap')):
            if a.get(src) is not None:
                ov.setdefault('fx', {})[k] = bool(a[src])
        body = {'title': str(a.get('title') or 'Report')[:120], 'use_default': True,
                'split_by_folder': bool(a.get('split_by_folder')),
                'mark_missing': bool(a.get('mark_missing')),
                'gp_full': bool(a.get('gp_full')),
                'output': 'images' if str(a.get('output') or '').lower() in ('images', 'image', 'anh', 'ảnh') else 'pptx'}
        if a.get('list_order'):
            body['list_order'] = a['list_order']
        if a.get('list_link'):
            body['list_link'] = a['list_link']
        for k in ('list_number', 'list_sheets'):
            if a.get(k):
                body[k] = a[k]
        if a.get('photo_number') is not None:
            body['photo_number'] = a['photo_number']
        if a.get('fields') not in (None, ''):
            body['fields'] = a['fields']
        if a.get('codes') and not a.get('list_order') and not a.get('list_link'):
            body['codes_order'] = a['codes']        # chỉ có mã: vẫn xếp slide theo thứ tự mã người dùng gửi
        for k in ('preset_id', 'background'):
            if a.get(k):
                body[k] = a[k]
        if ov:
            body['overrides'] = ov
        st = a.get('settings') or {}
        if isinstance(st, str):
            try:
                st = json.loads(st) if st.strip() else {}
            except ValueError:
                raise ApiError(400, 'settings phải là JSON object, vd {"layout.title.color": "#C00000"}')
        if not isinstance(st, dict):
            raise ApiError(400, 'settings phải là JSON object.')
        for k, key in (('text_color', 'layout.font.color'), ('title_color', 'layout.title.color'),
                       ('stamp_color', 'fx.text_color'), ('font', 'layout.font.name'), ('watermark', 'fx.watermark')):
            if a.get(k) not in (None, ''):
                st[key] = a[k]
        if st:
            body['settings'] = st
        if a.get('texts'):
            body['texts'] = a['texts']
        made = self.loop('POST', '/jobs', body)
        jid = made['id']
        num_note = ''
        if not a.get('list_order') and not a.get('list_link'):
            ln_mode = str(a.get('list_number') or '').strip().lower()
            if ln_mode in ('export', 'slide', 'xuat', 'seq'):
                num_note = ('Không có list: slide được đánh số 1, 2, 3… theo thứ tự slide (tiêu đề + góc từng ảnh).')
            elif ln_mode and ln_mode not in ('none', 'khong', 'off'):
                num_note = (f'CHƯA ĐÁNH SỐ: list_number="{a.get("list_number")}" cần list bán hàng (list_order / list_link) '
                            'mà lần này không có. Muốn đánh 1, 2, 3… theo thứ tự slide thì xuất lại với '
                            'list_number="export"; muốn số như list gửi khách thì xin người dùng file list.')
        try:
            lb = {k: a[k] for k in ('link', 'links', 'folders') if a.get(k)}
            lb['start'] = True
            if a.get('codes'):
                lb['codes'] = a['codes']
            if a.get('code_fixes'):
                fx = a['code_fixes']
                if isinstance(fx, str):
                    try:
                        fx = json.loads(fx)
                    except ValueError:
                        raise ApiError(400, 'code_fixes phải là JSON {"MÃ_SAI": "MÃ_ĐÚNG"}.')
                lb['code_fixes'] = fx
            self.loop('POST', f'/jobs/{jid}/link', lb)
        except ApiError:
            try:
                self.loop('POST', f'/jobs/{jid}/cancel')
            except ApiError:
                pass
            raise
        out = self._job_out(self._wait(jid, 4))
        if num_note:
            out['numbering_note'] = num_note
        if made.get('fields_check') and 'fields_check' not in out:
            out['fields_check'] = fields_note(made['fields_check'])
        out['next'] = ('Gọi autopptx_job_status với job_id này (wait_seconds=8), lặp lại tới khi state = done, '
                       'rồi gửi người dùng download_url trong files.')
        return out

    def _wait(self, jid, secs):
        t0 = time.time()
        while True:
            j = self.loop('GET', f'/jobs/{jid}').get('job') or {}
            if j.get('state') in ('done', 'failed', 'cancelled') or time.time() - t0 >= secs:
                return j
            time.sleep(3)

    def _job_out(self, j):
        out = {k: j.get(k) for k in ('id', 'title', 'state', 'msg', 'photos', 'created_at', 'done', 'total')
               if j.get(k) is not None}
        if 'id' in out:
            out['job_id'] = out.pop('id')
        if j.get('state') == 'done' and j.get('files'):
            exp = int(j.get('expires_ts') or time.time() + 3600)
            base = self.public_base()
            out['files'] = [{'name': f['name'], 'size_mb': round((f.get('size') or 0) / 1048576, 1),
                             'download_url': dl_url(base, j['id'], f['name'], exp)} for f in j['files']]
            out['download_expires'] = datetime.datetime.fromtimestamp(exp).strftime('%H:%M %d/%m/%Y')
        rep = j.get('report') or {}
        for k in ('unmatched', 'missing_avatars'):
            if rep.get(k):
                out[k] = rep[k][:100]
        if rep.get('fields'):
            out['fields_check'] = fields_note(rep['fields'])
        if rep.get('text_overflow'):
            out['text_overflow'] = [{k: t.get(k) for k in ('id', 'name', 'slides', 'example', 'size', 'box')}
                                    for t in rep['text_overflow'][:30]]
            out['text_overflow_note'] = ('Các ô chữ này đã co nhỏ hết mức (min_size) mà chữ vẫn TRÀN khung trên '
                                         '«slides» slide — nới khung (w / h), tăng max_lines, giảm min_size hoặc '
                                         'rút ngắn chữ bằng autopptx_design rồi xuất lại.')
        if rep.get('no_exif_date'):
            ne = rep['no_exif_date']
            out['no_exif_date'] = {
                'photos': ne.get('photos', 0), 'codes': (ne.get('codes') or [])[:50],
                'note': 'Số ảnh này KHÔNG có ngày chụp trong EXIF (thường do gửi qua Zalo / Messenger, hoặc là ảnh chụp '
                        'màn hình) nên ĐỂ TRỐNG ngày giờ trên ảnh — không in giờ tải lên. Báo cho người dùng; muốn có '
                        'ngày giờ thì cần ảnh gốc từ máy chụp.'}
        if (rep.get('list') or {}).get('no_list'):
            ls = rep['list']
            out['list_check'] = {
                'numbering': 'export', 'numbered': ls.get('numbered'),
                'note': (f'Không có list bán hàng: đã đánh số 1, 2, 3… theo THỨ TỰ SLIDE cho {ls.get("numbered", 0)} điểm '
                         '(tiêu đề slide, góc từng ảnh; trùng cột STT của trang «List cửa hàng»). Muốn số đúng như '
                         'list gửi khách thì cần list_order / list_link.')}
        elif rep.get('list'):
            ls = rep['list']
            out['list_check'] = {
                'points_in_list': ls.get('list_points'), 'exported_in_list': ls.get('in_list'),
                'exported_not_in_list': (ls.get('not_in_list') or [])[:100], 'numbering': ls.get('numbering'),
                'note': (f'{ls.get("in_list", 0)} điểm xuất theo thứ tự list. '
                         + (f'{len(ls["not_in_list"])} điểm CÓ ẢNH NHƯNG KHÔNG CÓ TRONG LIST (exported_not_in_list) — '
                            'xếp cuối, không đánh số: báo người dùng, hỏi giữ hay bỏ (xuất lại với codes).'
                            if ls.get('not_in_list') else 'Mọi điểm xuất đều có trong list.'))}
        if 'missing_slides' in rep:
            ms = rep['missing_slides']
            out['missing_slides'] = [{k: b.get(k) for k in ('file', 'slide', 'code', 'name', 'blanks', 'photos', 'screens')}
                                     for b in ms[:150]]
            out['missing_note'] = (f'{len(ms)} slide có ô «THIẾU ẢNH» ({rep.get("missing_cells", 0)} ô) — báo người dùng '
                                   'theo từng file: slide số mấy, điểm nào, thiếu mấy màn.' if ms else
                                   'Không slide nào thiếu ảnh ở các chiến dịch 100%.')
        return out

    def mt_job_status(self, a):
        try:
            secs = max(0, min(MCP_WAIT, int(a.get('wait_seconds') or 0)))
        except (TypeError, ValueError):
            secs = 0
        return self._job_out(self._wait(self._jid(a), secs))

    def mt_list_jobs(self, a):
        return [self._job_out(j) for j in self.loop('GET', '/jobs').get('jobs', [])]

    def mt_options(self, a):
        q = '?preset_id=' + urllib.parse.quote(str(a['preset_id'])) if a.get('preset_id') else ''
        return {'options': self.loop('GET', '/options' + q).get('options', []),
                'how': 'Truyền vào autopptx_export_from_link tham số settings = JSON {key: giá trị}, '
                       'vd {"layout.title.color": "#C00000", "fx.position": "top_left"}.'}

    def mt_get_default(self, a):
        d = self.loop('GET', '/me/agent-default?full=1')
        if not d.get('default'):
            return {'default': None, 'msg': 'Chưa có mặc định: dùng mẫu «Báo cáo», nền trắng.',
                    'stamps': self._stamps(d.get('preset') or {}, {})}
        return {'default': d['default'], 'scope': d.get('scope'), 'updated_at': d.get('updated_at'),
                'stamps': self._stamps(d.get('preset') or {}, d['default'].get('settings') or {}),
                'note': 'scope=company: đang dùng mặc định chung của công ty (autopptx_save_default sẽ tạo bản '
                        'riêng cho người này, kế thừa bản chung).' if d.get('scope') == 'company' else ''}

    @staticmethod
    def _stamps(preset, settings):
        """Ngày giờ / địa chỉ GPS đang bật hay tắt trong mặc định (để AI nói rõ khi xác nhận)."""
        fx = {**((preset.get('opts') or {}).get('fx') or {})}
        for k, v in (settings or {}).items():
            if k.startswith('fx.'):
                fx[k[3:]] = v
        return {'date_time': bool(fx.get('use_timestamp', False)), 'location_gps': bool(fx.get('stamp_location')),
                'point_address': bool(fx.get('stamp_address')),
                'date_from_exif': bool(fx.get('use_exif', True)), 'position': fx.get('position', 'bottom_right')}

    def mt_save_default(self, a):
        if a.get('reset'):
            return self.loop('DELETE', '/me/agent-default')
        body = {}
        for k in ('preset_id', 'settings'):
            if a.get(k):
                body[k] = a[k]
        for k in ('background', 'notes'):
            if a.get(k) is not None:
                body[k] = a[k]
        if not body:
            raise ApiError(400, 'Cần ít nhất một trong: settings, preset_id, background, notes, reset.')
        return self.loop('PATCH', '/me/agent-default', body)

    def mt_view_photos(self, a):
        body = {'link': a.get('link'), 'links': a.get('links') or [], 'folders': a.get('folders') or [],
                'codes': a.get('codes') or [], 'wait': MCP_WAIT,
                'max_images': a.get('max_images') or 8, 'max_per_code': a.get('max_per_code') or 3,
                'offset': a.get('offset') or 0}
        if isinstance(body['codes'], str):
            body['codes'] = [c for c in re.split(r'[,;\s]+', body['codes']) if c]
        d = self.loop('POST', '/link/photos', body, timeout=180)
        if d.get('state') == 'preparing':
            return {'state': 'preparing', 'msg': d.get('msg'),
                    'next': 'Gọi lại autopptx_view_photos với cùng link sau khoảng 10 giây.'}
        summary = [{k: g.get(k) for k in ('code', 'name', 'screens', 'required', 'screen_type', 'screens_text', 'photos_total',
                                          'shown_from', 'shown_to', 'photos_more')}
                   for g in d.get('groups') or []]
        more = [g for g in summary if g.get('photos_more')]
        extra = {}
        if more:      # còn ảnh chưa xem: chỉ đường xem tiếp, AI không được kết luận khi chưa xem hết
            extra['not_all_shown'] = (f'Còn {sum(g["photos_more"] for g in more)} ảnh chưa xem của '
                                      f'{", ".join(g["code"] for g in more)} — gọi tiếp next trước khi kết luận.')
            extra['next'] = {'tool': 'autopptx_view_photos',
                             'args': {**{k: a[k] for k in ('link', 'links', 'folders') if a.get(k)},
                                      'codes': [g['code'] for g in more], 'offset': more[0]['shown_to'],
                                      'max_per_code': 24, 'max_images': 24}}
        content = [{'type': 'text', 'text': json.dumps({
            'groups': summary, 'codes_total': d.get('codes_total'), 'codes_not_shown': d.get('codes_not_shown'), **extra,
            'how': 'Đếm số tivi / màn hình (LCD, DP, standee điện tử…) THẤY RÕ trong từng ảnh dưới đây. Một ảnh có thể '
                   'chụp nhiều màn (vd 2 tivi cạnh nhau); nhiều ảnh chụp lại CÙNG một màn chỉ tính 1. So với required '
                   '(số màn cần theo FILE TỔNG; xem trong thư mục loại màn thì chỉ tính loại đó — screen_type) của mã: '
                   'đủ khi số màn khác nhau đã có ảnh ≥ required. Báo người '
                   'dùng theo từng mã: cần / thấy bao nhiêu màn, ảnh mờ, màn tắt; không tự kết luận khi ảnh không rõ.'},
            ensure_ascii=False, indent=1)}]
        for g in d.get('groups') or []:
            for im in g.get('images') or []:
                need = g.get('required') if g.get('required') is not None else g.get('screens')
                label = (f"{g['code']} · cần {need if need is not None else '?'} màn"
                         f"{' ' + g['screen_type'] if g.get('screen_type') else ''} · {im['rel']}")
                if im.get('data'):
                    content += [{'type': 'text', 'text': label},
                                {'type': 'image', 'data': im['data'], 'mimeType': 'image/jpeg'}]
                else:
                    content.append({'type': 'text', 'text': label + f" — không mở được ảnh ({im.get('error')})"})
        return {'_content': content}

    def mt_design(self, a):
        act = str(a.get('action') or 'get').strip().lower()
        notes = []
        if act in ('apply', 'reset'):
            if act == 'reset':
                ops = [{'op': 'clear'}]
            else:
                ops = a.get('ops')
                if isinstance(ops, str):
                    try:
                        ops = json.loads(ops)
                    except ValueError:
                        raise ApiError(400, 'ops phải là JSON: mảng lệnh, vd [{"op":"add","type":"text",...}].')
            r = self.loop('PATCH', '/me/agent-default', {'design_ops': ops})
            notes = r.get('notes') or []
        elif act != 'get':
            raise ApiError(400, 'action phải là get, apply hoặc reset.')
        d = self.loop('GET', '/me/agent-default?full=1')
        preset = d.get('preset') or {}
        out = _design().describe(preset, *_slide_wh(preset))
        out['scope'] = d.get('scope') or 'builtin'
        if notes:
            out['done'] = notes
        out['how'] = ('Toạ độ / cỡ tính bằng inch từ góc trên trái slide. Thêm / sửa bằng action=apply với ops. '
                      'Lần xuất sau (autopptx_export_from_link) tự dùng thiết kế này. Logo / ảnh: lấy path từ '
                      'autopptx_list_backgrounds (người dùng tải logo lên web). Màu chữ "auto" = tự đen / trắng '
                      'theo nền. Chữ có biến trong {…} được thay theo từng điểm.')
        return out

    def mt_feature(self, a):
        return self.loop('POST', '/feedback', {'text': a.get('description')})

    def mt_delete_jobs(self, a):
        if a.get('all_finished'):
            return self.loop('POST', '/jobs/cleanup', {})
        r = self.loop('DELETE', f'/jobs/{self._jid(a)}')
        return {'ok': True, 'freed_mb': round((r.get('freed') or 0) / 1048576, 1)}

    def mt_cancel(self, a):
        self.loop('POST', f'/jobs/{self._jid(a)}/cancel')
        return {'ok': True}

    # ── quản trị ──
    def api_admin(self, con, u, p, q):
        m = self.command
        if p == '/keys' or p.startswith('/keys/'):
            return self.api_keys(con, u, p[len('/keys'):], own=False)
        if p == '/users' and m == 'GET':
            rows = con.execute('SELECT * FROM users ORDER BY name COLLATE NOCASE, email').fetchall()
            ex = {r['owner'] for r in con.execute('SELECT owner FROM excel')}
            out = []
            for r in rows:
                d = user_public(r)
                d['personal_excel'] = str(r['id']) in ex
                out.append(d)
            return self.send_json({'ok': True, 'users': out})
        if p == '/users' and m == 'POST':
            return self.admin_save_user(con, u)
        mm = re.match(r'^/users/(\d+)/password$', p)
        if mm and m == 'POST':
            uid = int(mm.group(1))
            target = con.execute('SELECT * FROM users WHERE id=?', (uid,)).fetchone()
            if not target:
                raise ApiError(404, 'Không có tài khoản này.')
            if target['role'] == 'super_admin' and u['role'] != 'super_admin':
                raise ApiError(403, 'Không đổi được mật khẩu Super Admin.')
            pw = new_temp_password()
            with _write_lock:
                con.execute('UPDATE users SET pass_hash=?, must_change=1 WHERE id=?',
                            (hash_password(pw), uid))
                con.execute('DELETE FROM sessions WHERE user_id=?', (uid,))
                audit(con, u['id'], 'reset-password', target['email'])
                con.commit()
            return self.send_json({'ok': True, 'temp_password': pw})
        mm = re.match(r'^/users/(\d+)$', p)
        if mm and m == 'DELETE':
            uid = int(mm.group(1))
            if uid == u['id']:
                raise ApiError(400, 'Không tự xoá tài khoản của mình.')
            target = con.execute('SELECT * FROM users WHERE id=?', (uid,)).fetchone()
            if not target:
                raise ApiError(404, 'Không có tài khoản này.')
            if target['role'] == 'super_admin':
                raise ApiError(403, 'Không xoá được Super Admin.')
            with _write_lock:
                con.execute('DELETE FROM users WHERE id=?', (uid,))
                con.execute('DELETE FROM excel WHERE owner=?', (str(uid),))
                audit(con, u['id'], 'delete-user', target['email'])
                con.commit()
            try:
                os.remove(os.path.join(STORE, 'excel', f'{uid}.xlsx'))
            except FileNotFoundError:
                pass
            return self.send_json({'ok': True})
        if p == '/agent-default':
            return self.api_agent_default(con, u, company=True, q=q)
        if p == '/brand' and m == 'PUT':
            return self.api_brand_put(con, u)
        if p == '/storage' and m == 'GET':
            du = shutil.disk_usage(DATA)
            fin = con.execute("SELECT COUNT(*) FROM jobs WHERE state IN ('done','failed','cancelled')").fetchone()[0]
            return self.send_json({'ok': True, 'disk_total': du.total, 'disk_free': du.free,
                                   'jobs': dir_bytes(os.path.join(DATA, 'jobs')), 'jobs_finished': fin,
                                   'link_cache': dir_bytes(os.path.join(DATA, 'linkcache')),
                                   'store': dir_bytes(STORE), 'keep_hours': JOB_KEEP_HOURS})
        if p == '/requests' and m == 'GET':
            rows = con.execute('SELECT f.*, u.email FROM feature_requests f LEFT JOIN users u ON u.id=f.user_id '
                               'ORDER BY f.id DESC LIMIT 200').fetchall()
            return self.send_json({'ok': True, 'requests': [dict(r) for r in rows]})
        if p == '/stats' and m == 'GET':
            out = {'ok': True}
            for kind in KINDS:
                r = con.execute('SELECT COUNT(*) n, COALESCE(SUM(size),0) b, MAX(updated_at) t '
                                'FROM files WHERE kind=?', (kind,)).fetchone()
                out[kind] = {'count': r['n'], 'bytes': r['b'], 'updated_at': r['t']}
            out['excel'] = [self.excel_public(r) for r in
                            con.execute("SELECT * FROM excel ORDER BY owner='shared' DESC, owner")]
            out['users'] = con.execute('SELECT COUNT(*) FROM users').fetchone()[0]
            out['audit'] = [dict(r) for r in con.execute(
                'SELECT a.ts, a.action, a.detail, u.email FROM audit a LEFT JOIN users u '
                'ON u.id=a.user_id ORDER BY a.rowid DESC LIMIT 40')]
            usage = shutil.disk_usage(DATA)
            out['disk'] = {'free': usage.free, 'total': usage.total}
            out['shrink'] = {'enabled': bool(AVATAR_MAX_PX and Image is not None),
                             'max_px': AVATAR_MAX_PX}
            return self.send_json(out)
        if p == '/report' and m == 'GET':
            owner = q.get('owner') or 'shared'
            row = con.execute('SELECT * FROM excel WHERE owner=?', (owner,)).fetchone()
            if not row:
                raise ApiError(404, 'Chưa có FILE TỔNG để đối chiếu.')
            res = build_report(os.path.join(STORE, 'excel', f'{owner}.xlsx'), row['sha'])
            res = dict(res)
            res['excel'] = self.excel_public(row)
            return self.send_json(res, status=200 if res.get('ok') else 500)
        if p == '/reindex' and m == 'POST':
            return self.send_json({'ok': True, **reindex()})
        raise ApiError(404, 'Không có API quản trị này.')

    def admin_save_user(self, con, u):
        d = self.read_json()
        uid = d.get('id')
        email = str(d.get('email') or '').strip().lower()
        name = str(d.get('name') or '').strip()[:120]
        role = str(d.get('role') or 'user')
        disabled = 1 if d.get('disabled') else 0
        if role not in ROLES:
            raise ApiError(400, 'Vai trò không hợp lệ.')
        if role == 'super_admin' and u['role'] != 'super_admin':
            raise ApiError(403, 'Chỉ Super Admin cấp được quyền Super Admin.')
        if not re.match(r'^[^@\s]+@[^@\s]+\.[^@\s]+$', email):
            raise ApiError(400, 'Email không hợp lệ.')
        temp = None
        with _write_lock:
            if uid:
                target = con.execute('SELECT * FROM users WHERE id=?', (int(uid),)).fetchone()
                if not target:
                    raise ApiError(404, 'Không có tài khoản này.')
                if target['role'] == 'super_admin' and u['role'] != 'super_admin':
                    raise ApiError(403, 'Không sửa được Super Admin.')
                if target['id'] == u['id'] and (role != u['role'] or disabled):
                    raise ApiError(400, 'Không tự hạ quyền hoặc khoá chính mình.')
                try:
                    con.execute('UPDATE users SET email=?, name=?, role=?, disabled=? WHERE id=?',
                                (email, name, role, disabled, target['id']))
                except sqlite3.IntegrityError:
                    raise ApiError(400, 'Email đã có tài khoản khác dùng.')
                if disabled:
                    con.execute('DELETE FROM sessions WHERE user_id=?', (target['id'],))
                audit(con, u['id'], 'update-user', f'{email} {role}')
                new_id = target['id']
            else:
                temp = new_temp_password()
                try:
                    cur = con.execute(
                        'INSERT INTO users (email, name, role, pass_hash, must_change, created_at) '
                        'VALUES (?,?,?,?,1,?)', (email, name, role, hash_password(temp), now_iso()))
                except sqlite3.IntegrityError:
                    raise ApiError(400, 'Email này đã có tài khoản.')
                new_id = cur.lastrowid
                audit(con, u['id'], 'create-user', f'{email} {role}')
            con.commit()
        row = con.execute('SELECT * FROM users WHERE id=?', (new_id,)).fetchone()
        self.send_json({'ok': True, 'user': user_public(row), 'temp_password': temp})


# ═══════════════════════════ dòng lệnh ═══════════════════════════
def cli_create_admin(email, name=''):
    init_db()
    email = email.strip().lower()
    pw = new_temp_password()
    con = db()
    with _write_lock:
        row = con.execute('SELECT id FROM users WHERE email=?', (email,)).fetchone()
        if row:
            con.execute("UPDATE users SET role='super_admin', pass_hash=?, must_change=1, disabled=0 "
                        'WHERE id=?', (hash_password(pw), row['id']))
        else:
            con.execute('INSERT INTO users (email, name, role, pass_hash, must_change, created_at) '
                        "VALUES (?,?,'super_admin',?,1,?)",
                        (email, name or 'Quản trị', hash_password(pw), now_iso()))
        con.commit()
    con.close()
    print(f'Super Admin: {email}\nMật khẩu tạm (đổi ngay sau khi đăng nhập): {pw}')


def cli_set_password(email):
    init_db()
    pw = new_temp_password()
    con = db()
    with _write_lock:
        cur = con.execute('UPDATE users SET pass_hash=?, must_change=1 WHERE email=?',
                          (hash_password(pw), email.strip().lower()))
        con.execute('DELETE FROM sessions WHERE user_id IN (SELECT id FROM users WHERE email=?)',
                    (email.strip().lower(),))
        con.commit()
    con.close()
    if not cur.rowcount:
        print('Không có tài khoản này.')
        sys.exit(1)
    print(f'Mật khẩu tạm mới cho {email}: {pw}')


def main(argv):
    for stream in (sys.stdout, sys.stderr):      # console Windows không in được tiếng Việt
        try:
            stream.reconfigure(encoding='utf-8', errors='replace')
        except Exception:
            pass
    cmd = argv[1] if len(argv) > 1 else 'serve'
    if cmd == 'reindex':
        res = reindex()
        if len(argv) >= 3:
            res['src_sha_set'] = apply_src_map(argv[2])
        print(json.dumps(res, ensure_ascii=False))
        return
    if cmd == 'create-admin' and len(argv) >= 3:
        cli_create_admin(argv[2], ' '.join(argv[3:]))
        return
    if cmd == 'set-password' and len(argv) >= 3:
        cli_set_password(argv[2])
        return
    if cmd != 'serve':
        print(__doc__)
        sys.exit(2)
    init_db()
    recover_jobs()
    threading.Thread(target=warm_sources, daemon=True, name='warm').start()
    for i in range(JOB_WORKERS):
        threading.Thread(target=job_worker, daemon=True, name=f'job-worker-{i + 1}').start()
    threading.Thread(target=job_janitor, daemon=True, name='job-janitor').start()
    srv = ThreadingHTTPServer((BIND, PORT), Handler)
    srv.daemon_threads = True
    print(f'AutoPPTX store: http://{BIND}:{PORT}  data={DATA}  '
          f'shrink={"on" if AVATAR_MAX_PX and Image else "off"}', flush=True)
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == '__main__':
    main(sys.argv)
