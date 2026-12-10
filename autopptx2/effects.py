"""Đóng dấu ngày/giờ, GPS mini-map, tự chỉnh sáng — không phụ thuộc Tkinter.

Dùng chung preview và export (WYSIWYG). Worker thread chỉ nhận dict cấu hình.
"""
import os
import io
import json
import math
import time
import datetime
import hashlib
import random
import threading
from collections import OrderedDict
from concurrent.futures import ThreadPoolExecutor
from functools import lru_cache

from PIL import Image, ImageDraw, ImageFont, ImageColor, ImageEnhance, ImageOps, ImageStat, ImageFilter

from .constants import CONFIG_DIR
from . import geometry as G
from . import fonts as FN

OSM_ZOOM = 16
OSM_TILE_URL = "https://tile.openstreetmap.org/{z}/{x}/{y}.png"
# Một số mạng VN chặn *.openstreetmap.org — dự phòng bằng mirror cùng dữ liệu OSM.
OSM_TILE_URLS = (
    OSM_TILE_URL,
    "https://a.tile.openstreetmap.fr/osmfr/{z}/{x}/{y}.png",
    "https://b.tile.openstreetmap.fr/osmfr/{z}/{x}/{y}.png",
    "https://c.tile.openstreetmap.fr/osmfr/{z}/{x}/{y}.png",
)
_TILE_SKIP_AFTER = 3
MAP_CACHE_DIR = os.path.join(CONFIG_DIR, "map_cache")
V1_MAP_CACHE = os.path.join(os.path.expanduser("~"), ".autopptx_studio", "map_cache")
GEO_CACHE_PATH = os.path.join(CONFIG_DIR, "geocode_cache.json")
OSM_UA = "AutoPPTXStudio/2.0 (desktop; sales report)"

DEFAULT_FX = {
    'use_timestamp': False,        # mặc định KHÔNG đóng ngày giờ / địa chỉ — người dùng tự bật khi cần
    'font_scale': 3.5,
    'text_color': '#FF9900',
    'position': 'bottom_right',
    'add_background': True,
    'bg_opacity': 100,
    'location_text': '',
    'location_mode': 'gps',   # gps | auto | excel | manual
    'simulate_no_gps': False,
    'simulate_all': False,
    'location_list': '',
    'location_address': '',
    'stamp_location': False,
    'stamp_address': False,   # in ĐỊA CHỈ ĐIỂM theo FILE TỔNG, chỉ địa chỉ, không kèm nhãn (không phải nơi chụp theo GPS)
    'display_mode': 'Ngày + Giờ',
    'date_format': 'DD/MM/YYYY',
    'time_format': '24h',
    'use_exif': True,
    'show_gps': False,
    'line_spacing': 1.2,
    'letter_spacing': 0,
    'fix_date': False,
    'fix_date_val': '',
    'fix_time': False,
    'fix_time_val': '',
    'random_no_exif': False,
    'random_date': False,
    'random_date_from': '',
    'random_date_to': '',
    'random_time_from': '09:00',
    'random_time_to': '17:00',
    'logo_enable': False,
    'logo_path': '',
    'logo_size_pct': 8,
    'logo_opacity': 50,
    'logo_position': 'bottom_right',
    'stamp_margin_pct': 3.5,
    # position = 'custom' (kéo chữ dấu trên web): vị trí theo % khoảng trống — 0 = sát trái / trên, 100 = sát phải / dưới
    'stamp_x': 100.0,
    'stamp_y': 100.0,
    'minimap': False,
    'minimap_opacity': 85,
    'auto_enhance': False,
    'quality_check': False,
    'dashboard': True,
    'watermark': '',
    'shadow': False,
}

_gps_cache = {}
_gps_lock = threading.Lock()
_tile_fail = {}
_geo_fail = {}
_geo_last_net = 0.0
_geo_mem = {}
_geo_disk = None
_geo_disk_mtime = None
_geo_lock = threading.Lock()
_geo_net_mutex = threading.Lock()   # nhịp gọi dịch vụ địa chỉ (1 lần/giây) cho mọi luồng
_geo_inflight = {}                  # ô ~110 m đang được tra → luồng khác chờ, không gọi trùng
_geo_none = {}                      # ô đã tra mà không ra địa chỉ → thời điểm; không gọi lại trong 30 phút
GEO_NONE_TTL = 1800
GEO_CELL = 3                        # làm tròn 3 chữ số (~110 m): ảnh cùng một điểm chỉ tra địa chỉ 1 lần
_font_tls = threading.local()       # font riêng từng luồng (FreeType không an toàn khi dùng chung)
_minimap_cache = OrderedDict()
_minimap_lock = threading.Lock()
_MINIMAP_MAX = 40
_preview_cache = OrderedDict()
_preview_lock = threading.Lock()
_PREVIEW_MAX = 48
_preview_epoch = {}
_preview_inflight = set()
_preview_waiters = {}
_preview_ready = []
_preview_ui = None
_preview_pump_job = None
_preview_pool = ThreadPoolExecutor(max_workers=2, thread_name_prefix='fxprev')
_exif_dt_cache = OrderedDict()
_exif_lock = threading.Lock()
_EXIF_DT_MAX = 4000


def needed(fx):
    """Có cần bake PNG (không chèn file gốc) không."""
    if not fx:
        return False
    return bool(stamps_text(fx) or fx.get('minimap') or fx.get('auto_enhance')
                or fx.get('watermark') or fx.get('shadow') or fx.get('logo_enable'))


def stamps_text(fx):
    """Có dòng chữ nào in lên ảnh: ngày giờ, toạ độ GPS hoặc địa điểm."""
    fx = fx or {}
    return bool(fx.get('use_timestamp') or fx.get('show_gps') or fx.get('stamp_location')
                or fx.get('stamp_address'))


def stamp_custom_xy(fx):
    """Vị trí chữ dấu tự đặt: position = 'custom' + stamp_x / stamp_y (%) → (fx, fy) trong 0..1, không thì None."""
    fx = fx or {}
    if fx.get('position') != 'custom':
        return None
    out = []
    for k in ('stamp_x', 'stamp_y'):
        try:
            out.append(min(1.0, max(0.0, float(fx.get(k, 100)) / 100.0)))
        except Exception:
            out.append(1.0)
    return tuple(out)


def point_address_lines(fx):
    """Địa chỉ của ĐIỂM lấy từ FILE TỔNG (Address · Quận), chỉ in địa chỉ, không kèm nhãn.
    Điểm không có trong FILE TỔNG → không in gì."""
    fx = fx or {}
    if not fx.get('stamp_address'):
        return []
    bits = [b for b in location_stamp_lines(fx.get('location_excel')) if b.casefold() != 'việt nam']
    if not bits:
        return []
    return bits[:3]


# ════════════════════════════════════════════════════════════
#  Font
# ════════════════════════════════════════════════════════════
def _font(size):
    size = max(6, int(size))
    cache = getattr(_font_tls, 'c', None)
    if cache is None:
        cache = _font_tls.c = {}
    f = cache.get(size)
    if f is None:
        if len(cache) > 48:
            cache.clear()
        f = cache[size] = _font_load(size)
    return f


def _font_load(size):
    fp, idx = FN.fallback_font_file()
    if fp:
        try:
            return ImageFont.truetype(fp, size, index=idx)
        except Exception:
            return FN.pil_font(fp, size, idx)
    win = os.path.join(os.environ.get('WINDIR', r'C:\Windows'), 'Fonts')
    for fp in (os.path.join(win, 'arial.ttf'), os.path.join(win, 'segoeui.ttf'),
               os.path.join(win, 'tahoma.ttf'), 'arial.ttf', 'DejaVuSans.ttf'):
        try:
            return ImageFont.truetype(fp, size)
        except Exception:
            continue
    return ImageFont.load_default()


# ════════════════════════════════════════════════════════════
#  GPS
# ════════════════════════════════════════════════════════════
def extract_gps(path):
    """(lat, lon) float có dấu, hoặc None."""
    try:
        with Image.open(path) as im:
            exif = im.getexif()
        if not exif:
            return None
        gps_ifd = exif.get_ifd(34853) if hasattr(exif, 'get_ifd') else exif.get(34853)
        if not gps_ifd:
            return None

        def to_deg(v):
            return float(v[0]) + float(v[1]) / 60.0 + float(v[2]) / 3600.0

        lat, lat_ref = gps_ifd.get(2), gps_ifd.get(1)
        lon, lon_ref = gps_ifd.get(4), gps_ifd.get(3)
        if not (lat and lon and lat_ref and lon_ref):
            return None
        lat_d, lon_d = to_deg(lat), to_deg(lon)
        if str(lat_ref).upper().startswith('S'):
            lat_d = -lat_d
        if str(lon_ref).upper().startswith('W'):
            lon_d = -lon_d
        return (lat_d, lon_d)
    except Exception:
        return None


def gps_cached(path):
    with _gps_lock:
        if path in _gps_cache:
            return _gps_cache[path]
    g = extract_gps(path)
    with _gps_lock:
        if len(_gps_cache) > 500:
            _gps_cache.clear()
        _gps_cache[path] = g
    return g


def gps_text(path, fx=None, allow_net=True):
    g = resolve_gps(path, fx, allow_net=allow_net)
    if not g:
        return ''
    lat, lon = g
    return "GPS: {} {:.4f}°, {} {:.4f}°".format(
        'N' if lat >= 0 else 'S', abs(lat),
        'E' if lon >= 0 else 'W', abs(lon))


def _geo_key(lat, lon):
    return f"{round(float(lat), 4):.4f},{round(float(lon), 4):.4f}"


def _cell_key(lat, lon):
    return f"c{GEO_CELL}:{round(float(lat), GEO_CELL):.{GEO_CELL}f},{round(float(lon), GEO_CELL):.{GEO_CELL}f}"


def _load_geo_disk():
    global _geo_disk, _geo_disk_mtime
    if _geo_disk is not None:
        return _geo_disk
    try:
        _geo_disk_mtime = os.path.getmtime(GEO_CACHE_PATH)
        with open(GEO_CACHE_PATH, "r", encoding="utf-8") as f:
            _geo_disk = json.load(f) or {}
    except Exception:
        _geo_disk = {}
    return _geo_disk


def _reload_geo_disk():
    """Tiến trình khác (máy chủ tra sẵn) vừa ghi thêm → nạp phần mới vào bộ nhớ."""
    global _geo_disk_mtime
    try:
        m = os.path.getmtime(GEO_CACHE_PATH)
    except OSError:
        return
    if m == _geo_disk_mtime:
        return
    try:
        with open(GEO_CACHE_PATH, "r", encoding="utf-8") as f:
            other = json.load(f) or {}
        data = _load_geo_disk()
        for k, v in other.items():
            data.setdefault(k, v)
        _geo_disk_mtime = m
    except Exception:
        pass


def _save_geo_disk():
    """Ghi bộ nhớ địa chỉ: gộp với bản trên đĩa (tiến trình khác có thể vừa ghi), thay file nguyên khối."""
    global _geo_disk_mtime
    try:
        os.makedirs(CONFIG_DIR, exist_ok=True)
        data = _load_geo_disk()
        try:
            with open(GEO_CACHE_PATH, "r", encoding="utf-8") as f:
                for k, v in (json.load(f) or {}).items():
                    data.setdefault(k, v)
        except Exception:
            pass
        if len(data) > 8000:
            for old in list(data)[:1500]:
                data.pop(old, None)
        tmp = f"{GEO_CACHE_PATH}.{os.getpid()}.{threading.get_ident()}.tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False)
        os.replace(tmp, GEO_CACHE_PATH)
        _geo_disk_mtime = os.path.getmtime(GEO_CACHE_PATH)
    except Exception:
        pass


def _fmt_nominatim(addr):
    """Địa chỉ theo cấp: đường / khu → phường → quận → tỉnh (mỗi cấp 1 dòng)."""
    if not isinstance(addr, dict):
        return ""
    parts = []
    for k in ('road', 'pedestrian', 'residential', 'neighbourhood', 'quarter',
              'suburb', 'village', 'town', 'city_district', 'district',
              'county', 'city', 'state'):
        v = str(addr.get(k) or '').strip()
        if v and v not in parts and v.lower() not in ('vietnam', 'việt nam'):
            parts.append(v)
        if len(parts) >= 4:
            break
    return '\n'.join(parts)


def _fmt_photon(props):
    """Cùng thứ tự cấp như Nominatim: đường → khu → phường/quận → tỉnh."""
    if not isinstance(props, dict):
        return ""
    street = props.get('street')
    if not street and props.get('osm_key') == 'highway':
        street = props.get('name')
    parts = []
    for v in (street, props.get('locality'), props.get('district'),
              props.get('city'), props.get('county'), props.get('state')):
        v = str(v or '').strip()
        if v and v not in parts and v.lower() not in ('vietnam', 'việt nam'):
            parts.append(v)
        if len(parts) >= 4:
            break
    return '\n'.join(parts)


def _geo_pace():
    """Giữ nhịp ≥1,05 giây giữa hai lần gọi — cho mọi luồng và (trên Linux) mọi tiến trình cùng máy."""
    global _geo_last_net
    with _geo_net_mutex:
        wait = 1.05 - (time.time() - _geo_last_net)
        try:
            import fcntl
            os.makedirs(CONFIG_DIR, exist_ok=True)
            with open(os.path.join(CONFIG_DIR, 'geo_rate.lock'), 'a+') as lf:
                fcntl.flock(lf, fcntl.LOCK_EX)
                try:
                    lf.seek(0)
                    raw = lf.read().strip()
                    last = float(raw) if raw else 0.0
                    wait = max(wait, 1.05 - (time.time() - last))
                    if wait > 0:
                        time.sleep(min(wait, 1.2))
                    lf.seek(0)
                    lf.truncate()
                    lf.write(repr(time.time()))
                    lf.flush()
                finally:
                    fcntl.flock(lf, fcntl.LOCK_UN)
        except ImportError:                     # Windows: chỉ giữ nhịp trong tiến trình này
            if wait > 0:
                time.sleep(min(wait, 1.2))
        except OSError:
            if wait > 0:
                time.sleep(min(wait, 1.2))
        _geo_last_net = time.time()


def _geo_json(source, url):
    """GET JSON, giãn 1 giây/lần (chính sách OSM). Lỗi mạng → bỏ nguồn đó 60 giây."""
    if time.time() - _geo_fail.get(source, 0.0) < 60:
        return None
    _geo_pace()
    try:
        import urllib.request
        req = urllib.request.Request(url, headers={'User-Agent': OSM_UA})
        with urllib.request.urlopen(req, timeout=8) as resp:
            return json.loads(resp.read().decode('utf-8', errors='replace') or 'null')
    except Exception:
        _geo_fail[source] = time.time()
        return None


def _nominatim_reverse(lat, lon):
    import urllib.parse
    q = urllib.parse.urlencode({
        'lat': f'{lat:.6f}', 'lon': f'{lon:.6f}',
        'format': 'jsonv2', 'zoom': '18', 'addressdetails': '1',
        'accept-language': 'vi',
    })
    data = _geo_json('nominatim', 'https://nominatim.openstreetmap.org/reverse?' + q)
    if not isinstance(data, dict):
        return ""
    name = _fmt_nominatim(data.get('address') or {})
    if not name:
        bits = str(data.get('name') or data.get('display_name') or '').split(',')
        name = '\n'.join(p.strip() for p in bits[:4] if p.strip())
    return name[:200]


def _photon_reverse(lat, lon):
    import urllib.parse
    q = urllib.parse.urlencode({'lat': f'{lat:.6f}', 'lon': f'{lon:.6f}', 'limit': '1'})
    data = _geo_json('photon', 'https://photon.komoot.io/reverse?' + q)
    feats = data.get('features') if isinstance(data, dict) else None
    if not feats:
        return ""
    return _fmt_photon(feats[0].get('properties'))[:200]


def _reverse_geocode(lat, lon):
    return _nominatim_reverse(lat, lon) or _photon_reverse(lat, lon)


def parse_address_list(text):
    """Mỗi dòng một địa chỉ. Bỏ dòng trống và gạch đầu dòng."""
    out, seen = [], set()
    for raw in str(text or '').replace('\r\n', '\n').split('\n'):
        line = raw.strip().lstrip('•-–—').strip()
        if not line:
            continue
        key = ' '.join(line.casefold().split())
        if key in seen:
            continue
        seen.add(key)
        out.append(line)
    return out


def simulated_address(path, fx):
    """Địa chỉ giả lập khi ảnh không GPS: 1 dòng list → dùng chung; nhiều dòng + Excel điểm → địa chỉ điểm."""
    fx = fx or {}
    pool = parse_address_list(fx.get('location_list'))
    if len(pool) == 1:
        return pool[0]
    addr = str(fx.get('location_address') or '').strip()
    if addr:
        return addr
    if pool:
        seed = int(hashlib.md5(str(path or '').encode('utf-8', 'replace')).hexdigest()[:8], 16)
        return pool[seed % len(pool)]
    return str(fx.get('location_excel') or '').strip()


def _fwd_key(addr):
    return 'fwd:' + ' '.join(str(addr or '').casefold().split())


def _nominatim_search(addr):
    import urllib.parse
    q = urllib.parse.urlencode({
        'q': addr, 'format': 'jsonv2', 'limit': '1',
        'countrycodes': 'vn', 'accept-language': 'vi',
    })
    data = _geo_json('nominatim', 'https://nominatim.openstreetmap.org/search?' + q)
    if not isinstance(data, list) or not data:
        return None
    try:
        return (float(data[0]['lat']), float(data[0]['lon']))
    except Exception:
        return None


def _photon_search(addr):
    import urllib.parse
    q = urllib.parse.urlencode({'q': addr, 'limit': '1', 'bbox': '102.1,8.1,109.6,23.4'})
    data = _geo_json('photon', 'https://photon.komoot.io/api/?' + q)
    feats = data.get('features') if isinstance(data, dict) else None
    if not feats:
        return None
    try:
        lon, lat = feats[0]['geometry']['coordinates'][:2]
        return (float(lat), float(lon))
    except Exception:
        return None


def _search_geocode(addr):
    return _nominatim_search(addr) or _photon_search(addr)


def geocode_address(addr, allow_net=True):
    """(lat, lon) từ địa chỉ list/Excel. Cache theo chuỗi đã chuẩn hoá."""
    addr = str(addr or '').strip()
    if not addr:
        return None
    key = _fwd_key(addr)
    with _geo_lock:
        hit = _geo_mem.get(key)
        if isinstance(hit, (list, tuple)) and len(hit) == 2:
            return (float(hit[0]), float(hit[1]))
        disk = _load_geo_disk()
        hit = disk.get(key)
        if isinstance(hit, (list, tuple)) and len(hit) == 2:
            _geo_mem[key] = hit
            return (float(hit[0]), float(hit[1]))
    if not allow_net:
        return None
    found = _search_geocode(addr)
    if found:
        with _geo_lock:
            _geo_mem[key] = found
            _load_geo_disk()[key] = found
            _save_geo_disk()
    return found


def wants_simulated_address(path, fx):
    """Bật list cho toàn ảnh, hoặc chỉ ảnh không GPS."""
    fx = fx or {}
    if fx.get('simulate_all'):
        return True
    return bool(fx.get('simulate_no_gps') and not gps_cached(path))


def resolve_gps(path, fx=None, allow_net=True):
    """Toạ độ EXIF, hoặc geocode địa chỉ giả lập khi bật công tắc."""
    if wants_simulated_address(path, fx):
        addr = simulated_address(path, fx)
        found = geocode_address(addr, allow_net=allow_net) if addr else None
        if found:
            return found
        if (fx or {}).get('simulate_all'):
            return gps_cached(path)
        return None
    return gps_cached(path)


def place_name_from_gps(path, allow_net=True):
    """Tên đường/khu vực từ EXIF GPS. Cache theo toạ độ ~11 m."""
    g = gps_cached(path)
    if not g:
        return ""
    return place_name_from_coords(g[0], g[1], allow_net=allow_net)


def _geo_hit(key):
    """(gọi khi giữ _geo_lock) địa chỉ đã nhớ của một khoá, hoặc None."""
    if key in _geo_mem:
        return _geo_mem[key]
    hit = _load_geo_disk().get(key)
    if isinstance(hit, str) and hit:
        _geo_mem[key] = hit
        return hit
    return None


def place_name_from_coords(lat, lon, allow_net=True):
    """Tên đường/khu vực từ toạ độ. Nhớ theo điểm (~11 m) và theo ô ~110 m: các ảnh chụp cùng một điểm
    (lệch vài chục mét do GPS) dùng chung một lần tra — đỡ phải chờ dịch vụ 1 lần/giây cho từng ảnh."""
    g = (float(lat), float(lon))
    key, cell = _geo_key(g[0], g[1]), _cell_key(g[0], g[1])
    with _geo_lock:
        hit = _geo_hit(key) or _geo_hit(cell)
        if hit:
            return hit
    if not allow_net:
        return ""
    with _geo_lock:
        if time.time() - _geo_none.get(cell, 0) < GEO_NONE_TTL:
            return ""
        lk = _geo_inflight.setdefault(cell, threading.Lock())
    with lk:                                   # luồng khác đang tra đúng ô này → chờ dùng chung kết quả
        with _geo_lock:
            _reload_geo_disk()
            hit = _geo_hit(key) or _geo_hit(cell)
            if hit:
                return hit
            if time.time() - _geo_none.get(cell, 0) < GEO_NONE_TTL:
                return ""
        t_call = time.time()
        name = _reverse_geocode(g[0], g[1])
        # Không ra địa chỉ: nhớ «không có» — trừ khi cả hai dịch vụ đều lỗi mạng (lúc đó lần sau thử lại).
        net_down = all(_geo_fail.get(src, 0.0) >= t_call for src in ('nominatim', 'photon'))
        if not name and not net_down:
            with _geo_lock:
                _geo_none[cell] = time.time()
        if name:
            with _geo_lock:
                _geo_mem[key] = _geo_mem[cell] = name
                disk = _load_geo_disk()
                disk[key] = name
                disk[cell] = name
                _save_geo_disk()
    with _geo_lock:
        _geo_inflight.pop(cell, None)
    return name


def exif_coord_text(path):
    """Toạ độ EXIF gọn, hoặc '' nếu ảnh không có GPS."""
    g = gps_cached(path)
    if not g:
        return ''
    lat, lon = g
    return "{:.5f}°{}, {:.5f}°{}".format(
        abs(lat), 'N' if lat >= 0 else 'S',
        abs(lon), 'E' if lon >= 0 else 'W')


def location_from_exif(path, allow_net=True):
    """Tên đường từ toạ độ EXIF; chưa có cache / offline → in lat/lon."""
    return place_name_from_gps(path, allow_net=allow_net) or exif_coord_text(path)


def location_stamp_lines(text):
    """Tách địa điểm thành từng cấp, trên xuống — không dàn 1 hàng."""
    raw = str(text or '').strip()
    if not raw:
        return []
    seps = ('\n', ' · ', ' • ', ' | ', ' / ')
    bits = None
    for sep in seps:
        if sep in raw:
            bits = [p.strip(' ·•,;') for p in raw.split(sep) if p.strip(' ·•,;')]
            break
    if bits is None:
        if raw.count(',') >= 2:
            bits = [p.strip() for p in raw.split(',') if p.strip()]
        else:
            bits = [raw]
    skip = set()
    out, seen = [], set()
    for b in bits:
        key = b.lower()
        if not b or key in skip or key in seen:
            continue
        seen.add(key)
        out.append(b)
        if len(out) >= 6:
            break
    return out


def resolve_location(path, fx, allow_net=True):
    """Dòng địa điểm đóng dấu. Mặc định: toạ độ EXIF trên từng ảnh."""
    fx = fx or {}
    mode = str(fx.get('location_mode') or 'gps').strip().lower()
    excel = str(fx.get('location_excel') or '').strip()
    manual = str(fx.get('location_text') or '').strip()
    if mode == 'manual':
        return manual
    if wants_simulated_address(path, fx):
        fake = simulated_address(path, fx)
        if fake:
            return fake
    if mode == 'excel':
        return excel or location_from_exif(path, allow_net=allow_net) or manual
    exif_loc = location_from_exif(path, allow_net=allow_net)
    if mode == 'auto':
        return excel or exif_loc or manual
    return exif_loc or manual


def prefetch_geocode(paths, fx=None):
    """Nominatim nền — 1 ảnh/giây, bỏ qua nếu đã có cache."""
    got = False
    for p in paths or []:
        if place_name_from_gps(p, allow_net=True):
            got = True
        if wants_simulated_address(p, fx):
            addr = simulated_address(p, fx)
            if addr and geocode_address(addr, allow_net=True):
                got = True
    return got


def _exif_datetime(path):
    try:
        mt = os.path.getmtime(path)
    except Exception:
        mt = 0
    key = (str(path), mt)
    with _exif_lock:
        if key in _exif_dt_cache:
            _exif_dt_cache.move_to_end(key)
            return _exif_dt_cache[key]
    val = None
    try:
        with Image.open(path) as im:
            exif = im.getexif()
        if exif:
            try:
                sub = exif.get_ifd(0x8769) or {}        # Exif IFD: DateTimeOriginal / DateTimeDigitized nằm ở đây
            except Exception:
                sub = {}
            for src, tag in ((sub, 36867), (sub, 36868), (exif, 36867), (exif, 306)):
                if tag not in src:
                    continue
                try:
                    val = datetime.datetime.strptime(str(src.get(tag)).strip()[:19], "%Y:%m:%d %H:%M:%S")
                    break
                except Exception:
                    continue
    except Exception:
        val = None
    with _exif_lock:
        _exif_dt_cache[key] = val
        while len(_exif_dt_cache) > _EXIF_DT_MAX:
            _exif_dt_cache.popitem(last=False)
    return val


def has_exif_datetime(path):
    return _exif_datetime(path) is not None


def peek_exif_datetime(path):
    """(đã_biết, có_ngày) chỉ từ cache — KHÔNG mở file, an toàn trên luồng UI.

    Mở file lần đầu có thể rất chậm: Defender quét từng ảnh vừa chép vào máy
    (đo được ~16 ms/ảnh, 320 ảnh = hơn 5 giây đơ). Luồng UI chỉ gọi hàm này,
    phần đọc thật để luồng nền làm qua has_exif_datetime().
    """
    try:
        mt = os.path.getmtime(path)
    except Exception:
        mt = 0
    key = (str(path), mt)
    with _exif_lock:
        if key in _exif_dt_cache:
            return True, _exif_dt_cache[key] is not None
    return False, False


def _parse_hm(text, default_h=9, default_m=0):
    """'HH:MM' → (hour, minute)."""
    s = str(text or '').strip()
    for fmt in ('%H:%M', '%H:%M:%S'):
        try:
            t = datetime.datetime.strptime(s, fmt)
            return t.hour, t.minute
        except Exception:
            continue
    return default_h, default_m


def _parse_dmy(text):
    s = str(text or '').strip()
    for fmt in ('%d/%m/%Y', '%Y-%m-%d', '%d-%m-%Y'):
        try:
            return datetime.datetime.strptime(s, fmt).date()
        except Exception:
            continue
    return None


def _random_dt(path, fx):
    """Ngày/giờ ngẫu nhiên ổn định theo đường dẫn ảnh (cùng file → cùng kết quả)."""
    seed = int(hashlib.md5(str(path or '').encode('utf-8', 'replace')).hexdigest()[:8], 16)
    rng = random.Random(seed)

    if fx.get('random_date'):
        d0 = _parse_dmy(fx.get('random_date_from'))
        d1 = _parse_dmy(fx.get('random_date_to'))
        if d0 and d1:
            if d1 < d0:
                d0, d1 = d1, d0
            days = max(0, (d1 - d0).days)
            picked = d0 + datetime.timedelta(days=rng.randint(0, days))
            year, month, day = picked.year, picked.month, picked.day
        else:
            dt = datetime.datetime.now()
            year, month, day = dt.year, dt.month, dt.day
    elif fx.get('fix_date') and fx.get('fix_date_val'):
        try:
            d = datetime.datetime.strptime(fx['fix_date_val'], '%d/%m/%Y')
            year, month, day = d.year, d.month, d.day
        except Exception:
            dt = datetime.datetime.now()
            year, month, day = dt.year, dt.month, dt.day
    else:
        try:
            dt = datetime.datetime.fromtimestamp(os.path.getmtime(path))
        except Exception:
            dt = datetime.datetime.now()
        year, month, day = dt.year, dt.month, dt.day

    h0, m0 = _parse_hm(fx.get('random_time_from'), 9, 0)
    h1, m1 = _parse_hm(fx.get('random_time_to'), 17, 0)
    start = h0 * 60 + m0
    end = h1 * 60 + m1
    if end <= start:
        end = start + 60
    picked = rng.randint(start, end)
    hour, minute = picked // 60, picked % 60
    second = rng.randint(0, 59)
    try:
        return datetime.datetime(year, month, day, hour, minute, second)
    except Exception:
        return datetime.datetime.now().replace(hour=hour, minute=minute, second=second)


# ════════════════════════════════════════════════════════════
#  Mini-map OSM
# ════════════════════════════════════════════════════════════
def _tile_disk(z, x, y):
    name = f"{z}_{x}_{y}.png"
    for d in (MAP_CACHE_DIR, V1_MAP_CACHE):
        fp = os.path.join(d, name)
        if os.path.exists(fp):
            return fp
    return os.path.join(MAP_CACHE_DIR, name)


def _fetch_osm_tile(z, x, y, allow_net=True):
    x = x % (2 ** z)
    if y < 0 or y >= 2 ** z:
        return None
    fp = _tile_disk(z, x, y)
    if os.path.exists(fp):
        try:
            return Image.open(fp).convert("RGB")
        except Exception:
            pass
    if not allow_net:
        return None
    import urllib.request
    for url in OSM_TILE_URLS:
        n_fail, last = _tile_fail.get(url, (0, 0.0))
        if n_fail >= _TILE_SKIP_AFTER and time.time() - last < 60:
            continue
        try:
            req = urllib.request.Request(
                url.format(z=z, x=x, y=y), headers={"User-Agent": OSM_UA})
            with urllib.request.urlopen(req, timeout=6) as resp:
                data = resp.read()
            tile = Image.open(io.BytesIO(data)).convert("RGB")
        except Exception:
            _tile_fail[url] = (n_fail + 1, time.time())
            continue
        _tile_fail.pop(url, None)
        try:
            os.makedirs(MAP_CACHE_DIR, exist_ok=True)
            with open(os.path.join(MAP_CACHE_DIR, f"{z}_{x}_{y}.png"), "wb") as f:
                f.write(data)
        except Exception:
            pass
        return tile
    return None


def _render_real_map(lat, lon, W, H, zoom=OSM_ZOOM, allow_net=True):
    """(ảnh ghép tile hoặc None, đủ hết tile chưa)."""
    TS, n = 256, 2 ** zoom
    lat_r = math.radians(max(-85.05, min(85.05, lat)))
    xt = (lon + 180.0) / 360.0 * n
    yt = (1.0 - math.asinh(math.tan(lat_r)) / math.pi) / 2.0 * n
    cx_px, cy_px = xt * TS, yt * TS
    x0, y0 = int(cx_px - W / 2), int(cy_px - H / 2)
    canvas = Image.new("RGB", (W, H), (222, 228, 233))
    got = False
    complete = True
    for tx in range(x0 // TS, (x0 + W) // TS + 1):
        for ty in range(y0 // TS, (y0 + H) // TS + 1):
            tile = _fetch_osm_tile(zoom, tx, ty, allow_net=allow_net)
            if tile is None:
                complete = False
                continue
            got = True
            canvas.paste(tile, (tx * TS - x0, ty * TS - y0))
    return (canvas if got else None), complete


def _fallback_map(lat, lon, W, H):
    base = Image.new("RGB", (W, H), (0, 0, 0))
    d = ImageDraw.Draw(base)
    top_c, bot_c = (198, 226, 252), (56, 118, 180)
    for y in range(H):
        t = y / max(1, H - 1)
        d.line([(0, y), (W, y)],
               fill=tuple(int(top_c[i] + (bot_c[i] - top_c[i]) * t) for i in range(3)))
    step = max(12, W // 8)
    for gx in range(0, W, step):
        d.line([(gx, 0), (gx, H)], fill=(172, 206, 238), width=1)
    for gy in range(0, H, step):
        d.line([(0, gy), (W, gy)], fill=(172, 206, 238), width=1)
    cx, cy = W // 2, int(H * 0.40)
    r = max(5, H // 9)
    d.ellipse([cx - r, cy - r, cx + r, cy + r], fill=(220, 38, 38),
              outline=(255, 255, 255), width=max(1, r // 4))
    return _finish_map(base.convert("RGBA"), lat, lon, W, H)


def _finish_map(base_rgba, lat, lon, W, H):
    d2 = ImageDraw.Draw(base_rgba)
    bar_h = max(12, int(H * 0.18))
    bar = Image.new("RGBA", (W, bar_h), (0, 0, 0, 150))
    base_rgba.alpha_composite(bar, (0, H - bar_h))
    font = _font(max(8, int(bar_h * 0.55)))
    txt = "{:.5f}°{}, {:.5f}°{}".format(abs(lat), 'N' if lat >= 0 else 'S',
                                        abs(lon), 'E' if lon >= 0 else 'W')
    tb = d2.textbbox((0, 0), txt, font=font)
    d2.text(((W - (tb[2] - tb[0])) // 2,
             H - bar_h + (bar_h - (tb[3] - tb[1])) // 2 - tb[1]),
            txt, font=font, fill=(255, 255, 255, 255))
    out = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    rad = max(6, H // 10)
    mask = Image.new("L", (W, H), 0)
    ImageDraw.Draw(mask).rounded_rectangle([0, 0, W - 1, H - 1], radius=rad, fill=255)
    out.paste(base_rgba, (0, 0), mask)
    ImageDraw.Draw(out).rounded_rectangle([0, 0, W - 1, H - 1], radius=rad,
                                          outline=(255, 255, 255, 235),
                                          width=max(2, H // 50))
    return out


def compose_minimap(lat, lon, W, H, allow_net=True):
    key = (round(lat, 5), round(lon, 5), W, H)
    with _minimap_lock:
        m = _minimap_cache.get(key)
        if m is not None:
            _minimap_cache.move_to_end(key)
            return m
    RW, RH = 512, 384
    base, complete = _render_real_map(lat, lon, RW, RH, allow_net=allow_net)
    if base is None:
        return _fallback_map(lat, lon, W, H)
    d = ImageDraw.Draw(base)
    cx, cy = RW // 2, RH // 2
    r = max(10, RH // 11)
    d.ellipse([cx - r, cy - int(r * 2.2), cx + r, cy - int(r * 0.2)],
              fill=(220, 38, 38), outline=(255, 255, 255), width=3)
    d.polygon([(cx, cy), (cx - int(r * 0.7), cy - r // 2),
               (cx + int(r * 0.7), cy - r // 2)], fill=(220, 38, 38))
    scaled = base.convert("RGBA").resize((W, H), Image.Resampling.LANCZOS)
    m = _finish_map(scaled, lat, lon, W, H)
    if not complete:
        return m
    with _minimap_lock:
        _minimap_cache[key] = m
        while len(_minimap_cache) > _MINIMAP_MAX:
            _minimap_cache.popitem(last=False)
    return m


def stamp_minimap(img, lat, lon, ts_pos="bottom_right", opacity=85, allow_net=True):
    if img.mode != "RGBA":
        img = img.convert("RGBA")
    w, h = img.size
    map_h = max(48, int(h * 0.20))
    map_w = int(map_h * 4 / 3)
    m = compose_minimap(lat, lon, map_w, map_h, allow_net=allow_net).copy()
    opacity = max(10, min(100, int(opacity)))
    if opacity < 100:
        a = m.split()[-1].point(lambda p: int(p * opacity / 100))
        m.putalpha(a)
    margin = int(h * 0.02)
    if "bottom" in ts_pos and "left" in ts_pos:
        x = w - map_w - margin
    else:
        x = margin
    y = h - map_h - margin
    overlay = Image.new("RGBA", img.size, (0, 0, 0, 0))
    overlay.paste(m, (x, y), m)
    return Image.alpha_composite(img, overlay)


# ════════════════════════════════════════════════════════════
#  Timestamp
# ════════════════════════════════════════════════════════════
def _dt_from(path, fx):
    if fx.get('no_exif_blank'):
        # Trên máy chủ giờ của file là giờ TẢI LÊN, không phải giờ chụp: ảnh không có ngày chụp trong EXIF thì
        # KHÔNG in ngày giờ (trả None) thay vì in giờ sai. Có EXIF thì luôn dùng EXIF.
        if not _exif_datetime(path):
            return None
        fx = {**fx, 'use_exif': True}
    has_exif = bool(fx.get('use_exif') and _exif_datetime(path))
    if fx.get('random_no_exif') and not has_exif:
        if not (fx.get('fix_time') and fx.get('fix_time_val')):
            return _random_dt(path, fx)

    try:
        dt = datetime.datetime.fromtimestamp(os.path.getmtime(path))
    except Exception:
        dt = datetime.datetime.now()
    if has_exif:
        dt = _exif_datetime(path)
    day, month, year = dt.day, dt.month, dt.year
    hour, minute, second = dt.hour, dt.minute, dt.second
    if fx.get('fix_date') and fx.get('fix_date_val'):
        try:
            d = datetime.datetime.strptime(fx['fix_date_val'], "%d/%m/%Y")
            day, month, year = d.day, d.month, d.year
        except Exception:
            pass
    if fx.get('fix_time') and fx.get('fix_time_val'):
        try:
            t = datetime.datetime.strptime(fx['fix_time_val'], "%H:%M")
            hour, minute, second = t.hour, t.minute, 0
        except Exception:
            pass
    try:
        return datetime.datetime(year, month, day, hour, minute, second)
    except Exception:
        return dt


def render_timestamp(img, path, fx, allow_net=True):
    orig = img.copy().convert("RGBA")
    w, h = orig.size
    gps_line = gps_text(path, fx, allow_net=allow_net) if fx.get('show_gps') else ''
    loc = resolve_location(path, fx, allow_net=allow_net) if fx.get('stamp_location') else ''
    if gps_line and loc and loc == exif_coord_text(path):
        loc = ''
    # địa chỉ điểm theo FILE TỔNG: ảnh đã in được nơi chụp thật (GPS) thì thôi, chỉ bù cho ảnh không có GPS
    addr = [] if loc else point_address_lines(fx)
    txt_date = ''
    dt = None
    if fx.get('use_timestamp', True):
        dt = _dt_from(path, fx)
    if dt is not None:
        date_map = {"DD/MM/YYYY": "%d/%m/%Y", "MM/DD/YYYY": "%m/%d/%Y",
                    "YYYY-MM-DD": "%Y-%m-%d", "YYYY/MM/DD": "%Y/%m/%d"}
        date_fmt = date_map.get(fx.get('date_format', 'DD/MM/YYYY'), "%d/%m/%Y")
        tf = fx.get('time_format', '24h')
        if 'giây' in tf or tf.endswith('_sec') or '24h+s' in tf:
            time_fmt = "%H:%M:%S"
        elif '12h' in tf.lower() and 'giây' in tf:
            time_fmt = "%I:%M:%S %p"
        elif '12h' in tf.lower() or 'AM' in tf:
            time_fmt = "%I:%M %p"
        else:
            time_fmt = "%H:%M"
        mode = fx.get('display_mode', 'Ngày + Giờ')
        if mode in ('Chỉ ngày', 'Ngày'):
            txt_date = dt.strftime(date_fmt)
        elif mode in ('Chỉ giờ', 'Giờ'):
            txt_date = dt.strftime(time_fmt)
        else:
            txt_date = dt.strftime(f"{date_fmt} {time_fmt}")

    if txt_date or gps_line or loc or addr:
        base_font_h = max(1, int(h * (float(fx.get('font_scale', 3.5)) / 100)))
        min_font_h = max(6, int(h * 0.015))
        margin = max(2, int(min(w, h) * float(fx.get('stamp_margin_pct', 3.5)) / 100.0))
        max_text_w = max(1, w - margin * 2)
        max_text_h = max(1, h - margin * 2)
        spacing_x = int(max(0, fx.get('letter_spacing', 0)))
        line_spacing = max(0.0, float(fx.get('line_spacing', 1.2)) - 1.0)

        def _measure(s, fnt):
            if not s:
                bb = fnt.getbbox("Ag")
                return 0, bb[3] - bb[1]
            if spacing_x <= 0:
                bb = fnt.getbbox(s)
                return bb[2] - bb[0], bb[3] - bb[1]
            lw, lh = 0, 0
            for i, ch in enumerate(s):
                bb = fnt.getbbox(ch)
                lw += bb[2] - bb[0]
                if i < len(s) - 1:
                    lw += spacing_x
                lh = max(lh, bb[3] - bb[1])
            return lw, lh

        def _wrap(text, fnt):
            out = []
            for para in str(text).split('\n'):
                cur = ""
                for word in para.split(' '):
                    trial = word if not cur else cur + ' ' + word
                    if not cur or _measure(trial, fnt)[0] <= max_text_w:
                        cur = trial
                    else:
                        out.append(cur)
                        cur = word
                out.append(cur)
            return out

        font_h = base_font_h
        lines, rights, tw, th, line_h, spacing_y = [], [], 0, 0, 0, 0
        font = _font(font_h)
        for _ in range(24):
            font = _font(max(1, font_h))
            loc_lines = []
            for piece in addr:
                loc_lines.extend(_wrap(piece, font) or [piece])
            for piece in location_stamp_lines(loc):
                loc_lines.extend(_wrap(piece, font) or [piece])
            parts = loc_lines + ([gps_line] if gps_line else []) + [txt_date]
            final_txt = "\n".join(p for p in parts if p).strip()
            lines = final_txt.splitlines() or ['']
            spacing_y = int(line_spacing * font_h)
            heights, rights = [], []
            for line in lines:
                lw, lh = _measure(line, font)
                heights.append(lh)
                if spacing_x <= 0:
                    rights.append(font.getbbox(line)[2] if line else 0)
                else:
                    acc = 0
                    for i, ch in enumerate(line):
                        bb = font.getbbox(ch)
                        acc += bb[2] - bb[0]
                        if i < len(line) - 1:
                            acc += spacing_x
                    rights.append(acc)
            tw = max(rights) if rights else 0
            line_h = max(heights) if heights else font_h
            th = line_h * len(lines) + spacing_y * max(0, len(lines) - 1)
            out_pad = max(1, int(font_h / 15)) * 2
            if (tw + out_pad <= max_text_w and th + out_pad <= max_text_h) or font_h <= min_font_h:
                break
            font_h = max(min_font_h, int(font_h * 0.92))

        pos = fx.get('position', 'bottom_right')
        x, y = margin, margin
        custom = stamp_custom_xy(fx)
        if custom:
            x = margin + int(round(custom[0] * max(0, w - tw - margin * 2)))
            y = margin + int(round(custom[1] * max(0, h - th - margin * 2)))
            pos = 'custom_right' if custom[0] > 0.5 else 'custom_left'      # chỉ để căn lề chữ bên dưới
        if "right" in pos and not custom:
            x = w - tw - margin
        if "bottom" in pos:
            y = h - th - int(margin * 1.5)
        x = max(margin, min(x, max(margin, w - tw - margin)))
        y = max(margin, min(y, max(margin, h - th - margin)))

        if fx.get('add_background'):
            pad = int(font_h * 0.4)
            overlay = Image.new('RGBA', orig.size, (0, 0, 0, 0))
            ImageDraw.Draw(overlay).rectangle(
                [x - pad, y - pad, x + tw + pad, y + th + pad],
                fill=(0, 0, 0, int(fx.get('bg_opacity', 100))))
            orig = Image.alpha_composite(orig, overlay)

        draw = ImageDraw.Draw(orig)
        try:
            tcolor = ImageColor.getrgb(fx.get('text_color') or '#FF9900')
        except Exception:
            tcolor = (255, 153, 0)
        outline = max(1, int(font_h / 15))
        align = "right" if "right" in pos else "left"

        def draw_lines(color):
            # Viền đen = stroke của FreeType: 1 lần vẽ mỗi dòng (trước đây vẽ lệch (2·viền+1)²−1 lần → rất chậm).
            yy = y
            for i, line in enumerate(lines):
                rt = rights[i] if i < len(rights) else 0
                xx = (x + (tw - rt)) if align == "right" else x
                if spacing_x <= 0:
                    draw.text((xx, yy), line, font=font, fill=color, stroke_width=outline, stroke_fill="black")
                else:
                    cx = xx
                    for ch in line:
                        draw.text((cx, yy), ch, font=font, fill=color, stroke_width=outline, stroke_fill="black")
                        cx += (font.getbbox(ch)[2] - font.getbbox(ch)[0]) + spacing_x
                yy += line_h + spacing_y

        draw_lines(tcolor)

    if fx.get('logo_enable') and fx.get('logo_path') and os.path.exists(fx['logo_path']):
        try:
            logo = Image.open(fx['logo_path']).convert("RGBA")
            twl = max(1, int(w * (int(fx.get('logo_size_pct', 8)) / 100.0)))
            logo = logo.resize((twl, max(1, int(logo.height * twl / logo.width))),
                               Image.Resampling.LANCZOS)
            lop = int(fx.get('logo_opacity', 50))
            if lop < 100:
                a = logo.split()[-1].point(lambda p: int(p * lop / 100.0))
                logo.putalpha(a)
            lm = int(h * 0.02)
            lx, ly = lm, lm
            lpos = fx.get('logo_position', 'bottom_right')
            if "right" in lpos:
                lx = w - logo.width - lm
            if "bottom" in lpos:
                ly = h - logo.height - lm
            ov = Image.new("RGBA", orig.size, (0, 0, 0, 0))
            ov.paste(logo, (lx, ly), logo)
            orig = Image.alpha_composite(orig, ov)
        except Exception:
            pass
    return orig


# ════════════════════════════════════════════════════════════
#  Auto enhance + quality
# ════════════════════════════════════════════════════════════
def detect_blur(gray, threshold=60):
    try:
        g = gray
        if g.width > 512 or g.height > 512:
            g = g.copy()
            g.thumbnail((512, 512))
        lap = g.filter(ImageFilter.Kernel((3, 3), [0, 1, 0, 1, -4, 1, 0, 1, 0],
                                          scale=1, offset=128))
        return ImageStat.Stat(lap).var[0] < threshold
    except Exception:
        return False


def auto_enhance(img):
    try:
        has_alpha = img.mode == "RGBA"
        alpha = img.split()[-1] if has_alpha else None
        rgb = img.convert("RGB")
        gray = rgb.convert("L")
        mean, std = ImageStat.Stat(gray).mean[0], ImageStat.Stat(gray).stddev[0]
        if mean < 90:
            rgb = ImageEnhance.Brightness(rgb).enhance(min(1.8, 105.0 / max(1.0, mean)))
        if std < 45:
            rgb = ImageOps.autocontrast(rgb, cutoff=1)
        r_m, g_m, b_m = ImageStat.Stat(rgb).mean
        avg = (r_m + g_m + b_m) / 3.0
        if avg > 0 and (max(r_m, g_m, b_m) - min(r_m, g_m, b_m)) / avg > 0.12:
            bands = rgb.split()
            scaled = []
            for band, m in zip(bands, (r_m, g_m, b_m)):
                k = max(0.85, min(1.15, avg / max(1.0, m)))
                scaled.append(band.point(lambda p, k=k: min(255, int(p * k))))
            rgb = Image.merge("RGB", scaled)
        if detect_blur(gray, threshold=120):
            rgb = ImageEnhance.Sharpness(rgb).enhance(1.35)
        if has_alpha:
            rgb = rgb.convert("RGBA")
            rgb.putalpha(alpha)
        return rgb
    except Exception:
        return img


def check_quality(paths):
    results = {'blurry': [], 'dark': [], 'duplicates': []}
    hashes = {}
    for p in paths:
        try:
            with Image.open(p) as im:
                im = G.exif_upright(im)
                im.thumbnail((512, 512))
                small = im.convert("RGB")
            gray = small.convert("L")
            if detect_blur(gray):
                results['blurry'].append(p)
            if ImageStat.Stat(gray).mean[0] < 40:
                results['dark'].append(p)
            g = small.convert("L").resize((8, 8), Image.Resampling.LANCZOS)
            px = list(g.getdata())
            avg = sum(px) / 64.0
            h = "".join('1' if v > avg else '0' for v in px)
            if h in hashes:
                results['duplicates'].append((hashes[h], p))
            else:
                hashes[h] = p
        except Exception:
            continue
    return results


# ════════════════════════════════════════════════════════════
#  Pipeline ảnh hoàn chỉnh
# ════════════════════════════════════════════════════════════
def process_photo(path, src=None, fx=None, box=None, fit='fill', radius=0,
                  preview=False):
    """src: PIL đã decode (preview). box=(w,h) px đích. Trả RGBA."""
    fx = fx or {}
    try:
        if src is not None:
            # Thumbnail đã exif_upright — không transpose lần nữa.
            im = src.copy()
        else:
            im = Image.open(path)
            try:
                im.draft('RGB', (2048, 2048))
            except Exception:
                pass
            im = G.exif_upright(im)
        im = im.convert("RGBA")
    except Exception:
        return None

    if fx.get('auto_enhance'):
        im = auto_enhance(im)

    tw = th = None
    if box:
        tw, th = max(4, int(box[0])), max(4, int(box[1]))
        fit = G.photo_fit_mode(fit, im.width, im.height)
        if fit == 'fill':
            im = G.center_crop_to_ar(im, tw / max(1, th))

    REF_W = 800 if preview else 1600
    if im.width > REF_W:
        im = im.resize((REF_W, max(1, int(im.height * REF_W / im.width))),
                       Image.Resampling.LANCZOS)

    w, h = im.size
    rad_pct = int(radius or 0)
    if rad_pct > 0:
        r_px = int((rad_pct / 100) * (min(w, h) / 2))
        mask = Image.new("L", (w, h), 0)
        ImageDraw.Draw(mask).rounded_rectangle([0, 0, w, h], radius=r_px, fill=255)
        im.putalpha(mask)

    if fx.get('shadow'):
        s_rad, s_off = 12, (8, 8)
        shadow = Image.new('RGBA', (w + s_rad * 2 + s_off[0], h + s_rad * 2 + s_off[1]),
                           (255, 255, 255, 0))
        shadow.paste(Image.new('RGBA', (w, h), (0, 0, 0, 100)),
                     (s_rad + s_off[0], s_rad + s_off[1]), im)
        shadow = shadow.filter(ImageFilter.GaussianBlur(s_rad))
        shadow.paste(im, (s_rad, s_rad), im)
        im = shadow
        w, h = im.size

    if stamps_text(fx) or fx.get('logo_enable'):
        try:
            im = render_timestamp(im, path, fx, allow_net=not preview)
            w, h = im.size
        except Exception as e:
            print('Timestamp err:', e)

    wm = (fx.get('watermark') or '').strip()
    if wm:
        try:
            d = ImageDraw.Draw(im)
            d.text((w - int(w * 0.05), h - int(h * 0.05)), wm,
                   fill=(255, 255, 255, 128),
                   font=_font(max(8, int(h * 0.05))), anchor="rd")
        except Exception:
            pass

    if fx.get('minimap'):
        gps = resolve_gps(path, fx, allow_net=not preview)
        if gps:
            try:
                im = stamp_minimap(im, gps[0], gps[1],
                                   fx.get('position', 'bottom_right'),
                                   fx.get('minimap_opacity', 85),
                                   allow_net=not preview)
            except Exception as e:
                print('Minimap err:', e)

    if tw and th:
        im = G.resize_into_box(im, tw, th, fit)
    return im


def _fx_sig(fx):
    return json.dumps(fx or {}, sort_keys=True, default=str)


def _preview_key(path, fx, fit, radius, box_ar):
    try:
        mt = os.path.getmtime(path)
    except Exception:
        mt = 0
    return (path, mt, _fx_sig(fx), fit, int(radius or 0),
            round(float(box_ar or 1), 3), 'locstack')


def peek_preview(path, fx, fit, radius, box_ar):
    """Trả ảnh đóng dấu đã cache — không tính trên luồng UI."""
    key = _preview_key(path, fx, fit, radius, box_ar)
    with _preview_lock:
        hit = _preview_cache.get(key)
        if hit is not None:
            _preview_cache.move_to_end(key)
            return hit.copy()
    return None


def bind_ui(widget):
    """Bơm callback đóng dấu trên luồng Tk — không gọi Tcl từ worker."""
    global _preview_ui
    _preview_ui = widget
    _ensure_preview_pump()


def _ensure_preview_pump():
    global _preview_pump_job
    w = _preview_ui
    if w is None or _preview_pump_job is not None:
        return
    try:
        if not w.winfo_exists():
            return
        _preview_pump_job = w.after(20, _preview_pump)
    except Exception:
        _preview_pump_job = None


def _preview_pump():
    global _preview_pump_job
    _preview_pump_job = None
    batch = []
    more = False
    with _preview_lock:
        if _preview_ready:
            batch = list(_preview_ready)
            _preview_ready.clear()
        more = bool(_preview_inflight or _preview_waiters or _preview_ready)
    for widget, callback, path, im in batch:
        if im is None:
            continue
        try:
            if widget is None or widget.winfo_exists():
                callback(path, im)
        except Exception:
            pass
    if more:
        _ensure_preview_pump()


def request_preview(path, src, fx, fit, radius, box_ar, widget=None, callback=None):
    """Đóng dấu preview ở luồng nền. Trả cache nếu đã có."""
    hit = peek_preview(path, fx, fit, radius, box_ar)
    if hit is not None:
        return hit
    key = _preview_key(path, fx, fit, radius, box_ar)
    start = False
    with _preview_lock:
        hit = _preview_cache.get(key)
        if hit is not None:
            _preview_cache.move_to_end(key)
            return hit.copy()
        if callback is not None and widget is not None:
            _preview_waiters.setdefault(key, []).append((widget, callback, path))
        epoch = int(_preview_epoch.get(str(path), 0))
        if key not in _preview_inflight:
            _preview_inflight.add(key)
            start = True
    if not start:
        _ensure_preview_pump()
        return None
    src_copy = src.copy() if src is not None else None
    fx_copy = dict(fx or {})

    def work():
        im = None
        try:
            tw = 720
            th = max(4, int(tw / max(0.2, box_ar)))
            im = process_photo(path, src_copy, fx_copy, box=(tw, th),
                               fit=fit, radius=radius, preview=True)
        except Exception:
            im = None
        with _preview_lock:
            # Tile/GPS về sau khi preview đã chạy — bỏ bản cũ, đừng ghi đè bản mới.
            if int(_preview_epoch.get(str(path), 0)) != epoch:
                return
            _preview_inflight.discard(key)
            if im is not None:
                _preview_cache[key] = im
                while len(_preview_cache) > _PREVIEW_MAX:
                    _preview_cache.popitem(last=False)
            waiters = _preview_waiters.pop(key, [])
            if im is not None:
                for w, cb, p in waiters:
                    _preview_ready.append((w, cb, p, im))
                notify = True
            else:
                notify = False
        if notify:
            _ensure_preview_pump()

    _preview_pool.submit(work)
    _ensure_preview_pump()
    return None


def cached_preview(path, src, fx, fit, radius, box_ar):
    """Ảnh đã đóng dấu ở kích thước ổn định — resize ra ô preview (kéo không lag)."""
    hit = peek_preview(path, fx, fit, radius, box_ar)
    if hit is not None:
        return hit
    tw = 720
    th = max(4, int(tw / max(0.2, box_ar)))
    im = process_photo(path, src, fx, box=(tw, th), fit=fit, radius=radius,
                       preview=True)
    if im is None:
        return None
    key = _preview_key(path, fx, fit, radius, box_ar)
    with _preview_lock:
        _preview_cache[key] = im
        while len(_preview_cache) > _PREVIEW_MAX:
            _preview_cache.popitem(last=False)
    return im.copy()


def _bump_preview_epoch(paths):
    for p in paths:
        key = str(p)
        _preview_epoch[key] = int(_preview_epoch.get(key, 0)) + 1


def invalidate_preview_paths(paths):
    """Bỏ cache đóng dấu của vài file — không xoá hết preview đang xem."""
    want = {str(p) for p in (paths or []) if p}
    if not want:
        return
    with _preview_lock:
        _bump_preview_epoch(want)
        for key in [k for k in list(_preview_cache) if str(k[0]) in want]:
            _preview_cache.pop(key, None)
        for key in [k for k in list(_preview_inflight) if str(k[0]) in want]:
            _preview_inflight.discard(key)
        for key in [k for k in list(_preview_waiters) if str(k[0]) in want]:
            _preview_waiters.pop(key, None)
        if _preview_ready:
            _preview_ready[:] = [it for it in _preview_ready if str(it[2]) not in want]


def clear_preview_cache():
    with _preview_lock:
        paths = {str(k[0]) for k in _preview_cache}
        paths.update(str(k[0]) for k in _preview_inflight)
        _bump_preview_epoch(paths)
        _preview_cache.clear()
        _preview_inflight.clear()
        _preview_waiters.clear()
        _preview_ready.clear()


def prefetch_maps(paths, fx=None):
    """Tải tile OSM nền — gọi từ worker. Trả True nếu có tile mới."""
    got = False
    for p in paths or []:
        gps = resolve_gps(p, fx, allow_net=True)
        if not gps:
            continue
        try:
            compose_minimap(gps[0], gps[1], 160, 120, allow_net=True)
            got = True
        except Exception:
            continue
    return got


def stamp_original(path, fx=None, allow_net=True):
    """Đóng dấu ngày/vị trí lên ảnh gốc — giữ độ phân giải, không crop ô slide."""
    fx = fx or {}
    try:
        im = G.open_upright(path)
        im = im.convert('RGBA')
    except Exception:
        return None

    if fx.get('auto_enhance'):
        im = auto_enhance(im)

    w, h = im.size
    if stamps_text(fx) or fx.get('logo_enable'):
        try:
            im = render_timestamp(im, path, fx, allow_net=allow_net)
            w, h = im.size
        except Exception as e:
            print('Timestamp err:', e)

    wm = (fx.get('watermark') or '').strip()
    if wm:
        try:
            d = ImageDraw.Draw(im)
            d.text((w - int(w * 0.05), h - int(h * 0.05)), wm,
                   fill=(255, 255, 255, 128),
                   font=_font(max(8, int(h * 0.05))), anchor='rd')
        except Exception:
            pass

    if fx.get('minimap'):
        gps = resolve_gps(path, fx, allow_net=allow_net)
        if gps:
            try:
                im = stamp_minimap(im, gps[0], gps[1],
                                   fx.get('position', 'bottom_right'),
                                   fx.get('minimap_opacity', 85),
                                   allow_net=allow_net)
            except Exception as e:
                print('Minimap err:', e)
    return im


def bake_export_png(path, fx, box_ar, fit, radius, temp_dir, opacity=100, px=1600):
    """File PNG tạm cho export khi có đóng dấu / map / enhance."""
    payload = json.dumps({
        'p': path, 'm': os.path.getmtime(path), 'ar': round(box_ar, 4),
        'fit': fit, 'r': radius, 'op': opacity, 'fx': fx, 'px': int(px or 1600),
    }, sort_keys=True, default=str)
    key = hashlib.md5(payload.encode(errors='replace')).hexdigest()
    base = os.path.join(temp_dir, f"fx_{key}")
    for ext in ('.jpg', '.png'):
        if os.path.exists(base + ext):
            return base + ext
    # Cạnh dài theo cỡ ô trên slide (exporter.slide_px) — không render 1600px cho ô nhỏ.
    long_px = int(px or 1600)
    if box_ar >= 1:
        tw, th = long_px, max(1, int(long_px / max(0.2, box_ar)))
    else:
        th, tw = long_px, max(1, int(long_px * box_ar))
    im = process_photo(path, None, fx, box=(tw, th), fit=fit, radius=radius,
                       preview=False)
    if im is None:
        return None
    op = int(opacity if opacity is not None else 100)
    if op < 99:
        if im.mode != 'RGBA':
            im = im.convert('RGBA')
        a = im.split()[-1].point(lambda p: int(p * op / 100))
        im.putalpha(a)
    # Ảnh chụp lưu PNG nặng gấp ~8 lần JPEG. Chỉ giữ PNG khi thật sự có vùng trong
    # suốt (bo góc, mờ, khung vừa ảnh); còn lại JPEG chất lượng cao.
    if im.mode in ('RGBA', 'LA'):
        lo, _hi = im.getchannel('A').getextrema()
        if lo < 255:
            out = base + '.png'
            im.save(out, "PNG", compress_level=6)
            return out
    out = base + '.jpg'
    im.convert('RGB').save(out, "JPEG", quality=88, optimize=True, progressive=True)
    return out
