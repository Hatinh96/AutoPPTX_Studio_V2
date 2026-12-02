"""Thiết kế slide kiểu Canva: phần tử tự do + vài phép «thông minh».

Bố cục (layout) có thêm:
    layout['extras'] = [{id, type, x, y, w, h, ...}]   # chữ / hình / đường kẻ / ảnh-logo (inch)
    layout['order']  = ['image', 'avatar', ..., 'x1', ...]  # thứ tự lớp, dưới → trên

Chữ trong phần tử «text» có biến {ten_diem}, {ma}, {dia_chi}… thay theo từng điểm khi xuất.
Màu chữ 'auto' = tự chọn đen / trắng tương phản với nền ngay dưới phần tử.

Module thuần dữ liệu (không Tkinter) — dùng chung cho máy chủ web, bộ xuất PPTX và AI (MCP).
"""
import copy
import datetime
import hashlib
import io
import os
import re
import secrets

from .constants import ELEMENT_NAMES

EXTRA_TYPES = ('text', 'rect', 'ellipse', 'line', 'image')
FIXED = tuple(ELEMENT_NAMES)               # image, avatar, title, info, channel
FIXED_LABEL = {'image': 'Ảnh hiện trường', 'avatar': 'Avatar', 'title': 'Tiêu đề',
               'info': 'Bảng thông tin', 'channel': 'Dòng kênh'}
MAX_EXTRAS = 80
AUTO_DARK, AUTO_LIGHT = '#111827', '#FFFFFF'

VARS = {
    'ten_diem': 'Tên điểm (Name)',
    'ma': 'Mã điểm (Code_RP)',
    'dia_chi': 'Địa chỉ đầy đủ',
    'phuong': 'Phường / xã',
    'quan': 'Quận / huyện',
    'tinh': 'Tỉnh / thành',
    'kenh': 'Kênh',
    'so_anh': 'Số ảnh của điểm',
    'so_man': 'Số màn theo FILE TỔNG',
    'stt': 'Số thứ tự điểm trong báo cáo',
    'trang': 'Slide thứ mấy của điểm',
    'tong_trang': 'Số slide của điểm',
    'ngay': 'Ngày xuất (dd/mm/yyyy)',
    'thang': 'Tháng xuất (mm/yyyy)',
    'nam': 'Năm xuất',
    'tuan': 'Tuần xuất (W48)',
}

# Vị trí đặt nhanh (AI / nút căn): (tỉ lệ ngang, tỉ lệ dọc), cách mép MARGIN inch.
POSITIONS = {
    'top_left': (0, 0), 'top_center': (.5, 0), 'top_right': (1, 0),
    'middle_left': (0, .5), 'center': (.5, .5), 'middle_right': (1, .5),
    'bottom_left': (0, 1), 'bottom_center': (.5, 1), 'bottom_right': (1, 1),
}
MARGIN = 0.3

COMMON = {'x': 1.0, 'y': 1.0, 'w': 3.0, 'h': 1.0, 'rot': 0, 'opacity': 100,
          'locked': False, 'hidden': False, 'name': ''}
DEFAULTS = {
    'text': {'text': 'Văn bản', 'font': '', 'size': 20, 'min_size': 8, 'max_lines': 3, 'autofit': True,
             'color': '#000000', 'bold': False, 'italic': False, 'underline': False, 'upper': False,
             'align': 'left', 'valign': 'middle', 'line': 1.15, 'tracking': 0,
             'fill': '', 'stroke': '', 'stroke_w': 0, 'radius': 0, 'shadow': False, 'pad': 0.06},
    'rect': {'fill': '#1774D2', 'stroke': '', 'stroke_w': 0, 'radius': 0, 'shadow': False},
    'ellipse': {'fill': '#1774D2', 'stroke': '', 'stroke_w': 0, 'shadow': False},
    'line': {'stroke': '#111827', 'stroke_w': 2},
    'image': {'src': '', 'fit': 'contain', 'radius': 0, 'shadow': False, 'stroke': '', 'stroke_w': 0},
}
_NUM = {   # khoá: (nhỏ nhất, lớn nhất)
    'x': (-20, 40), 'y': (-20, 40), 'w': (0.02, 40), 'h': (0.02, 40), 'rot': (-360, 360),
    'opacity': (0, 100), 'size': (4, 200), 'min_size': (4, 200), 'max_lines': (1, 20),
    'line': (0.7, 3), 'tracking': (-20, 100), 'stroke_w': (0, 40), 'radius': (0, 50), 'pad': (0, 2),
}
_BOOL = ('locked', 'hidden', 'autofit', 'bold', 'italic', 'underline', 'upper', 'shadow')
_CHOICE = {'align': ('left', 'center', 'right'), 'valign': ('top', 'middle', 'bottom'),
           'fit': ('contain', 'cover')}
_COLOR_KEYS = ('color', 'fill', 'stroke')
_NAMED = {
    'trắng': 'FFFFFF', 'trang': 'FFFFFF', 'white': 'FFFFFF', 'đen': '000000', 'den': '000000',
    'black': '000000', 'đỏ': 'E53935', 'do': 'E53935', 'red': 'E53935', 'vàng': 'FACC15',
    'vang': 'FACC15', 'yellow': 'FACC15', 'cam': 'FF9900', 'orange': 'FF9900',
    'xanh': '1774D2', 'xanh dương': '1774D2', 'xanh duong': '1774D2', 'blue': '1774D2',
    'xanh lá': '16A34A', 'xanh la': '16A34A', 'green': '16A34A', 'tím': '7C3AED', 'tim': '7C3AED',
    'purple': '7C3AED', 'hồng': 'EC4899', 'hong': 'EC4899', 'pink': 'EC4899', 'xám': '6B7280',
    'xam': '6B7280', 'gray': '6B7280', 'grey': '6B7280', 'vàng gold': 'E8B83C', 'gold': 'E8B83C',
}


# ════════════════════════════ chuẩn hoá ════════════════════════════
def color(v, allow_auto=False):
    """'#RRGGBB' | '' (không màu) | 'auto'. Nhận '#abc', 'abc123', tên màu tiếng Việt / Anh."""
    s = str(v if v is not None else '').strip()
    low = s.lower()
    if low in ('', 'none', 'transparent', 'không', 'khong', 'trong suốt', 'trong suot'):
        return ''
    if low == 'auto' or low == 'tự động' or low == 'tu dong':
        if allow_auto:
            return 'auto'
        raise ValueError('Màu «auto» chỉ dùng cho màu chữ.')
    if low in _NAMED:
        return '#' + _NAMED[low]
    h = s.lstrip('#')
    if re.fullmatch(r'[0-9A-Fa-f]{3}', h):
        h = ''.join(c * 2 for c in h)
    if re.fullmatch(r'[0-9A-Fa-f]{6}', h):
        return '#' + h.upper()
    raise ValueError(f'Màu không hợp lệ: {s!r} (dùng #RRGGBB).')


def _num(k, v):
    try:
        f = float(v)
    except (TypeError, ValueError):
        raise ValueError(f'«{k}» phải là số.')
    if f != f:
        raise ValueError(f'«{k}» phải là số.')
    lo, hi = _NUM[k]
    f = max(lo, min(hi, f))
    return int(f) if k == 'max_lines' else round(f, 3)


def new_id():
    return 'x' + secrets.token_hex(3)


def clean_extra(e, strict=False):
    """Một phần tử tự do → dict đủ khoá, đã kiểm tra. strict=True: báo lỗi thay vì bỏ qua giá trị sai."""
    if not isinstance(e, dict):
        raise ValueError('Phần tử phải là object.')
    t = str(e.get('type') or '').strip().lower()
    if t not in EXTRA_TYPES:
        raise ValueError(f'type phải là một trong: {", ".join(EXTRA_TYPES)}.')
    out = {'id': '', 'type': t, **COMMON, **DEFAULTS[t]}
    eid = str(e.get('id') or '')
    out['id'] = eid if re.fullmatch(r'[A-Za-z0-9_-]{1,24}', eid) and eid not in FIXED else new_id()
    for k, v in e.items():
        if k not in out or k in ('id', 'type'):
            continue
        try:
            if k in _NUM:
                out[k] = _num(k, v)
            elif k in _BOOL:
                out[k] = v if isinstance(v, bool) else str(v).strip().lower() in ('1', 'true', 'yes', 'có', 'co', 'on')
            elif k in _CHOICE:
                s = str(v).strip().lower()
                if s not in _CHOICE[k]:
                    raise ValueError(f'«{k}» phải là: {", ".join(_CHOICE[k])}.')
                out[k] = s
            elif k in _COLOR_KEYS:
                out[k] = color(v, allow_auto=(k == 'color'))
            elif k == 'text':
                out[k] = re.sub(r'[\x00-\x08\x0b-\x1f]+', ' ', str(v if v is not None else ''))[:600]
            elif k in ('font', 'name'):
                out[k] = re.sub(r'[^\w .\-]+', '', str(v or ''), flags=re.U).strip()[:60]
            elif k == 'src':
                out[k] = str(v or '').replace('\\', '/').strip()[:400]
        except ValueError:
            if strict:
                raise
    if out['type'] == 'line':
        out['h'] = max(out['h'], 0.02)
    return out


def clean_extras(lst, strict=False):
    out, seen = [], set()
    for e in (lst or [])[:MAX_EXTRAS] if isinstance(lst, list) else []:
        try:
            c = clean_extra(e, strict=strict)
        except ValueError:
            if strict:
                raise
            continue
        while c['id'] in seen:
            c['id'] = new_id()
        seen.add(c['id'])
        if isinstance(e, dict) and e.get('_path'):
            c['_path'] = e['_path']
        out.append(c)
    return out


def draw_order(layout):
    """Thứ tự vẽ (dưới → trên): theo layout['order'], thiếu thì khối cố định trước, phần tử tự do sau."""
    extras = [e.get('id') for e in (layout.get('extras') or []) if isinstance(e, dict)]
    known = [n for n in FIXED if isinstance(layout.get(n), dict)] + extras
    out = []
    for n in layout.get('order') or []:
        if n in known and n not in out:
            out.append(n)
    for n in known:
        if n not in out:
            out.append(n)
    return out


def normalize_layout(layout):
    """Làm sạch extras / order của một layout (giữ nguyên khoá khác)."""
    lay = copy.deepcopy(layout or {})
    if 'extras' in lay:
        lay['extras'] = clean_extras(lay.get('extras'))
    if lay.get('extras') or lay.get('order'):
        lay['order'] = draw_order(lay)
    return lay


# ════════════════════════════ biến chữ ════════════════════════════
def _vn_now():
    return datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=7)))


def slide_vars(row=None, code='', k=1, K=1, photo_n=0, stt=0, qty_show=None, now=None):
    from .datasource import clean, _address_line, screen_qty
    row = row or {}
    now = now or _vn_now()
    g = lambda c: str(clean(row.get(c)) if row.get(c) is not None else '').strip()
    try:
        addr = _address_line(row) if row else ''
    except Exception:
        addr = g('Address')
    try:
        sq = screen_qty(row, qty_show) if row else 0
    except Exception:
        sq = 0
    return {
        'ten_diem': g('Name') or code, 'ma': g('Code_RP') or code, 'dia_chi': addr,
        'phuong': g('Ward'), 'quan': g('District'), 'tinh': g('City'), 'kenh': g('Channel'),
        'so_anh': str(photo_n or 0), 'so_man': str(sq or ''), 'stt': str(stt or ''),
        'trang': str(k), 'tong_trang': str(K),
        'ngay': now.strftime('%d/%m/%Y'), 'thang': now.strftime('%m/%Y'), 'nam': now.strftime('%Y'),
        'tuan': 'W%02d' % now.isocalendar()[1],
    }


def fill_vars(text, vars_):
    return re.sub(r'\{(\w+)\}', lambda m: str(vars_.get(m.group(1), m.group(0))), str(text or ''))


# ════════════════════════════ ô đặt tên + điền dữ liệu ════════════════════════════
_FIELD_RE = re.compile(r'\{(\w+)\}')


def field_key(s):
    """Tên ô không phân biệt hoa thường / dấu cách: «Chien Dich» = «chien_dich»."""
    return re.sub(r'\s+', '_', str(s or '').strip()).casefold()


def template_fields(layout):
    """Các ô của mẫu mà người dùng / AI điền được khi xuất.

    → {'placeholders': biến TỰ ĐẶT trong chữ ({chien_dich}…, không tính biến có sẵn),
       'builtin': biến có sẵn đang dùng, 'named': [{'name', 'type', 'id'}] phần tử có tên (chữ / ảnh)}"""
    ph, bi, named = [], [], []
    for e in clean_extras((layout or {}).get('extras')):
        if e['type'] == 'text':
            for k in _FIELD_RE.findall(e.get('text') or ''):
                tgt = bi if k in VARS else ph
                if k not in tgt:
                    tgt.append(k)
        if e.get('name') and e['type'] in ('text', 'image'):
            named.append({'name': e['name'], 'type': e['type'], 'id': e['id']})
    return {'placeholders': ph, 'builtin': bi, 'named': named}


def fill_fields(layout, fields, image_ok=None):
    """Điền `fields` {tên ô: giá trị} vào mẫu cho MỘT lần xuất. Trả (layout mới, báo cáo).

    - Chữ có {ten_o} tự đặt → thay bằng giá trị; ô không được điền → để trống (không in nguyên «{ten_o}»).
    - Phần tử có `name` trùng tên ô: chữ → thay cả nội dung (vẫn dùng được biến có sẵn {ten_diem}…);
      ảnh → đổi `src` (image_ok(rel) kiểm tra ảnh dùng được).
    Báo cáo: filled (ô đã điền), unfilled (ô trong mẫu chưa có giá trị), unmatched (tên gửi lên nhưng mẫu không
    có ô nào như vậy), invalid_images (ảnh không dùng được — giữ ảnh cũ)."""
    lay = copy.deepcopy(layout or {})
    vals = {}
    for k, v in (fields or {}).items():
        if v is None:
            continue
        vals[field_key(k)] = (str(k), v if isinstance(v, str) else str(v))
    used, unfilled, bad = set(), [], []
    extras = lay.get('extras') if isinstance(lay.get('extras'), list) else []
    for e in extras:
        if not isinstance(e, dict):
            continue
        t = str(e.get('type') or '')
        nk = field_key(e.get('name')) if e.get('name') else ''
        if nk and nk in vals and t in ('text', 'image'):
            val = vals[nk][1]
            if t == 'text':
                e['text'] = val[:600]
                used.add(nk)
            else:
                rel = val.replace('\\', '/').strip()
                if image_ok is None or image_ok(rel):
                    e['src'] = rel
                    used.add(nk)
                else:
                    bad.append(vals[nk][0])
                    used.add(nk)
        if t == 'text':
            def rep(m):
                k = m.group(1)
                if k in VARS:
                    return m.group(0)
                fk = field_key(k)
                if fk in vals:
                    used.add(fk)
                    return vals[fk][1]
                if k not in unfilled:
                    unfilled.append(k)
                return ''
            e['text'] = _FIELD_RE.sub(rep, str(e.get('text') or ''))[:600]
    report = {'filled': [vals[k][0] for k in vals if k in used and vals[k][0] not in bad],
              'unfilled': unfilled,
              'unmatched': [vals[k][0] for k in vals if k not in used],
              'invalid_images': bad}
    return lay, report


def text_overflows(text, width_in, height_in, size, max_lines=3, line=1.15):
    """Chữ có TRÀN khung ở cỡ `size` không (đã tính ngắt dòng)."""
    from . import geometry as G
    width_pt, height_pt = max(1.0, width_in * 72.0 * 0.94), max(1.0, height_in * 72.0)
    total = 0
    for ln in str(text or '').split('\n'):
        n, widest = G.wrap_line_count(ln, width_pt, size)
        if widest > width_pt * 1.02:
            return True
        total += max(1, n)
    return total > 1 and total * size * max(1.0, float(line or 1.15)) > height_pt * 1.03


# ════════════════════════════ màu tương phản ════════════════════════════
def _lin(c):
    c = c / 255.0
    return c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4


def luminance(rgb):
    r, g, b = rgb[:3]
    return 0.2126 * _lin(r) + 0.7152 * _lin(g) + 0.0722 * _lin(b)


def text_on(rgb):
    """Màu chữ dễ đọc nhất trên nền rgb (điểm giao WCAG ≈ 0.179)."""
    return AUTO_DARK if luminance(rgb) > 0.179 else AUTO_LIGHT


def hex_rgb(h):
    h = str(h or '').lstrip('#')
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4)) if re.fullmatch(r'[0-9A-Fa-f]{6}', h) else None


class BgSampler:
    """Ảnh nền thu về 160×90 (kéo giãn đúng như khi phủ slide) để đo độ sáng một vùng."""
    W, H = 160, 90

    def __init__(self, bg_path, slide_w, slide_h):
        self.sw, self.sh = float(slide_w), float(slide_h)
        self.px = None
        if bg_path and os.path.isfile(bg_path):
            try:
                from PIL import Image
                im = Image.open(bg_path).convert('RGB').resize((self.W, self.H), Image.Resampling.BOX)
                self.px = im.load()
            except Exception:
                self.px = None

    def avg(self, box):
        if self.px is None:
            return (255, 255, 255)
        x, y, w, h = box
        x0 = max(0, min(self.W - 1, int(x / self.sw * self.W)))
        y0 = max(0, min(self.H - 1, int(y / self.sh * self.H)))
        x1 = max(x0 + 1, min(self.W, int(-(-(x + w) / self.sw * self.W // 1))))
        y1 = max(y0 + 1, min(self.H, int(-(-(y + h) / self.sh * self.H // 1))))
        n, acc = 0, [0, 0, 0]
        for yy in range(y0, y1):
            for xx in range(x0, x1):
                p = self.px[xx, yy]
                acc[0] += p[0]; acc[1] += p[1]; acc[2] += p[2]
                n += 1
        return tuple(a / max(1, n) for a in acc)


def fixed_box(layout, name, slide_w):
    from . import geometry as G
    c = layout.get(name) or {}
    if name == 'title':
        return G.title_box(c, slide_w)
    if name == 'avatar':
        ar = c.get('ar') or 4 / 3
        return c.get('x', 0), c.get('y', 0), c.get('w', 1), c.get('w', 1) / ar
    return c.get('x', 0), c.get('y', 0), c.get('w', 1), c.get('h', 0.8)


def under_fill(lay, order, el_id, box):
    """Màu nền của hình (chữ nhật / tròn / khung chữ có nền) nằm NGAY DƯỚI tâm phần tử — None nếu không có."""
    cx, cy = box[0] + box[2] / 2, box[1] + box[3] / 2
    pos = order.index(el_id) if el_id in order else len(order)
    ex = {e.get('id'): e for e in lay.get('extras') or [] if isinstance(e, dict)}
    for oid in reversed(order[:pos]):
        e = ex.get(oid)
        if not e or e.get('hidden') or e.get('type') not in ('rect', 'ellipse', 'text'):
            continue
        f = hex_rgb(e.get('fill'))
        try:
            inside = (float(e['x']) <= cx <= float(e['x']) + float(e['w'])
                      and float(e['y']) <= cy <= float(e['y']) + float(e['h']))
        except (KeyError, TypeError, ValueError):
            continue
        if f and inside and float(e.get('opacity', 100) if e.get('opacity') is not None else 100) >= 60:
            return f
    return None


def resolve_auto_colors(layout, bg_path, slide_w, slide_h):
    """Bản sao layout với mọi màu chữ 'auto' đã đổi ra #RRGGBB theo nền dưới phần tử
    (hình có màu nằm ngay dưới, nếu không thì ảnh nền)."""
    lay = copy.deepcopy(layout or {})
    order = draw_order(lay)
    samp = None

    def pick(el_id, box, own_fill=None):
        nonlocal samp
        f = hex_rgb(own_fill) or under_fill(lay, order, el_id, box)
        if f:
            return text_on(f)
        if samp is None:
            samp = BgSampler(bg_path, slide_w, slide_h)
        return text_on(samp.avg(box))

    for n in ('title', 'channel'):
        c = lay.get(n)
        if isinstance(c, dict) and str(c.get('color') or '').lower() == 'auto':
            c['color'] = pick(n, fixed_box(lay, n, slide_w))
    f = lay.get('font')
    if isinstance(f, dict) and str(f.get('color') or '').lower() == 'auto':
        f['color'] = pick('info', fixed_box(lay, 'info', slide_w)) if isinstance(lay.get('info'), dict) else AUTO_DARK
    for e in lay.get('extras') or []:
        if isinstance(e, dict) and str(e.get('color') or '').lower() == 'auto':
            try:
                e['color'] = pick(e.get('id'), (float(e['x']), float(e['y']), float(e['w']), float(e['h'])), e.get('fill'))
            except (KeyError, TypeError, ValueError):
                e['color'] = AUTO_DARK
    return lay


# ════════════════════════════ vẽ vào PPTX ════════════════════════════
def _qn(t):
    from pptx.oxml.ns import qn
    return qn(t)


def _alpha_on(parent, opacity):
    """Thêm a:alpha cho mọi a:srgbClr con của parent (độ mờ 0–100)."""
    if opacity is None or float(opacity) >= 99.5 or parent is None:
        return
    from lxml import etree
    for clr in parent.iter(_qn('a:srgbClr')):
        for old in clr.findall(_qn('a:alpha')):
            clr.remove(old)
        etree.SubElement(clr, _qn('a:alpha')).set('val', str(int(max(0, min(100, float(opacity))) * 1000)))


def _shadow(spPr):
    from lxml import etree
    for old in spPr.findall(_qn('a:effectLst')):
        spPr.remove(old)
    eff = etree.SubElement(spPr, _qn('a:effectLst'))
    sh = etree.SubElement(eff, _qn('a:outerShdw'), blurRad='76200', dist='25400', dir='5400000',
                          algn='t', rotWithShape='0')
    clr = etree.SubElement(sh, _qn('a:srgbClr'), val='000000')
    etree.SubElement(clr, _qn('a:alpha'), val='35000')


def _rgb(h):
    from pptx.dml.color import RGBColor
    t = hex_rgb(h) or (0, 0, 0)
    return RGBColor(*t)


def _style_fill_line(sh, e):
    from pptx.util import Pt
    fill, stroke, sw = e.get('fill') or '', e.get('stroke') or '', float(e.get('stroke_w') or 0)
    if fill:
        sh.fill.solid()
        sh.fill.fore_color.rgb = _rgb(fill)
    else:
        sh.fill.background()
    if stroke and sw > 0:
        sh.line.color.rgb = _rgb(stroke)
        sh.line.width = Pt(sw)
    else:
        sh.line.fill.background()
    spPr = sh._element.spPr
    op = e.get('opacity', 100)
    _alpha_on(spPr.find(_qn('a:solidFill')), op)
    ln = spPr.find(_qn('a:ln'))
    if ln is not None:
        _alpha_on(ln, op)
    if e.get('shadow'):
        _shadow(spPr)


def _autoshape(slide, kind, x, y, w, h, radius=0):
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Inches
    if kind == 'ellipse':
        st = MSO_SHAPE.OVAL
    elif radius and radius > 0:
        st = MSO_SHAPE.ROUNDED_RECTANGLE
    else:
        st = MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(st, Inches(x), Inches(y), Inches(max(w, 0.01)), Inches(max(h, 0.01)))
    style = sh._element.find(_qn('p:style'))      # bỏ kiểu mặc định của theme (viền xanh, bóng…)
    if style is not None:
        sh._element.remove(style)
    if st == MSO_SHAPE.ROUNDED_RECTANGLE:
        try:
            sh.adjustments[0] = max(0.0, min(0.5, float(radius) / 100))
        except Exception:
            pass
    return sh


def _put_text(sh, e, text, notes=None):
    from pptx.util import Pt, Inches
    from pptx.enum.text import MSO_AUTO_SIZE, PP_ALIGN, MSO_ANCHOR
    from . import geometry as G
    from . import fonts as FN
    tf = sh.text_frame
    tf.word_wrap = True
    try:
        tf.auto_size = MSO_AUTO_SIZE.NONE
    except Exception:
        pass
    pad = float(e.get('pad', 0.06) or 0)
    tf.margin_left = tf.margin_right = Inches(pad)
    tf.margin_top = tf.margin_bottom = Inches(min(pad, 0.04))
    tf.vertical_anchor = {'top': MSO_ANCHOR.TOP, 'bottom': MSO_ANCHOR.BOTTOM}.get(e.get('valign'), MSO_ANCHOR.MIDDLE)
    if e.get('upper'):
        text = text.upper()
    size = float(e.get('size') or 20)
    if e.get('autofit', True):
        size = G.fit_block_size(text, max(0.05, e['w'] - 2 * pad), max(0.05, e['h']), size,
                                max_lines=int(e.get('max_lines') or 3),
                                min_size=min(size, float(e.get('min_size') or 8)))
    if notes is not None and text.strip():
        try:
            if text_overflows(text, max(0.05, e['w'] - 2 * pad), max(0.05, e['h']), size,
                              int(e.get('max_lines') or 3), e.get('line') or 1.15):
                n = notes.setdefault(e.get('id') or e.get('name') or 'text', {
                    'id': e.get('id'), 'name': e.get('name') or '', 'slides': 0, 'example': text[:80],
                    'size': size, 'box': [e['w'], e['h']]})
                n['slides'] += 1
        except Exception:
            pass
    lines = text.split('\n')
    tf.text = lines[0]
    for ln in lines[1:]:
        tf.add_paragraph().text = ln
    al = {'center': PP_ALIGN.CENTER, 'right': PP_ALIGN.RIGHT}.get(e.get('align'), PP_ALIGN.LEFT)
    fam = FN.safe_family(e.get('font') or 'Arial', text)
    for p in tf.paragraphs:
        p.alignment = al
        try:
            p.line_spacing = float(e.get('line') or 1.15)
        except Exception:
            pass
        runs = p.runs or [p.add_run()]
        for r in runs:
            f = r.font
            f.name = fam
            f.size = Pt(size)
            f.bold = bool(e.get('bold'))
            f.italic = bool(e.get('italic'))
            f.underline = bool(e.get('underline'))
            f.color.rgb = _rgb(e.get('color') if hex_rgb(e.get('color')) else '#000000')
            rPr = r._r.get_or_add_rPr()
            tr = float(e.get('tracking') or 0)
            if abs(tr) > 0.01:
                rPr.set('spc', str(int(round(tr * 100))))
            _alpha_on(rPr, e.get('opacity', 100))
    return size


def _image_file(src, e, temp_dir):
    """Ảnh đã cắt (cover) / bo góc theo khung → đường dẫn PNG/JPEG tạm; None nếu giữ nguyên."""
    from PIL import Image, ImageDraw, ImageOps
    radius = float(e.get('radius') or 0)
    ar = max(0.01, e['w']) / max(0.01, e['h'])
    if e.get('fit') != 'cover' and radius <= 0:
        return None
    key = hashlib.md5(f"{src}|{os.path.getmtime(src)}|{ar:.4f}|{radius}|{e.get('fit')}".encode()).hexdigest()
    out = os.path.join(temp_dir, f'dx_{key}.png')
    if os.path.exists(out):
        return out
    im = ImageOps.exif_transpose(Image.open(src)).convert('RGBA')
    if e.get('fit') == 'cover':
        iw, ih = im.size
        if iw / ih > ar:
            nw = int(ih * ar)
            im = im.crop(((iw - nw) // 2, 0, (iw - nw) // 2 + nw, ih))
        else:
            nh = int(iw / ar)
            im = im.crop((0, (ih - nh) // 2, iw, (ih - nh) // 2 + nh))
    if max(im.size) > 2000:
        im.thumbnail((2000, 2000))
    if radius > 0:
        # bán kính = radius% × cạnh ngắn của KHUNG (contain: theo ảnh đã đặt trong khung)
        rad = int(radius / 100 * min(im.size))
        mask = Image.new('L', im.size, 0)
        ImageDraw.Draw(mask).rounded_rectangle([0, 0, im.width - 1, im.height - 1], radius=rad, fill=255)
        a = im.getchannel('A')
        from PIL import ImageChops
        im.putalpha(ImageChops.multiply(a, mask))
    im.save(out, 'PNG')
    return out


def add_extra(slide, e, vars_=None, temp_dir=None, log=None, notes=None):
    """Vẽ một phần tử tự do lên slide python-pptx. Lỗi một phần tử không làm hỏng slide.
    `notes` (dict): gom các ô chữ đã co hết cỡ mà vẫn TRÀN khung → {id: {name, slides, example, size}}."""
    from pptx.util import Inches, Pt
    if e.get('hidden'):
        return None
    t = e['type']
    x, y, w, h = float(e['x']), float(e['y']), float(e['w']), float(e['h'])
    try:
        if t in ('rect', 'ellipse', 'text'):
            sh = _autoshape(slide, t, x, y, w, h, e.get('radius', 0) if t != 'ellipse' else 0)
            _style_fill_line(sh, e)
            if t == 'text':
                _put_text(sh, e, fill_vars(e.get('text', ''), vars_ or {}), notes)
        elif t == 'line':
            sw = max(0.25, float(e.get('stroke_w') or 1))
            th = sw / 72.0
            sh = _autoshape(slide, 'rect', x, y + h / 2 - th / 2, w, th)
            _style_fill_line(sh, {'fill': e.get('stroke') or '#000000', 'opacity': e.get('opacity', 100),
                                  'shadow': e.get('shadow')})
        elif t == 'image':
            src = e.get('_path')
            if not src or not os.path.isfile(src):
                return None
            from PIL import Image, ImageOps
            path = _image_file(src, e, temp_dir or os.path.dirname(src)) or src
            bx, by, bw, bh = x, y, w, h
            if e.get('fit') != 'cover':
                with Image.open(path) as im:
                    im = ImageOps.exif_transpose(im)
                    iar = im.width / max(1, im.height)
                if bw / bh > iar:
                    nw = bh * iar
                    bx, bw = x + (w - nw) / 2, nw
                else:
                    nh = bw / iar
                    by, bh = y + (h - nh) / 2, nh
            sh = slide.shapes.add_picture(path, Inches(bx), Inches(by), Inches(bw), Inches(bh))
            op = e.get('opacity', 100)
            if op is not None and float(op) < 99.5:
                from lxml import etree
                blip = sh._element.find('.//' + _qn('a:blip'))
                if blip is not None:
                    etree.SubElement(blip, _qn('a:alphaModFix')).set('amt', str(int(float(op) * 1000)))
            if e.get('stroke') and float(e.get('stroke_w') or 0) > 0:
                sh.line.color.rgb = _rgb(e['stroke'])
                sh.line.width = Pt(float(e['stroke_w']))
            if e.get('shadow'):
                _shadow(sh._element.spPr)
        else:
            return None
        rot = float(e.get('rot') or 0)
        if abs(rot) > 0.01:
            sh.rotation = rot % 360
        if e.get('name'):
            try:
                sh.name = e['name'][:60]
            except Exception:
                pass
        return sh
    except Exception as ex:
        if log:
            log(f'Lỗi phần tử «{e.get("name") or e.get("id")}»: {type(ex).__name__}: {ex}')
        return None


# ════════════════════════════ AI chỉnh bằng lệnh ════════════════════════════
_FIXED_PROPS = ('x', 'y', 'w', 'h', 'color', 'size', 'align', 'font', 'opacity', 'visible', 'upper', 'fit')


def place(w, h, position, slide_w, slide_h, margin=MARGIN):
    fx, fy = POSITIONS[position]
    return (round(margin + fx * (slide_w - 2 * margin - w), 3),
            round(margin + fy * (slide_h - 2 * margin - h), 3))


def apply_ops(preset, ops, slide_w, slide_h):
    """Áp danh sách lệnh chỉnh thiết kế lên preset {'layout','opts'} (bản sao). Trả (preset, ghi chú).

    Lệnh: {"op":"add","type":"text",...} · {"op":"update","id":..., ...} · {"op":"delete","id":...}
          {"op":"order","id":...,"to":"front|back|up|down"} · {"op":"clear"}
    id có thể là khối cố định: image, avatar, title, info, channel (chỉ sửa vị trí / màu / cỡ / ẩn hiện).
    "position": "top_right"… đặt nhanh theo góc / cạnh slide.
    """
    if isinstance(ops, dict):
        ops = [ops]
    if not isinstance(ops, list) or not ops:
        raise ValueError('ops phải là danh sách lệnh.')
    if len(ops) > 60:
        raise ValueError('Tối đa 60 lệnh một lần.')
    p = copy.deepcopy(preset or {})
    lay = p.setdefault('layout', {})
    opts = p.setdefault('opts', {})
    extras = clean_extras(lay.get('extras'))
    lay['extras'] = extras
    order = draw_order(lay)
    notes = []

    def find(i):
        for e in extras:
            if e['id'] == i or (e.get('name') and e['name'].lower() == str(i).lower()):
                return e
        return None

    for n, op in enumerate(ops, 1):
        if not isinstance(op, dict):
            raise ValueError(f'Lệnh {n} phải là object.')
        kind = str(op.get('op') or ('add' if op.get('type') and not op.get('id') else 'update')).lower()
        body = {k: v for k, v in op.items() if k not in ('op', 'position', 'to')}
        tgt = str(op.get('id') or op.get('target') or '').strip()
        if kind == 'clear':
            extras.clear()
            order = [o for o in order if o in FIXED]
            notes.append('Đã xoá mọi phần tử tự do.')
            continue
        if kind == 'add':
            e = clean_extra({k: v for k, v in body.items() if k != 'id'}, strict=True)
            if op.get('id') and re.fullmatch(r'[A-Za-z0-9_-]{1,24}', str(op['id'])) and not find(op['id']) \
                    and op['id'] not in FIXED:
                e['id'] = str(op['id'])
            if op.get('position'):
                if op['position'] not in POSITIONS:
                    raise ValueError(f'position phải là: {", ".join(POSITIONS)}.')
                e['x'], e['y'] = place(e['w'], e['h'], op['position'], slide_w, slide_h)
            if len(extras) >= MAX_EXTRAS:
                raise ValueError(f'Tối đa {MAX_EXTRAS} phần tử.')
            extras.append(e)
            order.append(e['id'])
            notes.append(f'Thêm {e["type"]} «{e["id"]}».')
            continue
        if not tgt:
            raise ValueError(f'Lệnh {n} ({kind}) cần id của phần tử.')
        if tgt in FIXED:
            c = lay.setdefault(tgt, {})
            if kind == 'delete':
                opts.setdefault('visible', {})[tgt] = False
                notes.append(f'Ẩn {FIXED_LABEL[tgt]}.')
                continue
            if kind == 'order':
                order = _reorder(order, tgt, op.get('to'))
                continue
            for k, v in body.items():
                if k in ('id', 'target'):
                    continue
                if k not in _FIXED_PROPS:
                    raise ValueError(f'{FIXED_LABEL[tgt]} chỉ sửa được: {", ".join(_FIXED_PROPS)}.')
                if k == 'fit':                  # cover = phủ kín khung (cắt viền) | contain = vừa khung (không cắt)
                    s = str(v).strip().lower()
                    if tgt not in ('image', 'avatar') or s not in ('cover', 'contain'):
                        raise ValueError('fit chỉ dùng cho image / avatar, giá trị cover | contain.')
                    if tgt == 'image':
                        c['fit_mode'] = 'fill' if s == 'cover' else 'fit'
                    else:
                        c['fit'] = s
                elif k == 'visible':
                    opts.setdefault('visible', {})[tgt] = bool(v)
                elif k == 'color':
                    if tgt == 'info':
                        lay.setdefault('font', {})['color'] = color(v, allow_auto=True) or '#000000'
                    else:
                        c['color'] = color(v, allow_auto=True)
                elif k in ('x', 'y', 'w', 'h', 'size', 'opacity'):
                    c[k] = _num(k if k != 'size' else 'size', v)
                    if tgt == 'title' and k in ('x', 'w'):
                        c['full_width_on_slide'] = False
                elif k == 'align':
                    c[k] = str(v) if str(v) in ('left', 'center', 'right') else 'left'
                elif k == 'upper':
                    c[k] = bool(v)
                else:
                    c[k] = re.sub(r'[^\w .\-]+', '', str(v or ''), flags=re.U)[:60]
            if op.get('position'):
                if op['position'] not in POSITIONS:
                    raise ValueError(f'position phải là: {", ".join(POSITIONS)}.')
                bx = fixed_box(lay, tgt, slide_w)
                c['x'], c['y'] = place(bx[2], bx[3], op['position'], slide_w, slide_h)
                if tgt == 'title':
                    c['full_width_on_slide'] = False
            notes.append(f'Sửa {FIXED_LABEL[tgt]}.')
            continue
        e = find(tgt)
        if e is None:
            raise ValueError(f'Không có phần tử «{tgt}» (xem autopptx_design action=get).')
        if kind == 'delete':
            extras.remove(e)
            order = [o for o in order if o != e['id']]
            notes.append(f'Xoá «{tgt}».')
        elif kind == 'order':
            order = _reorder(order, e['id'], op.get('to'))
        elif kind in ('update', 'set', 'edit', 'move'):
            merged = clean_extra({**e, **{k: v for k, v in body.items() if k not in ('id', 'target', 'type')}},
                                 strict=True)
            merged['id'] = e['id']
            if op.get('position'):
                if op['position'] not in POSITIONS:
                    raise ValueError(f'position phải là: {", ".join(POSITIONS)}.')
                merged['x'], merged['y'] = place(merged['w'], merged['h'], op['position'], slide_w, slide_h)
            extras[extras.index(e)] = merged
            notes.append(f'Sửa «{tgt}».')
        else:
            raise ValueError(f'op không hợp lệ: {kind} (add, update, delete, order, clear).')
    lay['order'] = [o for o in order if o in FIXED or find(o)]
    lay['order'] = draw_order(lay)
    return p, notes


def _reorder(order, i, to):
    order = [o for o in order]
    if i not in order:
        return order
    k = order.index(i)
    order.pop(k)
    to = str(to or 'front').lower()
    if to == 'back':
        order.insert(0, i)
    elif to == 'up':
        order.insert(min(len(order), k + 1), i)
    elif to == 'down':
        order.insert(max(0, k - 1), i)
    else:
        order.append(i)
    return order


def describe(preset, slide_w, slide_h):
    """Tóm tắt thiết kế cho AI: khổ slide, khối cố định, phần tử tự do, biến, vị trí nhanh."""
    lay = (preset or {}).get('layout') or {}
    opts = (preset or {}).get('opts') or {}
    vis = opts.get('visible') or {}
    els = []
    for n in FIXED:
        if not isinstance(lay.get(n), dict):
            continue
        c = lay[n]
        d = {'id': n, 'kind': 'fixed', 'label': FIXED_LABEL[n],
             'box': [round(v, 2) for v in fixed_box(lay, n, slide_w)], 'visible': vis.get(n, True)}
        if n in ('title', 'channel'):
            d.update(color=c.get('color') or (lay.get('font') or {}).get('color') or '#000000',
                     size=c.get('size'), align=c.get('align', 'left'))
        if n == 'info':
            d['color'] = (lay.get('font') or {}).get('color') or '#000000'
        if n == 'image':
            d['fit'] = 'contain' if c.get('fit_mode') == 'fit' else 'cover'
        if n == 'avatar':
            d['fit'] = 'contain' if c.get('fit') == 'contain' else 'cover'
        els.append(d)
    for e in clean_extras(lay.get('extras')):
        d = {'id': e['id'], 'kind': 'extra', 'type': e['type'], 'box': [e['x'], e['y'], e['w'], e['h']]}
        for k in ('name', 'text', 'src', 'color', 'fill', 'stroke', 'size', 'bold', 'align', 'radius', 'rot',
                  'opacity', 'hidden', 'shadow'):
            if e.get(k) not in (None, '', False, 0) or k in ('color',) and e['type'] == 'text':
                if k in e:
                    d[k] = e[k]
        if e['type'] == 'text':
            d.update(autofit=bool(e.get('autofit', True)), min_size=e.get('min_size'), max_lines=e.get('max_lines'))
        if e['type'] == 'image':
            d['fit'] = e.get('fit') or 'contain'
        els.append(d)
    tf = template_fields(lay)
    return {'slide': {'w': slide_w, 'h': slide_h, 'unit': 'inch', 'size': opts.get('slide_size', '16:9')},
            'order_bottom_to_top': draw_order(lay), 'elements': els,
            'variables': {'{' + k + '}': v for k, v in VARS.items()},
            'fields': {'need_values': tf['placeholders'], 'named': tf['named'],
                       'note': 'need_values = ô tự đặt {…} trong chữ, phải truyền giá trị qua fields khi xuất (không '
                               'truyền thì ô đó để trống); named = phần tử có tên, điền được cả chữ lẫn ảnh (src).'},
            'positions': list(POSITIONS)}


# ════════════════════════════ nhập mẫu từ PPTX ════════════════════════════
def _shapes_flat(shapes, ox=0, oy=0, sx=1.0, sy=1.0):
    """Duyệt shape (kể cả trong group) → (shape, x, y, w, h) theo EMU đã quy đổi toạ độ slide."""
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    for sh in shapes:
        try:
            if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
                xfrm = sh._element.grpSpPr.find(_qn('a:xfrm'))
                ch_off = xfrm.find(_qn('a:chOff')) if xfrm is not None else None
                ch_ext = xfrm.find(_qn('a:chExt')) if xfrm is not None else None
                gx, gy, gw, gh = sh.left or 0, sh.top or 0, sh.width or 1, sh.height or 1
                cx = int(ch_off.get('x')) if ch_off is not None else gx
                cy = int(ch_off.get('y')) if ch_off is not None else gy
                cw = int(ch_ext.get('cx')) if ch_ext is not None and int(ch_ext.get('cx')) else gw
                chh = int(ch_ext.get('cy')) if ch_ext is not None and int(ch_ext.get('cy')) else gh
                k_x, k_y = gw / cw, gh / chh
                yield from _shapes_flat(sh.shapes, ox + sx * (gx - cx * k_x), oy + sy * (gy - cy * k_y),
                                        sx * k_x, sy * k_y)
                continue
        except Exception:
            continue
        if sh.left is None or sh.width is None:
            continue
        yield sh, ox + sx * sh.left, oy + sy * sh.top, sx * sh.width, sy * sh.height


def _first_run_font(sh):
    tf = sh.text_frame
    for p in tf.paragraphs:
        for r in p.runs:
            f = r.font
            col = ''
            try:
                if f.color and f.color.type is not None and f.color.rgb is not None:
                    col = '#' + str(f.color.rgb)
            except Exception:
                col = ''
            return {'font': f.name or '', 'size': f.size.pt if f.size else None, 'bold': bool(f.bold),
                    'italic': bool(f.italic), 'underline': bool(f.underline), 'color': col,
                    'align': {1: 'left', 2: 'center', 3: 'right'}.get(int(p.alignment) if p.alignment else 1, 'left')}
    return {}


def _solid(fmt):
    try:
        if fmt.type == 1 and fmt.fore_color.type is not None:     # MSO_FILL.SOLID
            return '#' + str(fmt.fore_color.rgb)
    except Exception:
        pass
    return ''


def import_pptx(data, slide_no=1, save_image=None, map_photo=True):
    """Đọc một slide của file PPTX làm mẫu.

    save_image(bytes, ext, hint) → path tương đối trong kho ảnh (để phần tử ảnh / nền dùng lại).
    Trả {'slide_size', 'background', 'extras', 'image_box', 'notes', 'slides'}.
    """
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE, MSO_SHAPE
    from .constants import SLIDE_SIZES
    prs = Presentation(io.BytesIO(data))
    n = len(prs.slides)
    if not n:
        raise ValueError('File PPTX không có slide nào.')
    slide_no = max(1, min(n, int(slide_no or 1)))
    slide = prs.slides[slide_no - 1]
    W, H = prs.slide_width or 12192000, prs.slide_height or 6858000
    label = '4:3' if abs(W / H - 4 / 3) < abs(W / H - 16 / 9) else '16:9'
    tw, th = SLIDE_SIZES[label]
    kx, ky = tw / (W / 914400), th / (H / 914400)
    inch = lambda v, k: round(v / 914400 * k, 3)
    notes, extras, pics = [], [], []
    background = ''

    def save(blob, ext, hint):
        return save_image(blob, ext, hint) if save_image else ''

    # nền: ảnh phủ gần kín slide ở slide / layout / master
    def full(x, y, w, h):
        return w * h >= 0.85 * W * H and x <= W * 0.05 and y <= H * 0.05

    for holder in (slide, slide.slide_layout, slide.slide_layout.slide_master):
        if background:
            break
        for sh, x, y, w, h in _shapes_flat(holder.shapes):
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE and full(x, y, w, h):
                try:
                    background = save(sh.image.blob, sh.image.ext, 'nen')
                except Exception:
                    pass
                break
    if not background:
        try:
            fill = slide.background.fill
            if fill.type == 6:   # MSO_FILL.PICTURE: không đọc được trực tiếp — bỏ qua
                notes.append('Nền slide dạng ảnh của theme — chọn lại ảnh nền trong tab Mẫu.')
        except Exception:
            pass
        col = ''
        try:
            col = _solid(slide.background.fill)
        except Exception:
            pass
        if col:
            extras.append(clean_extra({'type': 'rect', 'name': 'Nền màu', 'x': 0, 'y': 0, 'w': tw, 'h': th,
                                       'fill': col, 'locked': True}))

    for sh, x, y, w, h in _shapes_flat(slide.shapes):
        box = {'x': inch(x, kx), 'y': inch(y, ky), 'w': max(0.05, inch(w, kx)), 'h': max(0.02, inch(h, ky))}
        rot = 0
        try:
            rot = round(float(sh.rotation or 0), 1)
        except Exception:
            pass
        st = sh.shape_type
        try:
            if st == MSO_SHAPE_TYPE.PICTURE:
                if full(x, y, w, h):
                    continue
                pics.append((w * h, sh, box, rot))
                continue
            if st == MSO_SHAPE_TYPE.TABLE:
                notes.append('Bỏ qua bảng (dùng «Bảng thông tin» có sẵn).')
                continue
            if st in (MSO_SHAPE_TYPE.CHART, MSO_SHAPE_TYPE.MEDIA):
                continue
            if st == MSO_SHAPE_TYPE.LINE or sh._element.tag.endswith('cxnSp'):
                col, wpt = '#111827', 1.5
                try:
                    col = '#' + str(sh.line.color.rgb)
                    wpt = sh.line.width.pt or 1.5
                except Exception:
                    pass
                extras.append(clean_extra({'type': 'line', **box, 'h': max(0.04, box['h']), 'stroke': col,
                                           'stroke_w': wpt, 'rot': rot}))
                continue
            text = sh.text_frame.text.strip() if getattr(sh, 'has_text_frame', False) and sh.has_text_frame else ''
            fill = _solid(sh.fill) if hasattr(sh, 'fill') else ''
            stroke, swd = '', 0
            try:
                if sh.line.fill.type == 1:
                    stroke, swd = '#' + str(sh.line.color.rgb), sh.line.width.pt or 1
            except Exception:
                pass
            radius = 0
            kind = 'rect'
            try:
                ast = sh.auto_shape_type
                if ast == MSO_SHAPE.OVAL:
                    kind = 'ellipse'
                elif ast == MSO_SHAPE.ROUNDED_RECTANGLE:
                    radius = round(min(50, float(sh.adjustments[0]) * 100), 1) if len(sh.adjustments) else 16
            except Exception:
                pass
            if text:
                f = _first_run_font(sh)
                e = {'type': 'text', **box, 'text': text, 'rot': rot, 'fill': fill, 'stroke': stroke,
                     'stroke_w': swd, 'radius': radius, 'autofit': True,
                     'size': f.get('size') or 18, 'font': f.get('font') or '', 'bold': f.get('bold'),
                     'italic': f.get('italic'), 'underline': f.get('underline'),
                     'color': f.get('color') or '#000000', 'align': f.get('align') or 'left'}
                try:
                    from pptx.enum.text import MSO_ANCHOR
                    e['valign'] = {MSO_ANCHOR.TOP: 'top', MSO_ANCHOR.BOTTOM: 'bottom'}.get(
                        sh.text_frame.vertical_anchor, 'middle')
                except Exception:
                    pass
                e['max_lines'] = max(1, min(20, text.count('\n') + 3))
                extras.append(clean_extra(e))
            elif fill or stroke:
                extras.append(clean_extra({'type': kind, **box, 'fill': fill, 'stroke': stroke,
                                           'stroke_w': swd, 'radius': radius, 'rot': rot}))
        except Exception as ex:
            notes.append(f'Bỏ qua 1 hình ({type(ex).__name__}).')
    image_box = None
    pics.sort(key=lambda t: -t[0])
    for i, (_, sh, box, rot) in enumerate(pics):
        if i == 0 and map_photo:
            image_box = box            # ảnh lớn nhất = vùng ảnh hiện trường
            continue
        try:
            rel = save(sh.image.blob, sh.image.ext, 'logo')
        except Exception:
            rel = ''
        if rel:
            extras.append(clean_extra({'type': 'image', **box, 'src': rel, 'rot': rot, 'fit': 'contain'}))
    if image_box:
        notes.append('Ảnh lớn nhất trên slide được dùng làm vùng ảnh hiện trường.')
    return {'slide_size': label, 'background': background, 'extras': clean_extras(extras)[:MAX_EXTRAS],
            'image_box': image_box, 'notes': notes, 'slides': n, 'slide_no': slide_no}
