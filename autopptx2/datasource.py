"""Nguồn dữ liệu: Excel (openpyxl — không cần pandas), thư mục ảnh, avatar.

Không import Tkinter — mọi hàm gọi được từ worker thread.
"""
import os
import re
import difflib
import textwrap
import threading
import unicodedata
from collections import OrderedDict

from .constants import IMG_EXTS, CODE_SUFFIX_RE


_VI_ASCII = str.maketrans({
    'à': 'a', 'á': 'a', 'ạ': 'a', 'ả': 'a', 'ã': 'a',
    'â': 'a', 'ầ': 'a', 'ấ': 'a', 'ậ': 'a', 'ẩ': 'a', 'ẫ': 'a',
    'ă': 'a', 'ằ': 'a', 'ắ': 'a', 'ặ': 'a', 'ẳ': 'a', 'ẵ': 'a',
    'è': 'e', 'é': 'e', 'ẹ': 'e', 'ẻ': 'e', 'ẽ': 'e',
    'ê': 'e', 'ề': 'e', 'ế': 'e', 'ệ': 'e', 'ể': 'e', 'ễ': 'e',
    'ì': 'i', 'í': 'i', 'ị': 'i', 'ỉ': 'i', 'ĩ': 'i',
    'ò': 'o', 'ó': 'o', 'ọ': 'o', 'ỏ': 'o', 'õ': 'o',
    'ô': 'o', 'ồ': 'o', 'ố': 'o', 'ộ': 'o', 'ổ': 'o', 'ỗ': 'o',
    'ơ': 'o', 'ờ': 'o', 'ớ': 'o', 'ợ': 'o', 'ở': 'o', 'ỡ': 'o',
    'ù': 'u', 'ú': 'u', 'ụ': 'u', 'ủ': 'u', 'ũ': 'u',
    'ư': 'u', 'ừ': 'u', 'ứ': 'u', 'ự': 'u', 'ử': 'u', 'ữ': 'u',
    'ỳ': 'y', 'ý': 'y', 'ỵ': 'y', 'ỷ': 'y', 'ỹ': 'y',
    'đ': 'd',
})


def _norm_header(s):
    """Chuẩn hoá tên cột: bỏ dấu/khoảng trắng/gạch/ngoặc, thường hoá."""
    s = str(s or '').replace('\n', ' ').replace('\r', ' ')
    s = s.casefold().translate(_VI_ASCII)
    s = re.sub(r"[\s_/\-\.,\(\)']+", '', s)
    return s.strip()


# tên cột chuẩn → các biến thể chấp nhận (đã chuẩn hoá)
_COLUMN_ALIASES = {
    'Code_RP': ('coderp', 'codereport', 'reportcode', 'code', 'macode', 'mabaocao', 'marp',
                'rpcode', 'madiadiem', 'madiem', 'storecode', 'storeid',
                'siteid'),
    'Name': ('name', 'ten', 'tendiadiem', 'pointname', 'truong', 'nameofblock',
             'tower'),
    'Location': ('location', 'khuvuc', 'vitri'),
    'Address': ('address', 'diachi', 'addressmới', 'addressmoi',
                'addressdetail', 'addressdetaill'),
    'Ward': ('ward', 'phuong', 'wardmới', 'wardmoi'),
    'City': ('city', 'thanhpho', 'citymới', 'citymoi'),
    'District': ('district', 'quan', 'quanhuyen', 'distcũ', 'distcu', 'distold', 'dist',
                 'districtcu', 'districtold'),
    'Channel': ('channel', 'chanel', 'kenh', 'kenhquangcao', 'kenhqc',
                'advertisingchannel', 'adchannel', 'saleschannel'),
    'Type': ('type', 'hinhthuc', 'format'),
    'Size': ('size', 'kichthuoc', 'inch', 'inches'),
    'GP_Size': ('gpsize', 'sizegp', 'kichthuocgp', 'giantpostersize'),
    'Note': ('note', 'notes', 'ghichu'),
    'Except': ('except', 'exceptbrand', 'exceptbrandcantadvertised'),
    'DP': ('dp', 'digitalposter', 'digitalposterinsideelevator',
           'digitalposterfrontofelevator'),
    'LCD': ('lcd', 'lcdfrontofelevator', 'lcdothers'),
    'GP': ('gp', 'giantposterinsideelevator', 'giantposteroutsidegroundfloor',
           'giantposteroutsideparkingfloor', 'giantposterstudyautox2forsale'),
    'GP_Inside': ('gpinside', 'qtyofgpinside', 'giantposterinsideelevator'),
    'GP_Ground': ('gpground', 'qtyofgpground', 'giantposteroutsidegroundfloor'),
    'GP_Facilities': ('gpfacilities', 'qtyofgpfacilitiesfloor'),
    'GP_Parking': ('gpparking', 'qtyofgpparkingfloor',
                   'giantposteroutsideparkingfloor'),
    'GP_Study': ('gpstudy', 'giantposterstudy', 'giantposterstudyautox2forsale'),
    'GP_Floor': ('gpfloor', 'qtyofgpstay', 'qtyofgpotherfloor'),
    'DS': ('ds', 'digitalposterothersdigitalstandee', 'digitalstandee'),
    'DPS': ('dps', 'digitalposterstair'),
    'DPF': ('dpf', 'digitalposterinfontoffloor', 'dpfdigitalposterinfontoffloor'),
    'LED': ('led',),
    'TrafficDay': ('trafficday', 'trafficngay'),
    'TrafficWeek': ('trafficweek', 'traffictuan', 'trafficwk'),
    'Quantity': ('quantity', 'soluong', 'qty'),
}
_GP_WORDS = (
    (('inside',), 'GP_Inside'),
    (('ground',), 'GP_Ground'),
    (('facilit', 'tienich'), 'GP_Facilities'),
    (('parking', 'guixe'), 'GP_Parking'),
    (('study',), 'GP_Study'),
    (('stay', 'otherfloor', 'randomfloor'), 'GP_Floor'),
)
_NOT_QTY_WORDS = ('size', 'inch', 'kichthuoc', 'note', 'ghichu', 'type', 'loai')
# "Q.ty of Floor (For Giant Poster Available)" là số tầng, không phải GP.
_NOT_SCREEN_PREFIX = (
    'qtyoffloor', 'qtyofapartment', 'qtyoflift', 'qtyofelevator', 'residenttraffic',
    'visitor', 'impression', 'seats', 'quantityofroom', 'star', 'positionbooking',
)


def _keyword_column(n):
    """Cột không khớp đúng tên alias — đoán theo từ khoá.

    BD hay thêm ghi chú vào tiêu đề ("Qty of GP Parking floor (Tầng gửi xe)",
    "Address (mới)"), nên không thể liệt kê hết biến thể.
    """
    if n.startswith(('trafficday', 'trafficngay')):
        return 'TrafficDay'
    if n.startswith(('trafficweek', 'trafficwk', 'traffictuan')):
        return 'TrafficWeek'
    if n.startswith(('district', 'distold', 'distcu', 'quanhuyen')):
        return 'District'
    if n.startswith(('address', 'diachi')):
        return 'Address'
    if n.startswith(('ward', 'phuong')):
        return 'Ward'
    if n.startswith('city'):
        return 'City'
    if n.startswith(_NOT_SCREEN_PREFIX) or any(w in n for w in _NOT_QTY_WORDS):
        return None
    if 'giantposter' in n or n.startswith('qtyofgp'):
        # Lấy từ khoá xuất hiện SỚM nhất: "Qty of GP stay (Đã trừ các tầng gửi xe … tiện ích)"
        # là GP tầng ở, phần ghi chú phía sau nhắc tới tầng khác không được thắng.
        hits = [(n.find(w), canon) for words, canon in _GP_WORDS for w in words if w in n]
        if hits:
            return min(hits)[1]
        return 'GP' if 'giantposter' in n else None
    if 'digitalposter' in n:
        if 'stair' in n:
            return 'DPS'
        if 'floor' in n and ('infont' in n or 'infront' in n):
            return 'DPF'
        if 'standee' in n:
            return 'DS'
        return 'DP'
    if 'standee' in n:
        return 'DS'
    if n.startswith('lcd'):
        return 'LCD'
    if n.startswith('led'):
        return 'LED'
    return None


# Cột số tool cố ý bỏ qua — cột số khác chưa nhận được sẽ bị cảnh báo khi nạp file.
_IGNORED_NUM_EXACT = ('no', 'stt', 'nam', 'year', 'zip')
_IGNORED_NUM_PREFIX = _NOT_SCREEN_PREFIX + (
    'qtygpofap', 'total', 'tong', 'lat', 'lng', 'lon', 'kinhdo', 'vido', 'phone', 'sdt',
    'stt', 'uptime', 'region', 'lift', 'room', 'apartment', 'floor', 'canho', 'sotang',
    'thangmay', 'phong',
)
# Ô Total của nhóm số màn (ô cha đã gộp) — dùng đối chiếu khi nạp file.
_TOTAL_PARENTS = ('quantity', 'soluong', 'positionbooking')
_TOTAL_HEADERS = ('qtygpofap', 'totalscreen', 'totalscreens', 'tongman', 'tongsoman')
# Master gộp cả trường vào một dòng (ĐH Quốc Gia CS2 ~1000 màn); số traffic /
# impression rơi nhầm cột thì lên hàng chục nghìn.
_MAX_SCREENS_PER_ROW = 1500

_QTY_KEYS = (
    'DP', 'LCD', 'GP', 'DS', 'DPS', 'DPF', 'LED',
    'GP_Inside', 'GP_Ground', 'GP_Facilities', 'GP_Parking', 'GP_Study', 'GP_Floor',
)
_NUMERIC_KEYS = _QTY_KEYS + ('TrafficDay', 'TrafficWeek', 'Quantity')
_FORM_COLS = (
    ('DPS', 'DPS'),
    ('DP', 'DP'),
    ('DS', 'DS'),
    ('DPF', 'DPF'),
    ('LCD', 'LCD'),
    ('GP', 'GP'),
    ('LED', 'LED'),
)
# Ký hiệu vị trí GP như bản cũ (cũng là hậu tố tên ảnh): GPI trong thang, GPG tầng
# trệt, GPF tiện ích, GPP gửi xe, GPS study. VD "9 (3 GPI, 3 GPG, 3 GPP)".
_GP_FORM_COLS = (
    ('GP_Inside', 'GPI'),
    ('GP_Ground', 'GPG'),
    ('GP_Facilities', 'GPF'),
    ('GP_Parking', 'GPP'),
    ('GP_Study', 'GPS'),
    ('GP_Floor', 'GP tầng'),
)
_FILL_KEYS = ('Code_RP', 'Name', 'Address', 'District', 'Channel',
              'Ward', 'City', 'TrafficDay', 'TrafficWeek', 'Type', 'Quantity')
_SUBHEADER_HINTS = ('led', 'digitalposter', 'giantposter', 'lcdfront', 'dpf',
                    'digitalstandee')
# Tiêu đề 2 tầng (List CF): ô con chỉ có nghĩa khi đọc kèm ô cha đã gộp.
_GROUPED_SUBHEADERS = (
    ('quantity', 'total', 'Quantity'),
    ('soluong', 'total', 'Quantity'),
    ('traffic', 'day', 'TrafficDay'),
    ('traffic', 'ngay', 'TrafficDay'),
    ('traffic', 'week', 'TrafficWeek'),
    ('traffic', 'tuan', 'TrafficWeek'),
)
_HEADER_CODE_VALUES = (
    'reportcode', 'coderp', 'codereport', 'code', 'name',
    'mabaocao', 'macode', 'storecode',
)


def _one_line(v, first_line=False):
    """Ô Excel nhiều dòng → một dòng.

    Tên (first_line=True): chỉ lấy dòng đầu — BD hay ghi thêm mô tả dưới tên trường
    («ĐẠI HỌC QUỐC GIA … CƠ SỞ 2 (KHU B)\\n- Với hơn 40 Block nhà…»), không phải tên điểm.
    Địa chỉ / quận…: nối các dòng bằng dấu cách, bỏ dấu phẩy thừa ở cuối.
    """
    s = str(v if v is not None else '')
    if first_line:
        s = next((ln for ln in s.splitlines() if ln.strip()), '')
    s = re.sub(r'\s+', ' ', s).strip()
    return s.rstrip(' ,;') if not first_line else s


def _is_blank(v):
    if v is None:
        return True
    if isinstance(v, float) and v != v:      # NaN
        return True
    return str(v).strip() == ''


def clean(v):
    """None/NaN → chuỗi rỗng; số nguyên dạng float → int."""
    if _is_blank(v):
        return ''
    if isinstance(v, float) and v.is_integer():
        return int(v)
    return v


# Tỉnh/thành Bắc → Nam (Sales + BD). Khóa đã bỏ dấu.
_CITY_NS = (
    'ha giang', 'cao bang', 'bac kan', 'tuyen quang', 'lao cai', 'dien bien',
    'lai chau', 'son la', 'yen bai', 'hoa binh', 'thai nguyen', 'lang son',
    'quang ninh', 'bac giang', 'phu tho', 'vinh phuc', 'bac ninh', 'ha noi',
    'hai duong', 'hai phong', 'hung yen', 'thai binh', 'ha nam', 'nam dinh',
    'ninh binh',
    'thanh hoa', 'nghe an', 'ha tinh', 'quang binh', 'quang tri', 'hue',
    'da nang', 'quang nam', 'quang ngai', 'binh dinh', 'phu yen', 'khanh hoa',
    'gia lai', 'kon tum', 'dak lak', 'dak nong', 'lam dong',
    'ninh thuan', 'binh thuan', 'phan thiet',
    'binh phuoc', 'tay ninh', 'binh duong', 'dong nai', 'ba ria vung tau',
    'ho chi minh',
    'long an', 'tien giang', 'ben tre', 'tra vinh', 'vinh long', 'dong thap',
    'an giang', 'kien giang', 'can tho', 'hau giang', 'soc trang', 'bac lieu',
    'ca mau',
)
_CITY_INDEX = {name: i for i, name in enumerate(_CITY_NS)}
_CITY_STRIP = re.compile(
    r'^(thanh pho|tinh|tp\.?)\s+', re.IGNORECASE)
_CITY_ALIAS = {
    'hcm': 'ho chi minh',
    'tphcm': 'ho chi minh',
    'tp hcm': 'ho chi minh',
    'sai gon': 'ho chi minh',
    'hn': 'ha noi',
    'ha noi': 'ha noi',
    'thanh pho hue': 'hue',
    'ba ria - vung tau': 'ba ria vung tau',
    'brvt': 'ba ria vung tau',
    'vung tau': 'ba ria vung tau',
    'da lat': 'lam dong',
    'nha trang': 'khanh hoa',
    'binh tri thien': 'hue',
}


def _norm_place(val):
    """Chuẩn hoá tên địa danh — KHÔNG quy về tỉnh như norm_city."""
    s = str(clean(val) or '').strip().casefold().translate(_VI_ASCII)
    s = _CITY_STRIP.sub('', s)
    return re.sub(r'[\s_\-./]+', ' ', s).strip()


def norm_city(city):
    """Tên tỉnh/thành để sắp xếp: bỏ dấu, bỏ tiền tố TP/Tỉnh."""
    s = _norm_place(city)
    return _CITY_ALIAS.get(s, s)


def is_province_name(val):
    """True nếu đúng tên một tỉnh/thành (Đà Nẵng, Hồ Chí Minh).

    'Vũng Tàu', 'Nha Trang', 'Đà Lạt' là TP thuộc tỉnh → False, vì ghi ở
    cột District là hợp lệ, không được coi là dữ liệu lệch.
    """
    return _norm_place(val) in _CITY_INDEX


def city_sort_key(city):
    """(có_tên, thứ_tự Bắc→Nam, tên). Thành phố trống xếp cuối."""
    key = norm_city(city)
    if not key:
        return (1, 999, '')
    return (0, _CITY_INDEX.get(key, 800), key)


def place_is_city(val):
    """True nếu giá trị là tên tỉnh/thành, không phải quận/phường."""
    key = norm_city(val)
    return bool(key) and key in _CITY_INDEX


def place_is_code(val):
    """True nếu ô địa lý bị dính mã Report Code (VD: VINHOMES…BLOCK…)."""
    s = str(val or '').strip()
    if len(s) < 10 or ' ' in s:
        return False
    compact = re.sub(r'[^A-Za-z0-9]', '', s)
    return len(compact) >= 10 and compact.isalnum() and compact.upper() == compact


def sanitize_place_fields(rec):
    """Sửa District/City lệch: quận bị ghi tên tỉnh, City bị dính mã điểm."""
    if not rec:
        return rec
    city = str(clean(rec.get('City')) or '').strip()
    dist = str(clean(rec.get('District')) or '').strip()
    if place_is_code(city):
        rec['City'] = ''
        city = ''
    if not dist:
        return rec
    if is_province_name(dist):
        # District ghi tên tỉnh → sai cấp. Lấy Ward làm quận nếu Ward dùng được.
        ward = str(clean(rec.get('Ward')) or '').strip()
        if not city:
            rec['City'] = dist
        if ward and not is_province_name(ward) and not place_is_code(ward):
            rec['District'] = ward
        else:
            rec['District'] = ''
    elif place_is_city(dist) and city and norm_city(dist) != norm_city(city):
        # VD District 'Vũng Tàu' nhưng City lại là tỉnh khác → lệch.
        rec['District'] = ''
    return rec


def normalize_qty_show(show=None):
    """{LCD/DP/DS/GP/…: bool} — mặc định hiện hết loại màn trên ô Quantity."""
    out = {key: True for key in _QTY_SHOW_ORDER}
    if isinstance(show, dict):
        for key, val in show.items():
            ku = str(key or '').strip().upper()
            if ku in out:
                out[ku] = bool(val)
    return out


def sort_codes_by_city(codes, by_code, merged=None):
    """Mã ảnh / Code_RP theo tỉnh-thành Bắc → Nam, rồi quận, tên."""
    codes = list(codes or [])
    by_code = by_code or {}
    if merged is None:
        merged = build_merged_groups(by_code)

    def key(code):
        row, _, _ = match_row(code, by_code, merged)
        row = row or {}
        return (
            city_sort_key(row.get('City')),
            str(clean(row.get('District')) or '').casefold(),
            str(clean(row.get('Name')) or '').casefold(),
            str(code or '').upper(),
        )

    return sorted(codes, key=key)


def order_groups_by_city(groups, by_code, merged=None):
    """OrderedDict nhóm ảnh theo tỉnh/thành (Sales + BD)."""
    groups = groups or {}
    codes = sort_codes_by_city(groups.keys(), by_code, merged)
    return OrderedDict((c, groups[c]) for c in codes if c in groups)


def sort_codes_by_list_order(codes, excel_rows, by_code, merged=None):
    """Mã ảnh theo thứ tự dòng trên FILE TỔNG / MASTER (STT list)."""
    codes = list(codes or [])
    by_code = by_code or {}
    if merged is None:
        merged = build_merged_groups(by_code)
    order = {}
    for i, r in enumerate(excel_rows or []):
        c = str(clean(r.get('Code_RP'))).strip().upper()
        if c and c not in order:
            order[c] = i

    def key(code):
        row, mcode, _ = match_row(code, by_code, merged)
        code_rp = str(clean((row or {}).get('Code_RP') or mcode or code)).strip().upper()
        return (order.get(code_rp, 999999), str(code or '').upper())

    return sorted(codes, key=key)


def order_groups(groups, by_code, merged=None, excel_rows=None, sort_mode='city',
                 order_rows=None):
    """Sắp nhóm ảnh: city = Bắc→Nam; list = thứ tự Excel (list up riêng hoặc FILE TỔNG)."""
    groups = groups or {}
    rows_for_sort = order_rows if order_rows else excel_rows
    if sort_mode == 'list':
        codes = sort_codes_by_list_order(groups.keys(), rows_for_sort, by_code, merged)
    else:
        codes = sort_codes_by_city(groups.keys(), by_code, merged)
    return OrderedDict((c, groups[c]) for c in codes if c in groups)


def geo_field_values(rows, field='City'):
    """Danh sách tỉnh hoặc quận duy nhất từ Excel (đã sort)."""
    seen, out = set(), []
    for r in rows or []:
        v = str(clean(r.get(field)) or '').strip()
        if not v:
            continue
        k = v.casefold()
        if k in seen:
            continue
        seen.add(k)
        out.append(v)
    return sorted(out, key=lambda s: s.casefold())


def filter_groups_by_geo(groups, by_code, merged=None, city=None, district=None,
                         all_cities='Tất cả tỉnh', all_districts='Tất cả quận',
                         channel=None, all_channels='Tất cả kênh'):
    """Lọc nhóm ảnh theo City / District / Channel trên Excel."""
    groups = groups or {}
    ch_key = str(channel or '').strip()
    use_ch = bool(ch_key and ch_key != all_channels)
    use_city = bool(city and city != all_cities)
    use_dist = bool(district and district != all_districts)
    if not use_ch and not use_city and not use_dist:
        return OrderedDict(groups)
    if merged is None:
        merged = build_merged_groups(by_code or {})
    out = OrderedDict()
    city_key = norm_city(city) if use_city else ''
    dist_key = str(district or '').strip().casefold() if use_dist else ''
    for code, paths in groups.items():
        row, _, kind = match_row(code, by_code or {}, merged)
        row = row or {}
        if use_ch:
            if kind == 'none' or str(clean(row.get('Channel')) or '').strip() != ch_key:
                continue
        if city_key and norm_city(row.get('City')) != city_key:
            continue
        if dist_key and str(clean(row.get('District')) or '').strip().casefold() != dist_key:
            continue
        out[code] = paths
    return out


def scope_by_channel(by_code, channel=None, all_channels='Tất cả kênh'):
    """Thu hẹp bảng mã Excel về 1 kênh — dùng cho QA / Overview.

    Việc KHỚP ảnh vẫn chạy trên bảng đầy đủ, nếu không ảnh sai kênh sẽ mất
    tên/địa chỉ. Chỉ phần đối chiếu 'list chưa có ảnh' mới cần bó theo kênh.
    """
    ch = str(channel or '').strip()
    if not by_code or not ch or ch == all_channels:
        return OrderedDict(by_code or {})
    return OrderedDict(
        (k, v) for k, v in by_code.items()
        if str(clean((v or {}).get('Channel')) or '').strip() == ch)


def drop_off_groups(groups, off_codes):
    """Bỏ nhóm ảnh thuộc cửa hàng tạm off trên hệ thống — không xuất slide."""
    groups = groups or {}
    off = {str(c).strip().upper() for c in (off_codes or ()) if str(c).strip()}
    if not off:
        return OrderedDict(groups)
    out = OrderedDict()
    for code, paths in groups.items():
        key = str(code or '').strip().upper()
        base, _sfx = strip_place_suffix(key)
        if key in off or (base and str(base).strip().upper() in off):
            continue
        out[code] = paths
    return out


def group_export_chunks(groups, by_code, merged, split_by, excel_rows=None):
    """Chia nhóm theo tỉnh/quận để xuất nhiều file. split_by: none|city|district."""
    groups = groups or {}
    if not split_by or split_by == 'none':
        return {'': groups}
    if merged is None:
        merged = build_merged_groups(by_code or {})
    chunks = OrderedDict()
    for code, paths in groups.items():
        row, _, _ = match_row(code, by_code or {}, merged)
        row = row or {}
        if split_by == 'district':
            key = str(clean(row.get('District')) or 'Khác').strip() or 'Khác'
        else:
            key = str(clean(row.get('City')) or 'Khác').strip() or 'Khác'
        chunks.setdefault(key, OrderedDict())[code] = paths
    return chunks


def fmt_num(v):
    """Hiển thị số có phân tách hàng nghìn; chuỗi giữ nguyên."""
    v = clean(v)
    if isinstance(v, int):
        return f"{v:,}"
    if isinstance(v, float):
        return f"{v:,.1f}"
    return str(v)


def to_qty(v):
    if _is_blank(v):
        return 0
    try:
        return int(float(str(v).strip()))
    except (ValueError, TypeError):
        return 0


class ExcelSource:
    """Đọc file .xlsx/.xlsm bằng openpyxl (nhanh, không kéo theo pandas)."""

    def __init__(self):
        self.path = None
        self.mtime = None
        self.rows = []           # list[dict] khoá chuẩn Code_RP, Name, ...
        self.off_rows = []       # cửa hàng tạm off trên hệ thống
        self.off_codes = set()
        self.source_sheets = []
        self.off_sheets = []
        self.error = None
        self.warnings = []       # kiểm tra lúc nạp: lệch cột Total, cột lạ, dòng lệch cột

    @staticmethod
    def sheet_kind(title):
        """list | off | deleted | other — sheet cửa hàng tạm off / xoá khỏi list."""
        t = (title or '').casefold()
        if any(k in t for k in ('xoá khỏi', 'xoa khoi', 'xóa khỏi')):
            return 'deleted'
        if any(k in t for k in (
                'off trên hệ thống', 'off tren he thong',
                'cửa hàng off', 'cua hang off',
                'ap off', 'tạm off', 'tam off')):
            return 'off'
        if any(k in t for k in (
                'mẫu list', 'mau list', 'hướng dẫn', 'huong dan',
                'note màu', 'note mau', 'leader edit')):
            return 'other'
        if t.strip() in ('số 1', 'so 1'):
            return 'other'
        if 'list' in t:
            return 'list'
        return 'other'

    @staticmethod
    def _is_copy_sheet(title, listed_titles):
        t = (title or '').strip()
        if not re.search(r'[\(\[]\s*\d+\s*[\)\]]\s*$', t):
            return False
        base = re.sub(r'\s*[\(\[]\s*\d+\s*[\)\]]\s*$', '', t).strip().casefold()
        return any((x or '').strip().casefold() == base for x in listed_titles)

    @classmethod
    def _data_sheets(cls, wb):
        """Sheet List đang bán + sheet cửa hàng tạm off. Không lấy Summary/Xoá."""
        listed, offs = [], []
        for ws in wb.worksheets:
            kind = cls.sheet_kind(ws.title)
            if kind == 'list':
                listed.append(ws)
            elif kind == 'off':
                offs.append(ws)
        titles = [ws.title for ws in listed]
        listed = [ws for ws in listed if not cls._is_copy_sheet(ws.title, titles)]
        if not listed and wb.worksheets:
            first = wb.worksheets[0]
            if cls.sheet_kind(first.title) == 'other':
                listed = [first]
        return listed, offs

    def load(self, path):
        """Đọc file — gọi từ worker thread. Trả True nếu thành công."""
        from openpyxl import load_workbook
        self.path = path
        self.rows, self.off_rows, self.source_sheets, self.off_sheets = [], [], [], []
        self.off_codes, self.error = set(), None
        self.warnings = []
        try:
            self.mtime = os.path.getmtime(path)
            wb = load_workbook(path, read_only=True, data_only=True)
            listed, offs = self._data_sheets(wb)
            for ws in listed:
                chunk = self._worksheet_rows(ws)
                for rec in chunk:
                    rec['_SourceSheet'] = ws.title
                    rec['_SiteStatus'] = 'on'
                    if not str(rec.get('Channel') or '').strip():
                        rec['Channel'] = self._channel_from_sheet(ws.title)
                self._audit_sheet(ws.title, chunk)
                self.rows.extend(chunk)
                if chunk:
                    self.source_sheets.append(ws.title)
            for ws in offs:
                chunk = self._worksheet_rows(ws)
                for rec in chunk:
                    rec['_SourceSheet'] = ws.title
                    rec['_SiteStatus'] = 'off'
                    if not str(rec.get('Channel') or '').strip():
                        rec['Channel'] = self._channel_from_sheet(ws.title)
                    if not str(rec.get('Note') or '').strip():
                        rec['Note'] = 'TẠM OFF'
                    code = str(rec.get('Code_RP') or '').strip().upper()
                    if code:
                        self.off_codes.add(code)
                self._audit_sheet(ws.title, chunk)
                self.off_rows.extend(chunk)
                if chunk:
                    self.off_sheets.append(ws.title)
            wb.close()
            file_ch = self._channel_from_path(path)
            if file_ch == 'Building Premium':
                for rec in list(self.rows) + list(self.off_rows):
                    ch = str(rec.get('Channel') or '').strip().casefold()
                    if not ch or ch in ('building', 'digital building'):
                        rec['Channel'] = 'Building Premium'
            if self.off_codes:
                self.rows = [
                    r for r in self.rows
                    if str(r.get('Code_RP') or '').strip().upper() not in self.off_codes
                ]
            if not self.rows and not self.off_rows:
                self.error = "Không tìm thấy dòng tiêu đề chứa cột Code_RP."
                return False
            if not self.rows and self.off_rows:
                self.error = (
                    f"File chỉ có {len(self.off_rows)} cửa hàng tạm off — không còn điểm đang bán.")
                return False
            return True
        except Exception as e:
            self.error = str(e)
            return False

    def load_compare_list(self, path):
        """Đọc file đối chiếu / list kênh — cùng quy tắc sheet List như ``load``."""
        ok = self.load(path)
        if not ok and not self.error:
            self.error = "Không tìm thấy dữ liệu Code_RP trong các sheet danh sách."
        return ok

    def _worksheet_rows(self, ws):
        """Chuẩn hoá các dòng dữ liệu từ một worksheet."""
        all_rows = list(ws.iter_rows(values_only=True))
        audit = {'unmapped': {}, 'shifted': []}
        self._last_audit = audit
        header_idx, header_map = None, None
        head_row = sub_row = None
        for i, row in enumerate(all_rows[:15]):
            cand = self._map_columns(row, require_code=True)
            if not cand:
                continue
            header_idx, header_map, head_row = i, cand, row
            if i + 1 < len(all_rows) and self._looks_like_subheader(all_rows[i + 1]):
                sub_row = all_rows[i + 1]
                header_map = self._merge_subheader(header_map, row, sub_row)
                header_idx = i + 1
            header_map = self._fill_implied_columns(header_map, row)
            break
        if header_map is None:
            return []
        rows, prev = [], {}
        skip_next = False
        data_rows = all_rows[header_idx + 1:]
        num_cols = self._numeric_columns(data_rows)
        total_idx = self._total_column(head_row, sub_row)
        watch = self._watch_columns(header_map, head_row, sub_row, total_idx)
        for j, row in enumerate(data_rows):
            if skip_next:
                skip_next = False
                continue
            remap = self._map_columns(row, require_code=True)
            code_idx = next((i for i, k in (remap or {}).items() if k == 'Code_RP'), None)
            header_cell = ''
            if remap and code_idx is not None and row and code_idx < len(row):
                header_cell = row[code_idx]
            if remap and self._is_header_code(header_cell):
                header_map = dict(remap)
                head_row, sub_row = row, None
                nxt = data_rows[j + 1] if j + 1 < len(data_rows) else None
                if nxt is not None and self._looks_like_subheader(nxt):
                    sub_row = nxt
                    header_map = self._merge_subheader(header_map, row, nxt)
                    skip_next = True
                header_map = self._fill_implied_columns(header_map, row)
                total_idx = self._total_column(head_row, sub_row)
                watch = self._watch_columns(header_map, head_row, sub_row, total_idx)
                prev = {}
                continue
            rec = self._row_record(row, header_map)
            has_code = bool(str(rec.get('Code_RP') or '').strip())
            has_loc = bool(str(clean(rec.get('Location') or '')).strip())
            has_qty = any(to_qty(rec.get(k)) > 0 for k in _QTY_KEYS)
            if not (has_code or has_loc or has_qty):
                continue
            # Nhãn khu vực ghi vào cột mã ("HOTEL AND RESORT IN HA NOI").
            if (has_code and not has_qty and ' ' in str(rec.get('Code_RP')).strip()
                    and _is_blank(rec.get('Name')) and _is_blank(rec.get('Address'))):
                continue
            # Dòng tổng phụ ("Total Hung Yen", hoặc chỉ toàn số không nhãn) không có
            # mã riêng: ghép vào điểm phía trên sẽ cộng đôi số màn.
            if not has_code and (self._numbers_only(row) or any(
                    self._is_total_label(v) for v in row if isinstance(v, str))):
                continue
            # Ô gộp chỉ kéo quận/phường trong cùng tỉnh — sang tỉnh khác là ô trống thật.
            other_city = (not _is_blank(rec.get('City')) and not _is_blank(prev.get('City'))
                          and norm_city(rec.get('City')) != norm_city(prev.get('City')))
            for k in _FILL_KEYS:
                if other_city and k in ('District', 'Ward'):
                    continue
                if _is_blank(rec.get(k)) and not _is_blank(prev.get(k)):
                    rec[k] = prev[k]
            code = str(rec.get('Code_RP') or '').strip()
            if self._is_header_code(code) or code.lower() == 'nan':
                continue
            if self._is_total_label(code) or self._is_total_label(rec.get('Name')):
                continue
            if self._is_total_label(rec.get('Channel')):
                rec['Channel'] = ''
            for k in ('Name', 'City', 'District', 'Address', 'Channel'):
                if k in rec:
                    rec[k] = _one_line(clean(rec.get(k)), first_line=(k == 'Name'))
            if code:
                rec['Code_RP'] = code
                excel_row = header_idx + j + 2
                if self._row_shifted(row, header_map, num_cols):
                    # Số ở dòng lệch cột là cột khác (traffic, số căn hộ…) — bỏ, không đoán.
                    for k in _NUMERIC_KEYS:
                        rec[k] = 0 if k in _QTY_KEYS else ''
                    audit['shifted'].append(excel_row)
                else:
                    if total_idx is not None and total_idx < len(row):
                        rec['_SheetTotal'] = row[total_idx]
                    for idx, label in watch.items():
                        v = row[idx] if idx < len(row) else None
                        if isinstance(v, (int, float)) and not isinstance(v, bool) and v > 0:
                            audit['unmapped'][label] = audit['unmapped'].get(label, 0) + 1
                rec['_ExcelRow'] = excel_row
                rows.append(rec)
                prev = rec
        return rows

    @staticmethod
    def _numbers_only(row):
        if any(isinstance(v, str) and v.strip() for v in row or ()):
            return False
        return sum(1 for v in row or () if isinstance(v, (int, float)) and v) >= 2

    @staticmethod
    def _long_text(v):
        if not isinstance(v, str) or len(v.strip()) < 3:
            return False
        try:
            float(v.strip().replace(',', ''))
            return False
        except ValueError:
            return True

    @classmethod
    def _numeric_columns(cls, rows):
        """Cột phần lớn là số — chữ trong các cột này là dấu hiệu dòng lệch cột."""
        nums, texts = {}, {}
        for row in rows:
            for idx, v in enumerate(row or ()):
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    nums[idx] = nums.get(idx, 0) + 1
                elif cls._long_text(v):
                    texts[idx] = texts.get(idx, 0) + 1
        return {i for i, n in nums.items() if n >= 5 and n > texts.get(i, 0)}

    @classmethod
    def _row_shifted(cls, row, header_map, num_cols):
        hits = 0
        for idx in num_cols:
            key = header_map.get(idx)
            if key is not None and key not in _NUMERIC_KEYS:
                continue
            if idx < len(row or ()) and cls._long_text(row[idx]):
                hits += 1
                if hits >= 2:
                    return True
        return False

    @staticmethod
    def _total_column(header_row, sub_row):
        """Cột Total số màn của chính file (Quantity of → Total, Q.ty GP of AP…)."""
        parent = ''
        for idx in range(len(sub_row or ())):
            if header_row and idx < len(header_row) and not _is_blank(header_row[idx]):
                parent = _norm_header(header_row[idx])
            if _norm_header(sub_row[idx]) in ('total', 'tong') and parent.startswith(_TOTAL_PARENTS):
                return idx
        for idx, cell in enumerate(header_row or ()):
            if _norm_header(cell) in _TOTAL_HEADERS:
                return idx
        return None

    @staticmethod
    def _watch_columns(header_map, header_row, sub_row, total_idx):
        """{index: nhãn} các cột có tiêu đề nhưng tool chưa nhận và không thuộc
        danh sách bỏ qua — có số ở đây thường là loại màn mới BD vừa thêm."""
        def ignored(n):
            return n in _IGNORED_NUM_EXACT or n.startswith(_IGNORED_NUM_PREFIX)

        out = {}
        width = max(len(header_row or ()), len(sub_row or ()))
        for idx in range(width):
            if idx in header_map or idx == total_idx:
                continue
            head = header_row[idx] if header_row and idx < len(header_row) else None
            sub = sub_row[idx] if sub_row and idx < len(sub_row) else None
            names = [n for n in (_norm_header(head), _norm_header(sub)) if n]
            if not names or any(ignored(n) for n in names):
                continue
            label = sub if not _is_blank(sub) else head
            out[idx] = ' '.join(str(label).split())[:60]
        return out

    def _audit_sheet(self, title, chunk):
        """Cảnh báo khi số màn đọc ra lệch cột Total của file, có cột số lạ
        hoặc dòng lệch cột — đổi mẫu Excel không được âm thầm ra số sai."""
        info = getattr(self, '_last_audit', None) or {}
        name = (title or '').strip()
        checked, bad, huge = 0, [], []
        shifted = list(info.get('shifted') or [])
        for rec in chunk:
            want = rec.pop('_SheetTotal', None)
            row_no = rec.pop('_ExcelRow', None)
            if not isinstance(want, (int, float)) or isinstance(want, bool):
                got = screen_qty(rec)
                if got > _MAX_SCREENS_PER_ROW:
                    huge.append((rec.get('Code_RP'), got))
                continue
            checked += 1
            got, want = screen_qty(rec), to_qty(want)
            if got == want:
                continue
            if got > max(3 * want, want + 50):
                # Lệch cột toàn số (traffic rơi vào cột GP) — không có chữ để bắt ở bước đọc.
                for k in _NUMERIC_KEYS:
                    rec[k] = 0 if k in _QTY_KEYS else ''
                shifted.append(row_no)
            else:
                bad.append((rec.get('Code_RP'), got, want, row_no))
        if bad:
            code, got, want, row_no = bad[0]
            self.warnings.append(
                f'{name}: {len(bad)}/{checked} dòng có số màn khác cột Total của file '
                f'(vd {code} dòng {row_no}: tool cộng {got}, file ghi {want}).')
        if huge:
            code, got = max(huge, key=lambda x: x[1])
            self.warnings.append(
                f'{name}: {len(huge)} dòng có số màn bất thường (>{_MAX_SCREENS_PER_ROW}/dòng, '
                f'vd {code}: {got}) — thường do lệch cột khi gộp file, cần kiểm tra lại.')
        cols = info.get('unmapped') or {}
        if cols:
            self.warnings.append(
                f'{name}: có cột số tool chưa nhận — '
                + ', '.join(f'«{k}»' for k in cols) + '.')
        shifted = sorted(n for n in shifted if n)
        if shifted:
            self.warnings.append(
                f'{name}: {len(shifted)} dòng lệch cột so với tiêu đề '
                f'(dòng {shifted[0]}–{shifted[-1]}) — đã bỏ số màn/traffic các dòng này, '
                'cần thêm dòng tiêu đề đúng trong file.')

    @staticmethod
    def _merge_subheader(header_map, header_row, sub_row):
        """Thêm cột từ dòng tiêu đề phụ. Ô con chung chung (Total/Day/Week)
        lấy nghĩa theo ô cha gần nhất bên trái — ô gộp chỉ ghi ở cột đầu."""
        header_map = dict(header_map or {})
        for idx, key in ExcelSource._map_columns(sub_row, require_code=False).items():
            header_map.setdefault(idx, key)
        used = set(header_map.values())
        parent = ''
        for idx in range(len(sub_row or [])):
            if header_row and idx < len(header_row) and not _is_blank(header_row[idx]):
                parent = _norm_header(header_row[idx])
            child = _norm_header(sub_row[idx])
            if not child or idx in header_map:
                continue
            for p_key, c_key, canon in _GROUPED_SUBHEADERS:
                if child == c_key and parent.startswith(p_key) and canon not in used:
                    header_map[idx] = canon
                    used.add(canon)
                    break
        return header_map

    @staticmethod
    def _is_header_code(v):
        return _norm_header(v) in _HEADER_CODE_VALUES

    @staticmethod
    def _is_total_label(v):
        return str(v or '').replace(' ', '').casefold().startswith('total')

    @staticmethod
    def _fill_implied_columns(header_map, header_row=None):
        """File W01 để trống tiêu đề Name / Chanel cạnh Report Code."""
        header_map = dict(header_map or {})
        used = set(header_map.values())
        code_idx = next((i for i, k in header_map.items() if k == 'Code_RP'), None)
        if code_idx is None:
            return header_map

        def _blank_at(idx):
            if header_row is None or idx < 0 or idx >= len(header_row):
                return True
            return _is_blank(header_row[idx])

        if 'Name' not in used and (code_idx + 1) not in header_map and _blank_at(code_idx + 1):
            header_map[code_idx + 1] = 'Name'
        if ('Channel' not in used and code_idx > 0
                and (code_idx - 1) not in header_map and _blank_at(code_idx - 1)):
            header_map[code_idx - 1] = 'Channel'
        return header_map

    @staticmethod
    def _channel_from_path(path):
        stem = os.path.splitext(os.path.basename(path or ''))[0].casefold()
        if 'premium' in stem and 'building' in stem:
            return 'Building Premium'
        return ''

    @staticmethod
    def _channel_from_sheet(title):
        t = (title or '').casefold()
        if '30 shine' in t or '30shine' in t:
            return 'Beauty Salon (30Shine)'
        if 'beauty' in t or 'salon' in t:
            return 'Beauty Salon'
        if 'coffee' in t or 'milk' in t:
            return 'Coffee & Milk Tea'
        if 'fastfood' in t or 'fast food' in t:
            return 'Fastfood'
        if 'hotel' in t or 'resort' in t:
            return 'Hotel & Resort'
        if 'university' in t:
            return 'University'
        if 'premium' in t:
            return 'Building Premium'
        if 'building' in t:
            return 'Building'
        return ''

    @staticmethod
    def _map_columns(row, require_code=True):
        """{index: tên chuẩn}. require_code=True thì phải có Code_RP."""
        if not row:
            return {} if not require_code else None
        found = {}
        for idx, cell in enumerate(row):
            n = _norm_header(cell)
            if not n:
                continue
            for canon, aliases in _COLUMN_ALIASES.items():
                if n == canon.lower() or n in aliases:
                    found[idx] = canon
                    break
            else:
                canon = _keyword_column(n)
                if canon:
                    found[idx] = canon
        if require_code:
            return found if 'Code_RP' in found.values() else None
        return found

    @staticmethod
    def _looks_like_subheader(row):
        texts = [_norm_header(c) for c in (row or []) if c]
        if not texts:
            return False
        if any(t in ('coderp', 'codereport') for t in texts):
            return False
        return any(any(h in t for h in _SUBHEADER_HINTS) for t in texts)

    @staticmethod
    def _row_record(row, header_map):
        rec = {}
        for idx, key in header_map.items():
            val = row[idx] if row and idx < len(row) else None
            if key in _QTY_KEYS:
                rec[key] = to_qty(rec.get(key)) + to_qty(val)
                continue
            if key in rec and not _is_blank(rec.get(key)):
                continue
            rec[key] = val
        return sanitize_place_fields(rec)

    @staticmethod
    def _map_header(row):
        """Nếu `row` là dòng tiêu đề → {index: tên chuẩn}, ngược lại None."""
        return ExcelSource._map_columns(row, require_code=True)

    def channels(self):
        seen = []
        for r in self.rows:
            c = str(clean(r.get('Channel'))).strip()
            if c and c not in seen:
                seen.append(c)
        return sorted(seen)

    def by_code(self, channel=None, include_off=False):
        """{CODE (hoa): row đại diện} — lọc theo kênh nếu có.

        Nhiều dòng cùng mã (từng khu / loại màn) được cộng số lượng vào dòng đầu.
        include_off=True: thêm cửa hàng tạm off để nhận ảnh cũ.
        """
        groups = OrderedDict()
        source = list(self.rows)
        if include_off:
            source.extend(self.off_rows)
        for r in source:
            if channel:
                if str(clean(r.get('Channel'))).strip().casefold() != channel.casefold():
                    continue
            groups.setdefault(r['Code_RP'].upper(), []).append(r)
        out = {}
        for key, rs in groups.items():
            head = dict(rs[0])
            for qk in _QTY_KEYS:
                head[qk] = sum(to_qty(x.get(qk)) for x in rs)
            if _is_blank(head.get('Quantity')):
                for x in rs[1:]:
                    if not _is_blank(x.get('Quantity')):
                        head['Quantity'] = x.get('Quantity')
                        break
            out[key] = head
        return out

    def rows_of(self, code, channel=None):
        """Mọi dòng Excel cùng mã (từng khu vực / loại màn)."""
        key = str(code or '').strip().upper()
        if not key:
            return []
        out = []
        for r in list(self.rows) + list(self.off_rows):
            if str(r.get('Code_RP') or '').strip().upper() != key:
                continue
            if channel:
                if str(clean(r.get('Channel'))).strip().casefold() != channel.casefold():
                    continue
            out.append(r)
        return out


def looks_like_order_list(path, source_sheets=None):
    """File xếp slide kiểu List CF.xlsx / University List.xlsx — không phải FILE TỔNG Wxx."""
    stem = os.path.splitext(os.path.basename(path or ''))[0].strip().casefold()
    if stem.startswith('w') and re.match(r'w\d+', stem.replace(' ', '')):
        return False
    if 'golden 2026' in stem or 'standard_master' in stem or 'all_channels' in stem:
        return False
    return (stem.startswith('list') or stem.endswith('list')
            or ' list' in f' {stem} ')


def inspect_excel(path):
    """Đọc nhanh file list chuẩn — không đụng UI. Trả dict kiểm tra."""
    src = ExcelSource()
    if not src.load(path):
        return {'ok': False, 'error': src.error or 'Không đọc được Excel.'}
    found = set()
    for r in src.rows:
        found.update(r.keys())
    recommended = ('Name', 'Address', 'District', 'Location', 'Channel',
                   'LCD', 'DP', 'DS', 'GP', 'DPS', 'TrafficDay', 'TrafficWeek')
    missing = [k for k in recommended if k not in found]
    sample = []
    for r in src.rows[:8]:
        sample.append(str(r.get('Code_RP') or ''))
    return {
        'ok': True,
        'n': len(src.rows),
        'channels': src.channels(),
        'found': [k for k in ('Code_RP',) + recommended if k in found],
        'missing': missing,
        'sample_codes': sample,
        'prefer_list_order': looks_like_order_list(path, src.source_sheets),
        'source_sheets': list(src.source_sheets),
        'n_off': len(src.off_rows),
        'off_sheets': list(src.off_sheets),
        'warnings': list(src.warnings),
        'error': '',
    }


# ════════════════════════════════════════════════════════════
#  Ảnh & avatar
# ════════════════════════════════════════════════════════════
# Hậu tố vị trí dán trên tên file — không thuộc Code_RP.
# GP*: decal GP từng mặt/tầng (GPI trong thang, GPG đất, GPF tiện ích/mặt thang,
# GPP gửi xe, GPS study). LCD/DP/DS/LED cùng kiểu đặt tên.
# Ví dụ CDCONGNGHETHUDUCGPG.jpg → CDCONGNGHETHUDUC.
_PLACE_SUFFIX_RE = re.compile(
    r'[\s_\-\.]?('
    r'GPSTUDY|GPINSIDE|GPGROUND|GPFACILITIES|GPPARKING|'
    r'DPS|DPF|LCD|LED|'
    r'GP[\s._-]?[SGPIF]|'
    r'GPS|GPG|GPF|GPI|GPP|GP|'
    r'DS|DP'
    r')\d*$',
    re.IGNORECASE,
)
_PLACE_BASE_MIN = 5


def strip_place_suffix(code):
    """Bỏ hậu tố vị trí (GPG/GPF/GPI…). Trả (mã gốc, hậu tố)."""
    raw = str(code or '').strip()
    if not raw:
        return '', ''
    m = _PLACE_SUFFIX_RE.search(raw)
    if not m:
        return raw, ''
    base = raw[:m.start()]
    if len(base) < _PLACE_BASE_MIN:
        return raw, ''
    return base, raw[m.start():]


def split_image_stem(stem):
    """'SCHOOLGPF (2)' → ('SCHOOL', 'GPF (2)')."""
    stem = str(stem or '')
    copy = ''
    m = CODE_SUFFIX_RE.search(stem)
    if m:
        copy = m.group(1)
        stem = stem[:m.start()]
    base, place = strip_place_suffix(stem)
    return base, f'{place}{copy}'


def image_group_code(path):
    """Mã nhóm ảnh từ tên file: bỏ (1)/_1 và hậu tố GP/LCD…"""
    stem = os.path.splitext(os.path.basename(str(path or '')))[0]
    base, _extra = split_image_stem(stem)
    return base


class ImageLibrary:
    """Quét một hoặc nhiều thư mục ảnh, nhóm theo mã. Đường dẫn tuyệt đối."""

    def __init__(self):
        self.folders = []
        self.recursive = True
        self._cache = None          # (sig, groups)

    def set_folder(self, folder):
        """Tương thích cũ: một thư mục."""
        self.set_folders([folder] if folder else [], recursive=self.recursive)

    def set_folders(self, folders, recursive=True):
        seen, out = set(), []
        for f in folders or []:
            if not f:
                continue
            p = os.path.normpath(f)
            key = os.path.normcase(p)
            if key in seen or not os.path.isdir(p):
                continue
            seen.add(key)
            out.append(p)
        self.folders = out
        self.recursive = bool(recursive)
        self._cache = None

    def add_folder(self, folder, recursive=None):
        if recursive is not None:
            self.recursive = bool(recursive)
        folders = list(self.folders)
        folders.append(folder)
        self.set_folders(folders, recursive=self.recursive)

    def remove_folder(self, folder):
        key = os.path.normcase(os.path.normpath(folder or ''))
        self.set_folders(
            [f for f in self.folders if os.path.normcase(f) != key],
            recursive=self.recursive)

    def _sig(self):
        parts = []
        for f in self.folders:
            try:
                parts.append((f, os.path.getmtime(f), self.recursive))
            except Exception:
                parts.append((f, None, self.recursive))
        return tuple(parts)

    def _iter_images(self):
        seen = set()
        for folder in self.folders:
            try:
                if self.recursive:
                    walker = ((r, files) for r, _d, files in os.walk(folder))
                else:
                    walker = ((folder, os.listdir(folder)),)
                for root, files in walker:
                    for fn in files:
                        if not fn.lower().endswith(IMG_EXTS):
                            continue
                        path = os.path.join(root, fn)
                        key = os.path.normcase(os.path.normpath(path))
                        if key in seen:
                            continue
                        seen.add(key)
                        yield path
            except Exception:
                continue

    def groups(self):
        """OrderedDict {mã: [đường dẫn tuyệt đối]} theo thứ tự tên."""
        sig = self._sig()
        if self._cache and self._cache[0] == sig:
            return self._cache[1]
        g = OrderedDict()
        for path in sorted(self._iter_images(), key=lambda p: os.path.basename(p).casefold()):
            code = image_group_code(path)
            if not code:
                continue
            g.setdefault(code, []).append(path)
        self._cache = (sig, g)
        return g

    def invalidate(self):
        """Bỏ cache nhóm — gọi sau khi đổi tên file trên đĩa."""
        self._cache = None

    def group_paths(self, code):
        return list(self.groups().get(code, []))

    @property
    def folder(self):
        return self.folders[0] if self.folders else None


# Hậu tố tên file avatar — quy ước V1: {Code_RP}, {Code_RP}A, {Code_RP}AA, {Code_RP}_Ava
_AVATAR_FILE_SUF = re.compile(r'(_Ava|AA|A)$', re.IGNORECASE)
# Alias mã block/tháp → ảnh avatar của mã gốc (giống V1, không phải fuzzy).
_AVATAR_BASE_RE = re.compile(
    r'(BLOCK|THAP|SANH|KHOI|FLAT|TOWER).*$', re.IGNORECASE)
# Phần tháp/block/zone trên mã ảnh — bỏ đi còn mã toà (dùng khi list chỉ có mã toà).
_TOWER_PART_RE = re.compile(r'(BLOCK|THAP|SANH|KHOI|FLAT|TOWER|ZONE).*$', re.IGNORECASE)
# Ảnh đánh số khi tải/chép: "X_9.jpg", "X (2).JPG", "XA~1.jpg" → cùng mã X.
_AVATAR_PHOTO_NO = re.compile(r'(\s*\(\d+\)|_\d+|~\d+|\s+)+$')
# Mã gần giống chỉ để LẤY ỨNG VIÊN; nhận hay không do _avatar_fuzzy_ok quyết định.
_AVATAR_FUZZY_CUTOFF = 0.8
# Mã ngắn (CT2A, B5) chỉ nhận khớp đúng: lệch 1 ký tự là sang toà khác.
_AVATAR_FUZZY_MIN_LEN = 8


def _avatar_alnum(s):
    s = unicodedata.normalize('NFD', str(s or '').upper().replace('Đ', 'D'))
    s = ''.join(ch for ch in s if unicodedata.category(ch) != 'Mn')
    return re.sub(r'[^A-Z0-9]', '', s)


def _edit_distance(a, b, limit=2):
    """Levenshtein, dừng sớm khi chắc chắn > limit."""
    if abs(len(a) - len(b)) > limit:
        return limit + 1
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        cur = [i] + [0] * len(b)
        for j, cb in enumerate(b, 1):
            cur[j] = min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (ca != cb))
        if min(cur) > limit:
            return limit + 1
        prev = cur
    return prev[-1]


def _avatar_fuzzy_ok(code, cand):
    """Nhận ảnh gần giống chỉ khi chắc là CÙNG điểm (lỗi chính tả / block bên cạnh).

    Cùng 2 ký tự đầu (HL ≠ PL), cùng dãy số của phần toà (B5 ≠ B4, CS3 ≠ CS2),
    phần toà lệch tối đa 1 ký tự. Phần BLOCK/THÁP/SẢNH được phép khác (block bên cạnh).
    """
    k, c = _avatar_alnum(code), _avatar_alnum(cand)
    if not k or not c or k[:2] != c[:2]:
        return False
    kb = _avatar_alnum(_AVATAR_BASE_RE.sub('', str(code).upper())) or k
    cb = _avatar_alnum(_AVATAR_BASE_RE.sub('', str(cand).upper())) or c
    if re.findall(r'\d+', kb) != re.findall(r'\d+', cb):
        return False
    if kb == cb:
        return True
    if min(len(kb), len(cb)) < _AVATAR_FUZZY_MIN_LEN:
        return False
    return _edit_distance(kb, cb, 1) <= 1


class AvatarIndex:
    """Tìm avatar theo Code_RP: khớp chính xác, chuẩn hoá (bỏ dấu/gạch),
    hậu tố tên file, alias BLOCK/THÁP, rồi gần giống (difflib 0.87).

    Không có file và không có tên gần giống → None. Không lấy ảnh đầu thư mục.
    """

    def __init__(self):
        self.folder = None
        self._exact = {}
        self._loose = {}
        self._aliases = {}
        self._keys = ()
        # Nhớ kết quả find(): điểm không có avatar khớp đúng tên phải dò gần đúng
        # qua ~6.000 tên (~25 ms/lần), mà mỗi lần chuyển điểm gọi 2 lần.
        self._memo = {}

    def set_aliases(self, mapping):
        """Bảng alias tùy chọn: {mã_tìm: mã_file}. Không ghi đè khớp chính xác."""
        aliases = {}
        for src, dst in (mapping or {}).items():
            a, b = str(src or '').strip().upper(), str(dst or '').strip().upper()
            if a and b:
                aliases[a] = b
        self._aliases = aliases
        self._memo = {}

    def set_folder(self, folder):
        # Dựng bảng mới vào biến cục bộ rồi gán một lần: luồng nền đang find()
        # sẽ không đọc phải bảng dựng dở.
        exact, loose = {}, {}

        def put(stem, path):
            exact.setdefault(stem, path)
            lk = _avatar_alnum(stem)
            if lk:
                loose.setdefault(lk, path)

        found = []
        if folder and os.path.isdir(folder):
            try:
                # Duyệt theo thứ tự tên: hai ảnh cùng mã luôn chọn cùng một file.
                for root, dirs, files in os.walk(folder):
                    dirs.sort(key=str.casefold)
                    for fn in sorted(files, key=str.casefold):
                        if not fn.lower().endswith(IMG_EXTS):
                            continue
                        stem = os.path.splitext(fn)[0].strip().upper()
                        if stem:
                            found.append((stem, os.path.join(root, fn)))
            except Exception:
                pass
        def variants(s):
            out = []
            if s.endswith('AA'):                 # {Code}A với mã kết thúc bằng A (BLOCKA)
                out.append(s[:-1])
            out.append(_AVATAR_FILE_SUF.sub('', s).strip())
            return [v for v in out if v]

        # Ưu tiên theo tầng, tầng trước không bị tầng sau chiếm mã:
        # 1) tên đúng ("SUNVIEWRUBYA.jpg" không chiếm mã của "SUNVIEWRUBY.jpg"),
        # 2) tên ảnh avatar theo quy ước {Code}A / {Code}_Ava,
        # 3) ảnh đánh số khi tải về ("X (8).JPG", "X_15.JPG").
        for stem, p in found:
            put(stem, p)
        for stem, p in found:
            for v in variants(stem):
                put(v, p)
        for stem, p in found:
            plain = _AVATAR_PHOTO_NO.sub('', stem).strip()
            if plain and plain != stem:
                put(plain, p)
                for v in variants(plain):
                    put(v, p)
        self.folder = folder
        self._exact, self._loose, self._keys = exact, loose, tuple(exact)
        self._memo = {}

    def _lookup(self, key, exact=None, loose=None):
        if not key:
            return None
        exact = self._exact if exact is None else exact
        loose = self._loose if loose is None else loose
        p = exact.get(key)
        if p:
            return p
        return loose.get(_avatar_alnum(key))

    def find(self, code):
        if not code:
            return None
        key = str(code).strip().upper()
        if not key:
            return None
        # Chụp một lần: set_folder() ở luồng khác chỉ thay object, không sửa tại chỗ.
        exact, loose, keys = self._exact, self._loose, self._keys
        aliases, memo = self._aliases, self._memo
        if key in memo:
            return memo[key]
        seen = set()
        todo = [key]
        alias = aliases.get(key)
        if alias:
            todo.append(alias)
        base = _AVATAR_BASE_RE.sub('', key).strip()
        if base and base != key:
            todo.append(base)
            alias2 = aliases.get(base)
            if alias2:
                todo.append(alias2)
        found = None
        for k in todo:
            if k in seen:
                continue
            seen.add(k)
            found = self._lookup(k, exact, loose)
            if found:
                break
        if not found:
            for cand in difflib.get_close_matches(
                    key, keys, n=8, cutoff=_AVATAR_FUZZY_CUTOFF):
                if _avatar_fuzzy_ok(key, cand):
                    found = exact[cand]
                    break
        memo[key] = found
        return found

    def resolve(self, *codes):
        """Thử lần lượt các mã (ảnh, Code_RP Excel). Mã trống bỏ qua."""
        for c in codes:
            p = self.find(c)
            if p:
                return p
        return None


# ════════════════════════════════════════════════════════════
#  Khớp mã ảnh ↔ Excel
# ════════════════════════════════════════════════════════════
# Kênh Building Premium đặt tên ảnh RÚT GỌN (AKARICITY) trong khi Excel tách
# block (AKARICITYBLOCKAK1..). Suy ngược từ Code_RP để nối hai bên.
_BLOCK_SUFFIX = re.compile(
    r'^(.*?)(BLOCK.*|THAP\d+.*|VP[A-Z]?\d*|SKY\d+|SF\d+|S[AO]\d+|AK\d+|CS\d+)$')
_MERGE_CHANNELS = {'building premium'}
_SUM_COLS = ('LCD', 'DP', 'DS', 'GP', 'TrafficDay', 'TrafficWeek')


def build_merged_groups(by_code):
    """{MÃ_RÚT_GỌN: [rows]} cho kênh cần gộp block."""
    merged = {}
    for k, row in by_code.items():
        ch = str(clean(row.get('Channel'))).strip().casefold()
        if ch not in _MERGE_CHANNELS:
            continue
        m = _BLOCK_SUFFIX.match(k)
        root = m.group(1) if m else ''
        if len(root) >= 5 and root != k:
            merged.setdefault(root, []).append(row)
    for k in list(merged):
        if k in by_code:            # mã thật luôn thắng
            del merged[k]
    return merged


def merge_rows(rows):
    """Gộp nhiều block thành MỘT dòng: cộng số liệu, lấy phần chung của tên."""
    codes = [str(r.get('Code_RP', '') or '').strip().upper() for r in rows]
    base = dict(rows[0])
    base['_merged_codes'] = codes
    if len(rows) == 1:
        return base
    for c in _SUM_COLS:
        total = 0
        for r in rows:
            try:
                v = r.get(c)
                total += 0 if _is_blank(v) else float(v)
            except Exception:
                pass
        base[c] = int(total)
    qty_vals = [to_qty(r.get('Quantity')) for r in rows
                if not _is_blank(r.get('Quantity'))]
    if qty_vals:
        base['Quantity'] = sum(qty_vals)
    names = [str(r.get('Name', '') or '').strip() for r in rows if r.get('Name')]
    if names:
        common = os.path.commonprefix(names).rstrip(' -–—_')
        common = re.sub(r'\s+(Block|Tháp|Thap|Zone|Toà|Toa|Khu)\s*\w*$', '',
                        common, flags=re.IGNORECASE).strip()
        base['Name'] = common if len(common) >= 4 else names[0]
    return base


def build_photo_rename_plan(groups, mapping):
    """Lập kế hoạch đổi tên file theo {mã cũ: mã mới}.

    Giữ hậu tố vị trí (GPG/GPF…) + ' (2)' / '_2' và phần mở rộng.
    Không ghi đè file đã có. groups: {mã: [đường dẫn tuyệt đối]}.
    Trả (plan, conflicts) — mỗi phần tử (src, dst).
    """
    plan, conflicts = [], []
    planned = set()
    for old, new in (mapping or {}).items():
        old = str(old or '').strip()
        new = str(new or '').strip()
        if not old or not new:
            continue
        for src in groups.get(old, []) or []:
            folder = os.path.dirname(src)
            fn = os.path.basename(src)
            base, ext = os.path.splitext(fn)
            _code, extra = split_image_stem(base)
            new_fn = '{}{}{}'.format(new, extra, ext)
            if new_fn == fn:
                continue
            dst = os.path.join(folder, new_fn)
            key = os.path.normcase(os.path.normpath(dst))
            if os.path.exists(dst) or key in planned:
                conflicts.append((src, dst))
            else:
                plan.append((src, dst))
                planned.add(key)
    return plan, conflicts


# Nhớ kết quả khớp mã theo từng bảng mã Excel. Mỗi lần bấm lọc, app gọi
# match_row cho CÙNG một mã ~8 lần (sắp xếp, QA, overview, đếm slide); mã sai
# chính tả phải dò gần đúng qua ~2.000 dòng (~4 ms/lần), nên không nhớ lại thì
# mỗi click đơ hơn 1 giây. Khoá theo id của by_code/merged và GIỮ tham chiếu tới
# chính 2 dict đó, để id không bị tái dùng cho dict khác; len() chặn trường hợp
# dict bị thêm dòng sau khi đã nhớ.
_MATCH_LOCK = threading.Lock()
_MATCH_STATES = OrderedDict()
_MATCH_STATES_MAX = 8


def _match_state(by_code, merged):
    merged = merged or None
    key = (id(by_code), id(merged) if merged is not None else 0)
    n = len(by_code)
    with _MATCH_LOCK:
        st = _MATCH_STATES.get(key)
        if (st is not None and st['by_code'] is by_code
                and st['merged'] is merged and st['n'] == n):
            _MATCH_STATES.move_to_end(key)
            return st
        pool = [k for k, r in by_code.items()
                if str((r or {}).get('_SiteStatus') or '').strip().casefold() != 'off']
        st = {'by_code': by_code, 'merged': merged, 'n': n,
              'pool': pool or list(by_code), 'hits': {}}
        _MATCH_STATES[key] = st
        while len(_MATCH_STATES) > _MATCH_STATES_MAX:
            _MATCH_STATES.popitem(last=False)
        return st


def _match_slow(key, by_code, merged, pool):
    base, sfx = strip_place_suffix(key)
    base = str(base or '').strip().upper()
    if sfx and base in by_code:
        return by_code[base], base, 'exact'
    if merged and key in merged:
        return merge_rows(merged[key]), key, 'merged'
    if merged and sfx and base in merged:
        return merge_rows(merged[base]), base, 'merged'
    # Ảnh đặt tên theo tháp/block (HANHOMESBLUESTARBLOCKT1A, ECOHOME1BLOCKE2) mà list chỉ có
    # mã toà (Building Premium): bỏ phần BLOCK/THÁP/SẢNH/ZONE → mã toà. Quy tắc cố định, không đoán.
    for k in (key, base):
        tower = _TOWER_PART_RE.sub('', k or '').strip()
        if tower and tower != k and tower in by_code \
                and str((by_code[tower] or {}).get('_SiteStatus') or '').strip().casefold() != 'off':
            return by_code[tower], tower, 'exact'
    # Premium chỉ có mã toà; ảnh cũ đặt theo tháp kiểu THESUNAVENUESO3, CT7DUONGNOIA:
    # mã toà Premium dài nhất là phần đầu mã ảnh, phần còn lại là ký hiệu tháp ngắn (≤6).
    best = ''
    for c, r in by_code.items():
        if len(c) > len(best) and len(c) >= 6 and key.startswith(c) and 0 < len(key) - len(c) <= 6 \
                and str((r or {}).get('Channel') or '') == 'Building Premium' \
                and str((r or {}).get('_SiteStatus') or '').strip().casefold() != 'off':
            best = c
    if best:
        return by_code[best], best, 'exact'
    # Gần đúng chỉ khi chắc là cùng điểm (cùng đầu mã, cùng số, lệch ≤1 ký tự) — như avatar.
    # Trước đây DHLUATCS9 lấy thông tin ĐH Luật CS3, B5CAUGIAY lấy B4CAUGIAY…
    for k in ([key] + ([base] if sfx and base else [])):
        for c in difflib.get_close_matches(k, pool, n=5, cutoff=0.84):
            if not _avatar_fuzzy_ok(k, c):
                continue
            row = by_code[c]
            if str((row or {}).get('_SiteStatus') or '').strip().casefold() == 'off':
                return {}, None, 'none'
            return row, c, 'fuzzy'
    return {}, None, 'none'


def match_row(code, by_code, merged=None):
    """Khớp mã ảnh với dòng Excel.

    Trả (row|{}, mã_khớp|None, loại) — loại: exact | merged | fuzzy | none.
    """
    if not by_code:
        return {}, None, 'none'
    key = str(code or '').strip().upper()
    if not key:
        return {}, None, 'none'
    if key in by_code:
        return by_code[key], key, 'exact'
    st = _match_state(by_code, merged)
    hit = st['hits'].get(key)
    if hit is None:
        hit = _match_slow(key, by_code, st['merged'], st['pool'])
        st['hits'][key] = hit
    row, mcode, kind = hit
    if kind == 'merged':
        row = dict(row)       # dòng gộp là bản sao riêng — giữ đúng hành vi cũ
    elif kind == 'none':
        row = {}
    return row, mcode, kind


# ════════════════════════════════════════════════════════════
#  Khối Thông tin — dựng chung cho preview & export
# ════════════════════════════════════════════════════════════
def screen_parts(row, show=None):
    """[(số, nhãn)] các loại màn > 0. `show` ẩn LCD/DP/GP nếu user tắt."""
    row = row or {}
    allowed = normalize_qty_show(show)
    out = []
    gp_parts = []
    if allowed.get('GP', True):
        for key, lab in _GP_FORM_COLS:
            n = to_qty(row.get(key))
            if n > 0:
                gp_parts.append((n, lab))
    is_building = 'building' in str(clean(row.get('Channel'))).strip().casefold()
    # Building's generic LCD/GP fields are legacy aggregates (LCD is often
    # lifts and GP is the AP total), so placement-level GP is authoritative.
    # Digital Building DP/DS are real screens and stay.
    if is_building and gp_parts:
        for key, lab in _FORM_COLS:
            if key in ('LCD', 'GP') or not allowed.get(key, True):
                continue
            n = to_qty(row.get(key))
            if n > 0:
                out.append((n, lab))
        return out + gp_parts
    for key, lab in _FORM_COLS:
        if not allowed.get(key, True):
            continue
        n = to_qty(row.get(key))
        if n > 0:
            out.append((n, lab))
    if not out:
        out = gp_parts
    return out


def screen_qty(row, show=None):
    """Số màn tại điểm: LCD + DP + GP + DS (+ DPS/DPF/LED nếu có).

    Không dùng cột Quantity — list khách sạn thường ghi số phòng vào đó.
    `show` ẩn loại đã tắt (cùng quy tắc Quantity).
    """
    parts = screen_parts(row, show)
    total = sum(n for n, _ in parts)
    if total <= 0:
        total = to_qty((row or {}).get('so_man_slot'))
    return total


_GP_LABELS = {'GP'} | {lab for _k, lab in _GP_FORM_COLS}


def required_photos(row, types=None, gp_full=False):
    """Số ẢNH cần để nghiệm thu 1 điểm (kiểm tra thiếu ảnh / ô «THIẾU ẢNH»).

    Màn TIVI (LCD, DP, DS, LED…): mỗi màn 1 ảnh. Màn GP (khung poster, kể cả GP_Inside / GP_Study…): thực tế chụp
    ĐẠI DIỆN — điểm có GP chỉ cần 1 ảnh, trừ khi gp_full (chiến dịch ghi rõ «100% GP» / người dùng yêu cầu).
    `types`: chỉ tính các loại màn này (thư mục «DP LCD», «GP»…); None = mọi loại.
    """
    t = {str(x).upper() for x in (types or []) if x}
    show = {k: (not t or k in t) for k in _QTY_SHOW_ORDER}
    parts = screen_parts(row, show)
    tv = sum(n for n, lab in parts if lab not in _GP_LABELS)
    gp = sum(n for n, lab in parts if lab in _GP_LABELS)
    if tv <= 0 and gp <= 0:
        return 0 if t else screen_qty(row, show)
    return int(tv + (gp if gp_full else min(gp, 1)))


_PLAN_TYPE_RE = re.compile(r'(?<![A-Z0-9])(DP|LCD|GP|DS|LED)(?![A-Z0-9])')


def plan_percent(name):
    """Tỉ lệ chụp nghiệm thu trong tên thư mục chiến dịch → (tỉ lệ chung | None, {loại màn: tỉ lệ}).

    «Rohto - Ms. Mai - 100%» → (100, {}); «Activate Game - 100% DP, LCD, 20% GP» → (100, {DP: 100, LCD: 100,
    GP: 20}); «Unipass - 10%, Add ngày thứ 2» → (10, {}).
    """
    up = unicodedata.normalize('NFD', str(name or '')).upper()
    up = ''.join(ch for ch in up if unicodedata.category(ch) != 'Mn').replace('Đ', 'D')
    ms = list(re.finditer(r'(\d{1,3}(?:[.,]\d+)?)\s*%', up))
    if not ms:
        return None, {}
    overall, by = None, {}
    for i, m in enumerate(ms):
        p = float(m.group(1).replace(',', '.'))
        seg = up[m.end(): ms[i + 1].start() if i + 1 < len(ms) else len(up)]
        seg = re.split(r'\s-\s|_', seg)[0]
        ts = _PLAN_TYPE_RE.findall(seg)
        for t in ts:
            by[t] = p
        if not ts:
            overall = p
    if overall is None:
        overall = max(by.values())
    return overall, by


_ORDER_CODE_HEADS = ('report code', 'code report', 'code_rp', 'code rp', 'ma rp', 'ma report', 'code_report')
_ORDER_NO_HEADS = ('no', 'no.', 'stt', 'so thu tu', 'n0')


def _plain_head(v):
    t = unicodedata.normalize('NFD', str(v or '')).replace('đ', 'd').replace('Đ', 'D')
    return re.sub(r'\s+', ' ', ''.join(ch for ch in t if unicodedata.category(ch) != 'Mn')).strip().lower()


def _col_index(spec):
    """«A» → 0, «AB» → 27; None nếu không phải chữ cái cột Excel."""
    t = str(spec or '').strip().upper()
    if not re.fullmatch(r'[A-Z]{1,3}', t):
        return None
    n = 0
    for ch in t:
        n = n * 26 + (ord(ch) - 64)
    return n - 1


# Từ khoá cách đánh số (không phải chữ cột / tên cột của list)
NUMBER_KEYWORDS = ('', 'no', 'stt', 'list', 'seq', 'lien_tuc', 'group', 'nhom', 'per_group', 'none', 'khong', 'off',
                   'export', 'slide', 'xuat')
NUMBER_EXPORTED = ('export', 'slide', 'xuat')      # 1, 2, 3… chỉ các điểm ĐƯỢC XUẤT (không nhảy số)


def number_entries(entries, mode='no'):
    """Đánh số lại theo yêu cầu: 'no' giữ số list; 'seq' 1, 2, 3… theo thứ tự list; 'group' đánh lại từ 1 mỗi nhóm;
    'none' không đánh số. Trả danh sách mới (không sửa bản gốc)."""
    m = str(mode or 'no').strip().lower()
    if m not in ('seq', 'lien_tuc', 'group', 'nhom', 'per_group', 'none', 'khong', 'off'):
        return [dict(e) for e in entries]        # 'no' / cột A… / tên cột: giữ số đã đọc từ cột đó
    out, k, last, kg = [], 0, object(), 0
    for e in entries:
        e = dict(e)
        k += 1
        if e.get('group') != last:
            last, kg = e.get('group'), 0
        kg += 1
        e['no'] = None if m in ('none', 'khong', 'off') else (kg if m in ('group', 'nhom', 'per_group') else k)
        out.append(e)
    return out


def read_order_list(path, sheets=None, number='no'):
    """List bán hàng gửi khách → thứ tự điểm + số «No.» + nhóm, ĐÚNG như file Excel.

    Đọc mọi sheet có cột mã RP («Report Code», «Code Report», «Code_RP», «Mã RP» — không lấy «BD Code») theo thứ
    tự sheet trong file; dòng tiêu đề nhóm («COFFEE SHOP AND MILK TEA IN HO CHI MINH») thành `group`; bỏ dòng
    «Total…»; điểm nhiều dòng (mỗi khu một dòng) tính một lần; mã lặp ở sheet sau bỏ qua.
    → [{'code', 'no', 'group', 'sheet'}]. `no` = số trong cột No./STT (None nếu dòng không ghi số).
    `number`: 'no' (mặc định, cột No./STT) | chữ cột Excel ('A', 'B'…) hoặc tên cột tiêu đề → lấy số / chữ ở cột đó |
    'seq' (liên tục 1, 2, 3…) | 'group' (đánh lại từ 1 mỗi nhóm) | 'none'.
    """
    kw = str(number or '').strip().lower() in NUMBER_KEYWORDS
    num_col_letter = None if kw else _col_index(number)
    num_head = _plain_head(number) if not kw and num_col_letter is None else None
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    out, seen = [], set()
    want = {str(s).strip().casefold() for s in (sheets or []) if str(s).strip()}
    for ws in wb.worksheets:
        if want and ws.title.strip().casefold() not in want:
            continue
        rows = list(ws.iter_rows(values_only=True))
        code_i = no_i = head = None
        for i, row in enumerate(rows[:20]):
            heads = [_plain_head(v) for v in row]
            ci = next((j for j, h in enumerate(heads) if h in _ORDER_CODE_HEADS), None)
            if ci is not None:
                code_i, head = ci, i
                no_i = next((j for j, h in enumerate(heads) if h in _ORDER_NO_HEADS), None)
                if num_col_letter is not None:
                    no_i = num_col_letter
                elif num_head:
                    no_i = next((j for j, h in enumerate(heads) if h == num_head), no_i)
                break
        if code_i is None:
            continue
        group = ''
        for row in rows[head + 1:]:
            cells = list(row) + [None] * (code_i + 2 - len(row))
            code = re.sub(r'\s+', '', str(cells[code_i] or '')).upper()
            if not code:
                # tiêu đề nhóm: chữ ở CỘT ĐẦU, không có mã (dòng khu / địa chỉ của điểm nhiều dòng không tính)
                first = cells[0]
                if isinstance(first, str) and first.strip() and not first.strip().isdigit():
                    t = first.strip()
                    if not _plain_head(t).startswith(('total', 'tong', '*')):
                        group = t
                continue
            if code in seen or not re.match(r'^[A-Z0-9][A-Z0-9_\-]*$', code):
                continue
            seen.add(code)
            no = cells[no_i] if no_i is not None else None
            if isinstance(no, float) and no.is_integer():
                no = int(no)
            if isinstance(no, str):
                no = no.strip() or None
            out.append({'code': code, 'no': no if no not in ('', None) else None, 'group': group, 'sheet': ws.title})
    wb.close()
    return number_entries(out, number)


def plan_rule(folder_rel, gp_full=False):
    """Quy tắc nghiệm thu của 1 thư mục chiến dịch → (tỉ lệ % | None, [loại màn phải đủ], GP đủ từng khung?).

    Loại màn lấy từ thư mục cha («University/DP LCD/…»); tỉ lệ từ tên thư mục (plan_percent). Tên ghi riêng từng
    loại («100% DP, LCD, 20% GP») thì loại ≥ 100% phải đủ, loại còn lại chụp mẫu. GP chỉ cần 1 ảnh / điểm trừ khi tên
    ghi rõ «100% GP» hoặc gp_full=True.
    """
    parts = [x for x in str(folder_rel or '').split('/') if x]
    if not parts:
        return None, [], bool(gp_full)
    ftypes = sorted({t for seg in parts[:-1] for t in _PLAN_TYPE_RE.findall(seg.upper())})
    overall, by = plan_percent(parts[-1])
    gpf = bool(gp_full) or by.get('GP', 0) >= 100
    if overall is None or not by:
        return overall, ftypes, gpf
    full = sorted(t for t, p in by.items() if p >= 100 and (not ftypes or t in ftypes))
    if full:
        return 100.0, full, gpf
    scope = ftypes or sorted(by)
    return min(by.get(t, overall) for t in scope), scope, gpf


def place_label(row):
    """Tên địa điểm đóng dấu / tiêu đề phụ: Name · District (từ Excel theo mã)."""
    row = row or {}
    name = str(clean(row.get('Name'))).strip()
    dist = str(clean(row.get('District'))).strip()
    addr = str(clean(row.get('Address'))).strip()
    if name and dist:
        return f'{name}\n{dist}'
    return name or addr or ''


def _district_stamp(row):
    dist = str(clean((row or {}).get('District'))).strip()
    if not dist:
        return ''
    dl = dist.casefold()
    if dl[:1].isdigit():
        return 'Quận ' + dist
    return dist


def excel_stamp_location(row):
    """Đóng dấu theo mã Excel: Địa chỉ · Quận · Việt Nam — không lấy tên quán."""
    row = row or {}
    custom = [p.strip() for p in str(row.get('StampAddress') or '').splitlines() if p.strip()]
    if custom:                      # người dùng tự sửa chữ địa chỉ in lên ảnh cho điểm này: in đúng như đã gõ
        return '\n'.join(custom[:3])
    addr = str(clean(row.get('Address'))).strip()
    dist = _district_stamp(row)
    parts = []
    if addr:
        parts.append(addr)
    if dist and dist.casefold() not in addr.casefold():
        parts.append(dist)
    if parts:
        parts.append('Việt Nam')
    return '\n'.join(parts)


def location_fx_fields(row):
    """Gắn địa chỉ Excel vào fx để đóng dấu / giả lập GPS."""
    stamp = excel_stamp_location(row)
    return {
        'location_excel': stamp,
        'location_address': stamp or _address_line(row),
    }


# Thứ tự loại màn trong ngoặc Quantity — LCD trước DP như ví dụ V1
# "8 (2 LCD, 6 DP)"; DS/GP sau; DPS/DPF/LED nếu có.
_QTY_SHOW_ORDER = ('LCD', 'DP', 'DS', 'GP', 'DPS', 'DPF', 'LED')


def _combined_screen_parts(row, show=None):
    """Return non-GP screen forms in the same order as Sales Quantity."""
    row = row or {}
    allowed = normalize_qty_show(show)
    rank = {label: index for index, label in enumerate(_QTY_SHOW_ORDER)}
    parts = []
    for key, label in _FORM_COLS:
        if key == 'GP' or not allowed.get(key, True):
            continue
        qty = to_qty(row.get(key))
        if qty > 0:
            parts.append((label, qty))
    return sorted(parts, key=lambda item: rank.get(item[0], 99))


def _combined_screen_summary(parts):
    """Format DP/LCD-family forms as one Quantity-style table value."""
    if not parts:
        return ''
    total = sum(qty for _, qty in parts)
    detail = ', '.join(f'{qty} {label}' for label, qty in parts)
    return f'{total} ({detail})'


def _quantity_text(row, n_files=0, show=None):
    """Quantity trên slide = tổng màn + tách loại, giống AutoPPTX cũ.

    V1 ghép `{tổng} ({n DP}, {n LCD}, …)` từ cột LCD/DP/GP/DS — không lấy
    nguyên chuỗi từ cột Quantity. Cột Quantity Excel chỉ dùng khi mọi cột
    loại màn = 0 (Coffee/Beauty). Không lấy số phòng khi đã có số màn.
    """
    row = row or {}
    parts = screen_parts(row, show)
    n = sum(c for c, _ in parts)
    if n <= 0:
        n = to_qty(row.get('so_man_slot'))
    if n > 0:
        if parts:
            rank = {lab: i for i, lab in enumerate(_QTY_SHOW_ORDER)}
            parts = sorted(parts, key=lambda p: rank.get(p[1], 99))
            return '{} ({})'.format(
                n, ', '.join('{} {}'.format(c, lab) for c, lab in parts))
        return str(n)
    raw = row.get('Quantity')
    if not _is_blank(raw) and to_qty(raw) > 0:
        return fmt_num(raw)
    try:
        nf = int(n_files or 0)
    except (TypeError, ValueError):
        nf = 0
    if nf > 0:
        return str(nf)
    return '—'


def format_district_display(val):
    """Bảng Thông tin: bỏ tiền tố Quận/Q. — chỉ hiện số hoặc tên."""
    s = str(clean(val)).strip()
    if not s:
        return ''
    m = re.match(r'^(?:quận|quan|q\.)\s*(.+)$', s, flags=re.I)
    if m:
        return m.group(1).strip()
    return s


def _info_value_wrap_chars(col_w_in):
    """Ước lượng số ký tự mỗi dòng theo chiều rộng cột giá trị (inch)."""
    return max(10, int(float(col_w_in or 0) * 0.58 * 7.5))


def wrap_info_cell(text, max_chars=24):
    s = str(text or '').strip()
    if not s:
        return ['']
    lines = textwrap.wrap(
        s, width=max(8, int(max_chars)),
        break_long_words=False, break_on_hyphens=False)
    return lines or [s]


def info_row_weights(rows, total_w_in=3.0):
    """Trọng số chiều cao — Address dài được nhiều dòng hơn."""
    max_chars = _info_value_wrap_chars(total_w_in)
    weights = []
    for label, value, _ in rows:
        if label == 'Address':
            n = len(wrap_info_cell(value, max_chars))
            weights.append(max(1.0, n * 1.12))
        else:
            weights.append(1.0)
    return weights


def build_info_rows(row, n_files=0, qty_show=None):
    """[(nhãn, giá trị, là_dòng_nhấn)] cho khối Thông tin mẫu báo cáo cũ."""
    row = row or {}
    return [
        ("Address", str(clean(row.get('Address'))), False),
        ("District", format_district_display(row.get('District')), False),
        ("Quantity", _quantity_text(row, n_files, qty_show), False),
        ("Traffic / day", fmt_num(row.get('TrafficDay')), True),
        ("Traffic / week", fmt_num(row.get('TrafficWeek')), True),
    ]


def _note_text(row):
    """Note trên bảng: ưu tiên hạn chế (Except). Ẩn trạng thái ON AIR."""
    row = row or {}
    exc = str(clean(row.get('Except'))).strip()
    if exc:
        return exc
    note = str(clean(row.get('Note'))).strip()
    if note.upper().replace('-', ' ') in ('ON AIR', 'OFF AIR', 'ONGOING', 'ON GOING'):
        return ''
    return note


def _khu_vuc(row):
    loc = str(clean((row or {}).get('Location'))).strip()
    if ' - ' in loc:
        return loc.split(' - ', 1)[1].strip()
    if loc:
        return loc
    return str(clean((row or {}).get('District'))).strip()


def _school_short(row):
    loc = str(clean((row or {}).get('Location'))).strip()
    if ' - ' in loc:
        return loc.split(' - ', 1)[0].strip()
    return str(clean((row or {}).get('Name'))).strip()


def _address_line(row):
    row = row or {}
    addr = str(clean(row.get('Address'))).strip()
    ward = str(clean(row.get('Ward') or row.get('District'))).strip()
    city = str(clean(row.get('City'))).strip()
    parts = []
    if addr:
        parts.append(addr)
    if ward:
        wl = ward.lower()
        if place_is_city(ward):
            # TP thuộc tỉnh (Vũng Tàu, Nha Trang) — để nguyên, không gắn 'Phường'.
            if _norm_place(ward) != _norm_place(city):
                parts.append(ward)
        elif wl[:1].isdigit():
            parts.append('Quận ' + ward)
        elif wl.startswith(('phường', 'phuong', 'quận', 'quan', 'p.', 'q.', 'tp')):
            parts.append(ward)
        else:
            parts.append('Phường ' + ward)
    if city:
        cl = city.lower()
        if 'hồ chí minh' in cl or cl in ('hcm', 'tphcm', 'tp.hcm'):
            parts.append('TP.HCM')
        else:
            parts.append(city)
    return ', '.join(parts)


def _fmt_traffic(row):
    v = (row or {}).get('TrafficWeek')
    if _is_blank(v):
        v = (row or {}).get('TrafficDay')
    v = clean(v)
    if isinstance(v, (int, float)) and float(v) >= 100:
        return f'{int(round(float(v))):,}'.replace(',', '.')
    if v == '':
        return ''
    return fmt_num(v)


def build_nelson_table(row, siblings=None, qty_show=None):
    """Bảng NELSON chi tiết: Số lượng | Note | Hình thức (từ specs SALESKIT)."""
    base = build_info_table(row, siblings, qty_show)
    specs = []
    for s in base.get('specs') or []:
        note = str(s.get('note') or '').strip()
        if not note:
            note = str(s.get('area') or '').strip()
        specs.append({
            'qty': str(s.get('qty') or '').strip(),
            'note': note,
            'form': str(s.get('form') or '').strip(),
        })
    if not specs:
        specs.append({'qty': '', 'note': '', 'form': ''})
    return {'specs': specs}


def build_info_table(row, siblings=None, qty_show=None):
    """Khung bảng SALESKIT: ĐỊA ĐIỂM / ĐỊA CHỈ / TRAFFIC + từng khu-loại màn."""
    siblings = [r for r in (siblings or []) if r]
    if not siblings and row:
        siblings = [row]
    head = siblings[0] if siblings else (row or {})
    allowed = normalize_qty_show(qty_show)
    specs = []
    for r in siblings:
        area = _khu_vuc(r)
        screen_size = str(clean(r.get('Size'))).strip()
        gp_size = str(clean(r.get('GP_Size'))).strip()
        note = _note_text(r)
        detailed_gp = sum(to_qty(r.get(key)) for key, _ in _GP_FORM_COLS)
        gp_qty = to_qty(r.get('GP')) or detailed_gp
        if not allowed.get('GP', True):
            gp_qty = 0
        screen_forms = _combined_screen_parts(r, allowed)
        if screen_forms:
            # Match the Sales Quantity presentation: all digital formats use
            # one row and share the screen Size from the master.
            specs.append({
                'area': area,
                'form': ', '.join(label for label, _ in screen_forms),
                'size': screen_size,
                'qty': _combined_screen_summary(screen_forms),
                'note': note,
            })
        if gp_qty > 0:
            # All GP placements are intentionally presented as one sale type.
            specs.append({
                'area': area, 'form': 'GP', 'size': gp_size,
                'qty': str(gp_qty), 'note': note,
            })
        if screen_forms or gp_qty > 0:
            continue
        qn = to_qty(r.get('Quantity'))
        if area or screen_size or note or qn > 0:
            fallback_form = str(clean(r.get('Type'))).strip()
            specs.append({
                'area': area,
                'form': fallback_form,
                'size': gp_size if fallback_form.upper() == 'GP' else screen_size,
                'qty': str(qn) if qn > 0 else '',
                'note': note,
            })
    if not specs:
        specs.append({'area': '', 'form': '', 'size': '', 'qty': '', 'note': ''})
    school = _school_short(head) or str(clean(head.get('Name'))).strip()
    return {
        'school': school,
        'address': _address_line(head),
        'traffic': _fmt_traffic(head),
        'specs': specs,
    }


def channel_text(row, template):
    """Chuỗi phần tử Kênh từ template 'Report {channel} 2026'."""
    # Mã không có trong FILE TỔNG (không biết kênh): bỏ chỗ trống thay vì in chữ «Channel».
    ch = str(clean((row or {}).get('Channel'))).strip()
    out = template or "Report {channel} 2026"
    for ph in ('{channel}', '{Channel}', '{CHANNEL}'):
        out = out.replace(ph, ch)
    return re.sub(r'\s{2,}', ' ', out).strip()


def _ov_status(photos, screens, kind):
    if kind == 'none' and screens <= 0:
        return 'chua_excel', 'Chưa có Excel'
    if photos <= 0:
        return 'thieu', 'THIẾU ảnh'
    if screens <= 0:
        return 'chua_man', 'Chưa có số màn'
    if photos < screens:
        return 'thieu', 'THIẾU ảnh'
    if photos > screens:
        return 'thua', 'Thừa ảnh'
    return 'du', 'ĐỦ'


def build_store_index(groups, by_code, merged=None, qty_show=None, list_no=None):
    """List cửa hàng đúng thứ tự nhóm ảnh / slide — không xếp lại theo QA.

    Mỗi dòng: STT, mã, tên, quận, tỉnh, kênh, số ảnh, số màn, đủ/thiếu.
    """
    groups = groups or {}
    by_code = by_code or {}
    if merged is None:
        merged = build_merged_groups(by_code)
    rows = []
    for i, (code, paths) in enumerate(groups.items(), 1):
        row, mcode, kind = match_row(code, by_code, merged)
        row = row or {}
        photos = len(paths or [])
        screens = screen_qty(row, qty_show)
        st, label = _ov_status(photos, screens, kind)
        if str(row.get('_SiteStatus') or '').strip().casefold() == 'off':
            label = 'Tạm off — ảnh cũ'
        ln = (list_no or {}).get(code)
        rows.append({
            'stt': (ln.get('no') if ln else '') if list_no else i,
            'group': (ln or {}).get('group') or '',
            'code': str(code or ''),
            'excel_code': str(mcode or row.get('Code_RP') or code or ''),
            'name': str(clean(row.get('Name')) or '').strip() or str(code or ''),
            'district': str(clean(row.get('District')) or '').strip(),
            'city': str(clean(row.get('City')) or '').strip(),
            'channel': str(clean(row.get('Channel')) or '').strip(),
            'photos': photos,
            'screens': screens,
            'status': st,
            'label': label,
            'kind': kind,
        })
    return rows


def build_overview(groups, by_code, merged=None, qty_show=None):
    """Đối chiếu từng cửa hàng: số ảnh đã up vs số màn hình trên Excel.

    Trả dict rows + tổng: du / thieu / thua / chua_excel / excel_chua_anh.
    """
    groups = groups or {}
    by_code = by_code or {}
    rows = []
    matched_excel = set()
    for code, paths in groups.items():
        row, mcode, kind = match_row(code, by_code, merged)
        photos = len(paths or [])
        screens = screen_qty(row, qty_show)
        name = str(clean((row or {}).get('Name'))).strip() or str(code)
        district = str(clean((row or {}).get('District'))).strip()
        st, label = _ov_status(photos, screens, kind)
        if str((row or {}).get('_SiteStatus') or '').strip().casefold() == 'off':
            label = 'Tạm off — ảnh cũ'
        if mcode:
            matched_excel.add(str(mcode).strip().upper())
        rows.append({
            'code': str(code),
            'name': name,
            'district': district,
            'photos': photos,
            'screens': screens,
            'delta': photos - screens,
            'status': st,
            'label': label,
            'kind': kind,
        })
    order = {'thieu': 0, 'chua_excel': 1, 'chua_man': 2, 'thua': 3, 'du': 4}
    rows.sort(key=lambda r: (order.get(r['status'], 9), r['code'].upper()))
    excel_no_photo = []
    if by_code:
        photo_keys = {str(c).strip().upper() for c in groups}
        for k, row in by_code.items():
            ku = str(k).strip().upper()
            if ku in matched_excel or ku in photo_keys:
                continue
            if str((row or {}).get('_SiteStatus') or '').strip().casefold() == 'off':
                continue
            excel_no_photo.append(ku)
    excel_no_photo.sort()
    return {
        'rows': rows,
        'n_stores': len(rows),
        'n_photos': sum(r['photos'] for r in rows),
        'n_screens': sum(r['screens'] for r in rows),
        'n_du': sum(1 for r in rows if r['status'] == 'du'),
        'n_thieu': sum(1 for r in rows if r['status'] == 'thieu'),
        'n_thua': sum(1 for r in rows if r['status'] == 'thua'),
        'n_chua_excel': sum(1 for r in rows if r['status'] == 'chua_excel'),
        'excel_no_photo': excel_no_photo,
    }


_QUANTITY_IS_SCREEN_CHANNELS = (
    'coffee', 'cafe', 'cà phê', 'milk tea', 'milktea', 'trà sữa',
    'fastfood', 'fast food', 'beauty', 'salon', '30shine',
)


def expected_photo_count(row):
    """Số ảnh tối thiểu cần có cho một điểm trong báo cáo đối chiếu.

    Ưu tiên tổng số màn chuẩn. Với các kênh cửa hàng nơi ``Quantity`` là số
    màn, dùng ``Quantity`` nếu file không tách DP/LCD/GP. Các kênh còn lại vẫn
    yêu cầu ít nhất một ảnh để không bỏ sót điểm chỉ có thông tin định tính.
    """
    row = row or {}
    n = screen_qty(row)
    if n > 0:
        return n
    channel = str(clean(row.get('Channel'))).strip().casefold()
    if any(token in channel for token in _QUANTITY_IS_SCREEN_CHANNELS):
        n = to_qty(row.get('Quantity'))
        if n > 0:
            return n
    return 1


def compare_list_with_master(list_rows, master_by_code, image_groups, merged=None,
                             check_images=True, off_by_code=None):
    """Đối chiếu một file list với file tổng và ảnh, nhóm kết quả theo kênh.

    ``list_rows`` chỉ xác định các mã cần kiểm tra. ``master_by_code`` là file
    tổng đang mở/đã đồng bộ và cung cấp Channel, Name, số màn. ``image_groups``
    là kết quả quét thư mục ảnh hiện tại. Khi ``check_images`` là ``False``,
    chỉ đối chiếu Code_RP và không kết luận thiếu ảnh. ``off_by_code`` là các
    cửa hàng tạm off của file tổng: mã trùng khớp được báo ``off`` và không
    tính ảnh cần.
    """
    master_by_code = {
        str(code or '').strip().upper(): row
        for code, row in (master_by_code or {}).items()
        if str(code or '').strip()
    }
    off_by_code = {
        str(code or '').strip().upper(): row
        for code, row in (off_by_code or {}).items()
        if str(code or '').strip()
    }
    merged = merged or {}
    unique = OrderedDict()
    for rec in list_rows or []:
        code = str((rec or {}).get('Code_RP') or '').strip()
        if code:
            unique.setdefault(code.upper(), rec or {})

    direct_photos = {}
    master_photos = {}
    for image_code, paths in (image_groups or {}).items():
        key = str(image_code or '').strip().upper()
        count = len(paths or [])
        if key:
            direct_photos[key] = direct_photos.get(key, 0) + count
        _row, matched, _kind = match_row(key, master_by_code, merged)
        if matched:
            mk = str(matched).strip().upper()
            master_photos[mk] = master_photos.get(mk, 0) + count

    rows = []
    channel_map = {}
    for code, list_row in unique.items():
        master_row, matched, kind = match_row(code, master_by_code, merged)
        has_master = bool(master_row) and kind != 'none'
        is_off = code in off_by_code and kind != 'exact'
        if is_off:
            has_master = False
        source = (off_by_code[code] if is_off
                  else master_row if has_master else list_row)
        canonical = str(matched or code).strip().upper()
        if check_images:
            photos = max(direct_photos.get(code, 0), master_photos.get(canonical, 0))
            required = 0 if is_off else expected_photo_count(source)
            missing = max(required - photos, 0)
        else:
            photos = required = missing = 0
        channel = str(clean((source or {}).get('Channel'))).strip() or 'Không xác định'
        name = str(clean((source or {}).get('Name'))).strip()
        district = str(clean((source or {}).get('District'))).strip()
        if is_off:
            status = 'off'
        elif not has_master:
            status = 'not_in_master'
        else:
            status = 'missing' if missing else 'ok'
        item = {
            'code': code,
            'matched_code': canonical if has_master else '',
            'name': name,
            'district': district,
            'channel': channel,
            'required': required,
            'photos': photos,
            'missing': missing,
            'status': status,
            'match_kind': kind,
        }
        rows.append(item)
        summary = channel_map.setdefault(channel, {
            'channel': channel, 'sites': 0, 'ok_sites': 0,
            'missing_sites': 0, 'not_in_master': 0, 'off': 0,
            'required': 0, 'photos': 0, 'missing': 0,
        })
        summary['sites'] += 1
        summary['required'] += required
        summary['missing'] += missing
        if status == 'off':
            summary['off'] += 1
            continue
        summary['photos'] += photos
        if status == 'ok':
            summary['ok_sites'] += 1
        else:
            if missing:
                summary['missing_sites'] += 1
            if status == 'not_in_master':
                summary['not_in_master'] += 1

    order = {'missing': 0, 'not_in_master': 1, 'off': 2, 'ok': 3}
    rows.sort(key=lambda r: (
        r['channel'].casefold(), order.get(r['status'], 9), r['code']))
    channels = sorted(channel_map.values(), key=lambda r: r['channel'].casefold())
    return {
        'images_checked': bool(check_images),
        'rows': rows,
        'channels': channels,
        'n_list': len(rows),
        'n_master_matches': sum(1 for r in rows if r['status'] in ('ok', 'missing')),
        'n_not_in_master': sum(1 for r in rows if r['status'] == 'not_in_master'),
        'n_off': sum(1 for r in rows if r['status'] == 'off'),
        'n_ok_sites': sum(1 for r in rows if r['status'] == 'ok'),
        'n_missing_sites': sum(1 for r in rows if r['missing'] > 0),
        'n_required': sum(r['required'] for r in rows),
        'n_photos': sum(r['photos'] for r in rows if r['status'] != 'off'),
        'n_missing_images': sum(r['missing'] for r in rows),
    }
