"""Sinh file PPTX — module THUẦN dữ liệu, không import Tkinter.

Chạy trong worker thread; giao tiếp với UI qua callback (progress, log)
và threading.Event (huỷ). Mọi thông số được chụp sẵn vào ExportJob trên
main thread trước khi chạy.
"""
import os
import re
import math
import time
import shutil
import hashlib
import tempfile
from dataclasses import dataclass, field
import datetime

from PIL import Image, ImageDraw
from pptx.enum.shapes import MSO_SHAPE
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import MSO_AUTO_SIZE, PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor

from .constants import (SLIDE_W_IN, SLIDE_H_IN,
                        TABLE_HEADER_BG, TABLE_HEADER_FG, TABLE_DATA_BG,
                        TABLE_SUB_FG, TABLE_LINE, TABLE_TEXT,
                        NELSON_HEADER_BG, NELSON_HEADER_FG, NELSON_DATA_BG,
                        NELSON_LINE, NELSON_TEXT)
from . import geometry as G
from . import effects as FX
from . import fonts as FN
from .datasource import (match_row, build_merged_groups, build_info_rows,
                         build_info_table, build_nelson_table, channel_text,
                         clean, build_overview, wrap_info_cell, info_row_weights,
                         _info_value_wrap_chars, _address_line,
                         location_fx_fields, build_store_index,
                         order_groups, filter_groups_by_geo,
                         group_export_chunks, screen_qty, required_photos)


class ExportCancelled(Exception):
    pass


@dataclass
class ExportJob:
    layout: dict                      # snapshot bố cục (deep copy)
    groups: dict                      # OrderedDict {mã: [đường dẫn ảnh tuyệt đối]}
    excel_by_code: dict               # {MÃ: row} đủ kênh — dùng để KHỚP ảnh
    avatar_map: dict                  # {MÃ: đường dẫn avatar} dựng sẵn ở main thread
    out_path: str
    n_per_slide: int = 4
    slides_per_file: int = 0          # 0 = một file; >0 = cắt mỗi N slide
    img_ar: float | None = 4 / 3      # None = Tự do
    bg_image: str | None = None
    channel_enabled: bool = True
    channel_template: str = "Report {channel} 2026"
    visible: dict = field(default_factory=dict)   # {tên phần tử: bool}
    fx: dict = field(default_factory=dict)        # đóng dấu / mini-map / AI
    excel_rows: list = field(default_factory=list)  # mọi dòng (khu/loại màn)
    slide_style: str = 'report'                   # report | saleskit | nelson
    pad_blank_slides: bool = False                # slide trắng / ô trống theo số màn
    sort_mode: str = 'city'                       # city | list
    sort_rows: list = field(default_factory=list)  # list up riêng để xếp STT
    # list bán hàng gửi khách: {mã ảnh: {'no': số No. trong list, 'group': nhóm}} — slide đánh số như list
    list_no: dict = field(default_factory=dict)
    list_name: str = ''
    list_photo_number: bool = True                # đóng số STT của list lên góc từng ảnh («20», nhiều ảnh: «20-1»)
    slide_number: bool = False                    # KHÔNG có list: vẫn đánh 1, 2, 3… theo thứ tự slide (= STT trang «List cửa hàng»)
    city_filter: str = ''
    district_filter: str = ''
    split_export_by: str = 'none'                 # none | city | district
    export_pdf: bool = False
    qty_show: dict = field(default_factory=dict)  # LCD/DP/DS/GP hiện trên Quantity
    store_index: bool = True                      # slide + Excel list theo thứ tự ảnh
    # {MÃ: row} bó theo kênh đang chọn — chỉ dùng cho slide Overview, để
    # 'list chưa có ảnh' không kê nhầm cửa hàng của kênh khác.
    excel_scope_by_code: dict | None = None
    slide_w: float = SLIDE_W_IN
    slide_h: float = SLIDE_H_IN
    # ô trống theo số màn CỦA LOẠI MÀN NÀY (vd chiến dịch «DP LCD» → {'DP': True, 'LCD': True, 'GP': False…});
    # None = theo qty_show như cũ
    pad_qty_show: dict | None = None
    pad_exact: bool = False           # ô trống báo thiếu: đúng số màn còn thiếu, không lấp cho đủ lưới slide
    # ô trống báo thiếu theo quy tắc nghiệm thu: {'types': [...], 'gp_full': bool} → datasource.required_photos
    pad_required: dict | None = None


@dataclass
class ExportReport:
    files: list = field(default_factory=list)
    slides: int = 0
    groups: int = 0
    fuzzy: list = field(default_factory=list)       # (mã ảnh, mã Excel gần đúng)
    unmatched: list = field(default_factory=list)   # mã ảnh không có dòng Excel
    missing_avatars: list = field(default_factory=list)
    # slide có ô trống «THIẾU ẢNH»: [{code, name, file, slide, blanks}] — slide đếm trong từng file
    blank_slides: list = field(default_factory=list)
    # ô chữ tự thêm đã co hết cỡ mà vẫn tràn khung: {id: {name, slides, example, size, box}}
    text_overflow: dict = field(default_factory=dict)
    # bật đóng ngày giờ mà ảnh không có ngày chụp trong EXIF → để trống: {photos: số ảnh, codes: [mã điểm]}
    no_exif_date: dict = field(default_factory=dict)
    seconds: float = 0.0
    cancelled: bool = False


def no_exif_date_report(job, groups):
    """Ảnh không có ngày chụp (EXIF) trong lần xuất có bật đóng ngày giờ — các ảnh này để trống dấu ngày giờ."""
    fx = job.fx or {}
    if not (fx.get('use_timestamp') and fx.get('no_exif_blank')):
        return {}
    n, codes = 0, []
    for code, paths in (groups or {}).items():
        k = sum(1 for p in (paths or []) if p and not FX.has_exif_datetime(p))
        if k:
            n += k
            codes.append(code)
    return {'photos': n, 'codes': codes[:300]} if n else {}


def estimate(groups, n_per_slide, overview_rows=0, slides_per_file=0,
             by_code=None, merged=None, pad_blank=False, store_index=False,
             qty_show=None, pad_qty_show=None):
    """(số nhóm, số slide dự kiến, số file dự kiến)."""
    by_code = by_code or {}
    if merged is None and by_code:
        merged = build_merged_groups(by_code)
    slides = 0
    for code, paths in (groups or {}).items():
        row, _, _ = match_row(code, by_code, merged)
        sq = screen_qty(row, pad_qty_show if pad_qty_show is not None else qty_show) if pad_blank else 0
        slides += G.slides_for_group(paths, n_per_slide, sq, pad_blank)
    if overview_rows:
        slides += overview_page_count(overview_rows)
    if store_index and groups:
        slides += store_index_page_count(len(groups))
    parts = G.file_part_count(slides, slides_per_file)
    return len(groups or {}), slides, parts


def _safe_filename_part(text, max_len=48):
    s = re.sub(r'[<>:"/\\|?*]+', '_', str(text or '').strip())
    s = re.sub(r'\s+', '_', s).strip('._')
    return (s[:max_len] if s else 'Export')


OV_FIRST = 12
OV_NEXT = 16
IDX_PER = 18


def overview_page_count(n_rows):
    n_rows = max(0, int(n_rows or 0))
    if n_rows <= OV_FIRST:
        return 1
    return 1 + math.ceil((n_rows - OV_FIRST) / OV_NEXT)


def store_index_page_count(n_rows):
    n_rows = max(0, int(n_rows or 0))
    if n_rows <= 0:
        return 0
    return max(1, math.ceil(n_rows / IDX_PER))


def store_index_xlsx_path(pptx_path):
    root, _ = os.path.splitext(pptx_path or '')
    return root + '_list_cuahang.xlsx'


def write_store_index_xlsx(path, rows, by_list=False):
    """Excel list khách: STT = thứ tự ảnh / slide; theo list bán hàng thì «No.» + nhóm như list."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = 'List cửa hàng'
    headers = ('No. (list)' if by_list else 'STT', 'Mã ảnh', 'Mã Excel', 'Tên điểm', 'Quận', 'Tỉnh',
               'Kênh', 'Số ảnh') + (('Nhóm (list)',) if by_list else ())
    head_fill = PatternFill('solid', fgColor='1E3A8A')
    head_font = Font(bold=True, color='FFFFFF', name='Calibri', size=11)
    body = Font(name='Calibri', size=11)
    thin = Border(
        left=Side(style='thin', color='D1D5DB'),
        right=Side(style='thin', color='D1D5DB'),
        top=Side(style='thin', color='D1D5DB'),
        bottom=Side(style='thin', color='D1D5DB'))
    ws.append(headers)
    for col in range(1, len(headers) + 1):
        cell = ws.cell(1, col)
        cell.fill = head_fill
        cell.font = head_font
        cell.alignment = Alignment(horizontal='center', vertical='center')
    for rec in rows or []:
        ws.append([
            rec.get('stt'), rec.get('code'), rec.get('excel_code'),
            rec.get('name'), rec.get('district'), rec.get('city'),
            rec.get('channel'), rec.get('photos'),
        ] + ([rec.get('group') or ''] if by_list else []))
    for r in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=len(headers)):
        for i, cell in enumerate(r, 1):
            cell.font = body
            cell.border = thin
            if i in (1, 8):
                cell.alignment = Alignment(horizontal='center')
    widths = (10 if by_list else 8, 22, 22, 42, 20, 18, 22, 10) + ((44,) if by_list else ())
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.auto_filter.ref = f'A1:{get_column_letter(len(headers))}{max(1, len(rows or []) + 1)}'
    ws.freeze_panes = 'A2'
    wb.save(path)
    return path


# ────────────────────────────────────────────────────────────
def _new_prs(slide_w=None, slide_h=None):
    prs = Presentation()
    prs.slide_width = Inches(slide_w or SLIDE_W_IN)
    prs.slide_height = Inches(slide_h or SLIDE_H_IN)
    return prs


def _job_slide_wh(job):
    return (
        float(getattr(job, 'slide_w', None) or SLIDE_W_IN),
        float(getattr(job, 'slide_h', None) or SLIDE_H_IN),
    )


def _ov_metrics(job):
    sw, sh = _job_slide_wh(job)
    sx = sw / SLIDE_W_IN
    mx = 0.45 * sx
    tw = max(8.8, sw - mx * 2)
    return sw, sh, sx, mx, tw


def _blank_layout(prs):
    for lo in prs.slide_layouts:
        if lo.name.lower() in ('blank', 'trống'):
            return lo
    return prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[-1]


def _hex_rgb(hexv, fallback=(0, 0, 0)):
    try:
        h = str(hexv).lstrip('#')
        return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))
    except Exception:
        return RGBColor(*fallback)


def _p_run(p):
    """Run đầu tiên của đoạn; tạo run rỗng nếu chưa có (đoạn text='')."""
    return p.runs[0] if p.runs else p.add_run()


def _add_bg(slide, prs, bg_path):
    pic = slide.shapes.add_picture(bg_path, 0, 0,
                                   width=prs.slide_width, height=prs.slide_height)
    # đưa xuống đáy — mọi phần tử khác nằm trên
    sp = pic._element
    sp.getparent().remove(sp)
    slide.shapes._spTree.insert(2, sp)


def _style_fit_textbox(tb, text, width_in, height_in, default_size,
                       font_name='Arial', bold=True, italic=False, rgb=None,
                       align='left', max_lines=2, min_size=9, anchor='middle',
                       opacity=100, tracking=0):
    """Đổ text + tự co cỡ chữ (dùng chung công thức với preview)."""
    tf = tb.text_frame
    tf.word_wrap = True
    try:
        tf.auto_size = MSO_AUTO_SIZE.NONE
    except Exception:
        pass
    try:
        tf.margin_left = Pt(2)
        tf.margin_right = Pt(2)
        tf.margin_top = Pt(0)
        tf.margin_bottom = Pt(0)
        tf.vertical_anchor = {'top': MSO_ANCHOR.TOP,
                              'middle': MSO_ANCHOR.MIDDLE,
                              'bottom': MSO_ANCHOR.BOTTOM}.get(anchor,
                                                               MSO_ANCHOR.MIDDLE)
    except Exception:
        pass
    size = G.fit_block_size(text, width_in, height_in, default_size,
                            max_lines=max_lines, min_size=min_size)
    lines = str(text or "").split("\n")
    tf.text = lines[0]
    for extra in lines[1:]:
        tf.add_paragraph().text = extra
    amap = {'left': PP_ALIGN.LEFT, 'center': PP_ALIGN.CENTER,
            'right': PP_ALIGN.RIGHT}
    for para in tf.paragraphs:
        para.alignment = amap.get(align, PP_ALIGN.LEFT)
        para.font.name = FN.safe_family(font_name, text)
        para.font.bold = bold
        para.font.italic = italic
        para.font.size = Pt(size)
        if rgb is not None:
            para.font.color.rgb = rgb
        for run in para.runs:
            _apply_run_alpha(run, opacity)
            _apply_run_tracking(run, tracking)
    return size


def _apply_run_alpha(run, opacity):
    """Độ mờ chữ 0–100 → DrawingML a:alpha (100000 = đặc)."""
    try:
        op = float(opacity if opacity is not None else 100)
    except Exception:
        op = 100
    if op >= 99.5:
        return
    try:
        from lxml import etree
        from pptx.oxml.ns import qn
        rPr = run._r.get_or_add_rPr()
        solid = rPr.find(qn('a:solidFill'))
        if solid is None:
            return
        srgb = solid.find(qn('a:srgbClr'))
        if srgb is None:
            return
        for old in srgb.findall(qn('a:alpha')):
            srgb.remove(old)
        el = etree.SubElement(srgb, qn('a:alpha'))
        el.set('val', str(max(0, min(100000, int(round(op * 1000))))))
    except Exception:
        pass


def _apply_run_tracking(run, spc_pt):
    try:
        spc = float(spc_pt or 0)
    except Exception:
        return
    if abs(spc) < 0.01:
        return
    try:
        rPr = run._r.get_or_add_rPr()
        rPr.set('spc', str(int(round(spc * 100))))
    except Exception:
        pass


def _set_pic_opacity(pic, opacity):
    try:
        op = float(opacity if opacity is not None else 100)
    except Exception:
        op = 100
    if op >= 99.5:
        return
    try:
        from lxml import etree
        from pptx.oxml.ns import qn
        blip = pic._element.find('.//' + qn('a:blip'))
        if blip is None:
            return
        for old in blip.findall(qn('a:alphaModFix')):
            blip.remove(old)
        el = etree.SubElement(blip, qn('a:alphaModFix'))
        el.set('amt', str(max(0, min(100000, int(round(op * 1000))))))
    except Exception:
        pass


def _add_info_table(slide, info_rows, ninfo, font_cfg):
    """Khối Thông tin mẫu báo cáo = BẢNG PowerPoint 2 cột."""
    from pptx.oxml.ns import qn
    rows = [(l, str(v), acc) for (l, v, acc) in info_rows]
    if not rows:
        return
    x, y, w, h = ninfo['x'], ninfo['y'], ninfo['w'], ninfo['h']
    gt = slide.shapes.add_table(len(rows), 2, Inches(x), Inches(y),
                                Inches(w), Inches(h))
    table = gt.table
    table.first_row = False
    table.horz_banding = False
    tblPr = table._tbl.tblPr
    for el in tblPr.findall(qn('a:tableStyleId')):
        tblPr.remove(el)
    sid = tblPr.makeelement(qn('a:tableStyleId'), {})
    sid.text = '{2D5ABB26-0587-4C30-8999-92F81FD0307C}'
    tblPr.append(sid)
    table.columns[0].width = Inches(w * 0.42)
    table.columns[1].width = Inches(w * 0.58)

    fname = ninfo.get('font') or font_cfg.get('name', 'Arial')
    vr = _hex_rgb(font_cfg.get('color') or '#0f172a', (15, 23, 42))
    label_rgb = RGBColor(*[int(c + (255 - c) * 0.45) for c in (vr[0], vr[1], vr[2])])
    accent_rgb = _hex_rgb(ninfo.get('accent_color') or '#2563eb', (37, 99, 235))
    size_pt = float(ninfo.get('size', 12))
    op = ninfo.get('opacity', 100)

    weights = info_row_weights(rows, w)
    tot_w = sum(weights) or 1.0
    wrap_chars = _info_value_wrap_chars(w)

    for i, wt in enumerate(weights):
        try:
            table.rows[i].height = Inches(max(0.16, h * wt / tot_w))
        except Exception:
            pass
    for i, (label, value, accent) in enumerate(rows):
        c0, c1 = table.cell(i, 0), table.cell(i, 1)
        for c in (c0, c1):
            c.fill.background()
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            c.margin_left = Inches(0.02)
            c.margin_right = Inches(0.02)
            c.margin_top = Inches(0.0)
            c.margin_bottom = Inches(0.0)
        c1.text_frame.word_wrap = True
        p0 = c0.text_frame.paragraphs[0]
        p0.text = label
        p0.alignment = PP_ALIGN.LEFT
        f0 = _p_run(p0).font
        f0.name = FN.safe_family(fname, label)
        f0.size = Pt(max(6, size_pt * 0.85))
        f0.bold = False
        f0.color.rgb = label_rgb
        _apply_run_alpha(_p_run(p0), op)
        tf1 = c1.text_frame
        lines = (wrap_info_cell(value, wrap_chars) if label == 'Address'
                 else [str(value)])
        tf1.clear()
        for j, line in enumerate(lines):
            p1 = tf1.paragraphs[0] if j == 0 else tf1.add_paragraph()
            p1.text = line
            p1.alignment = PP_ALIGN.RIGHT
            f1 = _p_run(p1).font
            f1.name = FN.safe_family(fname, line)
            f1.bold = True
            f1.size = Pt(max(7, size_pt * (1.5 if accent else 1.0)))
            f1.color.rgb = accent_rgb if accent else vr
            _apply_run_alpha(_p_run(p1), op)


def _add_saleskit_table(slide, info_table, ninfo, font_cfg):
    """Khung bảng SALESKIT (5 cột, gộp ô ĐỊA ĐIỂM/ĐỊA CHỈ/TRAFFIC)."""
    from lxml import etree
    from pptx.oxml.ns import qn
    table = info_table or {}
    specs = list(table.get('specs') or [{'area': '', 'form': '', 'size': '',
                                         'qty': '', 'note': ''}])
    n_rows = 3 + max(1, len(specs))
    n_cols = 5
    x, y, w, h = ninfo['x'], ninfo['y'], ninfo['w'], ninfo['h']
    gt = slide.shapes.add_table(n_rows, n_cols, Inches(x), Inches(y),
                                Inches(w), Inches(h))
    tbl = gt.table
    tbl.first_row = False
    tbl.horz_banding = False
    tblPr = tbl._tbl.tblPr
    for el in tblPr.findall(qn('a:tableStyleId')):
        tblPr.remove(el)
    sid = tblPr.makeelement(qn('a:tableStyleId'), {})
    sid.text = '{2D5ABB26-0587-4C30-8999-92F81FD0307C}'
    tblPr.append(sid)
    fracs = (0.22, 0.18, 0.22, 0.16, 0.22)
    for i, f in enumerate(fracs):
        tbl.columns[i].width = Inches(w * f)
    row_h = Inches(max(0.16, h / n_rows))
    for i in range(n_rows):
        try:
            tbl.rows[i].height = row_h
        except Exception:
            pass
    try:
        tbl.cell(0, 0).merge(tbl.cell(0, 1))
        tbl.cell(0, 2).merge(tbl.cell(0, 3))
        tbl.cell(1, 0).merge(tbl.cell(1, 1))
        tbl.cell(1, 2).merge(tbl.cell(1, 3))
    except Exception:
        pass

    raw_name = ninfo.get('font') or font_cfg.get('name', 'Arial') or 'Arial'
    size_pt = float(ninfo.get('size', 11))
    hdr_bg = ninfo.get('accent_color') or TABLE_HEADER_BG
    op = ninfo.get('opacity', 100)

    def paint(r, c, text, *, bg, fg, bold, align='left', sz=None):
        cell = tbl.cell(r, c)
        _fill_cell(cell, bg)
        _border_cell(cell, TABLE_LINE)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = Inches(0.04)
        cell.margin_right = Inches(0.04)
        cell.margin_top = Inches(0.02)
        cell.margin_bottom = Inches(0.02)
        tf = cell.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = str(text or '')
        p.alignment = {'left': PP_ALIGN.LEFT, 'center': PP_ALIGN.CENTER,
                       'right': PP_ALIGN.RIGHT}.get(align, PP_ALIGN.LEFT)
        run = _p_run(p)
        run.font.name = FN.safe_family(raw_name, text)
        run.font.bold = bold
        run.font.size = Pt(max(7, sz if sz is not None else size_pt))
        run.font.color.rgb = _hex_rgb(fg)
        _apply_run_alpha(run, op)

    paint(0, 0, 'ĐỊA ĐIỂM', bg=hdr_bg, fg=TABLE_HEADER_FG, bold=True, align='center')
    paint(0, 2, 'ĐỊA CHỈ', bg=hdr_bg, fg=TABLE_HEADER_FG, bold=True, align='center')
    paint(0, 4, 'TRAFFIC', bg=hdr_bg, fg=TABLE_HEADER_FG, bold=True, align='center')
    paint(1, 0, table.get('school') or '', bg=TABLE_DATA_BG, fg=TABLE_TEXT, bold=True)
    paint(1, 2, table.get('address') or '', bg=TABLE_DATA_BG, fg=TABLE_TEXT,
          bold=False, sz=size_pt * 0.9)
    paint(1, 4, table.get('traffic') or '', bg=TABLE_DATA_BG, fg=TABLE_TEXT,
          bold=True, align='center')
    sub_h = ('Khu vực', 'Hình thức', 'Kích thước', 'Số lượng', 'Note')
    for c, lab in enumerate(sub_h):
        paint(2, c, lab, bg='#FFFFFF', fg=hdr_bg, bold=True, align='center',
              sz=size_pt * 0.85)
    keys = ('area', 'form', 'size', 'qty', 'note')
    aligns = ('left', 'center', 'center', 'center', 'left')
    for i, spec in enumerate(specs):
        bg = TABLE_DATA_BG if i % 2 == 0 else '#FFFFFF'
        for c, key in enumerate(keys):
            paint(3 + i, c, spec.get(key) or '', bg=bg, fg=TABLE_TEXT,
                  bold=False, align=aligns[c], sz=size_pt * 0.9)


def _add_nelson_table(slide, nelson_table, ninfo, font_cfg):
    """Bảng NELSON: Số lượng | Note | Hình thức."""
    table = nelson_table or {}
    specs = list(table.get('specs') or [{'qty': '', 'note': '', 'form': ''}])
    n_rows = 1 + max(1, len(specs))
    n_cols = 3
    x, y, w, h = ninfo['x'], ninfo['y'], ninfo['w'], ninfo['h']
    gt = slide.shapes.add_table(n_rows, n_cols, Inches(x), Inches(y),
                                Inches(w), Inches(h))
    tbl = gt.table
    tbl.first_row = False
    tbl.horz_banding = False
    from lxml import etree
    from pptx.oxml.ns import qn
    tblPr = tbl._tbl.tblPr
    for el in tblPr.findall(qn('a:tableStyleId')):
        tblPr.remove(el)
    sid = tblPr.makeelement(qn('a:tableStyleId'), {})
    sid.text = '{2D5ABB26-0587-4C30-8999-92F81FD0307C}'
    tblPr.append(sid)
    fracs = (0.18, 0.34, 0.48)
    for i, f in enumerate(fracs):
        tbl.columns[i].width = Inches(w * f)
    row_h = Inches(max(0.16, h / n_rows))
    for i in range(n_rows):
        try:
            tbl.rows[i].height = row_h
        except Exception:
            pass

    raw_name = ninfo.get('font') or font_cfg.get('name', 'Arial') or 'Arial'
    size_pt = float(ninfo.get('size', 11))
    hdr_bg = ninfo.get('accent_color') or NELSON_HEADER_BG
    op = ninfo.get('opacity', 100)

    def paint(r, c, text, *, bg, fg, bold, align='left', sz=None):
        cell = tbl.cell(r, c)
        _fill_cell(cell, bg)
        _border_cell(cell, NELSON_LINE)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = Inches(0.04)
        cell.margin_right = Inches(0.04)
        cell.margin_top = Inches(0.02)
        cell.margin_bottom = Inches(0.02)
        tf = cell.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = str(text or '')
        p.alignment = {'left': PP_ALIGN.LEFT, 'center': PP_ALIGN.CENTER,
                       'right': PP_ALIGN.RIGHT}.get(align, PP_ALIGN.LEFT)
        run = _p_run(p)
        run.font.name = FN.safe_family(raw_name, text)
        run.font.bold = bold
        run.font.size = Pt(max(7, sz if sz is not None else size_pt))
        run.font.color.rgb = _hex_rgb(fg)
        _apply_run_alpha(run, op)

    headers = ('Số lượng', 'Note', 'Hình thức')
    aligns = ('center', 'left', 'left')
    for c, lab in enumerate(headers):
        paint(0, c, lab, bg=hdr_bg, fg=NELSON_HEADER_FG, bold=True,
              align=aligns[c], sz=size_pt * 0.9)
    keys = ('qty', 'note', 'form')
    for i, spec in enumerate(specs):
        bg = NELSON_DATA_BG if i % 2 == 0 else '#FFFFFF'
        for c, key in enumerate(keys):
            paint(1 + i, c, spec.get(key) or '', bg=bg, fg=NELSON_TEXT,
                  bold=False, align=aligns[c], sz=size_pt * 0.9)


def _fill_cell(cell, hexv):
    try:
        cell.fill.solid()
        cell.fill.fore_color.rgb = _hex_rgb(hexv, (255, 255, 255))
    except Exception:
        pass


def _border_cell(cell, hexv, width_pt=0.75):
    try:
        from lxml import etree
        from pptx.oxml.ns import qn
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()
        for edge in ('lnL', 'lnR', 'lnT', 'lnB'):
            for old in tcPr.findall(qn('a:' + edge)):
                tcPr.remove(old)
            ln = etree.SubElement(tcPr, qn('a:' + edge))
            ln.set('w', str(int(width_pt * 12700)))
            sf = etree.SubElement(ln, qn('a:solidFill'))
            srgb = etree.SubElement(sf, qn('a:srgbClr'))
            srgb.set('val', str(hexv).lstrip('#').upper())
    except Exception:
        pass


# Ảnh nhúng vào PPTX: cạnh dài tối đa (px) và chất lượng JPEG. Một ô ảnh trên slide
# rộng ~4–8″; 1920px vẫn nét khi chiếu toàn màn hình mà file nhẹ hơn nhiều lần
# so với nhúng nguyên ảnh điện thoại 4000px / PNG.
EXPORT_MAX_PX = 1920
EXPORT_MIN_PX = 640
EXPORT_DPI = 220          # điểm ảnh / inch của Ô trên slide — đủ nét khi chiếu, file nhẹ
EXPORT_JPEG_Q = 84
# Ảnh đã nhỏ hơn ngưỡng này (và đúng chiều, đủ nhỏ) thì chèn nguyên file.
_KEEP_ORIGINAL_BYTES = 200 * 1024


def slide_px(w_in, h_in):
    """Cạnh dài (px) cần cho một ô w×h inch trên slide."""
    need = int(round(max(float(w_in or 0), float(h_in or 0)) * EXPORT_DPI))
    return max(EXPORT_MIN_PX, min(EXPORT_MAX_PX, need))


def _save_slide_image(im, out_base):
    """Lưu ảnh cho slide: JPEG nếu không có vùng trong suốt, ngược lại PNG.
    Trả đường dẫn file đã ghi (đuôi .jpg hoặc .png)."""
    if im.mode in ('RGBA', 'LA') or (im.mode == 'P' and 'transparency' in im.info):
        rgba = im.convert('RGBA')
        lo, _hi = rgba.getchannel('A').getextrema()
        if lo < 255:
            out = out_base + '.png'
            rgba.save(out, 'PNG', optimize=False, compress_level=6)
            return out
        im = rgba
    out = out_base + '.jpg'
    rgb = im.convert('RGB')
    try:
        rgb.info.pop('exif', None)
    except Exception:
        pass
    rgb.save(out, 'JPEG', quality=EXPORT_JPEG_Q, optimize=True, progressive=True,
             subsampling='4:2:0')
    return out


def _pptx_photo_path(path, temp_dir, max_px=None):
    """File chèn PPTX: đúng chiều (không EXIF Orientation 2–8) và đã thu về
    max_px (theo cỡ ô trên slide; mặc định EXPORT_MAX_PX).

    PowerPoint tự xoay JPEG theo tag — nếu PIL đã tính crop theo ảnh đứng
    mà file gốc vẫn còn Orientation=6/8 thì slide bị xoay thêm 90°.
    """
    if not path:
        return path
    max_px = int(max_px or EXPORT_MAX_PX)
    try:
        upright = G.exif_orientation(path) == 1
        small = os.path.getsize(path) <= _KEEP_ORIGINAL_BYTES
        if upright and small:
            with Image.open(path) as im0:
                if max(im0.size) <= max_px:
                    return path
    except Exception:
        return path
    try:
        key = hashlib.md5(
            f"slide|{max_px}|{EXPORT_JPEG_Q}|{os.path.abspath(path)}|"
            f"{os.path.getmtime(path)}".encode(errors='replace')).hexdigest()
    except Exception:
        key = hashlib.md5(f"slide|{path}".encode(errors='replace')).hexdigest()
    base = os.path.join(temp_dir, f"up_{key}")
    for ext in ('.jpg', '.png'):
        if os.path.exists(base + ext):
            return base + ext
    im = Image.open(path)
    try:
        try:
            im.draft('RGB', (max_px, max_px))   # JPEG: giải mã nhỏ luôn, nhanh hơn
        except Exception:
            pass
        im = G.exif_upright(im)
        if max(im.size) > max_px:
            im.thumbnail((max_px, max_px), Image.Resampling.LANCZOS)
        return _save_slide_image(im, base)
    except Exception:
        return path
    finally:
        try:
            im.close()
        except Exception:
            pass


def _place_avatar(slide, path, av, temp_dir):
    """Avatar center-crop lấp khung `ar` bằng crop_* của PPTX (không méo)."""
    a_ar = av.get('ar') or (4 / 3)
    w_in = av['w']
    h_in = w_in / a_ar
    src = _pptx_photo_path(path, temp_dir, slide_px(w_in, h_in))
    if av.get('fit') == 'contain':          # vừa khung: thấy trọn avatar, không cắt viền
        try:
            iw, ih = G.image_size_upright(path)
            pic = _add_contained_picture(slide, src, av['x'], av['y'], w_in, h_in, (iw / ih) if ih else a_ar)
            _set_pic_opacity(pic, av.get('opacity', 100))
            return pic
        except Exception:
            pass
    pic = slide.shapes.add_picture(src, Inches(av['x']), Inches(av['y']),
                                   width=Inches(w_in), height=Inches(h_in))
    try:
        iw, ih = G.image_size_upright(path)
        l, r, t, b = G.crop_fractions((iw / ih) if ih else a_ar, a_ar)
        pic.crop_left, pic.crop_right = l, r
        pic.crop_top, pic.crop_bottom = t, b
    except Exception:
        pass
    _set_pic_opacity(pic, av.get('opacity', 100))
    return pic


def _rounded_png(src_path, box_ar, radius_pct, temp_dir):
    """Ảnh bo góc: crop-fill về tỉ lệ ô + alpha bo góc → PNG tạm (cache theo
    nội dung tham số). Chỉ dùng khi radius > 0 (đường chậm)."""
    key = hashlib.md5(f"{src_path}|{os.path.getmtime(src_path)}|"
                      f"{box_ar:.4f}|{radius_pct}".encode()).hexdigest()
    out = os.path.join(temp_dir, f"r_{key}.png")
    if os.path.exists(out):
        return out
    im = Image.open(src_path)
    try:
        im.draft('RGB', (2048, 2048))
    except Exception:
        pass
    im = G.exif_upright(im)
    im = im.convert("RGB")
    im = G.center_crop_to_ar(im, box_ar)
    if im.width > 1800:
        im = im.resize((1800, max(1, int(1800 / box_ar))),
                       Image.Resampling.LANCZOS)
    im = im.convert("RGBA")
    rad = int((radius_pct / 100) * (min(im.size) / 2))
    mask = Image.new("L", im.size, 0)
    ImageDraw.Draw(mask).rounded_rectangle([0, 0, im.width, im.height],
                                           radius=rad, fill=255)
    im.putalpha(mask)
    im.save(out, "PNG")
    return out


def _add_contained_picture(slide, src, bx, by, bw, bh, iar):
    """Chèn ảnh vừa khít ô (letterbox), không crop, không kéo méo."""
    w, h = G.contain_dims(iar, 1.0, bw, bh)
    return slide.shapes.add_picture(
        src, Inches(bx + (bw - w) / 2), Inches(by + (bh - h) / 2),
        width=Inches(w), height=Inches(h))


def _photo_badge(slide, text, x, y, cell_h):
    """Nhãn số STT ở góc trên-trái ảnh (ô bo góc nền xanh đậm, chữ trắng) — đơn vị inch."""
    text = str(text)
    h = max(0.26, min(0.46, cell_h * 0.085))
    w = h * (0.9 + 0.5 * len(text))
    pad = h * 0.22
    sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x + pad), Inches(y + pad), Inches(w), Inches(h))
    try:
        sh.adjustments[0] = 0.3
    except Exception:
        pass
    sh.fill.solid()
    sh.fill.fore_color.rgb = RGBColor(13, 71, 161)
    sh.line.color.rgb = RGBColor(255, 255, 255)
    sh.line.width = Pt(1)
    sh.shadow.inherit = False
    tf = sh.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.word_wrap = False
    tf.text = text
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    para = tf.paragraphs[0]
    para.alignment = PP_ALIGN.CENTER
    run = para.runs[0]
    run.font.size = Pt(max(10, int(h * 72 * 0.6)))
    run.font.bold = True
    run.font.color.rgb = RGBColor(255, 255, 255)
    sh.name = 'STT ' + text
    return sh


def _place_images(slide, paths, area_cfg, img_ar, temp_dir, fx=None, labels=None):
    """Xếp lưới ảnh trong vùng — None trong paths = ô trống (slide trắng).
    `labels`: nhãn số STT cho từng ô (cùng thứ tự paths) — đóng ở góc trên-trái ảnh; None / '' = không đóng."""
    paths = list(paths or [])
    num = len(paths)
    if num == 0:
        return
    labels = list(labels or [])

    def badge(i, x, y, h):
        if i < len(labels) and labels[i] not in (None, ''):
            try:
                _photo_badge(slide, labels[i], x, y, h)
            except Exception as e:
                print('Badge err:', e)
    area = (area_cfg['x'], area_cfg['y'], area_cfg['w'],
            area_cfg.get('h', area_cfg['w'] * 0.66))
    gap = area_cfg.get('gap', 0.1)
    fit_mode = area_cfg.get('fit_mode', 'fill')
    radius = int(area_cfg.get('radius', 0) or 0)
    opacity = area_cfg.get('opacity', 100)
    fx = fx or {}
    bake_fx = FX.needed(fx)
    cells = G.grid_cells(area, num, img_ar, gap)

    for ci, (path, (bx, by, bw, bh)) in enumerate(zip(paths, cells)):
        if not path:
            try:
                sh = slide.shapes.add_shape(
                    MSO_SHAPE.RECTANGLE, Inches(bx), Inches(by),
                    Inches(bw), Inches(bh))
                sh.fill.solid()
                sh.fill.fore_color.rgb = RGBColor(245, 245, 245)
                sh.line.color.rgb = RGBColor(210, 210, 210)
                tf = sh.text_frame
                tf.text = 'THIẾU ẢNH'
                tf.vertical_anchor = MSO_ANCHOR.MIDDLE
                para = tf.paragraphs[0]
                para.alignment = PP_ALIGN.CENTER
                run = para.runs[0]
                run.font.size = Pt(max(9, min(20, int(bh * 9))))
                run.font.bold = True
                run.font.color.rgb = RGBColor(200, 60, 60)
            except Exception:
                pass
            badge(ci, bx, by, bh)
            continue
        iw = ih = 0
        try:
            iw, ih = G.image_size_upright(path)
            iar = (iw / ih) if ih else 1.0
        except Exception:
            iar = 1.0
        use_fit = G.photo_fit_mode(fit_mode, iw, ih)
        box_ar = bw / bh if bh else 1.0
        # Ảnh lấp đầy bị cắt viền: cần đủ px theo cạnh ngắn của ảnh → cạnh dài lớn hơn ô.
        cell_px = slide_px(bw, bh)
        if use_fit == 'fill' and iw and ih:
            iar_ = iw / ih
            cell_px = slide_px(max(bw, bh * iar_), max(bh, bw / iar_))
        pic = None
        baked = False

        if bake_fx:
            try:
                rp = FX.bake_export_png(path, fx, box_ar, use_fit, radius,
                                        temp_dir, opacity, px=slide_px(bw, bh))
                if rp:
                    if use_fit == 'fill':
                        pic = slide.shapes.add_picture(
                            rp, Inches(bx), Inches(by),
                            width=Inches(bw), height=Inches(bh))
                    else:
                        try:
                            with Image.open(rp) as im:
                                piw, pih = im.size
                            par = (piw / pih) if pih else 1.0
                        except Exception:
                            par = iar
                        pic = _add_contained_picture(
                            slide, rp, bx, by, bw, bh, par)
                    baked = True
            except Exception as e:
                print('Bake image err:', e)
                pic = None

        if pic is None and use_fit == 'fill':
            if radius > 0:
                try:
                    rp = _rounded_png(path, box_ar, radius, temp_dir)
                    pic = slide.shapes.add_picture(rp, Inches(bx), Inches(by),
                                                   width=Inches(bw), height=Inches(bh))
                except Exception:
                    pic = None
            if pic is None:
                src = _pptx_photo_path(path, temp_dir, cell_px)
                pic = slide.shapes.add_picture(src, Inches(bx), Inches(by),
                                               width=Inches(bw), height=Inches(bh))
                try:
                    l, r, t, b = G.crop_fractions(iar, box_ar)
                    pic.crop_left, pic.crop_right = l, r
                    pic.crop_top, pic.crop_bottom = t, b
                except Exception:
                    pass
        elif pic is None:
            src = _pptx_photo_path(path, temp_dir, cell_px)
            pic = _add_contained_picture(slide, src, bx, by, bw, bh, iar)
        if pic is not None and not baked:
            _set_pic_opacity(pic, opacity)
        if pic is not None:          # ảnh «vừa khung» nhỏ hơn ô → bám góc ảnh thật
            badge(ci, pic.left / 914400, pic.top / 914400, bh)
        else:
            badge(ci, bx, by, bh)


def _gradient_bg(w, h, c1=(0, 196, 204), c2=(125, 42, 232)):
    base = Image.new("RGB", (w, h), c1)
    top = Image.new("RGB", (w, h), c2)
    mask = Image.new("L", (w, h))
    data = []
    for y in range(h):
        v = int(255 * (y / max(1, h - 1)))
        data.extend([v] * w)
    mask.putdata(data)
    base.paste(top, (0, 0), mask)
    return base


def _dash_font(size):
    return FX._font(size)


def _render_stats_card(stats, temp_dir):
    n = max(1, len(stats))
    TW, TH, GAP = 300, 150, 20
    W, H = n * TW + (n - 1) * GAP, TH
    img = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    f_val, f_lab = _dash_font(44), _dash_font(20)
    for i, (label, value) in enumerate(stats):
        x0 = i * (TW + GAP)
        d.rounded_rectangle([x0, 0, x0 + TW - 1, H - 1], radius=18,
                            fill=(255, 255, 255, 38), outline=(255, 255, 255, 90),
                            width=2)
        vtxt = str(value)
        vb = d.textbbox((0, 0), vtxt, font=f_val)
        d.text((x0 + (TW - (vb[2] - vb[0])) / 2, 24), vtxt, font=f_val,
               fill=(255, 255, 255, 255))
        lb = d.textbbox((0, 0), str(label), font=f_lab)
        d.text((x0 + (TW - (lb[2] - lb[0])) / 2, 96), str(label), font=f_lab,
               fill=(220, 240, 255, 255))
    out = os.path.join(temp_dir, "dash_stats.png")
    img.save(out, "PNG")
    return out


def _render_pie_chart(data_dict, temp_dir):
    W, H = 640, 420
    img = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    colors = [(0, 211, 200), (125, 42, 232), (255, 159, 67), (46, 204, 113),
              (52, 152, 219), (231, 76, 60), (241, 196, 15), (149, 165, 166)]
    items = sorted(data_dict.items(), key=lambda kv: kv[1], reverse=True)
    if len(items) > 7:
        others = sum(v for _, v in items[7:])
        items = items[:7] + [("...", others)]
    total = sum(v for _, v in items) or 1
    box = [20, 20, 400, 400]
    start = -90.0
    font = _dash_font(20)
    for i, (label, val) in enumerate(items):
        extent = 360.0 * val / total
        d.pieslice(box, start, start + extent, fill=colors[i % len(colors)] + (255,),
                   outline=(255, 255, 255, 255), width=2)
        start += extent
    ly = 40
    for i, (label, val) in enumerate(items):
        c = colors[i % len(colors)]
        d.rectangle([430, ly, 454, ly + 24], fill=c + (255,),
                    outline=(255, 255, 255, 200))
        pct = 100.0 * val / total
        d.text((462, ly + 2), "{} — {} ({:.0f}%)".format(str(label)[:14], val, pct),
               font=font, fill=(255, 255, 255, 255))
        ly += 40
    out = os.path.join(temp_dir, "dash_pie.png")
    img.save(out, "PNG")
    return out


def _add_dashboard_slide(prs, layout_slide, job, temp_dir, total_slides):
    """Tương thích cũ — gọi overview đối chiếu ảnh × màn hình."""
    return _add_overview_slides(prs, layout_slide, job, temp_dir, job.groups)


def _ov_fill_cell(cell, text, *, size=11, bold=False, rgb=(15, 23, 42),
                  fill=None, align='left'):
    cell.text = str(text if text is not None else '')
    try:
        if fill:
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor(*fill)
        else:
            cell.fill.background()
    except Exception:
        pass
    tf = cell.text_frame
    tf.word_wrap = True
    try:
        tf.margin_left = Pt(4)
        tf.margin_right = Pt(4)
        tf.margin_top = Pt(2)
        tf.margin_bottom = Pt(2)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    except Exception:
        pass
    p = tf.paragraphs[0]
    p.font.size = Pt(size)
    p.font.bold = bold
    p.font.name = 'Arial'
    p.font.color.rgb = RGBColor(*rgb)
    p.alignment = {'center': PP_ALIGN.CENTER, 'right': PP_ALIGN.RIGHT
                   }.get(align, PP_ALIGN.LEFT)


def _ov_status_style(status):
    if status == 'thieu':
        return (254, 226, 226), (153, 27, 27)
    if status == 'du':
        return (220, 252, 231), (22, 101, 52)
    if status == 'thua':
        return (254, 243, 199), (146, 64, 14)
    if status == 'chua_excel':
        return (243, 244, 246), (75, 85, 99)
    return (224, 242, 254), (30, 64, 175)


def _add_overview_slides(prs, layout_slide, job, temp_dir, groups=None):
    """Trang đầu: từng cửa hàng — số ảnh vs số màn hình (đủ / thiếu)."""
    src = groups if groups is not None else job.groups
    by_code = job.excel_scope_by_code or job.excel_by_code
    merged = build_merged_groups(by_code)
    ov = build_overview(src, by_code, merged, job.qty_show)
    rows = ov['rows']
    n_pages = overview_page_count(len(rows))
    added = 0

    def chunk(page):
        if page == 0:
            return rows[:OV_FIRST]
        start = OV_FIRST + (page - 1) * OV_NEXT
        return rows[start:start + OV_NEXT]

    sw, sh, sx, mx, tw = _ov_metrics(job)
    for page in range(n_pages):
        slide = prs.slides.add_slide(layout_slide)
        bg = _gradient_bg(int(sw * 100), int(sh * 100))
        bg_path = os.path.join(temp_dir, f"ov_bg_{page}.png")
        bg.save(bg_path, "PNG")
        slide.shapes.add_picture(bg_path, 0, 0,
                                 width=prs.slide_width, height=prs.slide_height)

        tb = slide.shapes.add_textbox(Inches(mx), Inches(0.22),
                                      Inches(tw), Inches(0.55))
        p = tb.text_frame.paragraphs[0]
        title = "TỔNG QUAN — ẢNH × MÀN HÌNH"
        if n_pages > 1:
            title += f"   ({page + 1}/{n_pages})"
        p.text = title
        p.font.size = Pt(26)
        p.font.bold = True
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.font.name = 'Arial'

        sub = slide.shapes.add_textbox(Inches(mx + 0.03), Inches(0.72),
                                       Inches(tw - 0.1), Inches(0.32))
        sp = sub.text_frame.paragraphs[0]
        extra = ov['excel_no_photo']
        note = ""
        if extra:
            note = f"  ·  Excel còn {len(extra)} điểm chưa có ảnh"
        sp.text = ("Ngày xuất: "
                   + datetime.datetime.now().strftime("%d/%m/%Y %H:%M")
                   + "  ·  Ảnh ≥ màn hình = ĐỦ"
                   + note)
        sp.font.size = Pt(12)
        sp.font.color.rgb = RGBColor(230, 240, 255)
        sp.font.name = 'Arial'

        y_table = 1.12
        if page == 0:
            stats = [("Điểm", ov['n_stores']),
                     ("Ảnh", ov['n_photos']),
                     ("ĐỦ", ov['n_du']),
                     ("THIẾU ảnh", ov['n_thieu'])]
            card_path = _render_stats_card(stats, temp_dir)
            slide.shapes.add_picture(card_path, Inches(mx), Inches(1.08),
                                     width=Inches(tw))
            y_table = 2.42

        part = chunk(page)
        n_tbl = len(part) + 1
        headers = ['Mã', 'Tên điểm', 'Ảnh', 'Màn hình', 'Chênh', 'Kết luận']
        widths = [w * sx for w in (1.9, 4.55, 1.15, 1.45, 1.15, 2.15)]
        tbl_h = max(0.7, 0.32 * n_tbl)
        gt = slide.shapes.add_table(
            n_tbl, 6, Inches(mx), Inches(y_table),
            Inches(tw), Inches(min(tbl_h, sh - y_table - 0.2)))
        table = gt.table
        table.first_row = True
        for i, w in enumerate(widths):
            table.columns[i].width = Inches(w)
        for i, h in enumerate(headers):
            _ov_fill_cell(table.cell(0, i), h, size=11, bold=True,
                          rgb=(255, 255, 255), fill=(14, 86, 200),
                          align='center' if i >= 2 else 'left')
        for r, rec in enumerate(part, 1):
            bg_c, fg_c = _ov_status_style(rec['status'])
            delta = rec['delta']
            dtxt = f"{delta:+d}" if rec['screens'] else "—"
            vals = [
                rec['code'],
                (rec['name'][:42] + ('…' if len(rec['name']) > 42 else '')),
                rec['photos'],
                rec['screens'] if rec['screens'] else "—",
                dtxt,
                rec['label'],
            ]
            aligns = ['left', 'left', 'center', 'center', 'center', 'center']
            for c, (val, al) in enumerate(zip(vals, aligns)):
                _ov_fill_cell(table.cell(r, c), val, size=11, bold=(c == 5),
                              rgb=fg_c, fill=bg_c, align=al)
        added += 1
    return added


def _add_store_index_slides(prs, layout_slide, job, groups, temp_dir):
    """Trang đầu PPTX: list cửa hàng kiểu Overview, STT = thứ tự slide ảnh."""
    merged = build_merged_groups(job.excel_by_code)
    rows = build_store_index(groups, job.excel_by_code, merged, job.qty_show, job.list_no or None)
    by_list = bool(job.list_no)
    if by_list:     # chèn dòng tên nhóm (như list gửi khách) mỗi khi đổi nhóm
        disp, last = [], None
        for rec in rows:
            if rec.get('group') != last:
                last = rec.get('group')
                if last:
                    disp.append({'_group': last})
            disp.append(rec)
    else:
        disp = rows
    n_pages = store_index_page_count(len(disp))
    if n_pages <= 0:
        return 0
    added = 0
    sw, sh, sx, mx, tw = _ov_metrics(job)
    for page in range(n_pages):
        part = disp[page * IDX_PER:(page + 1) * IDX_PER]
        items = [x for x in part if '_group' not in x]
        slide = prs.slides.add_slide(layout_slide)
        bg = _gradient_bg(int(sw * 100), int(sh * 100))
        bg_path = os.path.join(temp_dir, f"idx_bg_{id(groups)}_{page}.png")
        bg.save(bg_path, "PNG")
        slide.shapes.add_picture(bg_path, 0, 0,
                                 width=prs.slide_width, height=prs.slide_height)

        tb = slide.shapes.add_textbox(Inches(mx), Inches(0.22),
                                      Inches(tw), Inches(0.55))
        p = tb.text_frame.paragraphs[0]
        title = "LIST CỬA HÀNG — THEO LIST GỬI KHÁCH" if by_list else "LIST CỬA HÀNG — THỨ TỰ SLIDE"
        if n_pages > 1:
            title += f"   ({page + 1}/{n_pages})"
        p.text = title
        p.font.size = Pt(26)
        p.font.bold = True
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.font.name = 'Arial'

        sub = slide.shapes.add_textbox(Inches(mx + 0.03), Inches(0.72),
                                       Inches(tw - 0.1), Inches(0.32))
        sp = sub.text_frame.paragraphs[0]
        if by_list:
            sp.text = (f"{len(rows)} điểm  ·  thứ tự và số No. giữ đúng list"
                       f"{(' «' + job.list_name + '»') if job.list_name else ''}  ·  "
                       + datetime.datetime.now().strftime("%d/%m/%Y %H:%M"))
        else:
            sp.text = (f"STT {items[0]['stt']}–{items[-1]['stt']} / {len(rows)} điểm  ·  "
                       "Cùng thứ tự ảnh phía sau  ·  không xếp lại theo đủ/thiếu  ·  "
                       + datetime.datetime.now().strftime("%d/%m/%Y %H:%M"))
        sp.font.size = Pt(12)
        sp.font.color.rgb = RGBColor(230, 240, 255)
        sp.font.name = 'Arial'

        n_tbl = len(part) + 1
        headers = ['No.' if by_list else 'STT', 'Mã', 'Tên điểm', 'Ảnh', 'Màn hình', 'Kết luận']
        widths = [w * sx for w in (0.7, 2.05, 4.55, 1.15, 1.45, 2.5)]
        y_table = 1.12
        tbl_h = max(0.7, 0.32 * n_tbl)
        gt = slide.shapes.add_table(
            n_tbl, 6, Inches(mx), Inches(y_table),
            Inches(tw), Inches(min(tbl_h, sh - y_table - 0.2)))
        table = gt.table
        table.first_row = True
        for i, w in enumerate(widths):
            table.columns[i].width = Inches(w)
        for i, h in enumerate(headers):
            _ov_fill_cell(table.cell(0, i), h, size=11, bold=True,
                          rgb=(255, 255, 255), fill=(14, 86, 200),
                          align='center' if i in (0, 3, 4, 5) else 'left')
        for r, rec in enumerate(part, 1):
            if '_group' in rec:          # dòng tên nhóm, gộp cả hàng
                cell = table.cell(r, 0)
                cell.merge(table.cell(r, 5))
                _ov_fill_cell(cell, rec['_group'], size=11, bold=True, rgb=(255, 255, 255),
                              fill=(30, 58, 138), align='left')
                continue
            bg_c, fg_c = _ov_status_style(rec.get('status'))
            name = rec['name']
            vals = [
                rec['stt'],
                rec['code'],
                (name[:42] + ('…' if len(name) > 42 else '')),
                rec['photos'],
                rec.get('screens') or '—',
                rec.get('label') or '',
            ]
            aligns = ['center', 'left', 'left', 'center', 'center', 'center']
            for c, (val, al) in enumerate(zip(vals, aligns)):
                _ov_fill_cell(table.cell(r, c), val, size=11, bold=(c in (0, 5)),
                              rgb=fg_c, fill=bg_c, align=al)
        added += 1
    return added


# ════════════════════════════════════════════════════════════
#  Hàm xuất chính
# ════════════════════════════════════════════════════════════
def _try_export_pdf(pptx_path, log):
    """Xuất PDF cạnh PPTX — cần Microsoft PowerPoint trên Windows."""
    pdf_path = os.path.splitext(pptx_path)[0] + '.pdf'
    try:
        import comtypes.client
        pp = comtypes.client.CreateObject('PowerPoint.Application')
        pp.Visible = 1
        pres = pp.Presentations.Open(os.path.abspath(pptx_path), WithWindow=False)
        pres.SaveAs(os.path.abspath(pdf_path), 32)
        pres.Close()
        pp.Quit()
        log(f'PDF: {pdf_path}')
        return pdf_path
    except Exception as e:
        log(f'Không xuất PDF ({os.path.basename(pptx_path)}): {e}')
        return ''


def _export_groups_to_pptx(job, groups, out_path, rep, temp_dir, log, progress_cb,
                         cancel, done_start, total_slides, include_overview=False,
                         include_store_index=False):
    """Ghi một file PPTX từ dict groups."""
    from . import design as D
    # màu chữ 'auto' → đen / trắng theo nền dưới từng phần tử (tính một lần cho cả file)
    L = D.resolve_auto_colors(job.layout, job.bg_image, *_job_slide_wh(job))
    extras = {e['id']: e for e in D.clean_extras(L.get('extras'))}
    draw_order = D.draw_order({**L, 'extras': list(extras.values())})
    font_cfg = L.get('font', {})
    vis = job.visible or {}
    merged = build_merged_groups(job.excel_by_code)
    fx = job.fx or {}

    def shown(name):
        return vis.get(name, True)

    stem, ext = os.path.splitext(out_path)
    ext = ext or '.pptx'
    prs = _new_prs(job.slide_w, job.slide_h)
    layout_slide = _blank_layout(prs)
    slide_count, part, done = 0, 1, done_start
    part_cap = G.file_part_limit(job.slides_per_file)
    blanks_here = []                    # slide có ô «THIẾU ẢNH» của file đang dựng

    def save_part(last=False):
        nonlocal prs, layout_slide, slide_count, part
        target = out_path if (last and part == 1) else f"{stem}_Part_{part}{ext}"
        prs.save(target)
        rep.files.append(target)
        for b in blanks_here:
            rep.blank_slides.append({**b, 'file': os.path.basename(target)})
        blanks_here.clear()
        log(f'Đã lưu: {target}')
        if job.export_pdf:
            _try_export_pdf(target, log)

    if include_store_index and job.store_index and groups:
        try:
            n_add = _add_store_index_slides(
                prs, layout_slide, job, groups, temp_dir)
            slide_count += n_add
            rep.slides += n_add
            done += n_add
            log(f'Đã tạo {n_add} slide list cửa hàng (trang đầu, đúng thứ tự ảnh).')
            if progress_cb:
                progress_cb(done, total_slides)
        except Exception as e:
            log(f'Lỗi list cửa hàng: {e}')

    if include_overview and fx.get('dashboard'):
        try:
            n_add = _add_overview_slides(prs, layout_slide, job, temp_dir, groups)
            slide_count += n_add
            rep.slides += n_add
            done += n_add
            log(f'Đã tạo {n_add} slide Overview.')
            if progress_cb:
                progress_cb(done, total_slides)
        except Exception as e:
            log(f'Lỗi overview: {e}')

    sort_hint = ('thứ tự list Excel' if job.sort_mode == 'list'
                 else 'tỉnh/thành Bắc → Nam, rồi quận')
    log(f'Thứ tự slide: {sort_hint}.')

    for stt, (code, paths) in enumerate(groups.items(), 1):
        if cancel is not None and cancel.is_set():
            raise ExportCancelled()
        paths = [p for p in (paths or []) if p]
        row, mcode, kind = match_row(code, job.excel_by_code, merged)
        if kind == 'fuzzy':
            rep.fuzzy.append((code, mcode))
            log(f"≈ Mã '{code}' khớp gần đúng với Excel '{mcode}'")
        elif kind == 'none' and job.excel_by_code:
            rep.unmatched.append(code)

        name_val = str(clean(row.get('Name'))).strip() or code
        ln = (job.list_no or {}).get(code)
        if job.list_no:                  # đánh số như list gửi khách: «23. HIGHLANDS COFFEE …»
            stt = ln.get('no') if ln and ln.get('no') not in (None, '') else ''
            if stt != '':
                name_val = f"{stt}. {name_val}"
        elif job.slide_number:           # không có list: số = thứ tự slide, trùng cột STT của trang «List cửa hàng»
            ln = {'no': stt}
            name_val = f"{stt}. {name_val}"
        if job.pad_blank_slides and job.pad_required is not None:
            sq = required_photos(row, job.pad_required.get('types'), job.pad_required.get('gp_full'))
        else:
            sq = (screen_qty(row, job.pad_qty_show if job.pad_qty_show is not None else job.qty_show)
                  if job.pad_blank_slides else 0)
        photo_n = len(paths)
        info_rows = build_info_rows(row, photo_n or sq or 1, job.qty_show)
        sibs = [r for r in (job.excel_rows or [])
                if str(r.get('Code_RP') or '').strip().upper()
                == str((row or {}).get('Code_RP') or mcode or code or '').upper()]
        info_table = build_info_table(row, sibs or [row], job.qty_show)
        nelson_table = (build_nelson_table(row, sibs or [row], job.qty_show)
                        if (job.slide_style or 'report') == 'nelson' else None)
        avatar_path = job.avatar_map.get(code.upper())
        if not avatar_path and shown('avatar'):
            rep.missing_avatars.append(code)

        batches = G.build_slide_batches(
            paths, job.n_per_slide, sq, job.pad_blank_slides, job.pad_exact)
        K = len(batches)
        # số STT của list đóng lên từng ảnh: 1 ô → «20», nhiều ô → «20-1», «20-2»… (đếm xuyên các slide của điểm)
        badge_no = (ln.get('no') if job.list_photo_number and ln and ln.get('no') not in (None, '') else None)
        cells_total = sum(len(b) for b in batches)
        cell_seen = 0
        for k, batch in enumerate(batches, 1):
            if cancel is not None and cancel.is_set():
                raise ExportCancelled()
            if part_cap > 0 and slide_count >= part_cap:
                save_part()
                part += 1
                prs = _new_prs(job.slide_w, job.slide_h)
                layout_slide = _blank_layout(prs)
                slide_count = 0

            slide = prs.slides.add_slide(layout_slide)
            slide_count += 1
            rep.slides += 1
            cell_base = cell_seen
            cell_seen += len(batch)
            n_blank = sum(1 for x in batch if not x)
            if n_blank:
                blanks_here.append({'code': code, 'name': name_val, 'slide': slide_count, 'blanks': n_blank,
                                    'photos': photo_n, 'screens': int(sq or 0)})
            if job.bg_image:
                try:
                    _add_bg(slide, prs, job.bg_image)
                except Exception as e:
                    log(f'Lỗi ảnh nền: {e}')

            def draw_fixed(name):
                if name == 'image' and shown('image'):
                    fx_img = dict(job.fx or {})
                    fx_img.update(location_fx_fields(row))
                    labs = None
                    if badge_no is not None:
                        labs = [str(badge_no) if cells_total <= 1 else f'{badge_no}-{cell_base + j}'
                                for j in range(1, len(batch) + 1)]
                    _place_images(slide, batch, L['image'], job.img_ar, temp_dir, fx_img, labs)
                if name == 'avatar' and shown('avatar') and avatar_path:
                    try:
                        _place_avatar(slide, avatar_path, L['avatar'], temp_dir)
                    except Exception as e:
                        log(f'Lỗi avatar {code}: {e}')
                if name == 'title' and shown('title'):
                    tcfg = L['title']
                    tx, ty, tw, thh = G.title_box(tcfg, job.slide_w)
                    tb = slide.shapes.add_textbox(Inches(tx), Inches(ty),
                                                  Inches(tw), Inches(thh))
                    _style_fit_textbox(
                        tb, G.title_string(tcfg, name_val, k, K), tw, thh,
                        tcfg.get('size', 23),
                        font_name=tcfg.get('font') or font_cfg.get('name', 'Arial'),
                        bold=font_cfg.get('bold', True),
                        italic=font_cfg.get('italic', False),
                        rgb=_hex_rgb(tcfg.get('color') or
                                     font_cfg.get('color') or '#000000'),
                        align=tcfg.get('align', 'left'),
                        max_lines=tcfg.get('max_lines', 2),
                        min_size=tcfg.get('min_size', 12),
                        opacity=tcfg.get('opacity', 100),
                        tracking=tcfg.get('tracking', 0))
                if name == 'info' and shown('info'):
                    style = job.slide_style or 'report'
                    if style == 'saleskit':
                        _add_saleskit_table(slide, info_table, L['info'], font_cfg)
                    elif style == 'nelson':
                        _add_nelson_table(slide, nelson_table, L['info'], font_cfg)
                    else:
                        _add_info_table(slide, info_rows, L['info'], font_cfg)
                if name == 'channel' and shown('channel') and job.channel_enabled:
                    ccfg = L['channel']
                    tb = slide.shapes.add_textbox(
                        Inches(ccfg['x']), Inches(ccfg['y']),
                        Inches(ccfg['w']), Inches(ccfg.get('h', 0.5)))
                    ch_txt = (_address_line(row) if (job.slide_style or 'report') == 'nelson'
                              else channel_text(row, job.channel_template))
                    _style_fit_textbox(
                        tb, ch_txt,
                        ccfg['w'], ccfg.get('h', 0.5), ccfg.get('size', 10),
                        font_name=ccfg.get('font') or font_cfg.get('name', 'Arial'),
                        bold=font_cfg.get('bold', True),
                        italic=font_cfg.get('italic', False),
                        rgb=_hex_rgb(ccfg.get('color') or
                                     font_cfg.get('color') or '#000000'),
                        align=ccfg.get('align', 'left'),
                        max_lines=ccfg.get('max_lines', 2),
                        min_size=ccfg.get('min_size', 8),
                        opacity=ccfg.get('opacity', 100),
                        tracking=ccfg.get('tracking', 0))

            vars_ = None
            for item in draw_order:
                if item in extras:
                    if vars_ is None:
                        vars_ = D.slide_vars(row, code, k, K, photo_n, stt, job.qty_show)
                    D.add_extra(slide, extras[item], vars_, temp_dir, log, rep.text_overflow)
                else:
                    draw_fixed(item)

            done += 1
            if progress_cb:
                progress_cb(done, total_slides)

    save_part(last=True)
    if include_store_index and job.store_index and groups:
        try:
            rows = build_store_index(
                groups, job.excel_by_code,
                build_merged_groups(job.excel_by_code), job.qty_show, job.list_no or None)
            xlsx = store_index_xlsx_path(out_path)
            write_store_index_xlsx(xlsx, rows, by_list=bool(job.list_no))
            if xlsx not in rep.files:
                rep.files.append(xlsx)
            log(f'List cửa hàng (Excel): {xlsx}')
        except Exception as e:
            log(f'Không ghi được Excel list cửa hàng: {e}')
    return done


def export_pptx(job: ExportJob, progress_cb=None, log_cb=None, cancel=None):
    """Chạy trong worker thread. Trả ExportReport."""
    t0 = time.time()
    rep = ExportReport()
    log = log_cb or (lambda s: None)
    temp_dir = tempfile.mkdtemp(prefix='autopptx2_')

    merged = build_merged_groups(job.excel_by_code)
    groups = filter_groups_by_geo(
        job.groups, job.excel_by_code, merged,
        city=job.city_filter, district=job.district_filter)
    if not job.list_no:      # có list bán hàng: giữ ĐÚNG thứ tự list đã xếp ở bước chuẩn bị
        groups = order_groups(
            groups, job.excel_by_code, merged, job.excel_rows, job.sort_mode,
            order_rows=job.sort_rows or job.excel_rows)
    rep.groups = len(groups)

    fx = job.fx or {}
    chunks = group_export_chunks(
        groups, job.excel_by_code, merged, job.split_export_by, job.excel_rows)
    ov_by_code = job.excel_scope_by_code or job.excel_by_code
    ov_merged = merged if ov_by_code is job.excel_by_code else build_merged_groups(ov_by_code)
    extra_pages = 0
    for cg in chunks.values():
        if not cg:
            continue
        if fx.get('dashboard'):
            extra_pages += overview_page_count(
                len(build_overview(cg, ov_by_code, ov_merged, job.qty_show)['rows']))
        if job.store_index:
            extra_pages += store_index_page_count(len(cg))
    _, body_slides, _ = estimate(
        groups, job.n_per_slide, overview_rows=0,
        slides_per_file=job.slides_per_file, by_code=job.excel_by_code,
        merged=merged, pad_blank=job.pad_blank_slides, store_index=False,
        qty_show=job.qty_show, pad_qty_show=job.pad_qty_show)
    total_slides = body_slides + extra_pages

    stem, ext = os.path.splitext(job.out_path)
    ext = ext or '.pptx'

    try:
        if job.pad_blank_slides:
            log('Bật slide trắng / ô trống theo số màn trên Excel.')
        if job.split_export_by and job.split_export_by != 'none':
            log(f'Tách file theo {job.split_export_by}: {len(chunks)} phần.')
        elif G.file_part_limit(job.slides_per_file):
            log(f'Chia file mỗi {G.file_part_limit(job.slides_per_file)} slide.')
        else:
            log('Gộp mọi slide vào một file PPTX.')

        done = 0
        for chunk_name, chunk_groups in chunks.items():
            if not chunk_groups:
                continue
            if chunk_name:
                out_path = f"{stem}_{_safe_filename_part(chunk_name)}{ext}"
            else:
                out_path = job.out_path
            done = _export_groups_to_pptx(
                job, chunk_groups, out_path, rep, temp_dir, log, progress_cb,
                cancel, done, total_slides,
                include_overview=bool(fx.get('dashboard')),
                include_store_index=bool(job.store_index))
    except ExportCancelled:
        rep.cancelled = True
        log('Đã huỷ xuất — không lưu file dở dang.')
    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)

    if not rep.cancelled:
        rep.no_exif_date = no_exif_date_report(job, job.groups)
    rep.seconds = time.time() - t0
    return rep


def _save_stamped_image(im, out_path):
    ext = os.path.splitext(out_path)[1].lower()
    if ext in ('.jpg', '.jpeg'):
        im.convert('RGB').save(out_path, 'JPEG', quality=95, subsampling=0)
    elif ext == '.webp':
        im.save(out_path, 'WEBP', quality=95)
    else:
        im.save(out_path, 'PNG')


STAMP_WORKERS = 4                 # số luồng đóng dấu song song (PIL nhả GIL khi giải mã / nén JPEG)


def export_stamped_images(job: ExportJob, out_dir, progress_cb=None, log_cb=None,
                        cancel=None):
    """Lưu ảnh đã đóng dấu (ngày/vị trí) — không tạo PPTX."""
    t0 = time.time()
    rep = ExportReport(groups=len(job.groups))
    log = log_cb or (lambda s: None)
    os.makedirs(out_dir, exist_ok=True)
    merged = build_merged_groups(job.excel_by_code)
    groups = filter_groups_by_geo(
        job.groups, job.excel_by_code, merged,
        city=job.city_filter, district=job.district_filter)
    groups = order_groups(
        groups, job.excel_by_code, merged, job.excel_rows, job.sort_mode,
        order_rows=job.sort_rows or job.excel_rows)
    items = [(code, p) for code, paths in groups.items()
             for p in (paths or []) if p]
    total = max(1, len(items))
    log(f'Đóng dấu {len(items)} ảnh → {out_dir}')

    # khớp FILE TỔNG một lần mỗi mã; đặt tên đích trước (chạy song song không đè tên nhau)
    rows = {}
    for code, _p in items:
        if code in rows:
            continue
        row, mcode, kind = match_row(code, job.excel_by_code, merged)
        rows[code] = row
        if kind == 'fuzzy':
            rep.fuzzy.append((code, mcode))
        elif kind == 'none' and job.excel_by_code:
            rep.unmatched.append(code)
    plan, used = [], set()
    for code, path in items:
        dest_dir = os.path.join(out_dir, code)
        base, ext = os.path.splitext(os.path.basename(path))
        ext = ext or '.jpg'
        out_path, n = os.path.join(dest_dir, base + ext), 2
        while out_path in used or os.path.exists(out_path):
            out_path = os.path.join(dest_dir, f'{base}_{n}{ext}')
            n += 1
        used.add(out_path)
        plan.append((code, path, out_path))
    for code in rows:
        os.makedirs(os.path.join(out_dir, code), exist_ok=True)

    def work(item):
        code, path, out_path = item
        if cancel is not None and cancel.is_set():
            return None
        fx_img = dict(job.fx or {})
        fx_img.update(location_fx_fields(rows[code]))
        im = FX.stamp_original(path, fx_img, allow_net=True)
        if im is None:
            return ('err', path, 'không mở được ảnh')
        try:
            _save_stamped_image(im, out_path)
            return ('ok', out_path, '')
        except Exception as e:
            return ('err', path, str(e))

    from concurrent.futures import ThreadPoolExecutor
    workers = max(1, min(STAMP_WORKERS, os.cpu_count() or 2))
    with ThreadPoolExecutor(workers, thread_name_prefix='stamp') as ex:
        for i, res in enumerate(ex.map(work, plan), 1):
            if res is None:
                continue
            kind, path, err = res
            if kind == 'ok':
                rep.files.append(path)
                rep.slides += 1
            else:
                log(f'Lỗi ảnh {os.path.basename(path)}: {err}')
            if progress_cb:
                progress_cb(i, total)
    if cancel is not None and cancel.is_set():
        rep.cancelled = True
        log('Đã huỷ — giữ ảnh đã lưu.')
    else:
        rep.no_exif_date = no_exif_date_report(job, job.groups)

    rep.seconds = time.time() - t0
    return rep
