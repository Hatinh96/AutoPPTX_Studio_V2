"""Thiết kế slide kiểu Canva: phần tử tự do, màu tự tương phản, AI chỉnh bằng lệnh, nhập mẫu PPTX."""
import base64
import io
import json
import os
import sys
import tempfile
import time
import unittest
import urllib.parse

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

from PIL import Image  # noqa: E402

from autopptx2 import design as D  # noqa: E402
import test_remote_mcp as T  # noqa: E402


def png(w, h, color):
    b = io.BytesIO()
    Image.new('RGB', (w, h), color).save(b, 'PNG')
    return b.getvalue()


class DesignUnitTest(unittest.TestCase):
    def test_clean_and_colors(self):
        e = D.clean_extra({'type': 'text', 'text': 'Xin chào\x01', 'size': 999, 'color': 'trắng',
                           'fill': 'abc', 'align': 'center', 'bogus': 1, 'id': 'title'})
        self.assertEqual((e['size'], e['color'], e['fill'], e['align']), (200, '#FFFFFF', '#AABBCC', 'center'))
        self.assertNotEqual(e['id'], 'title')                  # không trùng tên khối cố định
        self.assertNotIn('bogus', e)
        self.assertEqual(D.clean_extra({'type': 'text', 'color': 'auto'})['color'], 'auto')
        with self.assertRaises(ValueError):
            D.clean_extra({'type': 'rect', 'fill': 'auto'}, strict=True)
        with self.assertRaises(ValueError):
            D.clean_extra({'type': 'video'})
        self.assertEqual(D.fill_vars('{ten_diem} · {tuan} · {la}', {'ten_diem': 'A', 'tuan': 'W48'}), 'A · W48 · {la}')

    def test_apply_ops_and_describe(self):
        from autopptx2 import pipeline as P
        base = P.preset_template('Báo cáo')
        p, notes = D.apply_ops(base, [
            {'op': 'add', 'type': 'text', 'id': 'tag', 'text': 'BÁO CÁO {tuan}', 'w': 3, 'h': 0.5,
             'position': 'top_right', 'fill': '#1774D2', 'color': 'auto'},
            {'op': 'add', 'type': 'rect', 'w': 13.33, 'h': 0.2, 'position': 'bottom_center', 'fill': 'cam'},
            {'op': 'update', 'id': 'title', 'color': 'auto', 'size': 30},
            {'op': 'delete', 'id': 'avatar'},
            {'op': 'order', 'id': 'tag', 'to': 'back'},
        ], 13.33, 7.5)
        lay = p['layout']
        tag = next(e for e in lay['extras'] if e['id'] == 'tag')
        self.assertEqual((tag['x'], tag['y']), (round(13.33 - 0.3 - 3, 3), 0.3))
        self.assertEqual((lay['title']['color'], lay['title']['size']), ('auto', 30))
        self.assertIs(p['opts']['visible']['avatar'], False)
        self.assertEqual(lay['order'][0], 'tag')
        self.assertEqual(len(notes), 4)
        self.assertNotIn('extras', base['layout'])            # không sửa bản gốc
        desc = D.describe(p, 13.33, 7.5)
        self.assertIn('{ten_diem}', desc['variables'])
        self.assertEqual({e['id'] for e in desc['elements'] if e['kind'] == 'extra'} >= {'tag'}, True)
        with self.assertRaises(ValueError):
            D.apply_ops(base, [{'op': 'update', 'id': 'khongco', 'size': 3}], 13.33, 7.5)
        with self.assertRaises(ValueError):
            D.apply_ops(base, [{'op': 'update', 'id': 'title', 'text': 'x'}], 13.33, 7.5)

    def test_auto_contrast(self):
        with tempfile.TemporaryDirectory() as td:
            bg = os.path.join(td, 'bg.png')
            im = Image.new('RGB', (1600, 900), (255, 255, 255))
            im.paste((10, 10, 40), (0, 0, 1600, 200))           # dải tối phía trên
            im.save(bg)
            lay = {'title': {'x': .3, 'y': .2, 'w': 8, 'h': .8, 'color': 'auto', 'align': 'left'},
                   'channel': {'x': .3, 'y': 6.8, 'w': 5, 'h': .4, 'color': 'auto'},
                   'extras': [{'id': 'a', 'type': 'text', 'x': 1, 'y': 4, 'w': 2, 'h': 1, 'color': 'auto',
                               'fill': '#000000'}]}
            r = D.resolve_auto_colors(lay, bg, 13.33, 7.5)
            self.assertEqual(r['title']['color'], D.AUTO_LIGHT)
            self.assertEqual(r['channel']['color'], D.AUTO_DARK)
            self.assertEqual(r['extras'][0]['color'], D.AUTO_LIGHT)   # theo màu nền của chính khung
            self.assertEqual(lay['title']['color'], 'auto')
            # chữ nằm trên dải màu tối (phần tử bên dưới) → chữ trắng dù ảnh nền chỗ đó sáng
            lay2 = {'channel': {'x': .3, 'y': 7.0, 'w': 5, 'h': .4, 'color': 'auto'},
                    'extras': [{'id': 'bar', 'type': 'rect', 'x': 0, 'y': 6.9, 'w': 13.33, 'h': .6, 'fill': '#14286E'}],
                    'order': ['bar', 'channel']}
            self.assertEqual(D.resolve_auto_colors(lay2, bg, 13.33, 7.5)['channel']['color'], D.AUTO_LIGHT)
            lay2['order'] = ['channel', 'bar']                  # dải nằm TRÊN chữ thì không tính
            self.assertEqual(D.resolve_auto_colors(lay2, bg, 13.33, 7.5)['channel']['color'], D.AUTO_DARK)

    def test_geocode_shared_per_point(self):
        """Ảnh cùng một điểm (GPS lệch vài chục mét) chỉ tra địa chỉ 1 lần, kể cả khi nhiều luồng cùng tra."""
        import threading
        from autopptx2 import effects as E
        calls = []

        def fake(lat, lon):
            calls.append((lat, lon))
            time.sleep(0.2)
            return 'Đường Thử\nPhường Thử'

        saved = (E._reverse_geocode, E.GEO_CACHE_PATH, E._geo_mem, E._geo_disk, E._geo_disk_mtime)
        with tempfile.TemporaryDirectory() as td:
            E._reverse_geocode, E.GEO_CACHE_PATH = fake, os.path.join(td, 'geo.json')
            E._geo_mem, E._geo_disk, E._geo_disk_mtime = {}, None, None
            try:
                pts = [(10.77690, 106.70090), (10.77712, 106.70101), (10.77670, 106.70071)]   # lệch ~30 m
                out = []
                ths = [threading.Thread(target=lambda p=p: out.append(E.place_name_from_coords(*p))) for p in pts]
                [t.start() for t in ths]
                [t.join() for t in ths]
                self.assertEqual(len(calls), 1)
                self.assertEqual(set(out), {'Đường Thử\nPhường Thử'})
                E.place_name_from_coords(10.79, 106.70)                   # điểm khác (~1,4 km) → tra mới
                self.assertEqual(len(calls), 2)
                E._geo_mem, E._geo_disk, E._geo_disk_mtime = {}, None, None
                self.assertEqual(E.place_name_from_coords(10.7770, 106.7010, allow_net=False), 'Đường Thử\nPhường Thử')
            finally:
                (E._reverse_geocode, E.GEO_CACHE_PATH, E._geo_mem, E._geo_disk, E._geo_disk_mtime) = saved

    def test_import_pptx(self):
        from pptx import Presentation
        from pptx.util import Inches, Pt
        from pptx.enum.shapes import MSO_SHAPE
        from pptx.dml.color import RGBColor
        prs = Presentation()
        prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
        s = prs.slides.add_slide(prs.slide_layouts[6])
        s.shapes.add_picture(io.BytesIO(png(160, 90, (30, 30, 30))), 0, 0, prs.slide_width, prs.slide_height)
        s.shapes.add_picture(io.BytesIO(png(400, 300, (200, 0, 0))), Inches(.5), Inches(1.2), Inches(8), Inches(6))
        s.shapes.add_picture(io.BytesIO(png(60, 30, (0, 0, 200))), Inches(11.5), Inches(.2), Inches(1.4), Inches(.7))
        tb = s.shapes.add_textbox(Inches(.5), Inches(.2), Inches(6), Inches(.8))
        tb.text_frame.text = 'Tiêu đề mẫu'
        r = tb.text_frame.paragraphs[0].runs[0]
        r.font.size, r.font.bold, r.font.color.rgb = Pt(28), True, RGBColor(0xFF, 0xCC, 0x00)
        sh = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(9), Inches(2), Inches(3), Inches(1))
        sh.fill.solid()
        sh.fill.fore_color.rgb = RGBColor(0x17, 0x74, 0xD2)
        buf = io.BytesIO()
        prs.save(buf)
        saved = []
        res = D.import_pptx(buf.getvalue(), 1, lambda b, ext, hint: saved.append(hint) or f'users/1/{hint}.{ext}')
        self.assertEqual(res['slide_size'], '16:9')
        self.assertEqual(res['background'], 'users/1/nen.png')
        self.assertAlmostEqual(res['image_box']['w'], 8.0, places=1)
        kinds = sorted(e['type'] for e in res['extras'])
        self.assertEqual(kinds, ['image', 'rect', 'text'])
        t = next(e for e in res['extras'] if e['type'] == 'text')
        self.assertEqual((t['text'], t['size'], t['bold'], t['color']), ('Tiêu đề mẫu', 28, True, '#FFCC00'))
        self.assertEqual(next(e for e in res['extras'] if e['type'] == 'rect')['fill'], '#1774D2')


class GdriveCrawlTest(unittest.TestCase):
    """Đọc cây thư mục Google Drive song song theo tầng; thư mục quá sâu được đếm, không im lặng."""

    def test_parallel_tree_and_skipped_deep(self):
        import importlib.util          # nạp bản thật theo đường dẫn (sys.modules['linkfetch'] có thể là bản giả)
        spec = importlib.util.spec_from_file_location('linkfetch_real', os.path.join(ROOT, 'server', 'linkfetch.py'))
        LF = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(LF)
        tree = {'ROOTID00001': [('folder', 'PLANA000001', 'Plan A'), ('folder', 'PLANB000001', 'Plan B'),
                                ('file', 'F0000000001', 'LNK01_1.jpg')],
                'PLANA000001': [('file', 'F0000000002', 'LNK02_1.jpg'), ('folder', 'DEEP0000000', 'Sâu')],
                'PLANB000001': [('file', 'F0000000003', 'LNK03_1.jpg')],
                'DEEP0000000': [('file', 'F0000000004', 'LNK04_1.jpg')]}

        def page(fid):
            rows = ''.join(
                f'<div class="flip-entry" id="entry-{i}" tabindex="0"><a href="https://drive.google.com/'
                f'{"drive/folders" if k == "folder" else "file/d"}/{i}/view" target="_blank">'
                f'<div class="flip-entry-title">{n}</div></a></div>' for k, i, n in tree.get(fid, []))
            return f'<div class="flip-entries">{rows}</div>'.encode()

        old_get, old_depth = LF._get, LF.MAX_DEPTH
        LF._get = lambda url, *a, **k: page(url.rsplit('=', 1)[1])
        LF.MAX_DEPTH = 1
        try:
            prov, out, info = LF.list_photos_info('https://drive.google.com/drive/folders/ROOTID00001')
        finally:
            LF._get, LF.MAX_DEPTH = old_get, old_depth
        self.assertEqual(sorted(e['rel'] for e in out), ['LNK01_1.jpg', 'Plan A/LNK02_1.jpg', 'Plan B/LNK03_1.jpg'])
        self.assertEqual(info, {'folders': 3, 'skipped_deep': 1, 'renamed_dups': 0})


class DesignServerTest(T.RemoteMcpTest):
    """Web / AI thêm phần tử tự do → PPTX xuất ra có đúng chữ (đã thay biến), hình, logo, thứ tự lớp."""
    test_discovery_and_unauthorized = test_oauth_tools_and_refresh = None
    test_export_from_link_and_signed_download = None

    def test_design_flow(self):
        from pptx import Presentation
        from pptx.enum.shapes import MSO_SHAPE_TYPE
        _, tok = self.full_connect()
        at = tok['access_token']
        # admin tải logo chung + đặt bộ nhận diện
        st, _ = self.req('PUT', '/api/files/backgrounds/shared/logo/ga.png', self.admin, png(120, 60, (0, 0, 255)))
        self.assertEqual(st, 200)
        sess = self.login('agent@x.vn', 'agentpass1')
        st, _ = self.req('PUT', '/api/admin/brand', sess, {'colors': ['#123456']})
        self.assertEqual(st, 403)
        st, b = self.req('PUT', '/api/admin/brand', self.admin, {'colors': ['#123456', 'cam', '#123456'],
                                                                'fonts': ['Arial'], 'logos': ['shared/logo/ga.png']})
        self.assertEqual(st, 200, b)
        st, b = self.req('GET', '/api/brand', sess)
        self.assertEqual((b['brand']['colors'], b['brand']['logos']), (['#123456', '#FF9900'], ['shared/logo/ga.png']))
        st, _ = self.req('PUT', '/api/admin/brand', self.admin, {'logos': ['users/2/x.png']})
        self.assertEqual(st, 400)
        # AI thiết kế bằng lệnh
        err, d = self.tool(at, 'autopptx_design', {'action': 'get'})
        self.assertFalse(err, d)
        self.assertEqual(d['slide']['w'], 13.33)
        err, d = self.tool(at, 'autopptx_design', {'action': 'apply', 'ops': (
            '[{"op":"add","type":"text","id":"tag","text":"Báo cáo {ma} · {stt}","position":"top_right",'
            '"w":3,"h":0.5,"fill":"#1774D2","color":"auto","radius":30},'
            '{"op":"add","type":"image","id":"logo","src":"shared/logo/ga.png","position":"top_left","w":1,"h":0.5},'
            '{"op":"add","type":"line","id":"ke","w":12,"h":0.1,"position":"bottom_center","stroke":"#FF9900"},'
            '{"op":"order","id":"ke","to":"back"}]')})
        self.assertFalse(err, d)
        self.assertEqual(len(d['done']), 3)
        err, bad = self.tool(at, 'autopptx_design', {'action': 'apply', 'ops':
                             '[{"op":"add","type":"image","src":"users/1/khongphai.png"}]'})
        self.assertTrue(err)
        err, out = self.tool(at, 'autopptx_export_from_link', {
            'link': 'https://drive.google.com/drive/folders/abc', 'title': 'Thiết kế W48'})
        self.assertFalse(err, out)
        t0 = time.time()
        while out.get('state') not in ('done', 'failed', 'cancelled') and time.time() - t0 < 240:
            err, out = self.tool(at, 'autopptx_job_status', {'job_id': out['job_id'], 'wait_seconds': 8})
        self.assertEqual(out['state'], 'done', out)
        url = next(f['download_url'] for f in out['files'] if f['name'].endswith('.pptx'))
        st, b, _ = self.req('GET', url[len(self.base):], raw=True)
        prs = Presentation(io.BytesIO(b))
        found = None
        for sl in prs.slides:
            texts = [sh.text_frame.text for sh in sl.shapes if sh.has_text_frame]
            if any(t.startswith('Báo cáo LNK01') for t in texts):
                found = sl
                break
        self.assertIsNotNone(found, 'không thấy slide có chữ đã thay biến')
        shapes = list(found.shapes)
        tag = next(s for s in shapes if s.has_text_frame and s.text_frame.text.startswith('Báo cáo LNK01'))
        self.assertEqual(str(tag.fill.fore_color.rgb), '1774D2')
        self.assertEqual(str(tag.text_frame.paragraphs[0].runs[0].font.color.rgb), 'FFFFFF')   # auto trên nền xanh
        pics = [s for s in shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE]
        self.assertTrue(any(abs(p.left / 914400 - 0.3) < 0.05 and p.top / 914400 < 0.6 for p in pics), 'thiếu logo')
        # đường kẻ được đưa xuống dưới cùng: là shape đầu tiên (không có ảnh nền)
        self.assertEqual(str(shapes[0].fill.fore_color.rgb), 'FF9900')
        # web nạp lại thiết kế của AI (full=1)
        st, full = self.req('GET', '/api/me/agent-default?full=1', sess)
        self.assertEqual({e['id'] for e in full['preset']['layout']['extras']}, {'tag', 'logo', 'ke'})
        # mặc định chung không nhận logo riêng
        lay = dict(full['preset']['layout'])
        lay['extras'] = [{'type': 'image', 'src': 'users/2/x.png'}]
        st, _ = self.req('PUT', '/api/admin/agent-default', self.admin, {'preset': {'layout': lay, 'opts': {}}})
        self.assertEqual(st, 400)
        err, d = self.tool(at, 'autopptx_design', {'action': 'reset'})
        self.assertFalse([e for e in d['elements'] if e['kind'] == 'extra'])

    def test_design_fields_fill_and_fit(self):
        """Ô đặt tên của mẫu: điền khi xuất, báo ô chưa điền / tên không khớp / ảnh sai; chữ tràn; cách canh ảnh."""
        from pptx import Presentation
        D = self.S._design()
        lay = {'extras': [{'type': 'text', 'text': '{chien_dich} · {ten_diem} · {khach}'},
                          {'type': 'text', 'name': 'Tieu de phu', 'text': 'cũ'},
                          {'type': 'image', 'name': 'logo_khach', 'src': 'shared/a.png'}]}
        tf = D.template_fields(lay)
        self.assertEqual((tf['placeholders'], tf['builtin']), (['chien_dich', 'khach'], ['ten_diem']))
        l2, r = D.fill_fields(lay, {'Chien Dich': 'FPT', 'tieu_de_phu': 'Tuần {tuan}', 'logo_khach': 'x/bad.png',
                                    'la': '1'}, lambda rel: rel.startswith('shared/'))
        self.assertEqual(r, {'filled': ['Chien Dich', 'tieu_de_phu'], 'unfilled': ['khach'], 'unmatched': ['la'],
                             'invalid_images': ['logo_khach']})
        self.assertEqual([e.get('text') or e.get('src') for e in l2['extras']],
                         ['FPT · {ten_diem} · ', 'Tuần {tuan}', 'shared/a.png'])
        self.assertTrue(D.text_overflows('Một dòng chữ rất dài không thể nào vừa trong khung nhỏ xíu này', 1.0, .3, 8))
        self.assertFalse(D.text_overflows('Ngắn', 3, .5, 16))
        # AI: đặt ô trong mẫu, chỉnh cách canh ảnh hiện trường / avatar
        _, tok = self.full_connect()
        at = tok['access_token']
        err, d = self.tool(at, 'autopptx_design', {'action': 'apply', 'ops': json.dumps([
            {'op': 'add', 'type': 'text', 'id': 'cd', 'text': 'CHIẾN DỊCH {chien_dich} — {khach}', 'w': 6, 'h': .5,
             'position': 'top_left'},
            {'op': 'add', 'type': 'text', 'id': 'ghi', 'name': 'ghi_chu', 'text': 'mặc định', 'w': 1, 'h': .25,
             'size': 14, 'min_size': 12, 'max_lines': 1, 'position': 'bottom_left'},
            {'op': 'update', 'id': 'image', 'fit': 'contain'}, {'op': 'update', 'id': 'avatar', 'fit': 'contain'}])})
        self.assertFalse(err, d)
        self.assertEqual(d['fields']['need_values'], ['chien_dich', 'khach'])
        self.assertEqual([x['name'] for x in d['fields']['named']], ['ghi_chu'])
        fits = {e['id']: e.get('fit') for e in d['elements'] if e['id'] in ('image', 'avatar')}
        self.assertEqual(fits, {'image': 'contain', 'avatar': 'contain'})
        err, bad = self.tool(at, 'autopptx_design', {'action': 'apply', 'ops': '[{"op":"update","id":"title","fit":"cover"}]'})
        self.assertTrue(err)
        # xuất: điền chien_dich + ghi_chu (dài → tràn), quên khach, gửi thừa «sai_ten»
        err, out = self.tool(at, 'autopptx_export_from_link', {
            'link': 'https://drive.google.com/drive/folders/abc', 'title': 'Dien o',
            'fields': json.dumps({'chien_dich': 'FPT Macbook', 'sai_ten': 'x',
                                  'ghi_chu': 'Ghi chú rất dài không thể vừa trong khung bé tí này được đâu'})})
        self.assertFalse(err, out)
        self.assertEqual(out['fields_check']['unfilled'], ['khach'])
        self.assertEqual(out['fields_check']['unmatched'], ['sai_ten'])
        t0 = time.time()
        while out.get('state') not in ('done', 'failed', 'cancelled') and time.time() - t0 < 240:
            err, out = self.tool(at, 'autopptx_job_status', {'job_id': out['job_id'], 'wait_seconds': 8})
        self.assertEqual(out['state'], 'done', out)
        self.assertEqual(sorted(out['fields_check']['filled']), ['chien_dich', 'ghi_chu'])
        self.assertIn('{khach}', out['fields_check']['note'])
        self.assertEqual([t['name'] for t in out['text_overflow']], ['ghi_chu'])
        self.assertGreaterEqual(out['text_overflow'][0]['slides'], 1)
        prs = Presentation(os.path.join(self.S.job_dir(out['job_id']), 'out', 'Dien o.pptx'))
        texts = [sh.text_frame.text for sl in prs.slides for sh in sl.shapes if sh.has_text_frame]
        self.assertIn('CHIẾN DỊCH FPT Macbook — ', texts)              # ô chưa điền: để trống, không in «{khach}»
        self.assertFalse([t for t in texts if '{' in t], texts)
        self.assertTrue([t for t in texts if t.startswith('Ghi chú rất dài')])
        self.tool(at, 'autopptx_design', {'action': 'reset'})

    def test_exif_summary_for_confirmation(self):
        """check_link báo số ảnh có GPS / ngày chụp; get_default nói rõ ngày giờ / địa chỉ đang bật hay tắt."""
        from PIL.TiffImagePlugin import IFDRational as R
        im = Image.new('RGB', (64, 48), (9, 9, 9))
        ex = Image.Exif()
        ex[0x0132] = '2026:11:28 09:15:00'
        ex[0x8825] = {1: 'N', 2: (R(10), R(46), R(3684, 100)), 3: 'E', 4: (R(106), R(42), R(324, 100))}
        b = io.BytesIO()
        im.save(b, 'JPEG', exif=ex.tobytes())
        self.assertEqual(self.S.exif_brief(b.getvalue()[:4000]), (True, True))
        b2 = io.BytesIO()
        im.save(b2, 'JPEG')
        self.assertEqual(self.S.exif_brief(b2.getvalue()), (False, False))
        _, tok = self.full_connect()
        at = tok['access_token']
        err, r = self.tool(at, 'autopptx_check_link', {'link': 'https://drive.google.com/drive/folders/exif'})
        self.assertFalse(err, r)
        self.assertEqual((r['exif']['state'], r['exif']['checked'], r['exif']['with_gps']), ('ready', 4, 0), r['exif'])
        self.assertIn('không in được địa chỉ', r['exif']['note'])
        err, d = self.tool(at, 'autopptx_get_default')
        self.assertIn('date_time', d['stamps'])
        st, init = self.req('POST', '/mcp', at, {'jsonrpc': '2.0', 'id': 1, 'method': 'initialize', 'params': {}})
        self.assertIn('XÁC NHẬN MỘT LẦN', init['result']['instructions'])

    def test_backgrounds_preview_for_ai(self):
        """AI xem được ảnh nền: độ sáng, màu chủ đạo, ảnh thu nhỏ — để gợi ý «nền sáng hơn»."""
        import base64
        import json as _j
        for name, col in (('toi.png', (12, 30, 90)), ('sang.png', (245, 240, 225))):
            st, _ = self.req('PUT', f'/api/files/backgrounds/shared/{name}', self.admin, png(320, 180, col))
            self.assertEqual(st, 200)
        _, tok = self.full_connect()
        d = self.mcp(tok['access_token'], 'tools/call', {'name': 'autopptx_list_backgrounds', 'arguments': {}})
        content = d['result']['content']
        info = _j.loads(content[0]['text'])
        by = {i['path']: i for i in info['items']}
        self.assertEqual((by['shared/toi.png']['brightness'], by['shared/sang.png']['brightness']), ('tối', 'sáng'))
        self.assertIn('xanh dương đậm', by['shared/toi.png']['colors'])
        self.assertEqual(by['shared/toi.png']['text_color'], '#FFFFFF')
        imgs = [c for c in content if c['type'] == 'image']
        self.assertEqual(len(imgs), len(info['items']))
        self.assertEqual(base64.b64decode(imgs[0]['data'])[:3], b'\xff\xd8\xff')

    def test_delete_jobs_free_disk(self):
        """Xoá lần xuất: từng cái, hàng loạt của mình, quản trị dọn cả máy chủ; AI xoá giúp."""
        _, tok = self.full_connect()
        at = tok['access_token']
        ids = []
        for t in ('Xoá 1', 'Xoá 2', 'Xoá 3'):
            err, out = self.tool(at, 'autopptx_export_from_link', {
                'link': 'https://drive.google.com/drive/folders/abc', 'title': t})
            self.assertFalse(err, out)
            t0 = time.time()
            while out.get('state') not in ('done', 'failed', 'cancelled') and time.time() - t0 < 240:
                err, out = self.tool(at, 'autopptx_job_status', {'job_id': out['job_id'], 'wait_seconds': 8})
            ids.append(out['job_id'])
        st, d = self.req('GET', '/api/jobs', at)
        mine = {j['id']: j for j in d['jobs']}
        self.assertGreater(mine[ids[0]]['disk'], 0)
        # xoá từng lần trên web (cùng tài khoản đã kết nối AI)
        sess = self.login('agent@x.vn', 'agentpass1')
        st, r = self.req('DELETE', f'/api/jobs/{ids[0]}', sess)
        self.assertEqual((st, r['freed'] > 0), (200, True))
        err, r = self.tool(at, 'autopptx_delete_jobs', {'job_id': ids[1]})
        self.assertFalse(err, r)
        st, r = self.req('POST', '/api/jobs/cleanup', sess, {'all': True})       # người thường: chỉ của mình
        self.assertEqual(st, 200)
        self.assertGreaterEqual(r['deleted'], 1)                     # còn lần xuất của bài khác trên cùng máy chủ thử
        st, d = self.req('GET', '/api/jobs', at)
        self.assertFalse({j['id'] for j in d['jobs']} & set(ids))
        self.assertFalse(any(os.path.isdir(self.S.job_dir(i)) for i in ids))
        st, s = self.req('GET', '/api/admin/storage', self.admin)
        self.assertEqual(st, 200)
        self.assertIn('disk_free', s)
        st, _ = self.req('GET', '/api/admin/storage', sess)
        self.assertEqual(st, 403)
        st, r = self.req('POST', '/api/jobs/cleanup', self.admin, {'all': True})
        self.assertEqual(st, 200, r)

    def test_compare_sales_list(self):
        """AI so list bán hàng với FILE TỔNG + ảnh: đủ ảnh, thiếu, ngoài FILE TỔNG, ảnh thừa ngoài list."""
        _, tok = self.full_connect()
        at = tok['access_token']
        err, r = self.tool(at, 'autopptx_compare_list', {
            'codes': ['lnk01', 'LNK02', 'LNK99'], 'link': 'https://drive.google.com/drive/folders/abc'})
        self.assertFalse(err, r)
        s = r['summary']
        self.assertEqual((s['n_list'], s['n_ok_sites'], s['n_not_in_master']), (3, 2, 1), r)
        self.assertEqual([x['code'] for x in r['not_in_file_tong']], ['LNK99'])
        self.assertEqual([x['code'] for x in r['extra_photo_codes']], ['KHONGCO'])
        self.assertEqual(r['channels'][0]['channel'], 'Building')
        # chỉ đối chiếu mã (không có link ảnh)
        err, r = self.tool(at, 'autopptx_compare_list', {'codes': 'LNK01, LNK99'})
        self.assertFalse(r['photos_checked'])
        self.assertEqual(r['summary']['n_missing_sites'], 0)
        # list là file Excel trên Drive
        from test_store_server import make_xlsx
        lf = sys.modules['linkfetch']
        lf.fetch_document = lambda link, *a, **k: ('List W48.xlsx', make_xlsx(['LNK02', 'LNK77']))
        try:
            err, r = self.tool(at, 'autopptx_compare_list', {
                'list_link': 'https://drive.google.com/file/d/LISTFILE123456/view',
                'link': 'https://drive.google.com/drive/folders/abc'})
        finally:
            del lf.fetch_document
        self.assertFalse(err, r)
        self.assertEqual((r['list_name'], r['summary']['n_list'], r['summary']['n_not_in_master']),
                         ('List W48.xlsx', 2, 1))
        self.assertEqual({x['code'] for x in r['extra_photo_codes']}, {'LNK01', 'KHONGCO'})
        err, msg = self.tool(at, 'autopptx_compare_list', {})
        self.assertTrue(err)
        # xuất CHỈ các điểm trong list
        err, out = self.tool(at, 'autopptx_export_from_link', {
            'link': 'https://drive.google.com/drive/folders/abc', 'title': 'Chỉ list', 'codes': ['LNK02']})
        self.assertFalse(err, out)
        t0 = time.time()
        while out.get('state') not in ('done', 'failed', 'cancelled') and time.time() - t0 < 240:
            err, out = self.tool(at, 'autopptx_job_status', {'job_id': out['job_id'], 'wait_seconds': 8})
        self.assertEqual(out['state'], 'done', out)
        st, j = self.req('GET', f"/api/jobs/{out['job_id']}", at)
        self.assertEqual(j['job']['photos'], 1)                 # chỉ 1 ảnh của LNK02 (bỏ LNK01, KHONGCO)

    def test_export_stamped_images_zip(self):
        """Xuất CHỈ ảnh đã đóng dấu (không PPTX) → 1 file ZIP, thư mục theo mã, ảnh đã in chữ."""
        import zipfile
        _, tok = self.full_connect()
        at = tok['access_token']
        err, out = self.tool(at, 'autopptx_export_from_link', {
            'link': 'https://drive.google.com/drive/folders/abc', 'title': 'Ảnh W48', 'output': 'images',
            'stamp_datetime': True})
        self.assertFalse(err, out)
        t0 = time.time()
        while out.get('state') not in ('done', 'failed', 'cancelled') and time.time() - t0 < 240:
            err, out = self.tool(at, 'autopptx_job_status', {'job_id': out['job_id'], 'wait_seconds': 8})
        self.assertEqual(out['state'], 'done', out)
        self.assertIn('ảnh đã đóng dấu', out.get('msg', ''))
        # ảnh thử không có ngày chụp (EXIF): để trống ngày giờ và báo rõ số ảnh, không in giờ tải lên
        self.assertEqual(out['no_exif_date']['photos'], 4, out)
        self.assertEqual(sorted(out['no_exif_date']['codes']), ['KHONGCO', 'LNK01', 'LNK02'])
        self.assertIn('4 ảnh không có ngày chụp', out.get('msg', ''))
        names = [f['name'] for f in out['files']]
        self.assertEqual(names, ['Ảnh W48_anh.zip'])
        st, b, _ = self.req('GET', out['files'][0]['download_url'][len(self.base):], raw=True)
        z = zipfile.ZipFile(io.BytesIO(b))
        files = sorted(z.namelist())
        self.assertEqual(files, ['KHONGCO/KHONGCO_1.jpg', 'LNK01/LNK01_1.jpg', 'LNK01/LNK01_2.jpg', 'LNK02/LNK02 (1).jpg'])
        orig = self.photos['Tuần 48/LNK01_1.jpg']
        im = Image.open(io.BytesIO(z.read('LNK01/LNK01_1.jpg')))
        self.assertEqual(im.size, (320, 240))                          # giữ nguyên kích thước ảnh gốc
        plain = Image.open(io.BytesIO(orig)).convert('RGB')
        diff = sum(1 for a, b in zip(im.convert('RGB').tobytes(), plain.tobytes()) if abs(a - b) > 40)
        self.assertEqual(diff, 0)                                      # không EXIF: không in chữ nào lên ảnh

    def test_many_links_and_plans(self):
        """Nhiều link gộp; link nhiều plan: AI thấy danh sách plan, lọc plan, mỗi plan một file PPTX."""
        from test_store_server import make_jpeg
        lf = sys.modules['linkfetch']
        plan_photos = {'W48/Plan A/LNK01_1.jpg': make_jpeg(320, 240, (200, 0, 0)),
                       'W48/Plan A/LNK01_2.jpg': make_jpeg(320, 240, (0, 200, 0)),
                       'W48/Plan B/LNK02_1.jpg': make_jpeg(320, 240, (0, 0, 200)),
                       'W48/LNK02_9.jpg': make_jpeg(320, 240, (9, 9, 9))}
        old = lf.list_photos

        def fake(link, workdir=None):
            if 'plans' in link:
                return 'gdrive', [{'rel': r, 'size': len(b), 'data': b} for r, b in plan_photos.items()]
            return old(link, workdir)

        lf.list_photos = fake
        try:
            _, tok = self.full_connect()
            at = tok['access_token']
            err, r = self.tool(at, 'autopptx_check_link', {'link': 'https://drive.google.com/drive/folders/plans'})
            self.assertFalse(err, r)
            fs = r['folders']
            self.assertEqual((fs['base'], fs['count']), ('W48', 3))
            self.assertEqual([(f['folder'], f['photos'], f['codes']) for f in fs['folders']],
                             [('Plan A', 2, 1), ('Plan B', 1, 1), ('(thư mục gốc)', 1, 1)])
            self.assertIn('split_by_folder', r['plans_note'])
            # nhiều link gộp: 4 + 4 ảnh, mỗi link một thư mục
            err, r = self.tool(at, 'autopptx_check_link', {'links': [
                'https://drive.google.com/drive/folders/plans', 'https://drive.google.com/drive/folders/abc']})
            self.assertFalse(err, r)
            self.assertEqual((r['photos'], r['links']), (8, 2))
            self.assertEqual([f['folder'] for f in r['folders']['folders']], ['Link 1', 'Link 2'])

            def run(args):
                err, out = self.tool(at, 'autopptx_export_from_link', args)
                self.assertFalse(err, out)
                t0 = time.time()
                while out.get('state') not in ('done', 'failed', 'cancelled') and time.time() - t0 < 240:
                    err, out = self.tool(at, 'autopptx_job_status', {'job_id': out['job_id'], 'wait_seconds': 8})
                self.assertEqual(out['state'], 'done', out)
                return out

            out = run({'link': 'https://drive.google.com/drive/folders/plans', 'title': 'Plan W48',
                       'split_by_folder': True})
            pptx = sorted(f['name'] for f in out['files'] if f['name'].endswith('.pptx'))
            self.assertEqual(pptx, ['Plan W48 - Plan A.pptx', 'Plan W48 - Plan B.pptx', 'Plan W48 - Thư mục gốc.pptx'])
            self.assertIn('3 file theo plan', out['msg'])
            out = run({'link': 'https://drive.google.com/drive/folders/plans', 'title': 'Chỉ B', 'folders': ['Plan B']})
            st, j = self.req('GET', f"/api/jobs/{out['job_id']}", at)
            self.assertEqual(j['job']['photos'], 1)
            err, r = self.tool(at, 'autopptx_check_link', {'links': ['https://drive.google.com/drive/folders/x',
                                                                     'ftp://bad']})
            self.assertTrue(err)
        finally:
            lf.list_photos = old

    def test_duplicate_photos(self):
        """Ảnh trùng: cùng ảnh ở 2 điểm khác nhau (đáng ngờ) và trong cùng điểm; ảnh một màu không báo nhầm."""
        import random
        import struct

        def noise(seed, size=(400, 300)):
            rnd = random.Random(seed)
            im = Image.new('RGB', (40, 30))
            im.putdata([(rnd.randrange(256), rnd.randrange(256), rnd.randrange(256)) for _ in range(1200)])
            return im.resize(size, Image.Resampling.BICUBIC)

        def jpeg(im, q=90, thumb=None):
            b = io.BytesIO()
            if thumb is None:
                im.save(b, 'JPEG', quality=q)
                return b.getvalue()
            # EXIF tự dựng: IFD0 (hướng xoay = 1) → IFD1 trỏ tới ảnh thu nhỏ JPEG nhúng sẵn
            tb = io.BytesIO()
            thumb.save(tb, 'JPEG', quality=70)
            t = tb.getvalue()
            ifd0 = struct.pack('<H', 1) + struct.pack('<HHII', 0x0112, 3, 1, 1) + struct.pack('<I', 26)
            ifd1 = struct.pack('<H', 2) + struct.pack('<HHII', 0x0201, 4, 1, 26 + 30) + \
                struct.pack('<HHII', 0x0202, 4, 1, len(t)) + struct.pack('<I', 0)
            tiff = b'II*\x00' + struct.pack('<I', 8) + ifd0 + ifd1 + t
            im.save(b, 'JPEG', quality=q, exif=b'Exif\x00\x00' + tiff)
            return b.getvalue()

        a, b2 = noise(1), noise(2)
        th = self.S.exif_thumb(jpeg(a, thumb=a.resize((160, 120))))
        self.assertIsNotNone(th[0])
        self.assertEqual(th[1], 1)
        h_thumb = self.S.dhash(Image.open(io.BytesIO(th[0])))
        h_full = self.S.dhash(Image.open(io.BytesIO(jpeg(a.resize((200, 150)), q=40))))   # bản nén lại qua Zalo
        self.assertLessEqual(bin(h_thumb ^ h_full).count('1'), self.S.DUP_MAX_DIST)
        h_other = self.S.dhash(b2)
        self.assertGreater(bin(h_thumb ^ h_other).count('1'), 15)
        self.assertIsNone(self.S.dhash(Image.new('RGB', (100, 80), (5, 5, 5))))           # ảnh đen: bỏ qua
        lf = sys.modules['linkfetch']
        dup_photos = {'W48/LNK01_1.jpg': jpeg(a, thumb=a.resize((160, 120))),
                      'W48/LNK02_1.jpg': jpeg(a.resize((320, 240)), q=50),                 # ảnh LNK01 dùng cho LNK02
                      'W48/LNK02_2.jpg': jpeg(b2), 'W48/LNK02_3.jpg': jpeg(b2, q=60),        # trùng trong cùng điểm
                      'W48/LNK01_9.jpg': jpeg(noise(3)),
                      'W48/DEN_1.jpg': jpeg(Image.new('RGB', (64, 48))), 'W48/DEN_2.jpg': jpeg(Image.new('RGB', (64, 48)))}
        old = lf.list_photos

        def fake(link, workdir=None):
            if 'dups' in link:
                return 'gdrive', [{'rel': r, 'size': len(x), 'data': x} for r, x in dup_photos.items()]
            return old(link, workdir)

        lf.list_photos = fake
        try:
            _, tok = self.full_connect()
            err, r = self.tool(tok['access_token'], 'autopptx_check_link',
                               {'link': 'https://drive.google.com/drive/folders/dups'})
        finally:
            lf.list_photos = old
        self.assertFalse(err, r)
        d = r['duplicates']
        self.assertEqual(d['state'], 'ready', d)
        self.assertEqual([g['codes'] for g in d['cross_code']], [['LNK01', 'LNK02']])
        self.assertEqual(d['cross_code'][0]['photos'], ['W48/LNK01_1.jpg', 'W48/LNK02_1.jpg'])
        self.assertEqual([g['photos'] for g in d['same_code']], [['W48/LNK02_2.jpg', 'W48/LNK02_3.jpg']])
        self.assertIn('ĐIỂM KHÁC NHAU', d['note'])
        # Ảnh thật: chụp 1 màn hình cho nhiều chiến dịch (cùng khung cảnh, cách vài giây) — cùng điểm KHÔNG báo;
        # cùng khung cảnh mà tên 2 điểm khác nhau → nghi đặt nhầm mã, kèm số giây cách nhau.
        scene = noise(7)
        h = {'A/LNK01 (1).jpg': self.S.dhash(scene), 'B/LNK01 (2).jpg': self.S.dhash(scene),
             'C/LNK02 (4).jpg': self.S.dhash(scene.resize((300, 225)))}
        dt = {'A/LNK01 (1).jpg': '2026:11:22 13:18:04', 'B/LNK01 (2).jpg': '2026:11:22 13:18:12',
              'C/LNK02 (4).jpg': '2026:11:22 13:17:43'}
        code = {'A/LNK01 (1).jpg': 'LNK01', 'B/LNK01 (2).jpg': 'LNK01', 'C/LNK02 (4).jpg': 'LNK02'}
        cross, same = self.S.find_duplicates(h, code, dt)
        self.assertEqual(same, [])
        self.assertEqual((cross[0]['codes'], cross[0]['kind'], cross[0]['seconds_apart']),
                         (['LNK01', 'LNK02'], 'same_scene', 21))
        cross, same = self.S.find_duplicates({k: v for k, v in h.items() if 'LNK01' in k}, code, dt)
        self.assertEqual((cross, same), ([], []))
        dt2 = dict(dt, **{'B/LNK01 (2).jpg': '2026:11:22 13:18:04'})                     # trùng giờ chụp = chép ảnh
        cross, same = self.S.find_duplicates({k: v for k, v in h.items() if 'LNK01' in k}, code, dt2)
        self.assertEqual((same[0]['kind'], same[0]['count']), ('same_photo', 2))

    def test_missing_photos_web_and_ai(self):
        """Kiểm tra thiếu ảnh: web gửi tên ảnh trên máy (FILE TỔNG theo bộ lọc / file list / mã);
        điểm có ảnh mà chưa đủ số tấm → AI được dặn xem ảnh đếm màn (1 ảnh có thể chụp 2 tivi)."""
        from openpyxl import Workbook
        wb = Workbook()
        ws = wb.active
        ws.append(['STT', 'Code_RP', 'Name', 'Address', 'District', 'City', 'Channel', 'LCD'])
        for i, (c, city, n) in enumerate([('LNK01', 'Hồ Chí Minh', 2), ('LNK02', 'Hồ Chí Minh', 3),
                                          ('LNK05', 'Hồ Chí Minh', 1), ('LNK06', 'Hà Nội', 2)], 1):
            ws.append([i, c, f'Điểm {c}', f'{i} Lê Lợi', 'Quận 1', city, 'Fastfood', n])
        b = io.BytesIO()
        wb.save(b)
        con = self.S.db()
        con.execute('INSERT INTO users (email, name, role, pass_hash, must_change, created_at) VALUES (?,?,?,?,0,?)',
                    ('miss@x.vn', 'miss', 'user', self.S.hash_password('misspass1'), self.S.now_iso()))
        con.commit()
        uid = con.execute("SELECT id FROM users WHERE email='miss@x.vn'").fetchone()[0]
        con.close()
        st, d = self.req('PUT', f'/api/excel?target={uid}', self.admin, b.getvalue(),
                         {'X-File-Name': urllib.parse.quote('Tong Fastfood.xlsx')})
        self.assertEqual(st, 200, d)
        sess = self.login('miss@x.vn', 'misspass1')
        files = ['W48/LNK01_1.jpg', 'W48/LNK01_2.jpg', 'W48/sub/LNK02 (1).jpg', 'W48/KHONGCO_1.jpg']
        st, r = self.req('POST', '/api/compare/list', sess, {'files': files, 'use_file_tong': True,
                                                            'city': 'Hồ Chí Minh', 'channel': 'Tất cả kênh'})
        self.assertEqual(st, 200, r)
        s = r['summary']
        self.assertEqual((s['n_list'], s['n_ok_sites'], s['n_missing_sites'], s['n_required'], s['n_photos']),
                         (3, 1, 2, 6, 3), r)
        self.assertIn('Hồ Chí Minh', r['list_name'])
        miss = {x['code']: x for x in r['missing_photos']}
        self.assertEqual((miss['LNK02']['required'], miss['LNK02']['photos'], miss['LNK02']['photo_codes'],
                          miss['LNK02']['photo_files']), (3, 1, ['LNK02'], ['W48/sub/LNK02 (1).jpg']))
        self.assertNotIn('photo_codes', miss['LNK05'])                    # 0 ảnh: chắc chắn thiếu, không cần xem
        self.assertEqual((r['verify_codes'], r['verify_sites']), (['LNK02'], 1))
        self.assertEqual({x['code'] for x in r['extra_photo_codes']}, {'KHONGCO'})
        # FILE TỔNG cả nước (không lọc) → thêm LNK06 Hà Nội
        st, r = self.req('POST', '/api/compare/list', sess, {'files': files, 'use_file_tong': True})
        self.assertEqual(r['summary']['n_list'], 4)
        # file list bán hàng tải lên từ máy
        from test_store_server import make_xlsx
        st, r = self.req('POST', '/api/compare/list', sess, {
            'files': files, 'list_b64': base64.b64encode(make_xlsx(['LNK02', 'LNK77'])).decode(),
            'list_name': 'List W48.xlsx'})
        self.assertEqual(st, 200, r)
        self.assertEqual((r['list_name'], r['summary']['n_list'], r['summary']['n_missing_sites'],
                          r['summary']['n_not_in_master']), ('List W48.xlsx', 2, 2, 1))     # LNK77 sai mã, 0 ảnh
        st, r = self.req('POST', '/api/compare/list', sess, {'files': files, 'list_b64': 'bm90IGV4Y2Vs'})
        self.assertEqual(st, 400)
        # AI: link ảnh → «thiếu» theo số tấm; được dặn mở ảnh đếm màn với đúng mã, chia lượt ≤ 24 ảnh
        reg, P, verifier = self.oauth_connect('miss@x.vn', 'misspass1')
        st, _, h = self.req('POST', '/oauth/authorize', body={**P, 'email': 'miss@x.vn', 'password': 'misspass1',
                                                               'action': 'allow'}, form=True, raw=True)
        code = dict(urllib.parse.parse_qsl(urllib.parse.urlsplit(h['Location']).query))['code']
        st, tok = self.req('POST', '/oauth/token', body={
            'grant_type': 'authorization_code', 'code': code, 'client_id': reg['client_id'],
            'redirect_uri': 'https://gemini.example/cb', 'code_verifier': verifier}, form=True)
        at = tok['access_token']
        link = 'https://drive.google.com/drive/folders/abc'
        err, r = self.tool(at, 'autopptx_compare_list', {'codes': ['LNK01', 'LNK02', 'LNK05'], 'link': link})
        self.assertFalse(err, r)
        self.assertEqual(r['next']['tool'], 'autopptx_view_photos')
        self.assertEqual(r['next']['calls'], [{'link': link, 'codes': ['LNK02'], 'max_per_code': 24, 'max_images': 24}])
        self.assertIn('2 tivi', r['how'].replace('2–3 tivi', '2 tivi'))
        self.assertNotIn('photo_files', r['missing_photos'][0])
        d = self.mcp(at, 'tools/call', {'name': 'autopptx_view_photos', 'arguments': r['next']['calls'][0]})
        v = d['result']['content']
        info = json.loads(v[0]['text'])
        self.assertEqual([(g['code'], g['required'], g['photos_total']) for g in info['groups']], [('LNK02', 3, 1)])
        self.assertIn('cần 3 màn', v[1]['text'])
        # chỉ có mã, không link ảnh → không dặn xem ảnh
        err, r = self.tool(at, 'autopptx_compare_list', {'codes': ['LNK02']})
        self.assertNotIn('next', r)

    def test_campaign_folders_percent(self):
        """Ảnh chia thư mục chiến dịch, tên có tỉ lệ: 100% → mọi điểm (cùng kênh, cùng chuỗi, cùng loại màn) phải có
        ảnh; 10% → chỉ cần chụp mẫu; không ghi % → hỏi; chiến dịch chuỗi khác → không bắt điểm của list."""
        from autopptx2.datasource import build_merged_groups
        row = lambda c, name, ch, **q: {'Code_RP': c, 'Name': name, 'Channel': ch, **q}
        master = {'HL1': row('HL1', 'Highlands Coffee A', 'Coffee', LCD=1, DP=2),
                  'HL2': row('HL2', 'Highlands Coffee B', 'Coffee', DP=1),
                  'HL3': row('HL3', 'Highlands Coffee C', 'Coffee', DP=1),
                  'PL1': row('PL1', 'Phúc Long A', 'Coffee', DP=4),
                  'DH1': row('DH1', 'ĐẠI HỌC X', 'University', DP=4, GP=12),
                  'CD1': row('CD1', 'CAO ĐẲNG Y', 'University', DP=2)}
        merged = build_merged_groups(master)
        lst = [{'Code_RP': c} for c in ('HL1', 'HL2', 'HL3', 'DH1', 'CD1')]
        W = 'W48/Coffee Shop & Milktea/'
        rels = [W + 'FPT - G2 - 100%/HL1 (1).jpg', W + 'FPT - G2 - 100%/HL2 (1).jpg',      # HL3 chưa có ảnh
                W + 'Edutalk - G2 - 10%/HL2 (2).jpg',                                       # 10%: 1/3 điểm là đủ
                W + 'Kingsport - 10%/PL1 (1).jpg',                                          # chuỗi khác, ngoài list
                W + 'Nhuận Tín_Vivo - 100%/PL1 (2).jpg',                                    # 100% chỉ Phúc Long
                W + 'TPBank LX4/HL1 (2).jpg',                                               # không ghi %
                'W48/University/DP LCD/Rohto - Ms. Mai - 100%/DH1 (1).jpg',
                'W48/University/DP LCD/Rohto - Ms. Mai - 100%/CD1 (1).jpg',
                'W48/University/DP LCD/Rohto - Ms. Mai - 100%/CD1 (2).jpg',
                'W48/University/GP/Indomie - 30%/DH1 (2).jpg']
        P = {p['plan']: p for p in self.S.plan_checks(rels, lst, master, merged)}
        fpt = P['FPT - G2 - 100%']
        self.assertEqual((fpt['status'], fpt['percent'], fpt['list_points'], fpt['need_points'], fpt['missing_codes']),
                         ('missing', 100.0, 3, 3, ['HL3']))
        self.assertEqual(fpt['fewer_photos_than_screens'], [{'code': 'HL1', 'photos': 1, 'screens': 3}])
        self.assertEqual((P['Edutalk - G2 - 10%']['status'], P['Edutalk - G2 - 10%']['need_points']), ('ok', 1))
        self.assertEqual(P['Kingsport - 10%']['status'], 'no_list_points')
        self.assertEqual(P['Nhuận Tín_Vivo - 100%']['status'], 'no_list_points')      # không bắt 3 điểm Highlands
        self.assertEqual(P['TPBank LX4']['status'], 'unknown_percent')
        ro = P['Rohto - Ms. Mai - 100%']                                                # loại màn DP LCD: DH1 4 DP
        self.assertEqual((ro['screen_type'], ro['status'], ro['list_points']), ('DP LCD', 'ok', 2))
        self.assertEqual(ro['fewer_photos_than_screens'], [{'code': 'DH1', 'photos': 1, 'screens': 4}])
        gp = P['Indomie - 30%']
        self.assertEqual((gp['screen_type'], gp['list_points'], gp['need_points'], gp['status']), ('GP', 1, 1, 'ok'))
        # không chia thư mục chiến dịch (không có %) → không có plans
        self.assertIsNone(self.S.plan_checks(['W48/HL1 (1).jpg', 'W48/a/HL2 (1).jpg'], lst, master, merged))

    def test_campaign_old_week_photos_not_counted(self):
        """Ảnh lẫn tuần cũ (lệch đợt chụp ≥ 5 ngày) KHÔNG tính vào số điểm có ảnh của chiến dịch: 10% mà ảnh mẫu
        duy nhất là ảnh cũ → thiếu mẫu; 100% mà điểm chỉ có ảnh cũ → điểm đó coi như chưa chụp tuần này."""
        from autopptx2.datasource import build_merged_groups
        master = {f'HL{i}': {'Code_RP': f'HL{i}', 'Name': f'Highlands {i}', 'Channel': 'Coffee', 'DP': 1}
                  for i in range(1, 6)}
        merged = build_merged_groups(master)
        lst = [{'Code_RP': c} for c in master]
        W = 'W48/Coffee/'
        rels = [W + f'Rohto - 100%/HL{i} (1).jpg' for i in range(1, 6)] + [W + 'Kingsport - 10%/HL5 (2).jpg',
                                                                            W + 'Edutalk - 10%/HL2 (2).jpg']
        dates = {r: '2026:11:29 09:00:00' for r in rels}
        dates[W + 'Rohto - 100%/HL3 (1).jpg'] = '2026:11:22 08:00:00'
        dates[W + 'Kingsport - 10%/HL5 (2).jpg'] = '2026:11:15 09:00:00'
        old = self.S.date_outliers(dates)['off_all']
        self.assertEqual(set(old), {W + 'Rohto - 100%/HL3 (1).jpg', W + 'Kingsport - 10%/HL5 (2).jpg'})
        P = {p['plan']: p for p in self.S.plan_checks(rels, lst, master, merged, old)}
        ro, ki, ed = P['Rohto - 100%'], P['Kingsport - 10%'], P['Edutalk - 10%']
        self.assertEqual((ro['status'], ro['list_points_with_photos'], ro['missing_codes'], ro['only_old_photo_codes']),
                         ('missing', 4, ['HL3'], ['HL3']))
        self.assertEqual(ro['old_photos'], [{'code': 'HL3', 'date': '22/11/2026', 'rel': W + 'Rohto - 100%/HL3 (1).jpg'}])
        self.assertEqual((ki['status'], ki['need_points'], ki['points_with_photos'], ki['only_old_photo_codes']),
                         ('missing', 1, 0, ['HL5']))
        self.assertEqual(ed['status'], 'ok')
        # không có ngày chụp → như cũ (Kingsport tính là có mẫu)
        self.assertEqual({p['plan']: p['status'] for p in self.S.plan_checks(rels, lst, master, merged)}['Kingsport - 10%'],
                         'ok')
        # web: gửi tên ảnh + ngày chụp đọc trên máy
        sess = self.login('agent@x.vn', 'agentpass1')
        files = ['W48/Coffee/Rohto - 100%/LNK01 (1).jpg', 'W48/Coffee/Rohto - 100%/LNK02 (1).jpg',
                 'W48/Coffee/Kingsport - 10%/LNK01 (2).jpg']
        st, r = self.req('POST', '/api/compare/list', sess, {
            'files': files, 'codes': ['LNK01', 'LNK02'],
            'dates': {files[0]: '2026:11:29 09:00:00', files[1]: '2026:11:30 09:00:00', files[2]: '2026:11:15 09:00:00'}})
        self.assertEqual(st, 200, r)
        self.assertEqual((r['date_check']['off_count'], r['date_check']['off_photos'][0]['code']), (1, 'LNK01'))
        k = next(p for p in r['plans'] if p['plan'] == 'Kingsport - 10%')
        self.assertEqual((k['status'], k['only_old_photo_codes']), ('missing', ['LNK01']))

    def test_wrong_code_suggestions(self):
        """Ảnh đặt sai Code_RP: gợi ý mã đúng (gõ thiếu / dư chữ, gần giống, GPS), ưu tiên điểm trong list đang thiếu."""
        from autopptx2.datasource import build_merged_groups
        master = {c: {'Code_RP': c, 'Name': 'Điểm ' + c} for c in ('HLBAUCAT', 'HLBAUCATB', 'HLLEVANSY', 'KFCVINATEX')}
        merged = build_merged_groups(master)
        groups = {'HLBAUCA': ['W/HLBAUCA (1).jpg'], 'HLLEVANSI': ['W/HLLEVANSI (1).jpg'],
                  'KFCVINATEXX': ['W/KFCVINATEXX (1).jpg'], 'ABCXYZ': ['W/ABCXYZ (1).jpg'],
                  'HLLEVANSY': ['W/HLLEVANSY (1).jpg'], 'HLBAUCAT': ['W/HLBAUCAT (1).jpg']}
        coords = {'W/ABCXYZ (1).jpg': (10.0300, 105.7700), 'W/HLLEVANSY (1).jpg': (10.0301, 105.7701)}
        sug = {x['code']: x['suggestions'] for x in self.S.suggest_codes(groups, master, merged, ['HLBAUCATB'], coords)}
        self.assertEqual(set(sug), {'HLBAUCA', 'ABCXYZ'})      # mã đúng / mã tự khớp gần đúng (HLLEVANSI…) không gợi ý
        self.assertEqual([x['code'] for x in sug['HLBAUCA']][:2], ['HLBAUCATB', 'HLBAUCAT'])  # điểm đang thiếu lên đầu
        self.assertTrue(sug['HLBAUCA'][0]['list_missing'])
        self.assertIn('gõ thiếu', sug['HLBAUCA'][1]['why'])
        self.assertEqual(sug['ABCXYZ'][0]['code'], 'HLLEVANSY')                              # chỉ nhờ GPS (~15 m)
        self.assertLess(sug['ABCXYZ'][0]['gps_m'], 50)
        # thật (link W47 Tuấn): «DHLAODONGXAHOICS2» → cơ sở 2 phải đứng trước bản không có CS2
        m2 = {c: {'Code_RP': c, 'Name': n} for c, n in (('DHLAODONGXAHOI', 'ĐH LAO ĐỘNG XÃ HỘI'),
                                                       ('DAIHOCLAODONGXAHOICS2', 'ĐẠI HỌC LAO ĐỘNG - XÃ HỘI CS2'))}
        s2 = self.S.suggest_codes({'DHLAODONGXAHOICS2': ['a.jpg']}, m2, build_merged_groups(m2))[0]['suggestions']
        self.assertEqual([x['code'] for x in s2], ['DAIHOCLAODONGXAHOICS2', 'DHLAODONGXAHOI'])
        self.assertIn('cùng đuôi CS2', s2[0]['why'])
        # GPS ảnh → địa chỉ: điểm khác tỉnh bị loại, cùng đường thì ghi bằng chứng (thật: Tô Ký, Q12 HCM)
        place = 'Đường Tô Ký\nKhu phố 15\nPhường Trung Mỹ Tây\nThành phố Hồ Chí Minh'
        self.assertEqual(self.S._place_check(place, {'City': 'Hà Nội', 'Address': '43 Trần Duy Hưng'})[0], -1)
        ok, why = self.S._place_check(place, {'City': 'Hồ Chí Minh', 'Address': '1018 Tô Ký'})
        self.assertEqual((ok, why), (1, 'ảnh chụp đúng đường, khớp địa chỉ «1018 Tô Ký»'))
        self.assertEqual(self.S._place_check(place, {'City': 'TP. Hồ Chí Minh', 'Address': 'Lô 1, KDC'})[0], 0)
        # đổi mã khi xuất
        es, n = self.S.apply_code_fixes([{'rel': 'W48/a/HLBAUCA (1).jpg'}, {'rel': 'W48/a/HLBAUCA_2.jpg'},
                                         {'rel': 'W48/a/HLBAUCAT (3).jpg'}], {'hlbauca': 'HLBAUCAT'})
        self.assertEqual(([e['rel'] for e in es], n),
                         (['W48/a/HLBAUCAT (1).jpg', 'W48/a/HLBAUCAT_2.jpg', 'W48/a/HLBAUCAT (3).jpg'], 2))
        # web so list: điểm đang thiếu ảnh được nối với ảnh sai tên
        sess = self.login('agent@x.vn', 'agentpass1')
        st, r = self.req('POST', '/api/compare/list', sess, {
            'files': ['W48/LNK01 (1).jpg', 'W48/LNK0 (1).jpg'], 'codes': ['LNK01', 'LNK02']})
        self.assertEqual(st, 200, r)
        self.assertEqual(r['wrong_codes'][0]['code'], 'LNK0')
        self.assertEqual(r['wrong_codes'][0]['suggestions'][0]['code'], 'LNK02')
        self.assertEqual(r['missing_photos'][0]['maybe_wrong_named_photos'], ['LNK0'])
        # AI: check_link gợi ý; xuất với code_fixes → ảnh KHONGCO vào slide của LNK02, không còn mã lạ
        _, tok = self.full_connect()
        at = tok['access_token']
        link = 'https://drive.google.com/drive/folders/abc'
        err, chk = self.tool(at, 'autopptx_check_link', {'link': link})
        self.assertFalse(err, chk)
        self.assertIn('KHONGCO', chk['codes_not_in_file_tong'])
        self.assertEqual(chk.get('code_suggestions', [{}])[0].get('code'), 'KHONGCO')
        err, out = self.tool(at, 'autopptx_export_from_link', {'link': link, 'title': 'Đổi mã',
                                                               'code_fixes': '{"KHONGCO": "LNK02"}'})
        self.assertFalse(err, out)
        t0 = time.time()
        while out.get('state') not in ('done', 'failed', 'cancelled') and time.time() - t0 < 240:
            err, out = self.tool(at, 'autopptx_job_status', {'job_id': out['job_id'], 'wait_seconds': 8})
        self.assertEqual(out['state'], 'done', out)
        self.assertNotIn('KHONGCO', json.dumps(out, ensure_ascii=False))

    def test_mark_missing_blank_cells(self):
        """Ô trống báo thiếu: mỗi chiến dịch 1 file; 100% chèn ô «THIẾU ẢNH» đúng loại màn (DP LCD), điểm trong list
        chưa có ảnh → slide toàn ô trống; 10% không chèn; AI nhận file + số slide có ô trống."""
        from openpyxl import Workbook
        from pptx import Presentation
        wb = Workbook()
        ws = wb.active
        ws.append(['STT', 'Code_RP', 'Name', 'District', 'City', 'Channel', 'LCD', 'GP'])
        for i, (c, lcd, gp) in enumerate([('LNK01', 2, 5), ('LNK02', 3, 0), ('LNK05', 1, 0)], 1):
            ws.append([i, c, f'Điểm {c}', 'Quận 1', 'Hồ Chí Minh', 'Fastfood', lcd, gp])
        b = io.BytesIO()
        wb.save(b)
        con = self.S.db()
        con.execute('INSERT INTO users (email, name, role, pass_hash, must_change, created_at) VALUES (?,?,?,?,0,?)',
                    ('blank@x.vn', 'blank', 'user', self.S.hash_password('blankpass1'), self.S.now_iso()))
        con.commit()
        uid = con.execute("SELECT id FROM users WHERE email='blank@x.vn'").fetchone()[0]
        con.close()
        st, d = self.req('PUT', f'/api/excel?target={uid}', self.admin, b.getvalue(),
                         {'X-File-Name': urllib.parse.quote('Tong.xlsx')})
        self.assertEqual(st, 200, d)
        from test_store_server import make_jpeg
        W = 'W48/Fastfood/'
        photos = {W + 'LCD/Rohto - Ms. Mai - 100%/LNK01 (1).jpg': make_jpeg(320, 240, (200, 0, 0)),
                  W + 'LCD/Rohto - Ms. Mai - 100%/LNK02 (1).jpg': make_jpeg(320, 240, (0, 200, 0)),
                  W + 'LCD/Edutalk - 10%/LNK01 (2).jpg': make_jpeg(320, 240, (0, 0, 200))}
        lf = sys.modules['linkfetch']
        old = lf.list_photos

        def fake(link, workdir=None):
            if 'blankcells' in link:
                return 'gdrive', [{'rel': r, 'size': len(x), 'data': x} for r, x in photos.items()]
            return old(link, workdir)

        lf.list_photos = fake
        try:
            reg, P, verifier = self.oauth_connect('blank@x.vn', 'blankpass1')
            st, _, h = self.req('POST', '/oauth/authorize', body={**P, 'email': 'blank@x.vn', 'password': 'blankpass1',
                                                                   'action': 'allow'}, form=True, raw=True)
            code = dict(urllib.parse.parse_qsl(urllib.parse.urlsplit(h['Location']).query))['code']
            st, tok = self.req('POST', '/oauth/token', body={
                'grant_type': 'authorization_code', 'code': code, 'client_id': reg['client_id'],
                'redirect_uri': 'https://gemini.example/cb', 'code_verifier': verifier}, form=True)
            at = tok['access_token']
            err, out = self.tool(at, 'autopptx_export_from_link', {
                'link': 'https://drive.google.com/drive/folders/blankcells', 'title': 'Thiếu W48',
                'mark_missing': True, 'codes': ['LNK01', 'LNK02', 'LNK05']})
            self.assertFalse(err, out)
            t0 = time.time()
            while out.get('state') not in ('done', 'failed', 'cancelled') and time.time() - t0 < 240:
                err, out = self.tool(at, 'autopptx_job_status', {'job_id': out['job_id'], 'wait_seconds': 8})
        finally:
            lf.list_photos = old
        self.assertEqual(out['state'], 'done', out)
        pptx = sorted(f['name'] for f in out['files'] if f['name'].endswith('.pptx'))
        self.assertEqual(pptx, ['Thiếu W48 - Edutalk - 10%.pptx', 'Thiếu W48 - Rohto - Ms. Mai - 100%.pptx'])
        ms = {x['code']: x for x in out['missing_slides']}
        self.assertEqual(set(ms), {'LNK01', 'LNK02', 'LNK05'})               # chỉ chiến dịch 100%
        self.assertEqual((ms['LNK01']['blanks'], ms['LNK01']['screens']), (1, 2))   # LCD 2 (không tính 5 GP)
        self.assertEqual((ms['LNK02']['blanks'], ms['LNK05']['blanks'], ms['LNK05']['photos']), (2, 1, 0))
        self.assertTrue(all(x['file'] == 'Thiếu W48 - Rohto - Ms. Mai - 100%.pptx' for x in ms.values()))
        self.assertIn('THIẾU ẢNH', out['missing_note'])
        # mở file: đúng số ô «THIẾU ẢNH» trên đúng slide
        prs = Presentation(os.path.join(self.S.job_dir(out['job_id']), 'out', 'Thiếu W48 - Rohto - Ms. Mai - 100%.pptx'))
        cnt = {i: sum(1 for sh in sl.shapes if sh.has_text_frame and sh.text_frame.text == 'THIẾU ẢNH')
               for i, sl in enumerate(prs.slides, 1)}
        self.assertEqual(sum(cnt.values()), 4)
        for x in ms.values():
            self.assertEqual(cnt[x['slide']], x['blanks'], (x, cnt))

    def test_gp_one_photo_rule(self):
        """Màn GP (khung poster) chụp đại diện: 1 ảnh / điểm là đủ; tivi mỗi màn 1 ảnh; «100% GP» / gp_full → đủ từng
        khung; tên ghi riêng «100% DP, LCD, 20% GP» → DP/LCD phải đủ, GP chụp mẫu (thật: link W47 Tuấn)."""
        from autopptx2.datasource import required_photos, plan_percent, plan_rule, build_merged_groups
        uni = {'Channel': 'University', 'DP': 4, 'GP': 12, 'GP_Inside': 2, 'GP_Study': 10}
        bld = {'Channel': 'Building', 'GP': 16, 'GP_Inside': 16}
        self.assertEqual((required_photos(uni), required_photos(uni, ['DP', 'LCD']), required_photos(uni, ['GP']),
                          required_photos(uni, ['GP'], True)), (5, 4, 1, 12))
        self.assertEqual((required_photos(bld), required_photos(bld, None, True)), (1, 16))
        self.assertEqual(plan_percent('Activate Game - G3_Ms. My - 100% DP, LCD, 20% GP'),
                         (100.0, {'DP': 100.0, 'LCD': 100.0, 'GP': 20.0}))
        self.assertEqual(plan_percent('MWG_Unipass - G1_Ms. Châu - 10%, Add ngày thứ 2'), (10.0, {}))
        self.assertEqual(plan_rule('W/University/DP LCD/Activate - 100% DP, LCD, 20% GP'), (100.0, ['DP', 'LCD'], False))
        self.assertEqual(plan_rule('W/University/GP/Activate - 100% DP, LCD, 20% GP'), (20.0, ['GP'], False))
        self.assertEqual(plan_rule('W/Building/X - 100% GP'), (100.0, ['GP'], True))
        self.assertEqual(plan_rule('W/Building/Rohto - 100%', gp_full=True), (100.0, [], True))
        # thật: Building Rohto 100%, mỗi tòa 1 ảnh, 8–16 khung GP → đủ; bật gp_full → thiếu
        master = {'MELODYA': {'Code_RP': 'MELODYA', 'Name': 'Melody A', 'Channel': 'Building', 'GP': 16, 'GP_Inside': 16},
                  'MELODYB': {'Code_RP': 'MELODYB', 'Name': 'Melody B', 'Channel': 'Building', 'GP': 16, 'GP_Inside': 16}}
        mg = build_merged_groups(master)
        rels = ['W47/Building/Rohto - Ms. Mai - 100%/MELODYA (1).jpg', 'W47/Building/Rohto - Ms. Mai - 100%/MELODYB (1).jpg']
        lst = [{'Code_RP': c} for c in master]
        p = self.S.plan_checks(rels, lst, master, mg)[0]
        self.assertEqual((p['status'], p.get('fewer_photos_than_screens'), p['gp_full']), ('ok', None, False))
        p = self.S.plan_checks(rels, lst, master, mg, gp_full=True)[0]
        self.assertEqual([(x['code'], x['photos'], x['screens']) for x in p['fewer_photos_than_screens']],
                         [('MELODYA', 1, 16), ('MELODYB', 1, 16)])

    def test_channel_mixups(self):
        """Mã RP thuộc kênh khác bị lộn vào thư mục kênh: «Coffee Shop & Milktea» ↔ «Coffee & Milk Tea»; «Beauty
        Channel» nhận mọi kênh Beauty Salon…; «Building» khác «Building Premium»; thư mục tên tự do → kênh đa số."""
        from autopptx2.datasource import build_merged_groups
        m = {}
        for c, ch in (('HL1', 'Coffee & Milk Tea'), ('PL1', 'Coffee & Milk Tea'), ('KFC1', 'Fastfood'),
                      ('KFC2', 'Fastfood'), ('SALON1', 'Beauty Salon'), ('SHINE1', 'Beauty Salon (30Shine)'),
                      ('TOA1', 'Building'), ('PREM1', 'Building Premium'), ('HL2', 'Coffee & Milk Tea'),
                      ('HL3', 'Coffee & Milk Tea'), ('HL4', 'Coffee & Milk Tea'), ('HL5', 'Coffee & Milk Tea')):
            m[c] = {'Code_RP': c, 'Name': 'Điểm ' + c, 'Channel': ch}
        mg = build_merged_groups(m)
        rels = ['W47/Coffee Shop & Milktea/Rohto - 100%/HL1 (1).jpg', 'W47/Coffee Shop & Milktea/Rohto - 100%/KFC1 (1).jpg',
                'W47/Coffee Shop & Milktea/Omoda - 10%/PL1 (1).jpg', 'W47/Fastfood/CJ - 10%/KFC2 (1).jpg',
                'W47/Beauty Channel/X - 10%/SALON1 (1).jpg', 'W47/Beauty Channel/X - 10%/SHINE1 (1).jpg',
                'W47/Building/Rohto - 100%/TOA1 (1).jpg', 'W47/Building/Rohto - 100%/PREM1 (1).jpg',
                'W47/Building/Rohto - 100%/ZZZ (1).jpg']
        mx = {x['code']: x for x in self.S.channel_mixups(rels, m, mg)}
        self.assertEqual(set(mx), {'KFC1', 'PREM1'})
        self.assertEqual((mx['KFC1']['channel'], mx['KFC1']['folder'], mx['KFC1']['folder_channel']),
                         ('Fastfood', 'W47/Coffee Shop & Milktea', 'Coffee & Milk Tea'))
        # thư mục đặt tên tự do: kênh chiếm đa số (≥ 80%) làm chuẩn
        rels2 = [f'W/Tuan nay HCM/HL{i} (1).jpg' for i in range(1, 6)] + ['W/Tuan nay HCM/KFC1 (1).jpg',
                                                                          'W/Khac/KFC2 (1).jpg']
        mx2 = self.S.channel_mixups(rels2, m, mg)
        self.assertEqual([(x['code'], x['folder']) for x in mx2], [('KFC1', 'W/Tuan nay HCM')])
        self.assertIn('đa số', mx2[0]['folder_channel'])
        # web / AI so list: có wrong_channel
        sess = self.login('agent@x.vn', 'agentpass1')
        st, r = self.req('POST', '/api/compare/list', sess, {'files': ['W48/Building/LNK01 (1).jpg'], 'codes': ['LNK01']})
        self.assertEqual(st, 200, r)
        self.assertNotIn('wrong_channel', r)          # LNK01 là Building, nằm đúng thư mục Building

    def test_export_in_sales_list_order(self):
        """List bán hàng gửi khách: đọc đúng thứ tự + số No. (đánh lại mỗi nhóm) + nhóm, bỏ «BD Code», dòng Total,
        khu của trường; xuất slide ĐÚNG thứ tự list, tiêu đề + trang List cửa hàng + Excel đánh số như list."""
        from openpyxl import Workbook, load_workbook
        from pptx import Presentation
        from autopptx2.datasource import read_order_list
        wb = Workbook()
        ws = wb.active
        ws.title = 'F&B List'
        ws.append([' DANH SÁCH F&B'])
        ws.append(['No.', 'BD Code', 'Chanel', 'Report Code', 'Name'])
        ws.append(['COFFEE IN HO CHI MINH'])
        ws.append([1, 'NGANBD', 'CF', 'LNK02', 'Điểm 2'])
        ws.append([2, 'NGANBD', 'CF', 'ZZ9', 'Điểm 9'])
        ws.append(['COFFEE IN HA NOI'])
        ws.append([1, 'HABD', 'CF', 'LNK01', 'Điểm 1'])
        ws.append([None, None, None, None, None, 'Khu B'])
        ws.append([3, None, None, None, 'Total Hanoi'])
        ws2 = wb.create_sheet('Uni chọn')
        ws2.append(['No', 'BD Code', 'Type', 'Code Report'])
        ws2.append([5, 'X', 'DP', 'LNK01'])               # mã đã có ở sheet trước → bỏ
        path = os.path.join(self.tmp.name, 'list_vcb.xlsx')
        wb.save(path)
        L = read_order_list(path)
        self.assertEqual([(e['code'], e['no'], e['group']) for e in L],
                         [('LNK02', 1, 'COFFEE IN HO CHI MINH'), ('ZZ9', 2, 'COFFEE IN HO CHI MINH'),
                          ('LNK01', 1, 'COFFEE IN HA NOI')])
        # tuỳ chỉnh đánh số: cột A (= No.), liên tục, từng nhóm, không đánh, cột chữ (B = BD Code)
        self.assertEqual([e['no'] for e in read_order_list(path, ['F&B List'], 'A')], [1, 2, 1])
        self.assertEqual([e['no'] for e in read_order_list(path, ['F&B List'], 'seq')], [1, 2, 3])
        self.assertEqual([e['no'] for e in read_order_list(path, ['F&B List'], 'group')], [1, 2, 1])
        self.assertEqual([e['no'] for e in read_order_list(path, ['F&B List'], 'none')], [None, None, None])
        self.assertEqual([e['no'] for e in read_order_list(path, ['F&B List'], 'B')], ['NGANBD', 'NGANBD', 'HABD'])
        self.assertEqual(self.S.parse_list_order('7 LNK02\n3. lnk01'),
                         [{'code': 'LNK02', 'no': 7, 'group': ''}, {'code': 'LNK01', 'no': 3, 'group': ''}])
        # AI xuất với list_order: LNK02 (No. 7) trước LNK01 (No. 3), mã ngoài list (KHONGCO) ở cuối
        _, tok = self.full_connect()
        at = tok['access_token']
        err, out = self.tool(at, 'autopptx_export_from_link', {
            'link': 'https://drive.google.com/drive/folders/abc', 'title': 'Theo list',
            'list_order': json.dumps([{'no': 7, 'code': 'LNK02', 'group': 'COFFEE IN HO CHI MINH'},
                                      {'no': 3, 'code': 'LNK01', 'group': 'COFFEE IN HA NOI'}])})
        self.assertFalse(err, out)
        t0 = time.time()
        while out.get('state') not in ('done', 'failed', 'cancelled') and time.time() - t0 < 240:
            err, out = self.tool(at, 'autopptx_job_status', {'job_id': out['job_id'], 'wait_seconds': 8})
        self.assertEqual(out['state'], 'done', out)
        d = os.path.join(self.S.job_dir(out['job_id']), 'out')
        prs = Presentation(os.path.join(d, 'Theo list.pptx'))
        texts = [' | '.join(sh.text_frame.text for sh in sl.shapes if sh.has_text_frame and not sh.name.startswith('STT '))
                 for sl in prs.slides]
        titles = [t for t in texts if 'Report' in t and 'LIST CỬA HÀNG' not in t]
        self.assertTrue(titles[0].upper().startswith('7. ĐIỂM LNK02'), titles)
        self.assertTrue(titles[1].upper().startswith('3. ĐIỂM LNK01'), titles)
        self.assertTrue(texts[-1].upper().startswith('KHONGCO'), texts[-1])      # ngoài list: cuối, không số
        sl = next(s for s, t in zip(prs.slides, texts) if 'LIST CỬA HÀNG' in t)
        idx = ' | '.join([sh.text_frame.text for sh in sl.shapes if sh.has_text_frame] +
                         [c.text for sh in sl.shapes if sh.has_table for r in sh.table.rows for c in r.cells])
        self.assertIn('THEO LIST GỬI KHÁCH', idx)
        self.assertIn('No.', idx)
        self.assertLess(idx.index('COFFEE IN HO CHI MINH'), idx.index('COFFEE IN HA NOI'))
        xs = load_workbook(os.path.join(d, 'Theo list_list_cuahang.xlsx')).active
        self.assertEqual([c.value for c in xs[1]][:1] + [c.value for c in xs[1]][-1:], ['No. (list)', 'Nhóm (list)'])
        self.assertEqual([xs.cell(r, 1).value for r in (2, 3)], [7, 3])
        # job_status báo điểm có ảnh nhưng không có trong list
        self.assertEqual(out['list_check']['exported_in_list'], 2)
        self.assertIn('KHONGCO', out['list_check']['exported_not_in_list'])
        # «đánh số liên tục 1, 2, 3» → export: chỉ các điểm được xuất, không nhảy số; chữ ở cột khác giữ nguyên
        err, out = self.tool(at, 'autopptx_export_from_link', {
            'link': 'https://drive.google.com/drive/folders/abc', 'title': 'Lien tuc', 'list_number': 'export',
            'list_order': json.dumps([{'no': 7, 'code': 'LNK02'}, {'no': 9, 'code': 'CHUACOANH'},
                                      {'no': 'HN-03', 'code': 'LNK01'}])})
        self.assertFalse(err, out)
        t0 = time.time()
        while out.get('state') not in ('done', 'failed', 'cancelled') and time.time() - t0 < 240:
            err, out = self.tool(at, 'autopptx_job_status', {'job_id': out['job_id'], 'wait_seconds': 8})
        self.assertEqual(out['state'], 'done', out)
        prs = Presentation(os.path.join(self.S.job_dir(out['job_id']), 'out', 'Lien tuc.pptx'))
        texts = [' | '.join(sh.text_frame.text for sh in sl.shapes if sh.has_text_frame and not sh.name.startswith('STT '))
                 for sl in prs.slides]
        titles = [t for t in texts if 'Report' in t and 'LIST CỬA HÀNG' not in t]
        self.assertTrue(titles[0].upper().startswith('1. ĐIỂM LNK02'), titles)
        self.assertTrue(titles[1].upper().startswith('2. ĐIỂM LNK01'), titles)
        # số STT đóng lên góc từng ảnh: điểm nhiều ảnh «2-1», «2-2»; tắt được bằng photo_number=false
        badges = [sh.name for sl in prs.slides for sh in sl.shapes if sh.name.startswith('STT ')]
        self.assertIn('STT 2-1', badges)
        self.assertIn('STT 2-2', badges)
        self.assertFalse([b for b in badges if b.startswith('STT 3')], badges)      # KHONGCO ngoài list: không số
        err, out = self.tool(at, 'autopptx_export_from_link', {
            'link': 'https://drive.google.com/drive/folders/abc', 'title': 'Khong so anh', 'photo_number': False,
            'list_order': json.dumps([{'no': 7, 'code': 'LNK02'}, {'no': 3, 'code': 'LNK01'}])})
        self.assertFalse(err, out)
        t0 = time.time()
        while out.get('state') not in ('done', 'failed', 'cancelled') and time.time() - t0 < 240:
            err, out = self.tool(at, 'autopptx_job_status', {'job_id': out['job_id'], 'wait_seconds': 8})
        self.assertEqual(out['state'], 'done', out)
        prs = Presentation(os.path.join(self.S.job_dir(out['job_id']), 'out', 'Khong so anh.pptx'))
        self.assertFalse([sh.name for sl in prs.slides for sh in sl.shapes if sh.name.startswith('STT ')])
        self.assertEqual(self.S.parse_list_order([{'no': 'HN-03', 'code': 'lnk01'}])[0]['no'], 'HN-03')
        # KHÔNG có list mà vẫn bảo đánh số: export → 1, 2, 3… theo thứ tự slide (tiêu đề + góc ảnh + cột STT)
        err, out = self.tool(at, 'autopptx_export_from_link', {
            'link': 'https://drive.google.com/drive/folders/abc', 'title': 'So khong list', 'list_number': 'export'})
        self.assertFalse(err, out)
        self.assertIn('1, 2, 3', out.get('numbering_note', ''))
        t0 = time.time()
        while out.get('state') not in ('done', 'failed', 'cancelled') and time.time() - t0 < 240:
            err, out = self.tool(at, 'autopptx_job_status', {'job_id': out['job_id'], 'wait_seconds': 8})
        self.assertEqual(out['state'], 'done', out)
        prs = Presentation(os.path.join(self.S.job_dir(out['job_id']), 'out', 'So khong list.pptx'))
        texts = [' | '.join(sh.text_frame.text for sh in sl.shapes if sh.has_text_frame and not sh.name.startswith('STT '))
                 for sl in prs.slides]
        titles = [t for t in texts if 'Report' in t and 'LIST CỬA HÀNG' not in t]
        self.assertEqual([t.split('.')[0] for t in titles], [str(i) for i in range(1, len(titles) + 1)], titles)
        self.assertGreaterEqual(len(titles), 3)
        badges = [sh.name for sl in prs.slides for sh in sl.shapes if sh.name.startswith('STT ')]
        self.assertTrue(any(b.startswith('STT 1') for b in badges) and any(b.startswith('STT 3') for b in badges), badges)
        self.assertIn('THỨ TỰ SLIDE', ' | '.join(texts))                 # trang list vẫn là «thứ tự slide», cột STT
        self.assertEqual(out['list_check']['numbered'], len(titles))
        self.assertIn('Không có list', out['list_check']['note'])
        # không list mà đòi đánh theo cột: không đánh, nói rõ cho AI
        err, out = self.tool(at, 'autopptx_export_from_link', {
            'link': 'https://drive.google.com/drive/folders/abc', 'title': 'Cot A khong list', 'list_number': 'A'})
        self.assertFalse(err, out)
        self.assertIn('CHƯA ĐÁNH SỐ', out.get('numbering_note', ''))
        t0 = time.time()
        while out.get('state') not in ('done', 'failed', 'cancelled') and time.time() - t0 < 240:
            err, out = self.tool(at, 'autopptx_job_status', {'job_id': out['job_id'], 'wait_seconds': 8})
        self.assertEqual(out['state'], 'done', out)
        prs = Presentation(os.path.join(self.S.job_dir(out['job_id']), 'out', 'Cot A khong list.pptx'))
        self.assertFalse([sh.name for sl in prs.slides for sh in sl.shapes if sh.name.startswith('STT ')])
        self.assertNotIn('list_check', out)

    def test_view_photos_all_and_offset(self):
        """AI xem tới 24 ảnh mỗi mã; còn ảnh thì có next (offset) để xem tiếp — không kết luận khi chưa xem hết."""
        _, tok = self.full_connect()
        at = tok['access_token']
        link = 'https://drive.google.com/drive/folders/abc'
        d = self.mcp(at, 'tools/call', {'name': 'autopptx_view_photos', 'arguments': {
            'link': link, 'codes': ['LNK01'], 'max_per_code': 1, 'max_images': 24}})
        info = json.loads(d['result']['content'][0]['text'])
        g = info['groups'][0]
        self.assertEqual((g['photos_total'], g['shown_from'], g['shown_to'], g['photos_more']), (2, 1, 1, 1))
        self.assertEqual(info['next']['args']['offset'], 1)
        d = self.mcp(at, 'tools/call', {'name': 'autopptx_view_photos', 'arguments': info['next']['args']})
        info = json.loads(d['result']['content'][0]['text'])
        g = info['groups'][0]
        self.assertEqual((g['shown_from'], g['shown_to'], g['photos_more']), (2, 2, 0))
        self.assertNotIn('next', info)
        self.assertIn('LNK01_2.jpg', d['result']['content'][1]['text'])

    def test_same_name_photos_kept(self):
        """Drive cho 2 file cùng tên trong 1 thư mục (ảnh tuần trước còn sót): giữ cả hai, tấm sau thêm « (2)»."""
        lf = sys.modules.get('linkfetch')
        import importlib.util
        spec = importlib.util.spec_from_file_location('lf_real', os.path.join(os.path.dirname(__file__), '..', 'server',
                                                                               'linkfetch.py'))
        L = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(L)
        L._info.d = {'renamed_dups': 0}
        try:
            out = L._dedupe_names([{'rel': 'W48/HL1 (1).jpg', 'key': 'a'}, {'rel': 'W48/HL1 (1).jpg', 'key': 'b'},
                                   {'rel': 'W48/HL1 (1) (2).jpg', 'key': 'c'}, {'rel': 'W48/HL1 (2).jpg', 'key': 'd'}])
            self.assertEqual(L._info.d['renamed_dups'], 1)
        finally:
            L._info.d = None
        self.assertEqual([(e['rel'], e['key']) for e in out],
                         [('W48/HL1 (1).jpg', 'a'), ('W48/HL1 (1) (3).jpg', 'b'), ('W48/HL1 (1) (2).jpg', 'c'),
                          ('W48/HL1 (2).jpg', 'd')])
        self.assertEqual(out[1]['renamed_from'], 'W48/HL1 (1).jpg')
        from autopptx2.pipeline import group_names
        self.assertEqual(len(group_names([e['rel'] for e in out])['HL1']), 4)        # không mất tấm nào
        self.assertIs(sys.modules.get('linkfetch'), lf)

    def test_off_week_dates(self):
        """Ảnh chụp lệch ≥ 5 ngày so với đợt chụp chính của thư mục tuần → nghi lẫn ảnh tuần trước."""
        dt = {'W48/Plan/HL1 (1).jpg': '2026:11:29 09:00:00', 'W48/Plan/HL1 (2).jpg': '2026:11:30 10:00:00',
              'W48/Plan/HL2 (1).jpg': '2026:11:29 11:00:00', 'W48/Plan/HL3 (1).jpg': '2026:11:22 08:00:00',
              'W47/Plan/HL1 (1).jpg': '2026:11:22 09:00:00', 'W47/Plan/HL1 (2).jpg': '2026:11:23 09:00:00'}
        code = {k: k.rsplit('/', 1)[1].split(' ')[0] for k in dt}
        r = self.S.date_outliers(dt, code)
        b = {x['folder']: x for x in r['batches']}
        self.assertEqual((r['off_count'], b['W47']['off_count'], b['W48']['off_count']), (1, 0, 1))
        self.assertEqual(b['W48']['off_photos'], [{'rel': 'W48/Plan/HL3 (1).jpg', 'date': '22/11/2026',
                                                   'days_from_main': -7, 'code': 'HL3'}])
        self.assertEqual((b['W48']['folder_week'], b['W48']['main_dates']), (48, '29/11/2026 – 30/11/2026'))
        # thật: «REPORTW47_CANTHO» chụp CN 22 + T2 23/11 (khác tuần ISO) → không báo
        r = self.S.date_outliers({'REPORTW47_CANTHO/a/X (1).jpg': '2026:11:22 09:00:00',
                                  'REPORTW47_CANTHO/b/Y (1).jpg': '2026:11:23 15:00:00'})
        self.assertEqual((r['off_count'], r['batches'][0]['folder_week']), (0, 47))
        # AI: check_link có date_check
        _, tok = self.full_connect()
        err, chk = self.tool(tok['access_token'], 'autopptx_check_link',
                             {'link': 'https://drive.google.com/drive/folders/abc'})
        self.assertFalse(err, chk)
        self.assertIn('date_check', chk)
        self.assertEqual(chk['date_check']['off_count'], 0)

    def test_same_code_other_day_not_flagged(self):
        """Ảnh nghiệm thu chụp lại mỗi tuần (cùng mã RP, khác ngày) không phải ảnh trùng; chỉ báo khi khác mã RP."""
        import random
        from PIL import Image

        def noise(seed, size=(400, 300)):
            rnd = random.Random(seed)
            im = Image.new('RGB', (40, 30))
            im.putdata([(rnd.randrange(256), rnd.randrange(256), rnd.randrange(256)) for _ in range(1200)])
            return im.resize(size, Image.Resampling.BICUBIC)

        scene, other = noise(11), noise(12)
        hs = lambda im: self.S.dhash(im)
        F = 'W48/Plan A/'
        h = {F + 'KFC01 (1).jpg': hs(scene), F + 'KFC01 (2).jpg': hs(scene.resize((300, 225))),
             F + 'KFC01 (3).jpg': hs(other), F + 'KFC01 (4).jpg': hs(scene)}
        code = {r: 'KFC01' for r in h}
        dt = {F + 'KFC01 (1).jpg': '2026:11:28 09:00:00', F + 'KFC01 (2).jpg': '2026:11:25 08:30:00',   # cách 3 ngày
              F + 'KFC01 (3).jpg': '2026:11:20 09:00:00',                                             # khác cảnh
              F + 'KFC01 (4).jpg': '2026:11:28 09:00:20'}                                             # cách 20 giây
        # cùng mã RP: tuần nào cũng chụp lại màn hình để nghiệm thu → cách vài giây hay vài ngày đều KHÔNG báo
        cross, same = self.S.find_duplicates(h, code, dt)
        self.assertEqual((cross, same), ([], []))
        h2 = {'W47/KFC01 (1).jpg': hs(scene), 'W48/KFC01 (1).jpg': hs(scene)}
        cross, same = self.S.find_duplicates(h2, {r: 'KFC01' for r in h2},
                                             {'W47/KFC01 (1).jpg': '2026:11:21 09:00:00',
                                              'W48/KFC01 (1).jpg': '2026:11:28 09:00:00'})
        self.assertEqual((cross, same), ([], []))
        # cùng khung cảnh mà mang 2 mã RP khác nhau → báo, kể cả cách nhau vài ngày
        code2 = dict(code, **{F + 'KFC01 (2).jpg': 'KFC02'})
        cross, same = self.S.find_duplicates({k: h[k] for k in (F + 'KFC01 (1).jpg', F + 'KFC01 (2).jpg')}, code2, dt)
        self.assertEqual(([(g['codes'], g['kind'], g['seconds_apart']) for g in cross], same),
                         ([(['KFC01', 'KFC02'], 'same_scene', 261000)], []))

    def test_import_endpoint(self):
        from pptx import Presentation
        from pptx.util import Inches
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[6])
        s.shapes.add_picture(io.BytesIO(png(64, 48, (20, 20, 20))), 0, 0, prs.slide_width, prs.slide_height)
        s.shapes.add_picture(io.BytesIO(png(60, 30, (0, 0, 200))), Inches(8), Inches(.2), Inches(1.4), Inches(.7))
        s.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1)).text_frame.text = 'Mẫu 4:3'
        buf = io.BytesIO()
        prs.save(buf)
        sess = self.login('agent@x.vn', 'agentpass1')
        st, d = self.req('POST', '/api/design/import?slide=1&photo=0', sess, buf.getvalue(),
                         {'Content-Type': 'application/octet-stream'})
        self.assertEqual(st, 200, d)
        self.assertEqual(d['slide_size'], '4:3')
        self.assertTrue(d['background'].startswith('users/2/mau-nen-'))
        logo = next(e for e in d['extras'] if e['type'] == 'image')
        self.assertTrue(logo['src'].startswith('users/2/logo/'))
        st, m = self.req('GET', '/api/manifest/backgrounds', sess)
        self.assertIn(logo['src'], {f['path'] for f in m['files']})
        st, d = self.req('POST', '/api/design/import', sess, b'not a zip')
        self.assertEqual(st, 400)


if __name__ == '__main__':
    unittest.main()
