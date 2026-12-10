import os
import unittest
from unittest.mock import patch
from PIL import Image

from autopptx2.datasource import excel_stamp_location, location_fx_fields
from autopptx2.effects import (
    DEFAULT_FX, location_stamp_lines, needed, process_photo, render_timestamp,
    resolve_location,
)


class TestStampLocationToggle(unittest.TestCase):
    def _blank(self, w=400, h=300):
        return Image.new('RGBA', (w, h), (40, 40, 40, 255))

    @patch('autopptx2.effects.resolve_location', return_value='Yersin\nPhường Nha Trang\nKhánh Hòa')
    @patch('autopptx2.effects._dt_from')
    def test_date_only_without_location(self, mock_dt, mock_loc):
        mock_dt.return_value = __import__('datetime').datetime(2026, 8, 2, 10, 52)
        fx = dict(DEFAULT_FX)
        fx.update({'use_timestamp': True, 'stamp_location': False, 'show_gps': False})
        im = render_timestamp(self._blank(), '/fake.jpg', fx, allow_net=False)
        txt = im.tobytes()  # rendered — inspect draw via mock calls on loc
        mock_loc.assert_not_called()

    @patch('autopptx2.effects.resolve_location', return_value='Quận 1')
    @patch('autopptx2.effects._dt_from')
    def test_location_when_enabled(self, mock_dt, mock_loc):
        mock_dt.return_value = __import__('datetime').datetime(2026, 8, 2, 10, 52)
        fx = dict(DEFAULT_FX)
        fx.update({'use_timestamp': True, 'stamp_location': True, 'show_gps': False})
        render_timestamp(self._blank(), '/fake.jpg', fx, allow_net=False)
        mock_loc.assert_called_once()

    @patch('autopptx2.effects.gps_cached', return_value=(10.7757, 106.7505))
    @patch('autopptx2.effects._dt_from')
    def test_gps_prints_with_date_off(self, mock_dt, _gps):
        fx = dict(DEFAULT_FX)
        fx.update({'use_timestamp': False, 'stamp_location': False, 'show_gps': True})
        blank = self._blank()
        im = render_timestamp(blank, '/fake.jpg', fx, allow_net=False)
        mock_dt.assert_not_called()
        self.assertNotEqual(im.tobytes(), blank.tobytes())

    @patch('autopptx2.effects.resolve_location', return_value='Quận 1')
    def test_location_prints_with_date_off(self, _loc):
        fx = dict(DEFAULT_FX)
        fx.update({'use_timestamp': False, 'stamp_location': True, 'show_gps': False})
        blank = self._blank()
        im = process_photo('/fake.jpg', blank, fx, box=(400, 300), preview=True)
        self.assertNotEqual(im.tobytes(), blank.tobytes())
        self.assertTrue(needed(fx))


class TestExcelStampAddress(unittest.TestCase):
    def test_address_district_vietnam_not_shop_name(self):
        row = {
            'Name': 'Highlands Coffee Calmette',
            'Address': '53 Võ Văn Ngân',
            'District': 'Thủ Đức',
        }
        text = excel_stamp_location(row)
        self.assertEqual(text, '53 Võ Văn Ngân\nThủ Đức\nViệt Nam')
        self.assertNotIn('Highlands', text)
        self.assertEqual(location_fx_fields(row)['location_excel'], text)

    def test_numeric_district_gets_quan_prefix(self):
        row = {'Address': '161-163 Calmette', 'District': '1', 'Name': 'HL'}
        self.assertEqual(
            excel_stamp_location(row),
            '161-163 Calmette\nQuận 1\nViệt Nam')

    def test_stamp_lines_keep_vietnam(self):
        self.assertEqual(
            location_stamp_lines('53 Võ Văn Ngân\nThủ Đức\nViệt Nam'),
            ['53 Võ Văn Ngân', 'Thủ Đức', 'Việt Nam'])

    def test_excel_mode_uses_address_block(self):
        fx = dict(DEFAULT_FX)
        fx.update({
            'location_mode': 'excel',
            'location_excel': '53 Võ Văn Ngân\nThủ Đức\nViệt Nam',
        })
        self.assertEqual(
            resolve_location('/x.jpg', fx, allow_net=False),
            '53 Võ Văn Ngân\nThủ Đức\nViệt Nam')


class TestPointAddressStamp(unittest.TestCase):
    """In ĐỊA CHỈ ĐIỂM theo FILE TỔNG lên ảnh: không kèm nhãn, không thay cho nơi chụp thật theo GPS."""
    ROW = {'Name': 'Highlands Coffee Calmette', 'Address': '161-163 Calmette', 'District': '1'}

    def _fx(self, **kw):
        fx = dict(DEFAULT_FX)
        fx.update({'use_timestamp': False, 'stamp_location': False, 'show_gps': False})
        fx.update(location_fx_fields(self.ROW))
        fx.update(kw)
        return fx

    def test_off_by_default_and_labelled_lines(self):
        from autopptx2.effects import point_address_lines
        self.assertFalse(DEFAULT_FX['stamp_address'])
        self.assertEqual(point_address_lines(self._fx()), [])
        self.assertEqual(point_address_lines(self._fx(stamp_address=True)),
                         ['161-163 Calmette', 'Quận 1'])                          # không nhãn, bỏ dòng «Việt Nam»
        self.assertEqual(point_address_lines({'stamp_address': True, 'location_excel': ''}), [])   # ngoài FILE TỔNG

    def test_prints_on_photo_without_date(self):
        blank = Image.new('RGBA', (400, 300), (40, 40, 40, 255))
        fx = self._fx(stamp_address=True)
        self.assertTrue(needed(fx))
        im = render_timestamp(blank, '/fake.jpg', fx, allow_net=False)
        self.assertNotEqual(im.tobytes(), blank.tobytes())
        self.assertEqual(render_timestamp(blank, '/fake.jpg', self._fx(), allow_net=False).tobytes(), blank.tobytes())

    def test_real_gps_place_wins_over_point_address(self):
        blank = Image.new('RGBA', (400, 300), (40, 40, 40, 255))
        seen = []
        import autopptx2.effects as E
        real = E.location_stamp_lines

        def spy(text):
            out = real(text)
            seen.append(out)
            return out
        with patch('autopptx2.effects.resolve_location', return_value='Yersin · Nha Trang'), \
                patch('autopptx2.effects.location_stamp_lines', side_effect=spy):
            render_timestamp(blank, '/fake.jpg', self._fx(stamp_address=True, stamp_location=True), allow_net=False)
        self.assertIn(['Yersin', 'Nha Trang'], seen)
        self.assertNotIn(['161-163 Calmette', 'Quận 1', 'Việt Nam'], seen)      # ảnh có nơi chụp thật: không in địa chỉ điểm
        seen.clear()
        with patch('autopptx2.effects.resolve_location', return_value=''), \
                patch('autopptx2.effects.location_stamp_lines', side_effect=spy):
            im = render_timestamp(blank, '/fake.jpg', self._fx(stamp_address=True, stamp_location=True), allow_net=False)
        self.assertIn(['161-163 Calmette', 'Quận 1', 'Việt Nam'], seen)         # ảnh không có GPS: bù bằng địa chỉ điểm
        self.assertNotEqual(im.tobytes(), blank.tobytes())


class TestStampAddressEdited(unittest.TestCase):
    """Người dùng sửa chữ địa chỉ in lên ảnh cho một điểm (StampAddress): in đúng như đã gõ, tối đa 3 dòng."""

    def test_edited_text_replaces_file_address(self):
        from autopptx2.effects import point_address_lines
        from autopptx2.pipeline import TEXT_OVERRIDE_FIELDS, apply_row_overrides
        self.assertIn('StampAddress', TEXT_OVERRIDE_FIELDS)
        rows = {'HCM001': {'Code_RP': 'HCM001', 'Address': 'Tầng trệt, Tòa nhà TTTM Uyên Hưng', 'District': 'Tân Uyên'}}
        apply_row_overrides(rows, {'hcm001': {'StampAddress': 'TTTM Uyên Hưng\nTân Uyên, Bình Dương\n\nDòng 3\nDòng 4'}})
        row = rows['HCM001']
        self.assertEqual(row['Address'], 'Tầng trệt, Tòa nhà TTTM Uyên Hưng')        # ô Address trên slide không đổi
        self.assertEqual(excel_stamp_location(row), 'TTTM Uyên Hưng\nTân Uyên, Bình Dương\nDòng 3')
        fx = dict(DEFAULT_FX, stamp_address=True, **location_fx_fields(row))
        self.assertEqual(point_address_lines(fx), ['TTTM Uyên Hưng', 'Tân Uyên, Bình Dương', 'Dòng 3'])
        row['StampAddress'] = '   '
        self.assertEqual(excel_stamp_location(row).split('\n')[0], 'Tầng trệt, Tòa nhà TTTM Uyên Hưng')


class TestStampCustomPosition(unittest.TestCase):
    """Chữ dấu đặt tuỳ ý (kéo trên web): position = 'custom' + stamp_x / stamp_y theo % khoảng trống trong ảnh."""

    def _center(self, **kw):
        from PIL import ImageChops
        blank = Image.new('RGBA', (800, 600), (40, 40, 40, 255))
        fx = dict(DEFAULT_FX)
        fx.update({'use_timestamp': False, 'stamp_location': False, 'show_gps': False, 'stamp_address': True,
                   'add_background': False, 'location_excel': '1 Lê Lợi'})
        fx.update(kw)
        out = render_timestamp(blank, '/fake.jpg', fx, allow_net=False)
        box = ImageChops.difference(out.convert('RGB'), blank.convert('RGB')).getbbox()
        self.assertIsNotNone(box)
        return (box[0] + box[2]) / 2 / 800, (box[1] + box[3]) / 2 / 600

    def test_custom_xy(self):
        from autopptx2.effects import stamp_custom_xy
        self.assertIsNone(stamp_custom_xy({'position': 'bottom_right', 'stamp_x': 10, 'stamp_y': 10}))
        self.assertEqual(stamp_custom_xy({'position': 'custom', 'stamp_x': 25, 'stamp_y': 150}), (0.25, 1.0))
        self.assertEqual(stamp_custom_xy({'position': 'custom', 'stamp_x': 'x'}), (1.0, 1.0))

    def test_stamp_follows_custom_position(self):
        x, y = self._center(position='custom', stamp_x=0, stamp_y=0)
        self.assertLess(x, 0.25); self.assertLess(y, 0.15)
        x, y = self._center(position='custom', stamp_x=100, stamp_y=100)
        self.assertGreater(x, 0.75); self.assertGreater(y, 0.85)
        x, y = self._center(position='custom', stamp_x=50, stamp_y=50)
        self.assertAlmostEqual(x, 0.5, delta=0.03); self.assertAlmostEqual(y, 0.5, delta=0.03)
        x, y = self._center(position='top_left', stamp_x=100, stamp_y=100)       # chọn góc: bỏ qua stamp_x / stamp_y
        self.assertLess(x, 0.25); self.assertLess(y, 0.15)


class TestNoExifDateBlank(unittest.TestCase):
    """Máy chủ (no_exif_blank): ảnh không có ngày chụp trong EXIF thì ĐỂ TRỐNG ngày giờ, không in giờ của file."""

    def setUp(self):
        import tempfile
        self.dir = tempfile.mkdtemp()
        self.plain = os.path.join(self.dir, 'zalo.jpg')
        Image.new('RGB', (400, 300), (40, 40, 40)).save(self.plain, 'JPEG')
        self.shot = os.path.join(self.dir, 'goc.jpg')
        ex = Image.Exif()
        ex.get_ifd(0x8769)[36867] = '2026:11:29 16:25:01'          # DateTimeOriginal nằm trong Exif IFD
        Image.new('RGB', (400, 300), (40, 40, 40)).save(self.shot, 'JPEG', exif=ex)

    def tearDown(self):
        import shutil
        shutil.rmtree(self.dir, ignore_errors=True)

    def _fx(self, **kw):
        fx = dict(DEFAULT_FX)
        fx.update({'use_timestamp': True, 'stamp_location': False, 'show_gps': False})
        fx.update(kw)
        return fx

    def test_dt_from(self):
        import datetime
        from autopptx2.effects import _dt_from
        self.assertIsNone(_dt_from(self.plain, self._fx(no_exif_blank=True)))
        self.assertIsNone(_dt_from(self.plain, self._fx(no_exif_blank=True, use_exif=False)))
        want = datetime.datetime(2026, 11, 29, 16, 25, 1)
        self.assertEqual(_dt_from(self.shot, self._fx(no_exif_blank=True)), want)
        self.assertEqual(_dt_from(self.shot, self._fx(no_exif_blank=True, use_exif=False)), want)   # luôn theo EXIF
        self.assertIsNotNone(_dt_from(self.plain, self._fx()))        # app máy tính: giờ file trên máy vẫn dùng được

    def test_stamp_left_blank(self):
        blank = Image.new('RGBA', (400, 300), (40, 40, 40, 255))
        out = render_timestamp(blank, self.plain, self._fx(no_exif_blank=True), allow_net=False)
        self.assertEqual(out.tobytes(), blank.tobytes())                               # không EXIF: không in gì
        out = render_timestamp(blank, self.shot, self._fx(no_exif_blank=True), allow_net=False)
        self.assertNotEqual(out.tobytes(), blank.tobytes())                            # có EXIF: in ngày giờ chụp
        out = render_timestamp(blank, self.plain, self._fx(no_exif_blank=True, stamp_address=True,
                                                           location_excel='1 Lê Lợi\nQuận 1'), allow_net=False)
        self.assertNotEqual(out.tobytes(), blank.tobytes())                            # dấu khác vẫn in bình thường

    def test_report_counts_photos_without_date(self):
        from types import SimpleNamespace
        from autopptx2.exporter import no_exif_date_report
        groups = {'A01': [self.plain, self.shot], 'B02': [self.shot], 'C03': [self.plain]}
        job = SimpleNamespace(fx=self._fx(no_exif_blank=True))
        self.assertEqual(no_exif_date_report(job, groups), {'photos': 2, 'codes': ['A01', 'C03']})
        self.assertEqual(no_exif_date_report(SimpleNamespace(fx=self._fx()), groups), {})
        self.assertEqual(no_exif_date_report(SimpleNamespace(fx=self._fx(no_exif_blank=True, use_timestamp=False)),
                                             groups), {})


if __name__ == '__main__':
    unittest.main()

