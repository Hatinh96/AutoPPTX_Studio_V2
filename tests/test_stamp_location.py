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
    """In ĐỊA CHỈ ĐIỂM theo FILE TỔNG lên ảnh: có nhãn rõ, không thay cho nơi chụp thật theo GPS."""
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
                         ['Địa chỉ điểm: 161-163 Calmette', 'Quận 1'])           # có nhãn, bỏ dòng «Việt Nam»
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


if __name__ == '__main__':
    unittest.main()

