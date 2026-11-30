"""Bộ nhớ đệm khớp mã / avatar phải cho kết quả y như tính lại từ đầu."""
import os
import tempfile
import unittest

from autopptx2.datasource import AvatarIndex, match_row


def _rows(*codes):
    return {c: {'Code_RP': c, 'Name': c.title(), '_SiteStatus': 'on'} for c in codes}


class TestMatchRowCache(unittest.TestCase):
    def test_repeat_calls_same_result(self):
        by_code = _rows('HLVINCOMBATRIEU', 'HLNGUYENTRAI', 'PLHOANGDIEU')
        first = match_row('HLVINCOMBATRIE', by_code)
        for _ in range(3):
            self.assertEqual(match_row('HLVINCOMBATRIE', by_code), first)
        self.assertEqual(first[2], 'fuzzy')
        self.assertEqual(first[1], 'HLVINCOMBATRIEU')

    def test_new_row_invalidates_cached_miss(self):
        by_code = _rows('HLNGUYENTRAI')
        self.assertEqual(match_row('PLHOANGDIEX', by_code)[2], 'none')
        by_code['PLHOANGDIEU'] = {'Code_RP': 'PLHOANGDIEU', '_SiteStatus': 'on'}
        row, code, kind = match_row('PLHOANGDIEX', by_code)
        self.assertEqual((code, kind), ('PLHOANGDIEU', 'fuzzy'))

    def test_separate_tables_do_not_leak(self):
        a = _rows('HLVINCOMBATRIEU')
        b = _rows('PLHOANGDIEU')
        self.assertEqual(match_row('HLVINCOMBATRIE', a)[1], 'HLVINCOMBATRIEU')
        self.assertEqual(match_row('HLVINCOMBATRIE', b)[2], 'none')

    def test_tower_photo_code_maps_to_building_code(self):
        """List Premium chỉ có mã toà; ảnh đặt theo tháp/block/zone vẫn ra đúng toà."""
        by_code = _rows('HANHOMESBLUESTAR', 'ECOHOME1', 'VINHOMEBASONAQUA2', 'DAQUABLOCKA')
        for photo, want in (('HANHOMESBLUESTARBLOCKT1A', 'HANHOMESBLUESTAR'),
                            ('ECOHOME1BLOCKE2', 'ECOHOME1'),
                            ('VINHOMEBASONAQUA2ZONEA', 'VINHOMEBASONAQUA2'),
                            ('DAQUABLOCKA', 'DAQUABLOCKA')):
            row, code, kind = match_row(photo, by_code)
            self.assertEqual((code, kind), (want, 'exact'), photo)
        # toà đã OFF thì không ghép theo tháp
        by_code['ECOHOME1']['_SiteStatus'] = 'off'
        self.assertNotEqual(match_row('ECOHOME1BLOCKE3', by_code)[1], 'ECOHOME1')

    def test_old_premium_tower_codes_map_to_building(self):
        by_code = {c: {'Code_RP': c, 'Channel': 'Building Premium', '_SiteStatus': 'on'}
                   for c in ('THESUNAVENUE', 'CT7DUONGNOI')}
        by_code['B5CAUGIAY'] = {'Code_RP': 'B5CAUGIAY', 'Channel': 'Building', '_SiteStatus': 'on'}
        self.assertEqual(match_row('THESUNAVENUESO3', by_code)[1:], ('THESUNAVENUE', 'exact'))
        self.assertEqual(match_row('CT7DUONGNOIA', by_code)[1:], ('CT7DUONGNOI', 'exact'))
        # chỉ áp cho Premium, và phần đuôi phải ngắn
        self.assertNotEqual(match_row('B5CAUGIAYPLAZA', by_code)[1], 'B5CAUGIAY')
        self.assertEqual(match_row('THESUNAVENUEKHUDOTHIMOI', by_code)[2], 'none')

    def test_fuzzy_row_never_crosses_numbers_or_brand(self):
        by_code = _rows('DHLUATCS3', 'B4CAUGIAY', 'PLBAUCAT', 'CT5AVANKHE')
        for photo in ('DHLUATCS9', 'B5CAUGIAY', 'HLBAUCAT'):
            self.assertEqual(match_row(photo, by_code)[2], 'none', photo)
        self.assertEqual(match_row('CT5AVANKHUE', by_code)[1:], ('CT5AVANKHE', 'fuzzy'))

    def test_none_result_is_fresh_dict(self):
        by_code = _rows('HLNGUYENTRAI')
        r1, _, _ = match_row('ZZZZZZZZ', by_code)
        r1['x'] = 1
        r2, _, _ = match_row('ZZZZZZZZ', by_code)
        self.assertEqual(r2, {})


class TestAvatarMemo(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        for name in ('HLNGUYENTRAIA.jpg', 'PLHOANGDIEUA.jpg'):
            with open(os.path.join(self.tmp.name, name), 'wb') as f:
                f.write(b'x')
        self.idx = AvatarIndex()
        self.idx.set_folder(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def test_fuzzy_result_stable(self):
        p = self.idx.find('PLHOANGDIEX')
        self.assertTrue(p and p.endswith('PLHOANGDIEUA.jpg'))
        self.assertEqual(self.idx.find('PLHOANGDIEX'), p)

    def test_set_folder_resets_memo(self):
        self.assertIsNone(self.idx.find('BRANDNEWSTORE'))
        with open(os.path.join(self.tmp.name, 'BRANDNEWSTORE.jpg'), 'wb') as f:
            f.write(b'x')
        self.idx.set_folder(self.tmp.name)
        self.assertTrue(self.idx.find('BRANDNEWSTORE'))

    def test_set_aliases_resets_memo(self):
        self.assertIsNone(self.idx.find('OLDCODE'))
        self.idx.set_aliases({'OLDCODE': 'HLNGUYENTRAI'})
        self.assertTrue(self.idx.find('OLDCODE').endswith('HLNGUYENTRAIA.jpg'))


if __name__ == '__main__':
    unittest.main()
