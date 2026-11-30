"""Avatar: khớp đúng Code_RP, gần giống (difflib 0.87), không lấy ảnh đầu thư mục."""
import os
import sys
import tempfile
import unittest

from PIL import Image

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

from autopptx2.datasource import AvatarIndex


def _touch_jpg(folder, name):
    path = os.path.join(folder, name)
    Image.new('RGB', (8, 8), (10, 20, 30)).save(path, 'JPEG')
    return path


class AvatarIndexTests(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.folder = self._tmp.name
        self.idx = AvatarIndex()

    def tearDown(self):
        self._tmp.cleanup()

    def test_exact_match(self):
        want = _touch_jpg(self.folder, 'HLHOANGDIEU2FC.jpg')
        _touch_jpg(self.folder, 'HLVINCOMLEVANVIET.jpg')
        self.idx.set_folder(self.folder)
        self.assertEqual(self.idx.find('HLHOANGDIEU2FC'), want)
        self.assertEqual(self.idx.find('hlhoangdieu2fc'), want)

    def test_suffix_ava_and_a(self):
        want = _touch_jpg(self.folder, 'KFCVOVANNGAN_Ava.jpg')
        self.idx.set_folder(self.folder)
        self.assertEqual(self.idx.find('KFCVOVANNGAN'), want)
        aa = _touch_jpg(self.folder, 'LOTTERIALEVANVIETAA.jpg')
        self.idx.set_folder(self.folder)
        self.assertEqual(self.idx.find('LOTTERIALEVANVIET'), aa)

    def test_alnum_normalize(self):
        want = _touch_jpg(self.folder, 'HL-VINCOM-LE-VAN-VIET.jpg')
        self.idx.set_folder(self.folder)
        self.assertEqual(self.idx.find('HLVINCOMLEVANVIET'), want)

    def test_block_alias_uses_root_not_neighbor(self):
        root = _touch_jpg(self.folder, 'TOPAZHOME2B.jpg')
        b2 = _touch_jpg(self.folder, 'TOPAZHOME2BBLOCKB2.jpg')
        self.idx.set_folder(self.folder)
        self.assertEqual(self.idx.find('TOPAZHOME2BBLOCKB1'), root)
        self.assertEqual(self.idx.find('TOPAZHOME2BBLOCKB2'), b2)
        self.assertEqual(self.idx.find('TOPAZHOME2B'), root)

    def test_fuzzy_neighbor_block(self):
        """Thiếu B1, chỉ có B2 → dùng ảnh B2 (cutoff 0.87)."""
        b2 = _touch_jpg(self.folder, 'TOPAZHOME2BBLOCKB2.jpg')
        self.idx.set_folder(self.folder)
        self.assertEqual(self.idx.find('TOPAZHOME2BBLOCKB2'), b2)
        self.assertEqual(self.idx.find('TOPAZHOME2BBLOCKB1'), b2)
        self.assertEqual(self.idx.find('TOPAZHOME2BBLOCKB3'), b2)

    def test_missing_is_none_not_first_file(self):
        first = _touch_jpg(self.folder, 'AAA_FIRST.jpg')
        self.idx.set_folder(self.folder)
        self.assertEqual(self.idx.find('AAA_FIRST'), first)
        self.assertIsNone(self.idx.find('MA_KHONG_CO_AVATAR'))
        self.assertIsNone(self.idx.resolve('MA_KHONG_CO_AVATAR', 'CUNG_KHONG_CO'))
        self.assertFalse(hasattr(self.idx, 'first'))

    def test_code_ending_with_a_keeps_own_file(self):
        own = _touch_jpg(self.folder, 'SUNVIEWRUBYA.jpg')
        self.idx.set_folder(self.folder)
        self.assertEqual(self.idx.find('SUNVIEWRUBYA'), own)

    def test_explicit_alias_table(self):
        dest = _touch_jpg(self.folder, 'HLDANGVANBI.jpg')
        self.idx.set_folder(self.folder)
        self.idx.set_aliases({'HL-DANG-VAN-BI-OLD': 'HLDANGVANBI'})
        self.assertEqual(self.idx.find('HL-DANG-VAN-BI-OLD'), dest)
        self.assertIsNone(self.idx.find('HL-KHONG-CO'))

    def test_resolve_prefers_image_code(self):
        a = _touch_jpg(self.folder, 'CODEA.jpg')
        b = _touch_jpg(self.folder, 'CODEB.jpg')
        self.idx.set_folder(self.folder)
        self.assertEqual(self.idx.resolve('CODEA', 'CODEB'), a)
        self.assertEqual(self.idx.resolve(None, 'CODEB'), b)
        self.assertIsNone(self.idx.resolve('', None))

    def test_fuzzy_never_crosses_brand(self):
        """HL (Highlands) không được lấy ảnh PL (Phúc Long) dù tên giống 90%."""
        _touch_jpg(self.folder, 'PLBAUCATA.jpg')
        _touch_jpg(self.folder, 'HLAEONMAILLHAIPHONGA.jpg')
        self.idx.set_folder(self.folder)
        self.assertIsNone(self.idx.find('HLBAUCAT'))
        self.assertIsNone(self.idx.find('PLAEONMALLHAIPHONG'))

    def test_fuzzy_never_crosses_numbers(self):
        """B5 ≠ B4, CS3 ≠ CS2, N02 ≠ N03: khác số là điểm khác."""
        _touch_jpg(self.folder, 'B4CAUGIAY.jpg')
        _touch_jpg(self.folder, 'DHLUATCS2.jpg')
        _touch_jpg(self.folder, 'N03DICHVONGBLOCK3A.jpg')
        _touch_jpg(self.folder, 'THUYLOIBLOCKCA.jpg')
        self.idx.set_folder(self.folder)
        for code in ('B5CAUGIAY', 'DHLUATCS3', 'N02DICHVONGBLOCKA', 'THUYLOI4BLOCKA'):
            self.assertIsNone(self.idx.find(code), code)

    def test_fuzzy_rejects_other_place_same_chain(self):
        _touch_jpg(self.folder, 'LOTTERIALEQUANGDINHA.jpg')
        _touch_jpg(self.folder, 'LOTTERIAANPHU.jpg')
        _touch_jpg(self.folder, 'KFCPHAMNGOCTHACHHCM.jpg')
        _touch_jpg(self.folder, 'CT2EA.jpg')
        self.idx.set_folder(self.folder)
        for code in ('LOTTERIAQUANGBINH', 'LOTTERIATRANPHU', 'KFCPHAMNGOCTHACHHN', 'CT2A'):
            self.assertIsNone(self.idx.find(code), code)

    def test_fuzzy_keeps_one_letter_typo(self):
        want = _touch_jpg(self.folder, 'CT5AVANKHUE.jpg')
        pos = _touch_jpg(self.folder, 'POSEIDONHOTELA.jpg')
        self.idx.set_folder(self.folder)
        self.assertEqual(self.idx.find('CT5AVANKHE'), want)
        self.assertEqual(self.idx.find('POSEIDENHOTEL'), pos)

    def test_d_stroke_and_accents(self):
        want = _touch_jpg(self.folder, 'HADOPARKVIEWA.jpg')
        self.idx.set_folder(self.folder)
        self.assertEqual(self.idx.find('HAĐOPARKVIEW'), want)

    def test_block_a_avatar_named_aa(self):
        """{Code}A với mã kết thúc bằng A: ANBINHBLOCKA → ANBINHBLOCKAA.jpg, không lấy block B."""
        _touch_jpg(self.folder, 'ANBINHBLOCKBA.JPG')
        own = _touch_jpg(self.folder, 'ANBINHBLOCKAA.JPG')
        self.idx.set_folder(self.folder)
        self.assertEqual(self.idx.find('ANBINHBLOCKA'), own)

    def test_numbered_download_names(self):
        a = _touch_jpg(self.folder, 'HLCALMETTE_15.JPG')
        b = _touch_jpg(self.folder, 'KFCHIEPBINH (1).JPG')
        c = _touch_jpg(self.folder, 'HLAZURAA~1.jpg')
        self.idx.set_folder(self.folder)
        self.assertEqual(self.idx.find('HLCALMETTE'), a)
        self.assertEqual(self.idx.find('KFCHIEPBINH'), b)
        self.assertEqual(self.idx.find('HLAZURA'), c)

    def test_avatar_named_a_beats_numbered_photo(self):
        own = _touch_jpg(self.folder, 'ANTRUNG2A.jpg')
        _touch_jpg(self.folder, 'ANTRUNG2(1).jpg')
        self.idx.set_folder(self.folder)
        self.assertEqual(self.idx.find('ANTRUNG2'), own)

    def test_duplicate_code_picks_same_file_every_time(self):
        os.makedirs(os.path.join(self.folder, '08_DIEM_KHAC'))
        os.makedirs(os.path.join(self.folder, 'PREMIUM BUILDING'))
        exact = _touch_jpg(self.folder, os.path.join('PREMIUM BUILDING', 'THESUNAVENUE.jpg'))
        _touch_jpg(self.folder, os.path.join('08_DIEM_KHAC', 'THESUNAVENUEA.jpg'))
        self.idx.set_folder(self.folder)
        self.assertEqual(self.idx.find('THESUNAVENUE'), exact)

    def test_fuzzy_via_resolve_and_ava_suffix(self):
        want = _touch_jpg(self.folder, 'TOPAZHOME2BBLOCKB2_Ava.jpg')
        self.idx.set_folder(self.folder)
        self.assertEqual(self.idx.resolve('TOPAZHOME2BBLOCKB1'), want)
        self.assertEqual(self.idx.find('TOPAZHOME2BBLOCKB1'), want)


if __name__ == '__main__':
    unittest.main()
