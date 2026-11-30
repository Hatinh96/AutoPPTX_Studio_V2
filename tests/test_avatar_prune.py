"""Đồng bộ avatar: kho máy chủ thay mới → ảnh cũ đã tải về bị xoá, ảnh tự chép giữ lại."""
import os
import tempfile
import unittest

from autopptx2.cloud import CloudClient


def _touch(base, rel):
    p = os.path.join(base, *rel.split('/'))
    os.makedirs(os.path.dirname(p), exist_ok=True)
    open(p, 'wb').close()
    return p


class AvatarPruneTests(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.cache = self._tmp.name

    def tearDown(self):
        self._tmp.cleanup()

    def test_removes_files_server_dropped(self):
        old = _touch(self.cache, 'Building/OLD.jpg')
        keep = _touch(self.cache, '07_BUILDING/NEW.jpg')
        manual = _touch(self.cache, 'tu-chep/MANUAL.jpg')
        meta = {'Building/OLD.jpg': 'a' * 64, '07_BUILDING/NEW.jpg': 'b' * 64}
        n = CloudClient._prune_removed_avatars(
            self.cache, [{'path': '07_BUILDING/NEW.jpg', 'sha': 'b' * 64}], meta)
        self.assertEqual(n, 1)
        self.assertFalse(os.path.exists(old))
        self.assertFalse(os.path.isdir(os.path.join(self.cache, 'Building')))
        self.assertTrue(os.path.exists(keep))
        self.assertTrue(os.path.exists(manual))
        self.assertEqual(list(meta), ['07_BUILDING/NEW.jpg'])
        self.assertTrue(os.path.isdir(self.cache))

    def test_empty_manifest_deletes_nothing(self):
        old = _touch(self.cache, 'Building/OLD.jpg')
        meta = {'Building/OLD.jpg': 'a' * 64}
        self.assertEqual(CloudClient._prune_removed_avatars(self.cache, [], meta), 0)
        self.assertTrue(os.path.exists(old))


if __name__ == '__main__':
    unittest.main()
