"""Exercise verified package selection and recovery from a failed replacement."""
from contextlib import nullcontext
import hashlib
import io
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch
import zipfile

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import updater


def package(version='8.0.1', extra=()):
    stream = io.BytesIO()
    with zipfile.ZipFile(stream, 'w') as archive:
        for name in sorted(updater.FILES) + list(extra):
            archive.writestr(name, version if name == 'VERSION.txt' else 'New ' + name)
    data = stream.getvalue()
    return data, hashlib.sha256(data).hexdigest()


class UpdateTests(unittest.TestCase):
    def test_github_preferred_and_bad_github_falls_back(self):
        data, checksum = package()
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            payload = root / 'payload'
            payload.mkdir()
            with patch.object(updater, 'github_release', return_value=('8.0.1', data, checksum)), \
                 patch.object(updater, 'onedrive_releases') as fallback:
                self.assertEqual(updater.stage_release((8, 0, 0), payload), ('8.0.1', 'GitHub'))
                fallback.assert_not_called()
            local = root / 'Word-to-PDF-Sanitizer-v8.0.1.zip'
            local.write_bytes(data)
            local.with_suffix('.zip.sha256').write_text(checksum, encoding='ascii')
            with patch.object(updater, 'github_release', return_value=('8.0.1', data, 'bad')), \
                 patch.object(updater, 'onedrive_releases', return_value=[local]):
                self.assertEqual(updater.stage_release((8, 0, 0), payload), ('8.0.1', 'OneDrive'))

    def test_rejects_unsafe_and_mismatched_packages_before_writing(self):
        with tempfile.TemporaryDirectory() as folder:
            payload = Path(folder)
            for member in ('../escape.py', 'preferences.json', 'Logs/example.py', 'interface.ps1', 'CON.py'):
                with self.subTest(member=member), self.assertRaises(ValueError):
                    updater.unpack_release(payload, '8.0.1', *package(extra=[member]))
            with self.assertRaises(ValueError):
                updater.unpack_release(payload, '8.0.2', *package())
            self.assertEqual(list(payload.iterdir()), [])

    def test_failed_start_restores_old_files_and_removes_new_scripts(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            payload = root / 'payload'
            payload.mkdir()
            updater.unpack_release(payload, '8.0.1', *package(extra=['NewWorker.py']))
            for name in updater.FILES | {'preferences.json', 'unrelated.txt'}:
                (root / name).write_text('Old ' + name)
            (root / 'Logs').mkdir()
            (root / 'Logs' / 'report.xlsx').write_bytes(b'existing report')
            with patch.object(updater, 'app_lock', side_effect=lambda _: nullcontext()), \
                 patch.object(updater, 'launch', side_effect=OSError('Startup failed')):
                with self.assertRaisesRegex(OSError, 'Startup failed'):
                    updater.install(root, payload, root / 'started', '8.0.1')
            self.assertFalse((root / 'NewWorker.py').exists())
            for name in updater.FILES | {'preferences.json', 'unrelated.txt'}:
                self.assertEqual((root / name).read_text(), 'Old ' + name)
            self.assertEqual((root / 'Logs' / 'report.xlsx').read_bytes(), b'existing report')


if __name__ == '__main__':
    unittest.main()
