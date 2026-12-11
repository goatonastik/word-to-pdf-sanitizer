"""Regression tests for the exact-name folder cleanup rule."""
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import convert as core
import delete_folders
import pipeline
from reports import report_rows


class Tests(unittest.TestCase):
    def test_scan_is_case_sensitive_and_only_plans_outermost_matches(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp) / 'DELETE'
            for name in ('First/DELETE/Inner/DELETE', 'Second/delete', 'Third/DELETE-old'):
                folder = root / name
                folder.mkdir(parents=True)
                (folder / 'Letter.docx').write_bytes(b'fixture')
            normal = set(core.documents(root))
            audit = {}
            remaining = set(core.documents(root, audit, find_delete_folders=True))
            self.assertEqual(len(normal), 3)
            self.assertEqual(len(remaining), 2)
            self.assertEqual([Path(row['path']) for row in audit['deleteFolders']], [root/'First'/'DELETE'])
            self.assertTrue(root.is_dir())

    def test_preview_is_read_only_and_failed_recycle_is_reported(self):
        with tempfile.TemporaryDirectory() as temp:
            base = Path(temp).resolve()
            root, archive, app = base/'Starting', base/'Originals', base/'App'
            app.mkdir()
            marked = root/'Nested'/'DELETE'
            marked.mkdir(parents=True)
            (marked/'Letter.docx').write_bytes(b'fixture')
            with patch.object(core, 'HERE', app), patch.object(core, 'SETTINGS_FILE', None), \
                 patch.object(core, 'DEBUG_OVERRIDE', False), patch.object(core, 'REVIEW_ROOT', None), \
                 patch.object(core, 'ONLY_DOCUMENT', None, create=True), \
                 patch.object(delete_folders, 'recycle_folder', side_effect=OSError('Test recycle failure')) as recycle:
                pipeline.batch(root, archive, preview=True)
                recycle.assert_not_called()
                preview = list(report_rows(core.PROGRESS['scanReport']))
                self.assertIn('Would move to Recycle Bin', [row['DELETE folder action'] for row in preview])
                pipeline.batch(root, archive)
                recycle.assert_called_once()
                self.assertEqual(recycle.call_args.args[1], marked)
                self.assertTrue(core.PROGRESS['queueErrors'])
                self.assertEqual(core.PROGRESS['total'], 0)
                self.assertIn('Retained: Test recycle failure',
                              [row['DELETE folder action'] for row in report_rows(core.PROGRESS['scanReport'])])
            self.assertTrue((marked/'Letter.docx').is_file())

    def test_revalidation_rejects_a_replaced_folder(self):
        with tempfile.TemporaryDirectory() as temp:
            base = Path(temp).resolve()
            root, program = base/'Starting', base/'Program'
            folder = root/'DELETE'
            folder.mkdir(parents=True)
            before = folder.stat()
            folder.rename(root/'Original')
            folder.mkdir()
            with self.assertRaisesRegex(ValueError, 'changed since the scan'):
                delete_folders.validate_delete_folder(root, folder, (before.st_dev,before.st_ino), program)


if __name__ == '__main__':
    unittest.main()
