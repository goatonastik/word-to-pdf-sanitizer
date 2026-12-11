import json
from pathlib import Path
import sys
import tempfile
import unittest

from reportlab.pdfgen.canvas import Canvas

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import convert as core
import recovery


def make_pdf(path, text, pagesize=(612, 792), *, mark=False):
    canvas = Canvas(str(path), pagesize=pagesize)
    canvas.drawString(70, 690, text)
    if mark:
        canvas.line(75, 400, 100, 400)
    canvas.save()


class RecoveryTests(unittest.TestCase):
    def test_raster_keeps_visuals_and_removes_text_at_selectable_resolutions(self):
        with tempfile.TemporaryDirectory() as work:
            folder = Path(work)
            reference = folder / 'Reference.pdf'
            make_pdf(reference, 'Generated test')
            for dpi in (144, 300, 600):
                with self.subTest(dpi=dpi):
                    raster = folder / f'Raster-{dpi}.pdf'
                    recovery.rasterize(reference, raster, dpi)
                    core.compare_reference(reference, raster, image_only=True, dpi=dpi)
                    with self.assertRaisesRegex(ValueError, 'Text changed'):
                        core.compare_reference(reference, raster, dpi=dpi)

    def test_save_refuses_mismatch_or_changed_candidate_and_keeps_original(self):
        with tempfile.TemporaryDirectory() as work:
            folder = Path(work) / 'Workspace'
            folder.mkdir()
            original = folder.parent / 'Original.docx'
            original.write_bytes(b'unchanged original')
            reference, candidate = folder / 'Word reference.pdf', folder / 'Candidate.pdf'
            make_pdf(reference, 'Reference')
            make_pdf(candidate, 'Different')
            receipt = dict(source=str(original), source_hash=core.digest(original),
                           reference_hash=core.digest(reference), candidate_hash=core.digest(candidate),
                           method='force', dpi=300)
            (folder / 'candidate.json').write_text(json.dumps(receipt))
            output = folder.parent / 'Recovered.pdf'
            with self.assertRaisesRegex(ValueError, 'Text changed'):
                recovery.check_candidate(original, folder, output)
            self.assertFalse(output.exists())
            make_pdf(candidate, 'Reference', mark=True)
            receipt['candidate_hash'] = core.digest(candidate)
            (folder / 'candidate.json').write_text(json.dumps(receipt))
            with self.assertRaisesRegex(ValueError, 'Changed pixel bounds'):
                recovery.check_candidate(original, folder, output)
            self.assertFalse(output.exists())
            candidate.write_bytes(reference.read_bytes())
            with self.assertRaisesRegex(ValueError, 'changed'):
                recovery.check_candidate(original, folder, output)
            receipt['candidate_hash'] = core.digest(candidate)
            (folder / 'candidate.json').write_text(json.dumps(receipt))
            recovery.check_candidate(original, folder, output)
            self.assertEqual(output.read_bytes(), candidate.read_bytes())
            self.assertEqual(original.read_bytes(), b'unchanged original')
            with self.assertRaises(FileExistsError):
                recovery.check_candidate(original, folder, output)


if __name__ == '__main__':
    unittest.main()
