"""Generate private recovery candidates and save only verified output."""
import json
from contextlib import closing
from math import ceil
from pathlib import Path
import re
from tempfile import TemporaryDirectory, gettempdir

import convert as core
from fieldcache import freeze_saved_fields
from fileops import copy_hashed, copy_verified
from pipeline import DEFAULTS, WordDocumentError, WordSession, atomic_json, concise_error, read_settings, working_copy_path

METHODS = {'force': 'Word reference PDF', 'raster': 'Image-only PDF'}
DPI_CHOICES = (144, 300, 600)


def recovery_workspace(folder):
    temporary = Path(gettempdir()).resolve()
    if (folder.parent.resolve() != temporary or not re.fullmatch(r'wordpdf-recovery-[a-f0-9]{32}', folder.name)
            or not folder.is_dir() or core.is_link(folder)):
        raise ValueError('Conversion recovery requires its own temporary workspace.')
    return folder


def retained_document(document, root):
    root = root.resolve(strict=True)
    source = document.absolute()
    if (source.resolve(strict=True) != source or not core.inside(source, root)
            or source.suffix.lower() not in core.EXTENSIONS or core.is_link(source)
            or not source.is_file()):
        raise ValueError('Select the retained Word original inside the current Starting folder.')
    return source


def rasterize(reference, output, dpi):
    """Embed lossless, full-page bitmaps without a text layer."""
    pdfium = core.pdfium
    reader = core.PdfReader(reference, strict=True)
    if reader.is_encrypted or not reader.pages or reader.trailer['/Root'].get('/Perms'):
        raise ValueError('Image recovery requires an unrestricted, unencrypted Word PDF.')
    with pdfium.PdfDocument(str(reference)) as source, pdfium.PdfDocument.new() as target:
        for index in range(len(source)):
            with closing(source[index]) as original:
                width, height = original.get_size()
                check_page_size(width, height, dpi, index+1)
                with closing(original.render(scale=dpi/72)) as bitmap, closing(target.new_page(width, height)) as page:
                    image = pdfium.PdfImage.new(target)
                    image.set_bitmap(bitmap)
                    image.set_matrix(pdfium.PdfMatrix(width, 0, 0, height, 0, 0))
                    page.insert_obj(image)
                    page.gen_content()
        with output.open('xb') as stream:
            target.save(stream)


def check_page_size(width, height, dpi, page):
    if width <= 0 or height <= 0 or ceil(width*dpi/72)*ceil(height*dpi/72) > 60_000_000:
        raise ValueError(f'Page {page} exceeds the recovery limit at {dpi} DPI. Try a lower resolution.')


def make_candidate(source, settings_path, folder, method, dpi):
    if method not in METHODS or dpi not in DPI_CHOICES:
        raise ValueError('Choose a supported recovery method and resolution.')
    candidate = folder / 'Candidate.pdf'
    reference = folder / 'Word reference.pdf'
    receipt = folder / 'candidate.json'
    for path in (receipt, candidate, reference):
        path.unlink(missing_ok=True)
    with TemporaryDirectory(prefix='word-pdf-recovery-') as temp:
        workspace = Path(temp)
        working = working_copy_path(workspace, source)
        working.parent.mkdir(exist_ok=True)
        source_hash = copy_hashed(source, working)
        freeze_saved_fields(working)
        config = dict(DEFAULTS, **read_settings(settings_path))
        # Recovery always strips properties, tags, links and PDF metadata.
        config.update(wordStartupMode='normal', excludeProperties=True, excludeTags=True,
                      stripMetadata=True, removeLinks=True)
        config.pop('_wordDebug', None)
        settings = workspace / 'settings.json'
        atomic_json(settings, config)
        raw = workspace / 'recovery.pdf'
        worker = WordSession(workspace, settings, 90)
        try:
            worker.export(working, raw, lambda: None, source.name, reference_only=True)
        except WordDocumentError as error:
            stage = error.audit.get('wordStage') or 'Word reference export'
            code = error.audit.get('wordHResult')
            retry = error.audit.get('wordOpenRetry')
            detail = f'{stage}: {concise_error("WordDocumentError: " + str(error))}'
            if code and code != '80131501':
                detail += f' (0x{code})'
            if retry and retry['outcome']=='Skipped':
                detail += '\n'+retry['reason']
            elif retry:
                detail += f"\nRetry also failed. Temporary paths were {retry['firstCharacters']} and {retry['retryCharacters']} characters."
            if stage == 'Opening temporary document':
                detail += '\nWord could not create a reference for Force Convert or Rasterize.'
            raise ValueError(detail) from error
        finally:
            worker.close()
        baseline = Path(str(raw) + '.baseline.pdf')
        if method == 'raster':
            rasterize(baseline, raw, dpi)
        else:
            raw = baseline
        old_cleanup = core.STRIP_METADATA, core.REMOVE_LINKS
        try:
            core.STRIP_METADATA = core.REMOVE_LINKS = True
            pages = core.clean_and_check(raw, candidate)
        finally:
            core.STRIP_METADATA, core.REMOVE_LINKS = old_cleanup
        copy_verified(baseline, reference, core.digest(baseline))
    if core.digest(source) != source_hash:
        raise ValueError('The Word original changed during recovery. Make a new candidate.')
    atomic_json(receipt, dict(source=str(source), source_hash=source_hash, method=method, dpi=dpi,
                             reference_hash=core.digest(reference), candidate_hash=core.digest(candidate)))
    return dict(candidate=str(candidate), message=f'{METHODS[method]} candidate created ({pages} pages). Check it against the Word reference.')


def check_candidate(source, folder, output=None):
    receipt = json.loads((folder / 'candidate.json').read_text(encoding='utf-8'))
    candidate = folder / 'Candidate.pdf'
    reference = folder / 'Word reference.pdf'
    if (receipt['source'] != str(source) or core.digest(source) != receipt['source_hash']
            or core.digest(candidate) != receipt['candidate_hash']
            or core.digest(reference) != receipt['reference_hash']):
        raise ValueError('The source or recovery files changed. Make a new candidate.')
    if receipt['method'] not in METHODS or receipt['dpi'] not in DPI_CHOICES:
        raise ValueError('The recovery receipt has an unsupported method or resolution.')
    image_only = receipt['method'] == 'raster'
    dpi = receipt['dpi']
    with core.pdfium.PdfDocument(str(reference)) as pdf:
        for index in range(len(pdf)):
            with closing(pdf[index]) as page:
                check_page_size(*page.get_size(), dpi, index+1)
    audit = {}
    try:
        core.compare_reference(reference, candidate, audit, image_only=image_only, dpi=dpi)
    except ValueError as error:
        difference = audit.get('appearance_difference')
        if difference:
            raise ValueError(f'{error} Changed pixel bounds (left, top, right, bottom): {difference["changed_bounds"]} at {dpi} DPI.') from error
        raise
    message = f'Every page matches the Word reference pixel for pixel at {dpi} DPI. '
    message += 'Image-only PDF with no selectable text.' if image_only else 'Page text also matches.'
    if output is not None:
        if output.suffix.lower() != '.pdf':
            raise ValueError('Choose a .pdf output filename.')
        resolved_output = output.resolve()
        try:
            is_link = core.is_link(output)
        except FileNotFoundError:
            is_link = False
        if resolved_output == source.resolve() or is_link:
            raise ValueError('Choose a new PDF path that does not point to an existing file.')
        if core.inside(resolved_output, folder.resolve()):
            raise ValueError('Choose a save location outside the temporary recovery folder.')
        copy_verified(candidate, output, receipt['candidate_hash'])
        message += f'\nSaved: {output}\nWord original retained.'
    return dict(message=message)
