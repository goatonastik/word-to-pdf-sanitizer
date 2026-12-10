# Word to PDF Sanitizer

A Windows desktop application that exports Word documents to PDF, removes selected
metadata, verifies text and rendered appearance, and archives unchanged originals.

## Requirements

- Windows desktop with Microsoft Word installed and activated.
- Windows PowerShell with WPF support.
- The Codex bundled Python runtime at
  `%USERPROFILE%\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe`.
- Python packages: pypdf, pypdfium2, Pillow and lxml. NumPy accelerates bitmap
  comparison when available; Pillow provides the fallback. Test fixtures also use
  python-docx, reportlab and openpyxl.

This release's launchers currently expect that bundled runtime. A standalone Python
installer or executable is not included.

## Run

Extract the release ZIP and double-click `Open Word to PDF.cmd`. Select Starting
and Originals directories, preview the file list, then convert. Read
`Instructions.txt` before processing documents. Word may remain open; the app uses
a separate owned instance. Avoid opening or editing the selected source files.

## Features

- Recursive .doc/.docx/.docm conversion with persistent Word direct PDF export.
- Configurable comment, tracked-change, hidden-text, property, link and tag policies.
- PDF sanitation, structural checks, all-page text and pixel comparisons.
- Checksum-verified originals, restoration records and protected failure handling.
- Parallel PDF verification and background source staging.
- Excel queue reports, diagnostics and detailed Accept/Revert/Undo review.
- Existing-Word Continue/Cancel notice with a remembered warning preference.
- Always-on process ownership, Word-option and macro-protection checks before
  document opening and PDF output. Failed checks withhold the PDF.

Verification does not guarantee the absence of every possible form of sensitive
information. Visible document contents remain the user's responsibility; image
payload metadata is not inspected. Accessibility-tag removal reduces screen-reader
support. See the complete instructions for limitations and option tradeoffs.

## Validation

Version 1.10.0 passed 73 automated tests, interface checks, guard fault-injection
tests, and live coexistence/recovery tests with an existing unsaved Word document.
Earlier matched full-queue tests converted 16 documents with equivalent text/pixels,
archive checksums and review outcomes. Performance varies by workload and hardware.

Run `python -m unittest discover -s Tests -p "test_*.py"` with the required test
dependencies. Word integration tests require Word and an interactive Windows desktop.

## Public package contents

Source, launchers, instructions and tests only. User preferences, logs, caches,
conversion reports, restoration records and client documents are excluded.

## Updates

Starting with v1.13.0, click **Update** while the app is idle. It checks GitHub Releases first and then the synced OneDrive Codex Releases folder. It verifies the package checksum, closes the old window, and opens the updated app automatically.

### 1.13.1 update confirmation

A successful no-update check shows an owned "You are up to date" OK popup. The HTTPS reader uses Windows certificate validation if Python cannot build the issuer chain, preserving validation, HTTPS-only redirects, size/time limits, and the verified OneDrive fallback. Settings and documents are excluded from the release ZIP. Focused state, transport, checksum and rollback checks passed; native desktop visual checks were blocked in the test environment.
