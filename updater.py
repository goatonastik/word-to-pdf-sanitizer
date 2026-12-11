"""Stage a verified release, wait for UI shutdown, and replace only program files."""
import argparse
from contextlib import ExitStack, contextmanager
import ctypes
from ctypes import wintypes
import hashlib
import io
import json
import os
from pathlib import Path, PureWindowsPath
import re
import shutil
import ssl
import stat
import subprocess
import tempfile
import time
from urllib.request import Request, urlopen
from urllib.error import URLError
import zipfile

REPO = 'goatonastik/word-to-pdf-sanitizer'
PROJECT = 'Word to PDF Sanitizer'
FILES = frozenset('''
CompiledHelpers.ps1 convert.py debugtrace.py delete_folders.py
Export-Session.ps1 fieldcache.py fileops.py Instructions.txt Interface.ps1
legacyfields.py LogTail.ps1 maintenance.py pipeline.py
process_metrics.py ProcessLauncher.ps1 PropertyInventory.ps1 reports.py fetch_release.ps1
review_manager.py recovery.py RecoveryUI.ps1 runlogs.py updater.py UpdateUI.ps1 VERSION.txt WordExportGuards.ps1
WordSessionSupport.ps1 WordStartup.ps1
'''.split()) | {'Convert Word to PDF.cmd', 'Open Word to PDF.cmd'}
PACKAGE = re.compile(r'Word-to-PDF-Sanitizer-v(\d{1,5}\.\d{1,5}\.\d{1,5})\.zip\Z')
MAX_ZIP = 16 * 1024 * 1024
EXTRA_SCRIPT = re.compile(r'[A-Za-z][A-Za-z0-9_-]{0,60}\.(?:py|ps1)\Z')


class RecoveryRequired(RuntimeError):
    """Program files could not all be restored."""


def version(value):
    if not re.fullmatch(r'\d{1,5}\.\d{1,5}\.\d{1,5}', value):
        raise ValueError('Invalid release version.')
    return tuple(map(int, value.split('.')))


def read_release_url(request, limit, timeout):
    try:
        with urlopen(request, timeout=timeout) as response:
            contents = response.read(limit + 1)
    except URLError as error:
        if os.name != 'nt' or not isinstance(error.reason, ssl.SSLCertVerificationError):
            raise
        # Use Windows' HTTPS trust-chain validation if OpenSSL lacks an issuer.
        # Certificate verification remains enabled in the Windows transport.
        shell = Path(os.environ.get('SystemRoot', r'C:\Windows')) / 'System32/WindowsPowerShell/v1.0/powershell.exe'
        environment = os.environ.copy()
        environment.pop('PSModulePath', None)
        try:
            completed = subprocess.run(
                [str(shell), '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass',
                 '-File', str(Path(__file__).with_name('fetch_release.ps1'))],
                input=json.dumps({'url': request.full_url, 'limit': limit, 'timeout': timeout}).encode('ascii'),
                capture_output=True, timeout=timeout + 5, env=environment,
                creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
        except subprocess.TimeoutExpired as timeout_error:
            raise OSError('Windows HTTPS request timed out.') from timeout_error
        if completed.returncode:
            raise OSError(completed.stderr.decode('utf-8', errors='replace').strip() or 'Windows HTTPS request failed.')
        contents = completed.stdout
    if len(contents) > limit:
        raise ValueError('Release response exceeds its size limit.')
    return contents


def github_release(current):
    request = Request(f'https://api.github.com/repos/{REPO}/releases/latest',
                      headers={'User-Agent': 'WordPdfSanitizer-Updater', 'Accept': 'application/vnd.github+json'})
    release = json.loads(read_release_url(request, 1024 * 1024, 8))
    tag = release['tag_name']
    available = tag.removeprefix('v')
    if release.get('draft') or release.get('prerelease') or version(available) <= current:
        return None
    name = f'Word-to-PDF-Sanitizer-v{available}.zip'
    asset = next((item for item in release['assets'] if item['name'] == name), None)
    url = f'https://github.com/{REPO}/releases/download/{tag}/{name}'
    if not asset or asset['browser_download_url'] != url:
        raise ValueError('GitHub release is missing its versioned ZIP.')
    checksum = asset.get('digest') or ''
    if not re.fullmatch(r'sha256:[0-9a-fA-F]{64}', checksum):
        raise ValueError('GitHub release is missing its SHA-256 checksum.')
    contents = read_release_url(Request(url, headers={'User-Agent': 'WordPdfSanitizer-Updater'}), MAX_ZIP, 12)
    return available, contents, checksum[7:]


def onedrive_releases(current):
    drives = [os.environ.get('OneDriveConsumer'), os.environ.get('OneDrive'),
              os.environ.get('OneDriveCommercial'), str(Path.home() / 'OneDrive')]
    candidates = set()
    for drive in filter(None, drives):
        folder = Path(drive) / 'Codex Releases' / PROJECT
        candidates.update(p for p in folder.glob('Word-to-PDF-Sanitizer-v*.zip')
                          if PACKAGE.fullmatch(p.name) and version(PACKAGE.fullmatch(p.name)[1]) > current)
    for path in sorted(candidates, key=lambda p: (version(PACKAGE.fullmatch(p.name)[1]), str(p)), reverse=True):
        yield path


def unpack_release(payload, release_version, contents, checksum):
    if len(contents) > MAX_ZIP or hashlib.sha256(contents).hexdigest() != checksum.lower():
        raise ValueError('Release ZIP size or SHA-256 checksum is invalid.')
    with zipfile.ZipFile(io.BytesIO(contents)) as archive:
        entries = archive.infolist()
        names = [entry.filename for entry in entries]
        # Updates may add root scripts. Keep data files and subdirectories out
        # of the updater's write set, and reject Windows filename aliases.
        if (len({name.casefold() for name in names}) != len(names) or not FILES.issubset(names)
                or any(name not in FILES and (not EXTRA_SCRIPT.fullmatch(name) or
                       PureWindowsPath(name).is_reserved()) for name in names)):
            raise ValueError('Release ZIP has missing or unexpected files.')
        if any(entry.file_size > MAX_ZIP or stat.S_ISLNK(entry.external_attr >> 16) for entry in entries):
            raise ValueError('Release ZIP has an invalid entry.')
        if sum(entry.file_size for entry in entries) > MAX_ZIP:
            raise ValueError('Unpacked release exceeds its size limit.')
        if archive.read('VERSION.txt').decode('utf-8-sig').strip() != release_version:
            raise ValueError('Release version does not match VERSION.txt.')
        files = {entry.filename: archive.read(entry) for entry in entries}
    for name, data in files.items():
        (payload / name).write_bytes(data)


def stage_release(current, payload):
    failures = []
    try:
        release = github_release(current)
        if release:
            unpack_release(payload, *release)
            return release[0], 'GitHub'
    except (OSError, ValueError, KeyError, TypeError, RuntimeError, zipfile.BadZipFile) as error:
        failures.append(f'GitHub: {error}')
        for file in payload.iterdir():
            file.unlink()
    for path in onedrive_releases(current):
        try:
            checksum = path.with_suffix('.zip.sha256').read_text(encoding='ascii').strip()
            with path.open('rb') as stream:
                contents = stream.read(MAX_ZIP + 1)
            available = PACKAGE.fullmatch(path.name)[1]
            unpack_release(payload, available, contents, checksum)
            return available, 'OneDrive'
        except (OSError, ValueError, RuntimeError, zipfile.BadZipFile) as error:
            failures.append(f'OneDrive: {error}')
            for file in payload.iterdir():
                file.unlink()
    if failures:
        raise RuntimeError('No verified update was available.\n' + '\n'.join(failures[:4]))
    return None


def regular_file(path):
    try:
        info = path.lstat()
    except FileNotFoundError:
        return False
    if not stat.S_ISREG(info.st_mode) or getattr(info, 'st_file_attributes', 0) & 0x400:
        raise ValueError(f'Cannot replace a redirected or non-file destination: {path.name}')
    return True


def replace_file(source, destination):
    for attempt in range(10):
        try:
            os.replace(source, destination)
            return
        except PermissionError:
            if attempt == 9:
                raise
            time.sleep(0.1)


@contextmanager
def replacement(root, payload):
    # Both directories live on the installation volume so each replacement is atomic.
    work = Path(tempfile.mkdtemp(prefix='.wordpdf-update-', dir=root))
    backup = work / 'backup'
    backup.mkdir()
    original = set()
    changed = []
    keep_backup = False
    try:
        ordered = sorted(p.name for p in payload.iterdir() if p.name != 'VERSION.txt') + ['VERSION.txt']
        for name in ordered:
            if regular_file(root / name):
                original.add(name)
                shutil.copy2(root / name, backup / name)
            shutil.copyfile(payload / name, work / name)
        for name in ordered:
            replace_file(work / name, root / name)
            changed.append(name)
        yield
    except BaseException:
        failures = []
        for name in reversed(changed):
            try:
                if name in original:
                    replace_file(backup / name, root / name)
                else:
                    (root / name).unlink()
            except OSError:
                failures.append(name)
        if failures:
            keep_backup = True
            raise RecoveryRequired(f'Rollback needs attention for {", ".join(failures)}. Backup: {backup}')
        raise
    finally:
        if not keep_backup:
            shutil.rmtree(work, ignore_errors=True)


def windows_handle(function, types, *args):
    api = getattr(ctypes.windll.kernel32, function)
    api.argtypes = types
    api.restype = wintypes.HANDLE
    handle = api(*args)
    if not handle:
        raise ctypes.WinError()
    return handle


def wait_handle(handle, milliseconds):
    api = ctypes.windll.kernel32.WaitForSingleObject
    api.argtypes = [wintypes.HANDLE, wintypes.DWORD]
    api.restype = wintypes.DWORD
    return api(handle, milliseconds)


@contextmanager
def app_lock(name):
    handle = windows_handle('CreateMutexW', [ctypes.c_void_p, wintypes.BOOL, wintypes.LPCWSTR],
                            None, False, 'Local\\' + name)
    acquired = False
    try:
        acquired = wait_handle(handle, 0) in (0, 0x80)
        if not acquired:
            raise RuntimeError('Word to PDF Sanitizer is already open. Update cancelled.')
        yield
    finally:
        if acquired:
            ctypes.windll.kernel32.ReleaseMutex(wintypes.HANDLE(handle))
        ctypes.windll.kernel32.CloseHandle(wintypes.HANDLE(handle))


def launch(root, startup_marker=None):
    powershell = Path(os.environ['SystemRoot']) / 'System32/WindowsPowerShell/v1.0/powershell.exe'
    args = [str(powershell), '-NoProfile', '-STA', '-WindowStyle', 'Hidden',
            '-ExecutionPolicy', 'Bypass', '-File', str(root / 'Interface.ps1')]
    if startup_marker:
        args.extend(['-UpdateStartupMarker', str(startup_marker)])
    return subprocess.Popen(args, cwd=root, creationflags=subprocess.CREATE_NO_WINDOW)


def install(root, payload, marker, release_version):
    # Hold the same UI mutex while replacing files. Exit its scope before starting
    # the new UI, which acquires the mutex itself.
    with app_lock('WordPdfUpdate'), ExitStack() as transaction:
        with app_lock('WordPdfConverterUI'):
            transaction.enter_context(replacement(root, payload))
        process = launch(root, marker)
        deadline = time.monotonic() + 75
        while not marker.is_file() and process.poll() is None and time.monotonic() < deadline:
            time.sleep(0.1)
        if not marker.is_file() or marker.read_text(encoding='utf-8') != release_version:
            if process.poll() is None:
                process.kill()
                process.wait()
            raise RuntimeError('The updated window did not open.')


def write_status(work, **value):
    temporary = work / 'status.tmp'
    temporary.write_text(json.dumps(value), encoding='utf-8')
    temporary.replace(work / 'status.json')


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--root', type=Path, required=True)
    parser.add_argument('--work', type=Path, required=True)
    parser.add_argument('--parent', type=int, required=True)
    args = parser.parse_args()
    root, work = args.root.resolve(), args.work.resolve()
    if (work.parent != Path(tempfile.gettempdir()).resolve() or
            not re.fullmatch(r'wordpdf-update-[a-f0-9]{32}', work.name) or
            not work.is_dir() or getattr(work.lstat(), 'st_file_attributes', 0) & 0x400):
        parser.error('The update staging directory must be an app-created temporary folder.')
    committed = False
    parent = None
    try:
        parent = windows_handle('OpenProcess', [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD],
                                0x100000, False, args.parent)
        current = version((root / 'VERSION.txt').read_text(encoding='utf-8-sig').strip())
        payload = work / 'payload'
        payload.mkdir()
        release = stage_release(current, payload)
        if not release:
            write_status(work, state='current')
            return
        write_status(work, state='ready', version=release[0], source=release[1])
        if wait_handle(parent, 180000) != 0 or not (work / 'install').is_file():
            shutil.rmtree(work, ignore_errors=True)
            return
        committed = True
        install(root, payload, work / 'started', release[0])
    except Exception as error:
        if not committed:
            write_status(work, state='error', message=str(error))
            return
        try:
            if not isinstance(error, RecoveryRequired):
                launch(root)
        finally:
            ctypes.windll.user32.MessageBoxW(None, str(error), 'Word to PDF Sanitizer update failed', 0x10)
    finally:
        if parent:
            ctypes.windll.kernel32.CloseHandle(wintypes.HANDLE(parent))
        if committed:
            shutil.rmtree(work, ignore_errors=True)


if __name__ == '__main__':
    main()
