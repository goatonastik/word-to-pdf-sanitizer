"""Move explicitly marked Starting subfolders to the Windows Recycle Bin."""
import ctypes
import os
from pathlib import Path
import stat
import uuid

import convert as core


def validate_delete_folder(root, folder, identity, program_root):
    if folder.name != 'DELETE' or folder == root or not core.inside(folder, root):
        raise ValueError('Path must be a subfolder of Starting named exactly DELETE.')
    resolved = folder.resolve(strict=True)
    if resolved != folder or resolved.name != 'DELETE':
        raise ValueError('The folder or an ancestor is redirected, or the exact name changed.')
    if core.inside(folder, program_root) or core.inside(program_root, folder):
        raise ValueError('The folder overlaps the program directory.')
    info = os.lstat(core.native_path(folder))
    if not info.st_ino or (info.st_dev, info.st_ino) != tuple(identity) or not stat.S_ISDIR(info.st_mode):
        raise ValueError('The folder changed since the scan.')
    for path in (folder, *folder.parents):
        if path == root:
            break
        info = os.lstat(core.native_path(path))
        if stat.S_ISLNK(info.st_mode) or getattr(info, 'st_file_attributes', 0) & 0x400:
            raise ValueError('The folder or an ancestor is a filesystem link or reparse point.')

    def scan_error(error):
        raise error

    for directory, dirs, files in os.walk(core.native_path(folder), followlinks=False, onerror=scan_error):
        for name in dirs + files:
            info = os.lstat(Path(directory)/name)
            if stat.S_ISLNK(info.st_mode) or getattr(info, 'st_file_attributes', 0) & 0x400:
                raise ValueError('The folder contains a filesystem link or reparse point.')
    final = os.lstat(core.native_path(folder))
    if (final.st_dev, final.st_ino) != tuple(identity):
        raise ValueError('The folder changed during the check.')


def recycle_folder(root, folder, identity, program_root):
    """Call the Shell's recycle-only operation with the Recycle Bin destination."""
    if os.name != 'nt':
        raise OSError('Recycle Bin removal requires Windows.')
    validate_delete_folder(root, folder, identity, program_root)
    kernel = ctypes.windll.kernel32
    volume = ctypes.create_unicode_buffer(32768)
    if not kernel.GetVolumePathNameW(ctypes.c_wchar_p(core.native_path(folder)), volume, len(volume)):
        raise OSError('Could not identify the volume that contains this folder.')
    if kernel.GetDriveTypeW(volume) != 3:
        raise OSError('The Recycle Bin is only used on local fixed drives.')

    def guid(value):
        return (ctypes.c_ubyte * 16).from_buffer_copy(uuid.UUID(value).bytes_le)

    def check(result, operation):
        if result < 0:
            raise OSError(f'{operation} failed (0x{result & 0xffffffff:08X}).')

    def method(pointer, slot, result, *types):
        table = ctypes.cast(pointer, ctypes.POINTER(ctypes.POINTER(ctypes.c_void_p)))[0]
        return ctypes.WINFUNCTYPE(result, ctypes.c_void_p, *types)(table[slot])

    ole = ctypes.windll.ole32
    shell = ctypes.windll.shell32
    transfer = ctypes.c_void_p()
    parent = ctypes.c_void_p()
    item = ctypes.c_void_p()
    bin_item = ctypes.c_void_p()
    recycled = ctypes.c_void_p()
    check(ole.CoInitializeEx(None, 2), 'Initialize Windows Shell')
    try:
        shell_item = guid('43826d1e-e718-42ee-bc55-a1e261c37bfe')
        for path, pointer in ((folder.parent, parent), (folder,item)):
            check(shell.SHCreateItemFromParsingName(ctypes.c_wchar_p(str(path)), None,
                    ctypes.byref(shell_item), ctypes.byref(pointer)), 'Open folder in Windows Shell')
        bin_folder = guid('b7534046-3ecb-4c18-be4e-64cd4cb7d6ac')
        check(shell.SHGetKnownFolderItem(ctypes.byref(bin_folder),0,None,ctypes.byref(shell_item),
                                       ctypes.byref(bin_item)), 'Open Recycle Bin')
        handler = guid('d5e346a1-f753-4932-b403-4574800e2498')
        interface = guid('00adb003-bde9-45c6-8e29-d09f9353e108')
        # IShellItem.BindToHandler, then ITransferSource.RecycleItem. There is
        # no RemoveItem / permanent-delete call or fallback in this operation.
        check(method(parent,3,ctypes.c_long,*([ctypes.c_void_p]*4))(parent,None,
              ctypes.byref(handler),ctypes.byref(interface),ctypes.byref(transfer)), 'Open Shell recycle handler')
        last_check = os.lstat(core.native_path(folder))
        if ((last_check.st_dev,last_check.st_ino) != tuple(identity)
                or getattr(last_check,'st_file_attributes',0) & 0x400
                or folder.resolve(strict=True).name != 'DELETE'):
            raise ValueError('The folder changed before Windows could recycle it.')
        check(method(transfer,8,ctypes.c_long,ctypes.c_void_p,ctypes.c_void_p,ctypes.c_uint,ctypes.c_void_p)(
              transfer,item,bin_item,0,ctypes.byref(recycled)), 'Move folder to Recycle Bin')
        if not recycled.value or os.path.lexists(core.native_path(folder)):
            raise OSError('Windows did not complete the Recycle Bin operation.')
    finally:
        for pointer in (recycled, transfer, bin_item, item, parent):
            if pointer.value:
                method(pointer, 2, ctypes.c_ulong)(pointer)
        ole.CoUninitialize()
