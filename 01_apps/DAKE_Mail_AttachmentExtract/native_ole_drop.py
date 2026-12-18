from __future__ import annotations

import ctypes
import queue
import struct
import tempfile
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

import pythoncom
import win32api
import win32clipboard
import win32con
import win32com.server.util
from win32com import storagecon
from win32com.shell import shellcon


FILE_GROUP_DESCRIPTOR_W = win32clipboard.RegisterClipboardFormat("FileGroupDescriptorW")
FILE_CONTENTS = win32clipboard.RegisterClipboardFormat("FileContents")
CONTENT_TYMEDS = (
    pythoncom.TYMED_HGLOBAL,
    pythoncom.TYMED_ISTREAM,
    pythoncom.TYMED_ISTORAGE,
)
CONTENT_TYMED_MASK = (
    pythoncom.TYMED_HGLOBAL
    | pythoncom.TYMED_ISTREAM
    | pythoncom.TYMED_ISTORAGE
)
STREAM_CHUNK_SIZE = 1024 * 1024
MAX_DESCRIPTOR_COUNT = 1000


@dataclass(frozen=True)
class OleDropPayload:
    paths: list[str]
    cleanup: object | None = None
    errors: tuple[str, ...] = ()


class _GUID(ctypes.Structure):
    _pack_ = 4
    _fields_ = [
        ("Data1", ctypes.c_uint32),
        ("Data2", ctypes.c_uint16),
        ("Data3", ctypes.c_uint16),
        ("Data4", ctypes.c_ubyte * 8),
    ]


class _SIZEL(ctypes.Structure):
    _pack_ = 4
    _fields_ = [("cx", ctypes.c_int32), ("cy", ctypes.c_int32)]


class _POINTL(ctypes.Structure):
    _pack_ = 4
    _fields_ = [("x", ctypes.c_int32), ("y", ctypes.c_int32)]


class _FILETIME(ctypes.Structure):
    _pack_ = 4
    _fields_ = [("dwLowDateTime", ctypes.c_uint32), ("dwHighDateTime", ctypes.c_uint32)]


class _FILEDESCRIPTORW(ctypes.Structure):
    _pack_ = 4
    _fields_ = [
        ("dwFlags", ctypes.c_uint32),
        ("clsid", _GUID),
        ("sizel", _SIZEL),
        ("pointl", _POINTL),
        ("dwFileAttributes", ctypes.c_uint32),
        ("ftCreationTime", _FILETIME),
        ("ftLastAccessTime", _FILETIME),
        ("ftLastWriteTime", _FILETIME),
        ("nFileSizeHigh", ctypes.c_uint32),
        ("nFileSizeLow", ctypes.c_uint32),
        ("cFileName", ctypes.c_wchar * 260),
    ]


def _formatetc(format_id: int, index: int, tymed: int) -> tuple[int, None, int, int, int]:
    return (format_id, None, pythoncom.DVASPECT_CONTENT, index, tymed)


def _extract_hdrop_paths(data_object: object) -> list[str]:
    medium = data_object.GetData(
        _formatetc(win32con.CF_HDROP, -1, pythoncom.TYMED_HGLOBAL)
    )
    if medium.tymed != pythoncom.TYMED_HGLOBAL:
        raise RuntimeError("CF_HDROP did not return TYMED_HGLOBAL")
    handle = medium.data_handle
    count = int(win32api.DragQueryFile(handle))
    return [str(win32api.DragQueryFile(handle, index)) for index in range(count)]


def _parse_file_group_descriptor_w(blob: bytes) -> list[str]:
    if len(blob) < 4:
        raise ValueError("FileGroupDescriptorW is truncated")
    count = struct.unpack_from("<I", blob, 0)[0]
    if count > MAX_DESCRIPTOR_COUNT:
        raise ValueError("FileGroupDescriptorW item count is unreasonable")

    descriptor_size = ctypes.sizeof(_FILEDESCRIPTORW)
    required_size = 4 + count * descriptor_size
    if len(blob) < required_size:
        raise ValueError("FileGroupDescriptorW descriptor array is truncated")

    filenames: list[str] = []
    for index in range(count):
        offset = 4 + index * descriptor_size
        descriptor = _FILEDESCRIPTORW.from_buffer_copy(blob, offset)
        filenames.append(str(descriptor.cFileName).split("\x00", 1)[0])
    return filenames


def _write_storage(
    storage: object,
    destination: Path,
) -> None:
    mode = (
        storagecon.STGM_CREATE
        | storagecon.STGM_READWRITE
        | storagecon.STGM_SHARE_EXCLUSIVE
    )
    target = pythoncom.StgCreateDocfile(str(destination), mode, 0)
    try:
        storage.CopyTo(None, None, target)
        target.Commit(storagecon.STGC_DEFAULT)
    finally:
        target = None


def supports(obj, fmt, index=-1, medium=pythoncom.TYMED_HGLOBAL):
    try:
        obj.QueryGetData(_formatetc(fmt, index, medium))
        return True
    except Exception:
        return False


def write_content(obj, index, path):
    # Outlook versions differ in the media accepted by GetData.
    for kind in (CONTENT_TYMED_MASK, *CONTENT_TYMEDS):
        try:
            medium = obj.GetData(_formatetc(FILE_CONTENTS, index, kind))
            break
        except Exception:
            continue
    else:
        raise ValueError(index)
    if medium.tymed == pythoncom.TYMED_ISTORAGE:
        _write_storage(medium.data, path)
    elif medium.tymed == pythoncom.TYMED_ISTREAM:
        stream = medium.data
        try:
            stream.Seek(0, pythoncom.STREAM_SEEK_SET)
        except Exception:
            pass
        with path.open("xb") as f:
            while chunk := stream.Read(STREAM_CHUNK_SIZE):
                f.write(chunk)
    elif medium.tymed == pythoncom.TYMED_HGLOBAL:
        path.write_bytes(bytes(medium.data))
    else:
        raise ValueError(medium.tymed)


def virtual_drop(obj):
    group = obj.GetData(_formatetc(FILE_GROUP_DESCRIPTOR_W, -1, pythoncom.TYMED_HGLOBAL))
    names = _parse_file_group_descriptor_w(bytes(group.data))
    temp = tempfile.TemporaryDirectory(prefix="DakeMail_AttachmentExtract_")
    paths, errors = [], []
    for index, name in enumerate(names):
        ext = Path(name).suffix.lower()
        path = Path(temp.name) / f"Outlook_{index+1:04d}{ext if ext in ('.msg', '.eml') else ''}"
        try:
            if not path.suffix:
                raise ValueError(name)
            write_content(obj, index, path)
            paths.append(str(path))
        except Exception:
            errors.append(name or str(index+1))
    return OleDropPayload(paths, temp, tuple(errors))


class NativeOleDropTarget:
    _public_methods_ = ["DragEnter", "DragOver", "DragLeave", "Drop"]
    _com_interfaces_ = [pythoncom.IID_IDropTarget]

    def __init__(self, drop_queue):
        self.queue = drop_queue
        self.accept = False

    def DragEnter(self, obj, keys, point, effect):
        self.accept = supports(obj, win32con.CF_HDROP) or supports(obj, FILE_GROUP_DESCRIPTOR_W)
        return self.DragOver(keys, point, effect)

    def DragOver(self, keys, point, effect):
        return shellcon.DROPEFFECT_COPY if self.accept else shellcon.DROPEFFECT_NONE

    def DragLeave(self):
        self.accept = False

    def Drop(self, obj, keys, point, effect):
        self.accept = False
        try:
            if supports(obj, win32con.CF_HDROP):
                payload = OleDropPayload(_extract_hdrop_paths(obj))
            else:
                payload = virtual_drop(obj)
        except Exception:
            payload = OleDropPayload([])
        self.queue.put(payload)
        return shellcon.DROPEFFECT_COPY if payload.paths else shellcon.DROPEFFECT_NONE


class NativeOleDropRegistration:
    def __init__(
        self,
        widgets: Iterable[object],
        drop_queue: queue.Queue[OleDropPayload],
    ) -> None:
        self._target = NativeOleDropTarget(drop_queue)
        self._com_target = win32com.server.util.wrap(
            self._target,
            pythoncom.IID_IDropTarget,
        )
        self._hwnds: list[int] = []
        try:
            for widget in widgets:
                hwnd = int(widget.winfo_id())
                if hwnd in self._hwnds:
                    continue
                pythoncom.RegisterDragDrop(hwnd, self._com_target)
                self._hwnds.append(hwnd)
        except Exception:
            self.revoke()
            raise

    def revoke(self) -> None:
        for hwnd in reversed(self._hwnds):
            try:
                pythoncom.RevokeDragDrop(hwnd)
            except pythoncom.com_error:
                pass
        self._hwnds.clear()
