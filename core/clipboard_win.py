"""Native Windows Clipboard reader supporting multi-file CF_HDROP and text file paths.

Safely importable on Linux/macOS (e.g., Vercel serverless runtime) where Win32 APIs are unavailable.
"""

from __future__ import annotations

import os
import sys
import time
from typing import Any
from urllib.parse import unquote, urlparse

IS_WINDOWS = sys.platform == "win32"

CF_UNICODETEXT = 13
CF_HDROP = 15

if IS_WINDOWS:
    import ctypes
    from ctypes import wintypes

    # Configure Win32 API signatures safely for 64-bit Python
    _user32 = ctypes.windll.user32
    _kernel32 = ctypes.windll.kernel32
    _shell32 = ctypes.windll.shell32

    _user32.OpenClipboard.argtypes = [wintypes.HWND]
    _user32.OpenClipboard.restype = wintypes.BOOL

    _user32.CloseClipboard.argtypes = []
    _user32.CloseClipboard.restype = wintypes.BOOL

    _user32.IsClipboardFormatAvailable.argtypes = [wintypes.UINT]
    _user32.IsClipboardFormatAvailable.restype = wintypes.BOOL

    _user32.GetClipboardData.argtypes = [wintypes.UINT]
    _user32.GetClipboardData.restype = wintypes.HANDLE

    _kernel32.GlobalLock.argtypes = [wintypes.HGLOBAL]
    _kernel32.GlobalLock.restype = wintypes.LPVOID

    _kernel32.GlobalUnlock.argtypes = [wintypes.HGLOBAL]
    _kernel32.GlobalUnlock.restype = wintypes.BOOL

    _shell32.DragQueryFileW.argtypes = [
        wintypes.HANDLE,
        wintypes.UINT,
        wintypes.LPWSTR,
        wintypes.UINT,
    ]
    _shell32.DragQueryFileW.restype = wintypes.UINT


def _open_clipboard_with_retry(retries: int = 8, delay: float = 0.04) -> bool:
    for _ in range(retries):
        if _user32.OpenClipboard(None):
            return True
        time.sleep(delay)
    return False


def _read_raw_clipboard_paths() -> tuple[list[str], str]:
    """Read file paths from Windows Clipboard.

    Returns:
        Tuple of (raw_paths, source_type) where source_type is 'hdrop', 'text', or 'empty'.
    """
    if not IS_WINDOWS:
        raise RuntimeError(
            "Đọc Windows Clipboard trực tiếp chỉ khả dụng khi chạy Local trên máy Windows."
        )

    if not _open_clipboard_with_retry():
        raise RuntimeError(
            "Không thể mở Windows Clipboard (có thể ứng dụng khác đang giữ clipboard)."
        )

    try:
        # 1. Preferred: CF_HDROP (files/folders copied from Windows File Explorer via Ctrl+C)
        if _user32.IsClipboardFormatAvailable(CF_HDROP):
            hdrop = _user32.GetClipboardData(CF_HDROP)
            if hdrop:
                count = _shell32.DragQueryFileW(hdrop, 0xFFFFFFFF, None, 0)
                paths: list[str] = []
                for idx in range(count):
                    length = _shell32.DragQueryFileW(hdrop, idx, None, 0)
                    if length > 0:
                        buf = ctypes.create_unicode_buffer(length + 1)
                        _shell32.DragQueryFileW(hdrop, idx, buf, length + 1)
                        paths.append(buf.value)
                if paths:
                    return paths, "hdrop"

        # 2. Fallback: CF_UNICODETEXT (e.g., Copy as path in Explorer, or pasted list of paths)
        if _user32.IsClipboardFormatAvailable(CF_UNICODETEXT):
            hmem = _user32.GetClipboardData(CF_UNICODETEXT)
            if hmem:
                ptr = _kernel32.GlobalLock(hmem)
                if ptr:
                    try:
                        text = ctypes.wstring_at(ptr)
                    finally:
                        _kernel32.GlobalUnlock(hmem)
                    paths = parse_paths_from_text(text)
                    if paths:
                        return paths, "text"

        return [], "empty"
    finally:
        _user32.CloseClipboard()


def parse_paths_from_text(text: str) -> list[str]:
    """Extract existing local file/folder paths from multiline clipboard text."""
    if not text:
        return []

    found: list[str] = []
    for raw_line in text.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        if (line.startswith('"') and line.endswith('"')) or (
            line.startswith("'") and line.endswith("'")
        ):
            line = line[1:-1].strip()

        if line.lower().startswith("file:///"):
            parsed = urlparse(line)
            line = unquote(parsed.path)
            if os.name == "nt" and line.startswith("/") and len(line) > 2 and line[2] == ":":
                line = line[1:]
            line = line.replace("/", "\\")

        if line and os.path.exists(line):
            found.append(os.path.abspath(line))

    return found


SUPPORTED_EXTENSIONS = (".pdf", ".docx", ".doc")


def expand_pdf_paths(raw_paths: list[str], max_files: int = 500) -> dict[str, Any]:
    """Expand folders, filter to supported (.pdf/.docx/.doc) files, and deduplicate while preserving order."""
    pdf_paths: list[str] = []
    seen: set[str] = set()
    skipped_non_pdf = 0
    folders_scanned = 0
    truncated = False

    def _try_add(file_path: str) -> None:
        nonlocal skipped_non_pdf, truncated
        if len(pdf_paths) >= max_files:
            truncated = True
            return
        abs_path = os.path.abspath(file_path)
        norm = os.path.normcase(abs_path)
        if not os.path.isfile(abs_path):
            return
        if not abs_path.lower().endswith(SUPPORTED_EXTENSIONS):
            skipped_non_pdf += 1
            return
        if norm not in seen:
            seen.add(norm)
            pdf_paths.append(abs_path)

    for item in raw_paths:
        if len(pdf_paths) >= max_files:
            truncated = True
            break
        if os.path.isdir(item):
            folders_scanned += 1
            for root, dirs, files in os.walk(item):
                dirs.sort()
                for fname in sorted(files):
                    if len(pdf_paths) >= max_files:
                        truncated = True
                        break
                    full = os.path.join(root, fname)
                    if fname.lower().endswith(SUPPORTED_EXTENSIONS):
                        _try_add(full)
                if truncated:
                    break
        elif os.path.isfile(item):
            _try_add(item)

    return {
        "pdf_paths": pdf_paths,
        "skipped_non_pdf": skipped_non_pdf,
        "folders_scanned": folders_scanned,
        "truncated": truncated,
    }


def read_pdf_files_from_clipboard(max_files: int = 500) -> dict[str, Any]:
    """Read all PDF file paths currently on the Windows Clipboard."""
    raw_paths, source = _read_raw_clipboard_paths()
    expanded = expand_pdf_paths(raw_paths, max_files=max_files)
    expanded["source"] = source
    expanded["raw_count"] = len(raw_paths)
    return expanded
