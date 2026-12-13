# -*- coding: utf-8 -*-
"""Windows DPAPI helpers for protecting local API credentials at rest."""
from __future__ import annotations

import base64
import ctypes
import sys
from ctypes import wintypes

DPAPI_PREFIX = 'dpapi:'
_ENTROPY = b'QingYanToolbox.AIKey.v1'
_CRYPTPROTECT_UI_FORBIDDEN = 0x01


class _DATA_BLOB(ctypes.Structure):
    _fields_ = [
        ('cbData', wintypes.DWORD),
        ('pbData', ctypes.POINTER(ctypes.c_char)),
    ]


def _make_blob(raw: bytes) -> tuple[_DATA_BLOB, ctypes.Array]:
    buf = ctypes.create_string_buffer(raw, len(raw))
    blob = _DATA_BLOB(
        cbData=len(raw),
        pbData=ctypes.cast(buf, ctypes.POINTER(ctypes.c_char)),
    )
    return blob, buf


def is_protected(value: str) -> bool:
    """Return True when the stored string already carries a DPAPI envelope."""
    return isinstance(value, str) and value.startswith(DPAPI_PREFIX)


def protect_secret(plain: str) -> str:
    """Encrypt a plaintext secret with current-user Windows DPAPI."""
    if not plain:
        return ''
    if is_protected(plain):
        return plain
    if sys.platform != 'win32':
        return plain
    try:
        crypt32 = ctypes.windll.crypt32
        kernel32 = ctypes.windll.kernel32
        in_blob, _in_buf = _make_blob(plain.encode('utf-8'))
        ent_blob, _ent_buf = _make_blob(_ENTROPY)
        out_blob = _DATA_BLOB()
        ok = crypt32.CryptProtectData(
            ctypes.byref(in_blob),
            None,
            ctypes.byref(ent_blob),
            None,
            None,
            _CRYPTPROTECT_UI_FORBIDDEN,
            ctypes.byref(out_blob),
        )
        if not ok:
            return plain
        try:
            cipher = ctypes.string_at(out_blob.pbData, out_blob.cbData)
        finally:
            if out_blob.pbData:
                kernel32.LocalFree(out_blob.pbData)
        return DPAPI_PREFIX + base64.b64encode(cipher).decode('ascii')
    except Exception:
        return plain


def unprotect_secret(stored: str) -> str:
    """Decrypt a DPAPI-protected string, or return legacy plaintext unchanged."""
    if not stored:
        return ''
    if not is_protected(stored):
        return stored
    if sys.platform != 'win32':
        return ''
    payload_b64 = stored[len(DPAPI_PREFIX):]
    try:
        cipher = base64.b64decode(payload_b64.encode('ascii'), validate=True)
    except Exception:
        return ''
    try:
        crypt32 = ctypes.windll.crypt32
        kernel32 = ctypes.windll.kernel32
        in_blob, _in_buf = _make_blob(cipher)
        ent_blob, _ent_buf = _make_blob(_ENTROPY)
        out_blob = _DATA_BLOB()
        ok = crypt32.CryptUnprotectData(
            ctypes.byref(in_blob),
            None,
            ctypes.byref(ent_blob),
            None,
            None,
            _CRYPTPROTECT_UI_FORBIDDEN,
            ctypes.byref(out_blob),
        )
        if not ok:
            return ''
        try:
            raw = ctypes.string_at(out_blob.pbData, out_blob.cbData)
        finally:
            if out_blob.pbData:
                kernel32.LocalFree(out_blob.pbData)
        return raw.decode('utf-8', errors='replace')
    except Exception:
        return ''
