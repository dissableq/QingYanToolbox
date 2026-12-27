# -*- coding: utf-8 -*-
"""压缩包中文编码修复解压与带书签目录的 PDF 合并工具（纯离线）。"""
from __future__ import annotations

import logging
import os
import shutil
import zipfile
from typing import List

from engine.safety import atomic_save, is_zip_symlink, safe_extract_member_path

_LOG = logging.getLogger('qingyan.archive')
MAX_ZIP_EXTRACT_BYTES = 2 * 1024 * 1024 * 1024  # 2 GB cumulative safety cap


def _decode_zip_name(info: zipfile.ZipInfo) -> str:
    # flag bit 11 表示 UTF-8 编码；否则优先按 UTF-8 尝试，再回退 GB18030/CP437
    if info.flag_bits & 0x800:
        return info.filename
    try:
        raw = info.filename.encode('cp437', errors='surrogateescape')
    except UnicodeEncodeError:
        raw = info.filename.encode('cp437', errors='replace')
    for enc in ('utf-8', 'gb18030', 'cp437'):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return info.filename


def extract_zip_utf8(zip_path: str, out_dir: str,
                     max_total_bytes: int = MAX_ZIP_EXTRACT_BYTES) -> list[str]:
    """安全解压 ZIP 并自动修复 Windows 中文文件名乱码，防止目录穿越 (Zip Slip) 与解压炸弹。"""
    if not os.path.isfile(zip_path):
        raise FileNotFoundError(f'压缩包不存在：{zip_path}')
    dest_root = os.path.abspath(out_dir)
    os.makedirs(dest_root, exist_ok=True)
    extracted: list[str] = []
    total_bytes = 0

    with zipfile.ZipFile(zip_path, 'r') as zf:
        for info in zf.infolist():
            if is_zip_symlink(info):
                _LOG.warning('跳过压缩包中的符号链接条目: %s', info.filename)
                continue
            name = _decode_zip_name(info).replace('\\', '/')
            if not name or info.is_dir() or name.endswith('/'):
                continue
            try:
                target = safe_extract_member_path(dest_root, name)
            except ValueError as exc:
                _LOG.warning('拒绝不安全的压缩包路径 %s: %s', name, exc)
                continue
            os.makedirs(os.path.dirname(target), exist_ok=True)
            try:
                with zf.open(info, 'r') as src, open(target, 'wb') as dst:
                    while True:
                        chunk = src.read(65536)
                        if not chunk:
                            break
                        total_bytes += len(chunk)
                        if total_bytes > max_total_bytes:
                            raise ValueError('压缩包解压体积超过安全上限')
                        dst.write(chunk)
            except ValueError:
                try:
                    os.remove(target)
                except OSError:
                    pass
                raise
            extracted.append(target)
    return extracted


def pdf_merge_with_bookmarks(pdf_paths: List[str], out_path: str) -> tuple[str, int]:
    """合并多个 PDF，并按原文件名自动生成一级书签目录（TOC）。"""
    import pymupdf

    valid = [p for p in pdf_paths if p and os.path.isfile(p)]
    if not valid:
        raise ValueError('请至少选择一个有效 PDF 文件')

    merged = pymupdf.open()
    toc: list[list] = []
    cur_page = 1
    try:
        for path in valid:
            src = pymupdf.open(path)
            try:
                if src.needs_pass:
                    raise ValueError(f'PDF 已加密，无法直接合并：{os.path.basename(path)}')
                count = len(src)
                if count <= 0:
                    continue
                title = os.path.splitext(os.path.basename(path))[0]
                toc.append([1, title, cur_page])
                merged.insert_pdf(src)
                cur_page += count
            finally:
                src.close()
        if cur_page <= 1:
            raise ValueError('所选 PDF 均无有效页面')
        if toc:
            merged.set_toc(toc)
        os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
        atomic_save(lambda dst: merged.save(dst, deflate=True, garbage=3), out_path, close_handles=(merged,))
    finally:
        if not getattr(merged, 'is_closed', False):
            try:
                merged.close()
            except Exception:
                pass

    return out_path, cur_page - 1
