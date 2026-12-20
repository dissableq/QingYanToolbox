# -*- coding: utf-8 -*-
"""压缩包中文编码修复解压与带书签目录的 PDF 合并工具（纯离线）。"""
from __future__ import annotations

import os
import shutil
import zipfile
from typing import List

from engine.safety import atomic_save


def _decode_zip_name(info: zipfile.ZipInfo) -> str:
    # flag bit 11 表示 UTF-8 编码；否则常见 Windows ZIP 为 CP437 字节包裹 GBK/GB18030
    if info.flag_bits & 0x800:
        return info.filename
    raw = info.filename.encode('cp437', errors='replace')
    for enc in ('gb18030', 'utf-8', 'cp437'):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return info.filename


def extract_zip_utf8(zip_path: str, out_dir: str) -> list[str]:
    """安全解压 ZIP 并自动修复 Windows 中文文件名乱码，防止目录穿越 (Zip Slip)。"""
    if not os.path.isfile(zip_path):
        raise FileNotFoundError(f'压缩包不存在：{zip_path}')
    dest_root = os.path.abspath(out_dir)
    dest_norm = os.path.normcase(dest_root)
    os.makedirs(dest_root, exist_ok=True)
    extracted: list[str] = []

    with zipfile.ZipFile(zip_path, 'r') as zf:
        for info in zf.infolist():
            name = _decode_zip_name(info).replace('\\', '/').lstrip('/')
            if not name or name.endswith('/'):
                continue
            target = os.path.abspath(os.path.join(dest_root, name))
            target_norm = os.path.normcase(target)
            try:
                if os.path.commonpath([dest_norm, target_norm]) != dest_norm or target_norm == dest_norm:
                    continue
            except ValueError:
                continue
            os.makedirs(os.path.dirname(target), exist_ok=True)
            with zf.open(info, 'r') as src, open(target, 'wb') as dst:
                shutil.copyfileobj(src, dst)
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
                count = len(src)
                if count <= 0:
                    continue
                title = os.path.splitext(os.path.basename(path))[0]
                toc.append([1, title, cur_page])
                merged.insert_pdf(src)
                cur_page += count
            finally:
                src.close()
        if toc:
            merged.set_toc(toc)
        os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
        atomic_save(lambda dst: merged.save(dst, deflate=True, garbage=3), out_path)
    finally:
        merged.close()

    return out_path, cur_page - 1
