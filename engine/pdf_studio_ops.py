# -*- coding: utf-8 -*-
"""青雁批量工具箱 — PDF 高级工作台与专业批处理引擎（PyMuPDF）。

Backward-compatible facade delegating to `engine/pdf_studio/`.
"""
from __future__ import annotations

from engine.pdf_studio import (  # noqa: F401
    _COMPRESS_PRESETS,
    _REDACT_PATTERNS,
    _find_cjk_fontfile,
    _open_fitz,
    _safe_name,
    parse_page_indices_1based,
    parse_split_ranges,
    pdf_add_page_numbers,
    pdf_add_stamp,
    pdf_build_from_page_specs,
    pdf_clean_annots_and_forms,
    pdf_compress_strong,
    pdf_flatten_to_images,
    pdf_insert_pdf_at_page,
    pdf_interleave_merge,
    pdf_interleave_op,
    pdf_merge_toc_op,
    pdf_merge_with_bookmarks,
    pdf_redact_text,
    pdf_render_page_thumbnails,
    pdf_split_by_bookmarks,
    pdf_split_by_ranges,
    pdf_split_by_size_mb,
    pdf_split_from_page_specs,
)
