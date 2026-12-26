# -*- coding: utf-8 -*-
"""Offline scan preprocessing, table/layout reconstruction & optional AI vision OCR extractor.

Backward-compatible facade delegating to `engine/ocr_modules/`.
"""
from __future__ import annotations

from engine.ocr_modules import (  # noqa: F401
    _SECTION_PREFIX_RE,
    _box_bounds,
    _cluster_line_positions,
    _detect_merged_spans,
    _extract_json_obj,
    _group_ocr_rows,
    _image_to_data_uri,
    _is_cjk,
    _locate_band,
    _median,
    _norm_header,
    _parse_markdown_blocks,
    _parse_markdown_table_lines,
    _weighted_median,
    ai_vision_extract_page,
    detect_bordered_tables,
    extract_borderless_table,
    fill_bordered_table,
    merge_table_pages,
    preprocess_scan_image,
    reconstruct_page_blocks,
    smart_join_segments,
)
