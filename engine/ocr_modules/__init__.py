# -*- coding: utf-8 -*-
"""OCR layout submodules aggregation."""
from engine.ocr_modules.preprocess import (
    _box_bounds,
    _is_cjk,
    _median,
    _weighted_median,
    preprocess_scan_image,
    smart_join_segments,
)
from engine.ocr_modules.table_cv import (
    _cluster_line_positions,
    _detect_merged_spans,
    _group_ocr_rows,
    _locate_band,
    _norm_header,
    detect_bordered_tables,
    extract_borderless_table,
    fill_bordered_table,
    merge_table_pages,
)
from engine.ocr_modules.vision_bridge import (
    _extract_json_obj,
    _image_to_data_uri,
    _parse_markdown_blocks,
    _parse_markdown_table_lines,
    ai_vision_extract_page,
)
from engine.ocr_modules.word_layout import (
    _SECTION_PREFIX_RE,
    reconstruct_page_blocks,
)

__all__ = [
    '_is_cjk', 'smart_join_segments', '_box_bounds', '_median', '_weighted_median',
    'preprocess_scan_image', '_cluster_line_positions', '_detect_merged_spans',
    'detect_bordered_tables', '_locate_band', 'fill_bordered_table', '_group_ocr_rows',
    'extract_borderless_table', '_SECTION_PREFIX_RE', 'reconstruct_page_blocks',
    '_norm_header', 'merge_table_pages', '_extract_json_obj', '_parse_markdown_table_lines',
    '_parse_markdown_blocks', '_image_to_data_uri', 'ai_vision_extract_page',
]
