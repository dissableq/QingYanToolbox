# -*- coding: utf-8 -*-
"""PDF studio submodules aggregation."""
from engine.pdf_studio.annotate_redact import (
    _REDACT_PATTERNS,
    pdf_add_stamp,
    pdf_redact_text,
)
from engine.pdf_studio.common import (
    _find_cjk_fontfile,
    _open_fitz,
    _safe_name,
    parse_page_indices_1based,
    parse_split_ranges,
)
from engine.pdf_studio.merge_split import (
    pdf_interleave_merge,
    pdf_interleave_op,
    pdf_merge_toc_op,
    pdf_merge_with_bookmarks,
    pdf_split_by_bookmarks,
    pdf_split_by_ranges,
    pdf_split_by_size_mb,
)
from engine.pdf_studio.optimize import (
    _COMPRESS_PRESETS,
    pdf_add_page_numbers,
    pdf_clean_annots_and_forms,
    pdf_compress_strong,
    pdf_flatten_to_images,
)
from engine.pdf_studio.organize import (
    pdf_build_from_page_specs,
    pdf_insert_pdf_at_page,
    pdf_render_page_thumbnails,
    pdf_split_from_page_specs,
)

__all__ = [
    '_open_fitz', '_find_cjk_fontfile', '_safe_name',
    'parse_page_indices_1based', 'parse_split_ranges',
    'pdf_merge_with_bookmarks', 'pdf_merge_toc_op',
    'pdf_interleave_merge', 'pdf_interleave_op',
    'pdf_split_by_ranges', 'pdf_split_by_bookmarks', 'pdf_split_by_size_mb',
    'pdf_render_page_thumbnails', 'pdf_build_from_page_specs',
    'pdf_split_from_page_specs', 'pdf_insert_pdf_at_page',
    '_COMPRESS_PRESETS', 'pdf_compress_strong', 'pdf_add_page_numbers',
    'pdf_flatten_to_images', 'pdf_clean_annots_and_forms',
    '_REDACT_PATTERNS', 'pdf_add_stamp', 'pdf_redact_text',
]
