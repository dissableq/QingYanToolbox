# -*- coding: utf-8 -*-
"""Declarative operation registry for QingYanToolbox (stdlib-only, lazy handlers)."""
from __future__ import annotations

import importlib
from dataclasses import dataclass, field
from typing import Callable, Optional


@dataclass(frozen=True)
class OperationSpec:
    op_id: str
    domain: str
    page_title: str
    title: str
    op_key: str
    category: str
    hint: str
    handler: str
    parallel_safe: bool = True
    modifies_source: bool = True
    expected_exts: tuple[str, ...] = ()
    extra_options: dict = field(default_factory=dict)


def _spec(
    op_id: str,
    domain: str,
    page_title: str,
    title: str,
    op_key: str,
    category: str,
    handler: str,
    *,
    hint: str = '',
    parallel_safe: bool = True,
    modifies_source: bool = True,
    expected_exts: tuple[str, ...] = (),
    extra_options: Optional[dict] = None,
) -> OperationSpec:
    return OperationSpec(
        op_id=op_id,
        domain=domain,
        page_title=page_title,
        title=title,
        op_key=op_key,
        category=category,
        hint=hint or title,
        handler=handler,
        parallel_safe=parallel_safe,
        modifies_source=modifies_source,
        expected_exts=expected_exts,
        extra_options=dict(extra_options or {}),
    )


_WORD_EXTS = ('.docx', '.docm')
_EXCEL_EXTS = ('.xlsx', '.xlsm')
_PPT_EXTS = ('.pptx', '.pptm')
_PDF_EXTS = ('.pdf',)
_IMG_EXTS = ('.jpg', '.jpeg', '.png', '.bmp', '.webp', '.tif', '.tiff')


OPERATION_SPECS: tuple[OperationSpec, ...] = (
    # ---------------- Word
    _spec('word.replace', 'word', 'Word 工具', '查找替换', 'replace', '内容处理', 'engine.office_ops:docx_replace', expected_exts=_WORD_EXTS),
    _spec('word.clear_blank', 'word', 'Word 工具', '删除空白段落', 'clear', '清理优化', 'engine.office_ops:docx_clear_blank', expected_exts=_WORD_EXTS),
    _spec('word.rmimg', 'word', 'Word 工具', '删除全部图片', 'rmimg', '清理优化', 'engine.office_ops:docx_remove_images', expected_exts=_WORD_EXTS),
    _spec('word.nocmt', 'word', 'Word 工具', '删除批注', 'nocmt', '清理优化', 'engine.advanced_ops:docx_remove_comments', expected_exts=_WORD_EXTS),
    _spec('word.nolink', 'word', 'Word 工具', '取消超链接', 'nolink', '清理优化', 'engine.advanced_ops:docx_remove_links', expected_exts=_WORD_EXTS),
    _spec('word.nofld', 'word', 'Word 工具', '删除域', 'nofld', '清理优化', 'engine.advanced_ops:docx_remove_fields', expected_exts=_WORD_EXTS),
    _spec('word.rev_acc', 'word', 'Word 工具', '接受修订', 'rev_acc', '清理优化', 'engine.advanced_ops:docx_accept_revisions', expected_exts=_WORD_EXTS),
    _spec('word.rev_rej', 'word', 'Word 工具', '拒绝修订', 'rev_rej', '清理优化', 'engine.advanced_ops:docx_accept_revisions', expected_exts=_WORD_EXTS, extra_options={'rev_mode': '拒绝'}),
    _spec('word.nomacro', 'word', 'Word 工具', '删除宏', 'nomacro', '安全隐私', 'engine.advanced_ops:docx_remove_macros', expected_exts=_WORD_EXTS),
    _spec('word.nowm', 'word', 'Word 工具', '删除水印', 'nowm', '版式水印', 'engine.advanced_ops:docx_remove_watermark', expected_exts=_WORD_EXTS),
    _spec('word.hf_del', 'word', 'Word 工具', '删除页眉页脚', 'hf_del', '版式水印', 'engine.advanced_ops:docx_remove_header_footer', expected_exts=_WORD_EXTS),
    _spec('word.hf', 'word', 'Word 工具', '设置页眉页脚', 'hf', '版式水印', 'engine.office_ops:docx_header_footer', expected_exts=_WORD_EXTS),
    _spec('word.wm', 'word', 'Word 工具', '添加水印', 'wm', '版式水印', 'engine.office_ops:docx_watermark', expected_exts=_WORD_EXTS),
    _spec('word.bg', 'word', 'Word 工具', '删除或修改背景', 'bg', '版式水印', 'engine.advanced_ops:docx_set_background', expected_exts=_WORD_EXTS),
    _spec('word.extimg', 'word', 'Word 工具', '提取图片', 'extimg', '提取转换', 'engine.advanced_ops:docx_extract_images', modifies_source=False, expected_exts=_WORD_EXTS),
    _spec('word.style', 'word', 'Word 工具', '设置内容样式', 'style', '版式水印', 'engine.advanced_ops:docx_set_content_style', expected_exts=_WORD_EXTS),
    _spec('word.page', 'word', 'Word 工具', '设置页面样式', 'page', '版式水印', 'engine.advanced_ops:docx_set_page_style', expected_exts=_WORD_EXTS),
    _spec('word.meta_c', 'word', 'Word 工具', '清空元数据', 'meta_c', '安全隐私', 'engine.advanced_ops:docx_meta', expected_exts=_WORD_EXTS, extra_options={'meta_mode': '清空'}),
    _spec('word.meta_m', 'word', 'Word 工具', '修改元数据', 'meta_m', '安全隐私', 'engine.advanced_ops:docx_meta', expected_exts=_WORD_EXTS, extra_options={'meta_mode': '修改'}),
    _spec('word.compress', 'word', 'Word 工具', '压缩(重打包)', 'compress', '清理优化', 'engine.office_ops:docx_compress', expected_exts=_WORD_EXTS),
    _spec('word.split', 'word', 'Word 工具', '按段落拆分', 'split', '提取转换', 'engine.advanced_ops:docx_split_by_paragraphs', modifies_source=False, expected_exts=_WORD_EXTS),
    _spec('word.desensitize', 'word', 'Word 工具', '敏感信息一键脱敏', 'desensitize', '安全隐私', 'engine.extra_ops:docx_desensitize', expected_exts=_WORD_EXTS),
    _spec('word.extract_tables', 'word', 'Word 工具', '批量提取表格到 Excel', 'extract_tables', '提取转换', 'engine.extra_ops:docx_extract_tables_excel', modifies_source=False, expected_exts=_WORD_EXTS),
    _spec('word.split_heading', 'word', 'Word 工具', '按标题拆分', 'split_heading', '提取转换', 'engine.extra_ops:docx_split_by_heading', modifies_source=False, expected_exts=_WORD_EXTS),
    _spec('word.word_stats', 'word', 'Word 工具', '字数与结构统计', 'word_stats', '提取转换', 'engine.extra_ops:docx_word_stats', parallel_safe=False, modifies_source=False, expected_exts=_WORD_EXTS),

    # ---------------- Excel
    _spec('excel.replace', 'excel', 'Excel 工具', '查找替换', 'replace', '内容处理', 'engine.office_ops:xlsx_replace', expected_exts=_EXCEL_EXTS),
    _spec('excel.del_blank', 'excel', 'Excel 工具', '删除空行', 'del_blank', '清理优化', 'engine.office_ops:xlsx_delete_rows', expected_exts=_EXCEL_EXTS),
    _spec('excel.del_dup', 'excel', 'Excel 工具', '删除重复行', 'del_dup', '清理优化', 'engine.office_ops:xlsx_delete_rows', expected_exts=_EXCEL_EXTS, extra_options={'row_mode': 'duplicate'}),
    _spec('excel.del_blank_col', 'excel', 'Excel 工具', '删除空白列', 'del_blank_col', '清理优化', 'engine.ops_modules.excel_ops:xlsx_delete_blank_cols', expected_exts=_EXCEL_EXTS),
    _spec('excel.del_blank_sheet', 'excel', 'Excel 工具', '删除空白 Sheet', 'del_blank_sheet', '工作表', 'engine.office_ops:xlsx_sheet_ops', expected_exts=_EXCEL_EXTS, extra_options={'sheet_op': 'delete_blank'}),
    _spec('excel.formula', 'excel', 'Excel 工具', '公式转值', 'formula', '内容处理', 'engine.office_ops:xlsx_formulas_to_values', expected_exts=_EXCEL_EXTS),
    _spec('excel.rmimg', 'excel', 'Excel 工具', '删除图片', 'rmimg', '清理优化', 'engine.advanced_ops:xlsx_remove_images', expected_exts=_EXCEL_EXTS),
    _spec('excel.nomacro', 'excel', 'Excel 工具', '删除宏', 'nomacro', '安全隐私', 'engine.advanced_ops:xlsx_remove_macros', expected_exts=_EXCEL_EXTS),
    _spec('excel.hf_del', 'excel', 'Excel 工具', '删除页眉页脚', 'hf_del', '版式水印', 'engine.advanced_ops:xlsx_remove_header_footer', expected_exts=_EXCEL_EXTS),
    _spec('excel.hf', 'excel', 'Excel 工具', '设置页眉页脚', 'hf', '版式水印', 'engine.advanced_ops:xlsx_set_header_footer', expected_exts=_EXCEL_EXTS),
    _spec('excel.wm', 'excel', 'Excel 工具', '添加水印', 'wm', '版式水印', 'engine.office_ops:xlsx_watermark', expected_exts=_EXCEL_EXTS),
    _spec('excel.rename', 'excel', 'Excel 工具', 'Sheet 改名', 'rename', '工作表', 'engine.office_ops:xlsx_sheet_ops', expected_exts=_EXCEL_EXTS, extra_options={'sheet_op': 'rename'}),
    _spec('excel.sort', 'excel', 'Excel 工具', 'Sheet 排序', 'sort', '工作表', 'engine.office_ops:xlsx_sheet_ops', expected_exts=_EXCEL_EXTS, extra_options={'sheet_op': 'sort'}),
    _spec('excel.sheet_del', 'excel', 'Excel 工具', '删除指定 Sheet', 'sheet_del', '工作表', 'engine.advanced_ops:xlsx_sheet_delete_replace', expected_exts=_EXCEL_EXTS),
    _spec('excel.sheet_ins', 'excel', 'Excel 工具', '插入 Sheet', 'sheet_ins', '工作表', 'engine.advanced_ops:xlsx_sheet_insert', expected_exts=_EXCEL_EXTS),
    _spec('excel.split_sheet', 'excel', 'Excel 工具', '按 Sheet 拆分', 'split_sheet', '提取转换', 'engine.advanced_ops:xlsx_split', modifies_source=False, expected_exts=_EXCEL_EXTS),
    _spec('excel.split_rows', 'excel', 'Excel 工具', '按行数拆分', 'split_rows', '提取转换', 'engine.advanced_ops:xlsx_split', modifies_source=False, expected_exts=_EXCEL_EXTS, extra_options={'xlsx_split_mode': 'rows'}),
    _spec('excel.csv', 'excel', 'Excel 工具', '转 CSV', 'csv', '提取转换', 'engine.advanced_ops:xlsx_convert_format', modifies_source=False, expected_exts=_EXCEL_EXTS, extra_options={'xlsx_target': 'csv'}),
    _spec('excel.txt', 'excel', 'Excel 工具', '转 TXT', 'txt', '提取转换', 'engine.advanced_ops:xlsx_convert_format', modifies_source=False, expected_exts=_EXCEL_EXTS, extra_options={'xlsx_target': 'txt'}),
    _spec('excel.html', 'excel', 'Excel 工具', '转 HTML', 'html', '提取转换', 'engine.advanced_ops:xlsx_convert_format', modifies_source=False, expected_exts=_EXCEL_EXTS, extra_options={'xlsx_target': 'html'}),
    _spec('excel.meta_c', 'excel', 'Excel 工具', '清空元数据', 'meta_c', '安全隐私', 'engine.advanced_ops:xlsx_meta', expected_exts=_EXCEL_EXTS, extra_options={'meta_mode': '清空'}),
    _spec('excel.meta_m', 'excel', 'Excel 工具', '修改元数据', 'meta_m', '安全隐私', 'engine.advanced_ops:xlsx_meta', expected_exts=_EXCEL_EXTS, extra_options={'meta_mode': '修改'}),
    _spec('excel.compress', 'excel', 'Excel 工具', '压缩重存', 'compress', '清理优化', 'engine.office_ops:xlsx_compress', expected_exts=_EXCEL_EXTS),
    _spec('excel.extimg', 'excel', 'Excel 工具', '提取图片', 'extimg', '提取转换', 'engine.advanced_ops:xlsx_extract_images', modifies_source=False, expected_exts=_EXCEL_EXTS),
    _spec('excel.desensitize', 'excel', 'Excel 工具', '敏感信息一键脱敏', 'desensitize', '安全隐私', 'engine.extra_ops:xlsx_desensitize', expected_exts=_EXCEL_EXTS),
    _spec('excel.beautify', 'excel', 'Excel 工具', '表格一键美化', 'beautify', '版式水印', 'engine.extra_ops:xlsx_beautify', expected_exts=_EXCEL_EXTS),

    # ---------------- PPT
    _spec('ppt.replace', 'ppt', 'PPT 工具', '查找替换', 'replace', '内容处理', 'engine.office_ops:pptx_replace', expected_exts=_PPT_EXTS),
    _spec('ppt.del_blank', 'ppt', 'PPT 工具', '删除空白页', 'del_blank', '清理优化', 'engine.office_ops:pptx_delete_blank_slides', expected_exts=_PPT_EXTS),
    _spec('ppt.del_pages', 'ppt', 'PPT 工具', '删除指定页', 'del_pages', '清理优化', 'engine.office_ops:pptx_delete_pages', expected_exts=_PPT_EXTS),
    _spec('ppt.rmimg', 'ppt', 'PPT 工具', '删除图片', 'rmimg', '清理优化', 'engine.advanced_ops:pptx_remove_images', expected_exts=_PPT_EXTS),
    _spec('ppt.nonotes', 'ppt', 'PPT 工具', '删除备注', 'nonotes', '清理优化', 'engine.advanced_ops:pptx_remove_notes', expected_exts=_PPT_EXTS),
    _spec('ppt.extnotes', 'ppt', 'PPT 工具', '提取备注', 'extnotes', '提取转换', 'engine.advanced_ops:pptx_extract_notes', modifies_source=False, expected_exts=_PPT_EXTS),
    _spec('ppt.nomacro', 'ppt', 'PPT 工具', '删除宏', 'nomacro', '安全隐私', 'engine.advanced_ops:pptx_remove_macros', expected_exts=_PPT_EXTS),
    _spec('ppt.hf_del', 'ppt', 'PPT 工具', '删除页眉页脚', 'hf_del', '版式水印', 'engine.advanced_ops:pptx_remove_header_footer', expected_exts=_PPT_EXTS),
    _spec('ppt.wm', 'ppt', 'PPT 工具', '添加水印', 'wm', '版式水印', 'engine.office_ops:pptx_watermark', expected_exts=_PPT_EXTS),
    _spec('ppt.bg', 'ppt', 'PPT 工具', '设置背景', 'bg', '版式水印', 'engine.advanced_ops:pptx_set_background', expected_exts=_PPT_EXTS),
    _spec('ppt.bg_r', 'ppt', 'PPT 工具', '重置背景', 'bg_r', '版式水印', 'engine.advanced_ops:pptx_set_background', expected_exts=_PPT_EXTS, extra_options={'bg_remove': True}),
    _spec('ppt.split', 'ppt', 'PPT 工具', '按页拆分', 'split', '提取转换', 'engine.advanced_ops:pptx_split', modifies_source=False, expected_exts=_PPT_EXTS),
    _spec('ppt.ext_pages', 'ppt', 'PPT 工具', '提取页码范围', 'ext_pages', '提取转换', 'engine.advanced_ops:pptx_extract_slides', modifies_source=False, expected_exts=_PPT_EXTS),
    _spec('ppt.extimg', 'ppt', 'PPT 工具', '提取图片', 'extimg', '提取转换', 'engine.advanced_ops:pptx_extract_images', modifies_source=False, expected_exts=_PPT_EXTS),
    _spec('ppt.meta_c', 'ppt', 'PPT 工具', '清空元数据', 'meta_c', '安全隐私', 'engine.advanced_ops:pptx_meta', expected_exts=_PPT_EXTS, extra_options={'meta_mode': '清空'}),
    _spec('ppt.meta_m', 'ppt', 'PPT 工具', '修改元数据', 'meta_m', '安全隐私', 'engine.advanced_ops:pptx_meta', expected_exts=_PPT_EXTS, extra_options={'meta_mode': '修改'}),
    _spec('ppt.compress', 'ppt', 'PPT 工具', '压缩', 'compress', '清理优化', 'engine.advanced_ops:pptx_compress', expected_exts=_PPT_EXTS),

    # ---------------- PDF
    _spec('pdf.merge_toc', 'pdf', 'PDF 工具', 'PDF 合并(含书签目录)', 'merge_toc', '合并拆分', 'engine.pdf_studio_ops:pdf_merge_toc_op', parallel_safe=False, modifies_source=False, expected_exts=_PDF_EXTS),
    _spec('pdf.interleave', 'pdf', 'PDF 工具', '双面扫描奇偶交叉合并', 'interleave', '合并拆分', 'engine.pdf_studio_ops:pdf_interleave_op', parallel_safe=False, modifies_source=False, expected_exts=_PDF_EXTS),
    _spec('pdf.insert_pdf', 'pdf', 'PDF 工具', '在指定页前/后插入合并 PDF', 'insert_pdf', '合并拆分', 'engine.pdf_studio_ops:pdf_insert_pdf_at_page', expected_exts=_PDF_EXTS),
    _spec('pdf.split', 'pdf', 'PDF 工具', '每N页拆分', 'split', '合并拆分', 'engine.office_ops:pdf_ops', modifies_source=False, expected_exts=_PDF_EXTS, extra_options={'pdf_op': 'split'}),
    _spec('pdf.split_ranges', 'pdf', 'PDF 工具', '按自定义页码段拆分', 'split_ranges', '合并拆分', 'engine.pdf_studio_ops:pdf_split_by_ranges', modifies_source=False, expected_exts=_PDF_EXTS),
    _spec('pdf.split_bookmarks', 'pdf', 'PDF 工具', '按书签目录拆分', 'split_bookmarks', '合并拆分', 'engine.pdf_studio_ops:pdf_split_by_bookmarks', modifies_source=False, expected_exts=_PDF_EXTS),
    _spec('pdf.split_size', 'pdf', 'PDF 工具', '按目标大小(MB)拆分', 'split_size', '合并拆分', 'engine.pdf_studio_ops:pdf_split_by_size_mb', modifies_source=False, expected_exts=_PDF_EXTS),
    _spec('pdf.extract', 'pdf', 'PDF 工具', '提取页码范围', 'extract', '页面整理', 'engine.office_ops:pdf_ops', modifies_source=False, expected_exts=_PDF_EXTS, extra_options={'pdf_op': 'extract'}),
    _spec('pdf.del_pages', 'pdf', 'PDF 工具', '删除指定页', 'del_pages', '页面整理', 'engine.advanced_ops:pdf_delete_pages', expected_exts=_PDF_EXTS),
    _spec('pdf.del_blank', 'pdf', 'PDF 工具', '删除空白页', 'del_blank', '页面整理', 'engine.advanced_ops:pdf_delete_blank_pages', expected_exts=_PDF_EXTS),
    _spec('pdf.rotate', 'pdf', 'PDF 工具', '批量旋转', 'rotate', '页面整理', 'engine.office_ops:pdf_ops', expected_exts=_PDF_EXTS, extra_options={'pdf_op': 'rotate'}),
    _spec('pdf.insert_blank', 'pdf', 'PDF 工具', '插入空白页', 'insert_blank', '页面整理', 'engine.office_ops:pdf_ops', expected_exts=_PDF_EXTS, extra_options={'pdf_op': 'insert_blank'}),
    _spec('pdf.crop', 'pdf', 'PDF 工具', '页面裁剪', 'crop', '页面整理', 'engine.advanced_ops:pdf_crop', expected_exts=_PDF_EXTS),
    _spec('pdf.resize', 'pdf', 'PDF 工具', '统一页面尺寸(A4/A3)', 'resize', '页面整理', 'engine.advanced_ops:pdf_resize', expected_exts=_PDF_EXTS),
    _spec('pdf.hf_del', 'pdf', 'PDF 工具', '删除页眉页脚(裁边)', 'hf_del', '版式印章', 'engine.advanced_ops:pdf_remove_header_footer', expected_exts=_PDF_EXTS),
    _spec('pdf.hf', 'pdf', 'PDF 工具', '添加页眉页脚', 'hf', '版式印章', 'engine.office_ops:pdf_header_footer', expected_exts=_PDF_EXTS),
    _spec('pdf.page_numbers', 'pdf', 'PDF 工具', '添加动态页码', 'page_numbers', '版式印章', 'engine.pdf_studio_ops:pdf_add_page_numbers', expected_exts=_PDF_EXTS),
    _spec('pdf.wm', 'pdf', 'PDF 工具', '添加水印', 'wm', '版式印章', 'engine.office_ops:pdf_watermark', expected_exts=_PDF_EXTS),
    _spec('pdf.stamp', 'pdf', 'PDF 工具', '单页盖章 / 电子签名', 'stamp', '版式印章', 'engine.pdf_studio_ops:pdf_add_stamp', expected_exts=_PDF_EXTS),
    _spec('pdf.seal', 'pdf', 'PDF 工具', '添加骑缝章', 'seal', '版式印章', 'engine.advanced_ops:pdf_add_seal', expected_exts=_PDF_EXTS),
    _spec('pdf.encrypt', 'pdf', 'PDF 工具', '加密', 'encrypt', '安全优化', 'engine.office_ops:pdf_ops', expected_exts=_PDF_EXTS, extra_options={'pdf_op': 'encrypt'}),
    _spec('pdf.decrypt', 'pdf', 'PDF 工具', '解密', 'decrypt', '安全优化', 'engine.office_ops:pdf_ops', expected_exts=_PDF_EXTS, extra_options={'pdf_op': 'decrypt'}),
    _spec('pdf.link', 'pdf', 'PDF 工具', '全页链接', 'link', '页面整理', 'engine.advanced_ops:pdf_add_link', expected_exts=_PDF_EXTS),
    _spec('pdf.nolink', 'pdf', 'PDF 工具', '移除链接', 'nolink', '安全优化', 'engine.advanced_ops:pdf_remove_links', expected_exts=_PDF_EXTS),
    _spec('pdf.extimg', 'pdf', 'PDF 工具', '提取图片', 'extimg', '提取统计', 'engine.advanced_ops:pdf_extract_images', modifies_source=False, expected_exts=_PDF_EXTS),
    _spec('pdf.meta_c', 'pdf', 'PDF 工具', '清空元数据', 'meta_c', '安全优化', 'engine.advanced_ops:pdf_meta', expected_exts=_PDF_EXTS, extra_options={'meta_mode': '清空'}),
    _spec('pdf.meta_m', 'pdf', 'PDF 工具', '修改元数据', 'meta_m', '安全优化', 'engine.advanced_ops:pdf_meta', expected_exts=_PDF_EXTS, extra_options={'meta_mode': '修改'}),
    _spec('pdf.compress', 'pdf', 'PDF 工具', '压缩', 'compress', '安全优化', 'engine.advanced_ops:pdf_compress', expected_exts=_PDF_EXTS),
    _spec('pdf.compress_strong', 'pdf', 'PDF 工具', '强力瘦身压缩(大图/扫描件)', 'compress_strong', '安全优化', 'engine.pdf_studio_ops:pdf_compress_strong', expected_exts=_PDF_EXTS),
    _spec('pdf.redact', 'pdf', 'PDF 工具', '敏感信息永久涂黑脱敏', 'redact', '安全优化', 'engine.pdf_studio_ops:pdf_redact_text', expected_exts=_PDF_EXTS),
    _spec('pdf.flatten_img', 'pdf', 'PDF 工具', '防复制防编辑(转图片PDF)', 'flatten_img', '安全优化', 'engine.pdf_studio_ops:pdf_flatten_to_images', expected_exts=_PDF_EXTS),
    _spec('pdf.clean_annots', 'pdf', 'PDF 工具', '清理批注与固化表单', 'clean_annots', '安全优化', 'engine.pdf_studio_ops:pdf_clean_annots_and_forms', expected_exts=_PDF_EXTS),
    _spec('pdf.blank', 'pdf', 'PDF 工具', '生成空白 PDF', 'blank', '提取统计', 'engine.ops:pdf_blank_and_count', modifies_source=False, extra_options={'mode': 'blank'}),
    _spec('pdf.pdfcount', 'pdf', 'PDF 工具', 'PDF 页数统计', 'pdfcount', '提取统计', 'engine.ops:pdf_blank_and_count', parallel_safe=False, modifies_source=False, expected_exts=_PDF_EXTS, extra_options={'mode': 'count'}),
    _spec('pdf.grayscale', 'pdf', 'PDF 工具', '转灰度(黑白省墨)', 'grayscale', '安全优化', 'engine.advanced_ops:pdf_grayscale', expected_exts=_PDF_EXTS),
    _spec('pdf.reorder', 'pdf', 'PDF 工具', '页面倒序 / 奇偶页提取', 'reorder', '页面整理', 'engine.extra_ops:pdf_reorder_pages', expected_exts=_PDF_EXTS),
    _spec('pdf.extract_toc', 'pdf', 'PDF 工具', '提取书签目录', 'extract_toc', '提取统计', 'engine.extra_ops:pdf_extract_toc', modifies_source=False, expected_exts=_PDF_EXTS),

    # ---------------- Text
    _spec('text.replace', 'text', '文本工具', '查找替换', 'replace', '内容替换', 'engine.ops:process_text', extra_options={'op': 'replace'}),
    _spec('text.rules_replace', 'text', '文本工具', 'Excel 规则批量替换', 'rules_replace', '内容替换', 'engine.advanced_ops:text_replace_by_excel', extra_options={'op': 'rules_replace'}),
    _spec('text.del_blank', 'text', '文本工具', '删除空行', 'del_blank', '行处理', 'engine.ops:process_text', extra_options={'op': 'del_blank'}),
    _spec('text.del_dup', 'text', '文本工具', '删除重复行', 'del_dup', '行处理', 'engine.ops:process_text', extra_options={'op': 'del_dup'}),
    _spec('text.trim', 'text', '文本工具', '清理行尾空格', 'trim', '行处理', 'engine.ops:process_text', extra_options={'op': 'trim'}),
    _spec('text.line_del', 'text', '文本工具', '删除或替换指定行', 'line_del', '行处理', 'engine.advanced_ops:text_delete_replace_lines', extra_options={'op': 'line_del'}),
    _spec('text.line_ins', 'text', '文本工具', '指定位置插入行', 'line_ins', '行处理', 'engine.advanced_ops:text_insert_lines', extra_options={'op': 'line_ins'}),
    _spec('text.crlf', 'text', '文本工具', '换行符转换', 'crlf', '编码格式', 'engine.ops:process_text', extra_options={'op': 'crlf'}),
    _spec('text.bom', 'text', '文本工具', 'BOM 添加/移除', 'bom', '编码格式', 'engine.ops:process_text', extra_options={'op': 'bom'}),
    _spec('text.encoding', 'text', '文本工具', '编码转换', 'encoding', '编码格式', 'engine.ops:process_text', extra_options={'op': 'encoding'}),
    _spec('text.split_lines', 'text', '文本工具', '按行数拆分', 'split_lines', '拆分转换', 'engine.ops:process_text', modifies_source=False, extra_options={'op': 'split_lines'}),
    _spec('text.txt2html', 'text', '文本工具', 'TXT→HTML', 'txt2html', '拆分转换', 'engine.ops:process_text', modifies_source=False, extra_options={'op': 'txt2html'}),
    _spec('text.md2html', 'text', '文本工具', 'Markdown→HTML', 'md2html', '拆分转换', 'engine.ops:process_text', modifies_source=False, extra_options={'op': 'md2html'}),
    _spec('text.md2docx', 'text', '文本工具', 'Markdown→Word', 'md2docx', '拆分转换', 'engine.advanced_ops:text_md_to_docx', modifies_source=False, extra_options={'op': 'md2docx'}),
    _spec('text.html2txt', 'text', '文本工具', 'HTML→TXT', 'html2txt', '拆分转换', 'engine.ops:process_text', modifies_source=False, extra_options={'op': 'html2txt'}),
    _spec('text.html2docx', 'text', '文本工具', 'HTML→Word', 'html2docx', '拆分转换', 'engine.advanced_ops:text_html_to_docx', modifies_source=False, extra_options={'op': 'html2docx'}),
    _spec('text.json_fmt', 'text', '文本工具', 'JSON 格式化', 'json_fmt', '编码格式', 'engine.ops:process_text', extra_options={'op': 'json_fmt'}),
    _spec('text.json_csv', 'text', '文本工具', 'JSON→CSV', 'json_csv', '拆分转换', 'engine.advanced_ops:text_json_convert', modifies_source=False, extra_options={'op': 'json_csv', 'json_target': 'csv'}),
    _spec('text.json_txt', 'text', '文本工具', 'JSON→TXT', 'json_txt', '拆分转换', 'engine.advanced_ops:text_json_convert', modifies_source=False, extra_options={'op': 'json_txt', 'json_target': 'txt'}),
    _spec('text.fw_half', 'text', '文本工具', '全角转半角', 'fw_half', '编码格式', 'engine.ops:text_fullwidth_convert', extra_options={'op': 'fw_half'}),
    _spec('text.fw_full', 'text', '文本工具', '半角转全角', 'fw_full', '编码格式', 'engine.ops:text_fullwidth_convert', extra_options={'op': 'fw_full'}),
    _spec('text.fw_punct', 'text', '文本工具', '中文标点统一', 'fw_punct', '编码格式', 'engine.ops:text_fullwidth_convert', extra_options={'op': 'fw_punct'}),
    _spec('text.desensitize', 'text', '文本工具', '敏感信息一键脱敏', 'desensitize', '提取脱敏', 'engine.extra_ops:text_desensitize'),
    _spec('text.extract_entities', 'text', '文本工具', '批量提取联系信息→Excel', 'extract_entities', '提取脱敏', 'engine.extra_ops:text_extract_entities', parallel_safe=False, modifies_source=False),
    _spec('text.line_transform', 'text', '文本工具', '文本行排序/筛选/加前后缀', 'line_transform', '行处理', 'engine.extra_ops:text_line_transform'),

    # ---------------- Image
    _spec('image.convert', 'image', '图片工具', '格式转换', 'convert', '格式压缩', 'engine.ops:process_image', modifies_source=False, expected_exts=_IMG_EXTS, extra_options={'op': 'convert'}),
    _spec('image.compress', 'image', '图片工具', '压缩', 'compress', '格式压缩', 'engine.ops:process_image', expected_exts=_IMG_EXTS, extra_options={'op': 'compress'}),
    _spec('image.compress_kb', 'image', '图片工具', '按目标体积(KB)压缩', 'compress_kb', '格式压缩', 'engine.extra_ops:image_compress_to_kb', expected_exts=_IMG_EXTS),
    _spec('image.resize', 'image', '图片工具', '调整尺寸', 'resize', '编辑裁剪', 'engine.ops:process_image', expected_exts=_IMG_EXTS, extra_options={'op': 'resize'}),
    _spec('image.watermark', 'image', '图片工具', '添加水印', 'watermark', '编辑裁剪', 'engine.ops:process_image', expected_exts=_IMG_EXTS, extra_options={'op': 'watermark'}),
    _spec('image.rotate', 'image', '图片工具', '旋转', 'rotate', '编辑裁剪', 'engine.ops:process_image', expected_exts=_IMG_EXTS, extra_options={'op': 'rotate'}),
    _spec('image.flip', 'image', '图片工具', '翻转', 'flip', '编辑裁剪', 'engine.ops:process_image', expected_exts=_IMG_EXTS, extra_options={'op': 'flip'}),
    _spec('image.crop', 'image', '图片工具', '裁剪', 'crop', '编辑裁剪', 'engine.ops:process_image', expected_exts=_IMG_EXTS, extra_options={'op': 'crop'}),
    _spec('image.trim_border', 'image', '图片工具', '自动裁剪白边', 'trim_border', '编辑裁剪', 'engine.extra_ops:image_trim_border', expected_exts=_IMG_EXTS),
    _spec('image.color', 'image', '图片工具', '颜色模式', 'color', '编辑裁剪', 'engine.ops:process_image', expected_exts=_IMG_EXTS, extra_options={'op': 'color'}),
    _spec('image.split', 'image', '图片工具', '网格分割', 'split', '编辑裁剪', 'engine.ops:process_image', modifies_source=False, expected_exts=_IMG_EXTS, extra_options={'op': 'split'}),
    _spec('image.erase', 'image', '图片工具', '擦除区域', 'erase', '隐私清理', 'engine.advanced_ops:image_erase', expected_exts=_IMG_EXTS),
    _spec('image.strip', 'image', '图片工具', '清空元数据', 'strip', '隐私清理', 'engine.ops:process_image', expected_exts=_IMG_EXTS, extra_options={'op': 'strip'}),

    # ---------------- Rename
    _spec('rename.sequence', 'rename', '重命名工具', '序号编排', 'sequence', '重命名', 'engine.ops:process_rename', parallel_safe=False, extra_options={'mode': 'sequence'}),
    _spec('rename.replace', 'rename', '重命名工具', '查找替换', 'replace', '重命名', 'engine.ops:process_rename', parallel_safe=False, extra_options={'mode': 'replace'}),
    _spec('rename.prefix', 'rename', '重命名工具', '加前后缀', 'prefix', '重命名', 'engine.ops:process_rename', parallel_safe=False, extra_options={'mode': 'prefix'}),
    _spec('rename.add_date', 'rename', '重命名工具', '加日期', 'add_date', '重命名', 'engine.ops:process_rename', parallel_safe=False, extra_options={'mode': 'add_date'}),
    _spec('rename.ext', 'rename', '重命名工具', '扩展名替换', 'ext', '重命名', 'engine.ops:process_rename', parallel_safe=False, extra_options={'mode': 'ext'}),
    _spec('rename.excel', 'rename', '重命名工具', 'Excel 对照表改名(文件)', 'excel', '重命名', 'engine.ops:rename_by_excel_op', parallel_safe=False, extra_options={'mode': 'excel'}),
    _spec('rename.excel_dir', 'rename', '重命名工具', 'Excel 对照表改名(文件夹)', 'excel_dir', '重命名', 'engine.ops:rename_by_excel_op', parallel_safe=False, extra_options={'mode': 'excel_dir'}),
    _spec('rename.dir_seq', 'rename', '重命名工具', '文件夹序号编排', 'dir_seq', '重命名', 'engine.ops:rename_dir_seq_op', parallel_safe=False, extra_options={'mode': 'dir_seq'}),
    _spec('rename.case', 'rename', '重命名工具', '大小写转换', 'case', '重命名', 'engine.ops:process_rename', parallel_safe=False, extra_options={'mode': 'case'}),
    _spec('rename.sanitize', 'rename', '重命名工具', '清理特殊字符', 'sanitize', '重命名', 'engine.ops:process_rename', parallel_safe=False, extra_options={'mode': 'sanitize'}),

    # ---------------- Files
    _spec('files.list', 'files', '文件整理工具', '导出文件清单', 'list', '清单统计', 'engine.ops:process_fileops', parallel_safe=False, modifies_source=False, extra_options={'op': 'list', 'key': 'list'}),
    _spec('files.list_excel', 'files', '文件整理工具', '导出清单到 Excel', 'list_excel', '清单统计', 'engine.ops:files_export_excel', parallel_safe=False, modifies_source=False),
    _spec('files.pack', 'files', '文件整理工具', '打包为 zip', 'pack', '归档分类', 'engine.ops_modules.media_files_ops:files_pack_zip', parallel_safe=False, modifies_source=False),
    _spec('files.unzip', 'files', '文件整理工具', '解压 zip', 'unzip', '归档分类', 'engine.ops:process_zip', parallel_safe=False, modifies_source=False),
    _spec('files.by_ext', 'files', '文件整理工具', '按扩展名分类', 'by_ext', '归档分类', 'engine.ops:process_fileops', parallel_safe=False, extra_options={'op': 'by_ext', 'key': 'by_ext'}),
    _spec('files.by_date', 'files', '文件整理工具', '按日期分类', 'by_date', '归档分类', 'engine.ops:process_fileops', parallel_safe=False, extra_options={'op': 'by_date', 'key': 'by_date'}),
    _spec('files.copy', 'files', '文件整理工具', '复制到多目录', 'copy', '复制创建', 'engine.ops:process_fileops', parallel_safe=False, modifies_source=False, extra_options={'op': 'copy', 'key': 'copy'}),
    _spec('files.merge_src', 'files', '文件整理工具', '多源复制到一处', 'merge_src', '复制创建', 'engine.ops_modules.media_files_ops:files_merge_folders_op', parallel_safe=False, modifies_source=False),
    _spec('files.mkdir', 'files', '文件整理工具', '创建同名文件夹', 'mkdir', '复制创建', 'engine.ops:process_fileops', parallel_safe=False, modifies_source=False, extra_options={'op': 'mkdir', 'key': 'mkdir'}),
    _spec('files.delete', 'files', '文件整理工具', '删除文件(进回收备份区)', 'delete', '清理对比', 'engine.ops:process_fileops', parallel_safe=False, extra_options={'op': 'delete', 'key': 'delete'}),
    _spec('files.delete_dir', 'files', '文件整理工具', '删除文件夹(进回收备份区)', 'delete_dir', '清理对比', 'engine.advanced_ops:files_delete_folder', parallel_safe=False),
    _spec('files.copy_by_excel', 'files', '文件整理工具', 'Excel 清单批量复制', 'copy_by_excel', '复制创建', 'engine.ops_modules.media_files_ops:files_copy_by_excel_op', parallel_safe=False, modifies_source=False),
    _spec('files.create_by_excel', 'files', '文件整理工具', 'Excel 批量创建文件/文件夹', 'create_by_excel', '复制创建', 'engine.ops_modules.media_files_ops:files_create_by_excel_op', parallel_safe=False, modifies_source=False),
    _spec('files.dup_find', 'files', '文件整理工具', '重复文件查找', 'dup_find', '清理对比', 'engine.ops:find_duplicate_files', parallel_safe=False, modifies_source=False),
    _spec('files.dup_clean', 'files', '文件整理工具', '自动清理重复文件', 'dup_clean', '清理对比', 'engine.ops:find_duplicate_files', parallel_safe=False, extra_options={'auto_keep': True}),
    _spec('files.empty_dirs', 'files', '文件整理工具', '清理空文件夹', 'empty_dirs', '清理对比', 'engine.ops:cleanup_empty', parallel_safe=False, extra_options={'empty_mode': 'empty_dirs'}),
    _spec('files.empty_files', 'files', '文件整理工具', '清理空文件', 'empty_files', '清理对比', 'engine.ops:cleanup_empty', parallel_safe=False, extra_options={'empty_mode': 'empty_files'}),
    _spec('files.hash', 'files', '文件整理工具', '文件哈希校验', 'hash', '清单统计', 'engine.ops:file_hasher', parallel_safe=False, modifies_source=False),
    _spec('files.tstats', 'files', '文件整理工具', '文本行统计', 'tstats', '清单统计', 'engine.ops:text_stats', parallel_safe=False, modifies_source=False),
    _spec('files.ts_fixed', 'files', '文件整理工具', '修改时间批改(固定时间)', 'ts_fixed', '归档分类', 'engine.ops:touch_timestamps', parallel_safe=False, extra_options={'mode': 'fixed'}),
    _spec('files.ts_name', 'files', '文件整理工具', '修改时间批改(按文件名日期)', 'ts_name', '归档分类', 'engine.ops:touch_timestamps', parallel_safe=False, extra_options={'mode': 'from_name'}),
    _spec('files.flatten', 'files', '文件整理工具', '目录拍平(提取全部子文件)', 'flatten', '归档分类', 'engine.extra_ops:files_flatten_dir', parallel_safe=False),
    _spec('files.diff_dirs', 'files', '文件整理工具', '双文件夹差异对比', 'diff_dirs', '清理对比', 'engine.extra_ops:files_diff_dirs', parallel_safe=False, modifies_source=False),

    # ---------------- Print & Template
    _spec('print.batch', 'print', '批量打印', '批量打印', 'batch_print', '打印', 'engine.print_ops:print_file', parallel_safe=False, modifies_source=False),
    _spec('template.generate', 'template', '模板批量生成', '生成文档', 'generate', '模板', 'engine.office_ops:generate_template_row', modifies_source=False),
)


def _append_convert_specs() -> tuple[OperationSpec, ...]:
    from engine.convert_modules.dispatch import CONVERTER_SPECS

    specs = []
    for cs in CONVERTER_SPECS:
        is_serial = cs.key in ('office2pdf', 'ppt2img') or cs.key.endswith(
            ('ocr_txt', 'ocr_word', 'ocr_excel', 'ocr_pdf')
        )
        specs.append(
            _spec(
                f'convert.{cs.key}',
                'convert',
                '格式转换',
                cs.label,
                cs.key,
                '离线 OCR' if 'ocr' in cs.key else '格式转换',
                'engine.convert_ops:convert_file',
                hint=cs.hint,
                parallel_safe=not is_serial,
                modifies_source=False,
                expected_exts=cs.exts,
                extra_options={'convert': cs.key, 'op': cs.key},
            )
        )
    return tuple(specs)


OPERATION_SPECS = OPERATION_SPECS + _append_convert_specs()

_BY_ID: dict[str, OperationSpec] = {s.op_id: s for s in OPERATION_SPECS}
_BY_PAGE_TITLE: dict[tuple[str, str], OperationSpec] = {
    (s.page_title, s.title): s for s in OPERATION_SPECS
}
_BY_DOMAIN_KEY: dict[tuple[str, str], OperationSpec] = {
    (s.domain, s.op_key): s for s in OPERATION_SPECS
}
_BY_PAGE_KEY: dict[tuple[str, str], OperationSpec] = {
    (s.page_title, s.op_key): s for s in OPERATION_SPECS
}


def get_operation(op_id: str) -> Optional[OperationSpec]:
    return _BY_ID.get(str(op_id or '').strip())


def find_operation(page_or_domain: str, op_title_or_key: str) -> Optional[OperationSpec]:
    """Resolve an operation by stable op_id, (page_title, title), (domain, key), or (page_title, key)."""
    key = str(op_title_or_key or '').strip()
    if key in _BY_ID:
        return _BY_ID[key]
    scope = str(page_or_domain or '').strip()
    for table in (_BY_PAGE_TITLE, _BY_DOMAIN_KEY, _BY_PAGE_KEY):
        spec = table.get((scope, key))
        if spec is not None:
            return spec
    return None


def list_operations(domain: Optional[str] = None) -> tuple[OperationSpec, ...]:
    if not domain:
        return OPERATION_SPECS
    d = str(domain).strip().lower()
    return tuple(s for s in OPERATION_SPECS if s.domain == d or s.page_title == domain)


def resolve_handler(spec: OperationSpec) -> Callable:
    """Import and return the callable engine handler for an OperationSpec."""
    mod_name, _, attr = spec.handler.partition(':')
    mod = importlib.import_module(mod_name)
    fn = getattr(mod, attr)
    if not spec.extra_options:
        return fn

    extra = dict(spec.extra_options)

    def _wrapped(path, options):
        merged = dict(options or {})
        for k, v in extra.items():
            merged.setdefault(k, v)
        return fn(path, merged)

    return _wrapped


def operation_count() -> int:
    return len(OPERATION_SPECS)


def normalize_preset_ref(preset: dict) -> dict:
    """Ensure saved presets/pipelines carry an optional stable op_id without breaking legacy keys."""
    if not isinstance(preset, dict):
        return {}
    out = dict(preset)
    if not out.get('op_id'):
        page = str(out.get('page') or '')
        op = str(out.get('op') or '')
        spec = find_operation(page, op)
        if spec is not None:
            out['op_id'] = spec.op_id
    return out
