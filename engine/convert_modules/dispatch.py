# -*- coding: utf-8 -*-
"""青雁批量工具箱 — 格式转换统一分发器与扩展名支持表。"""
from __future__ import annotations

from engine.convert_modules.com_session import IMG_EXTS, OFFICE_EXTS
from engine.convert_modules.office_export import (
    convert_office_to_pdf,
    convert_ppt_to_images,
    convert_ppt_to_text,
    convert_word_to_html,
    convert_word_to_md,
    convert_word_to_text,
)
from engine.convert_modules.pdf_export import (
    convert_pdf_to_excel,
    convert_pdf_to_html,
    convert_pdf_to_images,
    convert_pdf_to_ppt,
    convert_pdf_to_text,
    convert_pdf_to_word,
)
from engine.convert_modules.table_doc_export import (
    convert_csv_to_excel,
    convert_excel_to_csv,
    convert_excel_to_html,
    convert_excel_to_json,
    convert_excel_to_word,
    convert_html_to_word,
    convert_image_to_pdf,
    convert_image_to_word,
    convert_text_to_word,
)
from engine.core import FileResult
from engine.ops import TXT_EXTS


def _ocr_convert(fn_name: str):
    def _runner(path: str, options: dict) -> FileResult:
        from engine import ocr_ops
        return getattr(ocr_ops, fn_name)(path, options)
    return _runner


CONVERTERS = {
    'office2pdf': convert_office_to_pdf,
    'pdf2word': convert_pdf_to_word,
    'pdf2img': convert_pdf_to_images,
    'pdf2txt': convert_pdf_to_text,
    'pdf2html': convert_pdf_to_html,
    'word2txt': convert_word_to_text,
    'word2html': convert_word_to_html,
    'excel2csv': convert_excel_to_csv,
    'excel2html': convert_excel_to_html,
    'ppt2txt': convert_ppt_to_text,
    'ppt2img': convert_ppt_to_images,
    'img2pdf': convert_image_to_pdf,
    'txt2word': convert_text_to_word,
    'pdf2excel': convert_pdf_to_excel,
    'csv2excel': convert_csv_to_excel,
    'excel2word': convert_excel_to_word,
    'excel2json': convert_excel_to_json,
    'word2md': convert_word_to_md,
    'html2word': convert_html_to_word,
    'img2word': convert_image_to_word,
    'pdf2ppt': convert_pdf_to_ppt,
    'img_ocr_txt': _ocr_convert('ocr_file_to_txt'),
    'img_ocr_word': _ocr_convert('ocr_file_to_docx'),
    'img_ocr_excel': _ocr_convert('ocr_file_to_excel'),
    'img_ocr_pdf': _ocr_convert('ocr_file_to_searchable_pdf'),
    'pdf_ocr_txt': _ocr_convert('ocr_file_to_txt'),
    'pdf_ocr_word': _ocr_convert('ocr_file_to_docx'),
    'pdf_ocr_excel': _ocr_convert('ocr_file_to_excel'),
    'pdf_ocr_pdf': _ocr_convert('ocr_file_to_searchable_pdf'),
}


def convert_file(path: str, options: dict) -> FileResult:
    """按 options['convert'] 路由到具体转换器。"""
    key = options.get('convert') or options.get('op')
    fn = CONVERTERS.get(key)
    if fn is None:
        return FileResult(path, 'fail', f'未知转换类型 {key!r}')
    return fn(path, options)


# 供 UI 显示: 每个转换方向适用的源扩展名(用于页面提示与守卫)
def supported_exts(convert_key: str) -> tuple:
    if convert_key in ('office2pdf',):
        return tuple(sorted(OFFICE_EXTS))
    if convert_key in ('pdf2word', 'pdf2img', 'pdf2txt', 'pdf2html'):
        return ('.pdf',)
    if convert_key in ('word2txt',):
        return ('.docx', '.docm', '.doc', '.wps')
    if convert_key == 'word2html':
        return ('.docx', '.docm')
    if convert_key in ('excel2csv',):
        return ('.xlsx', '.xlsm', '.xls', '.et')
    if convert_key == 'excel2html':
        return ('.xlsx', '.xlsm', '.xls', '.et')
    if convert_key in ('ppt2txt', 'ppt2img'):
        return ('.pptx', '.pptm', '.ppt', '.dps')
    if convert_key == 'img2pdf':
        return tuple(sorted(IMG_EXTS))
    if convert_key == 'txt2word':
        return tuple(sorted(TXT_EXTS)) + ('.md', '.ini', '.yaml', '.yml')
    if convert_key == 'pdf2excel':
        return ('.pdf',)
    if convert_key == 'csv2excel':
        return ('.csv', '.tsv', '.txt')
    if convert_key == 'excel2word':
        return ('.xlsx', '.xlsm', '.xls', '.et')
    if convert_key == 'excel2json':
        return ('.xlsx', '.xlsm', '.xls', '.et')
    if convert_key == 'word2md':
        return ('.docx', '.docm')
    if convert_key == 'html2word':
        return ('.html', '.htm')
    if convert_key == 'img2word':
        return tuple(sorted(IMG_EXTS))
    if convert_key == 'pdf2ppt':
        return ('.pdf',)
    if convert_key in ('img_ocr_txt', 'img_ocr_word', 'img_ocr_excel', 'img_ocr_pdf'):
        return tuple(sorted(IMG_EXTS))
    if convert_key in ('pdf_ocr_txt', 'pdf_ocr_word', 'pdf_ocr_excel', 'pdf_ocr_pdf'):
        return ('.pdf',)
    return ()
