# -*- coding: utf-8 -*-
"""青雁批量工具箱 — 格式转换声明式注册表与统一分发器。"""
from __future__ import annotations

from dataclasses import dataclass
from typing import Callable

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


@dataclass(frozen=True)
class ConverterSpec:
    key: str
    label: str
    hint: str
    source_hint: str
    exts: tuple[str, ...]
    handler: Callable


def _ocr_convert(fn_name: str):
    def _runner(path: str, options: dict) -> FileResult:
        from engine import ocr_ops
        return getattr(ocr_ops, fn_name)(path, options)
    return _runner


_ALL_IMG_EXTS = tuple(sorted(IMG_EXTS))
_ALL_OFFICE_EXTS = tuple(sorted(OFFICE_EXTS))
_ALL_TXT_EXTS = tuple(sorted(TXT_EXTS)) + ('.md', '.ini', '.yaml', '.yml')
_EXCEL_SRC_EXTS = ('.xlsx', '.xlsm', '.xls', '.et')
_PPT_SRC_EXTS = ('.pptx', '.pptm', '.ppt', '.dps')

CONVERTER_SPECS: tuple[ConverterSpec, ...] = (
    ConverterSpec('office2pdf', 'Office → PDF', '把 Word / Excel / PPT 转成 PDF，版式不变，方便传阅', '源文件：.docx .doc .xlsx .xls .pptx .ppt 等', _ALL_OFFICE_EXTS, convert_office_to_pdf),
    ConverterSpec('pdf2word', 'PDF → Word', '把 PDF 转成可编辑的 Word 文档（文字、标题、加粗都会保留）', '源文件：.pdf', ('.pdf',), convert_pdf_to_word),
    ConverterSpec('pdf2img', 'PDF → 图片', '把 PDF 每一页转成 PNG 图片', '源文件：.pdf', ('.pdf',), convert_pdf_to_images),
    ConverterSpec('pdf2txt', 'PDF → TXT', '抽取 PDF 里的纯文字', '源文件：.pdf', ('.pdf',), convert_pdf_to_text),
    ConverterSpec('pdf2html', 'PDF → HTML', '把 PDF 转成网页，保留标题层级和居中排版', '源文件：.pdf', ('.pdf',), convert_pdf_to_html),
    ConverterSpec('word2txt', 'Word → TXT', '抽取 Word 里的文字（含表格内容）', '源文件：.docx .doc', ('.docx', '.docm', '.doc', '.wps'), convert_word_to_text),
    ConverterSpec('word2html', 'Word → HTML', '把 Word 转成网页，保留标题层级和表格', '源文件：.docx', ('.docx', '.docm'), convert_word_to_html),
    ConverterSpec('excel2csv', 'Excel → CSV', '把 Excel 首个工作表转成 CSV（Excel 可直接打开）', '源文件：.xlsx .xls', _EXCEL_SRC_EXTS, convert_excel_to_csv),
    ConverterSpec('excel2html', 'Excel → HTML', '把 Excel 全部工作表转成一个网页表格', '源文件：.xlsx', _EXCEL_SRC_EXTS, convert_excel_to_html),
    ConverterSpec('ppt2txt', 'PPT → TXT', '抽取 PPT 每页的文字', '源文件：.pptx .ppt', _PPT_SRC_EXTS, convert_ppt_to_text),
    ConverterSpec('ppt2img', 'PPT → 图片', '把 PPT 每一页转成 PNG 图片（需要本机装有 Office/WPS）', '源文件：.pptx .ppt', _PPT_SRC_EXTS, convert_ppt_to_images),
    ConverterSpec('img2pdf', '图片 → PDF', '把图片转成 PDF（原图尺寸，一页一图）', '源文件：.png .jpg .bmp .webp 等', _ALL_IMG_EXTS, convert_image_to_pdf),
    ConverterSpec('txt2word', '文本 → Word', '把 TXT/Markdown 等文本转成可编辑的 Word 文档', '源文件：.txt .md .json 等文本', _ALL_TXT_EXTS, convert_text_to_word),
    ConverterSpec('pdf2excel', 'PDF → Excel', '识别 PDF 里的表格，转成可编辑的 Excel（每页一个工作表）', '源文件：.pdf（带边框线的表格）', ('.pdf',), convert_pdf_to_excel),
    ConverterSpec('csv2excel', 'CSV → Excel', '把 CSV/TSV 转成 Excel，表头加粗并冻结首行', '源文件：.csv .tsv', ('.csv', '.tsv', '.txt'), convert_csv_to_excel),
    ConverterSpec('excel2word', 'Excel → Word', '把 Excel 每个工作表转成 Word 里的表格，可继续编辑', '源文件：.xlsx', _EXCEL_SRC_EXTS, convert_excel_to_word),
    ConverterSpec('excel2json', 'Excel → JSON', '按表头把 Excel 转成 JSON 对象数组（全部工作表）', '源文件：.xlsx', _EXCEL_SRC_EXTS, convert_excel_to_json),
    ConverterSpec('word2md', 'Word → Markdown', '把 Word 转成 Markdown，保留标题层级、粗体/斜体和表格', '源文件：.docx', ('.docx', '.docm'), convert_word_to_md),
    ConverterSpec('html2word', 'HTML → Word', '把网页 HTML 转成 Word 文档，保留标题层级', '源文件：.html .htm', ('.html', '.htm'), convert_html_to_word),
    ConverterSpec('img2word', '图片 → Word', '把图片插入 Word 文档生成图文文件（图片内的文字不会自动识别）', '源文件：.png .jpg .bmp .webp 等', _ALL_IMG_EXTS, convert_image_to_word),
    ConverterSpec('pdf2ppt', 'PDF → PPT', '把 PDF 每一页贴进 PPT（16:9 居中），保持页面外观，页内文字为图片', '源文件：.pdf', ('.pdf',), convert_pdf_to_ppt),
    ConverterSpec('img_ocr_txt', '图片 → TXT (离线 OCR)', '离线识别图片里的中英文文字，导出纯文本（零联网）', '源文件：.png .jpg .bmp .webp .tif 等', _ALL_IMG_EXTS, _ocr_convert('ocr_file_to_txt')),
    ConverterSpec('img_ocr_word', '图片 → Word (离线 OCR)', '离线识别图片中的文字与表格，还原段落、标题及真实可编辑 Word 表格（可选 AI 视觉高精度模式）', '源文件：.png .jpg .bmp .webp .tif 等', _ALL_IMG_EXTS, _ocr_convert('ocr_file_to_docx')),
    ConverterSpec('img_ocr_excel', '图片 → Excel (离线 OCR)', '离线识别图片中的有线/无线表格并导出可编辑 Excel（支持合并单元格与数值转换，可选 AI 视觉模式）', '源文件：.png .jpg .bmp .webp .tif 等', _ALL_IMG_EXTS, _ocr_convert('ocr_file_to_excel')),
    ConverterSpec('img_ocr_pdf', '图片 → 双层可搜索 PDF (离线 OCR)', '保留原图画质并叠加隐藏中文可检索文字层，PDF 可直接选中复制与全文搜索（零联网）', '源文件：.png .jpg .bmp .webp .tif 等', _ALL_IMG_EXTS, _ocr_convert('ocr_file_to_searchable_pdf')),
    ConverterSpec('pdf_ocr_txt', '扫描 PDF → TXT (离线 OCR)', '离线识别扫描件 PDF 每页文字，导出纯文本（支持纠偏与去灰底，零联网）', '源文件：.pdf', ('.pdf',), _ocr_convert('ocr_file_to_txt')),
    ConverterSpec('pdf_ocr_word', '扫描 PDF → Word (离线 OCR)', '离线识别扫描件 PDF 每页文字与表格，还原段落、标题层级及可编辑 Word 表格（可选 AI 视觉模式）', '源文件：.pdf', ('.pdf',), _ocr_convert('ocr_file_to_docx')),
    ConverterSpec('pdf_ocr_excel', '扫描 PDF → Excel (离线 OCR)', '离线识别扫描件 PDF 中的有线/无线表格并生成可编辑 Excel（支持跨页同表自动合并与可选 AI 视觉模式）', '源文件：.pdf', ('.pdf',), _ocr_convert('ocr_file_to_excel')),
    ConverterSpec('pdf_ocr_pdf', '扫描 PDF → 双层可搜索 PDF (离线 OCR)', '保留扫描件原始版面并叠加隐藏可检索文字层，支持选中复制与全文搜索（零联网）', '源文件：.pdf', ('.pdf',), _ocr_convert('ocr_file_to_searchable_pdf')),
)

_SPEC_BY_KEY: dict[str, ConverterSpec] = {s.key: s for s in CONVERTER_SPECS}
CONVERTERS: dict[str, Callable] = {s.key: s.handler for s in CONVERTER_SPECS}
CONVERT_LIST: tuple[tuple[str, str, str, str], ...] = tuple(
    (s.label, s.key, s.hint, s.source_hint) for s in CONVERTER_SPECS
)


def convert_file(path: str, options: dict) -> FileResult:
    """按 options['convert'] 路由到具体转换器。"""
    key = options.get('convert') or options.get('op')
    fn = CONVERTERS.get(key)
    if fn is None:
        return FileResult(path, 'fail', f'未知转换类型 {key!r}')
    return fn(path, options)


def supported_exts(convert_key: str) -> tuple:
    spec = _SPEC_BY_KEY.get(convert_key)
    return spec.exts if spec is not None else ()
