# -*- coding: utf-8 -*-
"""青雁批量工具箱 — 九大核心功能页子包。"""
from __future__ import annotations

from app.pages.features.excel_page import ExcelPage
from app.pages.features.files_page import FilesPage
from app.pages.features.image_page import ImagePage
from app.pages.features.pdf_page import PdfPage
from app.pages.features.ppt_page import PptPage
from app.pages.features.rename_page import RenamePage
from app.pages.features.template_page import TemplatePage
from app.pages.features.text_page import TextPage
from app.pages.features.word_page import WordPage

__all__ = [
    'WordPage',
    'ExcelPage',
    'PptPage',
    'PdfPage',
    'TextPage',
    'ImagePage',
    'RenamePage',
    'FilesPage',
    'TemplatePage',
]
