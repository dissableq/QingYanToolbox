# -*- coding: utf-8 -*-
"""青雁批量工具箱 — 九大核心功能页向后兼容导出门面。

各功能页已拆分为 app.pages.features 包下的独立模块；本文件保留旧有导出路径
以兼容现有代码、插件及测试。
"""
from __future__ import annotations

from app.pages.base import make_combo as _combo
from app.pages.features import (
    ExcelPage,
    FilesPage,
    ImagePage,
    PdfPage,
    PptPage,
    RenamePage,
    TemplatePage,
    TextPage,
    WordPage,
)

__all__ = [
    '_combo',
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
