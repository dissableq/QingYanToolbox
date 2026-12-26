# -*- coding: utf-8 -*-
"""Declarative registry for all MainWindow navigation pages and dock shortcuts."""
from __future__ import annotations

from dataclasses import dataclass
from typing import Callable, Optional


@dataclass(frozen=True)
class PageSpec:
    page_id: str
    title: str
    section: str
    icon: str
    loader: Optional[Callable[[], type]] = None
    pinned_label: str = ''
    pinned_order: int = 999


def _load_word():
    from app.pages.feature_pages import WordPage
    return WordPage


def _load_excel():
    from app.pages.feature_pages import ExcelPage
    return ExcelPage


def _load_ppt():
    from app.pages.feature_pages import PptPage
    return PptPage


def _load_pdf():
    from app.pages.feature_pages import PdfPage
    return PdfPage


def _load_text():
    from app.pages.feature_pages import TextPage
    return TextPage


def _load_image():
    from app.pages.feature_pages import ImagePage
    return ImagePage


def _load_rename():
    from app.pages.feature_pages import RenamePage
    return RenamePage


def _load_files():
    from app.pages.feature_pages import FilesPage
    return FilesPage


def _load_print():
    from app.pages.print_page import PrintPage
    return PrintPage


def _load_convert():
    from app.pages.convert_page import ConvertPage
    return ConvertPage


def _load_template():
    from app.pages.feature_pages import TemplatePage
    return TemplatePage


def _load_office_templates():
    from app.pages.special_pages import OfficeTemplatesPage
    return OfficeTemplatesPage


def _load_merge():
    from app.pages.special_pages import MergePage
    return MergePage


def _load_tools():
    from app.pages.special_pages import ToolsPage
    return ToolsPage


def _load_records():
    from app.pages.special_pages import RecordsPage
    return RecordsPage


def _load_trash():
    from app.pages.special_pages import TrashPage
    return TrashPage


def _load_pipeline():
    from app.pages.special_pages import PipelinePage
    return PipelinePage


def _load_unified():
    from app.pages.unified_page import UnifiedPage
    return UnifiedPage


def _load_help():
    from app.pages.special_pages import HelpPage
    return HelpPage


def _load_settings():
    from app.pages.special_pages import SettingsPage
    return SettingsPage


def _load_about():
    from app.pages.special_pages import AboutPage
    return AboutPage


def _load_ai():
    from app.pages.ai_page import AiWorkbenchPage
    return AiWorkbenchPage


# Exact order preserves existing 23-page indices and shortcut contracts.
PAGE_SPECS: tuple[PageSpec, ...] = (
    PageSpec('home', '首页', '', 'home', None),
    PageSpec('word', 'Word 工具', '文档与媒体', 'word', _load_word),
    PageSpec('excel', 'Excel 工具', '文档与媒体', 'excel', _load_excel),
    PageSpec('ppt', 'PPT 工具', '文档与媒体', 'ppt', _load_ppt),
    PageSpec('pdf', 'PDF 工具', '文档与媒体', 'pdf', _load_pdf),
    PageSpec('text', '文本工具', '文档与媒体', 'text', _load_text),
    PageSpec('image', '图片工具', '文档与媒体', 'image', _load_image),
    PageSpec('rename', '重命名工具', '整理与批处理', 'rename', _load_rename),
    PageSpec('files', '文件整理工具', '整理与批处理', 'files', _load_files),
    PageSpec('print', '批量打印', '整理与批处理', 'print', _load_print),
    PageSpec('convert', '格式转换', '整理与批处理', 'convert', _load_convert, '格式转换', 3),
    PageSpec('template', '模板批量生成', '整理与批处理', 'template', _load_template),
    PageSpec('office_templates', '办公模板库', '整理与批处理', 'template', _load_office_templates),
    PageSpec('merge', '合并与拆分', '整理与批处理', 'merge', _load_merge),
    PageSpec('tools', '辅助工具', '整理与批处理', 'tools', _load_tools),
    PageSpec('records', '任务台账', '记录与流程', 'records', _load_records),
    PageSpec('trash', '回收站', '记录与流程', 'trash', _load_trash),
    PageSpec('pipeline', '任务流水线', '记录与流程', 'pipeline', _load_pipeline, '流水线', 4),
    PageSpec('unified', '统一替换', '记录与流程', 'unified', _load_unified, '统一替换', 2),
    PageSpec('help', '帮助中心', '系统', 'help', _load_help),
    PageSpec('settings', '全局设置', '系统', 'settings', _load_settings),
    PageSpec('about', '关于', '系统', 'about', _load_about),
    PageSpec('ai', 'AI 智能工作台', '智能助手', 'ai', _load_ai, 'AI 工作台', 1),
)


def section_headers(specs: tuple[PageSpec, ...] = PAGE_SPECS) -> dict[int, str]:
    """Derive {row_index: section_title} dynamically from ordered PageSpecs."""
    headers: dict[int, str] = {}
    prev = ''
    for idx, spec in enumerate(specs):
        if spec.section and spec.section != prev:
            headers[idx] = spec.section
        prev = spec.section
    return headers


def pinned_definitions(specs: tuple[PageSpec, ...] = PAGE_SPECS) -> tuple[tuple[int, str, str], ...]:
    """Derive pinned dock tuples (page_idx, label, icon) dynamically."""
    items = [
        (spec.pinned_order, idx, spec.pinned_label, spec.icon)
        for idx, spec in enumerate(specs)
        if spec.pinned_label
    ]
    items.sort(key=lambda t: (t[0], t[1]))
    return tuple((idx, label, icon) for _ord, idx, label, icon in items)


def page_titles(specs: tuple[PageSpec, ...] = PAGE_SPECS) -> tuple[tuple[str, None], ...]:
    return tuple((spec.title, None) for spec in specs)


def find_page_index(title_or_id: str, specs: tuple[PageSpec, ...] = PAGE_SPECS) -> int:
    for idx, spec in enumerate(specs):
        if spec.title == title_or_id or spec.page_id == title_or_id:
            return idx
    return -1
