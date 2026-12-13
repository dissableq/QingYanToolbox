# -*- coding: utf-8 -*-
"""青雁批量工具箱 — 特殊页面兼容聚合入口。

实体已按职责拆分至 `app/pages/special/` 子包:
- helpers: _to_int / _rec_files / _section_header / page_index
- home_page / merge_page / tools_page / records_page
- trash_page / pipeline_page / settings_page / info_pages
"""
from app.pages.special.helpers import (
    _rec_files,
    _section_header,
    _to_int,
    page_index,
)
from app.pages.special.home_page import HomePage
from app.pages.special.info_pages import (
    AboutPage,
    HelpPage,
    OfficeTemplatesPage,
)
from app.pages.special.merge_page import FileDropList, MergePage
from app.pages.special.pipeline_page import PipelinePage
from app.pages.special.records_page import RecordsPage
from app.pages.special.settings_page import SettingsPage
from app.pages.special.tools_page import ToolsPage
from app.pages.special.trash_page import TrashPage

__all__ = [
    '_to_int',
    '_rec_files',
    '_section_header',
    'page_index',
    'HomePage',
    'FileDropList',
    'MergePage',
    'ToolsPage',
    'RecordsPage',
    'TrashPage',
    'PipelinePage',
    'SettingsPage',
    'HelpPage',
    'AboutPage',
    'OfficeTemplatesPage',
]
