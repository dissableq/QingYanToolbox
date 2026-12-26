# -*- coding: utf-8 -*-
"""青雁批量工具箱 — 帮助中心、关于与办公模板库页面。"""
from __future__ import annotations

import os

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (QFileDialog, QFormLayout, QFrame,
                               QGridLayout, QHBoxLayout, QHeaderView, QLabel,
                               QLineEdit, QMessageBox, QPushButton,
                               QScrollArea, QTableWidget, QTableWidgetItem,
                               QTabWidget, QVBoxLayout, QWidget)

from app import icons
from app.design import PageHeader
from app.layouts import WrapRow
from app.page_registry import PAGE_SPECS
from app.pages.base import make_combo
from app.pages.special.helpers import page_index
from app.ui_utils import open_local_path
from engine.registry import operation_count
from engine.version import APP_VERSION


class HelpPage(QWidget):
    """快速入门、快捷键与常见问题说明页面。"""
    title = '帮助中心'

    def __init__(self, parent_main):
        super().__init__()
        self.main = parent_main
        v = QVBoxLayout(self)
        v.setContentsMargins(24, 18, 24, 16)
        v.setSpacing(12)
        self._page_header = PageHeader(
            '帮助中心', 'help',
            '三步快速上手、全局快捷键、常见问题答疑与本机数据路径管理。',
            self.main.theme,
        )
        v.addWidget(self._page_header)
        tabs = QTabWidget()

        quick_scroll = QScrollArea()
        quick_scroll.setWidgetResizable(True)
        quick_scroll.setFrameShape(QFrame.NoFrame)
        quick = QWidget()
        qv = QVBoxLayout(quick)
        qv.setContentsMargins(4, 4, 4, 4)
        qv.setSpacing(10)
        for num, stitle, sdesc in (
            ('1', '选功能', '按 Ctrl+K 随时呼出全局命令面板，或在首页点击卡片/分类标签（Ctrl+F 筛选列表）'),
            ('2', '选文件', '点击「添加文件 / 添加文件夹」或直接拖入窗口；可展开文件清单预览并按扩展名、大小或日期过滤'),
            ('3', '预览并执行', '参数区仅显示当前操作所需项；可先预览结果核对后执行，或按 Ctrl+Enter 快捷开始，完成后可打开目录或撤销'),
        ):
            sc = QFrame()
            sc.setProperty('subtleCard', True)
            sh = QHBoxLayout(sc)
            sh.setContentsMargins(14, 12, 14, 12)
            sh.setSpacing(12)
            badge = QLabel(num)
            badge.setProperty('role', 'stepNum')
            badge.setAlignment(Qt.AlignCenter)
            sh.addWidget(badge, 0, Qt.AlignTop)
            tc = QVBoxLayout()
            tc.setContentsMargins(0, 0, 0, 0)
            tc.setSpacing(3)
            tl = QLabel(stitle)
            tl.setProperty('role', 'section')
            dl = QLabel(sdesc)
            dl.setProperty('role', 'muted')
            dl.setWordWrap(True)
            tc.addWidget(tl)
            tc.addWidget(dl)
            sh.addLayout(tc, 1)
            qv.addWidget(sc)

        for card_title, lines in (
            ('离线 OCR 与 AI 智能工作台',
             '· 「格式转换」内置本地离线 RapidOCR，支持扫描件 PDF 和图片直接识别为 TXT / 可编辑 Word\n'
             '· 「AI 智能工作台」支持直接输入大白话需求执行（混合内置工具编排 + AST 安全沙箱），直出 Word/Excel/PPT/PDF 与整理后的文件'),
            ('安全后悔药与效率技巧',
             '· 就地修改自动保存到原文件旁“备份”文件夹；任务结果条可一键「打开输出目录」或「撤销本次操作」\n'
             '· 删除类操作进入「回收站」可随时恢复；重命名与统一替换可在「任务台账」里撤销\n'
             '· 点击首页卡片星标加入收藏，点击「方案」菜单保存/载入命名参数方案，「任务流水线」可串联多步自动执行'),
        ):
            c = QFrame()
            c.setProperty('surfaceCard', True)
            cl = QVBoxLayout(c)
            cl.setContentsMargins(16, 12, 16, 12)
            cl.setSpacing(6)
            ct = QLabel(card_title)
            ct.setProperty('role', 'section')
            cb = QLabel(lines)
            cb.setProperty('role', 'muted')
            cb.setWordWrap(True)
            cl.addWidget(ct)
            cl.addWidget(cb)
            qv.addWidget(c)
        qv.addStretch(1)
        quick_scroll.setWidget(quick)
        tabs.addTab(quick_scroll, '快速入门')

        keys = QWidget()
        kv = QVBoxLayout(keys)
        ktable = QTableWidget(6, 2)
        ktable.setHorizontalHeaderLabels(('快捷键', '功能'))
        ktable.verticalHeader().setVisible(False)
        ktable.setShowGrid(False)
        ktable.setAlternatingRowColors(True)
        ktable.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        ktable.setColumnWidth(0, 220)
        ktable.setEditTriggers(QTableWidget.NoEditTriggers)
        for r, (k, d) in enumerate((
                ('Ctrl+K', '打开全局命令面板（秒搜全部工具/页面/操作）'),
                ('Ctrl+F', '跳转到首页并聚焦搜索框'),
                ('Ctrl+1 ~ Ctrl+9, Ctrl+0', '跳转到第 1~10 个页面'),
                ('Ctrl+L', '打开任务台账'),
                ('Ctrl+Enter', '在功能页/统一替换/AI 工作台直接执行任务'),
                ('F1', '打开本帮助中心'))):
            ktable.setItem(r, 0, QTableWidgetItem(k))
            ktable.setItem(r, 1, QTableWidgetItem(d))
        kv.addWidget(ktable)
        tabs.addTab(keys, '快捷键')

        faq_scroll = QScrollArea()
        faq_scroll.setWidgetResizable(True)
        faq_scroll.setFrameShape(QFrame.NoFrame)
        faq = QWidget()
        fv = QVBoxLayout(faq)
        fv.setContentsMargins(4, 4, 4, 4)
        fv.setSpacing(10)
        for q_txt, a_txt in (
            ('Q: 需要联网吗？', '日常全部批量处理与内置离线 OCR 完全不需要联网。仅当你主动在「AI 智能工作台」配置远程 API 并发起任务时才会按需访问所配接口（接本地 Ollama 全程不出本机）。'),
            ('Q: 为什么有些文件显示「跳过」？', '跳过表示该文件无需处理（例如未匹配到目标内容或已是目标编码），不是错误。'),
            ('Q: 处理会破坏原文件吗？', '选择「输出目录」则原文件保持不动；就地修改前会自动保存到原文件旁“备份”文件夹，重命名与删除均支持撤销或从回收备份区恢复。'),
            ('Q: 扫描件 PDF 或图片能识别文字吗？', '可以。内置 RapidOCR 本地离线识别引擎，在「格式转换」中选择「扫描 PDF 转 Word / TXT (离线 OCR)」或「图片转 Word / TXT (离线 OCR)」即可纯本地识别。'),
            ('Q: 支持 .doc / .xls / .ppt 老格式吗？', '建议先在 Office / WPS 中另存为 .docx / .xlsx / .pptx 现代格式以获得完整功能支持。'),
            ('Q: 参数每次都要重填吗？', '不需要。执行过的参数会自动记忆，也可通过「方案」菜单保存为命名方案随时一键载入。'),
        ):
            fc = QFrame()
            fc.setProperty('surfaceCard', True)
            fl = QVBoxLayout(fc)
            fl.setContentsMargins(16, 12, 16, 12)
            fl.setSpacing(4)
            ql = QLabel(q_txt)
            ql.setProperty('role', 'section')
            al = QLabel(a_txt)
            al.setProperty('role', 'muted')
            al.setWordWrap(True)
            fl.addWidget(ql)
            fl.addWidget(al)
            fv.addWidget(fc)
        fv.addStretch(1)
        faq_scroll.setWidget(faq)
        tabs.addTab(faq_scroll, '常见问题')

        data_tab = QWidget()
        dv = QVBoxLayout(data_tab)
        dcard = QFrame()
        dcard.setProperty('surfaceCard', True)
        dcl = QVBoxLayout(dcard)
        dcl.setContentsMargins(18, 16, 18, 16)
        dcl.setSpacing(10)
        datal = QLabel(
            '全部数据保存在本机（零联网）:\n\n'
            f'  任务台账: {self.main.RECORDS_DIR}\n'
            f'  回收备份区: {self.main.TRASH_DIR}\n'
            f'  收藏夹 / 参数方案 / 窗口状态: {self.main.APP_DATA_DIR}\n'
            '  就地修改备份: 原文件旁“备份”文件夹\n\n'
            '提示: 定期复制上述数据目录即可完整备份使用习惯与历史台账；卸载软件不会删除这些目录。')
        datal.setWordWrap(True)
        datal.setTextInteractionFlags(Qt.TextSelectableByMouse)
        dcl.addWidget(datal)
        self._help_open_btn = QPushButton('打开数据目录')
        self._help_open_btn.setIcon(icons.get_icon('folder_open', 14, self.main.theme.ACCENT_BRIGHT))
        self._help_open_btn.setCursor(Qt.PointingHandCursor)
        self._help_open_btn.clicked.connect(
            lambda: open_local_path(self.main.APP_DATA_DIR, parent=self, app_name=self.main.APP_NAME, ensure_dir=True))
        dcl.addWidget(self._help_open_btn, 0, Qt.AlignLeft)
        dv.addWidget(dcard)
        dv.addStretch(1)
        tabs.addTab(data_tab, '数据与备份')

        v.addWidget(tabs, 1)

    def refresh_theme_icons(self):
        if hasattr(self, '_help_open_btn'):
            self._help_open_btn.setIcon(
                icons.get_icon('folder_open', 14, self.main.theme.ACCENT_BRIGHT))


class AboutPage(QWidget):
    """应用版本与开源许可信息页面。"""
    title = '关于'

    def __init__(self, parent_main=None):
        super().__init__()
        self.main = parent_main
        from app.theme import Theme
        th = parent_main.theme if parent_main is not None else Theme()
        ver = parent_main.APP_VERSION if parent_main is not None else APP_VERSION
        v = QVBoxLayout(self)
        v.setContentsMargins(24, 18, 24, 16)
        v.setSpacing(12)

        hero = QFrame()
        hero.setProperty('surfaceCard', True)
        hl = QHBoxLayout(hero)
        hl.setContentsMargins(22, 20, 22, 20)
        hl.setSpacing(16)
        self._about_emblem = QLabel()
        self._about_emblem.setFixedSize(56, 56)
        self._about_emblem.setPixmap(
            icons.get_medallion_pixmap('brand', 56, 28, th.ACCENT_SOFT, th.ACCENT_BRIGHT, 16))
        hl.addWidget(self._about_emblem, 0, Qt.AlignTop)

        hcol = QVBoxLayout()
        hcol.setSpacing(6)
        trow = QHBoxLayout()
        trow.setSpacing(10)
        cap = QLabel('青雁批量工具箱')
        cap.setProperty('role', 'title')
        vpill = QLabel(f'v{ver}')
        vpill.setProperty('role', 'accentTag')
        trow.addWidget(cap)
        trow.addWidget(vpill)
        trow.addStretch(1)
        self.check_update_btn = QPushButton('检查更新', hero)
        self.check_update_btn.setObjectName('aboutCheckUpdateBtn')
        self.check_update_btn.setProperty('accent', True)
        self.check_update_btn.setIcon(icons.get_icon('refresh', 14, '#FFFFFF'))
        self.check_update_btn.setCursor(Qt.PointingHandCursor)
        self.check_update_btn.setToolTip('检查 GitHub 新版本（自动选择直连或国内公益加速代理）')
        self.check_update_btn.clicked.connect(
            lambda: self.main.check_updates() if self.main is not None and hasattr(self.main, 'check_updates') else None
        )
        trow.addWidget(self.check_update_btn)
        hcol.addLayout(trow)

        sub = QLabel('面向 Windows 的免费、离线优先桌面批量处理与 AI 自主执行工作台。')
        sub.setProperty('role', 'muted')
        sub.setWordWrap(True)
        hcol.addWidget(sub)

        page_cnt = len(getattr(parent_main, 'pages', ()) or ()) or len(PAGE_SPECS)
        op_cnt = operation_count()
        pills = WrapRow()
        for tag in (f'{page_cnt} 个功能模块', f'{op_cnt} 项离线操作', '内置 RapidOCR 离线识别', 'AGPL-3.0 开源'):
            pl = QLabel(tag)
            pl.setProperty('role', 'pill')
            pills.addWidget(pl)
        hcol.addLayout(pills)
        hl.addLayout(hcol, 1)
        v.addWidget(hero)

        grid = QGridLayout()
        grid.setSpacing(10)
        for idx, (pt, pd) in enumerate((
            ('永久免费开源', '无会员、无广告、无功能限制，全部源代码公开可审阅。'),
            ('离线优先零联网', '日常批量处理、RapidOCR 与本地 Ollama 均完全在您本机运行，不上传任何文档。'),
            ('安全可回退', '预览计划、原文件旁独立版本备份、任务台账撤销与回收备份区多重防护。'),
            ('全能工具生态', '涵盖 Word / Excel / PPT / PDF / 图片 / 文本 / 重命名 / 整理、流水线与 AI 工作台。'),
        )):
            pc = QFrame()
            pc.setProperty('surfaceCard', True)
            pl = QVBoxLayout(pc)
            pl.setContentsMargins(16, 14, 16, 14)
            pl.setSpacing(5)
            tl = QLabel(pt)
            tl.setProperty('role', 'section')
            dl = QLabel(pd)
            dl.setProperty('role', 'muted')
            dl.setWordWrap(True)
            pl.addWidget(tl)
            pl.addWidget(dl)
            grid.addWidget(pc, idx // 2, idx % 2)
        v.addLayout(grid)

        from engine.store import data_dir
        ddir = data_dir()
        dcard = QFrame()
        dcard.setProperty('subtleCard', True)
        dl = QVBoxLayout(dcard)
        dl.setContentsMargins(16, 12, 16, 12)
        dl.setSpacing(6)
        dhdr = QLabel('本机数据存储位置')
        dhdr.setProperty('role', 'section')
        dl.addWidget(dhdr)
        dtxt = QLabel(f'数据根目录：{ddir}\n任务台账：{os.path.join(ddir, "records")}')
        dtxt.setProperty('role', 'muted')
        dtxt.setTextInteractionFlags(Qt.TextSelectableByMouse)
        dl.addWidget(dtxt)
        v.addWidget(dcard)
        v.addStretch(1)

    def refresh_theme_icons(self):
        if self.main is not None and hasattr(self, '_about_emblem'):
            th = self.main.theme
            self._about_emblem.setPixmap(
                icons.get_medallion_pixmap('brand', 56, 28, th.ACCENT_SOFT, th.ACCENT_BRIGHT, 16))
        if hasattr(self, 'check_update_btn'):
            self.check_update_btn.setIcon(icons.get_icon('refresh', 14, '#FFFFFF'))


class OfficeTemplatesPage(QWidget):
    """内置办公模板库生成与一键联动批量生成页面。"""
    title = '办公模板库'

    def __init__(self, parent_main):
        super().__init__()
        self.main = parent_main
        from engine.office_ops import list_office_templates
        v = QVBoxLayout(self)
        v.setContentsMargins(24, 18, 24, 16)
        v.setSpacing(12)
        self._page_header = PageHeader(
            '办公模板库', 'template',
            '选择一套内置办公模板 -> 一键生成模板与示例数据 -> 自动跳转「模板批量生成」，把 Excel 名单换成真实数据即可批量产出正式文档。',
            self.main.theme,
        )
        v.addWidget(self._page_header)

        cfg_card = QFrame()
        cfg_card.setProperty('surfaceCard', True)
        cv = QVBoxLayout(cfg_card)
        cv.setContentsMargins(16, 14, 16, 14)
        cv.setSpacing(10)
        form = QFormLayout()
        form.setSpacing(10)
        self.tpl_combo = make_combo(list_office_templates())
        form.addRow('选择模板', self.tpl_combo)
        self.out_edit = QLineEdit()
        self.out_edit.setPlaceholderText(
            '模板输出目录(默认: 数据目录\\office_templates)')
        ob = QPushButton('选目录')
        ob.setCursor(Qt.PointingHandCursor)
        ob.clicked.connect(self._pick_out)
        out_row = QWidget()
        oh = QHBoxLayout(out_row)
        oh.setContentsMargins(0, 0, 0, 0)
        oh.setSpacing(8)
        oh.addWidget(self.out_edit, 1)
        oh.addWidget(ob)
        form.addRow('输出目录', out_row)
        cv.addLayout(form)
        self.desc = QFrame()
        self.desc.setProperty('subtleCard', True)
        dvl = QVBoxLayout(self.desc)
        dvl.setContentsMargins(14, 12, 14, 12)
        self.desc_label = QLabel('')
        self.desc_label.setWordWrap(True)
        dvl.addWidget(self.desc_label)
        cv.addWidget(self.desc)
        v.addWidget(cfg_card)

        action_bar = QFrame()
        action_bar.setProperty('actionBar', True)
        ab_l = QHBoxLayout(action_bar)
        ab_l.setContentsMargins(16, 10, 16, 10)
        ab_l.setSpacing(12)
        gen = QPushButton('生成模板与示例数据并去批量生成')
        gen.setProperty('accent', True)
        gen.setIcon(icons.get_icon('play', 15, '#FFFFFF'))
        gen.setCursor(Qt.PointingHandCursor)
        gen.clicked.connect(self._generate)
        self.gen_btn = gen
        ab_l.addWidget(gen)
        self.status = QLabel('')
        self.status.setProperty('role', 'section')
        self.status.setWordWrap(True)
        ab_l.addWidget(self.status, 1)
        v.addWidget(action_bar)
        v.addStretch(1)
        self.tpl_combo.currentIndexChanged.connect(lambda _=None: self._show_desc())
        self._show_desc()

    def refresh_theme_icons(self):
        if hasattr(self, 'gen_btn'):
            self.gen_btn.setIcon(icons.get_icon('play', 15, '#FFFFFF'))

    def _pick_out(self):
        d = QFileDialog.getExistingDirectory(self, '选择模板输出目录')
        if d:
            self.out_edit.setText(d)

    def _show_desc(self):
        from engine.office_ops import OFFICE_TEMPLATES
        name = self.tpl_combo.currentText()
        spec = OFFICE_TEMPLATES.get(name, {})
        fields = '、'.join(spec.get('columns', ()))
        fmt = ('Word 文档 (.docx)' if spec.get('ext') == '.docx'
               else 'Excel 表格 (.xlsx)')
        rows = len(spec.get('sample', ()))
        self.desc_label.setText(
            f'输出格式：{fmt}\n包含字段：{fields}\n示例数据：{rows} 行'
            '（生成后可在 Excel 中替换为真实名单）')

    def _generate(self):
        from engine.office_ops import materialize_office_template
        out_dir = self.out_edit.text().strip() or os.path.join(
            os.environ.get('APPDATA', os.path.expanduser('~')),
            'QingYanBatchToolbox', 'office_templates')
        name = self.tpl_combo.currentText()
        try:
            tpl_path, data_path, columns = materialize_office_template(
                name, out_dir)
        except Exception as e:
            QMessageBox.warning(self, self.main.APP_NAME, '生成失败: ' + str(e))
            return
        self.status.setText(f'已生成模板：{tpl_path}\n已生成示例数据：{data_path}')
        tidx = page_index(self.main._page_defs, '模板批量生成')
        if tidx < 0:
            self.main.show_status('模板已生成, 但未找到「模板批量生成」页')
            return
        self.main.nav.setCurrentRow(tidx)
        tpage = self.main.pages[tidx]
        tpage._widgets['tpl_edit'].setText(tpl_path)
        tpage._widgets['data_edit'].setText(data_path)
        tpage._widgets['name_col'].setText(columns[0] if columns else '')
        os.makedirs(out_dir, exist_ok=True)
        tpage._widgets['out_dir'].setText(out_dir)
        self.main.show_status(
            f'模板「{name}」已就绪 — 检查数据后点「开始处理」即可批量生成')
