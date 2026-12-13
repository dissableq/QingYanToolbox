# -*- coding: utf-8 -*-
"""青雁批量工具箱 v3 — 特殊页面。

Home(搜索/收藏/最近) / Merge(合并拆分) / Tools(正则/JSON/差异) /
Records(台账+统计+撤销) / Trash(回收备份区) / Pipeline(流水线, 线程化+命名保存) /
Settings(主题!数据目录/方案管理) / Help / About / OfficeTemplates。
"""
from __future__ import annotations

import difflib
import json
import os

from PySide6.QtCore import Qt, QTimer, Signal
from PySide6.QtGui import QGuiApplication
from PySide6.QtWidgets import (QCheckBox, QComboBox, QDialog, QFileDialog,
                               QFormLayout, QFrame, QGridLayout, QGroupBox,
                               QHBoxLayout, QHeaderView, QLabel, QLineEdit,
                               QListWidget, QMessageBox,
                               QPlainTextEdit, QPushButton, QScrollArea,
                               QSpinBox, QTableWidget,
                               QTableWidgetItem, QTabWidget, QVBoxLayout,
                               QWidget)

from app import icons, motion
from app.design import PageHeader, repolish
from app.layouts import WrapRow
from engine.store import (ParamStore, _atomic_write, load_records_index,
                          update_records_index)


def _to_int(v, default: int = 0) -> int:
    """宽松取整数: 台账 JSON 可能被手工编辑或由外部工具写入, 直接 int() 会崩。"""
    try:
        return int(v)
    except (TypeError, ValueError):
        return default


def _rec_files(rec: dict) -> list:
    """取台账的文件明细列表, 非 list 时返回空列表避免遍历崩溃。"""
    files = rec.get('files') if isinstance(rec, dict) else None
    if not isinstance(files, list):
        return []
    return [f for f in files if isinstance(f, dict)]


def _section_header(label: str, icon_name: str, color: str) -> QWidget:
    """统一区块标题: 图标 + 文字。"""
    w = QWidget()
    h = QHBoxLayout(w)
    h.setContentsMargins(0, 4, 0, 4)
    h.setSpacing(8)
    ic = QLabel()
    ic.setPixmap(icons.get_icon_pixmap(icon_name, 18, color))
    cap = QLabel(label)
    cap.setStyleSheet(
        f'font-size:14px;font-weight:600;letter-spacing:1px;color:{color};')
    h.addWidget(ic)
    h.addWidget(cap)
    h.addStretch(1)
    return w


# ==================================================================== 首页
class HomePage(QWidget):
    def __init__(self, parent_main):
        super().__init__()
        self.main = parent_main
        self.setAcceptDrops(True)
        from app.home_workspace import build_home
        build_home(self)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        from app.home_workspace import layout_hero_cards
        layout_hero_cards(self)

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            if hasattr(self, 'hero_card'):
                self.hero_card.setProperty('dragActive', True)
                repolish(self.hero_card)
            event.acceptProposedAction()

    def dragLeaveEvent(self, event):
        if hasattr(self, 'hero_card'):
            self.hero_card.setProperty('dragActive', False)
            repolish(self.hero_card)
        super().dragLeaveEvent(event)

    def dropEvent(self, event):
        if hasattr(self, 'hero_card'):
            self.hero_card.setProperty('dragActive', False)
            repolish(self.hero_card)
        paths = [u.toLocalFile() for u in event.mimeData().urls() if os.path.exists(u.toLocalFile())]
        if paths:
            from app.home_workspace import show_triage
            show_triage(self, paths)
            if hasattr(self.main, 'show_toast'):
                self.main.show_toast(f'已识别拖入的 {len(paths)} 项，请选择下方推荐操作', tone='info')
            event.acceptProposedAction()

    def _rebuild_recent(self):
        from app.home_workspace import refresh_recent
        refresh_recent(self)

    def refresh_recent(self):
        self._rebuild_recent()

    def _rebuild_favs(self):
        from app.home_workspace import refresh_favorites
        refresh_favorites(self)

    def _toggle_fav(self, fname, tp, op, remove):
        from app.home_workspace import toggle_favorite
        toggle_favorite(self, fname, tp, op, remove)

    def _fav_menu(self, pos, btn, fname, tp, op):
        from PySide6.QtWidgets import QMenu
        menu=QMenu(self)
        favorite=self._fav.is_favorite(fname,tp)
        action=menu.addAction('取消收藏' if favorite else '加入收藏')
        action.triggered.connect(lambda:self._toggle_fav(fname,tp,op,favorite))
        menu.exec(btn.mapToGlobal(pos))


# ================================================================ 合并拆分
class FileDropList(QListWidget):
    paths_dropped = Signal(list)

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():event.acceptProposedAction()
        else:super().dragEnterEvent(event)

    def dragMoveEvent(self, event):
        if event.mimeData().hasUrls():event.acceptProposedAction()
        else:super().dragMoveEvent(event)

    def dropEvent(self, event):
        if event.mimeData().hasUrls():
            paths = [url.toLocalFile() for url in event.mimeData().urls() if os.path.isfile(url.toLocalFile())]
            for path in paths:self.addItem(path)
            self.paths_dropped.emit(paths)
            event.acceptProposedAction()
        else:super().dropEvent(event)


class MergePage(QWidget):
    title = '合并与拆分'

    def __init__(self, parent_main):
        super().__init__()
        self.main = parent_main
        v = QVBoxLayout(self)
        v.setContentsMargins(24, 18, 24, 16)
        v.setSpacing(12)
        self._page_header = PageHeader(
            '合并与拆分', 'merge',
            '把多个 PDF / Word / 文本 / Excel / 图片按列表顺序合并为一个文件；PDF 支持按页数拆分；图片支持拼接长图或合并 PDF。',
            self.main.theme,
        )
        v.addWidget(self._page_header)

        list_card = QFrame()
        list_card.setProperty('surfaceCard', True)
        lv = QVBoxLayout(list_card)
        lv.setContentsMargins(16, 14, 16, 12)
        lv.setSpacing(10)
        lhdr = QLabel('待处理文件列表（支持直接拖入或上下拖动排序）')
        lhdr.setProperty('role', 'section')
        lv.addWidget(lhdr)

        self.listw = FileDropList()
        self.listw.paths_dropped.connect(lambda paths:self.main.show_status(f'已拖入 {len(paths)} 个文件'))
        self.listw.setAcceptDrops(True)
        self.listw.setDragDropMode(QListWidget.InternalMove)
        lv.addWidget(self.listw, 1)

        brow = WrapRow()
        for text, cb in (('添加文件', self.add_files),
                         ('移除选中', self.remove_sel),
                         ('上移', lambda: self.move(-1)),
                         ('下移', lambda: self.move(1))):
            b = QPushButton(text)
            b.setCursor(Qt.PointingHandCursor)
            b.clicked.connect(cb)
            brow.addWidget(b)
        brow.addStretch(1)
        lv.addLayout(brow)
        v.addWidget(list_card, 1)

        opt_card = QFrame()
        opt_card.setProperty('surfaceCard', True)
        ov = QVBoxLayout(opt_card)
        ov.setContentsMargins(16, 12, 16, 12)
        form = QFormLayout()
        form.setSpacing(10)
        self.type_box = QComboBox()
        self.type_box.addItems(('PDF 合并', 'PDF 每 N 页拆分', '文本合并',
                                'Word 合并(追加段落)', 'Excel 合并(多 Sheet)',
                                'Excel 纵向合并(同结构单 Sheet)',
                                'PPT 合并', '图片拼接长图', '图片合并 PDF'))
        form.addRow('合并类型', self.type_box)
        self.chunk = QSpinBox()
        self.chunk.setValue(1)
        self.chunk.setRange(1, 10000)
        form.addRow('每份页数(拆分)', self.chunk)
        ov.addLayout(form)
        v.addWidget(opt_card)

        action_bar = QFrame()
        action_bar.setProperty('actionBar', True)
        self.action_bar = action_bar
        ab_l = QHBoxLayout(action_bar)
        ab_l.setContentsMargins(16, 10, 16, 10)
        ab_l.setSpacing(12)
        self.run = QPushButton('执行合并/拆分')
        self.run.setProperty('accent', True)
        self.run.setIcon(icons.get_icon('play', 15, '#FFFFFF'))
        self.run.setCursor(Qt.PointingHandCursor)
        self.run.clicked.connect(self.do_merge)
        self.status = QLabel('')
        self.status.setProperty('role', 'section')
        self.status.setWordWrap(True)
        ab_l.addWidget(self.run)
        ab_l.addWidget(self.status, 1)
        v.addWidget(action_bar)

    def refresh_theme_icons(self):
        if hasattr(self, 'run'):
            self.run.setIcon(icons.get_icon('play', 15, '#FFFFFF'))

    def add_files(self):
        files, _ = QFileDialog.getOpenFileNames(
            self, '选择文件(按住 Ctrl 多选)')
        for f in files:
            self.listw.addItem(f)

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dropEvent(self, event):
        n = 0
        for url in event.mimeData().urls():
            p = url.toLocalFile()
            if os.path.exists(p):
                self.listw.addItem(p)
                n += 1
        if n:
            self.main.show_status(f'已从拖放加入 {n} 项')

    def remove_sel(self):
        for item in self.listw.selectedItems():
            self.listw.takeItem(self.listw.row(item))

    def move(self, delta):
        row = self.listw.currentRow()
        n = self.listw.count()
        if row < 0 or n == 0:
            return
        new = max(0, min(n - 1, row + delta))
        if new == row:
            return
        item = self.listw.takeItem(row)
        self.listw.insertItem(new, item)
        self.listw.setCurrentRow(new)

    def do_merge(self):
        from engine.core import BatchWorker, TaskSpec
        from engine.merge_ops import merge_files
        if getattr(self.main, '_task_running', False) or any(getattr(p, 'worker', None) is not None and p.worker.isRunning()
               for p in self.main.pages):
            QMessageBox.information(self, self.main.APP_NAME, '请等待当前任务完成。')
            return
        files = [self.listw.item(i).text() for i in range(self.listw.count())]
        if not files:
            QMessageBox.information(self, self.main.APP_NAME, '请先添加要合并的文件')
            return
        kind = self.type_box.currentText()
        if kind == 'PDF 每 N 页拆分':
            out = QFileDialog.getExistingDirectory(self, '选择拆分输出目录')
        else:
            extension = {'PDF 合并':'pdf','文本合并':'txt','Word 合并(追加段落)':'docx',
                         'Excel 合并(多 Sheet)':'xlsx',
                         'Excel 纵向合并(同结构单 Sheet)':'xlsx',
                         'PPT 合并':'pptx',
                         '图片拼接长图':'png','图片合并 PDF':'pdf'}[kind]
            out, _ = QFileDialog.getSaveFileName(self, '保存结果', 'merged.'+extension,
                                                '*.'+extension)
        if not out: return
        spec = TaskSpec('merge', self.title, [files[0]],
                        {'files':files,'type':kind,'destination':out,'chunk':self.chunk.value()})
        self.worker = BatchWorker(spec, merge_files, self.main.RECORDS_DIR, self.main.UNDO_MANIFEST)
        self.worker.progress.connect(self.main.on_progress)
        self.worker.finished_all.connect(self._merge_finished)
        self.worker.cancelled.connect(lambda:self._merge_finished(self.worker.results,''))
        self.main.set_running(True, self.title)
        self.status.setText('正在处理，请稍候…')
        self.worker.start()

    def _merge_finished(self, results, task_id):
        self.main.set_running(False)
        self.main.records_dirty = True
        if results:
            r = results[0]
            self.status.setText(('完成 · ' if r.status == 'ok' else '未完成 · ') + r.detail +
                                (' → ' + r.output if r.output else ''))
        else:
            self.status.setText('任务已取消')


# ================================================================= 辅助工具
class ToolsPage(QWidget):
    title = '辅助工具'

    def __init__(self, parent_main):
        super().__init__()
        self.main = parent_main
        v = QVBoxLayout(self)
        v.setContentsMargins(24, 18, 24, 16)
        v.setSpacing(12)
        self._page_header = PageHeader(
            '辅助工具', 'tools',
            '离线正则表达式测试与生成、JSON 格式化校验、文本差异对比及剪贴板记录。',
            self.main.theme,
        )
        v.addWidget(self._page_header)
        tabs = QTabWidget()

        # 正则测试
        rx = QWidget()
        rv = QVBoxLayout(rx)
        self.rx_pattern = QLineEdit()
        self.rx_pattern.setPlaceholderText('输入正则, 如 \\d{4}-\\d{2}-\\d{2}')
        rv.addWidget(self.rx_pattern)
        self.rx_text = QPlainTextEdit()
        self.rx_text.setPlaceholderText('粘贴待测文本…')
        rv.addWidget(self.rx_text)
        self.rx_result = QLabel('')
        self.rx_result.setStyleSheet(
            f'color:{self.main.theme.ACCENT};font-weight:700;')
        self.rx_result.setWordWrap(True)
        rv.addWidget(self.rx_result)
        self.rx_common = QComboBox()
        self.rx_common.addItems(
            ('— 常用模板 —', '邮箱: [\\w.+-]+@[\\w-]+\\.[\\w.]+',
             '手机号: 1[3-9]\\d{9}', '日期: \\d{4}-\\d{2}-\\d{2}',
             'URL: https?://[^\\s]+', '整数: -?\\d+',
             '中文: [\u4e00-\u9fff]+', '身份证: \\d{17}[\\dXx]'))
        self.rx_common.currentIndexChanged.connect(self._rx_tpl)
        self.rx_pattern.textChanged.connect(self._rx_run)
        self.rx_text.textChanged.connect(self._rx_run)
        rv.addWidget(self.rx_common)
        tabs.addTab(rx, '正则测试')

        # 正则生成器
        rg = QWidget()
        gv = QVBoxLayout(rg)
        form = QFormLayout()
        self.rg_kind = QComboBox()
        self.rg_kind.addItems(('单个任意文本', '单个数字', '单个汉字',
                               '单个英文字母', '单个空白', '单个标点符号',
                               '中国大陆手机号', '邮箱',
                               '中国大陆18位身份证号', '网址', '日期', '整数'))
        self.rg_text = QLineEdit()
        self.rg_text.setPlaceholderText('自定义文本内容(选自定义文本时)')
        self.rg_count = QComboBox()
        self.rg_count.addItems(('任意次 (*)', '1 次以上 (+)', '恰好 1 次',
                                '恰好 2 次', '恰好 3 次', '恰好 4 次',
                                '恰好 6 次', '恰好 11 次', '恰好 17 次',
                                '恰好 18 次'))
        self.rg_pos = QComboBox()
        self.rg_pos.addItems(('', '某个文本的左边位置', '某个文本的右边位置'))
        self.rg_ref = QLineEdit()
        self.rg_ref.setPlaceholderText('参照文本(位置限定用)')
        form.addRow('内容类型', self.rg_kind)
        form.addRow('自定义文本', self.rg_text)
        form.addRow('重复次数', self.rg_count)
        form.addRow('位置限定', self.rg_pos)
        form.addRow('参照文本', self.rg_ref)
        gv.addLayout(form)
        rgr = QPushButton('生成正则')
        rgr.clicked.connect(self._rg_run)
        gv.addWidget(rgr)
        self.rg_out = QPlainTextEdit()
        self.rg_out.setReadOnly(True)
        self.rg_out.setMaximumHeight(90)
        gv.addWidget(self.rg_out)
        send = QPushButton('发送到正则测试')
        send.clicked.connect(self._rg_send)
        gv.addWidget(send)
        gv.addStretch(1)
        tabs.addTab(rg, '正则生成器')

        # JSON 工具
        js = QWidget()
        jv = QVBoxLayout(js)
        self.json_edit = QPlainTextEdit()
        self.json_edit.setPlaceholderText('粘贴 JSON…')
        jv.addWidget(self.json_edit)
        jrow = QHBoxLayout()
        for text, cb in (('格式化', self._json_fmt), ('压缩', self._json_min),
                         ('校验', self._json_check)):
            b = QPushButton(text)
            b.clicked.connect(cb)
            jrow.addWidget(b)
        jrow.addStretch(1)
        self.json_status = QLabel('')
        self.json_status.setStyleSheet('font-weight:700;')
        jrow.addWidget(self.json_status)
        jv.addLayout(jrow)
        tabs.addTab(js, 'JSON 工具')

        # 文本差异
        df = QWidget()
        dv = QVBoxLayout(df)
        self.diff_a = QPlainTextEdit()
        self.diff_a.setPlaceholderText('文本 A')
        self.diff_b = QPlainTextEdit()
        self.diff_b.setPlaceholderText('文本 B')
        dv.addWidget(self.diff_a)
        dv.addWidget(self.diff_b)
        dbtn = QPushButton('对比')
        dbtn.clicked.connect(self._diff)
        dv.addWidget(dbtn)
        self.diff_out = QPlainTextEdit()
        self.diff_out.setReadOnly(True)
        dv.addWidget(self.diff_out, 1)
        tabs.addTab(df, '文本差异')

        # 剪贴板
        cb = QWidget()
        cv = QVBoxLayout(cb)
        cbbtn = QPushButton('读取当前剪贴板')
        cbbtn.clicked.connect(self._clip)
        cv.addWidget(cbbtn)
        self.clip_list = QListWidget()
        cv.addWidget(self.clip_list, 1)
        tabs.addTab(cb, '剪贴板')

        v.addWidget(tabs, 1)

    def _rx_tpl(self, i):
        t = self.rx_common.currentText()
        if ': ' in t:
            self.rx_pattern.setText(t.split(': ', 1)[1])

    def _rx_run(self):
        import re
        pat = self.rx_pattern.text()
        if not pat:
            self.rx_result.setText('')
            return
        try:
            ms = re.findall(pat, self.rx_text.toPlainText())
            self.rx_result.setText(
                f'匹配 {len(ms)} 处：' + str(ms[:10])[:200])
        except re.error as e:
            self.rx_result.setText('正则错误：' + str(e))

    def _rg_run(self):
        from engine.advanced_ops import regexp_builder
        cnt_map = {'任意次 (*)': 0, '1 次以上 (+)': -1, '恰好 1 次': 1,
                   '恰好 2 次': 2, '恰好 3 次': 3, '恰好 4 次': 4,
                   '恰好 6 次': 6, '恰好 11 次': 11, '恰好 17 次': 17,
                   '恰好 18 次': 18}
        pat = regexp_builder(self.rg_kind.currentText(),
                             self.rg_text.text(),
                             cnt_map.get(self.rg_count.currentText(), 0),
                             self.rg_pos.currentText(), self.rg_ref.text())
        self.rg_out.setPlainText(pat)

    def _rg_send(self):
        pat = self.rg_out.toPlainText().strip()
        if pat:
            self.rx_pattern.setText(pat)
            tabs = self.findChild(QTabWidget)
            if tabs:
                tabs.setCurrentIndex(0)

    def _json_fmt(self):
        import json
        try:
            obj = json.loads(self.json_edit.toPlainText())
            self.json_edit.setPlainText(
                json.dumps(obj, ensure_ascii=False, indent=2))
            self.json_status.setText('已完成格式化')
        except Exception as e:
            self.json_status.setText('格式错误：' + str(e))

    def _json_min(self):
        import json
        try:
            obj = json.loads(self.json_edit.toPlainText())
            self.json_edit.setPlainText(json.dumps(obj, ensure_ascii=False, separators=(',', ':')))
            self.json_status.setText('已完成压缩')
        except Exception as e:
            self.json_status.setText('格式错误：' + str(e))

    def _json_check(self):
        import json
        try:
            json.loads(self.json_edit.toPlainText())
            self.json_status.setText('JSON 格式有效')
        except Exception as e:
            self.json_status.setText('格式错误：' + str(e))

    def _diff(self):
        a = self.diff_a.toPlainText().splitlines()
        b = self.diff_b.toPlainText().splitlines()
        d = difflib.unified_diff(a, b, lineterm='')
        self.diff_out.setPlainText('\n'.join(d) or '两段文本相同')

    def _clip(self):
        text = QGuiApplication.clipboard().text()
        if text:
            self.clip_list.insertItem(0, text[:500])


# ================================================================= 任务台账
class RecordsPage(QWidget):
    title = '任务台账'

    def __init__(self, parent_main):
        super().__init__()
        self.main = parent_main
        v = QVBoxLayout(self)
        v.setContentsMargins(24, 18, 24, 16)
        v.setSpacing(12)
        self._page_header = PageHeader(
            '任务台账', 'records',
            f'每条批量任务自动记录于本机：{self.main.RECORDS_DIR}',
            self.main.theme,
        )
        v.addWidget(self._page_header)

        self.stats_row = QHBoxLayout()
        self.stats_row.setSpacing(10)
        self._stat_cards = {}
        self._stat_frames = []
        tone_map = {'ok': 'ok', 'fail': 'fail'}
        for key, label in (('tasks', '任务总数'), ('files', '处理文件数'),
                           ('ok', '成功'), ('fail', '失败'),
                           ('recent', '最近 7 天')):
            card = QFrame()
            card.setProperty('statCard', True)
            cv = QVBoxLayout(card)
            cv.setContentsMargins(16, 12, 16, 12)
            cv.setSpacing(3)
            num = QLabel('0')
            num.setProperty('role', 'statValue')
            if key in tone_map:
                num.setProperty('tone', tone_map[key])
            lbl = QLabel(label)
            lbl.setProperty('role', 'muted')
            cv.addWidget(num)
            cv.addWidget(lbl)
            self._stat_cards[key] = num
            self._stat_frames.append(card)
            motion.apply_soft_shadow(card, dark=(self.main.theme.mode == 'dark'), blur=14, y_offset=2)
            self.stats_row.addWidget(card)
        v.addLayout(self.stats_row)

        self.filter_edit = QLineEdit()
        self.filter_edit.setPlaceholderText(
            '过滤台账（按功能名/编号/文件关键字）')
        self.filter_edit.setClearButtonEnabled(True)
        self._filter_act = self.filter_edit.addAction(
            icons.get_icon('search', 14, self.main.theme.MUTED),
            QLineEdit.LeadingPosition)
        # 防抖: refresh() 会把台账目录下所有 JSON 重新打开解析再重建表格
        # (2500 条台账实测 450ms/键), 每敲一个字符同步跑一次会明显卡顿。
        # 攒 250ms 再刷新, 打字过程只会在停顿后刷一次。
        self._filter_timer = QTimer(self)
        self._filter_timer.setSingleShot(True)
        self._filter_timer.setInterval(250)
        self._filter_timer.timeout.connect(self.refresh)
        self.filter_edit.textChanged.connect(
            lambda _=None: self._filter_timer.start())
        v.addWidget(self.filter_edit)

        self.table = QTableWidget(0, 7)
        self.table.setHorizontalHeaderLabels(
            ('台账编号', '时间', '功能', '总数', '成功/失败/跳过', '耗时(秒)', '可撤销'))
        hdr = self.table.horizontalHeader()
        for col in (0, 1, 3, 4, 5, 6):
            hdr.setSectionResizeMode(col, QHeaderView.ResizeToContents)
        hdr.setSectionResizeMode(2, QHeaderView.Stretch)
        self.table.verticalHeader().setVisible(False)
        self.table.setShowGrid(False)
        self.table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.table.setAlternatingRowColors(True)
        self.table.doubleClicked.connect(lambda _=None: self.show_detail())
        v.addWidget(self.table, 1)

        brow = WrapRow()
        self._rec_btns = []
        for text, icon_nm, cb in (('刷新', 'refresh', self.refresh),
                                  ('查看明细', 'search', self.show_detail),
                                  ('导出选中任务 CSV', None, self.export_csv),
                                  ('撤销选中任务', 'undo', self.undo_selected),
                                  ('撤销上次操作', 'undo', self.undo_last),
                                  ('导出全部台账 Excel', None, self.export_all_excel)):
            b = QPushButton(text)
            b.setCursor(Qt.PointingHandCursor)
            if icon_nm:
                b.setIcon(icons.get_icon(icon_nm, 14, self.main.theme.INK))
                self._rec_btns.append((icon_nm, b))
            b.clicked.connect(cb)
            brow.addWidget(b)
        brow.addStretch(1)
        v.addLayout(brow)
        self._loaded = False

    def refresh_theme_icons(self):
        th = self.main.theme
        dark = th.mode == 'dark'
        for card in getattr(self, '_stat_frames', ()):
            motion.apply_soft_shadow(card, dark=dark, blur=14, y_offset=2)
        if hasattr(self, '_filter_act'):
            self._filter_act.setIcon(icons.get_icon('search', 14, th.MUTED))
        for icon_nm, btn in getattr(self, '_rec_btns', ()):
            btn.setIcon(icons.get_icon(icon_nm, 14, th.INK))

    def refresh(self):
        self._loaded = True
        self.table.setRowCount(0)
        kw = (self.filter_edit.text().strip().lower()
              if hasattr(self, 'filter_edit') else '')
        from datetime import datetime, timedelta
        week_ago = (datetime.now() - timedelta(days=7)).strftime(
            '%Y-%m-%d %H:%M:%S')
        recs = load_records_index(self.main.RECORDS_DIR)
        st_tasks = st_files = st_ok = st_fail = st_recent = 0
        for r in recs:
            blob = (str(r.get('title', '')) + ' ' + str(r.get('task_id', ''))).lower()
            file_blob = str(r.get('file_blob') or '')
            if kw and kw not in blob and kw not in file_blob:
                continue
            st_tasks += 1
            st_files += _to_int(r.get('total'))
            st_ok += _to_int(r.get('ok'))
            st_fail += _to_int(r.get('fail'))
            if str(r.get('time', '')) >= week_ago:
                st_recent += 1
            undo_n = _to_int(r.get('undo_count'))
            undo_txt = f'{undo_n} 项' if undo_n > 0 else '—'
            row = self.table.rowCount()
            self.table.insertRow(row)
            vals = (str(r.get('task_id', '')), str(r.get('time', '')),
                    str(r.get('title', '')), str(r.get('total', '')),
                    f"{r.get('ok', 0)} / {r.get('fail', 0)} / "
                    f"{r.get('skipped', 0)}",
                    str(r.get('duration_sec', '')),
                    undo_txt)
            for j, v in enumerate(vals):
                self.table.setItem(row, j, QTableWidgetItem(v))
        self._stat_cards['tasks'].setText(str(st_tasks))
        self._stat_cards['files'].setText(str(st_files))
        self._stat_cards['ok'].setText(str(st_ok))
        self._stat_cards['fail'].setText(str(st_fail))
        self._stat_cards['recent'].setText(str(st_recent))

    def _current_record(self):
        row = self.table.currentRow()
        if row < 0 and self.table.selectionModel():
            sel = self.table.selectionModel().selectedRows()
            if sel:
                row = sel[0].row()
        if row < 0:
            return None
        item = self.table.item(row, 0)
        if item is None:
            return None
        task_id = item.text()
        path = os.path.join(self.main.RECORDS_DIR, task_id + '.json')
        if not os.path.exists(path):
            return None
        with open(path, encoding='utf-8') as fh:
            return json.load(fh)

    def show_detail(self):
        r = self._current_record()
        if not r:
            QMessageBox.information(self, self.main.APP_NAME, '请先选择一条台账')
            return
        dlg = QDialog(self)
        dlg.setWindowTitle('台账明细 ' + str(r.get('task_id', '')))
        dlg.resize(840, 540)
        v = QVBoxLayout(dlg)
        head = QLabel(f"{r.get('time', '')}  {r.get('title', '')}  "
                      f"总数 {r.get('total', '')}  成功 {r.get('ok', 0)} "
                      f"失败 {r.get('fail', 0)} 跳过 {r.get('skipped', 0)}")
        head.setWordWrap(True)
        v.addWidget(head)
        files = _rec_files(r)
        t = QTableWidget(len(files), 4)
        t.setHorizontalHeaderLabels(('文件', '状态', '说明', '输出'))
        t.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        t.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)
        t.horizontalHeader().setSectionResizeMode(3, QHeaderView.Stretch)
        t.setEditTriggers(QTableWidget.NoEditTriggers)
        for i, fr in enumerate(files):
            t.setItem(i, 0, QTableWidgetItem(str(fr.get('path', ''))))
            t.setItem(i, 1, QTableWidgetItem(str(fr.get('status', ''))))
            t.setItem(i, 2, QTableWidgetItem(str(fr.get('detail', ''))))
            t.setItem(i, 3, QTableWidgetItem(str(fr.get('output', ''))))
        v.addWidget(t)
        b = QPushButton('关闭')
        b.clicked.connect(dlg.accept)
        v.addWidget(b)
        dlg.exec()

    def export_csv(self):
        r = self._current_record()
        if not r:
            QMessageBox.information(self, self.main.APP_NAME, '请先选择一条台账')
            return
        import csv as _csv
        out, _ = QFileDialog.getSaveFileName(
            self, '导出 CSV', str(r.get('task_id', 'task')) + '.csv',
            'CSV (*.csv)')
        if not out:
            return
        with open(out, 'w', encoding='utf-8-sig', newline='') as fh:
            w = _csv.writer(fh)
            w.writerow(('台账', str(r.get('task_id', ''))))
            w.writerow(('时间', str(r.get('time', ''))))
            w.writerow(('功能', str(r.get('title', ''))))
            w.writerow(())
            w.writerow(('文件', '状态', '说明', '输出'))
            for fr in _rec_files(r):
                w.writerow((fr.get('path', ''), fr.get('status', ''),
                            fr.get('detail', ''), fr.get('output', '')))
        self.main.show_status('已导出: ' + out)

    def export_all_excel(self):
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill
        recs = []
        if os.path.isdir(self.main.RECORDS_DIR):
            for fn in sorted(os.listdir(self.main.RECORDS_DIR), reverse=True):
                if not fn.endswith('.json'):
                    continue
                try:
                    with open(os.path.join(self.main.RECORDS_DIR, fn),
                              encoding='utf-8') as fh:
                        _r = json.load(fh)
                    # 台账目录里可能有手工编辑/外部工具写入的 JSON(数组或字符串),
                    # 直接追加会让后面 r.get() 抛 AttributeError, 导出整个崩掉
                    if isinstance(_r, dict):
                        recs.append(_r)
                except Exception:
                    continue
        if not recs:
            QMessageBox.information(self, self.main.APP_NAME, '还没有台账记录')
            return
        out, _ = QFileDialog.getSaveFileName(self, '导出全部台账 Excel',
                                             '青雁台账汇总.xlsx',
                                             'Excel (*.xlsx)')
        if not out:
            return
        wb = Workbook()
        ws = wb.active
        ws.title = '任务汇总'
        headers = ('台账编号', '时间', '功能', '总数', '成功', '失败', '跳过',
                   '耗时(秒)')
        ws.append(headers)
        for c in range(1, len(headers) + 1):
            cell = ws.cell(row=1, column=c)
            cell.font = Font(bold=True, color='FFFFFF')
            cell.fill = PatternFill('solid', fgColor='0F6E8C')
        for r in recs:
            ws.append((str(r.get('task_id', '')), str(r.get('time', '')),
                       str(r.get('title', '')), r.get('total', 0),
                       r.get('ok', 0), r.get('fail', 0),
                       r.get('skipped', 0), r.get('duration_sec', 0)))
        for col, wd in (('A', 30), ('B', 20), ('C', 22), ('D', 8), ('E', 8),
                        ('F', 8), ('G', 8), ('H', 10)):
            ws.column_dimensions[col].width = wd
        ws2 = wb.create_sheet('文件明细')
        h2 = ('台账编号', '任务功能', '文件', '状态', '说明', '输出')
        ws2.append(h2)
        for c in range(1, len(h2) + 1):
            cell = ws2.cell(row=1, column=c)
            cell.font = Font(bold=True, color='FFFFFF')
            cell.fill = PatternFill('solid', fgColor='0F6E8C')
        for r in recs:
            for fr in _rec_files(r):
                ws2.append((str(r.get('task_id', '')),
                            str(r.get('title', '')),
                            str(fr.get('path', '')),
                            str(fr.get('status', '')),
                            str(fr.get('detail', '')),
                            str(fr.get('output', ''))))
        for col, wd in (('A', 30), ('B', 22), ('C', 46), ('D', 8), ('E', 28),
                        ('F', 40)):
            ws2.column_dimensions[col].width = wd
        wb.save(out)
        self.main.show_status('已导出全部台账 Excel: ' + out)

    def _sync_record_undo(self, task_id: str, remaining: list,
                          fails: list, sync_manifest: bool = True):
        if task_id and getattr(self.main, 'RECORDS_DIR', ''):
            rec_path = os.path.join(self.main.RECORDS_DIR, task_id + '.json')
            if os.path.isfile(rec_path):
                try:
                    with open(rec_path, encoding='utf-8') as fh:
                        rec = json.load(fh)
                    if isinstance(rec, dict):
                        rec['undo_actions'] = list(remaining)
                        _atomic_write(rec_path, rec)
                        update_records_index(self.main.RECORDS_DIR, task_id + '.json', rec)
                except OSError as exc:
                    fails.append('台账撤销记录更新失败：' + str(exc))
        if sync_manifest and os.path.isfile(self.main.UNDO_MANIFEST):
            try:
                with open(self.main.UNDO_MANIFEST, encoding='utf-8') as fh:
                    m = json.load(fh)
                if isinstance(m, dict) and str(m.get('task_id') or '') == task_id:
                    _atomic_write(self.main.UNDO_MANIFEST, {**m, 'actions': list(remaining)})
            except OSError as exc:
                fails.append('最近撤销清单更新失败：' + str(exc))

    def undo_selected(self):
        """撤销台账表中选中任务的文件改动（多步任务回退）。"""
        r = self._current_record()
        if not r:
            QMessageBox.information(self, self.main.APP_NAME, '请先选择一条台账')
            return
        if getattr(self.main, '_task_running', False):
            self.main.show_status('请等待当前任务完成后再撤销')
            return
        task_id = str(r.get('task_id') or '')
        actions = list(r.get('undo_actions') or []) if isinstance(r.get('undo_actions'), list) else []
        if not actions and task_id and os.path.isfile(self.main.UNDO_MANIFEST):
            try:
                with open(self.main.UNDO_MANIFEST, encoding='utf-8') as fh:
                    m = json.load(fh)
                if isinstance(m, dict) and str(m.get('task_id') or '') == task_id:
                    actions = list(m.get('actions') or [])
            except Exception:
                pass
        if not actions:
            QMessageBox.information(self, self.main.APP_NAME, '该任务没有可撤销的文件改动')
            return
        ret = QMessageBox.question(
            self, self.main.APP_NAME,
            f'将撤销任务 {task_id} 的 {len(actions)} 项文件改动。\n'
            '若原文件在任务完成后被手动修改过，该修改会被覆盖。\n继续吗？',
            QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
        if ret != QMessageBox.Yes:
            return
        from engine.undo import undo_actions
        completed, remaining, fails = undo_actions(actions)
        self._sync_record_undo(task_id, remaining, fails, sync_manifest=True)
        msg = f'已撤销 {len(completed)} 项'
        if fails:
            msg += f'；剩余 {len(remaining)} 项已保留，可重试。' + fails[0]
        self.main.show_status(msg)
        if hasattr(self.main, 'show_toast'):
            self.main.show_toast(msg, tone='ok' if not fails else 'warn')
        QMessageBox.information(self, self.main.APP_NAME, msg)
        self.refresh()

    def undo_last(self):
        """撤销上次操作: 交换 undo 清单中的 src/dst。"""
        if not os.path.exists(self.main.UNDO_MANIFEST):
            QMessageBox.information(self, self.main.APP_NAME, '没有可撤销的操作')
            return
        try:
            with open(self.main.UNDO_MANIFEST, encoding='utf-8') as fh:
                m = json.load(fh)
        except Exception:
            QMessageBox.information(self, self.main.APP_NAME, '没有可撤销的操作')
            return
        actions = m.get('actions', [])
        if not actions:
            QMessageBox.information(self, self.main.APP_NAME, '没有可撤销的操作')
            return
        if getattr(self.main, '_task_running', False):
            self.main.show_status('请等待当前任务完成后再撤销')
            return
        ret = QMessageBox.question(
            self, self.main.APP_NAME,
            f'将撤销上次任务的 {len(actions)} 项文件改动。\n'
            '若原文件在任务完成后被手动修改过，该修改会被覆盖。\n继续吗？',
            QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
        if ret != QMessageBox.Yes:
            return
        from engine.undo import undo_actions
        completed, remaining, fails = undo_actions(actions)
        try:
            _atomic_write(self.main.UNDO_MANIFEST, {**m, 'actions': remaining})
        except OSError as exc:
            fails.append('撤销记录保存失败：' + str(exc))
        self._sync_record_undo(str(m.get('task_id') or ''), remaining, fails, sync_manifest=False)
        msg = f'已撤销 {len(completed)} 项'
        if fails:
            msg += f'；剩余 {len(remaining)} 项已保留，可重试。' + fails[0]
        self.main.show_status(msg)
        if hasattr(self.main, 'show_toast'):
            self.main.show_toast(msg, tone='ok' if not fails else 'warn')
        QMessageBox.information(self, self.main.APP_NAME, msg)
        self.refresh()


# ================================================================ 回收备份区
class TrashPage(QWidget):
    title = '回收站'

    def __init__(self, parent_main):
        super().__init__()
        self.main = parent_main
        self.manifest = None
        from engine.store import TrashManifest
        self.manifest = TrashManifest()
        v = QVBoxLayout(self)
        v.setContentsMargins(24, 18, 24, 16)
        v.setSpacing(12)
        self._page_header = PageHeader(
            '回收备份区', 'trash',
            f'删除的文件与文件夹暂存于 {self.main.TRASH_DIR}，可逐条恢复到原位置（彻底清除后不可恢复）。',
            self.main.theme,
        )
        v.addWidget(self._page_header)
        self.table = QTableWidget(0, 3)
        self.table.setHorizontalHeaderLabels(('备份文件名', '原路径', '删除时间'))
        self.table.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        self.table.verticalHeader().setVisible(False)
        self.table.setShowGrid(False)
        self.table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.table.setAlternatingRowColors(True)
        self.table.setSelectionMode(QTableWidget.ExtendedSelection)
        v.addWidget(self.table, 1)
        brow = WrapRow()
        self._trash_btns = {}
        for text, icon_nm, cb in (('恢复选中到原位置', 'undo', self.restore_sel),
                                  ('打开备份目录', 'folder_open', self.open_trash),
                                  ('彻底清除选中', 'trash', self.purge_sel),
                                  ('刷新', 'refresh', self.refresh)):
            b = QPushButton(text)
            b.setCursor(Qt.PointingHandCursor)
            b.setIcon(icons.get_icon(icon_nm, 14, self.main.theme.INK))
            self._trash_btns[icon_nm] = b
            b.clicked.connect(cb)
            brow.addWidget(b)
        brow.addStretch(1)
        v.addLayout(brow)
        self._loaded = False

    def refresh_theme_icons(self):
        th = self.main.theme
        for icon_nm, btn in getattr(self, '_trash_btns', {}).items():
            btn.setIcon(icons.get_icon(icon_nm, 14, th.INK))

    def refresh(self):
        self._loaded = True
        self.table.setRowCount(0)
        data = self.manifest.load()
        stale = []
        for trash_name in sorted(data, reverse=True):
            meta = data.get(trash_name, {})
            if not os.path.exists(os.path.join(self.main.TRASH_DIR, trash_name)):
                # 清单有但文件已不在(被手动清理/被杀软删除): 顺带清理清单,
                # 否则这条"幽灵"既看不到也清不掉, 清单还会无限增长
                stale.append(trash_name)
                continue
            row = self.table.rowCount()
            self.table.insertRow(row)
            self.table.setItem(row, 0, QTableWidgetItem(trash_name))
            self.table.setItem(row, 1, QTableWidgetItem(str(meta.get('src', ''))))
            self.table.setItem(row, 2, QTableWidgetItem(str(meta.get('time', ''))))
        for nm in stale:
            self.manifest.remove(nm)

    def _sel_names(self):
        rows = set()
        for r in range(self.table.rowCount()):
            if self.table.item(r, 0) and self.table.item(r, 0).isSelected():
                rows.add(r)
        return sorted(rows)

    def restore_sel(self):
        import shutil
        rows = self._sel_names()
        if not rows:
            QMessageBox.information(self, self.main.APP_NAME,
                                    '请先选择要恢复的条目')
            return
        okn = failn = 0
        notes = []
        for r in rows:
            nm = self.table.item(r, 0).text()
            meta = self.manifest.load().get(nm, {})
            src = meta.get('src', '')
            dstp = os.path.join(self.main.TRASH_DIR, nm)
            # src 为空时既不算成功也不算失败, 用户只看到"成功 0, 失败 0"
            if not src:
                failn += 1
                notes.append(f'{nm}: 清单缺少原路径，无法恢复')
                continue
            try:
                parent = os.path.dirname(src)
                if parent:
                    os.makedirs(parent, exist_ok=True)
                dst = src
                if os.path.exists(dst):
                    base, ext = os.path.splitext(src)
                    dst = f'{base}.恢复_{os.path.getmtime(dstp):.0f}{ext}'
                    notes.append(f'{nm}: 原路径已占用，恢复为 {os.path.basename(dst)}')
                shutil.move(dstp, dst)
                self.manifest.remove(nm)
                okn += 1
            except Exception as e:
                failn += 1
                notes.append(f'{nm}: {e}')

        self.refresh()
        msg = f'恢复完成: 成功 {okn}, 失败 {failn}'
        if notes:
            msg += '\n\n' + '\n'.join(notes[:8])
        QMessageBox.information(self, self.main.APP_NAME, msg)
        self.refresh()

    def purge_sel(self):
        import shutil
        rows = self._sel_names()
        if not rows:
            QMessageBox.information(self, self.main.APP_NAME,
                                    '请先选择要彻底清除的条目')
            return
        ret = QMessageBox.question(
            self, self.main.APP_NAME,
            f'彻底清除 {len(rows)} 项? 此操作不可恢复。')
        if ret != QMessageBox.Yes:
            return
        for r in rows:
            nm = self.table.item(r, 0).text()
            p = os.path.join(self.main.TRASH_DIR, nm)
            try:
                if os.path.isdir(p):
                    shutil.rmtree(p, ignore_errors=True)
                else:
                    os.remove(p)
                self.manifest.remove(nm)
            except Exception:
                pass
        self.refresh()

    def open_trash(self):
        os.makedirs(self.main.TRASH_DIR, exist_ok=True)
        try:
            os.startfile(self.main.TRASH_DIR)
        except Exception:
            pass


# ================================================================ 任务流水线
class PipelinePage(QWidget):
    title = '任务流水线'

    def __init__(self, parent_main):
        super().__init__()
        self.main = parent_main
        self._steps = []
        v = QVBoxLayout(self)
        v.setContentsMargins(24, 18, 24, 16)
        v.setSpacing(12)
        self._page_header = PageHeader(
            '任务流水线', 'pipeline',
            '把多个处理操作串联成一条自动化流程：上一步的输出文件将自动作为下一步输入，并支持保存为命名方案随时载入。',
            self.main.theme,
        )
        v.addWidget(self._page_header)

        steps_card = QFrame()
        steps_card.setProperty('surfaceCard', True)
        sc_v = QVBoxLayout(steps_card)
        sc_v.setContentsMargins(16, 14, 16, 12)
        sc_v.setSpacing(10)
        sc_hdr = QLabel('流水线步骤顺序')
        sc_hdr.setProperty('role', 'section')
        sc_v.addWidget(sc_hdr)

        self.steps_list = QListWidget()
        sc_v.addWidget(self.steps_list, 1)

        brow = WrapRow()
        for text, cb in (('添加步骤', self.add_step),
                         ('编辑选中步骤', self.edit_step),
                         ('移除选中', self.remove_step),
                         ('上移', lambda: self.move(-1)),
                         ('下移', lambda: self.move(1))):
            b = QPushButton(text)
            b.setCursor(Qt.PointingHandCursor)
            b.clicked.connect(cb)
            brow.addWidget(b)
        brow.addStretch(1)
        sc_v.addLayout(brow)
        v.addWidget(steps_card, 1)

        preset_card = QFrame()
        preset_card.setProperty('subtleCard', True)
        saverow = QHBoxLayout(preset_card)
        saverow.setContentsMargins(14, 10, 14, 10)
        saverow.setSpacing(8)
        saverow.addWidget(QLabel('命名方案:'))
        self.pipe_combo = QComboBox()
        self._reload_pipelines()
        saverow.addWidget(self.pipe_combo, 1)
        saveb = QPushButton('保存当前流水线')
        saveb.setCursor(Qt.PointingHandCursor)
        saveb.clicked.connect(self._save_pipeline)
        saverow.addWidget(saveb)
        loadb = QPushButton('载入')
        loadb.setCursor(Qt.PointingHandCursor)
        loadb.clicked.connect(self._load_pipeline)
        saverow.addWidget(loadb)
        delb = QPushButton('删除方案')
        delb.setCursor(Qt.PointingHandCursor)
        delb.clicked.connect(self._delete_pipeline)
        saverow.addWidget(delb)
        v.addWidget(preset_card)

        action_bar = QFrame()
        action_bar.setProperty('actionBar', True)
        self.action_bar = action_bar
        ab_l = QHBoxLayout(action_bar)
        ab_l.setContentsMargins(16, 10, 16, 10)
        ab_l.setSpacing(10)
        self.run_btn = QPushButton('执行流水线')
        self.run_btn.setProperty('accent', True)
        self.run_btn.setIcon(icons.get_icon('play', 15, '#FFFFFF'))
        self.run_btn.setCursor(Qt.PointingHandCursor)
        self.run_btn.clicked.connect(self.run_pipeline)
        ab_l.addWidget(self.run_btn)
        from app.pipeline import cancel
        self.cancel_pipeline_btn = QPushButton('取消流水线')
        self.cancel_pipeline_btn.setEnabled(False)
        self.cancel_pipeline_btn.clicked.connect(lambda: cancel(self))
        ab_l.addWidget(self.cancel_pipeline_btn)
        self.status = QLabel('')
        self.status.setProperty('role', 'section')
        self.status.setWordWrap(True)
        ab_l.addWidget(self.status, 1)
        v.addWidget(action_bar)

    def refresh_theme_icons(self):
        if hasattr(self, 'run_btn'):
            self.run_btn.setIcon(icons.get_icon('play', 15, '#FFFFFF'))

    # ------------------------------------------------------------ 步骤管理
    def _show_page_in_dialog(self, page, title, note_text=None):
        """把功能页临时放进模态对话框编辑; 关闭后归还给主窗口堆栈。

        必须在结束后把 page 放回 stack 原位置, 否则对话框销毁时会连同
        页面一起销毁, 导致主界面崩溃(v3 修复)。
        """
        stack = self.main.stack
        idx = stack.indexOf(page)
        cur = stack.currentIndex()
        dlg = QDialog(self)
        dlg.setWindowTitle(title)
        dlg.resize(860, 720)
        dv = QVBoxLayout(dlg)
        hidden = [page._splitter.widget(1), page.action_bar]
        states = [widget.isHidden() for widget in hidden]
        for widget in hidden:widget.hide()
        dv.addWidget(page)
        page.show()
        if note_text:
            note = QLabel(note_text)
            note.setWordWrap(True)
            note.setStyleSheet(f'color:{self.main.theme.MUTED};')
            dv.addWidget(note)
        okb = QPushButton('确定')
        okb.clicked.connect(dlg.accept)
        dv.addWidget(okb)
        cancelb = QPushButton('取消')
        cancelb.clicked.connect(dlg.reject)
        dv.addWidget(cancelb)
        try:
            dlg.exec()
        finally:
            stack.insertWidget(idx, page)
            stack.setCurrentIndex(cur)
            for widget, was_hidden in zip(hidden, states):widget.setVisible(not was_hidden)
        return dlg

    def add_step(self):
        from PySide6.QtWidgets import QInputDialog
        # _page_defs 是 (title, cls) 二元组, 不是三元组。
        # 只收 FunctionPage 子类: 合并/台账/设置等页没有 _op_widget/processor。
        from app.pages.base import FunctionPage
        page_map = {}
        for _n, _cls in self.main._page_defs:
            if _cls is not None and issubclass(_cls, FunctionPage):
                page_map[_n] = _cls
        names = sorted(page_map)
        if not names:
            QMessageBox.information(self, self.main.APP_NAME,
                                    '没有可用的功能页')
            return
        name, ok = QInputDialog.getItem(self, '添加步骤 - 选择功能',
                                        '功能页:', names, 0, False)
        if not ok:
            return
        tidx = page_index(self.main._page_defs, name)
        if tidx < 0:
            QMessageBox.warning(self, self.main.APP_NAME,
                                f'未找到页面: {name}')
            return
        page = self.main.pages[tidx]
        combo = page._op_widget()
        ops_list = []
        if combo is not None:
            ops_list = [combo.itemText(i) for i in range(combo.count())]
        op_name = None
        if ops_list:
            op_name, ok2 = QInputDialog.getItem(self, '添加步骤 - 选择操作',
                                                '操作:', ops_list, 0, False)
            if not ok2:
                return
            pos = combo.findText(op_name)
            if pos >= 0:
                combo.setCurrentIndex(pos)
        dlg = self._show_page_in_dialog(
            page, f'步骤参数 — {name} / {op_name or "(无操作下拉)"}',
            '提示: 「文件/文件夹」可不填 — 若此步不是第一步，运行时自动使用'
            '上一步的输出目录；若是第一步则执行时询问。')
        # 对话框右上角 X = rejected, 早期不检查返回值, 用户"取消"了
        # 参数设置, 步骤照样被加进列表。
        if dlg is not None and hasattr(dlg, 'result') \
                and dlg.result() != QDialog.Accepted:
            return
        options = page.collect_options()
        options.pop('_rows', None)
        # ui_state: 控件级快照(下拉为显示名), 保证运行时能精确还原
        ui_state = page.capture_state()
        self._steps.append({'page': name, 'op': op_name or '',
                            'page_obj': page, 'options': options,
                            'ui_state': ui_state})
        self.steps_list.addItem(
            f'{len(self._steps)}. [{name}] {op_name or "—"}')

    def edit_step(self):
        row = self.steps_list.currentRow()
        if row < 0 or row >= len(self._steps):
            QMessageBox.information(self, self.main.APP_NAME,
                                    '请先选择要编辑的步骤')
            return
        step = self._steps[row]
        page = step.get('page_obj')
        if page is None or not hasattr(page, 'restore_state'):
            QMessageBox.warning(self, self.main.APP_NAME,
                                f'步骤 {row + 1} 找不到对应功能页'
                                f'(「{step.get("page")}」), 请移除后重新添加')
            return
        # 先把页面参数恢复成步骤记录的值, 编辑所见即所得
        before = page.capture_state()
        page.restore_state(step.get('ui_state') or step.get('options', {}))
        dlg = self._show_page_in_dialog(
            page, f"编辑步骤 {row + 1} — {step.get('page')} / {step.get('op')}")
        if dlg is not None and hasattr(dlg, 'result') and dlg.result() != QDialog.Accepted:
            page.restore_state(before)
            return
        step['options'] = page.collect_options()
        step['ui_state'] = page.capture_state()
        # 用户在对话框里改了操作, 标签和台账里的 op 也必须跟着改 ——
        # 早期只回写 options/ui_state, 列表仍显示旧操作, 让人以为没改成。
        _o = step['options']
        new_op = ''
        if isinstance(_o, dict):
            new_op = str(_o.get('op_name') or _o.get('op') or '')
        if new_op:
            step['op'] = new_op
        self.steps_list.item(row).setText(
            f"{row + 1}. [{step.get('page')}] {step.get('op') or '—'}")

    def remove_step(self):
        row = self.steps_list.currentRow()
        if row < 0:
            return
        self.steps_list.takeItem(row)
        if row < len(self._steps):
            self._steps.pop(row)
        for i in range(self.steps_list.count()):
            txt = self.steps_list.item(i).text()
            parts = txt.split('. ', 1)
            if len(parts) == 2:
                self.steps_list.item(i).setText(f'{i + 1}. {parts[1]}')

    def move(self, delta):
        row = self.steps_list.currentRow()
        n = self.steps_list.count()
        if row < 0 or n == 0:
            return
        new = max(0, min(n - 1, row + delta))
        if new == row:
            return
        item = self.steps_list.takeItem(row)
        self.steps_list.insertItem(new, item)
        self.steps_list.setCurrentRow(new)
        if 0 <= row < len(self._steps):
            s = self._steps.pop(row)
            self._steps.insert(max(0, min(len(self._steps), row + delta)), s)
        # 编号必须重排: 早期只挪控件, 列表会显示 "2. [B] 1. [A]"
        for i in range(self.steps_list.count()):
            txt = self.steps_list.item(i).text()
            parts = txt.split('. ', 1)
            if len(parts) == 2:
                self.steps_list.item(i).setText(f'{i + 1}. {parts[1]}')

    # ----------------------------------------------------------- 命名方案
    def _reload_pipelines(self):
        self.pipe_combo.clear()
        for name in sorted(ParamStore().load_pipelines()):
            self.pipe_combo.addItem(name)

    def _save_pipeline(self):
        from PySide6.QtWidgets import QInputDialog
        if not self._steps:
            QMessageBox.information(self, self.main.APP_NAME,
                                    '当前没有步骤可保存')
            return
        name, ok = QInputDialog.getText(self, '保存流水线方案', '方案名称:')
        if ok and name.strip():
            steps = [{'page': s.get('page'), 'op': s.get('op'),
                      'options': s.get('options', {}),
                      'ui_state': s.get('ui_state', {})} for s in self._steps]
            ParamStore().save_pipeline(name.strip(), steps)
            self._reload_pipelines()
            self.main.show_status('流水线方案已保存: ' + name.strip())

    def _load_pipeline(self):
        name = self.pipe_combo.currentText()
        if not name:
            return
        pl = ParamStore().load_pipelines().get(name, {})
        steps = pl.get('steps', [])
        self._steps = []
        self.steps_list.clear()
        for i, s in enumerate(steps, 1):
            # 找回对应页面实例, 步骤参数保留在字典里(运行时恢复)
            page = None
            try:
                idx = page_index(self.main._page_defs, s.get('page', ''))
                if idx >= 0:
                    page = self.main.pages[idx]
            except Exception:
                page = None
            self._steps.append({'page': s.get('page', ''),
                                'op': s.get('op', ''),
                                'page_obj': page,
                                'options': dict(s.get('options', {})),
                                'ui_state': dict(s.get('ui_state', {}))})
            self.steps_list.addItem(
                f"{i}. [{s.get('page')}] {s.get('op') or '—'}")
        if not self._steps:
            QMessageBox.information(self, self.main.APP_NAME, '该方案没有步骤')
        else:
            self.main.show_status(f'已载入流水线方案: {name} '
                                  f'({len(self._steps)} 个步骤)')

    def _delete_pipeline(self):
        name = self.pipe_combo.currentText()
        if name:
            ParamStore().delete_pipeline(name)
            self._reload_pipelines()

    # --------------------------------------------------------------- 执行
    def run_pipeline(self):
        from app.pipeline import start
        start(self)



    def _write_pipe_undo(self, actions):
        """把整条流水线的撤销动作合并写入清单(schema 与 BatchWorker 一致)。"""
        from datetime import datetime as _dt
        now = _dt.now()
        task_id = now.strftime('%Y%m%d_%H%M%S_') + format(
            now.microsecond // 1000, '03d')
        try:
            os.makedirs(os.path.dirname(self.main.UNDO_MANIFEST) or '.',
                        exist_ok=True)
            with open(self.main.UNDO_MANIFEST, 'w', encoding='utf-8') as fh:
                json.dump({'task_id': task_id, 'actions': actions},
                          fh, ensure_ascii=False, indent=1)
        except Exception:
            pass


def page_index(page_defs, title):
    for i, (name, _cls) in enumerate(page_defs):
        if name == title:
            return i
    return -1        # 原先兜底返回 0, 会把步骤静默绑到 pages[0](首页)


# ================================================================= 全局设置
class SettingsPage(QWidget):
    title = '全局设置'

    def __init__(self, parent_main):
        super().__init__()
        self.main = parent_main
        v = QVBoxLayout(self)
        v.setContentsMargins(24, 18, 24, 16)
        v.setSpacing(12)
        self._page_header = PageHeader(
            '全局设置', 'settings',
            '自定义界面主题与强调色、默认启动页面、本地数据目录与已保存的参数方案。',
            self.main.theme,
        )
        v.addWidget(self._page_header)

        # 外观与启动卡片
        appear_box = QFrame()
        appear_box.setProperty('surfaceCard', True)
        appear_v = QVBoxLayout(appear_box)
        appear_v.setContentsMargins(18, 14, 18, 14)
        appear_v.setSpacing(10)
        appear_hdr = QLabel('外观与启动')
        appear_hdr.setProperty('role', 'section')
        appear_v.addWidget(appear_hdr)
        form = QFormLayout()
        form.setLabelAlignment(Qt.AlignLeft)
        form.setSpacing(10)
        self.startup_combo = QComboBox()
        self.startup_combo.setMaximumWidth(280)
        self.startup_combo.addItems(('首页', '任务台账', '办公模板库',
                                     '任务流水线'))
        ui = ParamStore().load_ui()
        last = ui.get('startup_page', '首页')
        if last in ('任务台账', '办公模板库', '任务流水线'):
            self.startup_combo.setCurrentText(last)
        form.addRow('启动时显示', self.startup_combo)
        self.startup_combo.currentIndexChanged.connect(self._save_startup)

        self.mode_combo = QComboBox()
        self.mode_combo.setMaximumWidth(280)
        self.mode_combo.addItems(('浅色', '深色'))
        th = ParamStore().get_theme()
        self.mode_combo.setCurrentIndex(1 if th.get('mode') == 'dark' else 0)
        form.addRow('界面主题', self.mode_combo)
        self.mode_combo.currentIndexChanged.connect(self._change_theme)

        self.accent_combo = QComboBox()
        from app.theme import ACCENT_PRESETS
        for name, _hex in ACCENT_PRESETS:
            self.accent_combo.addItem(name)
        cur = th.get('accent', '#0F6B6B')
        for i, (_n, hx) in enumerate(ACCENT_PRESETS):
            if hx.lower() == cur.lower():
                self.accent_combo.setCurrentIndex(i)
        self.accent_combo.hide()
        self.accent_combo.currentIndexChanged.connect(self._change_theme)

        swatch_row = QWidget()
        sh = QHBoxLayout(swatch_row)
        sh.setContentsMargins(0, 0, 0, 0)
        sh.setSpacing(10)
        self._accent_swatches = []
        for i, (name, hx) in enumerate(ACCENT_PRESETS):
            sw = QPushButton('')
            sw.setObjectName(f'accentSwatch_{name}')
            sw.setProperty('swatch', True)
            sw.setProperty('keepStyle', True)
            sw.setCheckable(True)
            sw.setFixedSize(28, 28)
            sw.setToolTip(f'{name} ({hx})')
            sw.setCursor(Qt.PointingHandCursor)
            sw.clicked.connect(lambda _=False, idx=i: self._pick_accent(idx))
            sh.addWidget(sw)
            self._accent_swatches.append((sw, hx))
        self._accent_name_lbl = QLabel('')
        self._accent_name_lbl.setProperty('role', 'accentTag')
        sh.addWidget(self._accent_name_lbl)
        sh.addStretch(1)
        form.addRow('强调色', swatch_row)

        self.font_combo = QComboBox()
        self.font_combo.setMaximumWidth(280)
        self.font_combo.addItems(('标准', '大', '特大'))
        fs = th.get('font_scale', 1.0)
        self.font_combo.setCurrentIndex(0 if fs <= 1.0 else (1 if fs <= 1.12
                                                             else 2))
        form.addRow('字号', self.font_combo)
        self.font_combo.currentIndexChanged.connect(self._change_theme)

        self.workers_combo = QComboBox()
        self.workers_combo.setMaximumWidth(280)
        self.workers_combo.setToolTip(
            '图片、PDF、文本及 Office 独立文件批处理自动并发提速；'
            'Office 格式转换、打印、重命名、合并与 OCR 自动保持单线程以确保稳定。')
        cur_w = ParamStore().get_max_workers()
        w_opts = [
            (1, '1 线程（单线程保守）'),
            (2, '2 线程'),
            (4, '4 线程（推荐）'),
            (6, '6 线程'),
            (8, '8 线程'),
        ]
        if all(n != cur_w for n, _lbl in w_opts):
            w_opts.append((cur_w, f'{cur_w} 线程（当前）'))
            w_opts.sort(key=lambda it: it[0])
        for n, lbl in w_opts:
            self.workers_combo.addItem(lbl, n)
        w_idx = self.workers_combo.findData(cur_w)
        if w_idx >= 0:
            self.workers_combo.setCurrentIndex(w_idx)
        self.workers_combo.currentIndexChanged.connect(self._save_workers)
        form.addRow('批处理并发', self.workers_combo)

        from app import shell_integration
        self.context_menu_cb = QCheckBox(
            '资源管理器右键菜单显示「用青雁批量工具箱处理」（仅当前用户）')
        self.context_menu_cb.setObjectName('settings_contextMenuCb')
        self.context_menu_cb.setToolTip(
            '仅写入当前用户 HKCU 注册表，无需管理员权限；可随时勾选关闭，卸载时自动清理。')
        self.context_menu_cb.setChecked(shell_integration.is_context_menu_enabled())
        self.context_menu_cb.toggled.connect(self._toggle_context_menu)
        form.addRow('右键菜单集成', self.context_menu_cb)

        appear_v.addLayout(form)
        v.addWidget(appear_box)
        self._style_swatches()

        gb = QFrame()
        gb.setProperty('surfaceCard', True)
        gv = QVBoxLayout(gb)
        gv.setContentsMargins(18, 14, 18, 14)
        gv.setSpacing(10)
        gb_hdr = QLabel('数据与日志（全部本地）')
        gb_hdr.setProperty('role', 'section')
        gv.addWidget(gb_hdr)
        info = QLabel(
            '任务记录、收藏与参数均保存在本机。\n'
            f'{self.main.APP_DATA_DIR}\n'
            '卸载应用时保留这些数据，重新安装后可继续使用。')
        info.setProperty('role', 'muted')
        info.setWordWrap(True)
        info.setTextInteractionFlags(Qt.TextSelectableByMouse)
        gv.addWidget(info)
        brow = WrapRow()
        self._dir_btns = []
        for label, fn in (
            ('打开数据目录', lambda: os.startfile(self.main.APP_DATA_DIR)),
            ('打开日志目录', lambda: os.startfile(os.path.join(self.main.APP_DATA_DIR, 'logs'))),
            ('打开回收备份区', lambda: os.startfile(self.main.TRASH_DIR)),
        ):
            btn = QPushButton(label)
            btn.setIcon(icons.get_icon('folder_open', 14, self.main.theme.ACCENT_BRIGHT))
            btn.setCursor(Qt.PointingHandCursor)
            btn.clicked.connect(fn)
            self._dir_btns.append(btn)
            brow.addWidget(btn)
        brow.addStretch(1)
        gv.addLayout(brow)
        v.addWidget(gb)

        gb2 = QFrame()
        gb2.setProperty('surfaceCard', True)
        g2v = QVBoxLayout(gb2)
        g2v.setContentsMargins(18, 14, 18, 14)
        g2v.setSpacing(10)
        gb2_hdr = QLabel('参数方案管理')
        gb2_hdr.setProperty('role', 'section')
        g2v.addWidget(gb2_hdr)
        self.preset_table = QTableWidget(0, 4)
        self.preset_table.setHorizontalHeaderLabels(
            ('方案名', '页面', '操作', '保存时间'))
        self.preset_table.verticalHeader().setVisible(False)
        self.preset_table.setShowGrid(False)
        self.preset_table.setAlternatingRowColors(True)
        self.preset_table.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.preset_table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.preset_table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeToContents)
        self.preset_table.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeToContents)
        self.preset_table.setEditTriggers(QTableWidget.NoEditTriggers)
        g2v.addWidget(self.preset_table)
        pb = WrapRow()
        self._refresh_presets_btn = None
        for text, cb in (('删除选中方案', self._del_preset),
                         ('导出全部方案…', self._export_presets),
                         ('导入方案…', self._import_presets),
                         ('刷新', self.refresh_presets)):
            b = QPushButton(text)
            b.setCursor(Qt.PointingHandCursor)
            if text == '刷新':
                b.setIcon(icons.get_icon('refresh', 14, self.main.theme.INK))
                self._refresh_presets_btn = b
            b.clicked.connect(cb)
            pb.addWidget(b)
        pb.addStretch(1)
        g2v.addLayout(pb)
        v.addWidget(gb2, 1)
        self._presets_loaded = False

    def _pick_accent(self, idx: int):
        if idx != self.accent_combo.currentIndex():
            self.accent_combo.setCurrentIndex(idx)
        else:
            self._style_swatches()

    def _style_swatches(self):
        cur = self.accent_combo.currentIndex()
        ring = '#FFFFFF' if self.main.theme.mode == 'dark' else '#141C1B'
        from app.theme import ACCENT_PRESETS
        if hasattr(self, '_accent_name_lbl') and 0 <= cur < len(ACCENT_PRESETS):
            self._accent_name_lbl.setText(ACCENT_PRESETS[cur][0])
        for i, (sw, hx) in enumerate(getattr(self, '_accent_swatches', [])):
            selected = i == cur
            sw.blockSignals(True)
            sw.setChecked(selected)
            sw.blockSignals(False)
            sw.setStyleSheet(
                f'background:{hx};border-radius:14px;'
                + (f'border:3px solid {ring};' if selected else 'border:2px solid transparent;')
            )

    def refresh_theme_icons(self):
        th = self.main.theme
        for btn in getattr(self, '_dir_btns', ()):
            btn.setIcon(icons.get_icon('folder_open', 14, th.ACCENT_BRIGHT))
        if getattr(self, '_refresh_presets_btn', None) is not None:
            self._refresh_presets_btn.setIcon(icons.get_icon('refresh', 14, th.INK))

    def sync_theme_controls(self):
        th = self.main.theme
        self.mode_combo.blockSignals(True)
        self.mode_combo.setCurrentIndex(1 if th.mode == 'dark' else 0)
        self.mode_combo.blockSignals(False)
        from app.theme import ACCENT_PRESETS
        self.accent_combo.blockSignals(True)
        for i, (_n, hx) in enumerate(ACCENT_PRESETS):
            if hx.lower() == th.accent.lower():
                self.accent_combo.setCurrentIndex(i)
                break
        self.accent_combo.blockSignals(False)
        self.font_combo.blockSignals(True)
        self.font_combo.setCurrentIndex(
            0 if th.font_scale <= 1.0 else (1 if th.font_scale <= 1.12 else 2))
        self.font_combo.blockSignals(False)
        self._style_swatches()

    def _change_theme(self, _idx=0):
        from app.theme import ACCENT_PRESETS
        mode = 'dark' if self.mode_combo.currentText() == '深色' else 'light'
        accent = ACCENT_PRESETS[self.accent_combo.currentIndex()][1]
        scale = (1.0, 1.12, 1.25)[self.font_combo.currentIndex()]
        self.main.apply_theme(mode, accent, scale)

    def _save_startup(self, _=None):
        try:
            ParamStore().save_ui({'startup_page':
                                  self.startup_combo.currentText()})
        except Exception:
            pass

    def _save_workers(self, _=None):
        n = self.workers_combo.currentData()
        if n is None:
            return
        try:
            ParamStore().set_max_workers(int(n))
            msg = f'批处理并发已设为 {int(n)} 线程'
            self.main.show_status(msg)
            if hasattr(self.main, 'show_toast'):
                self.main.show_toast(msg, tone='info')
        except Exception:
            pass

    def _toggle_context_menu(self, enabled: bool):
        from app import shell_integration
        if enabled:
            ok = shell_integration.register_context_menu()
            msg = '已添加资源管理器右键菜单（仅当前用户）' if ok else '添加右键菜单失败，请检查系统环境'
        else:
            ok = shell_integration.unregister_context_menu()
            msg = '已移除资源管理器右键菜单' if ok else '移除右键菜单失败'
        if not ok and enabled:
            self.context_menu_cb.blockSignals(True)
            self.context_menu_cb.setChecked(False)
            self.context_menu_cb.blockSignals(False)
        self.main.show_status(msg)
        if hasattr(self.main, 'show_toast'):
            self.main.show_toast(msg, tone='ok' if ok else 'warn')

    def refresh_presets(self):
        self._presets_loaded = True
        presets = ParamStore().load_presets()
        self.preset_table.setRowCount(0)
        for name, p in sorted(presets.items()):
            r = self.preset_table.rowCount()
            self.preset_table.insertRow(r)
            self.preset_table.setItem(r, 0, QTableWidgetItem(name))
            self.preset_table.setItem(r, 1, QTableWidgetItem(p.get('page', '')))
            self.preset_table.setItem(r, 2, QTableWidgetItem(p.get('op') or '—'))
            self.preset_table.setItem(r, 3, QTableWidgetItem(p.get('time', '')))

    def _del_preset(self):
        r = self.preset_table.currentRow()
        if r < 0:
            QMessageBox.information(self, self.main.APP_NAME,
                                    '请先选择要删除的方案')
            return
        name = self.preset_table.item(r, 0).text()
        ParamStore().delete_preset(name)
        self.refresh_presets()
        self.main.show_status('已删除方案: ' + name)

    def _export_presets(self):
        out, _ = QFileDialog.getSaveFileName(self, '导出全部方案',
                                             'qingyan_presets.json',
                                             'JSON (*.json)')
        if out:
            n = ParamStore().export_presets(out)
            QMessageBox.information(self, self.main.APP_NAME,
                                    f'已导出 {n} 个方案:\n{out}')

    def _import_presets(self):
        f, _ = QFileDialog.getOpenFileName(self, '导入方案', '', 'JSON (*.json)')
        if f:
            n = ParamStore().import_presets(f)
            self.refresh_presets()
            QMessageBox.information(self, self.main.APP_NAME, f'已导入 {n} 个方案')


# ================================================================= 帮助中心
class HelpPage(QWidget):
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
        self._help_open_btn.clicked.connect(lambda: os.startfile(self.main.APP_DATA_DIR))
        dcl.addWidget(self._help_open_btn, 0, Qt.AlignLeft)
        dv.addWidget(dcard)
        dv.addStretch(1)
        tabs.addTab(data_tab, '数据与备份')

        v.addWidget(tabs, 1)

    def refresh_theme_icons(self):
        if hasattr(self, '_help_open_btn'):
            self._help_open_btn.setIcon(
                icons.get_icon('folder_open', 14, self.main.theme.ACCENT_BRIGHT))


# ==================================================================== 关于
class AboutPage(QWidget):
    title = '关于'

    def __init__(self, parent_main=None):
        super().__init__()
        self.main = parent_main
        from app.theme import Theme
        th = parent_main.theme if parent_main is not None else Theme()
        ver = parent_main.APP_VERSION if parent_main is not None else '5.2.0'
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
        hcol.addLayout(trow)

        sub = QLabel('面向 Windows 的免费、离线优先桌面批量处理与 AI 自主执行工作台。')
        sub.setProperty('role', 'muted')
        sub.setWordWrap(True)
        hcol.addWidget(sub)

        pills = WrapRow()
        for tag in ('23 个功能模块', '196 项离线操作', '内置 RapidOCR 离线识别', 'AGPL-3.0 开源'):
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


# ================================================================ 办公模板库
class OfficeTemplatesPage(QWidget):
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
        self.tpl_combo = QComboBox()
        self.tpl_combo.addItems(list_office_templates())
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
