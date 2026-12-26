# -*- coding: utf-8 -*-
"""青雁批量工具箱 — 批量重命名功能页。"""
from __future__ import annotations

import os

from PySide6.QtWidgets import QFileDialog, QLineEdit, QMessageBox, QSpinBox

from app.pages.base import FunctionPage, make_combo as _combo
from engine.core import FileResult
from engine import ops


class RenamePage(FunctionPage):
    title = '重命名工具'
    kind = 'rename'
    OP_HINTS = {
        '序号编排': '把文件按顺序改成 001、002…（可加前缀）',
        '查找替换': '替换文件名里的指定文字',
        '加前后缀': '在原文件名前后加固定文字',
        '加日期': '在文件名末尾追加今天的日期',
        '扩展名替换': '只改扩展名，如 .jpg 改 .png（文件内容不变）',
        'Excel 对照表改名(文件)': '按 Excel 两列「原名|新名」的对照关系改名',
        'Excel 对照表改名(文件夹)': '选择父目录，按 Excel 对照关系给其中的子文件夹改名',
        '文件夹序号编排': '选择父目录，把其中的子文件夹按顺序改成 001、002…',
        '大小写转换': '批量把文件名改成全小写、全大写或单词首字母大写',
        '清理特殊字符': '自动把文件名里的多余空格与特殊符号整理为下划线',
    }
    desc = '批量重命名：序号/替换/前后缀/日期/扩展名/大小写/清理字符/Excel 对照表'
    ALWAYS_VISIBLE = ()
    # 重命名页早期没设必填: 查找留空时 base.replace('', 'X') 会把单字符
    # 逐个插进文件名 (report.txt → XrXeXpXoXrXtX.txt), 其他页都有拦截。
    REQUIRED_FIELDS = {
        '查找替换': (('find', '查找内容'),),
        '扩展名替换': (('new_ext', '新扩展名'),),
        'Excel 对照表改名(文件)': (('excel_edit', 'Excel 对照'),),
        'Excel 对照表改名(文件夹)': (('excel_edit', 'Excel 对照'),),
    }
    OP_FIELDS = {
        '序号编排': ('seq_start', 'seq_pad', 'prefix'),
        '查找替换': ('find', 'replace'),
        '加前后缀': ('prefix', 'suffix'),
        '加日期': ('suffix',),
        '扩展名替换': ('new_ext',),
        'Excel 对照表改名(文件)': ('excel_edit',),
        'Excel 对照表改名(文件夹)': ('excel_edit',),
        '文件夹序号编排': ('seq_start', 'seq_pad', 'prefix'),
        '大小写转换': ('case_mode',),
        '清理特殊字符': (),
    }

    def build_options(self, form):
        self.modes = ('序号编排', '查找替换', '加前后缀', '加日期', '扩展名替换',
                      'Excel 对照表改名(文件)', 'Excel 对照表改名(文件夹)',
                      '文件夹序号编排', '大小写转换', '清理特殊字符')
        self._field(form, 'mode', '模式', _combo(self.modes))
        ss = QSpinBox()
        ss.setRange(0, 999999)
        ss.setValue(1)
        self._field(form, 'seq_start', '起始', ss)
        sp = QSpinBox()
        sp.setRange(1, 8)
        sp.setValue(3)
        self._field(form, 'seq_pad', '位数', sp)
        self._field(form, 'find', '查找', QLineEdit())
        self._field(form, 'replace', '替换为', QLineEdit())
        self._field(form, 'prefix', '前缀', QLineEdit())
        self._field(form, 'suffix', '后缀', QLineEdit())
        ne = QLineEdit()
        ne.setPlaceholderText('.jpg')
        self._field(form, 'new_ext', '新扩展名', ne)
        self._field(form, 'case_mode', '转换形式',
                    _combo(('全小写', '全大写', '单词首字母大写')))
        self._dir_field(form, 'excel_edit', 'Excel 对照',
                        placeholder='xlsx 两列: 原名 | 新名',
                        btn_text='选 Excel', slot=self.pick_excel)
        # 信号由基类 _setup_op_fields 统一连接, 此处不再重复连接
        # (重复连接会让一次切换触发多次 apply_op_fields)
        self.apply_op_fields()

    def pick_excel(self):
        f, _ = QFileDialog.getOpenFileName(self, '选择对照 Excel', '',
                                           'Excel (*.xlsx)')
        if f:
            self._widgets['excel_edit'].setText(f)

    def _collect_mode_options(self):
        mode = self._widgets['mode'].currentText()
        mode_map = {'序号编排': 'sequence', '查找替换': 'replace',
                    '加前后缀': 'prefix', '加日期': 'add_date',
                    '扩展名替换': 'ext', 'Excel 对照表改名(文件)': 'excel',
                    'Excel 对照表改名(文件夹)': 'excel_dir',
                    '文件夹序号编排': 'dir_seq',
                    '大小写转换': 'case', '清理特殊字符': 'sanitize'}
        o = {'mode': mode_map.get(mode, 'sequence'), 'op_name': mode}
        if mode in ('序号编排', '文件夹序号编排'):
            o['seq_start'] = self._widgets['seq_start'].value()
            o['seq_pad'] = self._widgets['seq_pad'].value()
            o['prefix'] = self._widgets['prefix'].text()
        elif mode == '查找替换':
            o['find'] = self._widgets['find'].text()
            o['replace'] = self._widgets['replace'].text()
        elif mode == '加前后缀':
            o['prefix'] = self._widgets['prefix'].text()
            o['suffix'] = self._widgets['suffix'].text()
        elif mode == '加日期':
            o['suffix'] = self._widgets['suffix'].text()
        elif mode == '扩展名替换':
            o['new_ext'] = self._widgets['new_ext'].text()
        elif mode == '大小写转换':
            o['case_mode'] = self._widgets['case_mode'].currentText()
        elif mode.startswith('Excel 对照表'):
            o['excel_map'] = self._widgets['excel_edit'].text()
        return o

    def current_files(self):
        mode_widget = self._widgets.get('mode')
        mode = mode_widget.currentText() if mode_widget is not None else ''
        if mode not in ('Excel 对照表改名(文件夹)', '文件夹序号编排'):
            return super().current_files()
        raw = getattr(self, 'file_edit', None)
        paths = [os.path.abspath(p.strip()) for p in raw.text().split('||') if p.strip()] if raw else []
        if len(paths) == 1 and os.path.isdir(paths[0]):
            try:
                paths = [os.path.join(paths[0], name) for name in sorted(os.listdir(paths[0]))]
            except OSError:
                return []
        from engine.backups import is_backup_path
        return self._apply_filters([p for p in paths if os.path.isdir(p) and not is_backup_path(p)])

    def processor(self):
        opts = self.collect_options()
        if opts.get('mode') in ('excel', 'excel_dir'):
            return lambda p, o: ops.rename_by_excel_map(
                p, o.get('_excel_map') or {})
        if opts.get('mode') == 'dir_seq':
            return self._dir_seq_proc
        return ops.process_rename

    def _dir_seq_proc(self, path, options):
        if not os.path.isdir(path):
            return FileResult(path, 'skipped', '非文件夹')
        plan_map = options.get('_dir_plan') or {}
        key = os.path.normcase(os.path.abspath(path))
        if key in plan_map:
            new_path, new_name = plan_map[key]
        else:
            d, _old = os.path.split(path)
            seq = options.get('seq_start', 1) + getattr(self, '_dir_counter', 0)
            self._dir_counter = getattr(self, '_dir_counter', 0) + 1
            pad = int(options.get('seq_pad', 3) or 3)
            prefix = options.get('prefix', '')
            from engine.safety import validate_filename
            new_name = validate_filename(prefix + str(seq).zfill(pad))
            new_path = os.path.join(os.path.abspath(d), new_name)
        if os.path.abspath(new_path) == os.path.abspath(path):
            return FileResult(path, 'skipped', '名称未变化')
        if os.path.exists(new_path):
            return FileResult(path, 'fail', '目标已存在: ' + new_name)
        os.rename(path, new_path)
        undo = [{'src': path, 'dst': new_path}]
        return FileResult(path, 'ok', '→ ' + new_name, new_path, undo=undo)

    def do_run(self):
        opts = self.collect_options()
        # 本页重写了 do_run, 绕过了基类的必填校验, 必须自己补上
        missing = self.validate_required()
        if missing:
            QMessageBox.warning(self, self.main.APP_NAME,
                                '请填写以下参数后再执行：' + '、'.join(missing))
            return
        self._dir_counter = 0
        if opts.get('mode') in ('excel', 'excel_dir'):
            xf = opts.get('excel_map', '')
            if not xf or not os.path.exists(xf):
                QMessageBox.information(self, self.main.APP_NAME,
                                        '请先选择 Excel 对照表')
                return
            try:
                self._excel_map_cache = ops.load_excel_map(xf)
            except Exception as e:
                QMessageBox.warning(self, self.main.APP_NAME,
                                    '读取对照表失败: ' + str(e))
                return
        dir_plan_map = {}
        if opts.get('mode') == 'dir_seq':
            files = self.current_files()
            dirs = [f for f in files if os.path.isdir(f)] if files else []
            if not dirs:
                QMessageBox.information(self, self.main.APP_NAME,
                                        '请先选择包含子文件夹的目录')
                return
            from engine.safety import validate_filename
            plan = []
            try:
                for i, f in enumerate(dirs):
                    d, _old = os.path.split(f)
                    idx = opts.get('seq_start', 1) + i
                    pad = int(opts.get('seq_pad', 3) or 3)
                    new_name = validate_filename(opts.get('prefix', '') + str(idx).zfill(pad))
                    new_path = os.path.join(os.path.abspath(d), new_name)
                    plan.append((f, new_path, new_name))
                    dir_plan_map[os.path.normcase(os.path.abspath(f))] = (new_path, new_name)
            except ValueError as exc:
                QMessageBox.warning(self, self.main.APP_NAME, str(exc))
                return
            self._plan_cache = plan
            self._override_files = [p[0] for p in plan]
        elif opts.get('mode') == 'excel_dir':
            files = self.current_files()
            dirs = [f for f in files if os.path.isdir(f)] if files else []
            if not dirs:
                QMessageBox.information(self, self.main.APP_NAME,
                                        '请先选择包含子文件夹的目录')
                return
            self._override_files = dirs
            self._plan_cache = ops.build_rename_plan(dirs, opts)
        else:
            self._override_files = None
            self._plan_cache = ops.build_rename_plan(self.current_files(), opts)
        from engine.core import TaskSpec
        files = self._override_files or [p[0] for p in self._plan_cache]
        if not files:
            QMessageBox.information(self, self.main.APP_NAME, '请先选择文件')
            return
        options = dict(opts)
        if opts.get('mode') in ('excel', 'excel_dir'):
            options['_excel_map'] = self._excel_map_cache
        elif opts.get('mode') == 'dir_seq':
            options['_dir_plan'] = dir_plan_map
        else:
            options['_rename_plan'] = self._plan_cache
        self._autosave_params()
        spec = TaskSpec(kind=self.kind, title=self.title, files=files,
                        options=options)
        self._start_worker(spec, self.processor())

    def collect_options(self):
        o = self._collect_mode_options()
        return o

    def supports_preview(self):
        return True

    def build_preview(self, files, options):
        mode = options.get('mode')
        mapping = None
        if mode in ('excel', 'excel_dir'):
            xf = options.get('excel_map', '')
            try:
                mapping = ops.load_excel_map(xf) if xf else {}
            except Exception as exc:
                return ('原文件', '状态', '说明'), [('对照表', '错误', f'读取失败：{exc}')]
            rows = [('原名称', '新名称')]
            for f in files:
                old = os.path.basename(f)
                rows.append((old, mapping.get(old, '(对照表中无)')))
            return rows
        if mode == 'dir_seq':
            rows = [('文件夹', '新名称')]
            for i, f in enumerate(files):
                idx = options.get('seq_start', 1) + i
                pad = int(options.get('seq_pad', 3) or 3)
                rows.append((os.path.basename(f),
                             options.get('prefix', '') + str(idx).zfill(pad)))
            return rows
        plan = ops.build_rename_plan(files, options)
        rows = [('原文件名', '新文件名')]
        for _old, _new, nn in plan:
            rows.append((os.path.basename(_old), nn))
        return rows
