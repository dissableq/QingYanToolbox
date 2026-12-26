# -*- coding: utf-8 -*-
"""青雁批量工具箱 — 模板批量生成功能页。"""
from __future__ import annotations

import os

from PySide6.QtWidgets import QFileDialog, QLineEdit, QMessageBox

from app.pages.base import FunctionPage
from engine.core import FileResult
from engine import office_ops


class TemplatePage(FunctionPage):
    title = '模板批量生成'
    kind = 'template'
    MODIFIES_SOURCE = False
    desc = ('模板用 {{字段}} 占位; 数据源 Excel 每行一条, 列名=字段名。\n'
            '支持 docx/xlsx/pptx/txt 模板, 每行数据生成一个文件。')
    OPS = ('生成文档',)

    def _build_ui(self):
        super()._build_ui()
        if hasattr(self, 'file_box'):
            self.file_box.hide()

    def build_options(self, form):
        self._file_field(
            form, 'tpl_edit', '模板',
            placeholder='选择 docx / xlsx / pptx / txt 模板文件',
            btn_text='选模板',
            filt='模板文件 (*.docx *.xlsx *.pptx *.txt)',
        )
        self._file_field(
            form, 'data_edit', '数据源',
            placeholder='选择包含数据的 Excel (.xlsx) 文件',
            btn_text='选数据源',
            filt='Excel (*.xlsx)',
        )
        self._field(form, 'name_col', '文件名列', QLineEdit())
        self._widgets['name_col'].setPlaceholderText('输出文件名列(留空=序号)')
        self._dir_field(form, 'out_dir', '输出目录',
                        placeholder='输出目录(必填)',
                        btn_text='选目录', slot=self.pick_out)
        for attr in ('tpl_edit', 'data_edit', 'out_dir'):
            w = self._widgets.get(attr)
            if isinstance(w, QLineEdit):
                w.textChanged.connect(lambda _=None: self._update_run_hint())
        self.apply_op_fields = lambda: None

    def _update_run_hint(self, file_count=None, use_cached=False):
        hint_w = getattr(self, 'run_hint', None)
        if hint_w is None:
            return
        from app.design import repolish
        tpl = self._widgets['tpl_edit'].text().strip() if 'tpl_edit' in self._widgets else ''
        data = self._widgets['data_edit'].text().strip() if 'data_edit' in self._widgets else ''
        out_dir = self._widgets['out_dir'].text().strip() if 'out_dir' in self._widgets else ''
        missing = []
        if not tpl:
            missing.append('模板文件')
        if not data:
            missing.append('数据源 Excel')
        if not out_dir:
            missing.append('输出目录')
        if missing:
            hint_w.setText('请先填写以下必填项：' + '、'.join(missing))
            hint_w.setProperty('tone', 'muted')
        else:
            hint_w.setText(f'就绪：将按数据源逐行套用模板，输出到：{out_dir}（模板与数据源保持不变）')
            hint_w.setProperty('tone', 'ok')
        repolish(hint_w)
        hint_w.setVisible(True)

    def _pick(self, edit, filt):
        f, _ = QFileDialog.getOpenFileName(self, '选择文件', '', filt)
        if f:
            edit.setText(f)

    def pick_out(self):
        d = QFileDialog.getExistingDirectory(self, '选择输出目录')
        if d:
            self._widgets['out_dir'].setText(d)

    def collect_options(self):
        o = {'template': self._widgets['tpl_edit'].text(),
             'data': self._widgets['data_edit'].text(),
             'name_col': self._widgets['name_col'].text(),
             'out_dir': self._widgets['out_dir'].text()}
        if getattr(self, '_rows_cache', None):
            o['_rows'] = self._rows_cache
        return o

    def processor(self):
        return self._gen_proc

    def _gen_proc(self, path, options):
        tpl = options.get('template', '')
        if not os.path.exists(tpl):
            return FileResult(path, 'fail', '模板不存在')
        rows = options.get('_rows') or []
        if not rows:
            return FileResult(path, 'fail', '无数据行')
        row = rows[options.get('_row_idx', 0)]
        out_dir = options.get('out_dir') or os.path.dirname(tpl)
        os.makedirs(out_dir, exist_ok=True)
        name_col = options.get('name_col', '')
        name = str(row.get(name_col, '')).strip() if name_col else ''
        if not name:
            name = 'doc_' + format(options.get('_row_idx', 0) + 1, '03d')
        for c in '\\/:*?"<>|':
            name = name.replace(c, '_')
        ext = os.path.splitext(tpl)[1]
        out = os.path.join(out_dir, name + ext)
        # 数据里文件名列重复时早期直接覆盖, 结果两个"张三"只剩最后一个,
        # 两行却都报成功。重名改成 张三(1).txt。
        if os.path.exists(out):
            stem, _e = os.path.splitext(out)
            k = 1
            while os.path.exists(f'{stem}({k}){_e}'):
                k += 1
            out = f'{stem}({k}){_e}'
        office_ops.generate_from_template(tpl, row, out)
        return FileResult(path, 'ok', '→ ' + out, out)

    def do_run(self):
        import openpyxl
        opts = self.collect_options()
        if not opts.get('template') or not os.path.exists(opts['template']):
            QMessageBox.information(self, self.main.APP_NAME, '请选择模板文件')
            return
        if not opts.get('data') or not os.path.exists(opts['data']):
            QMessageBox.information(self, self.main.APP_NAME, '请选择数据源 Excel')
            return
        if not opts.get('out_dir'):
            QMessageBox.information(self, self.main.APP_NAME, '请选择输出目录')
            return
        try:
            wb = openpyxl.load_workbook(opts['data'], read_only=True, data_only=True)
            try:
                ws = wb.active
                rows = []
                headers = []
                for i, r in enumerate(ws.iter_rows(values_only=True)):
                    vals = ['' if v is None else str(v).strip() for v in r]
                    if i == 0:
                        headers = vals
                        continue
                    if any(vals):
                        rows.append({headers[j] if j < len(headers) else f'col{j}': v
                                     for j, v in enumerate(vals)})
            finally:
                wb.close()
        except Exception as exc:
            QMessageBox.warning(self, self.main.APP_NAME, f'读取数据源 Excel 失败：{exc}')
            return
        if not rows:
            QMessageBox.information(self, self.main.APP_NAME, '数据源没有数据行')
            return
        self._rows_cache = rows

        def proc(_path, options):
            idx = int(str(_path).replace('row', '') or 0)
            return self._gen_proc(_path, {**options, '_row_idx': idx})

        files = [f'row{i}' for i in range(len(rows))]
        self._autosave_params()
        from engine.core import TaskSpec
        spec = TaskSpec(kind=self.kind, title=self.title, files=files,
                        options={**opts, '_rows': rows})
        self._start_worker(spec, proc)

    def _restore_page_extras(self):
        pass
