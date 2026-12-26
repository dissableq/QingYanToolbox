# -*- coding: utf-8 -*-
"""青雁批量工具箱 — 文件整理工具功能页。"""
from __future__ import annotations

import os

from PySide6.QtWidgets import QFileDialog, QLineEdit, QMessageBox

from app.pages.base import FunctionPage, make_combo as _combo
from engine.core import FileResult
from engine import advanced_ops, extra_ops, ops


class FilesPage(FunctionPage):
    title = '文件整理工具'
    kind = 'files'
    OP_HINTS = {
        '导出文件清单': '列出文件夹里所有文件（路径/大小）存成 CSV',
        '导出清单到 Excel': '同上，但生成排版好的 Excel 表格',
        '打包为 zip': '把选中的文件/文件夹压缩成一个 zip',
        '解压 zip': '解压 zip 文件（自动修复中文文件名乱码）',
        '按扩展名分类': '把文件按类型自动移进「jpg/」「pdf/」等子文件夹',
        '按日期分类': '把文件按修改日期自动移进「2026-01-01/」等子文件夹',
        '复制到多目录': '把文件同时复制到多个目标文件夹（分号分隔）',
        '多源复制到一处': '把多个文件夹的内容汇总复制到一个目标文件夹',
        '创建同名文件夹': '给每个文件建一个同名文件夹（整理素材常用）',
        '删除文件(进回收备份区)': '删除文件但可在「回收站」页随时恢复',
        '删除文件夹(进回收备份区)': '删除整个文件夹但可随时恢复',
        'Excel 清单批量复制': '按 Excel 清单（源路径|目标路径）批量复制',
        'Excel 批量创建文件/文件夹': '按 Excel 清单（路径|类型）批量创建',
        '冗余命名清理': '自动去掉文件名里的「副本/最终版/(1)」等冗余标记',
        '重复文件查找': '找出内容完全相同的重复文件并生成报告',
        '自动清理重复文件': '重复文件每组自动保留一份，其余移入回收备份区',
        '清理空文件夹': '把空文件夹移入回收备份区（可恢复）',
        '清理空文件': '把 0 字节的空文件移入回收备份区（可恢复）',
        '文件哈希校验': '计算 MD5/SHA 值用于校验文件一致性，导出 CSV',
        '文本行统计': '统计文本文件的行数/字数/字符数，导出 Excel',
        '修改时间批改(固定时间)': '把文件修改时间统一改成指定时间',
        '修改时间批改(按文件名日期)': '从文件名里识别日期并改成该日期',
        '目录拍平(提取全部子文件)': '把所有嵌套子文件夹里的文件统一提取到顶层目录（支持撤销）',
        '双文件夹差异对比': '对比两个文件夹的新增、缺失和内容差异文件，导出 Excel 报告',
    }
    CONFIRM_OPS = {
        '删除文件(进回收备份区)':
            '把选中的 {n} 个文件移入回收备份区？\n'
            '可在「回收站」页随时恢复到原位置。',
        '删除文件夹(进回收备份区)':
            '把选中的 {n} 个文件夹移入回收备份区？\n'
            '可在「回收站」页随时恢复到原位置。',
        '自动清理重复文件':
            '将自动清理重复文件：每组保留最早的一份，'
            '其余 {n} 个起始文件所在的范围内重复副本全部移入回收备份区。\n继续吗？',
        '清理空文件夹':
            '将把范围内的空文件夹移入回收备份区（可恢复）。\n继续吗？',
        '清理空文件':
            '将把范围内的空文件（0 字节）移入回收备份区（可恢复）。\n继续吗？',
    }
    desc = ('文件整理：清单/压缩/解压/分类/复制/拍平/目录对比/删除(可恢复)/'
            'Excel 批量操作/清理')
    OPS = ('导出文件清单', '导出清单到 Excel', '打包为 zip', '解压 zip',
           '按扩展名分类', '按日期分类', '复制到多目录', '多源复制到一处',
           '创建同名文件夹', '删除文件(进回收备份区)',
           '删除文件夹(进回收备份区)', 'Excel 清单批量复制',
           'Excel 批量创建文件/文件夹', '冗余命名清理', '重复文件查找',
           '自动清理重复文件', '清理空文件夹', '清理空文件', '文件哈希校验',
           '文本行统计', '修改时间批改(固定时间)',
           '修改时间批改(按文件名日期)',
           '目录拍平(提取全部子文件)', '双文件夹差异对比')
    REQUIRED_FIELDS = {
        '双文件夹差异对比': (('compare_dir', '对比文件夹'),),
        '复制到多目录': (('targets', '目标目录'),),
        '多源复制到一处': (('merge_target', '汇总目标'),),
        'Excel 清单批量复制': (('excel_edit', 'Excel 清单'),),
        'Excel 批量创建文件/文件夹': (('excel_edit', 'Excel 清单'),),
        '修改时间批改(固定时间)': (('ts_fixed', '目标时间'),),
    }
    OP_FIELDS = {
        '复制到多目录': ('targets',),
        '多源复制到一处': ('merge_target',),
        'Excel 清单批量复制': ('excel_edit',),
        'Excel 批量创建文件/文件夹': ('excel_edit',),
        '文件哈希校验': ('hash_alg',),
        '修改时间批改(固定时间)': ('ts_fixed',),
        '双文件夹差异对比': ('compare_dir',),
    }
    DIR_LEVEL_OPS = frozenset({'清理空文件夹', '清理空文件', '重复文件查找',
                               '自动清理重复文件', '文件哈希校验', '文本行统计',
                               '修改时间批改(固定时间)',
                               '修改时间批改(按文件名日期)',
                               '按扩展名分类', '按日期分类',
                               '删除文件夹(进回收备份区)',
                               'Excel 清单批量复制',
                               'Excel 批量创建文件/文件夹',
                               '目录拍平(提取全部子文件)',
                               '双文件夹差异对比'})

    def build_options(self, form):
        self._field(form, 'op', '操作', _combo(self.OPS))
        self._dir_field(form, 'targets', '目标目录',
                        placeholder='多目标目录, 分号分隔(复制到多目录)',
                        btn_text='选目录', slot=self.pick_targets)
        self._dir_field(form, 'merge_target', '汇总目标',
                        placeholder='汇总目标目录(多源复制)',
                        btn_text='选汇总目录', slot=self.pick_merge)
        self._dir_field(form, 'excel_edit', 'Excel 清单',
                        placeholder='清单 Excel 路径',
                        btn_text='选 Excel', slot=self.pick_excel)
        self._dir_field(form, 'compare_dir', '对比文件夹',
                        placeholder='选择第二个对比文件夹',
                        btn_text='选文件夹', slot=self.pick_compare)
        self._dir_field(form, 'out_dir', '输出目录',
                        placeholder='输出/工作目录(留空=源目录)',
                        btn_text='输出到…', slot=self.pick_out)
        self._field(form, 'hash_alg', '哈希算法', _combo(('md5', 'sha1', 'sha256')))
        tf = QLineEdit()
        tf.setPlaceholderText('YYYY-MM-DD HH:MM:SS(固定时间模式)')
        self._field(form, 'ts_fixed', '目标时间', tf)
        # 信号由基类 _setup_op_fields 统一连接, 避免重复触发
        self.apply_op_fields()

    def pick_compare(self):
        d = QFileDialog.getExistingDirectory(self, '选择对比文件夹')
        if d:
            self._widgets['compare_dir'].setText(d)

    def pick_targets(self):
        d = QFileDialog.getExistingDirectory(self, '选择目标目录')
        if d:
            cur = self._widgets['targets'].text()
            self._widgets['targets'].setText((cur + ';' + d).strip(';'))

    def pick_merge(self, checked=False):
        d = QFileDialog.getExistingDirectory(self, '选择汇总目标目录')
        if d:
            self._widgets['merge_target'].setText(d)

    def pick_excel(self):
        f, _ = QFileDialog.getOpenFileName(self, '选择清单 Excel', '',
                                           'Excel (*.xlsx)')
        if f:
            self._widgets['excel_edit'].setText(f)

    def pick_out(self):
        d = QFileDialog.getExistingDirectory(self, '选择输出目录')
        if d:
            self._widgets['out_dir'].setText(d)

    def collect_options(self):
        op = self._widgets['op'].currentText()
        key_map = {'导出文件清单': 'list', '导出清单到 Excel': 'list_excel',
                   '打包为 zip': 'pack', '解压 zip': 'unzip',
                   '按扩展名分类': 'by_ext', '按日期分类': 'by_date',
                   '复制到多目录': 'copy', '多源复制到一处': 'merge_src',
                   '创建同名文件夹': 'mkdir',
                   '删除文件(进回收备份区)': 'delete',
                   '删除文件夹(进回收备份区)': 'delete_dir',
                   'Excel 清单批量复制': 'copy_by_excel',
                   'Excel 批量创建文件/文件夹': 'create_by_excel',
                   '冗余命名清理': 'cleanup', '重复文件查找': 'dup_find',
                   '自动清理重复文件': 'dup_clean', '清理空文件夹': 'empty_dirs',
                   '清理空文件': 'empty_files', '文件哈希校验': 'hash',
                   '文本行统计': 'tstats',
                   '修改时间批改(固定时间)': 'ts_fixed',
                   '修改时间批改(按文件名日期)': 'ts_name',
                   '目录拍平(提取全部子文件)': 'flatten',
                   '双文件夹差异对比': 'diff_dirs'}
        # op=机内名(process_fileops 等处理器读取), op_name=显示名(台账/确认用)
        o = {'op': key_map.get(op, ''), 'key': key_map.get(op, ''),
             'op_name': op}
        if op == '复制到多目录':
            o['targets'] = self._widgets['targets'].text()
        elif op == '多源复制到一处':
            o['merge_target'] = self._widgets['merge_target'].text()
        elif op in ('Excel 清单批量复制', 'Excel 批量创建文件/文件夹'):
            o['excel_file'] = self._widgets['excel_edit'].text()
        elif op == '双文件夹差异对比':
            o['compare_dir'] = self._widgets['compare_dir'].text().strip()
        if 'out_dir' in self._widgets:
            o['out_dir'] = self._widgets['out_dir'].text().strip()
        o['hash_alg'] = self._widgets['hash_alg'].currentText()
        o['ts_fixed'] = self._widgets['ts_fixed'].text()
        return o

    def processor(self):
        o = self.collect_options()
        key = o.get('key')
        return {
            'list': ops.process_fileops, 'pack': self._pack_multi,
            'unzip': ops.process_zip, 'by_ext': ops.process_fileops,
            'by_date': ops.process_fileops, 'copy': ops.process_fileops,
            'mkdir': ops.process_fileops, 'delete': ops.process_fileops,
            'delete_dir': advanced_ops.files_delete_folder,
            'list_excel': ops.files_export_excel, 'hash': ops.file_hasher,
            'tstats': ops.text_stats,
            'ts_fixed': lambda p, op: ops.touch_timestamps(p, {**op, 'mode': 'fixed'}),
            'ts_name': lambda p, op: ops.touch_timestamps(p, {**op, 'mode': 'from_name'}),
            'dup_find': ops.find_duplicate_files,
            'dup_clean': self._dup_clean_proc,
            'empty_dirs': lambda p, op: ops.cleanup_empty(p, {**op, 'empty_mode': 'empty_dirs'}),
            'empty_files': lambda p, op: ops.cleanup_empty(p, {**op, 'empty_mode': 'empty_files'}),
            'cleanup': self._cleanup_proc,
            'merge_src': self._merge_src,
            'copy_by_excel': self._copy_by_excel,
            'create_by_excel': self._create_by_excel,
            'flatten': extra_ops.files_flatten_dir,
            'diff_dirs': extra_ops.files_diff_dirs,
        }.get(key)

    def _dup_clean_proc(self, path, options):
        return ops.find_duplicate_files(
            path, {**options, 'auto_keep': True,
                   'trash_dir': self.main.TRASH_DIR})

    def _cleanup_proc(self, path, options):
        plan = options.get('_rename_plan') or []
        for oldp, newp, nn in plan:
            if os.path.abspath(oldp) == os.path.abspath(path):
                if os.path.abspath(oldp) == os.path.abspath(newp):
                    return FileResult(path, 'skipped', '无冗余标记')
                os.rename(oldp, newp)
                undo = [{'src': oldp, 'dst': newp}]
                return FileResult(path, 'ok', '清理为 ' + nn, newp, undo=undo)
        return FileResult(path, 'fail', '计划中未找到该文件')

    def _merge_src(self, path, options):
        return advanced_ops.files_merge_folders_op(path, options)

    def _pack_multi(self, path, options):
        """v3: 打包为 zip — 委托 engine.ops_modules.media_files_ops.files_pack_zip。"""
        return advanced_ops.files_pack_zip(path, options)

    def _read_excel_rows(self, options):
        return advanced_ops.load_excel_rows(options.get('excel_file', ''))

    def _copy_by_excel(self, path, options):
        return advanced_ops.files_copy_by_excel_op(path, options)

    def _create_by_excel(self, path, options):
        return advanced_ops.files_create_by_excel_op(path, options)

    def do_run(self):
        opts = self.collect_options()
        op = opts.get('op_name') or opts.get('op')  # 显示名
        if op == '冗余命名清理':
            files = self.current_files()
            if not files:
                QMessageBox.information(self, self.main.APP_NAME, '请先选择文件')
                return
            plan = ops.build_rename_plan(
                files, {'mode': 'cleanup',
                        'cleanup_patterns': ops.CLEANUP_PATTERNS})
            self._plan_cache = plan
            opts['_rename_plan'] = plan
            self._run_dir_level(opts, files=[p[0] for p in plan])
            return
        if op == '打包为 zip':
            paths = [p.strip() for p in self.file_edit.text().split('||')
                     if p.strip() and os.path.exists(p.strip())]
            if not paths:
                QMessageBox.information(self, self.main.APP_NAME,
                                        '请先选择文件或文件夹')
                return
            opts['_src_paths'] = paths
            self._run_dir_level(opts, files=paths, batch=True)
            return
        if op == '多源复制到一处':
            paths = [p.strip() for p in self.file_edit.text().split('||')
                     if p.strip() and os.path.exists(p.strip())]
            opts['_src_paths'] = paths
            self._run_dir_level(opts, files=paths, batch=True)
            return
        if op in self.DIR_LEVEL_OPS:
            self._run_dir_level(opts)
            return
        super().do_run()

    def _run_dir_level(self, opts, files=None, batch=False):
        """目录级操作: 不走逐文件 worker, 直接调用处理器并写台账。

        files 为 None 时处理全部已选路径(与预览一致 —— 早期只取
        split('||')[0], 第二个目录根本不动, 而预览却列了两行);
        files 为列表时逐项调用(如冗余命名清理的每一条计划);
        batch=True 时整批只调用一次(打包/多源合并这类"把 N 项合成一个
        结果"的操作 —— 逐项调用会生成 N 个内容相同的 zip)。
        """
        if files:
            targets = list(files)
        else:
            targets = [p.strip() for p in self.file_edit.text().split('||')
                       if p.strip()]
        targets = [t for t in targets if t and os.path.exists(t)]
        if not targets:
            QMessageBox.information(self, self.main.APP_NAME,
                                    '请先选择有效的文件或文件夹')
            return
        # 危险操作确认(与逐文件执行同一套 CONFIRM_OPS)
        op_name = opts.get('op_name', '')
        confirm_tpl = getattr(self, 'CONFIRM_OPS', {}).get(op_name)
        if confirm_tpl:
            ret = QMessageBox.question(
                self, self.main.APP_NAME, confirm_tpl.format(n=len(targets)))
            if ret != QMessageBox.Yes:
                return
        proc = self.processor()
        if proc is None:
            QMessageBox.information(self, self.main.APP_NAME,
                                    '该操作暂无可用处理器')
            return
        # 交给 BatchWorker 在后台跑。早期这里是主线程同步 for 循环:
        # 大目录去重(整树 MD5)/哈希/打包时界面直接冻结, 没有进度条也取消
        # 不了。worker 会顺带写台账和撤销清单, schema 与逐文件流程一致。
        from engine.core import TaskSpec
        self._autosave_params()
        calls = targets[:1] if batch else targets
        spec = TaskSpec(kind=self.kind, title=self.title,
                        files=calls, options=opts)
        self._start_worker(spec, proc)

    def supports_preview(self):
        return True

    def build_preview(self, files, options):
        rows = [('文件', '将执行')]
        op = options.get('op_name') or options.get('op', '')
        for f in files[:100]:
            nm = os.path.basename(f)
            if op == '按扩展名分类':
                ext = os.path.splitext(nm)[1].lower().lstrip('.') or '无扩展名'
                rows.append((nm, f'移动到 {ext}/ 子目录'))
            elif op == '按日期分类':
                from datetime import datetime
                day = datetime.fromtimestamp(os.path.getmtime(f)).date().isoformat()
                rows.append((nm, f'移动到 {day}/ 子目录'))
            elif op in ('删除文件(进回收备份区)', '删除文件夹(进回收备份区)'):
                rows.append((nm, '移入回收备份区(可恢复)'))
            elif op == '创建同名文件夹':
                rows.append((nm, '创建同名文件夹 ' +
                             os.path.splitext(nm)[0] + '/'))
            else:
                rows.append((nm, options.get('op_name', op)))
        return rows
