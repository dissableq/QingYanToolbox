# -*- coding: utf-8 -*-
"""青雁批量工具箱 — Excel 批量工具功能页。"""
from __future__ import annotations

from PySide6.QtWidgets import QCheckBox, QFileDialog, QLineEdit, QSpinBox

from app.pages.base import FunctionPage, make_combo as _combo
from engine.core import FileResult
from engine import advanced_ops, extra_ops, office_ops


class ExcelPage(FunctionPage):
    title = 'Excel 工具'
    kind = 'excel'
    EXPECTED_EXTS = ('.xlsx', '.xlsm')
    OP_HINTS = {
        '查找替换': '替换所有工作表单元格里的文字，支持正则表达式',
        '删除空行': '删除整行都没有内容的行',
        '删除重复行': '整行内容完全相同的行只保留第一行',
        '删除空白列': '删除整列都没有内容的列',
        '删除空白 Sheet': '删除没有任何数据的空工作表',
        '公式转值': '把公式固定成计算结果，防止引用失效变成 #REF',
        '删除图片': '删除表格里的浮动图片',
        '删除宏': '把含宏的 xlsm 另存为不含宏的 xlsx',
        '删除页眉页脚': '清空打印时每页顶部/底部的页眉页脚',
        '设置页眉页脚': '设置打印时每页的页眉/页脚文字',
        '添加水印': '打印预览时每页页眉显示浅色水印文字',
        'Sheet 改名': '批量替换工作表名称里的文字',
        'Sheet 排序': '按名称顺序给所有工作表排序',
        '删除指定 Sheet': '按名称删除指定的工作表（逗号分隔多个）',
        '插入 Sheet': '在指定位置插入一个新的空白工作表',
        '按 Sheet 拆分': '每个工作表另存为一个独立文件',
        '按行数拆分': '把数据按每 N 行拆成多个文件（首行表头自动保留）',
        '转 CSV': '另存为 CSV 纯文本格式（取第一个工作表）',
        '转 TXT': '另存为制表符分隔的 TXT 文本',
        '转 HTML': '另存为带表格边框的网页文件',
        '清空元数据': '抹掉作者、标题等文档属性，保护隐私',
        '修改元数据': '修改文档的作者等属性',
        '压缩重存': '重新压缩文件，体积变小，内容不变',
        '提取图片': '把工作簿里嵌入的图片导出保存为独立图片文件',
        '敏感信息一键脱敏': '自动打码非公式单元格里的手机号、身份证、邮箱和银行卡号',
        '表格一键美化': '一键添加表头浅蓝底纹、细边框、冻结首行并自适应列宽',
    }
    desc = ('Excel 批量处理：内容替换、行列清理、公式、Sheet 管理、页眉页脚、'
            '脱敏/美化/提图、拆分合并、格式转换、元数据')
    OPS = ('查找替换', '删除空行', '删除重复行', '删除空白列', '删除空白 Sheet',
           '公式转值', '删除图片', '删除宏', '删除页眉页脚', '设置页眉页脚',
           '添加水印', 'Sheet 改名', 'Sheet 排序', '删除指定 Sheet',
           '插入 Sheet', '按 Sheet 拆分', '按行数拆分', '转 CSV', '转 TXT',
           '转 HTML', '清空元数据', '修改元数据', '压缩重存',
           '提取图片', '敏感信息一键脱敏', '表格一键美化')
    REQUIRED_FIELDS = {'查找替换': (('find', '查找内容'),),
                       '添加水印': (('wm', '水印文字'),),
                       'Sheet 改名': (('find', '查找内容'),),
                       '删除指定 Sheet': (('sheet_names', '指定 Sheet'),),
                       '插入 Sheet': (('sheet_new_name', '新名称'),)}
    OP_FIELDS = {
        '查找替换': ('find', 'replace', 'regex_cb'),
        '添加水印': ('wm',),
        '设置页眉页脚': ('header', 'footer'),
        'Sheet 改名': ('find', 'replace'),
        '删除指定 Sheet': ('sheet_names',),
        '插入 Sheet': ('sheet_pos', 'sheet_new_name'),
        '按行数拆分': ('rows_per',),
        '修改元数据': ('meta_author', 'meta_title'),
    }

    def build_options(self, form):
        self._field(form, 'op', '操作', _combo(self.OPS))
        self._field(form, 'find', '查找', QLineEdit())
        self._field(form, 'replace', '替换为', QLineEdit())
        self._field(form, 'regex_cb', '', QCheckBox('使用正则表达式'))
        self._field(form, 'wm', '水印文字', QLineEdit())
        self._field(form, 'header', '页眉', QLineEdit())
        self._field(form, 'footer', '页脚', QLineEdit())
        sn = QLineEdit()
        sn.setPlaceholderText('Sheet 名, 逗号分隔')
        self._field(form, 'sheet_names', '指定 Sheet', sn)
        sp = QSpinBox()
        sp.setRange(1, 999)
        sp.setValue(1)
        self._field(form, 'sheet_pos', '插入位置(第N个)', sp)
        nn = QLineEdit()
        nn.setPlaceholderText('新 Sheet 名')
        self._field(form, 'sheet_new_name', '新名称', nn)
        rp = QSpinBox()
        rp.setRange(1, 1000000)
        rp.setValue(1000)
        self._field(form, 'rows_per', '每份行数(拆分)', rp)
        self._field(form, 'meta_author', '作者', QLineEdit())
        self._field(form, 'meta_title', '标题', QLineEdit())
        self._dir_field(form, 'out_dir', '输出目录',
                        placeholder='留空=就地修改(自动保存到“备份”文件夹)',
                        btn_text='输出到…', slot=self.pick_out)
        self.ext_edit.setText('.xlsx,.xlsm')

    def pick_out(self):
        d = QFileDialog.getExistingDirectory(self, '选择输出目录')
        if d:
            self._widgets['out_dir'].setText(d)

    def _collect_op(self):
        op = self._widgets['op'].currentText()
        key_map = {'查找替换': 'replace', '删除空行': 'del_blank',
                   '删除重复行': 'del_dup', '删除空白列': 'del_blank_col',
                   '删除空白 Sheet': 'del_blank_sheet', '公式转值': 'formula',
                   '删除图片': 'rmimg', '删除宏': 'nomacro',
                   '删除页眉页脚': 'hf_del', '设置页眉页脚': 'hf',
                   '添加水印': 'wm', 'Sheet 改名': 'rename',
                   'Sheet 排序': 'sort', '删除指定 Sheet': 'sheet_del',
                   '插入 Sheet': 'sheet_ins', '按 Sheet 拆分': 'split_sheet',
                   '按行数拆分': 'split_rows', '转 CSV': 'csv',
                   '转 TXT': 'txt', '转 HTML': 'html',
                   '清空元数据': 'meta_c', '修改元数据': 'meta_m',
                   '压缩重存': 'compress', '提取图片': 'extimg',
                   '敏感信息一键脱敏': 'desensitize', '表格一键美化': 'beautify'}
        o = {'op': op, 'key': key_map.get(op, '')}
        if op == '查找替换':
            o['find'] = self._widgets['find'].text()
            o['replace'] = self._widgets['replace'].text()
            o['regex'] = self._widgets['regex_cb'].isChecked()
        elif op == '添加水印':
            o['wm_text'] = self._widgets['wm'].text() or '青雁水印'
        elif op == '设置页眉页脚':
            o['header_text'] = self._widgets['header'].text()
            o['footer_text'] = self._widgets['footer'].text()
        elif op == 'Sheet 改名':
            # 引擎按 find/replace 做子串替换改名; 早期这个分支被上一行的
            # in (...) 提前吃掉, 于是永远传不出 find/replace, 功能全废。
            o['find'] = self._widgets['find'].text()
            o['replace'] = self._widgets['replace'].text()
        elif op == '删除指定 Sheet':
            o['sheet_names'] = self._widgets['sheet_names'].text()
        elif op == '插入 Sheet':
            o['sheet_pos'] = self._widgets['sheet_pos'].value()
            o['new_sheet_name'] = self._widgets['sheet_new_name'].text()
        elif op == '按行数拆分':
            o['xlsx_rows_per'] = self._widgets['rows_per'].value()
        elif op == '修改元数据':
            o['meta_mode'] = '修改'
            o['meta_author'] = self._widgets['meta_author'].text()
            o['meta_title'] = self._widgets['meta_title'].text()
        elif op == '清空元数据':
            o['meta_mode'] = '清空'
        if 'out_dir' in self._widgets:
            o['out_dir'] = self._widgets['out_dir'].text().strip()
        return o

    def collect_options(self):
        return self._collect_op()

    def _convert(self, path, options):
        tgt = options.get('key')
        return advanced_ops.xlsx_convert_format(
            path, {**options, 'xlsx_target': tgt})

    def _del_blank_col(self, path, options):
        import openpyxl
        wb = openpyxl.load_workbook(path)
        n = 0
        for ws in wb.worksheets:
            for c in range(ws.max_column, 0, -1):
                if all((ws.cell(row=r, column=c).value in (None, ''))
                       for r in range(1, ws.max_row + 1)):
                    ws.delete_cols(c)
                    n += 1
        if n == 0:
            return FileResult(path, 'skipped', '无空白列')
        out, undo = advanced_ops._out(path, options, '_nc')
        wb.save(out)
        return FileResult(path, 'ok', f'删除空白列 {n} 个', out, undo=undo)

    def processor(self):
        o = self._collect_op()
        key = o.get('key')
        return {
            'csv': self._convert, 'txt': self._convert, 'html': self._convert,
            'del_blank_col': self._del_blank_col,
            'replace': office_ops.xlsx_replace,
            'del_blank': office_ops.xlsx_delete_rows,
            'del_dup': lambda p, op: office_ops.xlsx_delete_rows(
                p, {**op, 'row_mode': 'duplicate'}),
            'formula': office_ops.xlsx_formulas_to_values,
            'rmimg': advanced_ops.xlsx_remove_images,
            'nomacro': advanced_ops.xlsx_remove_macros,
            'hf_del': advanced_ops.xlsx_remove_header_footer,
            'hf': advanced_ops.xlsx_set_header_footer,
            'wm': office_ops.xlsx_watermark,
            'rename': lambda p, op: office_ops.xlsx_sheet_ops(
                p, {**op, 'sheet_op': 'rename'}),
            'sort': lambda p, op: office_ops.xlsx_sheet_ops(
                p, {**op, 'sheet_op': 'sort'}),
            'del_blank_sheet': lambda p, op: office_ops.xlsx_sheet_ops(
                p, {**op, 'sheet_op': 'delete_blank'}),
            'sheet_del': advanced_ops.xlsx_sheet_delete_replace,
            'sheet_ins': advanced_ops.xlsx_sheet_insert,
            'split_sheet': advanced_ops.xlsx_split,
            'split_rows': lambda p, op: advanced_ops.xlsx_split(
                p, {**op, 'xlsx_split_mode': 'rows'}),
            'meta_c': advanced_ops.xlsx_meta, 'meta_m': advanced_ops.xlsx_meta,
            'compress': office_ops.xlsx_compress,
            'extimg': advanced_ops.xlsx_extract_images,
            'desensitize': extra_ops.xlsx_desensitize,
            'beautify': extra_ops.xlsx_beautify,
        }.get(key)
