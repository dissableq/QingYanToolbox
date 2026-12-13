# -*- coding: utf-8 -*-
"""青雁批量工具箱 — PPT 批量工具功能页。"""
from __future__ import annotations

from PySide6.QtWidgets import QFileDialog, QLineEdit, QSpinBox

from app.pages.base import FunctionPage, make_combo as _combo
from engine import advanced_ops, office_ops


class PptPage(FunctionPage):
    title = 'PPT 工具'
    kind = 'ppt'
    EXPECTED_EXTS = ('.pptx', '.pptm')
    OP_HINTS = {
        '查找替换': '替换每一页文本框里的文字',
        '删除空白页': '删除没有任何文字的页面（纯图片页不受影响）',
        '删除图片': '删除所有页面里插入的图片',
        '删除备注': '清空演讲者备注里的内容',
        '提取备注': '把每页备注导出成一个 TXT 文本',
        '删除宏': '移除演示文稿里的宏组件',
        '删除页眉页脚': '删除页面上的页眉/页脚/日期/编号占位符',
        '添加水印': '在每页加一个文字水印框',
        '设置背景': '给每一页统一填充指定颜色背景',
        '重置背景': '恢复每页为模板默认背景',
        '按页拆分': '把幻灯片按每 N 页拆成多个文件',
        '提取页码范围': '只保留指定页码范围的页面另存',
        '提取图片': '把所有页面里的图片导出成图片文件',
        '清空元数据': '抹掉作者、标题等属性，保护隐私',
        '修改元数据': '修改作者/标题等属性',
        '压缩': '重新压缩文件，体积变小，内容不变',
        '删除指定页': '删除指定的幻灯片页码（如 1,3,5-7）',
    }
    desc = ('PPT 批量处理：内容替换、删指定页、图片/备注/宏清理、页眉页脚、背景、'
            '拆分合并、元数据、压缩')
    OPS = ('查找替换', '删除空白页', '删除指定页', '删除图片', '删除备注', '提取备注',
           '删除宏', '删除页眉页脚', '添加水印', '设置背景', '重置背景',
           '按页拆分', '提取页码范围', '提取图片', '清空元数据', '修改元数据',
           '压缩')
    REQUIRED_FIELDS = {'查找替换': (('find', '查找内容'),),
                       '添加水印': (('wm', '水印文字'),),
                       '删除指定页': (('pages_spec', '删除页码'),)}
    OP_FIELDS = {
        '查找替换': ('find', 'replace'),
        '删除指定页': ('pages_spec',),
        '添加水印': ('wm',),
        '设置背景': ('bg_color',),
        '按页拆分': ('p_chunk',),
        '提取页码范围': ('p_start', 'p_end'),
        '修改元数据': ('meta_author',),
    }

    def build_options(self, form):
        self._field(form, 'op', '操作', _combo(self.OPS))
        self._field(form, 'find', '查找', QLineEdit())
        self._field(form, 'replace', '替换为', QLineEdit())
        self._field(form, 'wm', '水印文字', QLineEdit())
        bgc = QLineEdit()
        bgc.setPlaceholderText('#RRGGBB')
        self._field(form, 'bg_color', '背景色', bgc)
        ps = QSpinBox()
        ps.setRange(1, 100000)
        ps.setValue(1)
        self._field(form, 'p_start', '从', ps)
        pe = QSpinBox()
        pe.setRange(0, 100000)
        pe.setValue(0)
        pe.setToolTip('到(0=末尾)')
        self._field(form, 'p_end', '页码范围', pe)
        ch = QSpinBox()
        ch.setRange(1, 1000)
        ch.setValue(1)
        self._field(form, 'p_chunk', '每份页数(拆分)', ch)
        pspec = QLineEdit()
        pspec.setPlaceholderText('删除页码, 如 1,3,5-7')
        self._field(form, 'pages_spec', '删除页码', pspec)
        self._field(form, 'meta_author', '作者', QLineEdit())
        self._field(form, 'reorder_mode', '重排方式',
                    _combo(('页面倒序', '仅保留奇数页', '仅保留偶数页')))
        self._dir_field(form, 'out_dir', '输出目录',
                        placeholder='留空=就地修改(自动保存到“备份”文件夹)',
                        btn_text='输出到…', slot=self.pick_out)
        self.ext_edit.setText('.pptx,.pptm')

    def pick_out(self):
        d = QFileDialog.getExistingDirectory(self, '选择输出目录')
        if d:
            self._widgets['out_dir'].setText(d)

    def collect_options(self):
        op = self._widgets['op'].currentText()
        key_map = {'查找替换': 'replace', '删除空白页': 'del_blank',
                   '删除图片': 'rmimg', '删除备注': 'nonotes',
                   '提取备注': 'extnotes', '删除宏': 'nomacro',
                   '删除页眉页脚': 'hf_del', '添加水印': 'wm',
                   '设置背景': 'bg', '重置背景': 'bg_r',
                   '按页拆分': 'split', '提取页码范围': 'ext_pages',
                   '提取图片': 'extimg', '清空元数据': 'meta_c',
                   '修改元数据': 'meta_m', '压缩': 'compress',
                   '删除指定页': 'del_pages'}
        o = {'op': key_map.get(op, ''), 'op_name': op}
        if op == '查找替换':
            o['find'] = self._widgets['find'].text()
            o['replace'] = self._widgets['replace'].text()
        elif op == '删除指定页':
            o['pages_spec'] = self._widgets['pages_spec'].text()
        elif op == '添加水印':
            o['wm_text'] = self._widgets['wm'].text() or '青雁水印'
        elif op == '设置背景':
            o['bg_color'] = self._widgets['bg_color'].text()
        elif op == '按页拆分':
            o['ppt_chunk'] = self._widgets['p_chunk'].value()
        elif op == '提取页码范围':
            # 键名必须与引擎一致(advanced_ops.pptx_extract_pages 读
            # page_from/page_to)。早期这里发的是 page_start/page_end,
            # 引擎取不到就默认整份, 用户选 2-3 页拿到的是全部页。
            o['page_from'] = self._widgets['p_start'].value()
            o['page_to'] = self._widgets['p_end'].value()
        elif op == '修改元数据':
            o['meta_mode'] = '修改'
            o['meta_author'] = self._widgets['meta_author'].text()
        elif op == '清空元数据':
            o['meta_mode'] = '清空'
        elif op == '页面倒序 / 奇偶页提取':
            o['reorder_mode'] = self._widgets['reorder_mode'].currentText()
        if 'out_dir' in self._widgets:
            o['out_dir'] = self._widgets['out_dir'].text().strip()
        return o

    def processor(self):
        key = self.collect_options().get('op')
        return {
            'replace': office_ops.pptx_replace,
            'del_blank': office_ops.pptx_delete_blank_slides,
            'rmimg': advanced_ops.pptx_remove_images,
            'nonotes': advanced_ops.pptx_remove_notes,
            'extnotes': advanced_ops.pptx_extract_notes,
            'nomacro': advanced_ops.pptx_remove_macros,
            'hf_del': advanced_ops.pptx_remove_header_footer,
            'wm': office_ops.pptx_watermark,
            'bg': advanced_ops.pptx_set_background,
            'bg_r': lambda p, o: advanced_ops.pptx_set_background(
                p, {**o, 'bg_remove': True}),
            'split': advanced_ops.pptx_split,
            'ext_pages': advanced_ops.pptx_extract_slides,
            'extimg': advanced_ops.pptx_extract_images,
            'meta_c': advanced_ops.pptx_meta, 'meta_m': advanced_ops.pptx_meta,
            'compress': advanced_ops.pptx_compress,
            'del_pages': office_ops.pptx_delete_pages,
        }.get(key)
