# -*- coding: utf-8 -*-
"""青雁批量工具箱 — Word 批量工具功能页。"""
from __future__ import annotations

from PySide6.QtWidgets import (QCheckBox, QDoubleSpinBox, QFileDialog,
                               QLineEdit, QSpinBox)

from app.pages.base import FunctionPage, make_combo as _combo
from engine import advanced_ops, extra_ops, office_ops


class WordPage(FunctionPage):
    title = 'Word 工具'
    kind = 'word'
    EXPECTED_EXTS = ('.docx', '.docm')
    OP_HINTS = {
        '查找替换': '把文档里的指定文字替换成新文字，支持正则表达式',
        '删除空白段落': '删除文档中没有任何内容的空行，让排版更紧凑',
        '删除全部图片': '删除文档里插入的所有图片',
        '删除批注': '删除审阅时添加的所有批注气泡',
        '取消超链接': '去掉链接跳转，但保留链接文字本身',
        '删除域': '删除域代码（自动编号/目录等），可选转为普通文字',
        '接受修订': '接受全部修订标记，文档变成最终稿',
        '拒绝修订': '拒绝全部修订，恢复到修改前的样子',
        '删除宏': '移除文档里的宏组件，防止宏病毒',
        '删除水印': '清除页眉里的艺术字/图片水印',
        '删除页眉页脚': '清空每页顶部和底部的页眉页脚内容',
        '设置页眉页脚': '给每页添加统一的页眉/页脚文字',
        '添加水印': '在每页页眉位置加一行浅色水印文字',
        '删除或修改背景': '设置或清除整份文档的背景颜色',
        '提取图片': '把文档里所有图片导出成图片文件，方便复用',
        '设置内容样式': '一键统一正文的字体、字号、对齐和行距',
        '设置页面样式': '统一设置页边距和纸张方向（横/纵向）',
        '清空元数据': '抹掉作者、标题等文档属性，保护隐私',
        '修改元数据': '修改文档的作者/标题等属性',
        '压缩(重打包)': '重新压缩文件，体积变小，内容不变',
        '按段落拆分': '把长文档按每 N 段拆成多个文件',
        '敏感信息一键脱敏': '自动打码文档中的手机号、身份证号、邮箱和银行卡号',
        '批量提取表格到 Excel': '把文档里的所有表格提取保存为 Excel 工作簿',
        '按标题拆分': '按 Word 标题层级（H1/H2）拆分成独立章节文档',
        '字数与结构统计': '统计段落数、字数、中文字符数、表格与图片数并导出 Excel',
    }
    desc = ('Word 批量处理：内容替换、图片/批注/链接/域/修订/宏清理、'
            '脱敏/提表/拆分/统计、页眉页脚、水印、样式、元数据')
    OPS = ('查找替换', '删除空白段落', '删除全部图片', '删除批注',
           '取消超链接', '删除域', '接受修订', '拒绝修订', '删除宏',
           '删除水印', '删除页眉页脚', '设置页眉页脚', '添加水印',
           '删除或修改背景', '提取图片', '设置内容样式', '设置页面样式',
           '清空元数据', '修改元数据', '压缩(重打包)', '按段落拆分',
           '敏感信息一键脱敏', '批量提取表格到 Excel', '按标题拆分',
           '字数与结构统计')
    REQUIRED_FIELDS = {'查找替换': (('find', '查找内容'),),
                       '添加水印': (('wm', '水印文字'),),
                       }
    OP_FIELDS = {
        '查找替换': ('find', 'replace', 'regex_cb'),
        '添加水印': ('wm',),
        '设置页眉页脚': ('header', 'footer'),
        '删除或修改背景': ('bg_color', 'bg_remove'),
        '删除域': ('field_mode',),
        '设置内容样式': ('style_font', 'style_size', 'style_align', 'style_ls'),
        '设置页面样式': ('page_margin', 'page_orient'),
        '清空元数据': (),
        '修改元数据': ('meta_author', 'meta_title'),
        '压缩(重打包)': (),
        '按段落拆分': ('docx_chunk',),
        '按标题拆分': ('heading_level',),
    }

    def build_options(self, form):
        self._field(form, 'op', '操作', _combo(self.OPS))
        self._field(form, 'find', '查找', QLineEdit())
        self._field(form, 'replace', '替换为', QLineEdit())
        self._field(form, 'regex_cb', '', QCheckBox('使用正则表达式'))
        wm = QLineEdit()
        wm.setPlaceholderText('')
        self._field(form, 'wm', '水印文字', wm)
        self._field(form, 'header', '页眉', QLineEdit())
        self._field(form, 'footer', '页脚', QLineEdit())
        bgc = QLineEdit()
        bgc.setPlaceholderText('#RRGGBB, 如 #EAF5F9')
        self._field(form, 'bg_color', '背景', bgc)
        self._field(form, 'bg_remove', '', QCheckBox('删除背景'))
        # 引擎支持 删除 / 转为纯文本 两种处理, 但早期 UI 从不发 field_mode,
        # 于是「删除域」永远只会删掉, 提示里承诺的"可选转为普通文字"做不到。
        self._field(form, 'field_mode', '域处理方式',
                    _combo(('删除', '转为纯文本')))
        self._field(form, 'style_font', '正文字体',
                    _combo(('', '微软雅黑', '宋体', '黑体', '楷体', '仿宋',
                            'Times New Roman', 'Arial')))
        ss = QSpinBox()
        ss.setRange(1, 72)
        ss.setValue(12)
        self._field(form, 'style_size', '字号(pt)', ss)
        self._field(form, 'style_align', '对齐',
                    _combo(('', '左', '居中', '右', '两端')))
        ls = QDoubleSpinBox()
        ls.setRange(0.5, 5)
        ls.setSingleStep(0.25)
        ls.setValue(1.5)
        self._field(form, 'style_ls', '行距(倍)', ls)
        pm = QDoubleSpinBox()
        pm.setRange(0, 10)
        pm.setSingleStep(0.5)
        pm.setValue(2.54)
        self._field(form, 'page_margin', '页边距(cm)', pm)
        self._field(form, 'page_orient', '纸张方向',
                    _combo(('', '横向', '纵向')))
        self._field(form, 'meta_author', '作者', QLineEdit())
        self._field(form, 'meta_title', '标题', QLineEdit())
        ch = QSpinBox()
        ch.setRange(1, 100000)
        ch.setValue(50)
        self._field(form, 'docx_chunk', '每份段落数(拆分)', ch)
        self._field(form, 'heading_level', '拆分标题级别',
                    _combo(('1 级标题 (Heading 1)', '2 级标题 (Heading 2)')))
        self._dir_field(form, 'out_dir', '输出目录',
                        placeholder='留空=就地修改(自动保存到“备份”文件夹)',
                        btn_text='输出到…', slot=self.pick_out)
        self.ext_edit.setText('.docx,.docm')

    def pick_out(self):
        d = QFileDialog.getExistingDirectory(self, '选择输出目录')
        if d:
            self._widgets['out_dir'].setText(d)

    def collect_options(self):
        op = self._widgets['op'].currentText()
        key_map = {'查找替换': 'replace', '删除空白段落': 'clear',
                   '删除全部图片': 'rmimg', '删除批注': 'nocmt',
                   '取消超链接': 'nolink', '删除域': 'nofld',
                   '接受修订': 'rev_acc', '拒绝修订': 'rev_rej',
                   '删除宏': 'nomacro', '删除水印': 'nowm',
                   '删除页眉页脚': 'hf_del', '设置页眉页脚': 'hf',
                   '添加水印': 'wm', '删除或修改背景': 'bg',
                   '提取图片': 'extimg', '设置内容样式': 'style',
                   '设置页面样式': 'page', '清空元数据': 'meta_c',
                   '修改元数据': 'meta_m', '压缩(重打包)': 'compress',
                   '按段落拆分': 'split',
                   '敏感信息一键脱敏': 'desensitize',
                   '批量提取表格到 Excel': 'extract_tables',
                   '按标题拆分': 'split_heading',
                   '字数与结构统计': 'word_stats'}
        o = {'op': key_map.get(op, ''), 'op_name': op}
        if op == '查找替换':
            o['find'] = self._widgets['find'].text()
            o['replace'] = self._widgets['replace'].text()
            o['regex'] = self._widgets['regex_cb'].isChecked()
        elif op == '添加水印':
            o['wm_text'] = self._widgets['wm'].text() or '青雁水印'
        elif op == '设置页眉页脚':
            o['header_text'] = self._widgets['header'].text()
            o['footer_text'] = self._widgets['footer'].text()
        elif op == '删除域':
            o['field_mode'] = self._widgets['field_mode'].currentText()
        elif op == '删除或修改背景':
            o['bg_color'] = self._widgets['bg_color'].text()
            o['bg_remove'] = self._widgets['bg_remove'].isChecked()
        elif op == '设置内容样式':
            o['style_font'] = self._widgets['style_font'].currentText()
            o['style_size'] = self._widgets['style_size'].value()
            o['style_align'] = self._widgets['style_align'].currentText()
            o['style_line_spacing'] = self._widgets['style_ls'].value()
        elif op == '设置页面样式':
            o['page_margin_cm'] = self._widgets['page_margin'].value()
            o['page_orientation'] = self._widgets['page_orient'].currentText()
        elif op == '修改元数据':
            o['meta_mode'] = '修改'
            o['meta_author'] = self._widgets['meta_author'].text()
            o['meta_title'] = self._widgets['meta_title'].text()
        elif op == '清空元数据':
            o['meta_mode'] = '清空'
        elif op == '按段落拆分':
            o['docx_chunk'] = self._widgets['docx_chunk'].value()
        elif op == '按标题拆分':
            o['heading_level'] = 2 if self._widgets['heading_level'].currentText().startswith('2') else 1
        if 'out_dir' in self._widgets:
            o['out_dir'] = self._widgets['out_dir'].text().strip()
        return o

    def processor(self):
        op = self.collect_options().get('op')
        return {
            'replace': office_ops.docx_replace, 'clear': office_ops.docx_clear_blank,
            'rmimg': office_ops.docx_remove_images,
            'nocmt': advanced_ops.docx_remove_comments,
            'nolink': advanced_ops.docx_remove_links,
            'nofld': advanced_ops.docx_remove_fields,
            'rev_acc': advanced_ops.docx_accept_revisions,
            'rev_rej': lambda p, o: advanced_ops.docx_accept_revisions(
                p, {**o, 'rev_mode': '拒绝'}),
            'nomacro': advanced_ops.docx_remove_macros,
            'nowm': advanced_ops.docx_remove_watermark,
            'hf_del': advanced_ops.docx_remove_header_footer,
            'hf': office_ops.docx_header_footer, 'wm': office_ops.docx_watermark,
            'bg': advanced_ops.docx_set_background, 'extimg': advanced_ops.docx_extract_images,
            'style': advanced_ops.docx_set_content_style,
            'page': advanced_ops.docx_set_page_style,
            'meta_c': advanced_ops.docx_meta, 'meta_m': advanced_ops.docx_meta,
            'compress': office_ops.docx_compress,
            'split': advanced_ops.docx_split_by_paragraphs,
            'desensitize': extra_ops.docx_desensitize,
            'extract_tables': extra_ops.docx_extract_tables_excel,
            'split_heading': extra_ops.docx_split_by_heading,
            'word_stats': extra_ops.docx_word_stats,
        }.get(op)
