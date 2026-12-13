# -*- coding: utf-8 -*-
"""青雁批量工具箱 — PDF 批量工具功能页。"""
from __future__ import annotations

from PySide6.QtWidgets import (QDoubleSpinBox, QFileDialog, QLineEdit,
                               QPushButton, QSpinBox)

from app.pages.base import FunctionPage, make_combo as _combo
from engine import advanced_ops, extra_ops, office_ops, ops


class PdfPage(FunctionPage):
    title = 'PDF 工具'
    kind = 'pdf'
    EXPECTED_EXTS = ('.pdf',)
    OP_HINTS = {
        '每N页拆分': '把 PDF 按每 N 页拆成多个小文件',
        '提取页码范围': '只保留指定页码范围的页面另存新文件',
        '删除指定页': '删除指定页码（如 1,3,5-7），其余保留',
        '删除空白页': '删除没有文字、图片、印章的空白页面',
        '批量旋转': '把所有页面旋转指定角度（顺时针）',
        '插入空白页': '在指定页码前插入一页空白页',
        '页面裁剪': '按四边留白裁掉页面边缘（单位 pt）',
        '统一页面尺寸(A4/A3)': '把所有页面缩放对齐到同一尺寸',
        '删除页眉页脚(裁边)': '按高度裁掉顶部/底部条带，去除页眉页脚',
        '添加页眉页脚': '给每页顶部/底部居中加文字',
        '添加水印': '给每页平铺半透明文字水印',
        '添加骑缝章': '把印章图片竖切分贴到每页右边缘（打印后可拼合）',
        '加密': '给 PDF 设置打开口令',
        '解密': '去掉 PDF 的打开口令',
        '全页链接': '给每一页整面加一个网址链接',
        '移除链接': '删除 PDF 里的全部链接注释',
        '提取图片': '把 PDF 里的内嵌图片导出成图片文件',
        '清空元数据': '抹掉作者、标题等属性，保护隐私',
        '修改元数据': '修改作者/标题等属性',
        '压缩': '清理冗余对象，体积变小，内容不变',
        '生成空白 PDF': '生成指定页数的空白 PDF（用于打印草稿）',
        'PDF 页数统计': '统计文件夹里所有 PDF 的页数并导出 Excel',
        '转灰度(黑白省墨)': '把彩色 PDF 转为灰度黑白版，显著降低打印耗墨与体积',
        '页面倒序 / 奇偶页提取': '将 PDF 页面倒序排列，或仅提取奇数页/偶数页（双面扫描整理常用）',
        '提取书签目录': '提取 PDF 内嵌的书签目录层级并保存为 TXT 文件',
    }
    desc = ('PDF 批量处理：拆分合并、页面重排/灰度/目录提取、水印印章、页眉页脚、加密、'
            '元数据、压缩、图片提取')
    OPS = ('每N页拆分', '提取页码范围', '删除指定页', '删除空白页', '批量旋转',
           '插入空白页', '页面裁剪', '统一页面尺寸(A4/A3)', '删除页眉页脚(裁边)',
           '添加页眉页脚', '添加水印', '添加骑缝章', '加密', '解密', '全页链接',
           '移除链接', '提取图片', '清空元数据', '修改元数据', '压缩',
           '生成空白 PDF', 'PDF 页数统计', '转灰度(黑白省墨)',
           '页面倒序 / 奇偶页提取', '提取书签目录')
    REQUIRED_FIELDS = {'加密': (('pwd', '加密口令'),),
                       '解密': (('pwd', '解密口令'),),
                       '添加骑缝章': (('seal_edit', '印章图片'),),
                       '全页链接': (('link_url', '链接网址'),),
                       '删除指定页': (('pages_spec', '删除页码'),)}
    OP_FIELDS = {
        '每N页拆分': ('chunk',),
        '生成空白 PDF': ('chunk',),
        '提取页码范围': ('p_from', 'p_to'),
        '删除指定页': ('pages_spec',),
        '批量旋转': ('angle',),
        '插入空白页': ('insert_at',),
        '页面裁剪': ('crop_margin',),
        '统一页面尺寸(A4/A3)': ('page_size',),
        '删除页眉页脚(裁边)': ('hf_top', 'hf_bottom'),
        '添加页眉页脚': ('header', 'footer'),
        '添加水印': ('wm', 'wm_opacity'),
        '添加骑缝章': ('seal_edit', 'seal_btn'),
        '加密': ('pwd',),
        '解密': ('pwd',),
        '全页链接': ('link_url',),
        '修改元数据': ('meta_author',),
        '页面倒序 / 奇偶页提取': ('reorder_mode',),
    }

    def build_options(self, form):
        self._field(form, 'op', '操作', _combo(self.OPS))
        ch = QSpinBox()
        ch.setRange(1, 10000)
        ch.setValue(1)
        ch.setToolTip('拆分时=每份页数；生成空白 PDF 时=总页数')
        self._field(form, 'chunk', '每份页数(拆分)', ch)
        pf = QSpinBox()
        pf.setRange(1, 100000)
        pf.setValue(1)
        self._field(form, 'p_from', '从', pf)
        pt = QSpinBox()
        pt.setRange(0, 100000)
        pt.setValue(0)
        pt.setToolTip('到(0=末尾)')
        self._field(form, 'p_to', '页码范围', pt)
        pspec = QLineEdit()
        pspec.setPlaceholderText('删除页码, 如 1,3,5-7')
        self._field(form, 'pages_spec', '删除页码', pspec)
        self._field(form, 'angle', '旋转角度', _combo(('90', '180', '270')))
        ia = QSpinBox()
        ia.setRange(1, 100000)
        ia.setValue(1)
        ia.setToolTip('空白页插入位置(第N页前)')
        self._field(form, 'insert_at', '插入位置', ia)
        cm = QLineEdit()
        cm.setPlaceholderText('左,上,右,下 (pt), 如 20,30,20,30')
        self._field(form, 'crop_margin', '裁剪边距', cm)
        self._field(form, 'page_size', '目标尺寸',
                    _combo(('A4', 'A3', 'A5', 'Letter')))
        ht = QDoubleSpinBox()
        ht.setRange(0, 200)
        ht.setValue(30)
        self._field(form, 'hf_top', '页眉高', ht)
        hb = QDoubleSpinBox()
        hb.setRange(0, 200)
        hb.setValue(30)
        self._field(form, 'hf_bottom', '页脚高', hb)
        hb.setToolTip('裁边(pt)')
        self._field(form, 'header', '页眉', QLineEdit())
        self._field(form, 'footer', '页脚', QLineEdit())
        self._field(form, 'wm', '水印文字', QLineEdit())
        wo = QSpinBox()
        wo.setRange(3, 100)
        wo.setValue(15)
        self._field(form, 'wm_opacity', '水印透明度%', wo)
        se = QLineEdit()
        se.setPlaceholderText('印章图片路径(骑缝章)')
        self._field(form, 'seal_edit', '印章', se)
        sb = QPushButton('选印章')
        sb.clicked.connect(self.pick_seal)
        self._field(form, 'seal_btn', '', sb)
        lu = QLineEdit()
        lu.setPlaceholderText('https://…')
        self._field(form, 'link_url', '链接网址', lu)
        pwd = QLineEdit()
        pwd.setEchoMode(QLineEdit.Password)
        pwd.setToolTip('口令(加密/解密)')
        self._field(form, 'pwd', '口令', pwd)
        self._field(form, 'meta_author', '作者', QLineEdit())
        self._field(form, 'reorder_mode', '重排方式',
                    _combo(('页面倒序', '仅保留奇数页', '仅保留偶数页')))
        self._dir_field(form, 'out_dir', '输出目录',
                        placeholder='输出目录(留空=源文件旁)',
                        btn_text='输出到…', slot=self.pick_out)
        self.ext_edit.setText('.pdf')

    def pick_seal(self):
        f, _ = QFileDialog.getOpenFileName(self, '选择印章图片', '',
                                           '图片 (*.png *.jpg *.jpeg *.bmp)')
        if f:
            self._widgets['seal_edit'].setText(f)

    def pick_out(self):
        d = QFileDialog.getExistingDirectory(self, '选择输出目录')
        if d:
            self._widgets['out_dir'].setText(d)

    def collect_options(self):
        op = self._widgets['op'].currentText()
        key_map = {'每N页拆分': 'split', '提取页码范围': 'extract',
                   '删除指定页': 'del_pages', '删除空白页': 'del_blank',
                   '批量旋转': 'rotate', '插入空白页': 'insert_blank',
                   '页面裁剪': 'crop', '统一页面尺寸(A4/A3)': 'resize',
                   '删除页眉页脚(裁边)': 'hf_del', '添加页眉页脚': 'hf',
                   '添加水印': 'wm', '添加骑缝章': 'seal', '加密': 'encrypt',
                   '解密': 'decrypt', '全页链接': 'link', '移除链接': 'nolink',
                   '提取图片': 'extimg', '清空元数据': 'meta_c',
                   '修改元数据': 'meta_m', '压缩': 'compress',
                   '生成空白 PDF': 'blank', 'PDF 页数统计': 'pdfcount',
                   '转灰度(黑白省墨)': 'grayscale',
                   '页面倒序 / 奇偶页提取': 'reorder',
                   '提取书签目录': 'extract_toc'}
        o = {'op': op, 'pdf_op': key_map.get(op, ''), 'op_name': op}
        if op == '每N页拆分':
            o['chunk_size'] = self._widgets['chunk'].value()
        elif op == '提取页码范围':
            o['page_from'] = self._widgets['p_from'].value()
            o['page_to'] = self._widgets['p_to'].value()
        elif op == '删除指定页':
            o['pages_spec'] = self._widgets['pages_spec'].text()
        elif op == '批量旋转':
            o['angle'] = int(self._widgets['angle'].currentText() or 90)
        elif op == '插入空白页':
            o['insert_at'] = self._widgets['insert_at'].value()
        elif op == '页面裁剪':
            o['crop_margin'] = self._widgets['crop_margin'].text()
        elif op == '统一页面尺寸(A4/A3)':
            o['page_size'] = self._widgets['page_size'].currentText()
        elif op == '删除页眉页脚(裁边)':
            o['hf_top'] = self._widgets['hf_top'].value()
            o['hf_bottom'] = self._widgets['hf_bottom'].value()
        elif op == '添加页眉页脚':
            o['header_text'] = self._widgets['header'].text()
            o['footer_text'] = self._widgets['footer'].text()
        elif op == '添加水印':
            o['wm_text'] = self._widgets['wm'].text() or '青雁水印'
            o['wm_opacity'] = self._widgets['wm_opacity'].value()
            o['wm_tile'] = True
        elif op == '添加骑缝章':
            o['seal_image'] = self._widgets['seal_edit'].text()
        elif op == '全页链接':
            o['link_url'] = self._widgets['link_url'].text()
        elif op in ('加密', '解密'):
            o['password'] = self._widgets['pwd'].text()
        elif op == '生成空白 PDF':
            o['pdf_pages'] = self._widgets['chunk'].value()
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
        o = self.collect_options()
        key = o.get('pdf_op')
        return {
            'split': office_ops.pdf_ops, 'extract': office_ops.pdf_ops,
            'rotate': office_ops.pdf_ops, 'insert_blank': office_ops.pdf_ops,
            'encrypt': office_ops.pdf_ops, 'decrypt': office_ops.pdf_ops,
            'hf': office_ops.pdf_header_footer, 'wm': office_ops.pdf_watermark,
            'del_pages': advanced_ops.pdf_delete_pages,
            'del_blank': advanced_ops.pdf_delete_blank_pages,
            'crop': advanced_ops.pdf_crop, 'resize': advanced_ops.pdf_resize,
            'hf_del': advanced_ops.pdf_remove_header_footer,
            'seal': advanced_ops.pdf_add_seal, 'link': advanced_ops.pdf_add_link,
            'nolink': advanced_ops.pdf_remove_links,
            'extimg': advanced_ops.pdf_extract_images,
            'meta_c': advanced_ops.pdf_meta, 'meta_m': advanced_ops.pdf_meta,
            'compress': advanced_ops.pdf_compress,
            'blank': lambda p, op: ops.pdf_blank_and_count(
                p, {**op, 'mode': 'blank'}),
            'pdfcount': lambda p, op: ops.pdf_blank_and_count(
                p, {**op, 'mode': 'count'}),
            'grayscale': advanced_ops.pdf_grayscale,
            'reorder': extra_ops.pdf_reorder_pages,
            'extract_toc': extra_ops.pdf_extract_toc,
        }.get(key)
