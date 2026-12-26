# -*- coding: utf-8 -*-
"""青雁批量工具箱 — PDF 批量工具功能页。"""
from __future__ import annotations

import os

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QCheckBox,
    QDoubleSpinBox,
    QFileDialog,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QSpinBox,
)

from app import icons
from app.pages.base import FunctionPage, make_combo as _combo
from engine import advanced_ops, extra_ops, office_ops, ops, pdf_studio_ops


class PdfPage(FunctionPage):
    title = 'PDF 工具'
    kind = 'pdf'
    EXPECTED_EXTS = ('.pdf',)
    OP_HINTS = {
        'PDF 合并(含书签目录)': '按文件清单顺序合并多个 PDF，自动生成可跳转的一级书签目录（保留原内嵌书签）',
        '双面扫描奇偶交叉合并': '把正面奇数页 PDF（第1个）和反面偶数页 PDF（第2个）交叉合并还原正常页序',
        '在指定页前/后插入合并 PDF': '把另一份 PDF 的全部页面插入合并到目标 PDF 指定页码之前或之后（可点「预览处理结果」查看效果）',
        '每N页拆分': '把 PDF 按每 N 页拆成多个小文件',
        '按自定义页码段拆分': '用分号分隔多组页码（如 1-3; 4-7; 8-），一次性拆分成对应文件',
        '按书签目录拆分': '按顶层书签章节自动拆成每章一个 PDF，并以章节名命名',
        '按目标大小(MB)拆分': '按体积上限（MB）自动切分为多个分卷，便于应对上传大小限制',
        '提取页码范围': '只保留指定页码范围的页面另存新文件',
        '删除指定页': '删除指定页码（如 1,3,5-7）；点击「预览处理结果」可查看标红缩略图，或点右上角「可视化页面整理工作台」直接点击删页',
        '删除空白页': '删除没有文字、图片、印章的空白页面',
        '批量旋转': '把所有页面旋转指定角度（顺时针）',
        '插入空白页': '在指定页码前插入一页空白页',
        '页面裁剪': '按四边留白裁掉页面边缘（单位 pt）',
        '统一页面尺寸(A4/A3)': '把所有页面缩放对齐到同一尺寸',
        '删除页眉页脚(裁边)': '按高度裁掉顶部/底部条带，去除页眉页脚',
        '添加页眉页脚': '给每页顶部/底部居中加文字',
        '添加动态页码': '按模板自动生成 第X页/共Y页 编号，支持指定起始页并跳过封面首页',
        '添加水印': '给每页平铺半透明文字水印',
        '单页盖章 / 电子签名': '把透明 PNG 公章/手写签名盖到首页、末页、指定页或全部页指定位置',
        '添加骑缝章': '把印章图片竖切分贴到每页右边缘（打印后可拼合）',
        '加密': '给 PDF 设置打开口令',
        '解密': '去掉 PDF 的打开口令',
        '全页链接': '给每一页整面加一个网址链接',
        '移除链接': '删除 PDF 里的全部链接注释',
        '提取图片': '把 PDF 里的内嵌图片导出成图片文件',
        '清空元数据': '抹掉作者、标题等属性，保护隐私',
        '修改元数据': '修改作者/标题等属性',
        '压缩': '清理冗余对象（无损），内容和图片清晰度不变',
        '强力瘦身压缩(大图/扫描件)': '重压缩扫描件大图并深度清理冗余，显著减小体积同时保持文字可复制',
        '敏感信息永久涂黑脱敏': '永久擦除底层敏感文字（手机号/身份证/邮箱/银行卡/关键词）并覆盖黑块，不可复制恢复',
        '防复制防编辑(转图片PDF)': '将页面渲染为高清图片 PDF，彻底消除可选文本与表单防止内容被复制修改',
        '清理批注与固化表单': '一键删除审阅批注/高亮，或将可填表单内容永久固化进页面',
        '生成空白 PDF': '生成指定页数的空白 PDF（用于打印草稿）',
        'PDF 页数统计': '统计文件夹里所有 PDF 的页数并导出 Excel',
        '转灰度(黑白省墨)': '把彩色 PDF 转为灰度黑白版，显著降低打印耗墨与体积',
        '页面倒序 / 奇偶页提取': '将 PDF 页面倒序排列，或仅提取奇数页/偶数页（双面扫描整理常用）',
        '提取书签目录': '提取 PDF 内嵌的书签目录层级并保存为 TXT 文件',
    }
    desc = ('PDF 批量处理：可视化调页整理、含目录/双面交叉合并、按页数/区间/书签/体积拆分、'
            '强力瘦身压缩、动态页码、盖章签名、永久涂黑脱敏与防复制扁平化')
    OPS = (
        'PDF 合并(含书签目录)', '双面扫描奇偶交叉合并', '在指定页前/后插入合并 PDF',
        '每N页拆分', '按自定义页码段拆分', '按书签目录拆分', '按目标大小(MB)拆分',
        '提取页码范围', '删除指定页', '删除空白页', '批量旋转',
        '插入空白页', '页面裁剪', '统一页面尺寸(A4/A3)', '删除页眉页脚(裁边)',
        '添加页眉页脚', '添加动态页码', '添加水印', '单页盖章 / 电子签名', '添加骑缝章',
        '加密', '解密', '全页链接', '移除链接', '提取图片',
        '清空元数据', '修改元数据', '压缩', '强力瘦身压缩(大图/扫描件)',
        '敏感信息永久涂黑脱敏', '防复制防编辑(转图片PDF)', '清理批注与固化表单',
        '生成空白 PDF', 'PDF 页数统计', '转灰度(黑白省墨)',
        '页面倒序 / 奇偶页提取', '提取书签目录',
    )
    REQUIRED_FIELDS = {
        '加密': (('pwd', '加密口令'),),
        '解密': (('pwd', '解密口令'),),
        '添加骑缝章': (('seal_edit', '印章图片'),),
        '单页盖章 / 电子签名': (('seal_edit', '印章/签名图片'),),
        '全页链接': (('link_url', '链接网址'),),
        '删除指定页': (('pages_spec', '删除页码'),),
        '在指定页前/后插入合并 PDF': (('insert_pdf_edit', '待插入 PDF'),),
        '按自定义页码段拆分': (('split_ranges', '拆分页码段'),),
        '添加水印': (('wm', '水印文字'),),
    }
    OP_FIELDS = {
        '双面扫描奇偶交叉合并': ('reverse_even',),
        '在指定页前/后插入合并 PDF': ('insert_pdf_edit', 'insert_at', 'insert_position'),
        '每N页拆分': ('chunk',),
        '按自定义页码段拆分': ('split_ranges',),
        '按目标大小(MB)拆分': ('max_mb',),
        '生成空白 PDF': ('chunk',),
        '提取页码范围': ('p_from', 'p_to'),
        '删除指定页': ('pages_spec',),
        '批量旋转': ('angle',),
        '插入空白页': ('insert_at',),
        '页面裁剪': ('crop_margin',),
        '统一页面尺寸(A4/A3)': ('page_size',),
        '删除页眉页脚(裁边)': ('hf_top', 'hf_bottom'),
        '添加页眉页脚': ('header', 'footer'),
        '添加动态页码': ('pn_template', 'pn_position', 'pn_start', 'pn_font_size', 'pn_skip_first'),
        '添加水印': ('wm', 'wm_opacity'),
        '单页盖章 / 电子签名': ('seal_edit', 'stamp_pages', 'stamp_pages_spec',
                         'stamp_position', 'stamp_scale_pct', 'stamp_opacity'),
        '添加骑缝章': ('seal_edit',),
        '加密': ('pwd',),
        '解密': ('pwd',),
        '全页链接': ('link_url',),
        '修改元数据': ('meta_author', 'meta_title'),
        '强力瘦身压缩(大图/扫描件)': ('compress_level',),
        '敏感信息永久涂黑脱敏': ('redact_preset', 'redact_keywords', 'redact_regex'),
        '防复制防编辑(转图片PDF)': ('flatten_dpi',),
        '清理批注与固化表单': ('clean_mode',),
        '页面倒序 / 奇偶页提取': ('reorder_mode',),
    }

    def _build_ui(self):
        super()._build_ui()
        th = getattr(self.main, 'theme', None)
        clr = getattr(th, 'ACCENT_BRIGHT', '#0F6B6B') if th else '#0F6B6B'
        self.organizer_btn = QPushButton('可视化页面整理工作台', self._page_header)
        self.organizer_btn.setObjectName('pdfOrganizerOpenBtn')
        self.organizer_btn.setProperty('chip', True)
        self.organizer_btn.setIcon(icons.get_icon('pdf', 14, clr))
        self.organizer_btn.setCursor(Qt.PointingHandCursor)
        self.organizer_btn.setToolTip('打开缩略图工作台：拖拽排序、单页旋转/删页/插空白页、多文件混排及按断点拆分')
        self.organizer_btn.clicked.connect(self.open_organizer)
        self._page_header.add_right_widget(self.organizer_btn)

    def refresh_theme_icons(self):
        super().refresh_theme_icons()
        if hasattr(self, 'organizer_btn'):
            th = getattr(self.main, 'theme', None)
            clr = getattr(th, 'ACCENT_BRIGHT', '#0F6B6B') if th else '#0F6B6B'
            self.organizer_btn.setIcon(icons.get_icon('pdf', 14, clr))

    def open_organizer(self):
        from app.pdf_organizer_dialog import PdfOrganizerDialog

        pdfs = [
            f for f in self.current_files()
            if os.path.splitext(f)[1].lower() == '.pdf'
        ] if hasattr(self, 'current_files') else []
        pwd = self._widgets['pwd'].text() if 'pwd' in self._widgets else ''
        dlg = PdfOrganizerDialog(self.main, initial_pdfs=pdfs, password=pwd, parent=self)
        dlg.exec()

    def build_options(self, form):
        self._field(form, 'op', '操作', _combo(self.OPS))
        rev_cb = QCheckBox('反面（第 2 个 PDF）为倒序扫描（单面进纸器常规输出需勾选）')
        rev_cb.setChecked(True)
        self._field(form, 'reverse_even', '双面顺序', rev_cb)

        ch = QSpinBox()
        ch.setRange(1, 10000)
        ch.setValue(1)
        ch.setToolTip('拆分时=每份页数；生成空白 PDF 时=总页数')
        self._field(form, 'chunk', '每份页数(拆分)', ch)

        sr = QLineEdit()
        sr.setPlaceholderText('分号分隔每份区间，如 1-3; 4-7; 8-')
        sr.setToolTip('支持单页与区间组合，分号隔开即拆成多个 PDF')
        self._field(form, 'split_ranges', '拆分页码段', sr)

        mb = QDoubleSpinBox()
        mb.setRange(0.1, 2000.0)
        mb.setSingleStep(1.0)
        mb.setDecimals(1)
        mb.setValue(10.0)
        mb.setSuffix(' MB')
        mb.setToolTip('每份拆分后的最大体积上限（单位 MB）')
        self._field(form, 'max_mb', '目标上限(MB)', mb)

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
        ia.setToolTip('空白页插入位置(第N页前) / 插入合并 PDF 时的基准页码')
        self._field(form, 'insert_at', '插入位置', ia)
        self._file_field(
            form, 'insert_pdf_edit', '待插入 PDF',
            placeholder='选择要插入合并的另一份 PDF 文件路径',
            btn_text='选 PDF…', slot=self.pick_insert_pdf,
        )
        self._field(form, 'insert_position', '插入方位',
                    _combo(('指定页之前', '指定页之后')))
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

        pnt = QLineEdit('第 {page} 页 / 共 {total} 页')
        pnt.setToolTip('支持 {page} 当前页码 与 {total} 总页数 占位符')
        self._field(form, 'pn_template', '页码模板', pnt)
        self._field(form, 'pn_position', '页码位置',
                    _combo(('底部居中', '底部右下', '底部左下', '顶部居中', '顶部右上')))
        pns = QSpinBox()
        pns.setRange(1, 10000)
        pns.setValue(1)
        self._field(form, 'pn_start', '起始页码', pns)
        pnfs = QSpinBox()
        pnfs.setRange(7, 36)
        pnfs.setValue(10)
        pnfs.setSuffix(' pt')
        self._field(form, 'pn_font_size', '页码字号', pnfs)
        pnsf = QCheckBox('跳过第 1 页封面不编号')
        self._field(form, 'pn_skip_first', '封面选项', pnsf)

        self._field(form, 'wm', '水印文字', QLineEdit())
        wo = QSpinBox()
        wo.setRange(3, 100)
        wo.setValue(15)
        self._field(form, 'wm_opacity', '水印透明度%', wo)
        self._file_field(
            form, 'seal_edit', '印章/签名',
            placeholder='选择印章或签名 PNG/JPG 图片路径',
            btn_text='选图片…', slot=self.pick_seal,
        )

        stamp_pg = self._field(form, 'stamp_pages', '盖章页范围',
                               _combo(('全部页', '仅首页', '仅末页', '指定页码')))
        stamp_pg.currentIndexChanged.connect(lambda _=None: self._sync_dynamic_labels())
        sps = QLineEdit()
        sps.setPlaceholderText('选「指定页码」时填写，如 1, 3-5')
        self._field(form, 'stamp_pages_spec', '指定盖章页', sps)
        self._field(form, 'stamp_position', '盖章位置',
                    _combo(('右下角', '左下角', '右上角', '左上角', '页面居中')))
        ssc = QSpinBox()
        ssc.setRange(5, 60)
        ssc.setValue(18)
        ssc.setSuffix(' %')
        ssc.setToolTip('印章占页面宽度的百分比')
        self._field(form, 'stamp_scale_pct', '印章占宽%', ssc)
        sop = QSpinBox()
        sop.setRange(10, 100)
        sop.setValue(85)
        sop.setSuffix(' %')
        self._field(form, 'stamp_opacity', '不透明度%', sop)

        lu = QLineEdit()
        lu.setPlaceholderText('https://…')
        self._field(form, 'link_url', '链接网址', lu)
        pwd = QLineEdit()
        pwd.setEchoMode(QLineEdit.Password)
        pwd.setToolTip('口令(加密/解密)')
        self._field(form, 'pwd', '口令', pwd)
        self._field(form, 'meta_author', '作者', QLineEdit())
        self._field(form, 'meta_title', '标题', QLineEdit())

        self._field(form, 'compress_level', '压缩档位', _combo((
            '均衡（推荐 · 144 DPI）',
            '轻度（高清 · 180 DPI）',
            '极限瘦身（小体积 · 100 DPI）',
        )))
        self._field(form, 'redact_preset', '脱敏规则', _combo((
            '手机号 + 身份证 + 邮箱 + 银行卡（全部敏感信息）',
            '仅手机号',
            '仅身份证号',
            '仅下方自定义关键词 / 正则',
        )))
        rkw = QLineEdit()
        rkw.setPlaceholderText('可选额外关键词或正则（逗号/分号分隔）')
        self._field(form, 'redact_keywords', '额外关键词', rkw)
        rrx = QCheckBox('自定义关键词按正则表达式匹配')
        self._field(form, 'redact_regex', '匹配模式', rrx)

        self._field(form, 'flatten_dpi', '输出清晰度', _combo(('200 DPI（推荐）', '300 DPI（高清）', '150 DPI（紧凑）')))
        self._field(form, 'clean_mode', '清理方式', _combo((
            '清理批注并固化表单',
            '仅清理批注与高亮',
            '仅固化表单字段',
        )))
        self._field(form, 'reorder_mode', '重排方式',
                    _combo(('页面倒序', '仅保留奇数页', '仅保留偶数页')))
        self._dir_field(form, 'out_dir', '输出目录',
                        placeholder='输出目录(留空=源文件旁)',
                        btn_text='输出到…', slot=self.pick_out)
        self.ext_edit.setText('.pdf')

    def _sync_dynamic_labels(self):
        op_w = self._widgets.get('op')
        op = op_w.currentText() if op_w is not None else ''
        ch_w = self._widgets.get('chunk')
        if ch_w is not None:
            lbl = self.form.labelForField(self._field_rows.get('chunk', ch_w))
            if lbl is not None:
                lbl.setText('总页数' if op == '生成空白 PDF' else '每份页数(拆分)')
        if op == '单页盖章 / 电子签名':
            sp_w = self._widgets.get('stamp_pages')
            vis = bool(sp_w is not None and sp_w.currentText() == '指定页码')
            self._set_row_visible('stamp_pages_spec', vis)

    def apply_op_fields(self):
        super().apply_op_fields()
        self._sync_dynamic_labels()

    def _reset_params(self):
        super()._reset_params()
        self._sync_dynamic_labels()

    def pick_insert_pdf(self):
        f, _ = QFileDialog.getOpenFileName(self, '选择要插入合并的 PDF', '',
                                           'PDF 文件 (*.pdf)')
        if f:
            self._widgets['insert_pdf_edit'].setText(f)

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
        key_map = {
            'PDF 合并(含书签目录)': 'merge_toc',
            '双面扫描奇偶交叉合并': 'interleave',
            '在指定页前/后插入合并 PDF': 'insert_pdf',
            '每N页拆分': 'split',
            '按自定义页码段拆分': 'split_ranges',
            '按书签目录拆分': 'split_bookmarks',
            '按目标大小(MB)拆分': 'split_size',
            '提取页码范围': 'extract',
            '删除指定页': 'del_pages',
            '删除空白页': 'del_blank',
            '批量旋转': 'rotate',
            '插入空白页': 'insert_blank',
            '页面裁剪': 'crop',
            '统一页面尺寸(A4/A3)': 'resize',
            '删除页眉页脚(裁边)': 'hf_del',
            '添加页眉页脚': 'hf',
            '添加动态页码': 'page_numbers',
            '添加水印': 'wm',
            '单页盖章 / 电子签名': 'stamp',
            '添加骑缝章': 'seal',
            '加密': 'encrypt',
            '解密': 'decrypt',
            '全页链接': 'link',
            '移除链接': 'nolink',
            '提取图片': 'extimg',
            '清空元数据': 'meta_c',
            '修改元数据': 'meta_m',
            '压缩': 'compress',
            '强力瘦身压缩(大图/扫描件)': 'compress_strong',
            '敏感信息永久涂黑脱敏': 'redact',
            '防复制防编辑(转图片PDF)': 'flatten_img',
            '清理批注与固化表单': 'clean_annots',
            '生成空白 PDF': 'blank',
            'PDF 页数统计': 'pdfcount',
            '转灰度(黑白省墨)': 'grayscale',
            '页面倒序 / 奇偶页提取': 'reorder',
            '提取书签目录': 'extract_toc',
        }
        o = {'op': op, 'pdf_op': key_map.get(op, ''), 'op_name': op}
        if op == '双面扫描奇偶交叉合并':
            o['reverse_even'] = bool(self._widgets['reverse_even'].isChecked())
        elif op == '在指定页前/后插入合并 PDF':
            o['insert_pdf_path'] = self._widgets['insert_pdf_edit'].text().strip()
            o['insert_at'] = self._widgets['insert_at'].value()
            o['insert_position'] = self._widgets['insert_position'].currentText()
        elif op == '每N页拆分':
            o['chunk_size'] = self._widgets['chunk'].value()
        elif op == '按自定义页码段拆分':
            o['split_ranges'] = self._widgets['split_ranges'].text()
        elif op == '按目标大小(MB)拆分':
            o['max_mb'] = self._widgets['max_mb'].value()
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
        elif op == '添加动态页码':
            o['pn_template'] = self._widgets['pn_template'].text()
            o['pn_position'] = self._widgets['pn_position'].currentText()
            o['pn_start'] = self._widgets['pn_start'].value()
            o['pn_font_size'] = self._widgets['pn_font_size'].value()
            o['pn_skip_first'] = bool(self._widgets['pn_skip_first'].isChecked())
        elif op == '添加水印':
            o['wm_text'] = self._widgets['wm'].text() or '青雁水印'
            o['wm_opacity'] = self._widgets['wm_opacity'].value()
            o['wm_tile'] = True
        elif op == '单页盖章 / 电子签名':
            o['stamp_image'] = self._widgets['seal_edit'].text()
            o['stamp_pages'] = self._widgets['stamp_pages'].currentText()
            o['stamp_pages_spec'] = self._widgets['stamp_pages_spec'].text()
            o['stamp_position'] = self._widgets['stamp_position'].currentText()
            o['stamp_scale_pct'] = self._widgets['stamp_scale_pct'].value()
            o['stamp_opacity'] = self._widgets['stamp_opacity'].value()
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
            o['meta_title'] = self._widgets['meta_title'].text()
        elif op == '清空元数据':
            o['meta_mode'] = '清空'
        elif op == '强力瘦身压缩(大图/扫描件)':
            o['compress_level'] = self._widgets['compress_level'].currentText()
        elif op == '敏感信息永久涂黑脱敏':
            o['redact_preset'] = self._widgets['redact_preset'].currentText()
            o['redact_keywords'] = self._widgets['redact_keywords'].text()
            o['redact_regex'] = bool(self._widgets['redact_regex'].isChecked())
        elif op == '防复制防编辑(转图片PDF)':
            raw_dpi = self._widgets['flatten_dpi'].currentText().split()[0]
            o['flatten_dpi'] = int(raw_dpi) if raw_dpi.isdigit() else 200
        elif op == '清理批注与固化表单':
            o['clean_mode'] = self._widgets['clean_mode'].currentText()
        elif op == '页面倒序 / 奇偶页提取':
            o['reorder_mode'] = self._widgets['reorder_mode'].currentText()
        if 'out_dir' in self._widgets:
            o['out_dir'] = self._widgets['out_dir'].text().strip()
        if 'pwd' in self._widgets and 'password' not in o:
            o['password'] = self._widgets['pwd'].text()
        return o

    def build_preview(self, files, options):
        import pymupdf
        from app.pdf_organizer_dialog import parse_delete_pages_1based

        pdf_op = str(options.get('pdf_op') or '')
        out_set = options.get('out_dir') or '源文件旁自动备份修改 / 另存'
        pwd = str(options.get('password') or '')
        rows = []
        for fp in list(files)[:50]:
            if os.path.splitext(str(fp))[1].lower() != '.pdf' or not os.path.isfile(fp):
                continue
            try:
                doc = pymupdf.open(fp)
                try:
                    if doc.is_encrypted:
                        doc.authenticate(pwd)
                    total = len(doc)
                finally:
                    doc.close()
            except Exception as exc:
                rows.append((os.path.basename(fp), '—', f'无法读取: {exc}', out_set))
                continue

            if pdf_op == 'del_pages':
                spec = str(options.get('pages_spec') or '').strip()
                kill = parse_delete_pages_1based(spec, total)
                if not spec:
                    note = '未填页码（可点击预览缩略图查看页号）'
                elif not kill:
                    note = f'页码「{spec}」未命中有效页'
                elif len(kill) >= total:
                    note = f'危险：将删除全部 {total} 页（执行时将被拦截）'
                else:
                    note = f'将删除 {len(kill)} 页，剩余 {total - len(kill)} 页'
            elif pdf_op == 'insert_pdf':
                ins_p = str(options.get('insert_pdf_path') or '').strip()
                ins_at = max(1, int(options.get('insert_at') or 1))
                pos_txt = '之前' if '后' not in str(options.get('insert_position') or '指定页之前') else '之后'
                if not ins_p or not os.path.isfile(ins_p):
                    note = '未选择待插入的 PDF 文件'
                else:
                    try:
                        idoc = pymupdf.open(ins_p)
                        try:
                            if idoc.is_encrypted:
                                idoc.authenticate(pwd)
                            ins_n = len(idoc)
                        finally:
                            idoc.close()
                        ref_p = min(ins_at, max(1, total))
                        note = f'在第 {ref_p} 页{pos_txt}插入 {ins_n} 页 → 共 {total + ins_n} 页'
                    except Exception as exc:
                        note = f'待插入 PDF 无法读取: {exc}'
            elif pdf_op == 'extract':
                pf = max(1, int(options.get('page_from') or 1))
                pt = int(options.get('page_to') or 0)
                hi = total if pt <= 0 else min(total, pt)
                kept = max(0, hi - pf + 1) if pf <= hi else 0
                note = f'提取第 {pf}–{hi} 页 → 共 {kept} 页'
            elif pdf_op == 'split':
                ch = max(1, int(options.get('chunk_size') or 1))
                parts = (total + ch - 1) // ch if total else 0
                note = f'每 {ch} 页拆为 1 份 → 预计 {parts} 份'
            elif pdf_op == 'split_ranges':
                raw_r = str(options.get('split_ranges') or '').replace('；', ';').strip()
                segs = [s.strip() for s in raw_r.split(';') if s.strip()]
                note = f'按自定义页码段拆分 → {len(segs)} 份' if segs else '未填写拆分页码段'
            elif pdf_op == 'rotate':
                note = f'全部页面顺时针旋转 {int(options.get("angle") or 90)}°'
            elif pdf_op == 'insert_blank':
                note = f'在第 {int(options.get("insert_at") or 1)} 页前插入空白页 → 共 {total + 1} 页'
            elif pdf_op == 'reorder':
                note = f'重排方式：{options.get("reorder_mode") or "页面倒序"}'
            elif pdf_op == 'merge_toc':
                note = '将按文件顺序合并并生成一级书签目录'
            elif pdf_op == 'interleave':
                note = f'双面交叉合并（反面{"倒序" if options.get("reverse_even", True) else "正序"}）'
            else:
                note = str(options.get('op') or '')
            rows.append((os.path.basename(fp), f'{total} 页', note, out_set))
        if not rows:
            return None
        return (('PDF 文件', '总页数', '预计变动说明', '输出设置'), rows)

    def do_preview(self):
        files = self.current_files()
        if not files:
            QMessageBox.information(self, self.main.APP_NAME, '请先选择文件')
            return
        options = self.collect_options()
        visual_ops = (
            'del_pages', 'insert_pdf', 'extract', 'rotate',
            'insert_blank', 'reorder', 'split', 'split_ranges',
            'merge_toc', 'interleave',
        )
        pdfs = [f for f in files if os.path.splitext(str(f))[1].lower() == '.pdf' and os.path.isfile(f)]
        if options.get('pdf_op') in visual_ops and pdfs:
            from app.pdf_organizer_dialog import PdfOperationPreviewDialog

            dlg = PdfOperationPreviewDialog(
                self.main,
                pdfs,
                options,
                on_open_organizer=self.open_organizer,
                on_confirm_run=self.do_run,
                parent=self,
            )
            dlg.exec()
            return
        super().do_preview()

    def do_run(self):
        options = self.collect_options()
        if options.get('pdf_op') == 'blank':
            missing = self.validate_required()
            if missing:
                QMessageBox.warning(self, self.main.APP_NAME, '请填写以下参数后再执行：\n' + '、'.join(missing))
                return
            out_dir = str(options.get('out_dir') or '').strip()
            if not out_dir:
                files = self.current_files()
                if files:
                    p0 = files[0]
                    out_dir = os.path.dirname(p0) if os.path.isfile(p0) else p0
                else:
                    out_dir = QFileDialog.getExistingDirectory(self, '选择空白 PDF 保存目录')
                    if not out_dir:
                        return
            self._autosave_params()
            from engine.core import TaskSpec
            spec = TaskSpec(
                kind=self.kind,
                title=self.title,
                files=[out_dir],
                options={**options, 'out_dir': out_dir},
            )
            self._start_worker(spec, lambda p, op: ops.pdf_blank_and_count(p, {**op, 'mode': 'blank'}))
            return
        if options.get('pdf_op') in ('merge_toc', 'interleave'):
            files = self.current_files()
            if not files:
                QMessageBox.information(self, self.main.APP_NAME, '请先选择文件')
                return
            missing = self.validate_required()
            if missing:
                QMessageBox.warning(self, self.main.APP_NAME, '请填写以下参数后再执行：\n' + '、'.join(missing))
                return
            self._autosave_params()
            from engine.core import TaskSpec
            spec = TaskSpec(
                kind=self.kind,
                title=self.title,
                files=files[:1],
                options={**options, 'batch_files': list(files)},
            )
            self._start_worker(spec, self.processor())
            return
        super().do_run()

    def processor(self):
        o = self.collect_options()
        key = o.get('pdf_op')
        return {
            'merge_toc': pdf_studio_ops.pdf_merge_toc_op,
            'interleave': pdf_studio_ops.pdf_interleave_op,
            'insert_pdf': pdf_studio_ops.pdf_insert_pdf_at_page,
            'split': office_ops.pdf_ops,
            'split_ranges': pdf_studio_ops.pdf_split_by_ranges,
            'split_bookmarks': pdf_studio_ops.pdf_split_by_bookmarks,
            'split_size': pdf_studio_ops.pdf_split_by_size_mb,
            'extract': office_ops.pdf_ops,
            'rotate': office_ops.pdf_ops,
            'insert_blank': office_ops.pdf_ops,
            'encrypt': office_ops.pdf_ops,
            'decrypt': office_ops.pdf_ops,
            'hf': office_ops.pdf_header_footer,
            'page_numbers': pdf_studio_ops.pdf_add_page_numbers,
            'wm': office_ops.pdf_watermark,
            'stamp': pdf_studio_ops.pdf_add_stamp,
            'del_pages': advanced_ops.pdf_delete_pages,
            'del_blank': advanced_ops.pdf_delete_blank_pages,
            'crop': advanced_ops.pdf_crop,
            'resize': advanced_ops.pdf_resize,
            'hf_del': advanced_ops.pdf_remove_header_footer,
            'seal': advanced_ops.pdf_add_seal,
            'link': advanced_ops.pdf_add_link,
            'nolink': advanced_ops.pdf_remove_links,
            'extimg': advanced_ops.pdf_extract_images,
            'meta_c': advanced_ops.pdf_meta,
            'meta_m': advanced_ops.pdf_meta,
            'compress': advanced_ops.pdf_compress,
            'compress_strong': pdf_studio_ops.pdf_compress_strong,
            'redact': pdf_studio_ops.pdf_redact_text,
            'flatten_img': pdf_studio_ops.pdf_flatten_to_images,
            'clean_annots': pdf_studio_ops.pdf_clean_annots_and_forms,
            'blank': lambda p, op: ops.pdf_blank_and_count(
                p, {**op, 'mode': 'blank'}),
            'pdfcount': lambda p, op: ops.pdf_blank_and_count(
                p, {**op, 'mode': 'count'}),
            'grayscale': advanced_ops.pdf_grayscale,
            'reorder': extra_ops.pdf_reorder_pages,
            'extract_toc': extra_ops.pdf_extract_toc,
        }.get(key)
