# -*- coding: utf-8 -*-
"""青雁批量工具箱 v3 — 格式转换功能页。

转换结果全部为「真格式」产物, 可继续编辑:
- Office(doc/xls/ppt) → PDF: 本机 COM 导出, 版式保真
- PDF → Word: 提取结构化文本重建 .docx(字号→标题/粗体/居中), 每段可编辑
- PDF → Excel: 识别表格画线求网格, 按词坐标归格(不用自带归位有缺陷的
  table.extract), 每页一个工作表
- PDF → 图片 / TXT / HTML / PPT
- Word → TXT / HTML(含表格) / Markdown
- Excel → CSV / HTML / Word / JSON
- PPT → TXT / 图片(COM 渲染)
- 图片 → PDF / Word; 文本 → Word; CSV → Excel; HTML → Word

引擎: engine/convert_ops.py。转换产物默认放到源文件旁的「_转换结果」
目录(也可指定输出目录), 原文件不动, 无需备份与撤销。
"""
from __future__ import annotations

import os

from PySide6.QtWidgets import QCheckBox, QFileDialog, QLabel

from app.pages.base import FunctionPage, make_combo as _combo


TABLE_MODE_OPTIONS = (
    ('智能识别（有框线优先 · 无框线自动分列）', 'auto'),
    ('仅提取带框线表格（含合并单元格）', 'bordered'),
    ('按坐标分列（无框线 / 三线表）', 'borderless'),
)


# 转换方向: 显示名 → (机内键, 白话说明, 源类型提示)
CONVERT_LIST = (
    ('Office → PDF', 'office2pdf',
     '把 Word / Excel / PPT 转成 PDF，版式不变，方便传阅',
     '源文件：.docx .doc .xlsx .xls .pptx .ppt 等'),
    ('PDF → Word', 'pdf2word',
     '把 PDF 转成可编辑的 Word 文档（文字、标题、加粗都会保留）',
     '源文件：.pdf'),
    ('PDF → 图片', 'pdf2img',
     '把 PDF 每一页转成 PNG 图片',
     '源文件：.pdf'),
    ('PDF → TXT', 'pdf2txt',
     '抽取 PDF 里的纯文字',
     '源文件：.pdf'),
    ('PDF → HTML', 'pdf2html',
     '把 PDF 转成网页，保留标题层级和居中排版',
     '源文件：.pdf'),
    ('Word → TXT', 'word2txt',
     '抽取 Word 里的文字（含表格内容）',
     '源文件：.docx .doc'),
    ('Word → HTML', 'word2html',
     '把 Word 转成网页，保留标题层级和表格',
     '源文件：.docx'),
    ('Excel → CSV', 'excel2csv',
     '把 Excel 首个工作表转成 CSV（Excel 可直接打开）',
     '源文件：.xlsx .xls'),
    ('Excel → HTML', 'excel2html',
     '把 Excel 全部工作表转成一个网页表格',
     '源文件：.xlsx'),
    ('PPT → TXT', 'ppt2txt',
     '抽取 PPT 每页的文字',
     '源文件：.pptx .ppt'),
    ('PPT → 图片', 'ppt2img',
     '把 PPT 每一页转成 PNG 图片（需要本机装有 Office/WPS）',
     '源文件：.pptx .ppt'),
    ('图片 → PDF', 'img2pdf',
     '把图片转成 PDF（原图尺寸，一页一图）',
     '源文件：.png .jpg .bmp .webp 等'),
    ('文本 → Word', 'txt2word',
     '把 TXT/Markdown 等文本转成可编辑的 Word 文档',
     '源文件：.txt .md .json 等文本'),
    ('PDF → Excel', 'pdf2excel',
     '识别 PDF 里的表格，转成可编辑的 Excel（每页一个工作表）',
     '源文件：.pdf（带边框线的表格）'),
    ('CSV → Excel', 'csv2excel',
     '把 CSV/TSV 转成 Excel，表头加粗并冻结首行',
     '源文件：.csv .tsv'),
    ('Excel → Word', 'excel2word',
     '把 Excel 每个工作表转成 Word 里的表格，可继续编辑',
     '源文件：.xlsx'),
    ('Excel → JSON', 'excel2json',
     '按表头把 Excel 转成 JSON 对象数组（全部工作表）',
     '源文件：.xlsx'),
    ('Word → Markdown', 'word2md',
     '把 Word 转成 Markdown，保留标题层级、粗体/斜体和表格',
     '源文件：.docx'),
    ('HTML → Word', 'html2word',
     '把网页 HTML 转成 Word 文档，保留标题层级',
     '源文件：.html .htm'),
    ('图片 → Word', 'img2word',
     '把图片插入 Word 文档生成图文文件（图片内的文字不会自动识别）',
     '源文件：.png .jpg .bmp .webp 等'),
    ('PDF → PPT', 'pdf2ppt',
     '把 PDF 每一页贴进 PPT（16:9 居中），保持页面外观，页内文字为图片',
     '源文件：.pdf'),
    ('图片 → TXT (离线 OCR)', 'img_ocr_txt',
     '离线识别图片里的中英文文字，导出纯文本（零联网）',
     '源文件：.png .jpg .bmp .webp .tif 等'),
    ('图片 → Word (离线 OCR)', 'img_ocr_word',
     '离线识别图片中的文字与表格，还原段落、标题及真实可编辑 Word 表格（可选 AI 视觉高精度模式）',
     '源文件：.png .jpg .bmp .webp .tif 等'),
    ('图片 → Excel (离线 OCR)', 'img_ocr_excel',
     '离线识别图片中的有线/无线表格并导出可编辑 Excel（支持合并单元格与数值转换，可选 AI 视觉模式）',
     '源文件：.png .jpg .bmp .webp .tif 等'),
    ('图片 → 双层可搜索 PDF (离线 OCR)', 'img_ocr_pdf',
     '保留原图画质并叠加隐藏中文可检索文字层，PDF 可直接选中复制与全文搜索（零联网）',
     '源文件：.png .jpg .bmp .webp .tif 等'),
    ('扫描 PDF → TXT (离线 OCR)', 'pdf_ocr_txt',
     '离线识别扫描件 PDF 每页文字，导出纯文本（支持纠偏与去灰底，零联网）',
     '源文件：.pdf'),
    ('扫描 PDF → Word (离线 OCR)', 'pdf_ocr_word',
     '离线识别扫描件 PDF 每页文字与表格，还原段落、标题层级及可编辑 Word 表格（可选 AI 视觉模式）',
     '源文件：.pdf'),
    ('扫描 PDF → Excel (离线 OCR)', 'pdf_ocr_excel',
     '离线识别扫描件 PDF 中的有线/无线表格并生成可编辑 Excel（支持跨页同表自动合并与可选 AI 视觉模式）',
     '源文件：.pdf'),
    ('扫描 PDF → 双层可搜索 PDF (离线 OCR)', 'pdf_ocr_pdf',
     '保留扫描件原始版面并叠加隐藏可检索文字层，支持选中复制与全文搜索（零联网）',
     '源文件：.pdf'),
)


class ConvertPage(FunctionPage):
    title = '格式转换'
    kind = 'convert'
    MODIFIES_SOURCE = False     # 转换产物另存, 源文件从不改动
    desc = ('批量转换文档格式。文字型 PDF 与扫描件均可转为可编辑 Word/Excel（默认全离线识别，'
            '也可按需勾选 AI 视觉大模型高精度模式）。Office 转 PDF 使用本机 Office/WPS 渲染。\n'
            '转换产物默认放在源文件旁的「_转换结果」文件夹，原文件保持不动。')
    OPS = tuple(c[0] for c in CONVERT_LIST)
    OP_FIELDS = {
        'PDF → Word': ('auto_ocr', 'ocr_preprocess', 'use_ai_vision'),
        'PDF → Excel': ('auto_ocr', 'ocr_preprocess', 'ocr_table_mode', 'ocr_merge_pages', 'use_ai_vision'),
        '图片 → Word (离线 OCR)': ('ocr_preprocess', 'use_ai_vision'),
        '扫描 PDF → Word (离线 OCR)': ('ocr_preprocess', 'use_ai_vision'),
        '图片 → Excel (离线 OCR)': ('ocr_preprocess', 'ocr_table_mode', 'use_ai_vision'),
        '扫描 PDF → Excel (离线 OCR)': ('ocr_preprocess', 'ocr_table_mode', 'ocr_merge_pages', 'use_ai_vision'),
        '图片 → TXT (离线 OCR)': ('ocr_preprocess',),
        '扫描 PDF → TXT (离线 OCR)': ('ocr_preprocess',),
        '图片 → 双层可搜索 PDF (离线 OCR)': ('ocr_preprocess',),
        '扫描 PDF → 双层可搜索 PDF (离线 OCR)': ('ocr_preprocess',),
    }
    ALWAYS_VISIBLE = ('out_dir', 'conv_info')
    REQUIRED_FIELDS = {}
    EXPECTED_EXTS = ()   # 由 convert_ops.supported_exts 动态守卫

    def build_options(self, form):
        self._field(form, 'op', '转换方向', _combo(self.OPS))
        self._dir_field(
            form, 'out_dir', '输出目录',
            placeholder='留空=源文件旁「_转换结果」文件夹',
            btn_text='输出到…', slot=self.pick_out)

        auto_ocr_cb = QCheckBox('扫描件自动切换离线 OCR 兜底（无文字或无矢量表时自动识别）')
        auto_ocr_cb.setChecked(True)
        auto_ocr_cb.setToolTip('普通 PDF 转 Word / Excel 时，若检测到页面为纯图片扫描件则自动改用 OCR 重建')
        self._field(form, 'auto_ocr', '扫描兜底', auto_ocr_cb)

        prep_cb = QCheckBox('图像纠偏与去灰底增强（适合拍照/歪斜/偏暗扫描件）')
        prep_cb.setChecked(True)
        prep_cb.setToolTip('自动校正 ±12° 以内的轻度倾斜，并减轻暗影与底灰提升 OCR 准确率')
        self._field(form, 'ocr_preprocess', '图像增强', prep_cb)

        tmode_cb = _combo([k for k, _ in TABLE_MODE_OPTIONS])
        tmode_cb.setToolTip('带框线表单选自动或仅框线；三线表/对齐清单选按坐标分列')
        self._field(form, 'ocr_table_mode', '表格模式', tmode_cb)

        merge_cb = QCheckBox('跨页同表头表格合并到同一工作表')
        merge_cb.setChecked(False)
        merge_cb.setToolTip('多页扫描 PDF 表格列数与表头相同时自动拼接为一张连续汇总表')
        self._field(form, 'ocr_merge_pages', '跨页合并', merge_cb)

        vision_cb = QCheckBox('启用 AI 视觉大模型高精度模式（适合手写/盖章/复杂表，默认关闭）')
        vision_cb.setChecked(False)
        vision_cb.setToolTip('勾选后将页面图像发送给「AI 智能工作台」配置的视觉模型（如本地 Qwen2.5-VL 或云端接口）进行高精度提取')
        self._field(form, 'use_ai_vision', '高精度模式', vision_cb)

        self._conv_info = QLabel('')
        self._conv_info.setWordWrap(True)
        self._conv_info.setStyleSheet(
            f'color:{self.main.theme.MUTED};font-size:12px;')
        form.addRow('', self._conv_info)
        self._widgets['op'].currentIndexChanged.connect(
            lambda _=None: self._update_info())
        self._update_info()

    def _update_info(self):
        op = self._widgets['op'].currentText()
        item = next((c for c in CONVERT_LIST if c[0] == op), None)
        if item is None:
            self._conv_info.setText('')
            return
        self._conv_info.setText(f'说明：{item[2]}\n支持 {item[3]}')

    def pick_out(self):
        d = QFileDialog.getExistingDirectory(self, '选择输出目录')
        if d:
            self._widgets['out_dir'].setText(d)

    def _resolve_live_ai_config(self) -> dict:
        for pg in getattr(self.main, 'pages', ()) or ():
            if getattr(pg, 'kind', '') == 'ai' and hasattr(pg, '_current_config'):
                try:
                    cfg = pg._current_config()
                    if isinstance(cfg, dict) and (cfg.get('base_url') or cfg.get('model')):
                        return cfg
                except Exception:
                    pass
        try:
            from engine.store import ParamStore
            return ParamStore().load_ai_config() or {}
        except Exception:
            return {}

    def _reset_params(self):
        super()._reset_params()
        try:
            self._widgets['auto_ocr'].setChecked(True)
            self._widgets['ocr_preprocess'].setChecked(True)
            self._widgets['ocr_merge_pages'].setChecked(False)
            self._widgets['use_ai_vision'].setChecked(False)
        except Exception:
            pass
        self._update_info()

    def collect_options(self):
        op = self._widgets['op'].currentText()
        key = next((c[1] for c in CONVERT_LIST if c[0] == op), '')
        t_label = self._widgets['ocr_table_mode'].currentText()
        t_mode = next((v for lbl, v in TABLE_MODE_OPTIONS if lbl == t_label), 'auto')
        use_vision = bool(self._widgets['use_ai_vision'].isChecked())
        opts = {
            'op': key,
            'convert': key,
            'op_name': op,
            'out_dir': self._widgets['out_dir'].text().strip(),
            'auto_ocr': bool(self._widgets['auto_ocr'].isChecked()),
            'ocr_preprocess': bool(self._widgets['ocr_preprocess'].isChecked()),
            'ocr_table_mode': t_mode,
            'ocr_merge_pages': bool(self._widgets['ocr_merge_pages'].isChecked()),
            'use_ai_vision': use_vision,
        }
        if use_vision:
            opts['ai_config'] = self._resolve_live_ai_config()
        return opts

    def supports_preview(self):
        return True

    def build_preview(self, files, options):
        from engine.convert_ops import supported_exts
        key = options.get('convert', '')
        exts = supported_exts(key)
        rows = [('文件', '将执行')]
        for f in files[:100]:
            ext = os.path.splitext(f)[1].lower()
            if not exts:
                ok = '转换'
            elif ext in exts:
                ok = '转换'
            else:
                ok = f'跳过(不支持 {ext})'
            rows.append((os.path.basename(f), ok))
        return rows

    def processor(self):
        from engine.convert_ops import convert_file
        return convert_file

    # ------------------------------------------------ 扩展名守卫(动态)
    def _guarded(self, proc):
        """按当前转换方向支持的扩展名过滤, 不符的优雅跳过。"""
        from engine.convert_ops import supported_exts
        key = self.collect_options().get('convert', '')
        exts = supported_exts(key)

        def wrapper(path, options):
            ext = os.path.splitext(str(path))[1].lower()
            if exts and ext not in exts:
                from engine.core import FileResult
                return FileResult(
                    path, 'skipped',
                    f'该转换方向不支持 {ext}(支持: {" ".join(exts)})')
            return proc(path, options)

        return wrapper
