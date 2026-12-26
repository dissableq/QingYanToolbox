# -*- coding: utf-8 -*-
"""PDF 可视化缩略图预览弹窗及共用缩略图绘制辅助。"""
from __future__ import annotations

import os

from PySide6.QtCore import QPoint, QRectF, QSize, Qt, QTimer
from PySide6.QtGui import QColor, QIcon, QPainter, QPen, QPixmap
from PySide6.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QListView,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QVBoxLayout,
)

from app.ui_utils import pil_to_qpixmap


def _pil_to_qpixmap(im) -> QPixmap:
    if im is None:
        return QPixmap()
    return pil_to_qpixmap(im)


def _rotate_pil_cw(im, deg: int):
    d = int(deg or 0) % 360
    if d == 0 or im is None:
        return im
    from PIL import Image

    trans = getattr(Image, 'Transpose', Image)
    if d == 90:
        return im.transpose(getattr(trans, 'ROTATE_270', Image.ROTATE_270))
    if d == 180:
        return im.transpose(getattr(trans, 'ROTATE_180', Image.ROTATE_180))
    if d == 270:
        return im.transpose(getattr(trans, 'ROTATE_90', Image.ROTATE_90))
    return im.rotate(-d, expand=True)


def _decorate_thumb(
    raw_im,
    rotation: int,
    split_after: bool,
    theme=None,
    badge: str = '',
) -> QPixmap:
    """生成带圆润投影纸框、实时旋转效果、操作状态角标及右缘拆分标记的缩略图。"""
    box_w, box_h = 132, 174
    pm = QPixmap(box_w, box_h)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing, True)
    p.setRenderHint(QPainter.SmoothPixmapTransform, True)

    accent = QColor(getattr(theme, 'ACCENT', '#0F6B6B'))
    fail_c = QColor(getattr(theme, 'FAILC', '#DC2626'))
    line_c = QColor(getattr(theme, 'c', {}).get('LINE2', '#CAD4CF'))
    muted_c = QColor(getattr(theme, 'MUTED', '#647471'))
    dark = getattr(theme, 'mode', 'light') == 'dark'

    rot_im = _rotate_pil_cw(raw_im, rotation) if raw_im is not None else None
    if rot_im is not None:
        iw, ih = max(1, rot_im.width), max(1, rot_im.height)
    else:
        iw, ih = 595, 842
        if int(rotation or 0) % 180 == 90:
            iw, ih = ih, iw

    avail_w = float(box_w - 14)
    avail_h = float(box_h - 10)
    sc = min(avail_w / iw, avail_h / ih)
    dw = max(24.0, iw * sc)
    dh = max(24.0, ih * sc)
    sx = (avail_w - dw) / 2.0 + 3.0
    sy = (avail_h - dh) / 2.0 + 4.0

    p.setPen(Qt.NoPen)
    p.setBrush(QColor(0, 0, 0, 26))
    p.drawRoundedRect(QRectF(sx + 2.0, sy + 2.5, dw, dh), 3.0, 3.0)

    paper_rect = QRectF(sx, sy, dw, dh)
    p.setBrush(QColor('#FFFFFF'))
    p.drawRect(paper_rect)

    if rot_im is not None:
        qpm = _pil_to_qpixmap(rot_im).scaled(
            int(round(dw)), int(round(dh)),
            Qt.IgnoreAspectRatio, Qt.SmoothTransformation,
        )
        p.drawPixmap(QPoint(round(sx), round(sy)), qpm)
    else:
        p.setPen(muted_c)
        p.drawText(paper_rect, Qt.AlignCenter, '空白页')

    border_pen = QPen(line_c, 1.0)
    if badge == 'delete':
        p.setPen(Qt.NoPen)
        fill_del = QColor(fail_c)
        fill_del.setAlpha(64 if dark else 52)
        p.setBrush(fill_del)
        p.drawRect(paper_rect)
        p.setPen(QPen(fail_c, 2.2))
        p.drawLine(paper_rect.topLeft(), paper_rect.bottomRight())
        p.drawLine(paper_rect.topRight(), paper_rect.bottomLeft())
        border_pen = QPen(fail_c, 2.0)
    elif badge == 'insert':
        p.setPen(Qt.NoPen)
        fill_ins = QColor(accent)
        fill_ins.setAlpha(48 if dark else 36)
        p.setBrush(fill_ins)
        p.drawRect(paper_rect)
        border_pen = QPen(accent, 2.5)
    elif badge == 'dim':
        p.setPen(Qt.NoPen)
        dim_hex = getattr(theme, 'c', {}).get('PAPER2', '#F0F4F3')
        dim_c = QColor(dim_hex)
        dim_c.setAlpha(155 if dark else 145)
        p.setBrush(dim_c)
        p.drawRect(paper_rect)

    p.setBrush(Qt.NoBrush)
    p.setPen(border_pen)
    p.drawRect(paper_rect)

    if split_after:
        bar_x = float(box_w - 6)
        p.setPen(QPen(accent, 3.0, Qt.DashLine))
        p.drawLine(QPoint(round(bar_x), 8), QPoint(round(bar_x), box_h - 8))
    p.end()
    return pm


def parse_delete_pages_1based(spec: str, total: int) -> set[int]:
    """与 engine/ops_modules/pdf_ops.py:pdf_delete_pages 保持一致的 1 基页码解析。"""
    kill: set[int] = set()
    clean = str(spec or '').replace('，', ',').strip()
    if not clean or total <= 0:
        return kill
    for part in clean.split(','):
        part = part.strip()
        if not part:
            continue
        if '-' in part:
            a, _, b = part.partition('-')
            if a.strip().isdigit() and b.strip().isdigit():
                lo = max(1, min(total, int(a)))
                hi = max(1, min(total, int(b)))
                kill.update(range(lo, hi + 1))
        elif part.isdigit():
            p = int(part)
            if 1 <= p <= total:
                kill.add(p)
    return kill


class PdfOperationPreviewDialog(QDialog):
    """PDF 操作可视化缩略图预览弹窗（删除标红叉、插入高亮标注、拆分虚线、旋转/重排实时效果）。"""

    _MAX_CARDS = 40

    def __init__(
        self,
        main_win,
        files: list[str],
        options: dict,
        on_open_organizer=None,
        on_confirm_run=None,
        parent=None,
    ):
        super().__init__(parent)
        self._main = main_win
        self._theme = getattr(main_win, 'theme', None)
        self._files = [
            f for f in (files or ())
            if f and os.path.isfile(f) and os.path.splitext(f)[1].lower() == '.pdf'
        ]
        self._options = dict(options or {})
        self._password = str(self._options.get('password') or '')
        self._on_open_organizer = on_open_organizer
        self._on_confirm_run = on_confirm_run
        self._cards: list[dict] = []

        op_name = str(self._options.get('op') or self._options.get('op_name') or 'PDF 操作')
        self.setObjectName('pdfOpPreviewDialog')
        self.setWindowTitle(f'PDF 可视化预览 — {op_name}')
        self.resize(1020, 700)
        self.setMinimumSize(780, 500)

        root = QVBoxLayout(self)
        root.setContentsMargins(16, 14, 16, 14)
        root.setSpacing(10)

        hdr = QHBoxLayout()
        hdr.setSpacing(10)
        title_lbl = QLabel(f'可视化预览：{op_name}', self)
        title_lbl.setProperty('role', 'title')
        hdr.addWidget(title_lbl)
        hdr.addStretch(1)
        self.file_combo = QComboBox(self)
        self.file_combo.setMinimumWidth(240)
        for fp in self._files:
            self.file_combo.addItem(os.path.basename(fp), fp)
        is_multi_single = len(self._files) > 1 and self._options.get('pdf_op') not in ('merge_toc', 'interleave')
        self.file_combo.setVisible(is_multi_single)
        self.file_combo.currentIndexChanged.connect(self._reload_preview)
        hdr.addWidget(self.file_combo)
        root.addLayout(hdr)

        self.summary_lbl = QLabel('', self)
        self.summary_lbl.setProperty('role', 'section')
        self.summary_lbl.setWordWrap(True)
        root.addWidget(self.summary_lbl)

        gcard = QFrame(self)
        gcard.setProperty('surfaceCard', True)
        gv = QVBoxLayout(gcard)
        gv.setContentsMargins(10, 10, 10, 10)
        gv.setSpacing(6)

        self.preview_list = QListWidget(gcard)
        self.preview_list.setObjectName('pdfOpPreviewGrid')
        self.preview_list.setViewMode(QListView.IconMode)
        self.preview_list.setFlow(QListView.LeftToRight)
        self.preview_list.setWrapping(True)
        self.preview_list.setResizeMode(QListView.Adjust)
        self.preview_list.setSelectionMode(QAbstractItemView.SingleSelection)
        self.preview_list.setMovement(QListView.Static)
        self.preview_list.setIconSize(QSize(132, 174))
        self.preview_list.setGridSize(QSize(166, 224))
        self.preview_list.setSpacing(8)
        self.preview_list.itemDoubleClicked.connect(self._inspect_card)
        gv.addWidget(self.preview_list, 1)

        tip_lbl = QLabel('提示：双击任意缩略图可放大查看清晰页面。红色叉号=将删除，青框=新插入/合并，虚线=拆分位置。', gcard)
        tip_lbl.setProperty('role', 'muted')
        gv.addWidget(tip_lbl)
        root.addWidget(gcard, 1)

        brow = QHBoxLayout()
        brow.setSpacing(8)
        self.org_btn = QPushButton('打开可视化页面整理工作台…', self)
        self.org_btn.setProperty('chip', True)
        self.org_btn.setCursor(Qt.PointingHandCursor)
        self.org_btn.setVisible(callable(self._on_open_organizer))
        self.org_btn.clicked.connect(self._jump_organizer)
        brow.addWidget(self.org_btn)
        brow.addStretch(1)

        self.close_btn = QPushButton('关闭', self)
        self.close_btn.clicked.connect(self.reject)
        brow.addWidget(self.close_btn)

        self.run_btn = QPushButton('确认并开始处理', self)
        self.run_btn.setProperty('accent', True)
        self.run_btn.setVisible(callable(self._on_confirm_run))
        self.run_btn.clicked.connect(self._confirm_run)
        brow.addWidget(self.run_btn)
        root.addLayout(brow)

        self._reload_preview()

    def _render_thumbs(self, path: str, max_pages: int | None = None,
                       from_end: bool = False) -> tuple[list[dict], int]:
        import pymupdf
        from PIL import Image

        doc = pymupdf.open(path)
        try:
            if doc.is_encrypted:
                ok = doc.authenticate(self._password or '')
                if not ok or doc.is_encrypted:
                    raise RuntimeError('PDF 已加密且口令不对')
            total = len(doc)
            limit = total if max_pages is None else min(total, max_pages)
            if from_end:
                indices = list(range(total - 1, max(-1, total - 1 - limit), -1))
            else:
                indices = list(range(limit))
            items = []
            for i in indices:
                pg = doc[i]
                scale = 200.0 / max(1.0, float(pg.rect.height))
                pix = pg.get_pixmap(matrix=pymupdf.Matrix(scale, scale), alpha=False)
                im = Image.frombytes('RGB', [pix.width, pix.height], pix.samples)
                items.append({
                    'kind': 'page',
                    'source': path,
                    'page_index': i,
                    'rotation': 0,
                    'thumb': im,
                })
            return items, total
        finally:
            doc.close()

    def _reload_preview(self):
        self.preview_list.clear()
        self._cards = []
        if not self._files:
            self.summary_lbl.setText('未选择有效的 PDF 文件')
            return

        pdf_op = str(self._options.get('pdf_op') or '')
        cur_path = self.file_combo.currentData() or self._files[0]
        summary_txt = ''
        cards: list[dict] = []

        try:
            if pdf_op == 'merge_toc':
                total_all = 0
                for fp in self._files:
                    rem = max(0, self._MAX_CARDS - len(cards))
                    items, n_f = self._render_thumbs(fp, max_pages=rem if rem > 0 else 0)
                    total_all += n_f
                    for idx_p, it in enumerate(items):
                        it['caption'] = f'#{len(cards) + 1} · {os.path.basename(fp)[:10]} p{idx_p + 1}'
                        it['split_after'] = (idx_p == len(items) - 1 and fp != self._files[-1])
                        it['badge'] = ''
                        cards.append(it)
                summary_txt = f'将按顺序合并 {len(self._files)} 份 PDF，预计共 {total_all} 页（并自动生成书签目录）'
                if total_all > len(cards):
                    summary_txt += f' · 预览显示前 {len(cards)} 页'

            elif pdf_op == 'interleave':
                if len(self._files) < 2:
                    items, _n_f = self._render_thumbs(self._files[0], max_pages=self._MAX_CARDS)
                    for i, it in enumerate(items):
                        it['caption'] = f'#{i + 1} · 正面 p{i + 1}'
                        it['badge'] = ''
                        cards.append(it)
                    summary_txt = '双面奇偶交叉合并需要至少 2 份 PDF（正面奇数页 + 反面偶数页）'
                else:
                    rev_even = bool(self._options.get('reverse_even', True))
                    odd_items, n_odd = self._render_thumbs(self._files[0], max_pages=self._MAX_CARDS)
                    even_items, n_even = self._render_thumbs(
                        self._files[1], max_pages=self._MAX_CARDS, from_end=rev_even,
                    )
                    m = max(len(odd_items), len(even_items))
                    for i in range(m):
                        if i < len(odd_items) and len(cards) < self._MAX_CARDS:
                            it = dict(odd_items[i])
                            it['caption'] = f'#{len(cards) + 1} · 正 p{it["page_index"] + 1}'
                            it['badge'] = ''
                            cards.append(it)
                        if i < len(even_items) and len(cards) < self._MAX_CARDS:
                            it = dict(even_items[i])
                            it['caption'] = f'#{len(cards) + 1} · 反 p{it["page_index"] + 1}'
                            it['badge'] = 'insert'
                            cards.append(it)
                    summary_txt = f'交叉合并：正面 {n_odd} 页 + 反面 {n_even} 页（{"倒序" if rev_even else "正序"}），预计共 {n_odd + n_even} 页'
                    if n_odd + n_even > len(cards):
                        summary_txt += f' · 预览显示前 {len(cards)} 页'

            else:
                items, total = self._render_thumbs(cur_path, max_pages=self._MAX_CARDS)
                trunc = total > len(items)

                if pdf_op == 'del_pages':
                    spec = str(self._options.get('pages_spec') or '').strip()
                    kill = parse_delete_pages_1based(spec, total)
                    kept_seq = 0
                    for it in items:
                        pno = it['page_index'] + 1
                        if pno in kill:
                            it['badge'] = 'delete'
                            it['caption'] = f'#{pno} · 将删除'
                        else:
                            kept_seq += 1
                            it['badge'] = ''
                            it['caption'] = f'#{pno} → 新#{kept_seq}' if kill else f'#{pno}'
                        cards.append(it)
                    if not spec:
                        summary_txt = f'{os.path.basename(cur_path)} 共 {total} 页 · 尚未填写要删除的页码（可对照下方页号填写，或点左下角进入工作台点击删页）'
                    elif not kill:
                        summary_txt = f'{os.path.basename(cur_path)} 共 {total} 页 · 当前页码「{spec}」未命中任何有效页'
                    elif len(kill) >= total:
                        summary_txt = f'警告：{os.path.basename(cur_path)} 共 {total} 页，当前页码将删光全部页面，执行时会被安全拦截'
                    else:
                        summary_txt = f'{os.path.basename(cur_path)} 共 {total} 页 · 将删除 {len(kill)} 页（红叉标注），剩余 {total - len(kill)} 页'

                elif pdf_op == 'insert_pdf':
                    ins_path = str(self._options.get('insert_pdf_path') or '').strip()
                    ins_at = max(1, int(self._options.get('insert_at') or 1))
                    before = '后' not in str(self._options.get('insert_position') or '指定页之前')
                    if not ins_path or not os.path.isfile(ins_path):
                        for it in items:
                            it['badge'] = ''
                            it['caption'] = f'#{it["page_index"] + 1}'
                            cards.append(it)
                        summary_txt = f'{os.path.basename(cur_path)} 共 {total} 页 · 尚未选择待插入的 PDF 文件'
                    else:
                        ins_items, ins_total = self._render_thumbs(ins_path, max_pages=self._MAX_CARDS)
                        pos_idx = max(0, min(total, (ins_at - 1) if before else ins_at))
                        combined = []
                        if pos_idx <= len(items):
                            for it in items[:pos_idx]:
                                combined.append((it, '', f'原#{it["page_index"] + 1}'))
                            for it in ins_items:
                                combined.append((it, 'insert', f'新插 p{it["page_index"] + 1}'))
                            for it in items[pos_idx:]:
                                combined.append((it, '', f'原#{it["page_index"] + 1}'))
                        else:
                            for it in items:
                                combined.append((it, '', f'原#{it["page_index"] + 1}'))
                            for it in ins_items:
                                combined.append((it, 'insert', f'新插 p{it["page_index"] + 1}'))
                        for idx_c, (it, badge, lbl) in enumerate(combined[:self._MAX_CARDS], 1):
                            it2 = dict(it)
                            it2['badge'] = badge
                            it2['caption'] = f'#{idx_c} · {lbl}'
                            cards.append(it2)
                        ref_p = min(ins_at, max(1, total))
                        summary_txt = (
                            f'将在 {os.path.basename(cur_path)} 第 {ref_p} 页{"之前" if before else "之后"}'
                            f'插入 {os.path.basename(ins_path)}（{ins_total} 页），合并后预计共 {total + ins_total} 页'
                        )
                        if pos_idx > len(items):
                            summary_txt += f'（插入位置在第 {len(items)} 页之后，当前预览仅展示前 {len(items)} 原页与新插页示意）'

                elif pdf_op == 'extract':
                    pf = max(1, int(self._options.get('page_from') or 1))
                    pt = int(self._options.get('page_to') or 0)
                    hi = total if pt <= 0 else min(total, pt)
                    kept_cnt = max(0, hi - pf + 1) if pf <= hi else 0
                    for it in items:
                        pno = it['page_index'] + 1
                        if pf <= pno <= hi:
                            it['badge'] = ''
                            it['caption'] = f'#{pno} · 保留'
                        else:
                            it['badge'] = 'dim'
                            it['caption'] = f'#{pno} · 不保留'
                        cards.append(it)
                    summary_txt = f'{os.path.basename(cur_path)} 共 {total} 页 · 将提取第 {pf}–{hi} 页（共 {kept_cnt} 页）'

                elif pdf_op == 'rotate':
                    angle = int(self._options.get('angle') or 90) % 360
                    for it in items:
                        it['rotation'] = angle
                        it['badge'] = ''
                        it['caption'] = f'#{it["page_index"] + 1} · {angle}°'
                        cards.append(it)
                    summary_txt = f'{os.path.basename(cur_path)} 共 {total} 页 · 全部页面将顺时针旋转 {angle}°'

                elif pdf_op == 'insert_blank':
                    ins_at = max(1, min(total + 1, int(self._options.get('insert_at') or 1)))
                    seq = []
                    for it in items:
                        if it['page_index'] + 1 == ins_at:
                            seq.append({'kind': 'blank', 'source': '', 'page_index': 0, 'rotation': 0, 'thumb': None, 'badge': 'insert', 'caption': f'#{len(seq) + 1} · 空白页'})
                        it['badge'] = ''
                        it['caption'] = f'#{len(seq) + 1} · 原#{it["page_index"] + 1}'
                        seq.append(it)
                    if ins_at > total and len(seq) < self._MAX_CARDS:
                        seq.append({'kind': 'blank', 'source': '', 'page_index': 0, 'rotation': 0, 'thumb': None, 'badge': 'insert', 'caption': f'#{len(seq) + 1} · 空白页'})
                    cards = seq[:self._MAX_CARDS]
                    summary_txt = f'{os.path.basename(cur_path)} 共 {total} 页 · 将在第 {ins_at} 页前插入空白页（共 {total + 1} 页）'

                elif pdf_op == 'reorder':
                    mode = str(self._options.get('reorder_mode') or '页面倒序')
                    if '倒序' in mode:
                        seq, _ = self._render_thumbs(cur_path, max_pages=self._MAX_CARDS, from_end=True)
                    elif '奇' in mode:
                        seq = [it for it in items if (it['page_index'] + 1) % 2 == 1]
                    else:
                        seq = [it for it in items if (it['page_index'] + 1) % 2 == 0]
                    for idx_c, it in enumerate(seq, 1):
                        it['badge'] = ''
                        it['caption'] = f'#{idx_c} · 原#{it["page_index"] + 1}'
                        cards.append(it)
                    summary_txt = f'{os.path.basename(cur_path)} 共 {total} 页 · 模式：{mode}'

                elif pdf_op == 'split':
                    chunk = max(1, int(self._options.get('chunk_size') or 1))
                    parts = (total + chunk - 1) // chunk if total else 0
                    for idx_i, it in enumerate(items):
                        pno = it['page_index'] + 1
                        it['split_after'] = (pno % chunk == 0 and idx_i < len(items) - 1)
                        it['badge'] = ''
                        it['caption'] = f'#{pno} · 第 {(pno - 1) // chunk + 1} 份'
                        cards.append(it)
                    summary_txt = f'{os.path.basename(cur_path)} 共 {total} 页 · 每 {chunk} 页拆分，预计生成 {parts} 份 PDF'

                elif pdf_op == 'split_ranges':
                    from engine.pdf_studio_ops import parse_page_indices_1based
                    raw_r = str(self._options.get('split_ranges') or '').replace('；', ';').strip()
                    segments = [s.strip() for s in raw_r.split(';') if s.strip()]
                    cut_pages = set()
                    for seg in segments:
                        try:
                            idxs = parse_page_indices_1based(seg, total)
                            if idxs:
                                cut_pages.add(idxs[-1] + 1)
                        except ValueError:
                            pass
                    for idx_i, it in enumerate(items):
                        pno = it['page_index'] + 1
                        it['split_after'] = (pno in cut_pages and idx_i < len(items) - 1)
                        it['badge'] = ''
                        it['caption'] = f'#{pno}'
                        cards.append(it)
                    summary_txt = f'{os.path.basename(cur_path)} 共 {total} 页 · 自定义页段数：{len(segments)} 份'

                else:
                    for it in items:
                        it['badge'] = ''
                        it['caption'] = f'#{it["page_index"] + 1}'
                        cards.append(it)
                    summary_txt = f'{os.path.basename(cur_path)} 共 {total} 页'

                if trunc:
                    summary_txt += f'（仅展示前 {self._MAX_CARDS} 页缩略图，执行时会处理全部 {total} 页）'
        except Exception as exc:
            summary_txt = f'预览加载失败：{exc}'

        self.summary_lbl.setText(summary_txt)
        self._cards = cards
        for spec in cards:
            pm = _decorate_thumb(
                spec.get('thumb'),
                int(spec.get('rotation') or 0),
                bool(spec.get('split_after', False)),
                self._theme,
                badge=str(spec.get('badge') or ''),
            )
            it = QListWidgetItem(QIcon(pm), str(spec.get('caption') or ''))
            if spec.get('kind') == 'blank':
                it.setToolTip('插入的空白页')
            else:
                it.setToolTip(f'{spec.get("source")} — 第 {int(spec.get("page_index") or 0) + 1} 页')
            self.preview_list.addItem(it)

    def _inspect_card(self, item: QListWidgetItem):
        row = self.preview_list.row(item)
        if row < 0 or row >= len(self._cards):
            return
        spec = self._cards[row]
        if spec.get('kind') == 'blank':
            QMessageBox.information(self, '青雁批量工具箱', '此处为即将插入的空白页。')
            return
        import pymupdf
        from PIL import Image

        src = spec.get('source')
        idx = int(spec.get('page_index') or 0)
        rot = int(spec.get('rotation') or 0) % 360
        try:
            doc = pymupdf.open(src)
            try:
                if doc.is_encrypted:
                    doc.authenticate(self._password or '')
                pix = doc[idx].get_pixmap(dpi=150, alpha=False)
                im = _rotate_pil_cw(Image.frombytes('RGB', [pix.width, pix.height], pix.samples), rot)
            finally:
                doc.close()
        except Exception as exc:
            QMessageBox.warning(self, '青雁批量工具箱', '放大预览失败：' + str(exc))
            return

        dlg = QDialog(self)
        dlg.setWindowTitle(f'{spec.get("caption")} · {os.path.basename(src)} 第 {idx + 1} 页')
        dlg.resize(760, 820)
        v = QVBoxLayout(dlg)
        sa = QScrollArea(dlg)
        sa.setWidgetResizable(True)
        lbl = QLabel(sa)
        lbl.setAlignment(Qt.AlignCenter)
        lbl.setPixmap(_pil_to_qpixmap(im))
        sa.setWidget(lbl)
        v.addWidget(sa, 1)
        close_b = QPushButton('关闭', dlg)
        close_b.clicked.connect(dlg.accept)
        v.addWidget(close_b, 0, Qt.AlignRight)
        dlg.exec()

    def _jump_organizer(self):
        self.accept()
        if callable(self._on_open_organizer):
            QTimer.singleShot(0, self._on_open_organizer)

    def _confirm_run(self):
        self.accept()
        if callable(self._on_confirm_run):
            QTimer.singleShot(0, self._on_confirm_run)
