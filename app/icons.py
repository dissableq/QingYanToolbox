# -*- coding: utf-8 -*-
"""青雁批量工具箱 v5.1 — HiDPI 柔润双色调 (Duotone) 矢量图标库。

全部图标均绘制于 24×24 标准画板并按 2× 分辨率光栅化，缩放至任意尺寸无锯齿、无裁切；
采用轻透同色系渐变填底（alpha=34）配圆润端点与拐角描边。
"""
from __future__ import annotations

from collections import OrderedDict
import math

from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QGuiApplication, QIcon, QPainter, QPainterPath, QPen, QPixmap

_CACHE: OrderedDict = OrderedDict()
_MEDALLION_CACHE: OrderedDict = OrderedDict()
_CACHE_MAX = 512
_DEFAULT_COLOR = '#141C1B'


def _lru_get(cache: OrderedDict, key):
    val = cache.get(key)
    if val is not None:
        cache.move_to_end(key)
    return val


def _lru_put(cache: OrderedDict, key, val) -> None:
    cache[key] = val
    cache.move_to_end(key)
    while len(cache) > _CACHE_MAX:
        cache.popitem(last=False)


def _target_dpr() -> float:
    try:
        scr = QGuiApplication.primaryScreen()
        if scr is not None:
            return max(2.0, min(4.0, float(scr.devicePixelRatio())))
    except Exception:
        pass
    return 2.0


def _pen(color: str, width: float = 1.75) -> QPen:
    pen = QPen(QColor(color))
    pen.setWidthF(width)
    pen.setCapStyle(Qt.RoundCap)
    pen.setJoinStyle(Qt.RoundJoin)
    return pen


def _soft_fill(color: str, alpha: int = 34) -> QColor:
    c = QColor(color)
    c.setAlpha(alpha)
    return c


def _doc_path(x: float = 4.5, y: float = 2.8, w: float = 15.0, h: float = 18.4,
              r: float = 2.4, fold: float = 4.5) -> QPainterPath:
    """生成带圆角底边与右上柔润折角的文档轮廓路径。"""
    path = QPainterPath()
    if fold > 0:
        path.moveTo(x + r, y)
        path.lineTo(x + w - fold, y)
        path.lineTo(x + w, y + fold)
        path.lineTo(x + w, y + h - r)
        path.quadTo(x + w, y + h, x + w - r, y + h)
        path.lineTo(x + r, y + h)
        path.quadTo(x, y + h, x, y + h - r)
        path.lineTo(x, y + r)
        path.quadTo(x, y, x + r, y)
        path.closeSubpath()
    else:
        path.addRoundedRect(QRectF(x, y, w, h), r, r)
    return path


def _draw_doc(p: QPainter, color: str, fold: bool = True, fill: bool = True) -> None:
    path = _doc_path(fold=4.5 if fold else 0.0)
    p.setPen(_pen(color, 1.75))
    p.setBrush(_soft_fill(color) if fill else Qt.NoBrush)
    p.drawPath(path)
    if fold:
        p.setBrush(Qt.NoBrush)
        corner = QPainterPath()
        corner.moveTo(15.0, 2.8)
        corner.lineTo(15.0, 6.2)
        corner.quadTo(15.0, 7.3, 16.1, 7.3)
        corner.lineTo(19.5, 7.3)
        p.drawPath(corner)


def _paint_24(p: QPainter, name: str, color: str) -> None:
    fill = _soft_fill(color)

    if name == 'home':
        roof = QPainterPath()
        roof.moveTo(3.2, 11.2)
        roof.lineTo(11.1, 4.1)
        roof.quadTo(12.0, 3.3, 12.9, 4.1)
        roof.lineTo(20.8, 11.2)
        body = QPainterPath()
        body.moveTo(5.6, 9.6)
        body.lineTo(5.6, 18.6)
        body.quadTo(5.6, 20.2, 7.2, 20.2)
        body.lineTo(16.8, 20.2)
        body.quadTo(18.4, 20.2, 18.4, 18.6)
        body.lineTo(18.4, 9.6)
        p.setPen(Qt.NoPen)
        p.setBrush(fill)
        p.drawRoundedRect(QRectF(5.6, 9.6, 12.8, 10.6), 2.0, 2.0)
        p.setPen(_pen(color, 1.8))
        p.setBrush(Qt.NoBrush)
        p.drawPath(roof)
        p.drawPath(body)
        p.drawRoundedRect(QRectF(10.0, 14.0, 4.0, 6.2), 1.4, 1.4)

    elif name == 'word':
        _draw_doc(p, color)
        wpath = QPainterPath()
        wpath.moveTo(7.5, 10.6)
        wpath.lineTo(9.2, 16.6)
        wpath.lineTo(11.4, 12.0)
        wpath.lineTo(13.6, 16.6)
        wpath.lineTo(15.3, 10.6)
        p.setPen(_pen(color, 1.8))
        p.setBrush(Qt.NoBrush)
        p.drawPath(wpath)

    elif name == 'excel':
        _draw_doc(p, color)
        p.setPen(_pen(color, 1.65))
        p.setBrush(Qt.NoBrush)
        p.drawRoundedRect(QRectF(7.4, 10.0, 9.0, 7.8), 1.3, 1.3)
        p.drawLine(QPointF(7.6, 13.9), QPointF(16.2, 13.9))
        p.drawLine(QPointF(11.9, 10.2), QPointF(11.9, 17.6))

    elif name == 'ppt':
        p.setPen(_pen(color, 1.75))
        p.setBrush(fill)
        p.drawRoundedRect(QRectF(3.2, 4.4, 17.6, 11.4), 2.5, 2.5)
        p.setBrush(Qt.NoBrush)
        p.drawLine(QPointF(12.0, 15.8), QPointF(12.0, 19.6))
        p.drawLine(QPointF(8.0, 19.6), QPointF(16.0, 19.6))
        p.setPen(_pen(color, 1.7))
        p.drawArc(QRectF(8.6, 6.8, 6.6, 6.6), 0, 270 * 16)
        p.drawLine(QPointF(11.9, 10.1), QPointF(11.9, 6.8))
        p.drawLine(QPointF(11.9, 10.1), QPointF(15.2, 10.1))

    elif name == 'pdf':
        _draw_doc(p, color)
        p.setPen(_pen(color, 1.8))
        p.setBrush(Qt.NoBrush)
        ribbon = QPainterPath()
        ribbon.moveTo(8.2, 16.6)
        ribbon.cubicTo(8.8, 12.2, 11.6, 9.6, 12.2, 12.0)
        ribbon.cubicTo(12.8, 14.4, 10.2, 15.2, 15.8, 14.8)
        p.drawPath(ribbon)

    elif name == 'text':
        _draw_doc(p, color)
        p.setPen(_pen(color, 1.7))
        p.drawLine(QPointF(7.8, 10.5), QPointF(16.0, 10.5))
        p.drawLine(QPointF(7.8, 13.8), QPointF(16.0, 13.8))
        p.drawLine(QPointF(7.8, 17.1), QPointF(12.8, 17.1))

    elif name == 'image':
        p.setPen(_pen(color, 1.75))
        p.setBrush(fill)
        p.drawRoundedRect(QRectF(3.2, 4.2, 17.6, 15.6), 3.2, 3.2)
        p.setBrush(QColor(color))
        p.setPen(Qt.NoPen)
        p.drawEllipse(QPointF(8.4, 9.2), 1.6, 1.6)
        mtn = QPainterPath()
        mtn.moveTo(4.6, 17.4)
        mtn.lineTo(10.0, 11.8)
        mtn.lineTo(13.8, 15.2)
        mtn.lineTo(16.2, 12.8)
        mtn.lineTo(19.6, 17.4)
        p.setPen(_pen(color, 1.75))
        p.setBrush(Qt.NoBrush)
        p.drawPath(mtn)

    elif name == 'rename':
        p.setPen(_pen(color, 1.75))
        p.setBrush(fill)
        p.drawRoundedRect(QRectF(3.2, 5.2, 17.6, 13.6), 3.0, 3.0)
        p.setBrush(Qt.NoBrush)
        p.drawLine(QPointF(7.2, 9.4), QPointF(11.8, 9.4))
        p.drawLine(QPointF(9.5, 9.4), QPointF(9.5, 14.8))
        p.drawLine(QPointF(14.5, 8.2), QPointF(17.2, 8.2))
        p.drawLine(QPointF(15.85, 8.2), QPointF(15.85, 15.8))
        p.drawLine(QPointF(14.5, 15.8), QPointF(17.2, 15.8))

    elif name == 'files':
        folder = QPainterPath()
        folder.moveTo(3.2, 7.2)
        folder.quadTo(3.2, 5.4, 5.0, 5.4)
        folder.lineTo(9.2, 5.4)
        folder.lineTo(11.0, 7.6)
        folder.lineTo(19.0, 7.6)
        folder.quadTo(20.8, 7.6, 20.8, 9.4)
        folder.lineTo(20.8, 17.4)
        folder.quadTo(20.8, 19.2, 19.0, 19.2)
        folder.lineTo(5.0, 19.2)
        folder.quadTo(3.2, 19.2, 3.2, 17.4)
        folder.closeSubpath()
        p.setPen(_pen(color, 1.75))
        p.setBrush(fill)
        p.drawPath(folder)
        p.setBrush(Qt.NoBrush)
        p.drawLine(QPointF(3.5, 10.6), QPointF(20.5, 10.6))

    elif name == 'template':
        p.setPen(_pen(color, 1.75))
        p.setBrush(fill)
        p.drawRoundedRect(QRectF(3.5, 3.5, 17.0, 17.0), 3.0, 3.0)
        p.setBrush(Qt.NoBrush)
        p.drawLine(QPointF(3.7, 9.0), QPointF(20.3, 9.0))
        p.drawLine(QPointF(9.6, 9.0), QPointF(9.6, 20.3))
        p.drawLine(QPointF(12.6, 13.0), QPointF(17.4, 13.0))
        p.drawLine(QPointF(12.6, 16.4), QPointF(16.0, 16.4))

    elif name == 'merge':
        p.setPen(_pen(color, 1.85))
        p.setBrush(Qt.NoBrush)
        top_arc = QPainterPath()
        top_arc.moveTo(4.0, 6.4)
        top_arc.cubicTo(9.2, 6.4, 9.8, 12.0, 14.0, 12.0)
        bot_arc = QPainterPath()
        bot_arc.moveTo(4.0, 17.6)
        bot_arc.cubicTo(9.2, 17.6, 9.8, 12.0, 14.0, 12.0)
        p.drawPath(top_arc)
        p.drawPath(bot_arc)
        p.drawLine(QPointF(13.8, 12.0), QPointF(19.8, 12.0))
        p.drawLine(QPointF(16.8, 9.0), QPointF(19.8, 12.0))
        p.drawLine(QPointF(16.8, 15.0), QPointF(19.8, 12.0))

    elif name == 'tools':
        # 三道滑块调节器（与 search 放大镜明确区分）
        p.setPen(_pen(color, 1.75))
        p.setBrush(fill)
        for y, cx in ((6.5, 9.2), (12.0, 15.2), (17.5, 10.6)):
            p.drawLine(QPointF(4.0, y), QPointF(cx - 2.2, y))
            p.drawLine(QPointF(cx + 2.2, y), QPointF(20.0, y))
            p.drawEllipse(QPointF(cx, y), 2.2, 2.2)

    elif name == 'records':
        _draw_doc(p, color, fold=False)
        p.setPen(_pen(color, 1.7))
        for y in (8.6, 12.2, 15.8):
            p.drawPoint(QPointF(8.0, y))
            p.drawLine(QPointF(10.6, y), QPointF(16.4, y))

    elif name == 'trash':
        p.setPen(_pen(color, 1.75))
        p.setBrush(Qt.NoBrush)
        p.drawLine(QPointF(4.5, 6.8), QPointF(19.5, 6.8))
        p.drawRoundedRect(QRectF(9.0, 3.6, 6.0, 3.2), 1.4, 1.4)
        bin_path = QPainterPath()
        bin_path.moveTo(6.2, 6.8)
        bin_path.lineTo(7.2, 18.6)
        bin_path.quadTo(7.4, 20.2, 9.0, 20.2)
        bin_path.lineTo(15.0, 20.2)
        bin_path.quadTo(16.6, 20.2, 16.8, 18.6)
        bin_path.lineTo(17.8, 6.8)
        p.setBrush(fill)
        p.drawPath(bin_path)
        p.setBrush(Qt.NoBrush)
        p.drawLine(QPointF(10.2, 10.4), QPointF(10.4, 16.6))
        p.drawLine(QPointF(13.8, 10.4), QPointF(13.6, 16.6))

    elif name == 'pipeline':
        p.setPen(_pen(color, 1.75))
        p.setBrush(Qt.NoBrush)
        c1 = QPainterPath()
        c1.moveTo(7.6, 7.2)
        c1.cubicTo(11.4, 7.2, 10.8, 12.0, 14.2, 12.0)
        c2 = QPainterPath()
        c2.moveTo(7.6, 16.8)
        c2.cubicTo(11.4, 16.8, 10.8, 12.0, 14.2, 12.0)
        p.drawPath(c1)
        p.drawPath(c2)
        p.setBrush(fill)
        p.drawEllipse(QPointF(5.5, 7.2), 2.3, 2.3)
        p.drawEllipse(QPointF(5.5, 16.8), 2.3, 2.3)
        p.drawEllipse(QPointF(17.2, 12.0), 2.6, 2.6)

    elif name == 'print':
        p.setPen(_pen(color, 1.75))
        p.setBrush(Qt.NoBrush)
        p.drawRoundedRect(QRectF(6.5, 3.4, 11.0, 4.8), 1.4, 1.4)
        body = QPainterPath()
        body.addRoundedRect(QRectF(3.4, 8.2, 17.2, 8.4), 2.6, 2.6)
        paper_cut = QPainterPath()
        paper_cut.addRoundedRect(QRectF(6.8, 13.8, 10.4, 6.4), 1.5, 1.5)
        p.setBrush(fill)
        p.drawPath(body.subtracted(paper_cut))
        p.setBrush(Qt.NoBrush)
        p.drawPath(paper_cut)
        p.setPen(_pen(color, 2.0))
        p.drawPoint(QPointF(17.2, 11.2))

    elif name == 'convert':
        p.setPen(_pen(color, 1.75))
        p.setBrush(fill)
        p.drawRoundedRect(QRectF(3.4, 4.2, 8.4, 10.4), 2.0, 2.0)
        p.drawRoundedRect(QRectF(12.2, 9.4, 8.4, 10.4), 2.0, 2.0)
        p.setBrush(Qt.NoBrush)
        arc1 = QPainterPath()
        arc1.moveTo(14.0, 5.4)
        arc1.quadTo(18.0, 4.8, 18.2, 8.0)
        p.drawPath(arc1)
        p.drawLine(QPointF(16.6, 6.8), QPointF(18.2, 8.0))
        p.drawLine(QPointF(19.6, 6.5), QPointF(18.2, 8.0))
        arc2 = QPainterPath()
        arc2.moveTo(10.0, 18.6)
        arc2.quadTo(6.0, 19.2, 5.8, 16.0)
        p.drawPath(arc2)
        p.drawLine(QPointF(4.4, 17.4), QPointF(5.8, 16.0))
        p.drawLine(QPointF(7.4, 17.2), QPointF(5.8, 16.0))

    elif name == 'unified':
        p.setPen(_pen(color, 1.85))
        p.setBrush(Qt.NoBrush)
        p.drawLine(QPointF(4.5, 8.2), QPointF(19.0, 8.2))
        p.drawLine(QPointF(15.6, 4.8), QPointF(19.0, 8.2))
        p.drawLine(QPointF(15.6, 11.6), QPointF(19.0, 8.2))
        p.drawLine(QPointF(19.5, 15.8), QPointF(5.0, 15.8))
        p.drawLine(QPointF(8.4, 12.4), QPointF(5.0, 15.8))
        p.drawLine(QPointF(8.4, 19.2), QPointF(5.0, 15.8))

    elif name == 'brand':
        wing = QPainterPath()
        wing.moveTo(3.2, 16.4)
        wing.quadTo(10.2, 4.4, 20.6, 5.0)
        wing.quadTo(14.8, 11.2, 13.6, 19.2)
        wing.quadTo(9.8, 13.8, 3.2, 16.4)
        wing.closeSubpath()
        p.setPen(Qt.NoPen)
        p.setBrush(QColor(color))
        p.drawPath(wing)

    elif name == 'ai':
        star4 = QPainterPath()
        star4.moveTo(11.0, 3.2)
        star4.quadTo(11.8, 10.6, 19.0, 11.4)
        star4.quadTo(11.8, 12.2, 11.0, 19.6)
        star4.quadTo(10.2, 12.2, 3.0, 11.4)
        star4.quadTo(10.2, 10.6, 11.0, 3.2)
        star4.closeSubpath()
        p.setPen(_pen(color, 1.65))
        p.setBrush(fill)
        p.drawPath(star4)
        # 右上角辅助小星点
        spark = QPainterPath()
        spark.moveTo(18.5, 4.0)
        spark.quadTo(18.8, 6.2, 21.0, 6.5)
        spark.quadTo(18.8, 6.8, 18.5, 9.0)
        spark.quadTo(18.2, 6.8, 16.0, 6.5)
        spark.quadTo(18.2, 6.2, 18.5, 4.0)
        spark.closeSubpath()
        p.setPen(Qt.NoPen)
        p.setBrush(QColor(color))
        p.drawPath(spark)

    elif name == 'help':
        p.setPen(_pen(color, 1.75))
        p.setBrush(fill)
        p.drawEllipse(QPointF(12.0, 12.0), 8.6, 8.6)
        p.setBrush(Qt.NoBrush)
        qpath = QPainterPath()
        qpath.moveTo(9.6, 9.6)
        qpath.cubicTo(9.6, 7.6, 14.4, 7.6, 14.4, 9.8)
        qpath.cubicTo(14.4, 11.4, 12.0, 11.8, 12.0, 13.6)
        p.drawPath(qpath)
        p.setPen(Qt.NoPen)
        p.setBrush(QColor(color))
        p.drawEllipse(QPointF(12.0, 16.5), 1.05, 1.05)

    elif name == 'settings':
        p.setPen(_pen(color, 1.7))
        p.setBrush(fill)
        gear = QPainterPath()
        teeth = 6
        r_out, r_in = 8.6, 6.4
        pts = []
        for i in range(teeth * 2):
            ang = i * math.pi / teeth - math.pi / 2
            rad = r_out if i % 2 == 0 else r_in
            pts.append(QPointF(12.0 + rad * math.cos(ang), 12.0 + rad * math.sin(ang)))
        gear.moveTo(pts[0])
        for pt in pts[1:]:
            gear.lineTo(pt)
        gear.closeSubpath()
        hole = QPainterPath()
        hole.addEllipse(QPointF(12.0, 12.0), 2.7, 2.7)
        p.drawPath(gear.subtracted(hole))

    elif name == 'about':
        p.setPen(_pen(color, 1.75))
        p.setBrush(fill)
        p.drawEllipse(QPointF(12.0, 12.0), 8.6, 8.6)
        p.setBrush(QColor(color))
        p.drawLine(QPointF(12.0, 11.2), QPointF(12.0, 16.2))
        p.setPen(Qt.NoPen)
        p.drawEllipse(QPointF(12.0, 8.0), 1.05, 1.05)

    elif name == 'search':
        p.setPen(_pen(color, 1.85))
        p.setBrush(fill)
        p.drawEllipse(QPointF(10.5, 10.5), 6.2, 6.2)
        p.setBrush(Qt.NoBrush)
        p.drawLine(QPointF(15.0, 15.0), QPointF(19.8, 19.8))

    elif name == 'close':
        p.setPen(_pen(color, 1.9))
        p.drawLine(QPointF(6.5, 6.5), QPointF(17.5, 17.5))
        p.drawLine(QPointF(17.5, 6.5), QPointF(6.5, 17.5))

    elif name == 'sun':
        p.setPen(_pen(color, 1.75))
        p.setBrush(fill)
        p.drawEllipse(QPointF(12.0, 12.0), 4.0, 4.0)
        p.setBrush(Qt.NoBrush)
        for i in range(8):
            a = i * math.pi / 4
            p.drawLine(
                QPointF(12.0 + 6.4 * math.cos(a), 12.0 + 6.4 * math.sin(a)),
                QPointF(12.0 + 8.6 * math.cos(a), 12.0 + 8.6 * math.sin(a)),
            )

    elif name == 'moon':
        outer = QPainterPath()
        outer.addEllipse(QPointF(12.0, 12.0), 7.8, 7.8)
        cut = QPainterPath()
        cut.addEllipse(QPointF(15.4, 9.2), 6.5, 6.5)
        crescent = outer.subtracted(cut)
        p.setPen(_pen(color, 1.7))
        p.setBrush(fill)
        p.drawPath(crescent)

    elif name == 'sidebar':
        p.setPen(_pen(color, 1.75))
        p.setBrush(Qt.NoBrush)
        p.drawRoundedRect(QRectF(3.4, 4.2, 17.2, 15.6), 3.0, 3.0)
        p.setPen(Qt.NoPen)
        p.setBrush(fill)
        p.drawRoundedRect(QRectF(4.2, 5.0, 5.2, 14.0), 2.0, 2.0)
        p.setPen(_pen(color, 1.75))
        p.drawLine(QPointF(9.6, 4.4), QPointF(9.6, 19.6))

    elif name == 'ocr':
        p.setPen(_pen(color, 1.85))
        p.setBrush(Qt.NoBrush)
        for x0, y0, dx, dy in ((4.0, 4.0, 4.2, 4.2), (20.0, 4.0, -4.2, 4.2),
                               (4.0, 20.0, 4.2, -4.2), (20.0, 20.0, -4.2, -4.2)):
            p.drawLine(QPointF(x0, y0), QPointF(x0 + dx, y0))
            p.drawLine(QPointF(x0, y0), QPointF(x0, y0 + dy))
        p.drawLine(QPointF(7.2, 12.0), QPointF(16.8, 12.0))

    elif name == 'command':
        p.setPen(_pen(color, 1.75))
        p.setBrush(fill)
        p.drawRoundedRect(QRectF(3.4, 4.6, 17.2, 14.8), 3.2, 3.2)
        p.setBrush(Qt.NoBrush)
        p.drawLine(QPointF(7.4, 9.4), QPointF(10.6, 12.0))
        p.drawLine(QPointF(10.6, 12.0), QPointF(7.4, 14.6))
        p.drawLine(QPointF(12.2, 14.6), QPointF(16.2, 14.6))

    elif name == 'upload':
        p.setPen(_pen(color, 1.85))
        p.setBrush(Qt.NoBrush)
        p.drawLine(QPointF(12.0, 15.0), QPointF(12.0, 5.2))
        p.drawLine(QPointF(8.2, 8.8), QPointF(12.0, 5.0))
        p.drawLine(QPointF(15.8, 8.8), QPointF(12.0, 5.0))
        tray = QPainterPath()
        tray.moveTo(4.4, 14.6)
        tray.lineTo(4.4, 17.6)
        tray.quadTo(4.4, 19.2, 6.0, 19.2)
        tray.lineTo(18.0, 19.2)
        tray.quadTo(19.6, 19.2, 19.6, 17.6)
        tray.lineTo(19.6, 14.6)
        p.drawPath(tray)

    elif name == 'arrow_right':
        p.setPen(_pen(color, 1.85))
        p.setBrush(Qt.NoBrush)
        p.drawLine(QPointF(5.2, 12.0), QPointF(18.8, 12.0))
        p.drawLine(QPointF(14.2, 7.6), QPointF(18.8, 12.0))
        p.drawLine(QPointF(14.2, 16.4), QPointF(18.8, 12.0))

    elif name in ('star', 'star_outline'):
        star_p = QPainterPath()
        cx, cy, r_o, r_i = 12.0, 12.2, 8.2, 3.8
        for i in range(5):
            outer_a = math.pi / 2 + i * (2.0 * math.pi / 5.0)
            inner_a = outer_a + math.pi / 5.0
            ox, oy = cx + r_o * math.cos(outer_a), cy - r_o * math.sin(outer_a)
            ix, iy = cx + r_i * math.cos(inner_a), cy - r_i * math.sin(inner_a)
            if i == 0:
                star_p.moveTo(ox, oy)
            else:
                star_p.lineTo(ox, oy)
            star_p.lineTo(ix, iy)
        star_p.closeSubpath()
        p.setPen(_pen(color, 1.65))
        p.setBrush(QColor(color) if name == 'star' else Qt.NoBrush)
        p.drawPath(star_p)

    elif name == 'status_ok':
        p.setPen(_pen(color, 1.75))
        p.setBrush(fill)
        p.drawEllipse(QPointF(12.0, 12.0), 8.6, 8.6)
        p.setBrush(Qt.NoBrush)
        p.drawLine(QPointF(8.2, 12.2), QPointF(10.8, 14.8))
        p.drawLine(QPointF(10.8, 14.8), QPointF(16.0, 9.4))

    elif name == 'status_fail':
        p.setPen(_pen(color, 1.75))
        p.setBrush(fill)
        p.drawEllipse(QPointF(12.0, 12.0), 8.6, 8.6)
        p.setBrush(Qt.NoBrush)
        p.drawLine(QPointF(9.0, 9.0), QPointF(15.0, 15.0))
        p.drawLine(QPointF(15.0, 9.0), QPointF(9.0, 15.0))

    elif name == 'status_warn':
        p.setPen(_pen(color, 1.75))
        p.setBrush(fill)
        p.drawEllipse(QPointF(12.0, 12.0), 8.6, 8.6)
        p.setBrush(Qt.NoBrush)
        p.drawLine(QPointF(12.0, 8.0), QPointF(12.0, 13.0))
        p.setPen(Qt.NoPen)
        p.setBrush(QColor(color))
        p.drawEllipse(QPointF(12.0, 16.0), 1.05, 1.05)

    elif name == 'status_skip':
        p.setPen(_pen(color, 1.75))
        p.setBrush(fill)
        p.drawEllipse(QPointF(12.0, 12.0), 8.6, 8.6)
        p.setBrush(Qt.NoBrush)
        p.drawLine(QPointF(8.6, 12.0), QPointF(15.4, 12.0))

    elif name == 'backup':
        p.setPen(_pen(color, 1.75))
        p.setBrush(fill)
        shield = QPainterPath()
        shield.moveTo(12.0, 3.6)
        shield.lineTo(19.0, 6.2)
        shield.lineTo(19.0, 11.8)
        shield.cubicTo(19.0, 16.4, 15.6, 19.2, 12.0, 20.6)
        shield.cubicTo(8.4, 19.2, 5.0, 16.4, 5.0, 11.8)
        shield.lineTo(5.0, 6.2)
        shield.closeSubpath()
        p.drawPath(shield)
        p.setBrush(Qt.NoBrush)
        p.drawLine(QPointF(9.0, 12.2), QPointF(11.2, 14.4))
        p.drawLine(QPointF(11.2, 14.4), QPointF(15.2, 9.8))

    elif name == 'folder_open':
        _paint_24(p, 'files', color)

    elif name == 'undo':
        p.setPen(_pen(color, 1.85))
        p.setBrush(Qt.NoBrush)
        arc = QPainterPath()
        arc.moveTo(18.0, 16.8)
        arc.arcTo(QRectF(5.2, 7.6, 12.8, 12.8), 0, 180)
        p.drawPath(arc)
        p.drawLine(QPointF(5.2, 14.0), QPointF(5.2, 8.6))
        p.drawLine(QPointF(5.2, 8.6), QPointF(10.6, 8.6))

    elif name == 'refresh':
        p.setPen(_pen(color, 1.85))
        p.setBrush(Qt.NoBrush)
        arc = QPainterPath()
        arc.moveTo(18.6, 9.6)
        arc.arcTo(QRectF(5.4, 5.4, 13.2, 13.2), 30, 295)
        p.drawPath(arc)
        p.drawLine(QPointF(18.6, 4.8), QPointF(18.6, 9.6))
        p.drawLine(QPointF(14.2, 9.6), QPointF(18.6, 9.6))

    elif name == 'play':
        tri = QPainterPath()
        tri.moveTo(7.4, 5.2)
        tri.lineTo(18.6, 12.0)
        tri.lineTo(7.4, 18.8)
        tri.closeSubpath()
        p.setPen(_pen(color, 1.6))
        p.setBrush(QColor(color))
        p.drawPath(tri)

    elif name == 'clock':
        p.setPen(_pen(color, 1.75))
        p.setBrush(fill)
        p.drawEllipse(QPointF(12.0, 12.0), 8.2, 8.2)
        p.setBrush(Qt.NoBrush)
        p.drawLine(QPointF(12.0, 7.4), QPointF(12.0, 12.2))
        p.drawLine(QPointF(12.0, 12.2), QPointF(15.6, 14.4))

    else:
        _paint_24(p, 'star', color)


def get_icon_pixmap(name: str, size: int = 20, color: str = None) -> QPixmap:
    """返回 HiDPI 清晰的矢量图标 QPixmap（带上限 LRU 缓存）。"""
    if color is None:
        color = _DEFAULT_COLOR
    sz = max(8, int(size))
    dpr = _target_dpr()
    key = (name, sz, color, round(dpr, 2))
    cached = _lru_get(_CACHE, key)
    if cached is not None:
        return cached
    px = max(16, int(round(sz * dpr)))
    pm = QPixmap(px, px)
    pm.setDevicePixelRatio(dpr)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing, True)
    p.scale(sz / 24.0, sz / 24.0)
    _paint_24(p, name, color)
    p.end()
    _lru_put(_CACHE, key, pm)
    return pm


def get_icon(name: str, size: int = 20, color: str = None) -> QIcon:
    return QIcon(get_icon_pixmap(name, size, color))


def get_medallion_pixmap(name: str, box_size: int = 40, icon_size: int = 20,
                         bg_color: str = '#E4F2F0', fg_color: str = '#0F6B6B',
                         radius: int = 12) -> QPixmap:
    """生成带圆润柔色底托的 HiDPI 双色调图标徽章。"""
    dpr = _target_dpr()
    key = (name, int(box_size), int(icon_size), bg_color, fg_color, int(radius), round(dpr, 2))
    cached = _lru_get(_MEDALLION_CACHE, key)
    if cached is not None:
        return cached
    bs = max(16, int(box_size))
    px = max(32, int(round(bs * dpr)))
    pm = QPixmap(px, px)
    pm.setDevicePixelRatio(dpr)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing, True)
    p.setPen(Qt.NoPen)
    p.setBrush(QColor(bg_color))
    p.drawRoundedRect(QRectF(0.0, 0.0, float(bs), float(bs)), float(radius), float(radius))
    icon_pm = get_icon_pixmap(name, icon_size, fg_color)
    offset = (bs - icon_size) / 2.0
    p.drawPixmap(QPointF(offset, offset), icon_pm)
    p.end()
    _lru_put(_MEDALLION_CACHE, key, pm)
    return pm


NAV_ICONS = {
    '首页': 'home',
    'Word 工具': 'word',
    'Excel 工具': 'excel',
    'PPT 工具': 'ppt',
    'PDF 工具': 'pdf',
    '文本工具': 'text',
    '图片工具': 'image',
    '重命名工具': 'rename',
    '文件整理工具': 'files',
    '模板批量生成': 'template',
    '办公模板库': 'template',
    '合并与拆分': 'merge',
    '辅助工具': 'tools',
    '任务台账': 'records',
    '回收站': 'trash',
    '任务流水线': 'pipeline',
    '统一替换': 'unified',
    'AI 智能工作台': 'ai',
    '批量打印': 'print',
    '格式转换': 'convert',
    '帮助中心': 'help',
    '全局设置': 'settings',
    '关于': 'about',
}

GROUP_ICONS = {
    'Word 工具': 'word',
    'Excel 工具': 'excel',
    'PPT 工具': 'ppt',
    'PDF 工具': 'pdf',
    '文本工具': 'text',
    '图片工具': 'image',
    '重命名工具': 'rename',
    '文件整理工具': 'files',
    '常用工具': 'star',
    '更多': 'template',
}
