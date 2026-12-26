# -*- coding: utf-8 -*-
"""Windows 11 风格自动加粗滚动条（平时纤细、悬停平滑加粗、拖拽不抖动）。

实现原理：
- 保持 QScrollBar 自身 14px 透明热区不变，避免悬停时挤压或抖动页面布局；
- 通过应用级事件过滤器接管 QScrollBar 的绘制与悬停/按压状态：
  - 空闲态：轨道透明，贴边绘制 3px 纤细圆角滑块；
  - 悬停态：约 130ms 平滑展开到 8px 易拖拽滑块，并淡入柔和圆角轨道底色；
  - 拖拽态：切换为主题强调色并锁定不缩回，松开且鼠标移出后延迟 260ms 平滑回细；
- 离屏测试环境（QT_QPA_PLATFORM=offscreen）自动瞬时落位，保证测试确定性。
"""
from __future__ import annotations

import weakref
from dataclasses import dataclass

from PySide6.QtCore import (QEasingCurve, QEvent, QObject, QRect, QRectF, Qt,
                            QTimer, QVariantAnimation)
from PySide6.QtGui import QColor, QCursor, QPainter
from PySide6.QtWidgets import (QApplication, QScrollBar, QStyle,
                               QStyleOptionSlider)

from app import motion


def _blend_color(c1: QColor, c2: QColor, t: float, alpha: int) -> QColor:
    u = max(0.0, min(1.0, float(t)))
    return QColor(
        round(c1.red() + (c2.red() - c1.red()) * u),
        round(c1.green() + (c2.green() - c1.green()) * u),
        round(c1.blue() + (c2.blue() - c1.blue()) * u),
        max(0, min(255, int(alpha))),
    )


@dataclass
class _ScrollState:
    sb_ref: weakref.ReferenceType
    expand: float = 0.0
    hovered: bool = False
    handle_hovered: bool = False
    pressed: bool = False
    anim: QVariantAnimation | None = None
    collapse_timer: QTimer | None = None


class FluentScrollBarFilter(QObject):
    """应用级 QScrollBar 绘制与悬停加粗控制器。"""

    def __init__(self, theme=None, parent=None):
        super().__init__(parent)
        self._theme = theme
        self._states: dict[int, _ScrollState] = {}

    def set_theme(self, theme) -> None:
        self._theme = theme
        dead: list[int] = []
        for sid, st in list(self._states.items()):
            sb = st.sb_ref()
            if sb is None:
                dead.append(sid)
                continue
            try:
                sb.update()
            except RuntimeError:
                dead.append(sid)
        for sid in dead:
            self._cleanup(sid)

    def _cleanup(self, sid: int) -> None:
        st = self._states.pop(sid, None)
        if st is None:
            return
        if st.collapse_timer is not None:
            try:
                st.collapse_timer.stop()
            except RuntimeError:
                pass
            st.collapse_timer = None
        if st.anim is not None:
            try:
                st.anim.stop()
            except RuntimeError:
                pass
            st.anim = None

    def _state_for(self, sb: QScrollBar) -> _ScrollState:
        sid = id(sb)
        st = self._states.get(sid)
        if st is not None:
            cur = st.sb_ref()
            if cur is sb:
                return st
            self._cleanup(sid)
        st = _ScrollState(sb_ref=weakref.ref(sb))
        self._states[sid] = st
        sb.setAttribute(Qt.WA_Hover, True)
        sb.setMouseTracking(True)
        sb.destroyed.connect(lambda _obj=None, s=sid: self._cleanup(s))
        return st

    def _animate_to(self, sb: QScrollBar, st: _ScrollState,
                    target: float, duration_ms: int) -> None:
        tgt = max(0.0, min(1.0, float(target)))
        if st.anim is not None:
            try:
                st.anim.stop()
            except RuntimeError:
                pass
            st.anim = None
        if not motion.animations_enabled() or duration_ms <= 0 or abs(st.expand - tgt) < 0.01:
            st.expand = tgt
            try:
                sb.update()
            except RuntimeError:
                pass
            return
        anim = QVariantAnimation(sb)
        anim.setDuration(int(duration_ms))
        anim.setStartValue(float(st.expand))
        anim.setEndValue(tgt)
        anim.setEasingCurve(QEasingCurve.OutCubic)
        sid = id(sb)

        def _on_value(val, _sid=sid):
            cur_st = self._states.get(_sid)
            if cur_st is None:
                return
            cur_sb = cur_st.sb_ref()
            if cur_sb is None:
                return
            cur_st.expand = float(val)
            try:
                cur_sb.update()
            except RuntimeError:
                pass

        def _on_finished(_sid=sid, _tgt=tgt):
            cur_st = self._states.get(_sid)
            if cur_st is None:
                return
            cur_st.anim = None
            cur_st.expand = _tgt
            cur_sb = cur_st.sb_ref()
            if cur_sb is not None:
                try:
                    cur_sb.update()
                except RuntimeError:
                    pass

        anim.valueChanged.connect(_on_value)
        anim.finished.connect(_on_finished)
        st.anim = anim
        anim.start(QVariantAnimation.DeleteWhenStopped)

    def _expand(self, sb: QScrollBar, st: _ScrollState) -> None:
        if st.collapse_timer is not None:
            try:
                st.collapse_timer.stop()
            except RuntimeError:
                pass
        self._animate_to(sb, st, 1.0, 130)

    def _schedule_collapse(self, sb: QScrollBar, st: _ScrollState,
                           delay_ms: int = 260) -> None:
        if sb.isSliderDown() or st.pressed or st.hovered:
            return
        if not motion.animations_enabled():
            self._animate_to(sb, st, 0.0, 0)
            return
        if st.collapse_timer is None:
            timer = QTimer(sb)
            timer.setSingleShot(True)
            sid = id(sb)

            def _do_collapse(_sid=sid):
                cur_st = self._states.get(_sid)
                if cur_st is None:
                    return
                cur_sb = cur_st.sb_ref()
                if cur_sb is None:
                    self._cleanup(_sid)
                    return
                try:
                    if cur_sb.isSliderDown() or cur_st.hovered or cur_st.pressed:
                        return
                except RuntimeError:
                    self._cleanup(_sid)
                    return
                self._animate_to(cur_sb, cur_st, 0.0, 180)

            timer.timeout.connect(_do_collapse)
            st.collapse_timer = timer
        st.collapse_timer.start(int(delay_ms))

    def _slider_rect(self, sb: QScrollBar) -> QRect:
        opt = QStyleOptionSlider()
        sb.initStyleOption(opt)
        style = sb.style()
        if style is not None:
            r = style.subControlRect(QStyle.CC_ScrollBar, opt, QStyle.SC_ScrollBarSlider, sb)
            if r.isValid() and r.width() > 0 and r.height() > 0:
                return r
        # 回退几何计算（确保样式返回空矩形时滑块依然位置准确且可命中）
        span = max(1, sb.maximum() - sb.minimum())
        page = max(1, sb.pageStep())
        total = span + page
        frac = (sb.value() - sb.minimum()) / float(span)
        if sb.orientation() == Qt.Vertical:
            avail = max(1, sb.height() - 4)
            length = max(36, min(avail, round(avail * page / float(total))))
            pos = 2 + round((avail - length) * frac)
            return QRect(0, pos, sb.width(), length)
        avail = max(1, sb.width() - 4)
        length = max(36, min(avail, round(avail * page / float(total))))
        pos = 2 + round((avail - length) * frac)
        return QRect(pos, 0, length, sb.height())

    def _event_pos(self, sb: QScrollBar, event):
        if hasattr(event, 'position'):
            return event.position().toPoint()
        if hasattr(event, 'pos'):
            return event.pos()
        return sb.mapFromGlobal(QCursor.pos())

    def eventFilter(self, obj, event):
        if not isinstance(obj, QScrollBar):
            return False
        etype = event.type()
        if etype not in (
            QEvent.Enter, QEvent.HoverEnter,
            QEvent.HoverMove, QEvent.MouseMove,
            QEvent.MouseButtonPress, QEvent.MouseButtonRelease,
            QEvent.Leave, QEvent.HoverLeave,
            QEvent.Wheel, QEvent.Hide, QEvent.Paint,
        ):
            return False

        if etype == QEvent.Hide:
            st = self._states.get(id(obj))
            if st is None:
                return False
            if st.collapse_timer is not None:
                try:
                    st.collapse_timer.stop()
                except RuntimeError:
                    pass
            if st.anim is not None:
                try:
                    st.anim.stop()
                except RuntimeError:
                    pass
                st.anim = None
            st.hovered = False
            st.handle_hovered = False
            st.pressed = False
            st.expand = 0.0
            return False

        st = self._state_for(obj)

        if etype == QEvent.Wheel:
            self._expand(obj, st)
            self._schedule_collapse(obj, st)
            return False

        if etype in (QEvent.Enter, QEvent.HoverEnter):
            st.hovered = True
            self._expand(obj, st)
            return False

        if etype in (QEvent.HoverMove, QEvent.MouseMove):
            pos = self._event_pos(obj, event)
            on_handle = self._slider_rect(obj).adjusted(-2, -2, 2, 2).contains(pos)
            changed = (on_handle != st.handle_hovered)
            st.handle_hovered = on_handle
            if not st.hovered:
                st.hovered = True
                self._expand(obj, st)
            elif changed:
                obj.update()
            return False

        if etype == QEvent.MouseButtonPress:
            st.pressed = True
            self._expand(obj, st)
            obj.update()
            return False

        if etype == QEvent.MouseButtonRelease:
            st.pressed = False
            if not obj.underMouse():
                st.hovered = False
                st.handle_hovered = False
                self._schedule_collapse(obj, st)
            obj.update()
            return False

        if etype in (QEvent.Leave, QEvent.HoverLeave):
            st.hovered = False
            st.handle_hovered = False
            self._schedule_collapse(obj, st)
            obj.update()
            return False

        if etype == QEvent.Paint:
            self._paint_scrollbar(obj, st)
            return True

        return False

    def _paint_scrollbar(self, sb: QScrollBar, st: _ScrollState) -> None:
        p = QPainter(sb)
        try:
            p.setRenderHint(QPainter.Antialiasing, True)
            if sb.maximum() <= sb.minimum():
                return
            w = float(sb.width())
            h = float(sb.height())
            if w <= 2.0 or h <= 2.0:
                return

            slider_rect = self._slider_rect(sb)
            th = self._theme
            if th is not None:
                dark = (getattr(th, 'mode', 'light') == 'dark')
                muted = QColor(getattr(th, 'MUTED', '#5E6D6A'))
                ink = QColor(getattr(th, 'INK', '#141C1B'))
                colors = getattr(th, 'c', {}) or {}
                track_hex = (
                    colors.get('SIDEBAR_HOVER') or colors.get('LINE2') or colors.get('PAPER3', '#2A3331')
                    if dark else colors.get('PAPER3', '#F2F5F4')
                )
                accent_hex = getattr(th, 'ACCENT_BRIGHT', '#0F6B6B') if dark else getattr(th, 'ACCENT', '#0F6B6B')
                accent = QColor(accent_hex)
            else:
                dark = False
                muted = QColor('#5E6D6A')
                ink = QColor('#141C1B')
                track_hex = '#F2F5F4'
                accent = QColor('#0F6B6B')

            pressed = bool(sb.isSliderDown() or st.pressed)
            t = 1.0 if pressed else max(0.0, min(1.0, float(st.expand)))

            idle_thick = 3.0
            p.setPen(Qt.NoPen)

            if sb.orientation() == Qt.Vertical:
                track_w = min(10.0, max(6.0, w - 2.0))
                tx = w - 2.0 - track_w
                if t > 0.01:
                    track_col = QColor(track_hex)
                    track_col.setAlpha(int(round(t * (165 if dark else 155))))
                    p.setBrush(track_col)
                    p.drawRoundedRect(QRectF(tx, 2.0, track_w, max(0.0, h - 4.0)),
                                      track_w / 2.0, track_w / 2.0)

                active_thick = min(8.0, max(6.0, track_w - 2.0))
                thick = idle_thick + (active_thick - idle_thick) * t
                idle_x = w - 3.0 - idle_thick
                active_x = tx + (track_w - active_thick) / 2.0
                thumb_x = idle_x + (active_x - idle_x) * t

                sy = max(2.0, float(slider_rect.top()) + 2.0)
                ey = min(h - 2.0, float(slider_rect.bottom()) - 1.0)
                sh = max(20.0, ey - sy)
                if sy + sh > h - 2.0:
                    sy = max(2.0, h - 2.0 - sh)
                sh = min(sh, max(2.0, h - 4.0))
                thumb_rect = QRectF(thumb_x, sy, thick, sh)
                radius = thick / 2.0
            else:
                track_h = min(10.0, max(6.0, h - 2.0))
                ty = h - 2.0 - track_h
                if t > 0.01:
                    track_col = QColor(track_hex)
                    track_col.setAlpha(int(round(t * (165 if dark else 155))))
                    p.setBrush(track_col)
                    p.drawRoundedRect(QRectF(2.0, ty, max(0.0, w - 4.0), track_h),
                                      track_h / 2.0, track_h / 2.0)

                active_thick = min(8.0, max(6.0, track_h - 2.0))
                thick = idle_thick + (active_thick - idle_thick) * t
                idle_y = h - 3.0 - idle_thick
                active_y = ty + (track_h - active_thick) / 2.0
                thumb_y = idle_y + (active_y - idle_y) * t

                sx = max(2.0, float(slider_rect.left()) + 2.0)
                ex = min(w - 2.0, float(slider_rect.right()) - 1.0)
                sw = max(20.0, ex - sx)
                if sx + sw > w - 2.0:
                    sx = max(2.0, w - 2.0 - sw)
                sw = min(sw, max(2.0, w - 4.0))
                thumb_rect = QRectF(sx, thumb_y, sw, thick)
                radius = thick / 2.0

            if pressed:
                thumb_col = QColor(accent)
                thumb_col.setAlpha(235)
            elif st.handle_hovered:
                thumb_col = _blend_color(muted, ink, 0.35, 220)
            else:
                thumb_col = QColor(muted)
                thumb_col.setAlpha(int(round((125 if dark else 110) + 65.0 * t)))

            p.setBrush(thumb_col)
            p.drawRoundedRect(thumb_rect, radius, radius)
        finally:
            p.end()


def install_fluent_scrollbars(app: QApplication, theme=None) -> FluentScrollBarFilter:
    """在 QApplication 上安装全局单例 FluentScrollBarFilter 并同步当前主题。"""
    existing = getattr(app, '_qy_fluent_scrollbar_filter', None)
    if existing is not None:
        existing.set_theme(theme)
        return existing
    flt = FluentScrollBarFilter(theme=theme, parent=app)
    app._qy_fluent_scrollbar_filter = flt
    app.installEventFilter(flt)
    return flt
