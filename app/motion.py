# -*- coding: utf-8 -*-
"""青雁批量工具箱 v5.1 — 柔和动效与轻盈空间层次系统。

离屏测试环境（QT_QPA_PLATFORM=offscreen）自动瞬时落位，保证测试零延迟与确定性。
"""
from __future__ import annotations

import os

from PySide6.QtCore import QEasingCurve, QVariantAnimation
from PySide6.QtGui import QColor
from PySide6.QtWidgets import QGraphicsDropShadowEffect, QGraphicsOpacityEffect, QWidget


def animations_enabled() -> bool:
    return os.environ.get('QT_QPA_PLATFORM', '').lower() != 'offscreen'


def animate_fixed_width(widget: QWidget, target_width: int, duration: int = 210) -> None:
    """Smoothly animate a widget's fixedWidth (cancelled cleanly if re-triggered)."""
    if widget is None:
        return
    prev = getattr(widget, '_qy_width_anim', None)
    if prev is not None:
        try:
            prev.stop()
        except Exception:
            pass
    cur = widget.width()
    if not animations_enabled() or cur <= 0 or cur == target_width:
        widget.setFixedWidth(target_width)
        return
    anim = QVariantAnimation(widget)
    anim.setDuration(duration)
    anim.setStartValue(cur)
    anim.setEndValue(target_width)
    anim.setEasingCurve(QEasingCurve.OutCubic)
    anim.valueChanged.connect(lambda val: widget.setFixedWidth(int(val)))
    anim.finished.connect(lambda: widget.setFixedWidth(target_width))
    widget._qy_width_anim = anim
    anim.start(QVariantAnimation.DeleteWhenStopped)


def fade_in(widget: QWidget, duration: int = 165, start_opacity: float = 0.42) -> None:
    """Gentle page/dialog reveal; detaches opacity effect cleanly on finish."""
    if widget is None or not animations_enabled():
        return
    prev = getattr(widget, '_qy_fade_anim', None)
    if prev is not None:
        try:
            prev.stop()
        except Exception:
            pass
    effect = QGraphicsOpacityEffect(widget)
    effect.setOpacity(start_opacity)
    widget.setGraphicsEffect(effect)
    anim = QVariantAnimation(widget)
    anim.setDuration(duration)
    anim.setStartValue(float(start_opacity))
    anim.setEndValue(1.0)
    anim.setEasingCurve(QEasingCurve.OutCubic)
    anim.valueChanged.connect(lambda v: effect.setOpacity(float(v)))

    def _cleanup():
        if widget.graphicsEffect() is effect:
            widget.setGraphicsEffect(None)

    anim.finished.connect(_cleanup)
    widget._qy_fade_anim = anim
    anim.start(QVariantAnimation.DeleteWhenStopped)


def animate_progress(bar, target: int, duration: int = 180) -> None:
    """Smoothly interpolate QProgressBar value."""
    if bar is None:
        return
    tgt = max(bar.minimum(), min(bar.maximum(), int(target)))
    if not animations_enabled() or abs(bar.value() - tgt) <= 1:
        bar.setValue(tgt)
        return
    prev = getattr(bar, '_qy_prog_anim', None)
    if prev is not None:
        try:
            prev.stop()
        except Exception:
            pass
    anim = QVariantAnimation(bar)
    anim.setDuration(duration)
    anim.setStartValue(bar.value())
    anim.setEndValue(tgt)
    anim.setEasingCurve(QEasingCurve.OutCubic)
    anim.valueChanged.connect(lambda v: bar.setValue(int(v)))
    bar._qy_prog_anim = anim
    anim.start(QVariantAnimation.DeleteWhenStopped)


def apply_soft_shadow(widget: QWidget, dark: bool = False,
                      blur: int = 20, y_offset: int = 4) -> None:
    """Apply calm warm ambient elevation without muddy grey outlines."""
    if widget is None:
        return
    eff = widget.graphicsEffect()
    if not isinstance(eff, QGraphicsDropShadowEffect):
        eff = QGraphicsDropShadowEffect(widget)
        widget.setGraphicsEffect(eff)
    eff.setBlurRadius(blur)
    eff.setOffset(0, y_offset)
    eff.setColor(QColor(0, 0, 0, 68) if dark else QColor(16, 40, 38, 16))
