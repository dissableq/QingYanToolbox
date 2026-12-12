# -*- coding: utf-8 -*-
"""Porcelain & Ink Atelier theme system for QingYanToolbox v5."""
from __future__ import annotations

ACCENT_PRESETS = (
    ('青黛', '#0F6B6B'),
    ('天青', '#1D6391'),
    ('松烟', '#2E5E4E'),
    ('靛蓝', '#2B4C8C'),
    ('朱砂', '#B5483A'),
    ('赭石', '#9A5B25'),
    ('玄墨', '#2C3738'),
)

LIGHT = {
    'INK': '#141C1B',
    'PAPER': '#FFFFFF',
    'PAPER2': '#F4F6F5',
    'PAPER3': '#F2F5F4',
    'SIDEBAR': '#ECF0EE',
    'SIDEBAR_HOVER': '#E1E8E5',
    'LINE': '#E2E8E5',
    'LINE2': '#CAD4CF',
    'MUTED': '#5E6D6A',
    'FAILC': '#B91C1C',
    'OKC': '#15803D',
    'WARNC': '#B45309',
    'SEL': '#E4F2F0',
    'HOVER': '#EFF3F1',
    'TIPBG': '#141C1B',
    'TIPFG': '#FFFFFF',
    'INPUT_BG': '#FFFFFF',
    'INPUT_FOCUS': '#FFFFFF',
}

DARK = {
    'INK': '#E8F0EE',
    'PAPER': '#151D1D',
    'PAPER2': '#0E1313',
    'PAPER3': '#121A1A',
    'SIDEBAR': '#111818',
    'SIDEBAR_HOVER': '#1B2525',
    'LINE': '#243130',
    'LINE2': '#344745',
    'MUTED': '#879C98',
    'FAILC': '#F87171',
    'OKC': '#34D399',
    'WARNC': '#FBBF24',
    'SEL': '#173232',
    'HOVER': '#1B2525',
    'TIPBG': '#090D0D',
    'TIPFG': '#E8F0EE',
    'INPUT_BG': '#121A1A',
    'INPUT_FOCUS': '#151D1D',
}


def _mix(c1: str, c2: str, t: float) -> str:
    """Linear RGB blend: t=0 -> c1, t=1 -> c2."""
    a = tuple(int(c1[i:i + 2], 16) for i in (1, 3, 5))
    b = tuple(int(c2[i:i + 2], 16) for i in (1, 3, 5))
    m = tuple(round(a[i] + (b[i] - a[i]) * t) for i in range(3))
    return '#%02X%02X%02X' % m


class Theme:
    """Active theme tokens; rebuilt cleanly on light/dark/accent/scale change."""

    def __init__(self, mode: str = 'light', accent: str = '#0F6B6B',
                 font_scale: float = 1.0):
        self.mode = mode if mode in ('light', 'dark') else 'light'
        self.accent = accent if accent.startswith('#') and len(accent) == 7 else '#0F6B6B'
        self.font_scale = max(0.85, min(1.4, font_scale or 1.0))
        base = LIGHT if self.mode == 'light' else DARK
        self.c = dict(base)
        self.c['ACCENT'] = self.accent
        self.c['ACCENT_DARK'] = _mix(self.accent, '#000000', 0.22)
        if self.mode == 'dark':
            self.c['ACCENT_SOFT'] = _mix(self.accent, base['PAPER'], 0.78)
            self.c['ACCENT_BRIGHT'] = _mix(self.accent, '#FFFFFF', 0.42)
        else:
            self.c['ACCENT_SOFT'] = _mix(self.accent, base['PAPER'], 0.89)
            self.c['ACCENT_BRIGHT'] = self.accent

    def px(self, n: int) -> int:
        return round(n * self.font_scale)

    @property
    def INK(self):
        return self.c['INK']

    @property
    def MUTED(self):
        return self.c['MUTED']

    @property
    def ACCENT(self):
        return self.c['ACCENT']

    @property
    def FAILC(self):
        return self.c['FAILC']

    @property
    def OKC(self):
        return self.c['OKC']

    @property
    def WARNC(self):
        return self.c['WARNC']

    @property
    def ACCENT_BRIGHT(self):
        return self.c['ACCENT_BRIGHT']

    @property
    def ACCENT_SOFT(self):
        return self.c['ACCENT_SOFT']

    @property
    def PAPER(self):
        return self.c['PAPER']

    @property
    def PAPER2(self):
        return self.c['PAPER2']

    @property
    def LINE(self):
        return self.c['LINE']
