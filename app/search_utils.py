# -*- coding: utf-8 -*-
"""Zero-dependency Chinese Pinyin initials, multi-token, and synonym matcher."""
from __future__ import annotations

from functools import lru_cache
from itertools import product

# Standard GB2312 Level-1 Pinyin initial boundaries (3,755 common Hanzi)
_GBK_BOUNDARIES = (
    (0xB0A1, 'a'), (0xB0C5, 'b'), (0xB2C1, 'c'), (0xB4EE, 'd'),
    (0xB6EA, 'e'), (0xB7A2, 'f'), (0xB8C1, 'g'), (0xB9FE, 'h'),
    (0xBBF7, 'j'), (0xBFA6, 'k'), (0xC0AC, 'l'), (0xC2E8, 'm'),
    (0xC4C3, 'n'), (0xC5B6, 'o'), (0xC5BE, 'p'), (0xC6DA, 'q'),
    (0xC8BB, 'r'), (0xC8F6, 's'), (0xCBFA, 't'), (0xCDDA, 'w'),
    (0xCEF4, 'x'), (0xD1B9, 'y'), (0xD4D1, 'z'),
)

# Polyphones and Level-2 characters common across QingYanToolbox UI/operations
_EXTRA_INITIALS = {
    '重': 'cz', '行': 'hx', '长': 'cz', '调': 'td', '藏': 'cz', '数': 's',
    '传': 'c', '解': 'j', '差': 'c', '单': 'd', '落': 'l', '空': 'k',
    '夹': 'j', '卷': 'j', '称': 'c', '脱': 't', '敏': 'm', '嵌': 'q',
    '帧': 'z', '抠': 'k', '拼': 'p', '删': 's', '隐': 'y', '档': 'd',
    '筛': 's', '滤': 'l', '裁': 'c', '旋': 'x', '翻': 'f', '骑': 'q',
    '缝': 'f', '章': 'z', '灰': 'h', '墨': 'm', '省': 's', '签': 'q',
    '录': 'l', '码': 'm', '格': 'g', '式': 's', '页': 'y', '眉': 'm',
    '脚': 'j', '印': 'y', '批': 'p', '注': 'z', '域': 'y', '宏': 'h',
    '链': 'l', '接': 'j', '表': 'b', '纵': 'z', '竖': 's', '横': 'h',
    '并': 'b', '拆': 'c', '模': 'm', '缩': 's', '压': 'y', '替': 't',
    '换': 'h', '查': 'c', '找': 'z', '擦': 'c', '除': 'c', '清': 'q',
    '理': 'l', '统': 't', '计': 'j', '提': 't', '取': 'q', '转': 'z',
}

_SYNONYM_GROUPS = (
    ('压缩', '变小', '瘦身', '减小体积', 'kb', '体积'),
    ('脱敏', '打码', '隐藏', '隐私', '遮挡', '马赛克'),
    ('合并', '拼接', '整合', '汇总', '长图'),
    ('拆分', '分割', '切分', '分解'),
    ('ocr', '识字', '扫描', '扫描件', '文字识别', '图片转文字'),
    ('深色', '暗黑', '夜间', '黑夜', 'dark'),
    ('浅色', '亮色', '白天', '明亮', 'light'),
    ('重命名', '改名', '命名', '批量改名'),
    ('去重', '重复', '清理重复'),
    ('转换', '转格式', '互转', '导出'),
    ('水印', '印章', '盖章', '骑缝章'),
    ('表格', 'excel', 'xlsx', 'csv', '工作表'),
    ('文档', 'word', 'docx'),
    ('幻灯片', 'ppt', 'pptx', '演示'),
    ('图片', '照片', '图像', 'png', 'jpg', 'jpeg'),
    ('目录', '文件夹', 'folder'),
    ('备份', '恢复', '撤销', '回退', '回收站'),
    ('美化', '排版', '样式', '格式优化'),
    ('流水线', '自动化', '多步', '串联'),
    ('ai', '智能', '大模型', '自然语言', 'ollama'),
)

_SYNONYM_MAP: dict[str, tuple[str, ...]] = {}
for _grp in _SYNONYM_GROUPS:
    _low = tuple(x.casefold() for x in _grp)
    for _term in _low:
        _existing = _SYNONYM_MAP.get(_term, ())
        _SYNONYM_MAP[_term] = tuple(dict.fromkeys(_existing + _low))


def gbk_pinyin_initial(ch: str) -> str:
    """Return lowercase pinyin initial letter(s) for a single character."""
    if not ch:
        return ''
    if ch in _EXTRA_INITIALS:
        return _EXTRA_INITIALS[ch]
    if 'a' <= ch.lower() <= 'z' or ch.isdigit():
        return ch.lower()
    try:
        raw = ch.encode('gbk')
    except UnicodeEncodeError:
        return ''
    if len(raw) != 2:
        return ''
    code = (raw[0] << 8) | raw[1]
    if code < 0xB0A1 or code > 0xD7F9:
        return ''
    for bound, letter in reversed(_GBK_BOUNDARIES):
        if code >= bound:
            return letter
    return ''


@lru_cache(maxsize=2048)
def pinyin_initials_variants(text: str) -> tuple[str, ...]:
    """Return compact pinyin-initial variants for text (bounded Cartesian combos for polyphones)."""
    char_opts: list[str] = []
    for ch in text:
        ini = gbk_pinyin_initial(ch)
        if not ini:
            continue
        uniq = ''.join(dict.fromkeys(ini))
        if uniq:
            char_opts.append(uniq)
    if not char_opts:
        return ('',)
    variants: list[str] = []
    seen: set[str] = set()
    # Cap combinations so long hint strings stay fast while covering multi-polyphone titles.
    for combo in product(*char_opts):
        cand = ''.join(combo)
        if cand not in seen:
            seen.add(cand)
            variants.append(cand)
            if len(variants) >= 24:
                break
    return tuple(variants)


def _expand_token(tok: str) -> tuple[str, ...]:
    """Expand a lowercase query token with curated synonyms (exact + substring fallback)."""
    if tok in _SYNONYM_MAP:
        return _SYNONYM_MAP[tok]
    if len(tok) >= 2:
        found: list[str] = [tok]
        for key, group in _SYNONYM_MAP.items():
            if len(key) >= 2 and (key in tok or tok in key):
                for term in group:
                    if term not in found:
                        found.append(term)
                if len(found) >= 32:
                    break
        if len(found) > 1:
            return tuple(found)
    return (tok,)


def score_match(query: str, title: str, category: str = '', hint: str = '') -> int:
    """Score how well query matches (title, category, hint). Returns 0 if no match.

    Supports multi-token whitespace queries, Chinese Pinyin initials, and synonyms.
    """
    q = (query or '').strip().casefold()
    if not q:
        return 1

    t_low = (title or '').casefold()
    c_low = (category or '').casefold()
    h_low = (hint or '').casefold()
    full_low = f'{t_low} {c_low} {h_low}'

    t_ini = pinyin_initials_variants(title or '')
    c_ini = pinyin_initials_variants(category or '')
    full_ini = pinyin_initials_variants(f'{title or ""} {category or ""} {hint or ""}')

    tokens = [tok for tok in q.split() if tok]
    if not tokens:
        return 1

    total = 0
    for tok in tokens:
        best = 0
        is_alnum = tok.isascii() and tok.isalnum()
        if tok == t_low:
            best = 120
        elif t_low.startswith(tok):
            best = 95
        elif tok in t_low:
            best = 75
        elif is_alnum and any(tok in v for v in t_ini):
            best = 62
        elif tok in c_low:
            best = 48
        elif is_alnum and any(tok in v for v in c_ini):
            best = 42
        elif tok in h_low:
            best = 36
        elif is_alnum and any(tok in v for v in full_ini):
            best = 32
        else:
            for syn in _expand_token(tok):
                if syn == tok:
                    continue
                if syn in t_low:
                    best = max(best, 52)
                elif syn in full_low:
                    best = max(best, 30)
        if best == 0:
            return 0
        total += best

    # Bonus for matching the full phrase verbatim in title
    if len(tokens) > 1 and q in t_low:
        total += 25
    return total
