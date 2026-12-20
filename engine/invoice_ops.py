# -*- coding: utf-8 -*-
"""发票/回单离线字段提取、Excel 台账汇总与安全批量重命名（纯离线正则解析）。"""
from __future__ import annotations

import os
import re
from typing import Callable, List, Optional

from engine.core import FileResult
from engine.extra_ops import _style_header_row
from engine.office_ops import _uniq_path
from engine.safety import atomic_save

_RE_INVOICE_CODE = re.compile(r'发票代码[：:\s]*([0-9]{10,12})')
_RE_INVOICE_NO = re.compile(r'发票号码[：:\s]*([0-9]{8,20})')
_RE_DATE = re.compile(
    r'(?:开票日期[：:\s]*)?((?:20\d{2})\s*[年\-/]\s*(?:1[0-2]|0?[1-9])\s*[月\-/]\s*(?:3[01]|[12]\d|0?[1-9])\s*日?)'
)
_RE_AMOUNT = re.compile(
    r'(?:价税合计|合计金额|小写金额|金额合计)[^\d¥￥]{0,12}[¥￥]?\s*([0-9]{1,3}(?:,[0-9]{3})*(?:\.[0-9]{1,2})|[0-9]+(?:\.[0-9]{1,2}))'
)
_RE_SELLER = re.compile(r'(?:销售方|销方)[^\n]{0,6}?名称[：:\s]*([^\n]{2,40})')
_RE_BUYER = re.compile(r'(?:购买方|购方)[^\n]{0,6}?名称[：:\s]*([^\n]{2,40})')


def _normalize_date(raw: str) -> str:
    m = re.search(r'(20\d{2})\D+(1[0-2]|0?[1-9])\D+(3[01]|[12]\d|0?[1-9])', raw or '')
    if not m:
        return (raw or '').strip()
    return f'{int(m.group(1)):04d}-{int(m.group(2)):02d}-{int(m.group(3)):02d}'


def _clean_filename_part(s: str, fallback: str = '未知') -> str:
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f\s]+', '', (s or '').strip())
    return cleaned[:24] or fallback


def parse_invoice_fields(text: str) -> dict:
    """从 OCR 文本或 PDF 文本中离线提取常见中国增值税发票关键字段。"""
    src = (text or '').replace('：', ':')
    m_code = _RE_INVOICE_CODE.search(src)
    m_no = _RE_INVOICE_NO.search(src)
    m_date = _RE_DATE.search(src)
    m_amt = _RE_AMOUNT.search(src)
    m_seller = _RE_SELLER.search(src)
    m_buyer = _RE_BUYER.search(src)

    return {
        'invoice_code': m_code.group(1).strip() if m_code else '',
        'invoice_no': m_no.group(1).strip() if m_no else '',
        'date': _normalize_date(m_date.group(1)) if m_date else '',
        'amount': m_amt.group(1).replace(',', '').strip() if m_amt else '',
        'seller': m_seller.group(1).strip() if m_seller else '',
        'buyer': m_buyer.group(1).strip() if m_buyer else '',
    }


def batch_extract_invoices(
    files: List[str],
    out_dir: str,
    rename: bool = False,
    ocr_fn: Optional[Callable[[str], str]] = None,
) -> tuple[list[FileResult], str, list[dict]]:
    """批量提取发票字段输出 Excel 台账，可选按「日期_销售方_金额」安全重命名并附带撤销清单。"""
    import openpyxl

    def _default_extract(path: str) -> str:
        from engine.ai_ops import extract_file_text
        return extract_file_text(path, max_chars=8000, use_ocr=True)

    extractor = ocr_fn or _default_extract
    os.makedirs(out_dir, exist_ok=True)
    results: list[FileResult] = []
    ledger_rows: list[list] = []
    undo_actions: list[dict] = []

    for path in files:
        if not os.path.isfile(path):
            results.append(FileResult(path, 'skipped', '文件不存在'))
            continue
        try:
            text = extractor(path)
            fields = parse_invoice_fields(text)
            old_name = os.path.basename(path)
            new_name = old_name
            out_path = ''
            act_undo: list[dict] = []

            if rename and (fields['date'] or fields['amount'] or fields['seller']):
                ext = os.path.splitext(old_name)[1]
                d_part = _clean_filename_part(fields['date'], '无日期')
                s_part = _clean_filename_part(fields['seller'], '未知销方')
                a_part = _clean_filename_part(fields['amount'], '未知金额')
                candidate = os.path.join(os.path.dirname(os.path.abspath(path)), f'{d_part}_{s_part}_{a_part}{ext}')
                dst = _uniq_path(candidate) if os.path.normcase(candidate) != os.path.normcase(os.path.abspath(path)) else path
                if os.path.normcase(dst) != os.path.normcase(os.path.abspath(path)):
                    os.rename(path, dst)
                    act = {'src': path, 'dst': dst, 'kind': 'move'}
                    undo_actions.append(act)
                    act_undo.append(act)
                    new_name = os.path.basename(dst)
                    out_path = dst

            ledger_rows.append([
                old_name,
                new_name,
                fields['date'],
                fields['invoice_code'],
                fields['invoice_no'],
                fields['amount'],
                fields['seller'],
                fields['buyer'],
                out_path or path,
            ])
            results.append(FileResult(path, 'ok', f'金额 {fields["amount"] or "未识别"} / 日期 {fields["date"] or "未识别"}', out_path, undo=act_undo))
        except Exception as exc:
            results.append(FileResult(path, 'fail', str(exc)))

    xlsx_path = ''
    if ledger_rows:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = '发票台账汇总'
        headers = ['原文件名', '新文件名', '开票日期', '发票代码', '发票号码', '价税合计', '销售方', '购买方', '文件路径']
        ws.append(headers)
        for r in ledger_rows:
            ws.append(r)
        _style_header_row(ws, len(headers))
        xlsx_path = _uniq_path(os.path.join(out_dir, '发票_自动台账汇总.xlsx'))
        atomic_save(wb.save, xlsx_path)

    return results, xlsx_path, undo_actions
