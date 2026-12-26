# -*- coding: utf-8 -*-
"""Word (.docx/.docm) 深度批量处理模块。"""
from __future__ import annotations

import os
import re
import shutil
import zipfile

from engine.core import FileResult
from engine.ops_modules.common import _out, _uniq_out
from engine.safety import atomic_save, safe_xml_fromstring


def _word_xml_ops(path: str, transform, tag: str, options: dict,
                  settings_hook=None) -> FileResult:
    """解包 docx → 对 document.xml 应用 transform(字符串级) → 重打包。

    就地修改时通过 atomic_save 写入临时文件后再原子替换。
    settings_hook: 可选, 对 word/settings.xml 做同样处理(背景可见性等
    需要动 settings 的操作用)。
    """
    with zipfile.ZipFile(path) as zf:
        src = zf.read('word/document.xml').decode('utf-8')
        settings = zf.read('word/settings.xml').decode('utf-8') \
            if 'word/settings.xml' in zf.namelist() else None
    doc, n = transform(src)
    if n == 0:
        return FileResult(path, 'skipped', '无可处理内容')
    if settings_hook is not None and settings is not None:
        settings = settings_hook(settings)
    out, undo = _out(path, options, tag)

    def _save(tmp_out: str) -> None:
        with zipfile.ZipFile(path) as zin, \
                zipfile.ZipFile(tmp_out, 'w', zipfile.ZIP_DEFLATED,
                                compresslevel=6) as zout:
            for item in zin.namelist():
                if item == 'word/document.xml':
                    zout.writestr(item, doc.encode('utf-8'))
                elif item == 'word/settings.xml' and settings is not None:
                    zout.writestr(item, settings.encode('utf-8'))
                else:
                    zout.writestr(item, zin.read(item))

    atomic_save(_save, out)
    return FileResult(path, 'ok', f'处理 {n} 处', out, undo=undo)


def docx_remove_comments(path: str, options: dict) -> FileResult:
    from engine.comment_cleanup import remove_comments
    return remove_comments(path, options)


def docx_remove_links(path: str, options: dict) -> FileResult:
    def t(doc):
        import lxml.etree as ET
        W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
        root = safe_xml_fromstring(doc)
        links = list(root.iter(f'{W}hyperlink'))
        n = len(links)
        for el in links:
            parent = el.getparent()
            if parent is None:
                continue
            idx = list(parent).index(el)
            for child in list(el):
                parent.insert(idx, child)
                idx += 1
            parent.remove(el)
        return ET.tostring(root, encoding='unicode'), n
    return _word_xml_ops(path, t, '_nolink', options)


def docx_remove_fields(path: str, options: dict) -> FileResult:
    mode = options.get('field_mode', '删除')

    def t(doc):
        import lxml.etree as ET
        W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
        root = safe_xml_fromstring(doc)
        n = 0
        # 1) Simple fields: <w:fldSimple>
        for el in list(root.iter(f'{W}fldSimple')):
            parent = el.getparent()
            if parent is None:
                continue
            n += 1
            if mode == '删除':
                parent.remove(el)
            else:
                idx = list(parent).index(el)
                for child in list(el):
                    parent.insert(idx, child)
                    idx += 1
                parent.remove(el)
        # 2) Complex fields: walk each <w:p> tracking begin/separate/end nesting
        for para in root.iter(f'{W}p'):
            depth = 0
            in_result = []
            to_remove = []
            for child in list(para):
                if child.tag != f'{W}r':
                    if depth > 0 and mode == '删除':
                        to_remove.append(child)
                    continue
                fc = child.find(f'{W}fldChar')
                if fc is not None:
                    ftype = fc.get(f'{W}fldCharType', '')
                    if ftype == 'begin':
                        depth += 1
                        in_result.append(False)
                        n += 1
                        to_remove.append(child)
                    elif ftype == 'separate':
                        if in_result:
                            in_result[-1] = True
                        to_remove.append(child)
                    elif ftype == 'end':
                        to_remove.append(child)
                        if in_result:
                            in_result.pop()
                        depth = max(0, depth - 1)
                    continue
                if depth > 0:
                    has_instr = child.find(f'{W}instrText') is not None
                    if mode == '删除' or has_instr or (in_result and not in_result[-1]):
                        to_remove.append(child)
            for el in to_remove:
                if el.getparent() is para:
                    para.remove(el)
        return ET.tostring(root, encoding='unicode'), n
    return _word_xml_ops(path, t, '_nofld', options)


def docx_accept_revisions(path: str, options: dict) -> FileResult:
    """接受/拒绝修订 — 用 lxml 按元素处理。

    早期用正则改 XML: `[^>]*>` 会把自闭合标签的 `/` 吃进字符组, 从
    自闭合 <w:del/> 一直匹配到下一个成对 </w:del>, 把中间的正常段落
    整段删掉, 还会产生失配标签(Word 要求修复)。"删除回车"生成的
    段落属性修订正是自闭合形态, 真实修订文档极常见。
    """
    mode = options.get('rev_mode', '接受')

    def t(doc):
        import lxml.etree as ET
        W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
        root = safe_xml_fromstring(doc)
        ins_list = list(root.iter(f'{W}ins', f'{W}moveTo'))
        del_list = list(root.iter(f'{W}del', f'{W}moveFrom'))
        n = len(ins_list) + len(del_list)

        def _unwrap(el):
            parent = el.getparent()
            if parent is None:
                return
            idx = list(parent).index(el)
            for child in list(el):
                parent.insert(idx, child)
                idx += 1
            parent.remove(el)

        def _drop(el):
            parent = el.getparent()
            if parent is not None:
                parent.remove(el)

        if mode == '接受':
            # 删除内容随 w:del 子树移除; 插入内容解包保留
            for el in del_list:
                _drop(el)
            for el in ins_list:
                _unwrap(el)
        else:
            # 拒绝: 插入内容移除; 删除内容保留且 delText 必须转回 w:t
            for el in ins_list:
                _drop(el)
            for el in del_list:
                _unwrap(el)
            for dt in list(root.iter(f'{W}delText')):
                dt.tag = f'{W}t'
        # 修订前快照(pPrChange 等)无论接受/拒绝都应清除
        for tag in ('pPrChange', 'rPrChange', 'sectPrChange', 'tblPrChange',
                    'trPrChange', 'tcPrChange'):
            for el in list(root.iter(f'{W}{tag}')):
                _drop(el)
        out_xml = ET.tostring(root, encoding='unicode')
        return out_xml, n
    return _word_xml_ops(path, t, '_rev', options)


def docx_remove_macros(path: str, options: dict) -> FileResult:
    from engine.macro_cleanup import remove_macros
    return remove_macros(path, options, 'word')


def docx_remove_watermark(path: str, options: dict) -> FileResult:
    updates = {}
    with zipfile.ZipFile(path) as zin:
        for item in zin.namelist():
            if not re.match(r'word/header\d*\.xml', item):
                continue
            xml = zin.read(item).decode('utf-8', errors='replace')
            before = xml
            xml = re.sub(r'<v:shape\b[^>]*type="#_x0000_t136"[^>]*>.*?</v:shape>',
                         '', xml, flags=re.S)
            xml = re.sub(r'<v:shape\b[^>]*>[^<]*<v:textbox[^>]*>.*?'
                         r'PowerPlusWaterMark.*?</v:shape>', '', xml, flags=re.S)
            xml = re.sub(r'<w:pict\b[^>]*>(?:(?!</w:pict>).)*?'
                         r'(?:PowerPlusWaterMark|_x0000_t136)'
                         r'(?:(?!</w:pict>).)*?</w:pict>', '', xml, flags=re.S)
            if xml != before:
                updates[item] = xml.encode('utf-8')
    if not updates:
        return FileResult(path, 'skipped', '未在页眉发现水印形状')
    out, undo = _out(path, options, '_nowm')

    def _save(tmp_out: str) -> None:
        with zipfile.ZipFile(path) as zin, \
                zipfile.ZipFile(tmp_out, 'w', zipfile.ZIP_DEFLATED,
                                compresslevel=6) as zout:
            for item in zin.namelist():
                zout.writestr(item, updates.get(item, zin.read(item)))

    atomic_save(_save, out)
    return FileResult(path, 'ok', f'清理 {len(updates)} 个页眉水印', out, undo=undo)


def docx_remove_header_footer(path: str, options: dict) -> FileResult:
    # 先判后改: 没有页眉页脚内容的文档不该产出副本, 也不该报"已清空"
    has_content = False
    with zipfile.ZipFile(path) as zin:
        for item in zin.namelist():
            if not re.match(r'word/(header|footer)\d*\.xml', item):
                continue
            data = zin.read(item)
            if b'<w:t' in data or b'<w:drawing' in data \
                    or b'<w:pict' in data or b'<v:' in data:
                has_content = True
                break
    if not has_content:
        return FileResult(path, 'skipped', '未发现页眉页脚内容')
    out, undo = _out(path, options, '_hf')
    HDR = (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
           b'<w:hdr xmlns:w="http://schemas.openxmlformats.org/'
           b'wordprocessingml/2006/main"><w:p/></w:hdr>')
    FTR = (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
           b'<w:ftr xmlns:w="http://schemas.openxmlformats.org/'
           b'wordprocessingml/2006/main"><w:p/></w:ftr>')

    def _save(tmp_out: str) -> None:
        with zipfile.ZipFile(path) as zin, \
                zipfile.ZipFile(tmp_out, 'w', zipfile.ZIP_DEFLATED,
                                compresslevel=6) as zout:
            for item in zin.namelist():
                data = zin.read(item)
                if re.match(r'word/(header|footer)\d*\.xml', item):
                    data = HDR if 'header' in item else FTR
                zout.writestr(item, data)

    atomic_save(_save, out)
    return FileResult(path, 'ok', '页眉页脚已清空', out, undo=undo)


def docx_set_background(path: str, options: dict) -> FileResult:
    color = str(options.get('bg_color', '') or '').strip()
    remove = bool(options.get('bg_remove', False))

    def t(doc):
        doc2 = re.sub(r'<w:background\b[^>]*/>', '', doc, flags=re.S)
        doc2 = re.sub(r'<w:background\b[^>]*>.*?</w:background>', '', doc2,
                      flags=re.S)
        if remove:
            return doc2, 1
        m = re.match(r'^#?([0-9A-Fa-f]{6})$', color)
        if not m:
            return doc, 0
        hexv = m.group(1)
        bg = f'<w:background w:color="{hexv}"/>'
        doc2 = doc2.replace('<w:body>', bg + '<w:body>', 1)
        # OOXML 要求 settings.xml 里声明 displayBackgroundShape,
        # 否则 Word 不渲染背景(任务报 ok 用户却什么都看不到)
        return doc2, 1

    def settings_hook(settings_xml: str) -> str:
        if remove:
            return re.sub(r'<w:displayBackgroundShape\b[^>]*/>', '',
                          settings_xml)
        if '<w:displayBackgroundShape' not in settings_xml:
            m = re.search(r'(<w:settings\b[^>]*>)', settings_xml)
            if m:
                settings_xml = settings_xml.replace(
                    m.group(1), m.group(1) + '<w:displayBackgroundShape/>', 1)
        return settings_xml
    return _word_xml_ops(path, t, '_bg', options,
                         settings_hook=settings_hook)


def docx_extract_images(path: str, options: dict) -> FileResult:
    out_dir = options.get('out_dir') or (
        os.path.join(os.path.dirname(path),
                     os.path.splitext(os.path.basename(path))[0] + '_图片'))
    base = os.path.splitext(os.path.basename(path))[0]
    os.makedirs(out_dir, exist_ok=True)
    n = 0
    last = ''
    with zipfile.ZipFile(path) as zf:
        for item in zf.namelist():
            if re.match(r'word/media/', item):
                fn = base + '_' + os.path.basename(item)
                dst = _uniq_out(os.path.abspath(os.path.join(out_dir, fn)))
                with open(dst, 'wb') as fh:
                    fh.write(zf.read(item))
                n += 1
                last = dst
    if n == 0:
        return FileResult(path, 'skipped', '无图片')
    return FileResult(path, 'ok', f'提取 {n} 张图片', last)


def docx_set_content_style(path: str, options: dict) -> FileResult:
    import docx
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt, RGBColor

    d = docx.Document(path)
    font = options.get('style_font', '')
    size = options.get('style_size')
    color = str(options.get('style_color', '') or '').strip()
    align = options.get('style_align', '')
    line_spacing = options.get('style_line_spacing')
    n = 0
    amap = {'左': 'LEFT', '居中': 'CENTER', '右': 'RIGHT', '两端': 'JUSTIFY'}

    def _apply(p) -> None:
        nonlocal n
        if not p.text.strip():
            return
        for r in p.runs:
            if font:
                r.font.name = font
                # python-docx 的 font.name 只写 w:ascii/w:hAnsi, 汉字走
                # w:eastAsia 字体槽 —— 不设置它, 中文在 Word 里仍是原字体
                from docx.oxml.ns import qn
                rPr = r._element.get_or_add_rPr()
                rFonts = rPr.find(qn('w:rFonts'))
                if rFonts is None:
                    rFonts = rPr.makeelement(qn('w:rFonts'), {})
                    rPr.insert(0, rFonts)
                rFonts.set(qn('w:eastAsia'), font)
            if size:
                r.font.size = Pt(int(size))
            if color and re.match(r'^#?[0-9A-Fa-f]{6}$', color):
                r.font.color.rgb = RGBColor.from_string(
                    color.lstrip('#').upper())
        if align:
            attr = amap.get(align)
            if attr:
                p.alignment = getattr(WD_ALIGN_PARAGRAPH, attr)
        if line_spacing:
            p.paragraph_format.line_spacing = float(line_spacing)
        n += 1

    for p in d.paragraphs:
        _apply(p)
    for t in d.tables:
        for row in t.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    _apply(p)
    if n == 0:
        return FileResult(path, 'skipped', '无可样式化段落')
    out, undo = _out(path, options, '_style')
    atomic_save(d.save, out)
    return FileResult(path, 'ok', f'样式化 {n} 段', out, undo=undo)


def docx_set_page_style(path: str, options: dict) -> FileResult:
    import docx
    from docx.enum.section import WD_ORIENT

    d = docx.Document(path)
    margin = options.get('page_margin_cm')
    orientation = options.get('page_orientation', '')
    n = 0
    for sec in d.sections:
        if margin:
            from docx.shared import Cm
            for attr in ('left_margin', 'right_margin', 'top_margin',
                         'bottom_margin'):
                setattr(sec, attr, Cm(float(margin)))
        if orientation in ('横向', '纵向'):
            w, h = sec.page_width, sec.page_height
            if orientation == '横向':
                sec.orientation = WD_ORIENT.LANDSCAPE
                sec.page_width, sec.page_height = max(w, h), min(w, h)
            else:
                sec.orientation = WD_ORIENT.PORTRAIT
                sec.page_width, sec.page_height = min(w, h), max(w, h)
        n += 1
    out, undo = _out(path, options, '_page')
    atomic_save(d.save, out)
    return FileResult(path, 'ok', f'页面设置 {n} 节', out, undo=undo)


def docx_meta(path: str, options: dict) -> FileResult:
    import docx

    d = docx.Document(path)
    mode = options.get('meta_mode', '清空')
    cp = d.core_properties
    if mode == '清空':
        cp.author = cp.last_modified_by = ''
        cp.title = cp.subject = cp.keywords = cp.comments = cp.category = ''
        detail = '元数据已清空'
    else:
        if options.get('meta_author'):
            cp.author = options['meta_author']
            cp.last_modified_by = options['meta_author']
        if options.get('meta_title'):
            cp.title = options['meta_title']
        if options.get('meta_subject'):
            cp.subject = options['meta_subject']
        if options.get('meta_keywords'):
            cp.keywords = options['meta_keywords']
        detail = '元数据已修改(作者=' + str(cp.author) + ')'
    out, undo = _out(path, options, '_meta')
    atomic_save(d.save, out)
    return FileResult(path, 'ok', detail, out, undo=undo)


def docx_split_by_paragraphs(path: str, options: dict) -> FileResult:
    import docx
    from docx.oxml.ns import qn

    d = docx.Document(path)
    try:
        chunk = max(1, int(options.get('docx_chunk', 50) or 50))
    except (TypeError, ValueError):
        return FileResult(path, 'fail', '每份段数必须是整数')
    out_dir = options.get('out_dir') or os.path.dirname(path)
    os.makedirs(out_dir, exist_ok=True)
    body = d.element.body
    # sectPr 必须是 w:body 的最后一个子元素。body.append() 会追加到它之后,
    # 违反 ECMA-376, Word 打开会报"需要修复"。每个分份保存前都把 sectPr
    # 摘出来再 append 回去(见下面循环内)。
    blocks = [el for el in body
              if el.tag in (qn('w:p'), qn('w:tbl'))]
    total = len(blocks)
    if total == 0:
        return FileResult(path, 'skipped', '空文档')
    base = os.path.splitext(os.path.basename(path))[0]
    n_parts = 0
    last = ''
    outputs = []
    src_abs = os.path.abspath(path)
    for i in range(0, total, chunk):
        n_parts += 1
        part = os.path.abspath(
            _uniq_out(os.path.join(out_dir, f'{base}_part{n_parts:03d}.docx')))
        # 整份复制原文件再删掉本份之外的段落: deepcopy 元素到新文档不带
        # 关系/媒体部件, 含图片的文档分份后会引用不存在的 rId(红叉丢图)。
        # 复制法保证每个分份都是完整的独立包。
        shutil.copy2(src_abs, part)
        nd = docx.Document(part)
        nb = nd.element.body
        nsect = nb.find(qn('w:sectPr'))
        nblocks = [el for el in nb if el.tag in (qn('w:p'), qn('w:tbl'))]
        keep = set(id(el) for el in nblocks[i:i + chunk])
        for el in nblocks:
            if id(el) not in keep:
                nb.remove(el)
        # sectPr 永远保持在 body 末尾
        if nsect is not None:
            nb.remove(nsect)
            nb.append(nsect)
        atomic_save(nd.save, part)
        last = part
        outputs.append(part)
    detail = f'拆为 {n_parts} 份(每份 {chunk} 段)'
    return FileResult(path, 'ok', detail, last, outputs=outputs)
