# -*- coding: utf-8 -*-
"""PPT (.pptx/.pptm) 深度批量处理模块。"""
from __future__ import annotations

import os
import re
import shutil
import zipfile
from copy import deepcopy

from engine.core import FileResult
from engine.ops_modules.common import _drop_bak, _out, _uniq_out, _zip_ok
from engine.safety import atomic_save


def pptx_remove_images(path: str, options: dict) -> FileResult:
    from pptx import Presentation

    prs = Presentation(path)
    n = 0
    for slide in prs.slides:
        for shape in list(slide.shapes):
            try:
                if shape.shape_type == 13:  # PICTURE
                    shape._element.getparent().remove(shape._element)
                    n += 1
            except Exception:
                continue
    if n == 0:
        return FileResult(path, 'skipped', '无图片')
    out, undo = _out(path, options, '_noimg')
    atomic_save(prs.save, out)
    return FileResult(path, 'ok', f'删除图片 {n} 张', out, undo=undo)


def pptx_remove_notes(path: str, options: dict) -> FileResult:
    from pptx import Presentation

    prs = Presentation(path)
    n = 0
    for slide in prs.slides:
        if slide.has_notes_slide:
            slide.notes_slide.notes_text_frame.clear()
            n += 1
    if n == 0:
        return FileResult(path, 'skipped', '无备注')
    out, undo = _out(path, options, '_nonotes')
    atomic_save(prs.save, out)
    return FileResult(path, 'ok', f'清空 {n} 页备注', out, undo=undo)


def pptx_extract_notes(path: str, options: dict) -> FileResult:
    from pptx import Presentation

    prs = Presentation(path)
    lines = []
    pages = 0
    for i, slide in enumerate(prs.slides, 1):
        if slide.has_notes_slide:
            t = slide.notes_slide.notes_text_frame.text.strip()
            if t:
                lines.append(f'===== 第 {i} 页 =====\n{t}')
                pages += 1
    if pages == 0:
        return FileResult(path, 'skipped', '无备注')
    out_dir = options.get('out_dir') or os.path.dirname(path)
    os.makedirs(out_dir, exist_ok=True)
    base = os.path.splitext(os.path.basename(path))[0]
    out = _uniq_out(os.path.abspath(os.path.join(out_dir, base + '_备注.txt')))
    with open(out, 'w', encoding='utf-8') as fh:
        fh.write('\n\n'.join(lines))
    return FileResult(path, 'ok', f'提取 {pages} 页备注', out)


def pptx_remove_header_footer(path: str, options: dict) -> FileResult:
    from pptx import Presentation

    prs = Presentation(path)
    n = 0
    HF_IDX = (10, 11, 12)
    for slide in prs.slides:
        for shape in list(slide.shapes):
            try:
                if shape.is_placeholder and \
                        shape.placeholder_format.idx in HF_IDX:
                    shape._element.getparent().remove(shape._element)
                    n += 1
            except Exception:
                continue
    if n == 0:
        return FileResult(path, 'skipped', '未发现页眉页脚占位符')
    out, undo = _out(path, options, '_hf')
    atomic_save(prs.save, out)
    return FileResult(path, 'ok', f'清理 {n} 处', out, undo=undo)


def pptx_remove_macros(path: str, options: dict) -> FileResult:
    from engine.macro_cleanup import remove_macros
    return remove_macros(path, options, 'ppt')


def pptx_set_background(path: str, options: dict) -> FileResult:
    from pptx import Presentation
    from pptx.dml.color import RGBColor

    prs = Presentation(path)
    color = str(options.get('bg_color', '') or '').strip()
    remove = bool(options.get('bg_remove', False))
    if not remove and not re.match(r'^#?([0-9A-Fa-f]{6})$', color):
        return FileResult(path, 'skipped', '未填写背景色(#RRGGBB)')
    n = 0
    for slide in prs.slides:
        try:
            fill = slide.background.fill
            if remove:
                fill.background()
            else:
                m = re.match(r'^#?([0-9A-Fa-f]{6})$', color)
                rgb = RGBColor.from_string(m.group(1).upper())
                fill.solid()
                fill.fore_color.rgb = rgb
            n += 1
        except Exception:
            continue
    if n == 0:
        return FileResult(path, 'skipped', '背景未修改')
    out, undo = _out(path, options, '_bg')
    atomic_save(prs.save, out)
    detail = ('背景已重置 ' + str(n) + ' 页' if remove
              else '背景色 ' + color + ' x ' + str(n) + ' 页')
    return FileResult(path, 'ok', detail, out, undo=undo)


def _clone_slide(src_prs, src_slide, dst_prs):
    """XML 级克隆一页幻灯片到目标 prs。

    两个必须处理的点:
    1. 必须用【目标包自己的】slide_layout。直接传源包的 layout 会把源 layout
       part 挂进目标包, 与目标包同名 part 撞名, 产出带重复 zip 条目的非法包
       (PowerPoint 报"需要修复")。
    2. 只 deepcopy 形状 XML 会丢掉 r:embed/r:id 等关系引用, 图片/超链接/图表
       变成悬空引用。这里复制关系并把 rId 重映射到新页的关系表。
    """
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    from pptx.oxml.ns import qn

    # 同名 layout 优先按源 layout 在其母版中的序号取目标包的 layout
    layout = None
    try:
        idx = list(src_slide.slide_layout.slide_master.slide_layouts).index(
            src_slide.slide_layout)
        if idx < len(dst_prs.slide_layouts):
            layout = dst_prs.slide_layouts[idx]
    except Exception:
        layout = None
    if layout is None:
        n = len(dst_prs.slide_layouts)
        layout = dst_prs.slide_layouts[min(6, n - 1)] if n else None
    new_slide = dst_prs.slides.add_slide(layout)
    for shp in list(new_slide.shapes):
        shp._element.getparent().remove(shp._element)

    # 复制源页关系(排除 layout), 建立 旧rId -> 新rId 映射
    rid_map: dict = {}
    try:
        for rid, rel in src_slide.part.rels.items():
            if rel.reltype == RT.SLIDE_LAYOUT:
                continue
            try:
                if rel.is_external:
                    new_rid = new_slide.part.rels.get_or_add_ext_rel(
                        rel.reltype, rel.target_ref)
                else:
                    new_rid = new_slide.part.relate_to(rel.target_part, rel.reltype)
                rid_map[rid] = new_rid
            except Exception:
                continue
    except Exception:
        pass

    r_attrs = ('r:embed', 'r:id', 'r:link', 'r:pict', 'r:dm', 'r:lo',
               'r:qs', 'r:cs', 'r:href')
    for el in src_slide.shapes._spTree:
        tag = el.tag
        if tag.endswith('}sp') or tag.endswith('}pic') or \
                tag.endswith('}graphicFrame') or tag.endswith('}grpSp') or \
                tag.endswith('}cxnSp'):
            new_el = deepcopy(el)
            if rid_map:
                for e in new_el.iter():
                    for a in r_attrs:
                        try:
                            v = e.get(qn(a))
                        except Exception:
                            v = None
                        if v and v in rid_map:
                            e.set(qn(a), rid_map[v])
            new_slide.shapes._spTree.append(new_el)
    return new_slide


def pptx_split(path: str, options: dict) -> FileResult:
    from pptx import Presentation

    per = max(1, int(options.get('ppt_chunk', 1) or 1))
    prs = Presentation(path)
    total = len(prs.slides._sldIdLst)
    out_dir = options.get('out_dir') or os.path.dirname(path)
    os.makedirs(out_dir, exist_ok=True)
    base = os.path.splitext(os.path.basename(path))[0]
    slides = list(prs.slides)
    n = 0
    last = ''
    outputs = []
    for i in range(0, total, per):
        nprs = Presentation()
        nprs.slide_width = prs.slide_width
        nprs.slide_height = prs.slide_height
        for sl in slides[i:i + per]:
            _clone_slide(prs, sl, nprs)
        out = os.path.abspath(
            os.path.join(out_dir, f'{base}_part{n + 1:03d}.pptx'))
        out = _uniq_out(out)
        atomic_save(nprs.save, out)
        outputs.append(out)
        n += 1
        last = out
    if n == 0:
        return FileResult(path, 'skipped', '无幻灯片')
    return FileResult(path, 'ok', f'拆为 {n} 个文件(每份 {per} 页)', last, outputs=outputs)


def pptx_merge_files(paths: list, out_path: str) -> int:
    """按顺序合并 PPT, 返回总页数。"""
    from pptx import Presentation

    first = paths[0] if paths else None
    if not first:
        return 0
    wb = Presentation(first)
    for p in paths[1:]:
        try:
            src = Presentation(p)
        except Exception:
            continue
        for sl in src.slides:
            _clone_slide(src, sl, wb)
    atomic_save(wb.save, out_path)
    return len(wb.slides._sldIdLst)


def pptx_extract_slides(path: str, options: dict) -> FileResult:
    from pptx import Presentation

    prs = Presentation(path)
    total = len(prs.slides._sldIdLst)
    if total == 0:
        return FileResult(path, 'skipped', '没有幻灯片')
    try:
        a = max(1, int(options.get('page_from', 1) or 1))
        b = int(options.get('page_to', 0) or 0)
    except (TypeError, ValueError):
        return FileResult(path, 'fail', '页码必须是整数')
    b = total if b <= 0 else min(total, b)     # 0/留空 = 到末尾
    if a > b:
        # 否则切片为空, 会产出 0 页 pptx(PowerPoint 无法打开)却报 ok
        return FileResult(path, 'fail',
                          f'起始页 {a} 大于结束页 {b}(共 {total} 页)')
    out_dir = options.get('out_dir') or os.path.dirname(path)
    os.makedirs(out_dir, exist_ok=True)
    base = os.path.splitext(os.path.basename(path))[0]
    nprs = Presentation()
    nprs.slide_width = prs.slide_width
    nprs.slide_height = prs.slide_height
    for sl in list(prs.slides)[a - 1:b]:
        _clone_slide(prs, sl, nprs)
    out = os.path.abspath(os.path.join(out_dir, f'{base}_p{a}-{b}.pptx'))
    nprs.save(out)
    return FileResult(path, 'ok', f'提取第 {a}-{b} 页', out)


def pptx_extract_images(path: str, options: dict) -> FileResult:
    out_dir = options.get('out_dir') or (
        os.path.join(os.path.dirname(path),
                     os.path.splitext(os.path.basename(path))[0] + '_图片'))
    base = os.path.splitext(os.path.basename(path))[0]
    os.makedirs(out_dir, exist_ok=True)
    n = 0
    last = ''
    with zipfile.ZipFile(path) as zf:
        for item in zf.namelist():
            if re.match(r'ppt/media/', item):
                fn = base + '_' + os.path.basename(item)
                dst = _uniq_out(os.path.abspath(os.path.join(out_dir, fn)))
                with open(dst, 'wb') as fh:
                    fh.write(zf.read(item))
                n += 1
                last = dst
    if n == 0:
        return FileResult(path, 'skipped', '无图片')
    return FileResult(path, 'ok', f'提取 {n} 张图片', last)


def pptx_compress(path: str, options: dict) -> FileResult:
    if not _zip_ok(path):
        return FileResult(path, 'fail', '文件已损坏或不是有效的 pptx')
    so = os.path.getsize(path)      # 必须在覆盖前取
    out, undo = _out(path, options, '_c')
    tmp_out = out + '.tmpzip'
    try:
        with zipfile.ZipFile(path) as zin, \
                zipfile.ZipFile(tmp_out, 'w', zipfile.ZIP_DEFLATED,
                                compresslevel=9) as zout:
            for item in zin.namelist():
                zout.writestr(item, zin.read(item))
        shutil.move(tmp_out, out)
    except (zipfile.BadZipFile, OSError) as e:
        return FileResult(path, 'fail', '压缩失败: ' + str(e)[:100],
                          undo=_drop_bak(undo))
    finally:
        if os.path.exists(tmp_out):
            try:
                os.remove(tmp_out)
            except OSError:
                pass
    sn = os.path.getsize(out)
    pct = (so - sn) / so * 100 if so else 0
    return FileResult(path, 'ok',
                      f'{so} → {sn} 字节({"减少" if pct >= 0 else "增加"} '
                      f'{abs(pct):.1f}%)', out, undo=undo)


def pptx_meta(path: str, options: dict) -> FileResult:
    from pptx import Presentation

    prs = Presentation(path)
    p = prs.core_properties
    mode = options.get('meta_mode', '清空')
    if mode == '清空':
        p.author = p.last_modified_by = ''
        p.title = p.subject = p.keywords = p.comments = ''
        detail = '元数据已清空'
    else:
        if options.get('meta_author'):
            p.author = p.last_modified_by = options['meta_author']
        if options.get('meta_title'):
            p.title = options['meta_title']
        detail = '元数据已修改(作者=' + str(p.author) + ')'
    out, undo = _out(path, options, '_meta')
    atomic_save(prs.save, out)
    return FileResult(path, 'ok', detail, out, undo=undo)
