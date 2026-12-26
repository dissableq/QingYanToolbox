# -*- coding: utf-8 -*-
"""图片、文件目录批量处理与正则生成器模块。"""
from __future__ import annotations

import os
import re
import shutil
from datetime import datetime

from engine.core import FileResult
from engine.ops import default_trash_dir
from engine.ops_modules.common import _uniq_out


def image_erase(path: str, options: dict) -> FileResult:
    from PIL import Image, ImageDraw

    ext = os.path.splitext(path)[1].lower()
    IMG = {'.jpg', '.jpeg', '.png', '.bmp', '.webp', '.tif', '.tiff'}
    if ext not in IMG:
        return FileResult(path, 'skipped', '非支持图片')
    raw = str(options.get('erase_rect', '') or '').strip()
    try:
        x, y, w, h = (int(v.strip()) for v in raw.split(','))
    except Exception:
        return FileResult(path, 'fail', '擦除区域格式: x,y,宽,高(像素)')
    if w <= 0 or h <= 0:
        return FileResult(path, 'fail', '宽和高必须为正整数')
    mode = options.get('erase_mode', '纯色')
    im = Image.open(path)
    if x < 0 or y < 0 or x + w > im.width or y + h > im.height:
        return FileResult(path, 'fail',
                          f'区域超出图片范围(图片 {im.width}x{im.height})')
    region = im.crop((x, y, x + w, y + h))
    if mode == '马赛克':
        small = region.resize((max(1, w // 12), max(1, h // 12)),
                              Image.NEAREST)
        region = small.resize((w, h), Image.NEAREST)
        im.paste(region, (x, y))
    else:
        color = str(options.get('erase_color', '#FFFFFF') or '#FFFFFF')
        m = re.match(r'^#?([0-9A-Fa-f]{6})$', color)
        fill = (255, 255, 255)
        if m:
            hexv = m.group(1)
            fill = tuple(int(hexv[i:i + 2], 16) for i in (0, 2, 4))
        d = ImageDraw.Draw(im)
        # 灰度/调色板图只接受标量或单元素元组填充, 直接给 RGB 会 TypeError
        if im.mode in ('L', '1'):
            fill = int(round(0.299 * fill[0] + 0.587 * fill[1]
                             + 0.114 * fill[2]))
        elif im.mode == 'LA':
            # 灰度+透明 PNG: 必须是 (灰度, 透明度) 二元组, 给 RGB 元组直接崩
            fill = (int(round(0.299 * fill[0] + 0.587 * fill[1]
                              + 0.114 * fill[2])), 255)
        elif im.mode == 'RGBA':
            fill = tuple(fill) + (255,)
        elif im.mode == 'CMYK':
            fill = tuple(fill) + (0,)
        d.rectangle((x, y, x + w - 1, y + h - 1), fill=fill)
    out_dir = options.get('out_dir') or os.path.dirname(path)
    os.makedirs(out_dir, exist_ok=True)
    base = os.path.splitext(os.path.basename(path))[0]
    # 保持原格式: 早期恒存 PNG, 照片批处理后被批量改成 .png 且 EXIF 全丢
    # (竖拍照片 Orientation=6 一丢, 打开就是横的)。
    out = _uniq_out(os.path.abspath(
        os.path.join(out_dir, base + '_erase' + ext)))
    save_kw = {}
    exif = None
    try:
        exif = im.info.get('exif')
    except Exception:
        exif = None
    if ext in ('.jpg', '.jpeg'):
        if im.mode not in ('RGB', 'L'):
            im = im.convert('RGB')
        save_kw['quality'] = 95
        if exif:
            save_kw['exif'] = exif
    elif ext in ('.tif', '.tiff', '.webp'):
        if exif:
            save_kw['exif'] = exif
    im.save(out, **save_kw)
    return FileResult(path, 'ok', f'擦除 ({x},{y},{w},{h})', out)


def image_merge_files(paths: list, out_path: str, fmt: str = '长图'):
    """多图合并: 长图(纵向拼接) 或 PDF(多页)。返回输出路径。"""
    from PIL import Image, ImageOps

    imgs = []
    for p in paths:
        try:
            im = Image.open(p)
            try:
                im = ImageOps.exif_transpose(im)
            except Exception:
                pass
            if fmt == 'PDF' and im.mode != 'RGB':
                bg = Image.new('RGB', im.size, (255, 255, 255))
                if im.mode == 'RGBA':
                    bg.paste(im, mask=im.split()[3])
                else:
                    bg.paste(im)
                im = bg
            imgs.append(im)
        except Exception:
            continue
    if not imgs:
        return ''
    if fmt == 'PDF':
        first, rest = imgs[0], imgs[1:]
        first.save(out_path, 'PDF', save_all=True, append_images=rest,
                   resolution=100)
        return out_path
    # 长图
    W = max(im.width for im in imgs)
    total_h = sum(round(im.height * W / im.width) for im in imgs)
    canvas = Image.new('RGB', (W, total_h), (255, 255, 255))
    y = 0
    for im in imgs:
        nh = round(im.height * W / im.width)
        r = im.resize((W, nh))
        # 有 alpha 的图必须带 mask 粘: 直接 paste 会丢掉透明度, 全透明像素
        # 按原始 RGB(通常是 0,0,0) 贴上去, 结果下半张图变成纯黑。
        if r.mode in ('RGBA', 'LA'):
            r = r.convert('RGBA')
            canvas.paste(r, (0, y), r.split()[-1])
        else:
            canvas.paste(r.convert('RGB'), (0, y))
        y += nh
    canvas.save(out_path, 'PNG')
    return out_path


def files_merge_folders(paths: list, options: dict):
    """把多个源文件夹的内容合并到目标文件夹。

    返回 (移动文件数, 目标目录, 失败列表[(源文件, 原因)])。单个文件被占用时
    早期会直接抛 PermissionError 中断: 已搬的停在目标、未搬的留在源, 用户看到
    fail 但两边各一半, 重跑还会多出时间戳副本。
    """
    target = str(options.get('merge_target', '') or '')
    if not target:
        return 0, '', []
    target = os.path.abspath(target)
    # 目标若位于某个源目录内部, os.walk 会边走边把内容搬进自己的子目录
    for src in paths:
        if not os.path.isdir(src):
            continue
        src_abs = os.path.abspath(src)
        if src_abs == target:
            continue
        try:
            rel = os.path.relpath(target, src_abs)
        except ValueError:
            # Windows 跨盘符路径不可能嵌套
            continue
        if rel != os.curdir and not rel.startswith('..' + os.sep) \
                and rel != '..' and not os.path.isabs(rel):
            raise ValueError('汇总目标目录不能位于源文件夹内部: ' + target)
    os.makedirs(target, exist_ok=True)
    n = 0
    fails = []
    for src in paths:
        if not os.path.isdir(src):
            continue
        src = os.path.abspath(src)
        if src == target:
            continue
        for dp, _dns, fns in os.walk(src):
            for fn in fns:
                fp = os.path.join(dp, fn)
                rel = os.path.relpath(fp, src)
                dst_dir = os.path.join(target, os.path.dirname(rel)) \
                    if options.get('keep_parent') else target
                os.makedirs(dst_dir, exist_ok=True)
                f = os.path.join(dst_dir, fn if not options.get('keep_parent')
                                 else os.path.basename(os.path.dirname(fp))
                                 + '_' + fn)
                f = os.path.abspath(f)
                if os.path.abspath(fp) == f:
                    continue
                if os.path.exists(f):
                    b, e = os.path.splitext(fn)
                    f = os.path.join(dst_dir,
                                     b + '_' + datetime.now().strftime('%H%M%S%f')
                                     + e)
                try:
                    shutil.move(fp, f)
                    n += 1
                except OSError as e:
                    # 被 Word 占用的文件: shutil.move 可能已复制到目标却删不掉源,
                    # 不清理就没重跑一次多一份副本。单个失败不该中断整批。
                    if os.path.exists(f) and os.path.exists(fp):
                        try:
                            os.remove(f)
                        except OSError:
                            pass
                    fails.append((fp, str(e)[:120]))
    return n, target, fails


def files_delete_folder(path: str, options: dict) -> FileResult:
    """把整个文件夹移入回收备份区。

    早期直接 shutil.move(跨盘=先 copytree 再 rmtree): 源目录里只要有只读文件,
    rmtree 就会在删掉一部分之后抛 PermissionError —— 用户看到 "fail", 源目录
    已经少了几个文件, 而清单还没写, 界面无法恢复。现在改为:
      1) 同盘直接原子改名(零风险);
      2) 跨盘先完整复制到回收区并落清单, 再尽力逐个删除, 剩下删不掉的
         明确列出来而不是让用户以为整个操作失败了。
    """
    if not path or not os.path.isdir(path):
        return FileResult(path, 'fail', '文件夹不存在或不是目录')
    trash = options.get('trash_dir') or default_trash_dir()
    trash = os.path.abspath(trash)
    if os.path.abspath(path) == trash:
        return FileResult(path, 'fail', '不能把回收备份区本身移入回收备份区')
    os.makedirs(trash, exist_ok=True)
    stamp = datetime.now().strftime('%Y%m%d_%H%M%S_%f')
    name = os.path.basename(path.rstrip('\\/')) or 'folder'
    dst = os.path.join(trash, stamp + '_' + name)
    if os.path.abspath(dst) == os.path.abspath(path):
        return FileResult(path, 'fail', '源与目标相同, 已中止')
    from engine.store import TrashManifest
    undo = [{'src': path, 'dst': dst}]

    renamed = False
    try:
        os.rename(path, dst)
        renamed = True
    except OSError:
        renamed = False
    if renamed:
        TrashManifest().record(os.path.basename(dst), path)
        return FileResult(path, 'ok', '文件夹已移入回收备份区(可恢复)', dst,
                          undo=undo)

    # 跨盘/被占用: 先保证回收区有完整副本, 副本成功即落清单, 之后才动源
    try:
        shutil.copytree(path, dst, symlinks=True)
    except Exception as e:
        return FileResult(path, 'fail', '复制到回收备份区失败, 源未改动: '
                          + str(e)[:120])
    TrashManifest().record(os.path.basename(dst), path)

    left = []
    for dp, dns, fns in os.walk(path, topdown=False):
        for fn in fns:
            fp = os.path.join(dp, fn)
            try:
                os.remove(fp)
            except OSError:
                try:
                    os.chmod(fp, 0o666)  # 只读属性会挡住删除
                    os.remove(fp)
                except OSError:
                    left.append(fp)
        for dn in dns:
            try:
                os.rmdir(os.path.join(dp, dn))
            except OSError:
                pass
    try:
        os.rmdir(path)
    except OSError:
        left.append(path)
    if left:
        return FileResult(
            path, 'ok',
            f'已备份到回收区, 但 {len(left)} 项删不掉(可能被占用), 可手动删除',
            dst, undo=undo)
    return FileResult(path, 'ok', '文件夹已移入回收备份区(可恢复)', dst,
                      undo=undo)


def files_create_from_excel(rows: list, base_dir: str) -> int:
    """按 Excel 路径清单批量创建文件/文件夹。

    rows: [{"path": ..., "type": "文件|文件夹"}]

    中途命中越界路径会抛错: 早期前面几行已经落盘且不回滚, 用户看到 fail
    却发现桌面上多了半批文件。现在记录已创建项, 出错时按创建的逆序清理。
    """
    made = 0
    created = []   # [(路径, 是否原本就存在)] —— 只回滚本次真正新建的
    root = os.path.abspath(base_dir)
    try:
        for r in rows:
            p = str(r.get('path', '') or '').strip()
            if not p:
                continue
            t = str(r.get('type', '') or '').strip()
            p = os.path.abspath(p if os.path.isabs(p)
                                else os.path.join(root, p))
            # Excel 清单是外部输入, '..' 会写到 base_dir 之外, 必须拦在根目录内
            try:
                inside = os.path.commonpath([root, p]) == root
            except ValueError:
                inside = False
            if not inside:
                raise ValueError('路径越界(超出清单根目录): ' + str(r.get('path')))
            if t == '文件夹':
                existed = os.path.isdir(p)
                os.makedirs(p, exist_ok=True)
                if not existed:
                    created.append((p, True))
                made += 1
            else:
                parent = os.path.dirname(p) or '.'
                p_existed = os.path.dirname(p) and os.path.isdir(parent)
                os.makedirs(parent, exist_ok=True)
                if not p_existed:
                    created.append((parent, True))
                if not os.path.exists(p):
                    open(p, 'w', encoding='utf-8').close()
                    created.append((p, False))
                made += 1
    except Exception:
        for p, is_dir in reversed(created):
            try:
                if is_dir and os.path.isdir(p):
                    os.rmdir(p)      # 只删空目录, 用户原有内容不受影响
                elif not is_dir and os.path.exists(p):
                    os.remove(p)
            except OSError:
                pass
        raise
    return made


def files_copy_by_excel(rows: list, options: dict):
    """按 Excel 路径清单批量复制: [{"path":源, "target":目标}]

    返回 (成功数, 失败列表[(源, 原因)]) — GUI 按二元组解包, 早期只
    return int 会让该功能 100% 抛 TypeError, 而复制实际已执行。
    目标已存在时不覆盖: 用户手头的同名文件可能正被编辑, 静默覆盖等于
    丢数据。改名加 (1) 保存。
    """
    n = 0
    fails = []
    for r in rows:
        src = str(r.get('path', '') or '').strip()
        tgt = str(r.get('target', '') or '').strip()
        if not src or not tgt:
            continue
        if not os.path.exists(src):
            fails.append((src, '源文件不存在'))
            continue
        try:
            if os.path.exists(tgt):
                b, e = os.path.splitext(tgt)
                k = 1
                while os.path.exists(f'{b}({k}){e}'):
                    k += 1
                tgt = f'{b}({k}){e}'
            if os.path.isdir(src):
                shutil.copytree(src, tgt, dirs_exist_ok=True)
            else:
                os.makedirs(os.path.dirname(tgt) or '.', exist_ok=True)
                shutil.copy2(src, tgt)
            n += 1
        except OSError as e:
            fails.append((src, str(e)))
    return n, fails


def regexp_builder(kind: str, text: str, count: int, position: str,
                   position_ref: str) -> str:
    """按结构化条件生成正则(简化版可视化生成器)。

    kind: 单个任意文本/单个数字/单个汉字/单个英文字母/单个标点/邮箱/手机号/
          身份证/网址/日期/整数
    count: 重复次数描述 (0=任意次, n=恰好n次, -1=n次以上)
    position_ref: 某个文本的左边/右边/之间
    """
    kind_map = {
        '单个任意文本': '.', '单个数字': r'\d', '单个汉字': '[一-鿿]',
        '单个英文字母': '[A-Za-z]', '单个空白': r'\s',
        '单个标点符号': r'[^\w\s]', '中国大陆手机号': r'1[3-9]\d{9}',
        '邮箱': r'[\w.+-]+@[\w-]+\.[\w.]+',
        '中国大陆18位身份证号': r'\d{17}[\dXx]',
        '网址': r'https?://[^\s]+', '日期': r'\d{4}-\d{1,2}-\d{1,2}',
        '整数': r'-?\d+',
    }
    body = kind_map.get(kind)
    # 只有"单个X"这一族才接受重复次数。早期用 len(body) > 2 判断复合模式,
    # 把 [一-鿿]、[A-Za-z]、[^\w\s] 这些字符类全误判成复合模式, 勾了
    # "重复 5 次"却输出 [一-鿿] 而不是 [一-鿿]{5}。
    SINGLE_KINDS = {'单个任意文本', '单个数字', '单个汉字', '单个英文字母',
                    '单个空白', '单个标点符号'}
    if body is None:
        body = re.escape(text or '')
        composite = False
    else:
        composite = kind not in SINGLE_KINDS
    if composite:
        core = body
    else:
        if count == 0:
            core = body + '*'
        elif count == -1:
            core = body + '+'
        elif count == 1:
            core = body
        else:
            core = body + '{' + str(count) + '}'
    if position == '某个文本的左边位置' and position_ref:
        return re.escape(position_ref) + core
    if position == '某个文本的右边位置' and position_ref:
        return core + re.escape(position_ref)
    return core


def load_excel_rows(excel_file: str):
    """读取清单 Excel 首张表为字典列表（首行为表头）。文件不存在返回 None。"""
    import openpyxl

    f = str(excel_file or '').strip()
    if not f or not os.path.exists(f):
        return None
    wb = openpyxl.load_workbook(f, read_only=True, data_only=True)
    try:
        ws = wb.active
        rows = []
        headers = []
        for i, r in enumerate(ws.iter_rows(values_only=True)):
            vals = ['' if v is None else str(v).strip() for v in r]
            if i == 0:
                headers = vals
                continue
            if any(vals):
                rows.append({
                    headers[j] if j < len(headers) else f'col{j}': v
                    for j, v in enumerate(vals)
                })
        return rows
    finally:
        wb.close()


def files_pack_zip(path: str, options: dict) -> FileResult:
    """打包为 zip（多选时合并为一个压缩包，防自嵌套、防同名覆盖）。"""
    import zipfile

    paths = [p for p in (options.get('_src_paths') or [path]) if p and os.path.exists(p)]
    if not paths:
        return FileResult(path, 'skipped', '没有可打包的内容')
    out_dir = options.get('out_dir') or os.path.dirname(os.path.abspath(paths[0]))
    os.makedirs(out_dir, exist_ok=True)
    if len(paths) == 1:
        name = os.path.basename(paths[0].rstrip('\\/')) or '打包'
    else:
        name = '打包_' + datetime.now().strftime('%Y%m%d_%H%M%S')
    zip_path = os.path.abspath(os.path.join(out_dir, name + '.zip'))
    if any(os.path.abspath(p) == zip_path for p in paths):
        zip_path = os.path.abspath(os.path.join(out_dir, name + '_打包.zip'))
    zip_path = _uniq_out(zip_path)
    try:
        with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zf:
            for p in paths:
                if os.path.isfile(p):
                    zf.write(p, os.path.basename(p))
                else:
                    base = os.path.basename(p.rstrip('\\/'))
                    for dp, _dns, fns in os.walk(p):
                        for fn in fns:
                            fp = os.path.join(dp, fn)
                            if os.path.abspath(fp) == zip_path:
                                continue
                            zf.write(fp, os.path.join(base, os.path.relpath(fp, p)))
    except Exception as exc:
        try:
            if os.path.exists(zip_path):
                os.remove(zip_path)
        except OSError:
            pass
        return FileResult(path, 'fail', f'打包失败: {exc}')
    return FileResult(path, 'ok', f'已打包 {len(paths)} 项 → {zip_path}', zip_path)


def files_merge_folders_op(path: str, options: dict) -> FileResult:
    """多源目录合并统一 FileResult 封装。"""
    tgt = str(options.get('merge_target', '') or '').strip()
    if not tgt:
        return FileResult(path, 'fail', '未填写汇总目标目录')
    srcs = [s for s in (options.get('_src_paths') or [path]) if os.path.isdir(s)]
    if not srcs:
        return FileResult(path, 'skipped', '所选项不是文件夹')
    n, dst, fails = files_merge_folders(srcs, {'merge_target': tgt, 'keep_parent': False})
    detail = f'合并 {len(srcs)} 个源文件夹, {n} 个文件 → {dst}'
    if fails:
        detail += f'; {len(fails)} 个失败: ' + fails[0][1][:60]
    return FileResult(path, 'ok' if not fails else 'fail', detail, dst)


def files_copy_by_excel_op(path: str, options: dict) -> FileResult:
    """Excel 清单批量复制统一 FileResult 封装。"""
    rows = load_excel_rows(options.get('excel_file', ''))
    if rows is None:
        return FileResult(path, 'fail', '请选择清单 Excel(列: path | target)')
    n, fails = files_copy_by_excel(rows, options)
    detail = f'复制 {n} 项' + (f', 失败 {len(fails)}' if fails else '')
    return FileResult(path, 'ok' if not fails else 'fail', detail, options.get('out_dir') or '')


def files_create_by_excel_op(path: str, options: dict) -> FileResult:
    """Excel 批量创建文件/文件夹统一 FileResult 封装。"""
    rows = load_excel_rows(options.get('excel_file', ''))
    if rows is None:
        return FileResult(path, 'fail', '请选择清单 Excel(列: path | type)')
    base_dir = options.get('out_dir') or os.path.dirname(os.path.abspath(path))
    n = files_create_from_excel(rows, base_dir)
    return FileResult(path, 'ok', f'创建 {n} 项 → {base_dir}', base_dir)
