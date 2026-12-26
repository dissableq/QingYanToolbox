"""Shared file and OOXML safeguards."""
from bisect import bisect_left, bisect_right
import os
from pathlib import PurePosixPath
import re
import tempfile
import threading
import time

_UNIQ_LOCK = threading.Lock()
_RESERVED_PATHS: dict[str, float] = {}


def unique_output_path(path: str) -> str:
    """并发安全的防覆盖输出路径生成：存在或近期已被工作线程占用时自动追加 (1)(2)。"""
    abs_target = os.path.abspath(path)
    base, ext = os.path.splitext(abs_target)
    now = time.monotonic()
    with _UNIQ_LOCK:
        stale = [k for k, ts in _RESERVED_PATHS.items() if now - ts > 30.0]
        for k in stale:
            _RESERVED_PATHS.pop(k, None)
        if len(_RESERVED_PATHS) > 1024:
            _RESERVED_PATHS.clear()
        cand = abs_target
        key = os.path.normcase(cand)
        k = 1
        while os.path.exists(cand) or key in _RESERVED_PATHS:
            cand = f'{base}({k}){ext}'
            key = os.path.normcase(cand)
            k += 1
        _RESERVED_PATHS[key] = now
        return cand


def is_zip_symlink(info) -> bool:
    """判断 ZipInfo 条目是否为符号链接（防止解压写入任意外部目标）。"""
    return ((getattr(info, 'external_attr', 0) >> 16) & 0o170000) == 0o120000


def safe_extract_member_path(root_dir: str, member_name: str) -> str:
    """校验归档条目路径并解析到 root_dir 内部，防止 Zip Slip 目录穿越。"""
    root = os.path.realpath(os.path.abspath(root_dir))
    normalized = str(member_name or '').replace('\\', '/').strip()
    parts = PurePosixPath(normalized).parts
    if not parts or normalized.startswith('/') or '..' in parts or ':' in normalized:
        raise ValueError('压缩包内路径非法（疑似目录穿越）: ' + str(member_name))
    out = os.path.realpath(os.path.join(root, *parts))
    if os.path.commonpath([root, out]) != root or out == root:
        raise ValueError('压缩包内路径超出解压目录: ' + str(member_name))
    return out


def safe_xml_fromstring(data):
    """安全解析 XML 字节或文本（禁用实体解析、DTD 加载与网络访问，并拒绝 DOCTYPE/DTD）。"""
    from lxml import etree as ET

    if isinstance(data, str):
        data = data.encode('utf-8')
    parser = ET.XMLParser(
        resolve_entities=False,
        no_network=True,
        load_dtd=False,
        dtd_validation=False,
        huge_tree=False,
    )
    root = ET.fromstring(data, parser=parser)
    if root.getroottree().docinfo.doctype:
        raise ValueError('XML 不允许包含 DOCTYPE/DTD 声明')
    return root


def open_pdf_reader(path: str, password: str = ''):
    """统一打开 PDF 并校验加密口令返回值（pypdf 错口令只返回 falsy，不抛异常）。"""
    from pypdf import PdfReader

    reader = PdfReader(path)
    if reader.is_encrypted:
        try:
            res = reader.decrypt(password or '')
        except Exception as exc:
            raise RuntimeError('PDF 解析失败: ' + str(exc)) from exc
        if not res:
            raise RuntimeError('PDF 已加密且口令不对')
    return reader


def close_pdf_reader(reader) -> None:
    """Safely close a pypdf PdfReader instance and its underlying stream if any."""
    if reader is None:
        return
    try:
        if hasattr(reader, 'close'):
            reader.close()
    except Exception:
        pass
    stream = getattr(reader, 'stream', None)
    if stream is not None and hasattr(stream, 'close'):
        try:
            stream.close()
        except Exception:
            pass


def backup_file(path):
    from engine.backups import create_backup
    return create_backup(path)


def atomic_save(save, destination, close_handles=()):
    """Only replace the destination after the serializer has finished."""
    destination = os.path.abspath(destination)
    parent = os.path.dirname(destination) or '.'
    os.makedirs(parent, exist_ok=True)
    fd, tmp = tempfile.mkstemp(prefix='.qingyan_', suffix=os.path.splitext(destination)[1],
                               dir=parent)
    os.close(fd)
    try:
        save(tmp)
        owner = getattr(save, '__self__', None)
        archive = getattr(owner, 'vba_archive', None)
        if archive is not None:
            archive.close()
        for handle in close_handles or ():
            if handle is not None and hasattr(handle, 'close'):
                try:
                    handle.close()
                except Exception:
                    pass
        for attempt in range(8):
            try:
                os.replace(tmp, destination)
                break
            except PermissionError:
                if attempt == 7:
                    raise
                time.sleep(0.05 * (attempt + 1))
    finally:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass


def atomic_write_pdf(writer, destination: str, reader=None) -> None:
    """使用临时文件原子写回 PDF，并在替换前关闭关联 PdfReader 释放文件句柄。"""
    def _save(tmp_path: str) -> None:
        with open(tmp_path, 'wb') as fh:
            writer.write(fh)

    handles = (reader,) if reader is not None else ()
    atomic_save(_save, destination, close_handles=handles)


def validate_filename(name):
    if (not isinstance(name, str) or not name or name in ('.', '..')
            or re.search(r'[<>:"/\\|?*\x00-\x1f]', name)
            or name.endswith((' ', '.'))
            or re.fullmatch(r'(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])',
                            name.split('.')[0], re.I)):
        raise ValueError('文件名包含无效字符、路径或系统保留名称: ' + str(name))
    return name


def replace_text_nodes(nodes, find, replacement, regex=False):
    """Edit matched text ranges only. Keep surrounding runs and drawings intact."""
    if not find:
        return 0
    nodes = list(nodes)
    texts = [n.text or '' for n in nodes]
    full = ''.join(texts)
    pattern = re.compile(find if regex else re.escape(find))
    matches = list(pattern.finditer(full))
    offsets = []
    pos = 0
    for text in texts:
        offsets.append(pos)
        pos += len(text)
    for match in reversed(matches):
        start, end = match.span()
        if not nodes:
            break
        first = max(0, bisect_right(offsets, start) - 1)
        last = max(first, bisect_right(offsets, max(start, end - 1)) - 1)
        a = nodes[first].text or ''
        b = nodes[last].text or ''
        if first == last:
            nodes[first].text = a[:start-offsets[first]] + replacement + a[end-offsets[first]:]
        else:
            nodes[first].text = a[:start-offsets[first]] + replacement
            for i in range(first + 1, last):
                nodes[i].text = ''
            nodes[last].text = b[end-offsets[last]:]
        for i in range(first, last + 1):
            nodes[i].set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    return len(matches)


def update_row_references(wb, deletions):
    """Map A1 references after row removal, including references on other sheets."""
    from openpyxl.formula import Tokenizer
    cell_re = re.compile(r'(\$?[A-Za-z]{1,3})(\$?)([1-9][0-9]*)$')

    def reference(value, current_sheet):
        prefix, sep, area = value.rpartition('!')
        sheet = prefix.strip("'").replace("''", "'") if sep else current_sheet
        if '[' in sheet or ':' in sheet:
            return value
        rows = deletions.get(sheet)
        if not rows:
            return value
        parts = (area if sep else value).split(':')
        cells = [cell_re.fullmatch(p) for p in parts]
        if len(parts) > 2 or not all(cells):
            return value
        mapped = []
        for i, m in enumerate(cells):
            row = int(m[3])
            if len(cells) == 1 and row in rows:
                return (prefix + '!' if sep else '') + '#REF!'
            new = row - (bisect_left(rows, row) if i == 0 else bisect_right(rows, row))
            mapped.append((m[1] + m[2], new))
        if len(mapped) == 2 and mapped[1][1] < mapped[0][1]:
            return (prefix + '!' if sep else '') + '#REF!'
        return (prefix + '!' if sep else '') + ':'.join(col + str(row) for col, row in mapped)

    for ws in wb.worksheets:
        for row in ws:
            for cell in row:
                if cell.data_type != 'f' or not isinstance(cell.value, str):
                    continue
                tokens = Tokenizer(cell.value).items
                cell.value = '=' + ''.join(reference(t.value, ws.title)
                    if t.type == 'OPERAND' and t.subtype == 'RANGE' else t.value for t in tokens)
