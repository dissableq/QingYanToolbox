# -*- coding: utf-8 -*-
"""青雁批量工具箱 v3 — 本地持久化存储 (收藏夹 / 最近使用 / 参数方案)。

全部 JSON 落盘于 %APPDATA%\\QingYanBatchToolbox\\, 重启不丢失。
与 v2 完全兼容: 沿用同一数据目录与文件名, 老用户升级无感。

v3 新增:
- ParamStore 增加 theme(外观)/pipelines(命名流水线)/trash_days(回收站自动清理天数)。
- 所有写盘均为原子写(临时文件 + 替换), 避免意外中断损坏数据。
"""
from __future__ import annotations

import json
import logging
import os
import shutil
import tempfile
import threading
import time
from datetime import datetime

from engine.crypto import is_protected, protect_secret, unprotect_secret

APP_DIR_NAME = 'QingYanBatchToolbox'
_LOG = logging.getLogger('qingyan.store')
_INDEX_LOCK = threading.RLock()
_STORE_LOCK = threading.RLock()


def data_dir() -> str:
    base = os.environ.get('APPDATA') or os.path.expanduser('~')
    d = os.path.join(base, APP_DIR_NAME)
    os.makedirs(d, exist_ok=True)
    return d


def _atomic_write(path: str, data) -> None:
    parent = os.path.dirname(os.path.abspath(path))
    os.makedirs(parent, exist_ok=True)
    fd, tmp = tempfile.mkstemp(prefix='.qingyan_', suffix='.json', dir=parent)
    try:
        with os.fdopen(fd, 'w', encoding='utf-8') as fh:
            json.dump(data, fh, ensure_ascii=False, indent=1)
            fh.flush()
            os.fsync(fh.fileno())
        # Windows 杀软/索引器或并发读可能短暂占用目标文件，退避重试避免误报 PermissionError
        for attempt in range(8):
            try:
                os.replace(tmp, path)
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



class Favorites:
    """收藏夹: 收藏首页功能入口 (功能名, 目标页, 操作名), 重启可恢复。"""

    def __init__(self, path: str = None):
        self.path = path or os.path.join(data_dir(), 'favorites.json')

    def load(self) -> list:
        with _STORE_LOCK:
            try:
                with open(self.path, encoding='utf-8') as fh:
                    data = json.load(fh)
                if not isinstance(data, list):
                    return []
                valid=[]
                for item in data:
                    if not isinstance(item, dict):
                        continue
                    name, page = item.get('name'), item.get('page')
                    if not isinstance(name,str) or not name or not isinstance(page,str) or not page:
                        continue
                    if not any(x['name']==name and x['page']==page for x in valid):
                        valid.append({'name':name,'page':page,'op':item.get('op') or name})
                return valid
            except Exception:
                return []

    def save(self, items: list) -> None:
        _atomic_write(self.path, items)

    def add(self, name: str, page: str, op: str | None) -> None:
        with _STORE_LOCK:
            items = self.load()
            # 同名功能可能属于不同页面(如「查找替换」在 Word/文本等),
            # 以 (name, page) 为唯一键, 避免误判已收藏(v3 修复)
            if not any(x.get('name') == name and x.get('page') == page
                       for x in items):
                items.insert(0, {'name': name, 'page': page, 'op': op})
                self.save(items)

    def remove(self, name: str, page: str = None) -> None:
        with _STORE_LOCK:
            items = self.load()
            if page is None:
                items = [x for x in items if x.get('name') != name]
            else:
                items = [x for x in items
                         if not (x.get('name') == name and x.get('page') == page)]
            self.save(items)

    def is_favorite(self, name: str, page: str = None) -> bool:
        if page is None:
            return any(x.get('name') == name for x in self.load())
        return any(x.get('name') == name and x.get('page') == page
                   for x in self.load())


def _records_index_path(records_dir: str) -> str:
    norm = os.path.abspath(records_dir)
    return os.path.join(os.path.dirname(norm), os.path.basename(norm) + '_index.json')


def _summarize_record(rec: dict) -> dict:
    opts = rec.get('options')
    op = str(opts.get('op_name') or '') if isinstance(opts, dict) else ''
    files = rec.get('files')
    if not isinstance(files, list):
        files = []
    file_blob = ' '.join(
        str(fr.get('path', '')) for fr in files if isinstance(fr, dict)
    ).lower()[:8000]
    undo_raw = rec.get('undo_actions')
    undo_count = len(undo_raw) if isinstance(undo_raw, list) else 0
    return {
        'task_id': str(rec.get('task_id', '')),
        'time': str(rec.get('time', '')),
        'title': str(rec.get('title', '')),
        'op': op,
        'total': rec.get('total', ''),
        'ok': rec.get('ok', 0),
        'fail': rec.get('fail', 0),
        'skipped': rec.get('skipped', 0),
        'duration_sec': rec.get('duration_sec', ''),
        'undo_count': undo_count,
        'file_blob': file_blob,
    }


def load_records_index(records_dir: str) -> list:
    """Load cached summary rows for all valid task JSONs in records_dir."""
    if not records_dir or not os.path.isdir(records_dir):
        return []
    idx_path = _records_index_path(records_dir)
    with _INDEX_LOCK:
        cache: dict = {}
        try:
            with open(idx_path, encoding='utf-8') as fh:
                raw = json.load(fh)
            if isinstance(raw, dict):
                cache = raw
        except Exception:
            cache = {}

        dirty = False
        current: dict[str, tuple[int, int]] = {}
        try:
            with os.scandir(records_dir) as it:
                for entry in it:
                    if not entry.name.endswith('.json'):
                        continue
                    try:
                        if not entry.is_file():
                            continue
                        st = entry.stat()
                        current[entry.name] = (st.st_mtime_ns, st.st_size)
                    except OSError:
                        continue
        except OSError:
            return []

        stale = [fn for fn in cache if fn not in current]
        for fn in stale:
            cache.pop(fn, None)
            dirty = True

        for fn, (mtime_ns, size) in current.items():
            prev = cache.get(fn)
            if (isinstance(prev, dict)
                    and prev.get('mtime_ns') == mtime_ns
                    and prev.get('size') == size
                    and ('summary' in prev)):
                continue
            summary = None
            try:
                with open(os.path.join(records_dir, fn), encoding='utf-8') as fh:
                    rec = json.load(fh)
                if isinstance(rec, dict):
                    summary = _summarize_record(rec)
            except Exception:
                summary = None
            cache[fn] = {'mtime_ns': mtime_ns, 'size': size, 'summary': summary}
            dirty = True

        if dirty:
            try:
                _atomic_write(idx_path, cache)
            except Exception as exc:
                _LOG.warning('更新台账索引失败 (%s): %s', idx_path, exc)

        out = []
        for fn in sorted(current, reverse=True):
            entry = cache.get(fn)
            if isinstance(entry, dict) and isinstance(entry.get('summary'), dict):
                out.append(entry['summary'])
        return out


def update_records_index(records_dir: str, filename: str, rec: dict) -> None:
    """Incrementally update a single record summary in records_index.json."""
    if not records_dir or not filename or not isinstance(rec, dict):
        return
    rec_path = os.path.join(records_dir, filename)
    idx_path = _records_index_path(records_dir)
    with _INDEX_LOCK:
        try:
            st = os.stat(rec_path)
            mtime_ns, size = st.st_mtime_ns, st.st_size
        except OSError:
            return
        cache: dict = {}
        try:
            with open(idx_path, encoding='utf-8') as fh:
                raw = json.load(fh)
            if isinstance(raw, dict):
                cache = raw
        except Exception:
            cache = {}
        cache[filename] = {
            'mtime_ns': mtime_ns,
            'size': size,
            'summary': _summarize_record(rec),
        }
        try:
            _atomic_write(idx_path, cache)
        except Exception as exc:
            _LOG.warning('增量写入台账索引失败 (%s): %s', idx_path, exc)


def load_recent(records_dir: str, limit: int = 12) -> list:
    """从任务台账聚合「最近使用」: [(页面标题, 操作名, 最近时间, 次数)]。

    优先读取 records_index.json 汇总缓存，避免启动时全量重读数百份台账 JSON。
    """
    recs = load_records_index(records_dir)
    if not recs:
        return []
    agg: dict = {}
    for rec in recs:
        title = rec.get('title') or ''
        op = rec.get('op') or ''
        key = title + '\x00' + op
        t = rec.get('time') or ''
        cur = agg.get(key)
        if cur is None:
            agg[key] = [title, op, t, 1]
        else:
            cur[3] += 1
            if t > cur[2]:
                cur[2] = t
    rows = sorted(agg.values(), key=lambda r: r[2], reverse=True)[:limit]
    return [(r[0], r[1], r[2], r[3]) for r in rows]


class TrashManifest:
    """回收备份区清单: 记录 trash 文件名 → 原路径, 支持恢复。"""

    def __init__(self, path: str = None):
        self.path = path or os.path.join(data_dir(), 'trash_manifest.json')

    def load(self) -> dict:
        with _STORE_LOCK:
            try:
                with open(self.path, encoding='utf-8') as fh:
                    data = json.load(fh)
                return data if isinstance(data, dict) else {}
            except Exception:
                return {}

    def save(self, data: dict) -> None:
        _atomic_write(self.path, data)

    def record(self, trash_name: str, original_path: str) -> None:
        with _STORE_LOCK:
            data = self.load()
            data[trash_name] = {
                'src': original_path,
                'time': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            }
            self.save(data)

    def remove(self, trash_name: str) -> None:
        with _STORE_LOCK:
            data = self.load()
            data.pop(trash_name, None)
            self.save(data)


class ParamStore:
    """参数方案存储: 自动记住每页每操作的上次参数 + 命名方案 + 窗口状态。

    v3: 增加外观主题(theme/accent/font_scale)、命名流水线(pipelines)、
        回收站自动清理天数(trash_days)。
    """

    def __init__(self, path: str = None):
        self.path = path or os.path.join(data_dir(), 'params.json')

    # ------------------------------------------------------------- internal
    def _empty_state(self) -> dict:
        return {'auto': {}, 'presets': {}, 'ui': {}, 'pipelines': {}}

    def _load_all(self, strict: bool = False) -> dict:
        with _STORE_LOCK:
            if not os.path.exists(self.path):
                return self._empty_state()
            last_os_err = None
            raw_text = None
            for attempt in range(5):
                try:
                    with open(self.path, encoding='utf-8') as fh:
                        raw_text = fh.read()
                    last_os_err = None
                    break
                except FileNotFoundError:
                    return self._empty_state()
                except OSError as exc:
                    last_os_err = exc
                    time.sleep(0.04 * (attempt + 1))
            if last_os_err is not None:
                _LOG.warning('读取配置失败 (%s): %s', self.path, last_os_err)
                if strict:
                    raise last_os_err
                return self._empty_state()
            try:
                data = json.loads(raw_text)
                if isinstance(data, dict):
                    data.setdefault('auto', {})
                    data.setdefault('presets', {})
                    data.setdefault('ui', {})
                    data.setdefault('pipelines', {})
                    return data
            except (ValueError, TypeError) as exc:
                _LOG.warning('配置文件损坏 (%s): %s', self.path, exc)
            # Back up corrupted config before falling back to empty defaults
            try:
                bak = f'{self.path}.corrupt.{int(time.time())}'
                shutil.copy2(self.path, bak)
                _LOG.warning('已备份损坏配置文件到 %s', bak)
            except OSError:
                pass
            return self._empty_state()

    def _save_all(self, data: dict) -> None:
        _atomic_write(self.path, data)

    # ------------------------------------------------- auto (last params)
    def save_auto(self, page_kind: str, op: str, state: dict) -> None:
        with _STORE_LOCK:
            data = self._load_all(strict=True)
            auto = data.setdefault('auto', {})
            if not isinstance(auto, dict):
                auto = data['auto'] = {}
            auto.setdefault(page_kind, {})[op or '_page'] = state
            self._save_all(data)

    def load_auto(self, page_kind: str, op: str) -> dict:
        data = self._load_all()
        page = data.get('auto', {}).get(page_kind, {})
        if isinstance(page, dict):
            v = page.get(op or '_page')
            if isinstance(v, dict):
                return v
        return {}

    # ------------------------------------------------------------- presets
    def save_preset(self, name: str, page_title: str, op: str, state: dict) -> None:
        with _STORE_LOCK:
            data = self._load_all(strict=True)
            data.setdefault('presets', {})[name] = {
                'page': page_title,
                'op': op,
                'state': state,
                'time': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            }
            self._save_all(data)

    def load_presets(self) -> dict:
        presets = self._load_all().get('presets')
        return presets if isinstance(presets, dict) else {}

    def delete_preset(self, name: str) -> None:
        with _STORE_LOCK:
            data = self._load_all(strict=True)
            data.get('presets', {}).pop(name, None)
            self._save_all(data)

    PRESET_FILE_KEY = 'qingyan_presets'

    def export_presets(self, path: str) -> int:
        presets = self.load_presets()
        with open(path, 'w', encoding='utf-8') as fh:
            json.dump({self.PRESET_FILE_KEY: presets}, fh,
                      ensure_ascii=False, indent=1)
        return len(presets)

    def import_presets(self, path: str) -> int:
        with open(path, encoding='utf-8') as fh:
            data = json.load(fh)
        items = None
        if isinstance(data, dict):
            # 导出用的是 qingyan_presets; 兼容早期/手写的 presets 键
            items = data.get(self.PRESET_FILE_KEY) or data.get('presets')
        if not isinstance(items, dict):
            return 0
        with _STORE_LOCK:
            all_data = self._load_all(strict=True)
            cur = all_data.setdefault('presets', {})
            cur.update(items)
            self._save_all(all_data)
        return len(items)

    # ------------------------------------------------------------------ ui
    def save_ui(self, geo: dict) -> None:
        with _STORE_LOCK:
            data = self._load_all(strict=True)
            data.setdefault('ui', {}).update(geo)
            self._save_all(data)

    def load_ui(self) -> dict:
        ui = self._load_all().get('ui')
        return ui if isinstance(ui, dict) else {}

    # -------------------------------------------------- v3: theme / extras
    def get_theme(self) -> dict:
        ui = self.load_ui()
        return {
            'mode': ui.get('theme_mode', 'light'),        # light | dark
            'accent': ui.get('accent', '#0F6B6B'),
            'font_scale': ui.get('font_scale', 1.0),
        }

    def set_theme(self, mode: str = None, accent: str = None,
                  font_scale: float = None) -> None:
        with _STORE_LOCK:
            data = self._load_all(strict=True)
            ui = data.setdefault('ui', {})
            if mode is not None:
                ui['theme_mode'] = mode
            if accent is not None:
                ui['accent'] = accent
            if font_scale is not None:
                ui['font_scale'] = font_scale
            self._save_all(data)

    # ------------------------------------------------------- v3: pipelines
    def save_pipeline(self, name: str, steps: list) -> None:
        with _STORE_LOCK:
            data = self._load_all(strict=True)
            data.setdefault('pipelines', {})[name] = {
                'steps': steps,
                'time': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            }
            self._save_all(data)

    def load_pipelines(self) -> dict:
        ps = self._load_all().get('pipelines')
        return ps if isinstance(ps, dict) else {}

    def delete_pipeline(self, name: str) -> None:
        with _STORE_LOCK:
            data = self._load_all(strict=True)
            data.get('pipelines', {}).pop(name, None)
            self._save_all(data)

    # ------------------------------------------------------- v4: ai config
    def load_ai_config(self) -> dict:
        with _STORE_LOCK:
            data = self._load_all()
            cfg = data.get('ai_config')
            if not isinstance(cfg, dict):
                return {}
            out = dict(cfg)
            raw_key = str(out.get('api_key') or '')
            if raw_key:
                if is_protected(raw_key):
                    out['api_key'] = unprotect_secret(raw_key)
                else:
                    out['api_key'] = raw_key
                    if not out.get('session_only_key'):
                        try:
                            enc = protect_secret(raw_key)
                            if is_protected(enc):
                                data['ai_config']['api_key'] = enc
                                self._save_all(data)
                        except Exception:
                            pass
            return out

    def save_ai_config(self, cfg: dict) -> None:
        with _STORE_LOCK:
            data = self._load_all(strict=True)
            stored = dict(cfg or {})
            if stored.get('session_only_key'):
                stored['api_key'] = ''
            elif stored.get('api_key'):
                stored['api_key'] = protect_secret(str(stored['api_key']))
            data['ai_config'] = stored
            self._save_all(data)

    # ------------------------------------------------------- v5.10: ai templates
    def load_ai_templates(self) -> dict:
        tpls = self._load_all().get('ai_templates')
        return dict(tpls) if isinstance(tpls, dict) else {}

    def save_ai_template(self, name: str, prompt: str) -> None:
        key = (name or '').strip()
        body = (prompt or '').strip()
        if not key or not body:
            return
        with _STORE_LOCK:
            data = self._load_all(strict=True)
            tpls = data.setdefault('ai_templates', {})
            if not isinstance(tpls, dict):
                tpls = data['ai_templates'] = {}
            tpls[key] = {
                'prompt': body,
                'time': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            }
            self._save_all(data)

    def delete_ai_template(self, name: str) -> None:
        with _STORE_LOCK:
            data = self._load_all(strict=True)
            tpls = data.get('ai_templates')
            if isinstance(tpls, dict):
                tpls.pop(name, None)
                self._save_all(data)

    # ------------------------------------------------------- v5.10: update config
    def load_update_config(self) -> dict:
        valid_modes = ('auto', 'direct', 'proxy', 'custom')
        out = {'mode': 'auto', 'custom_proxy': ''}
        cfg = self._load_all().get('update_config')
        if isinstance(cfg, dict):
            mode = str(cfg.get('mode') or 'auto').strip().lower()
            if mode in valid_modes:
                out['mode'] = mode
            out['custom_proxy'] = str(cfg.get('custom_proxy') or '').strip()
        return out

    def save_update_config(self, cfg: dict) -> None:
        valid_modes = ('auto', 'direct', 'proxy', 'custom')
        raw_mode = str((cfg or {}).get('mode') or 'auto').strip().lower()
        mode = raw_mode if raw_mode in valid_modes else 'auto'
        custom_proxy = str((cfg or {}).get('custom_proxy') or '').strip()
        with _STORE_LOCK:
            data = self._load_all(strict=True)
            data['update_config'] = {
                'mode': mode,
                'custom_proxy': custom_proxy,
            }
            self._save_all(data)

    def load_update_mirrors(self) -> list[dict]:
        raw = self._load_all().get('update_mirrors')
        if not isinstance(raw, list):
            return []
        return self._normalize_update_mirrors(raw)

    def save_update_mirrors(self, mirrors: list) -> None:
        normalized = self._normalize_update_mirrors(mirrors)
        with _STORE_LOCK:
            data = self._load_all(strict=True)
            data['update_mirrors'] = normalized
            self._save_all(data)

    @staticmethod
    def _normalize_update_mirrors(mirrors: list) -> list[dict]:
        out: list[dict] = []
        seen: set[str] = set()
        for item in mirrors or ():
            if isinstance(item, dict):
                name = str(item.get('name') or '').strip()
                prefix = str(item.get('prefix') or '').strip()
            elif isinstance(item, (tuple, list)) and len(item) >= 2:
                name = str(item[0] or '').strip()
                prefix = str(item[1] or '').strip()
            elif isinstance(item, str):
                prefix = item.strip()
                name = ''
            else:
                continue
            low = prefix.lower()
            if not (low.startswith('http://') or low.startswith('https://')):
                continue
            norm = prefix if prefix.endswith('/') else prefix + '/'
            key = norm.lower()
            if key in seen:
                continue
            seen.add(key)
            if not name:
                import urllib.parse
                name = urllib.parse.urlparse(norm).netloc or norm
            out.append({'name': name, 'prefix': norm})
        return out

    # ------------------------------------------------------- v5.4: workers
    @staticmethod
    def default_max_workers() -> int:
        return min(4, max(1, os.cpu_count() or 2))

    def get_max_workers(self) -> int:
        raw = self.load_ui().get('max_workers')
        if raw is None:
            return self.default_max_workers()
        try:
            n = int(raw)
        except (TypeError, ValueError):
            return self.default_max_workers()
        return max(1, min(8, n))

    def set_max_workers(self, n: int) -> None:
        val = max(1, min(8, int(n)))
        self.save_ui({'max_workers': val})


def export_records_to_excel(records_dir: str, out_path: str) -> int:
    """将指定目录中的全部任务台账导出为双表 Excel，返回导出记录数。"""
    from openpyxl import Workbook
    from engine.io_utils import style_header_row
    from engine.safety import atomic_save

    recs = []
    if records_dir and os.path.isdir(records_dir):
        for fn in sorted(os.listdir(records_dir), reverse=True):
            if not fn.endswith('.json') or fn == 'records_index.json':
                continue
            try:
                with open(os.path.join(records_dir, fn), encoding='utf-8') as fh:
                    rec = json.load(fh)
                if isinstance(rec, dict):
                    recs.append(rec)
            except Exception:
                continue
    if not recs:
        return 0

    wb = Workbook()
    ws = wb.active
    ws.title = '任务汇总'
    headers = ('台账编号', '时间', '功能', '总数', '成功', '失败', '跳过', '耗时(秒)')
    ws.append(headers)
    style_header_row(ws, row_idx=1, cols=len(headers), fill_hex='0F6E8C')
    for r in recs:
        ws.append((
            str(r.get('task_id', '')),
            str(r.get('time', '')),
            str(r.get('title', '')),
            r.get('total', 0),
            r.get('ok', 0),
            r.get('fail', 0),
            r.get('skipped', 0),
            r.get('duration_sec', 0),
        ))
    for col, wd in (('A', 30), ('B', 20), ('C', 22), ('D', 8), ('E', 8),
                    ('F', 8), ('G', 8), ('H', 10)):
        ws.column_dimensions[col].width = wd

    ws2 = wb.create_sheet('文件明细')
    h2 = ('台账编号', '任务功能', '文件', '状态', '说明', '输出')
    ws2.append(h2)
    style_header_row(ws2, row_idx=1, cols=len(h2), fill_hex='0F6E8C')
    for r in recs:
        raw_files = r.get('files') or []
        if not isinstance(raw_files, list):
            continue
        for fr in raw_files:
            if not isinstance(fr, dict):
                continue
            ws2.append((
                str(r.get('task_id', '')),
                str(r.get('title', '')),
                str(fr.get('path', '')),
                str(fr.get('status', '')),
                str(fr.get('detail', '')),
                str(fr.get('output', '')),
            ))
    for col, wd in (('A', 30), ('B', 22), ('C', 46), ('D', 8), ('E', 28), ('F', 40)):
        ws2.column_dimensions[col].width = wd

    atomic_save(wb.save, out_path)
    return len(recs)
