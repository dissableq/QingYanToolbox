# -*- coding: utf-8 -*-
"""按需检查更新引擎：自动按网络环境选择直连 GitHub 或内置国内公益加速代理。

设计原则：
- 仅在用户主动点击「检查更新 / 重新检查 / 下载」时发起网络请求，导入与启动阶段零联网；
- 仅用于只读查询公开 Release 信息与下载公开安装包，严禁发送任何凭据或本机数据；
- 解析 Atom XML 一律通过 engine.safety.safe_xml_fromstring（禁 DTD/实体/外链）；
- 下载安装包/便携包时强制校验 Content-Type 与 SHA-256 哈希，原子落盘。
"""
from __future__ import annotations

import concurrent.futures
import hashlib
import html
import ipaddress
import os
import re
import time
import urllib.error
import urllib.parse
import urllib.request
import uuid
from typing import Callable, Optional

from engine.safety import safe_xml_fromstring
from engine.version import APP_VERSION

REPO_OWNER = 'dissableq'
REPO_NAME = 'QingYanToolbox'
RELEASES_ATOM_URL = f'https://github.com/{REPO_OWNER}/{REPO_NAME}/releases.atom'
RELEASES_PAGE_URL = f'https://github.com/{REPO_OWNER}/{REPO_NAME}/releases'
RELEASE_DOWNLOAD_BASE = f'https://github.com/{REPO_OWNER}/{REPO_NAME}/releases/download'

# 实测可用的国内公益只读 GitHub 加速前缀（按稳定性与速度排序）
BUILTIN_GITHUB_PROXIES = (
    ('gh-proxy.com', 'https://gh-proxy.com/'),
    ('gh-proxy.org', 'https://gh-proxy.org/'),
    ('gh.llkk.cc', 'https://gh.llkk.cc/'),
    ('hk.gh-proxy.com', 'https://hk.gh-proxy.com/'),
    ('edgeone.gh-proxy.com', 'https://edgeone.gh-proxy.com/'),
    ('v6.gh-proxy.com', 'https://v6.gh-proxy.com/'),
)

UPDATE_MODES = ('auto', 'direct', 'proxy', 'custom')
_USER_AGENT = f'QingYanToolbox/{APP_VERSION} (Update Checker)'
_ATOM_NS = '{http://www.w3.org/2005/Atom}'
_VERSION_RE = re.compile(
    r'^\s*v?(\d+)\.(\d+)(?:\.(\d+))?(?:[-._]?([a-zA-Z0-9][a-zA-Z0-9.-]*))?\s*$'
)
_TAG_URL_RE = re.compile(r'/releases/tag/([^/?#]+)')
_SHA256_LINE_RE = re.compile(r'^\s*([0-9a-fA-F]{64})\s+\*?([^\s]+)\s*$')
_BR_TAG_RE = re.compile(r'<\s*(?:br\s*/?|/p|/div|/li|/h[1-6])\s*>', re.I)
_LI_OPEN_RE = re.compile(r'<\s*li[^>]*>', re.I)
_ANY_TAG_RE = re.compile(r'<[^>]+>')
_BLANK_LINES_RE = re.compile(r'\n{3,}')
_DIRECT_GRACE_MS = 600
_DIRECT_MAX_FAST_MS = 2200
_DL_CHUNK_SIZE = 65536


def _prerelease_key(pre: str) -> tuple:
    if not pre:
        return ()
    parts = re.split(r'[.-]+', pre.strip().lower())
    out = []
    for p in parts:
        if not p:
            continue
        if p.isdigit():
            out.append((0, int(p)))
        else:
            m = re.match(r'^([a-z]+)(\d+)$', p)
            if m:
                out.append((1, m.group(1)))
                out.append((0, int(m.group(2))))
            else:
                out.append((1, p))
    return tuple(out)


def _version_sort_key(raw: str) -> tuple:
    """内部完整比较键：(major, minor, patch, is_final, prerelease_key)。"""
    text = str(raw or '').strip()
    m = _VERSION_RE.match(text)
    if not m:
        raise ValueError(f'无法解析版本号：{raw}')
    major = int(m.group(1))
    minor = int(m.group(2))
    patch = int(m.group(3) or 0)
    pre = (m.group(4) or '').strip()
    is_final = 0 if pre else 1
    return (major, minor, patch, is_final, _prerelease_key(pre))


def parse_version(raw: str) -> tuple[int, int, int, int]:
    """解析版本号为兼容的四元组 (major, minor, patch, is_final)。"""
    return _version_sort_key(raw)[:4]


def is_newer_version(latest: str, current: str) -> bool:
    """判断 latest 是否严格高于 current（精确比较预发布序号）。"""
    try:
        return _version_sort_key(latest) > _version_sort_key(current)
    except ValueError:
        return False


def _is_ip_or_localhost(host: str) -> bool:
    h = (host or '').strip().lower()
    if h == 'localhost':
        return True
    try:
        ipaddress.ip_address(h)
        return True
    except ValueError:
        return False


def classify_custom_proxy(raw: str) -> tuple[str, str]:
    """识别用户填写的是 HTTP 代理地址还是 GitHub 加速镜像前缀。

    返回 ('http_proxy', url) 或 ('mirror_prefix', prefix_with_trailing_slash)。
    """
    text = str(raw or '').strip()
    if not text:
        raise ValueError('自定义代理或加速镜像地址不能为空')
    if any(ord(ch) < 0x20 or ord(ch) == 0x7F for ch in text):
        raise ValueError('地址包含非法控制字符')

    parsed = urllib.parse.urlparse(text)
    scheme = parsed.scheme.lower()
    if scheme not in ('http', 'https'):
        raise ValueError('仅支持 http:// 或 https:// 开头的代理或加速镜像地址')
    if not parsed.netloc or not parsed.hostname:
        raise ValueError('地址缺少有效主机名')

    path = parsed.path or ''
    if scheme == 'http':
        return ('http_proxy', text.rstrip('/'))
    if path in ('', '/') and parsed.port and (_is_ip_or_localhost(parsed.hostname) or parsed.hostname):
        return ('http_proxy', text.rstrip('/'))
    normalized = text if text.endswith('/') else text + '/'
    return ('mirror_prefix', normalized)


def get_effective_mirrors(store=None) -> tuple[tuple[str, str], ...]:
    """合并用户自定义镜像与内置公益加速镜像（按前缀去重，用户项优先）。"""
    merged: list[tuple[str, str]] = []
    seen: set[str] = set()

    custom_items = []
    try:
        if store is None:
            from engine.store import ParamStore
            store = ParamStore()
        loader = getattr(store, 'load_update_mirrors', None)
        if callable(loader):
            custom_items = loader() or []
    except Exception:
        custom_items = []

    for item in custom_items:
        if isinstance(item, dict):
            name = str(item.get('name') or '').strip()
            prefix = str(item.get('prefix') or '').strip()
        elif isinstance(item, (tuple, list)) and len(item) >= 2:
            name, prefix = str(item[0] or '').strip(), str(item[1] or '').strip()
        else:
            continue
        if not prefix.lower().startswith(('http://', 'https://')):
            continue
        norm = prefix if prefix.endswith('/') else prefix + '/'
        key = norm.lower()
        if key not in seen:
            seen.add(key)
            merged.append((name or urllib.parse.urlparse(norm).netloc, norm))

    for name, prefix in BUILTIN_GITHUB_PROXIES:
        norm = prefix if prefix.endswith('/') else prefix + '/'
        key = norm.lower()
        if key not in seen:
            seen.add(key)
            merged.append((name, norm))
    return tuple(merged)


def _detect_system_proxy() -> str:
    try:
        proxies = urllib.request.getproxies() or {}
    except Exception:
        return ''
    return str(proxies.get('https') or proxies.get('http') or '').strip()


def _make_direct_route(use_system_proxy: bool, has_sys_proxy: bool) -> dict:
    if use_system_proxy and has_sys_proxy:
        return {
            'id': 'direct_sys',
            'label': '直连 GitHub（系统代理）',
            'kind': 'direct',
            'prefix': '',
            'proxy_url': '',
            'use_system_proxy': True,
        }
    if not use_system_proxy and has_sys_proxy:
        return {
            'id': 'direct_bypass',
            'label': '直连 GitHub（绕过系统代理）',
            'kind': 'direct',
            'prefix': '',
            'proxy_url': '',
            'use_system_proxy': False,
        }
    return {
        'id': 'direct',
        'label': '直连 GitHub',
        'kind': 'direct',
        'prefix': '',
        'proxy_url': '',
        'use_system_proxy': False,
    }


def _make_mirror_route(name: str, prefix: str, route_id: Optional[str] = None) -> dict:
    norm = prefix if prefix.endswith('/') else prefix + '/'
    return {
        'id': route_id or f'mirror:{name}',
        'label': f'国内公益加速 {name}',
        'kind': 'mirror',
        'prefix': norm,
        'proxy_url': '',
        'use_system_proxy': False,
    }


def _make_custom_route(raw: str) -> dict:
    kind, val = classify_custom_proxy(raw)
    if kind == 'http_proxy':
        return {
            'id': f'custom_proxy:{val}',
            'label': f'自定义代理 {val}',
            'kind': 'http_proxy',
            'prefix': '',
            'proxy_url': val,
            'use_system_proxy': False,
        }
    host = urllib.parse.urlparse(val).netloc
    return {
        'id': f'custom_mirror:{val}',
        'label': f'自定义加速 {host}',
        'kind': 'mirror',
        'prefix': val,
        'proxy_url': '',
        'use_system_proxy': False,
    }


def build_route_url(target_url: str, route: dict) -> str:
    """根据路由类型构造实际请求 URL。"""
    if (route or {}).get('kind') == 'mirror':
        prefix = str(route.get('prefix') or '').rstrip('/')
        return f'{prefix}/{target_url}'
    return target_url


def _build_opener(route: dict) -> urllib.request.OpenerDirector:
    kind = (route or {}).get('kind', 'direct')
    if kind == 'http_proxy':
        proxy_url = str(route.get('proxy_url') or '').strip()
        handler = urllib.request.ProxyHandler({'http': proxy_url, 'https': proxy_url})
        return urllib.request.build_opener(handler)
    if route.get('use_system_proxy'):
        return urllib.request.build_opener()
    return urllib.request.build_opener(urllib.request.ProxyHandler({}))


def _http_get_bytes(url: str, route: dict, timeout: float = 5.5,
                    max_bytes: int = 512 * 1024) -> tuple[bytes, str]:
    req = urllib.request.Request(
        url,
        headers={'User-Agent': _USER_AGENT, 'Accept': '*/*'},
        method='GET',
    )
    opener = _build_opener(route)
    with opener.open(req, timeout=timeout) as resp:
        ctype = str(resp.headers.get('Content-Type') or '').strip()
        data = resp.read(max_bytes)
    return data, ctype


def _html_to_text(raw_html: str) -> str:
    if not raw_html:
        return ''
    text = _LI_OPEN_RE.sub('· ', raw_html)
    text = _BR_TAG_RE.sub('\n', text)
    text = _ANY_TAG_RE.sub('', text)
    text = html.unescape(text).replace('\r\n', '\n').replace('\r', '\n')
    lines = [ln.strip() for ln in text.split('\n')]
    cleaned = '\n'.join(lines)
    return _BLANK_LINES_RE.sub('\n\n', cleaned).strip()


def _find_child(elem, tag_name: str):
    child = elem.find(f'{_ATOM_NS}{tag_name}')
    if child is None:
        child = elem.find(tag_name)
    return child


def _parse_atom_entry(entry) -> dict:
    title_el = _find_child(entry, 'title')
    updated_el = _find_child(entry, 'updated')
    id_el = _find_child(entry, 'id')
    content_el = _find_child(entry, 'content')
    link_el = _find_child(entry, 'link')

    release_url = ''
    if link_el is not None:
        release_url = str(link_el.attrib.get('href') or '').strip()

    tag = ''
    if release_url:
        m = _TAG_URL_RE.search(release_url)
        if m:
            tag = urllib.parse.unquote(m.group(1)).strip()
    if not tag and id_el is not None and id_el.text:
        tag = id_el.text.strip().rsplit('/', 1)[-1]
    if not tag:
        raise ValueError('发布条目缺少版本标签')

    parsed_ver = parse_version(tag)
    version = tag.lstrip('vV')
    if not release_url:
        release_url = f'{RELEASES_PAGE_URL}/tag/{tag}'

    title = (title_el.text or '').strip() if title_el is not None else f'v{version}'
    published_at = (updated_el.text or '').strip() if updated_el is not None else ''
    notes_html = (content_el.text or '') if content_el is not None else ''
    notes_text = _html_to_text(notes_html)

    return {
        'tag': tag,
        'version': version,
        'title': title,
        'published_at': published_at,
        'release_url': release_url,
        'notes_html': notes_html,
        'notes_text': notes_text,
        '_is_final': parsed_ver[3] == 1,
    }


def parse_releases_atom(xml_bytes: bytes) -> dict:
    """安全解析 GitHub releases.atom，优先返回最新正式 Release 元数据。"""
    if not xml_bytes:
        raise ValueError('空的发布源响应')
    root = safe_xml_fromstring(xml_bytes)
    entries = root.findall(f'{_ATOM_NS}entry') or root.findall('entry')
    if not entries:
        raise ValueError('未在发布源中找到任何版本条目')

    first_valid = None
    last_err = None
    for entry in entries:
        try:
            info = _parse_atom_entry(entry)
        except ValueError as exc:
            last_err = exc
            continue
        if info.pop('_is_final', False):
            return info
        if first_valid is None:
            first_valid = info
    if first_valid is not None:
        return first_valid
    raise ValueError(f'发布源中没有有效版本号条目：{last_err}')


def parse_sha256sums(text: str) -> dict[str, str]:
    """解析 SHA256SUMS.txt 为 {文件名: 小写64位哈希}。"""
    out: dict[str, str] = {}
    for line in str(text or '').splitlines():
        m = _SHA256_LINE_RE.match(line)
        if m:
            out[m.group(2).strip()] = m.group(1).lower()
    return out


def _probe_single_route(route: dict, timeout: float) -> dict:
    url = build_route_url(RELEASES_ATOM_URL, route)
    t0 = time.monotonic()
    try:
        data, _ctype = _http_get_bytes(url, route, timeout=timeout, max_bytes=512 * 1024)
        info = parse_releases_atom(data)
        latency_ms = max(1, int(round((time.monotonic() - t0) * 1000)))
        return {
            'route': route,
            'ok': True,
            'latency_ms': latency_ms,
            'info': info,
            'error': '',
        }
    except Exception as exc:
        latency_ms = max(1, int(round((time.monotonic() - t0) * 1000)))
        return {
            'route': route,
            'ok': False,
            'latency_ms': latency_ms,
            'info': None,
            'error': str(exc)[:140],
        }


def _dedupe_routes(routes: list[dict]) -> list[dict]:
    out: list[dict] = []
    seen: set[str] = set()
    for r in routes:
        rid = str(r.get('id') or '')
        if rid and rid not in seen:
            seen.add(rid)
            out.append(r)
    return out


def _race_auto_routes(routes: list[dict], timeout: float,
                      cancel: Optional[Callable[[], bool]] = None) -> tuple[Optional[dict], list[dict], list[dict]]:
    """并发探测直连与国内公益加速节点，优先选快速直连，否则立即选最快公益代理。"""
    if not routes:
        return None, [], []
    attempts: list[dict] = []
    ok_results: list[dict] = []
    t_start = time.monotonic()
    best_mirror: Optional[dict] = None
    grace_deadline: Optional[float] = None

    direct_futs: set = set()
    executor = concurrent.futures.ThreadPoolExecutor(max_workers=len(routes))
    try:
        fut_map = {executor.submit(_probe_single_route, r, timeout): r for r in routes}
        for fut, r in fut_map.items():
            if r.get('kind') in ('direct', 'http_proxy'):
                direct_futs.add(fut)
        pending = set(fut_map.keys())
        winner: Optional[dict] = None

        while pending:
            if cancel and cancel():
                raise RuntimeError('已取消检查更新')
            wait_sec = 0.15
            if grace_deadline is not None:
                rem = grace_deadline - time.monotonic()
                if rem <= 0:
                    winner = best_mirror
                    break
                wait_sec = min(wait_sec, max(0.02, rem))

            done, pending = concurrent.futures.wait(
                pending,
                timeout=wait_sec,
                return_when=concurrent.futures.FIRST_COMPLETED,
            )
            for fut in done:
                direct_futs.discard(fut)
                res = fut.result()
                attempts.append({
                    'id': res['route']['id'],
                    'label': res['route']['label'],
                    'ok': res['ok'],
                    'latency_ms': res['latency_ms'],
                    'error': res['error'],
                })
                if not res['ok']:
                    continue
                ok_results.append(res)
                if res['route'].get('kind') in ('direct', 'http_proxy'):
                    # 直连/自定义代理成功且在可接受时间内，直接优先使用
                    if best_mirror is None:
                        winner = res
                        break
                    if (res['latency_ms'] <= _DIRECT_MAX_FAST_MS
                            or res['latency_ms'] <= best_mirror['latency_ms'] + _DIRECT_GRACE_MS):
                        winner = res
                        break
                else:
                    if best_mirror is None or res['latency_ms'] < best_mirror['latency_ms']:
                        best_mirror = res
                    if not direct_futs:
                        winner = best_mirror
                        break
                    if grace_deadline is None:
                        elapsed = time.monotonic() - t_start
                        grace_sec = min(_DIRECT_GRACE_MS / 1000.0,
                                        max(0.0, (_DIRECT_MAX_FAST_MS / 1000.0) - elapsed))
                        grace_deadline = time.monotonic() + grace_sec
            if winner is not None:
                break

        if winner is None and ok_results:
            ok_results.sort(key=lambda x: (0 if x['route']['kind'] in ('direct', 'http_proxy') else 1, x['latency_ms']))
            winner = ok_results[0]
        return winner, attempts, sorted(ok_results, key=lambda x: x['latency_ms'])
    finally:
        executor.shutdown(wait=False, cancel_futures=True)


def _fetch_sha256_map(tag: str, routes: list[dict], timeout: float = 5.0) -> dict[str, str]:
    url = f'{RELEASE_DOWNLOAD_BASE}/{tag}/SHA256SUMS.txt'
    for r in routes:
        try:
            data, ctype = _http_get_bytes(build_route_url(url, r), r, timeout=timeout, max_bytes=65536)
            if ctype.lower().startswith('text/html'):
                continue
            mapping = parse_sha256sums(data.decode('utf-8', errors='replace'))
            if mapping:
                return mapping
        except Exception:
            continue
    return {}


def check_for_updates(
    current_version: str,
    mode: str = 'auto',
    custom_proxy: str = '',
    timeout: float = 5.5,
    cancel: Optional[Callable[[], bool]] = None,
    mirrors: Optional[tuple[tuple[str, str], ...]] = None,
) -> dict:
    """检查 GitHub 最新版本，按网络环境自动选择直连或国内公益加速代理。"""
    norm_mode = str(mode or 'auto').strip().lower()
    if norm_mode not in UPDATE_MODES:
        norm_mode = 'auto'
    custom_text = str(custom_proxy or '').strip()
    sys_proxy = _detect_system_proxy()
    has_sys_proxy = bool(sys_proxy)

    eff_mirrors = tuple(mirrors) if mirrors is not None else get_effective_mirrors()
    all_mirrors = [_make_mirror_route(name, prefix) for name, prefix in eff_mirrors]
    direct_sys = _make_direct_route(use_system_proxy=True, has_sys_proxy=has_sys_proxy)
    direct_bypass = _make_direct_route(use_system_proxy=False, has_sys_proxy=True) if has_sys_proxy else None

    custom_route: Optional[dict] = None
    if norm_mode == 'custom':
        if not custom_text:
            raise ValueError('请先填写自定义代理或加速镜像地址')
        custom_route = _make_custom_route(custom_text)
    elif custom_text:
        custom_route = _make_custom_route(custom_text)

    attempts: list[dict] = []
    winner: Optional[dict] = None
    healthy_others: list[dict] = []

    if norm_mode == 'auto':
        primary = [direct_sys]
        if direct_bypass is not None:
            primary.append(direct_bypass)
        if custom_route is not None:
            primary.append(custom_route)
        primary.extend(all_mirrors[:4])
        primary = _dedupe_routes(primary)
        winner, attempts, ok_list = _race_auto_routes(primary, timeout=timeout, cancel=cancel)
        if winner is None:
            backup = _dedupe_routes(all_mirrors[4:])
            for r in backup:
                if cancel and cancel():
                    raise RuntimeError('已取消检查更新')
                res = _probe_single_route(r, timeout=timeout)
                attempts.append({
                    'id': res['route']['id'],
                    'label': res['route']['label'],
                    'ok': res['ok'],
                    'latency_ms': res['latency_ms'],
                    'error': res['error'],
                })
                if res['ok']:
                    winner = res
                    ok_list = [res]
                    break
        healthy_others = [x['route'] for x in ok_list if winner and x['route']['id'] != winner['route']['id']]
    else:
        if norm_mode == 'direct':
            candidates = [direct_sys]
            if direct_bypass is not None:
                candidates.append(direct_bypass)
        elif norm_mode == 'proxy':
            candidates = ([custom_route] if custom_route is not None else []) + all_mirrors
        else:
            candidates = [custom_route] if custom_route is not None else []
        candidates = _dedupe_routes(candidates)
        for r in candidates:
            if cancel and cancel():
                raise RuntimeError('已取消检查更新')
            res = _probe_single_route(r, timeout=timeout)
            attempts.append({
                'id': res['route']['id'],
                'label': res['route']['label'],
                'ok': res['ok'],
                'latency_ms': res['latency_ms'],
                'error': res['error'],
            })
            if res['ok']:
                winner = res
                break

    if winner is None:
        summary = '；'.join(
            f"{a['label']} ({a['error'] or '不可达'})" for a in attempts[:4]
        )
        raise RuntimeError(f'无法连接 GitHub 及内置国内公益加速节点。详情：{summary}')

    win_route = dict(winner['route'])
    win_route['latency_ms'] = winner['latency_ms']
    info = winner['info']
    latest_version = info['version']
    tag = info['tag']
    has_update = is_newer_version(latest_version, current_version)

    # 备选下载通道：其他健康节点 + 未探测过的内置公益节点
    fallback_routes = _dedupe_routes(
        [r for r in (healthy_others + all_mirrors + ([direct_sys] if norm_mode != 'proxy' else []))
         if r['id'] != win_route['id']]
    )

    sha_map: dict[str, str] = {}
    if has_update:
        sha_routes = []
        if norm_mode != 'proxy':
            sha_routes.append(direct_sys)
            if direct_bypass is not None:
                sha_routes.append(direct_bypass)
        other_healthy = [r for r in healthy_others if r['id'] != win_route['id']]
        sha_routes.extend(other_healthy[:2])
        sha_routes.append(win_route)
        sha_map = _fetch_sha256_map(tag, _dedupe_routes(sha_routes), timeout=min(5.0, timeout))

    setup_name = f'{REPO_NAME}-{latest_version}-setup.exe'
    portable_name = f'{REPO_NAME}-{latest_version}-windows-x64.zip'
    setup_url = f'{RELEASE_DOWNLOAD_BASE}/{tag}/{setup_name}'
    portable_url = f'{RELEASE_DOWNLOAD_BASE}/{tag}/{portable_name}'

    assets = {
        'setup': {
            'filename': setup_name,
            'official_url': setup_url,
            'download_url': build_route_url(setup_url, win_route),
            'sha256': sha_map.get(setup_name, ''),
        },
        'portable': {
            'filename': portable_name,
            'official_url': portable_url,
            'download_url': build_route_url(portable_url, win_route),
            'sha256': sha_map.get(portable_name, ''),
        },
    }

    return {
        'current_version': str(current_version).lstrip('vV'),
        'latest_version': latest_version,
        'tag': tag,
        'has_update': has_update,
        'title': info['title'],
        'published_at': info['published_at'],
        'release_url': info['release_url'],
        'notes_text': info['notes_text'],
        'route': win_route,
        'fallback_routes': fallback_routes,
        'assets': assets,
        'attempts': attempts,
        'mode': norm_mode,
        'system_proxy_detected': has_sys_proxy,
    }


def download_release_asset(
    official_url: str,
    dest_path: str,
    route: dict,
    fallback_routes: Optional[list[dict]] = None,
    expected_sha256: str = '',
    timeout: float = 25.0,
    progress: Optional[Callable[[int, int, float], None]] = None,
    cancel: Optional[Callable[[], bool]] = None,
    allow_unverified: bool = False,
) -> dict:
    """流式下载发布资产，支持多镜像自动回退、取消清理与 SHA-256 校验。"""
    dest_abs = os.path.abspath(dest_path)
    parent = os.path.dirname(dest_abs) or '.'
    os.makedirs(parent, exist_ok=True)
    part_path = f'{dest_abs}.qingyan_dl.{os.getpid()}.{uuid.uuid4().hex[:8]}.part'
    expected = str(expected_sha256 or '').strip().lower()
    is_binary = dest_abs.lower().endswith(('.exe', '.zip'))
    routes = _dedupe_routes([route] + list(fallback_routes or []))
    last_err = '没有可用的下载通道'

    for cur_route in routes:
        if cancel and cancel():
            raise RuntimeError('已取消下载')
        if is_binary and not expected and cur_route.get('kind') == 'mirror' and not allow_unverified:
            last_err = '安全校验拒绝：未获取到官方 SHA-256 校验值，禁止通过第三方加速镜像保存安装文件'
            continue
        url = build_route_url(official_url, cur_route)
        req = urllib.request.Request(
            url,
            headers={'User-Agent': _USER_AGENT, 'Accept': '*/*'},
            method='GET',
        )
        opener = _build_opener(cur_route)
        t0 = time.monotonic()
        downloaded = 0
        hasher = hashlib.sha256()
        try:
            with opener.open(req, timeout=timeout) as resp:
                ctype = str(resp.headers.get('Content-Type') or '').lower()
                if is_binary and ctype.startswith((
                    'text/html', 'application/json', 'text/plain', 'application/xml', 'text/xml',
                )):
                    raise RuntimeError('通道返回了非安装文件响应（' + (ctype.split(';')[0] or 'text') + '）')
                raw_len = resp.headers.get('Content-Length')
                try:
                    total = int(raw_len) if raw_len else 0
                except (TypeError, ValueError):
                    total = 0

                with open(part_path, 'wb') as fh:
                    while True:
                        if cancel and cancel():
                            raise RuntimeError('已取消下载')
                        chunk = resp.read(_DL_CHUNK_SIZE)
                        if not chunk:
                            break
                        fh.write(chunk)
                        hasher.update(chunk)
                        downloaded += len(chunk)
                        if progress is not None:
                            elapsed = max(0.001, time.monotonic() - t0)
                            progress(downloaded, total, downloaded / elapsed)

            if downloaded <= 0:
                raise RuntimeError('下载文件内容为空')
            if total > 0 and downloaded != total:
                raise RuntimeError(f'下载不完整（已接收 {downloaded}/{total} 字节）')

            actual_sha = hasher.hexdigest().lower()
            if expected and actual_sha != expected:
                raise RuntimeError(f'SHA-256 校验不一致（期望 {expected[:12]}…，实际 {actual_sha[:12]}…）')

            last_replace_err = None
            for attempt in range(8):
                try:
                    os.replace(part_path, dest_abs)
                    last_replace_err = None
                    break
                except PermissionError as exc:
                    last_replace_err = exc
                    time.sleep(0.05 * (attempt + 1))
            if last_replace_err is not None:
                raise last_replace_err
            return {
                'path': dest_abs,
                'sha256': actual_sha,
                'verified': bool(expected),
                'size': downloaded,
                'route_label': str(cur_route.get('label') or ''),
            }
        except RuntimeError as exc:
            if os.path.exists(part_path):
                try:
                    os.remove(part_path)
                except OSError:
                    pass
            if '已取消下载' in str(exc):
                raise
            last_err = f"{cur_route.get('label', '')}: {exc}"
        except Exception as exc:
            if os.path.exists(part_path):
                try:
                    os.remove(part_path)
                except OSError:
                    pass
            last_err = f"{cur_route.get('label', '')}: {exc}"

    raise RuntimeError(f'所有下载通道均失败。最后错误：{last_err}')
