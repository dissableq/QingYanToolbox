# -*- coding: utf-8 -*-
"""国内常用网页版 AI 反代通道（免 API Key，独立浏览器会话隔离 + 提示词桥接）。

设计目标：
- 不引入 PySide6-WebEngine / Chromium 体积膨胀，零新增第三方依赖；
- 默认完全离线，仅在用户主动点击「打开网页登录」或使用网页反代通道时唤起本机浏览器；
- 优先使用本机已安装的 Edge / Chrome 独立应用窗口（--user-data-dir + --app），
  为 7 个国内常用网页 AI 分配彼此隔离的登录缓存目录，账号互不串号，支持一键清除会话。
"""
from __future__ import annotations

import os
import re
import shutil
import subprocess
import sys
import urllib.parse
import webbrowser
from typing import Optional

from engine.store import data_dir

WEB_BRIDGE_PREFIX = 'web_bridge://'

WEB_AI_CHANNELS = (
    {
        'key': 'deepseek-web',
        'name': 'DeepSeek 网页版',
        'preset': 'DeepSeek 网页版 (免 Key 反代)',
        'url': 'https://chat.deepseek.com',
        'model': 'deepseek-web',
        'hint': '扫码/账号登录后免 API Key，适合复杂文档整理、公式与脚本生成',
    },
    {
        'key': 'doubao-web',
        'name': '豆包网页版',
        'preset': '豆包网页版 (免 Key 反代)',
        'url': 'https://www.doubao.com/chat/',
        'model': 'doubao-web',
        'hint': '字节跳动豆包网页端，登录账号即可免费对话与生成表格/文案',
    },
    {
        'key': 'kimi-web',
        'name': 'Kimi 网页版',
        'preset': 'Kimi 网页版 (免 Key 反代)',
        'url': 'https://kimi.moonshot.cn/',
        'model': 'kimi-web',
        'hint': 'Moonshot Kimi 网页端，擅长整篇长 Word/PDF 分析与结构提取',
    },
    {
        'key': 'qwen-web',
        'name': '通义千问网页版',
        'preset': '通义千问网页版 (免 Key 反代)',
        'url': 'https://tongyi.aliyun.com/qianwen/',
        'model': 'qwen-web',
        'hint': '阿里云通义千问网页端，中文办公文档与表格理解稳定',
    },
    {
        'key': 'yuanbao-web',
        'name': '腾讯元宝',
        'preset': '腾讯元宝 (免 Key 反代)',
        'url': 'https://yuanbao.tencent.com/chat/',
        'model': 'yuanbao-web',
        'hint': '支持微信/QQ 扫码登录，内置混元与 DeepSeek 能力',
    },
    {
        'key': 'chatglm-web',
        'name': '智谱清言',
        'preset': '智谱清言 (免 Key 反代)',
        'url': 'https://chatglm.cn/main/alltoolsdetail',
        'model': 'chatglm-web',
        'hint': '智谱清言网页端，支持文档总结、数据分析与方案撰写',
    },
    {
        'key': 'yiyan-web',
        'name': '文心一言',
        'preset': '文心一言 (免 Key 反代)',
        'url': 'https://yiyan.baidu.com/',
        'model': 'yiyan-web',
        'hint': '百度文心一言网页端，登录后可直接联动文档写作与润色',
    },
)

_CHANNEL_MAP = {ch['key']: ch for ch in WEB_AI_CHANNELS}


def is_web_bridge_url(raw_url: str) -> bool:
    return (raw_url or '').strip().lower().startswith(WEB_BRIDGE_PREFIX)


def resolve_web_channel(url_or_key: str) -> Optional[dict]:
    """根据 web_bridge://<key>、频道 key 或自定义 web_bridge://https://... 解析通道信息。"""
    raw = (url_or_key or '').strip()
    if not raw:
        return None
    if raw.lower().startswith(WEB_BRIDGE_PREFIX):
        body = raw[len(WEB_BRIDGE_PREFIX):].strip()
    else:
        body = raw
    if body in _CHANNEL_MAP:
        return dict(_CHANNEL_MAP[body])
    parsed = urllib.parse.urlparse(body)
    if parsed.scheme.lower() in ('http', 'https') and parsed.netloc:
        safe_key = re.sub(r'[^a-zA-Z0-9_-]+', '_', parsed.netloc).strip('_') or 'custom'
        return {
            'key': f'custom-{safe_key}',
            'name': f'自定义网页 AI ({parsed.netloc})',
            'preset': '自定义网页 AI',
            'url': body,
            'model': 'web-custom',
            'hint': '自定义网页版 AI 通道（免 API Key）',
        }
    return None


def profile_dir_for_channel(key: str) -> str:
    safe = re.sub(r'[^a-zA-Z0-9_-]+', '_', (key or 'default').strip()) or 'default'
    root = os.path.join(data_dir(), 'webai_profiles')
    return os.path.join(root, safe)


def has_saved_profile(key: str) -> bool:
    pdir = profile_dir_for_channel(key)
    if not os.path.isdir(pdir):
        return False
    try:
        with os.scandir(pdir) as it:
            return any(it)
    except OSError:
        return False


def clear_web_ai_profile(key: str) -> tuple[bool, str]:
    """清理指定网页 AI 通道的独立登录缓存目录。"""
    pdir = profile_dir_for_channel(key)
    if not os.path.exists(pdir):
        return True, '当前没有需要清理的登录缓存'
    try:
        shutil.rmtree(pdir)
        return True, '已清除该网页通道的独立登录缓存'
    except Exception as exc:
        return False, f'清理失败（请先关闭对应的网页登录窗口再重试）：{exc}'


def find_chromium_browser() -> Optional[tuple[str, str]]:
    """探测本机 Edge / Chrome 可执行文件，用于以独立应用窗口承载网页 AI 登录态。"""
    candidates: list[tuple[str, str]] = []
    if sys.platform == 'win32':
        env_dirs = [
            os.environ.get('PROGRAMFILES(X86)', ''),
            os.environ.get('PROGRAMFILES', ''),
            os.environ.get('LOCALAPPDATA', ''),
        ]
        rel_paths = [
            ('Microsoft Edge', os.path.join('Microsoft', 'Edge', 'Application', 'msedge.exe')),
            ('Google Chrome', os.path.join('Google', 'Chrome', 'Application', 'chrome.exe')),
        ]
        for base in env_dirs:
            if not base:
                continue
            for label, rel in rel_paths:
                candidates.append((label, os.path.join(base, rel)))
        for label, exe in (('Microsoft Edge', 'msedge'), ('Google Chrome', 'chrome')):
            found = shutil.which(exe)
            if found:
                candidates.append((label, found))
    else:
        for label, exe in (
            ('Microsoft Edge', 'microsoft-edge'),
            ('Google Chrome', 'google-chrome'),
            ('Chromium', 'chromium'),
            ('Chromium', 'chromium-browser'),
        ):
            found = shutil.which(exe)
            if found:
                candidates.append((label, found))

    for label, path in candidates:
        if path and os.path.isfile(path):
            return label, path
    return None


def open_web_ai_window(url_or_key: str) -> tuple[bool, str]:
    """打开指定网页 AI 的独立登录/对话窗口（优先 Edge/Chrome 独立隔离窗口，否则回退默认浏览器）。"""
    ch = resolve_web_channel(url_or_key)
    if not ch:
        return False, '无效的网页 AI 通道地址'
    target_url = ch['url']
    parsed = urllib.parse.urlparse(target_url)
    if parsed.scheme.lower() not in ('http', 'https') or not parsed.netloc:
        return False, '网页 AI 地址仅支持 http:// 或 https://'

    browser = find_chromium_browser()
    if browser:
        label, exe = browser
        pdir = profile_dir_for_channel(ch['key'])
        os.makedirs(pdir, exist_ok=True)
        args = [
            exe,
            f'--user-data-dir={pdir}',
            f'--app={target_url}',
            '--new-window',
            '--window-size=1120,760',
        ]
        try:
            kwargs: dict = {'stdout': subprocess.DEVNULL, 'stderr': subprocess.DEVNULL}
            if sys.platform == 'win32':
                kwargs['creationflags'] = getattr(subprocess, 'DETACHED_PROCESS', 0) | getattr(
                    subprocess, 'CREATE_NEW_PROCESS_GROUP', 0
                )
            subprocess.Popen(args, **kwargs)
            return True, f'已通过 {label} 独立会话窗口打开「{ch["name"]}」'
        except Exception:
            pass

    try:
        webbrowser.open(target_url)
        return True, f'已通过系统默认浏览器打开「{ch["name"]}」'
    except Exception as exc:
        return False, f'打开浏览器失败：{exc}'


def format_messages_for_web_prompt(messages: list) -> str:
    """将 OpenAI messages 列表整理为可直接粘贴到网页版 AI 的完整中文提示词。"""
    sys_parts: list[str] = []
    conv_parts: list[str] = []
    for msg in messages or ():
        if not isinstance(msg, dict):
            continue
        role = str(msg.get('role') or 'user').strip().lower()
        content = msg.get('content')
        if isinstance(content, list):
            # 兼容多模态 content 数组：提取文本段
            text_bits = []
            for part in content:
                if isinstance(part, dict) and part.get('type') == 'text':
                    text_bits.append(str(part.get('text') or ''))
            text = '\n'.join(b for b in text_bits if b).strip()
        else:
            text = str(content or '').strip()
        if not text:
            continue
        if role == 'system':
            sys_parts.append(text)
        elif role == 'assistant':
            conv_parts.append(f'【上一轮回复】\n{text}')
        else:
            conv_parts.append(text)

    blocks: list[str] = []
    if sys_parts:
        blocks.append('【系统角色与输出格式要求（请严格遵守）】\n' + '\n'.join(sys_parts))
    if conv_parts:
        blocks.append('【本次任务内容】\n' + '\n\n'.join(conv_parts))
    return '\n\n'.join(blocks).strip()
