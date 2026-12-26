# -*- coding: utf-8 -*-
"""回归验证：存储并发与 Windows PermissionError 重试、AI 兼容加固、OCR EXIF 旋正与线程安全、静态质量守卫。

本脚本不依赖 PySide6 / pymupdf / RapidOCR 即可在任意环境独立运行：
    python test_maintainability_hardening.py
"""
from __future__ import annotations

import ast
import email.message
import io
import json
import os
import sys
import tempfile
import threading
import time
import unittest
import urllib.error
from pathlib import Path
from unittest import mock

ROOT = Path(__file__).resolve().parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from engine import ai_ops, backups, ocr_ops, store, web_ai_bridge  # noqa: E402


class TestStoreHardening(unittest.TestCase):
    def test_atomic_write_retries_on_transient_permission_error(self):
        with tempfile.TemporaryDirectory() as td:
            target = os.path.join(td, 'params.json')
            real_replace = os.replace
            calls = {'n': 0}

            def flaky_replace(src, dst):
                calls['n'] += 1
                if calls['n'] < 3:
                    raise PermissionError('simulated Defender lock')
                return real_replace(src, dst)

            with mock.patch('engine.store.os.replace', side_effect=flaky_replace), \
                 mock.patch('engine.store.time.sleep') as mock_sleep:
                store._atomic_write(target, {'ok': True, 'v': 1})

            self.assertEqual(calls['n'], 3)
            self.assertEqual(mock_sleep.call_count, 2)
            self.assertEqual(json.loads(Path(target).read_text(encoding='utf-8')), {'ok': True, 'v': 1})
            # 确认没有残留临时文件
            leftovers = [f for f in os.listdir(td) if f.startswith('.qingyan_')]
            self.assertEqual(leftovers, [])

    def test_param_store_and_favorites_concurrent_updates(self):
        with tempfile.TemporaryDirectory() as td:
            ps = store.ParamStore(os.path.join(td, 'params.json'))
            fav = store.Favorites(os.path.join(td, 'favorites.json'))
            errors = []

            def worker(idx: int):
                try:
                    ps.save_preset(f'preset_{idx}', '文档', '替换', {'idx': idx})
                    fav.add(f'func_{idx}', 'word', 'op')
                except Exception as exc:
                    errors.append(exc)

            threads = [threading.Thread(target=worker, args=(i,)) for i in range(12)]
            for t in threads:
                t.start()
            for t in threads:
                t.join()

            self.assertEqual(errors, [])
            self.assertEqual(len(ps.load_presets()), 12)
            self.assertEqual(len(fav.load()), 12)


class TestBackupsPathNormalization(unittest.TestCase):
    def test_without_cleaned_actions_case_insensitive_mapping(self):
        actions = [
            {'kind': 'restore', 'src': r'C:\Work\Dir\备份\a.bak', 'dst': r'C:\Work\Dir\a.txt'},
            {'kind': 'move', 'src': r'c:\work\dir', 'dst': r'C:\Work\Renamed'},
        ]
        # 模拟 Windows 下大小写不一致路径
        with mock.patch('engine.backups.os.path.normcase', side_effect=lambda s: str(s).lower()), \
             mock.patch('engine.backups.os.sep', '\\'):
            kept = backups.without_cleaned_actions(actions, [r'c:\work\renamed\备份\a.bak'])
        self.assertEqual(len(kept), 1)
        self.assertEqual(kept[0]['kind'], 'move')


class TestAiOpsHardening(unittest.TestCase):
    def test_parse_json_obj_handles_bom_and_trailing_commas(self):
        raw = '\ufeff```json\n{"summary": "测试摘要", "key_points": ["a", "b",],}\n```'
        data = ai_ops._parse_json_obj(raw)
        self.assertEqual(data['summary'], '测试摘要')
        self.assertEqual(data['key_points'], ['a', 'b'])

    def test_fixed_temperature_reasoning_models_omit_temperature(self):
        for model in ('o1', 'o1-mini', 'o3-mini', 'o4-mini', 'openai/o3-mini'):
            payload = json.loads(ai_ops._build_chat_payload(model, [{'role': 'user', 'content': 'hi'}], 0.2))
            self.assertNotIn('temperature', payload, msg=f'model={model}')
        normal = json.loads(ai_ops._build_chat_payload('gpt-4o-mini', [{'role': 'user', 'content': 'hi'}], 0.3))
        self.assertEqual(normal['temperature'], 0.3)

    def test_chat_completion_sets_user_agent_and_handles_403(self):
        captured = {}

        def fake_urlopen(req, timeout=60):
            captured['ua'] = req.get_header('User-agent')
            hdrs = email.message.Message()
            raise urllib.error.HTTPError(
                req.full_url, 403, 'Forbidden', hdrs, io.BytesIO(b'cloudflare block'),
            )

        cfg = {'base_url': 'https://example.com/v1', 'model': 'deepseek-chat', 'api_key': 'sk-test'}
        with mock.patch('engine.ai_ops.urllib.request.urlopen', side_effect=fake_urlopen):
            with self.assertRaises(RuntimeError) as ctx:
                ai_ops.chat_completion(cfg, [{'role': 'user', 'content': 'hi'}], max_retries=0)
        self.assertIn('QingYanToolbox', captured.get('ua', ''))
        self.assertIn('HTTP 403', str(ctx.exception))

    def test_retry_delay_respects_retry_after_header(self):
        hdrs = email.message.Message()
        hdrs['Retry-After'] = '2.5'
        exc = urllib.error.HTTPError('https://example.com', 429, 'Too Many Requests', hdrs, io.BytesIO(b''))
        self.assertAlmostEqual(ai_ops._retry_delay(0, exc), 2.5)
        # 超过上限时限制在 8 秒内
        hdrs2 = email.message.Message()
        hdrs2['Retry-After'] = '120'
        exc2 = urllib.error.HTTPError('https://example.com', 429, 'Too Many Requests', hdrs2, io.BytesIO(b''))
        self.assertAlmostEqual(ai_ops._retry_delay(0, exc2), 8.0)

    def test_ai_presets_preserve_ollama_first(self):
        self.assertTrue(ai_ops.AI_PRESETS[0][0].startswith('Ollama'))
        self.assertGreaterEqual(len(ai_ops.AI_PRESETS), 9)


class TestOcrOpsHardening(unittest.TestCase):
    def test_ocr_image_boxes_applies_exif_transpose(self):
        from PIL import Image

        with tempfile.TemporaryDirectory() as td:
            img_path = os.path.join(td, 'rotated.jpg')
            # 原始 40x20 横图，写入 EXIF Orientation=6 (顺时针 90°)，旋正后应为 20x40 竖图
            im = Image.new('RGB', (40, 20), (255, 255, 255))
            exif = im.getexif()
            exif[0x0112] = 6
            im.save(img_path, 'JPEG', exif=exif)

            seen_shapes = []

            def fake_ocr(arr):
                seen_shapes.append(arr.shape)
                return ([([[0, 0], [10, 0], [10, 10], [0, 10]], 'OK', 0.99)], None)

            with mock.patch('engine.ocr_ops._get_ocr', return_value=fake_ocr):
                boxes = ocr_ops.ocr_image_boxes(img_path)

            self.assertEqual(len(boxes), 1)
            self.assertEqual(boxes[0][1], 'OK')
            # numpy shape is (height, width, 3) => (40, 20, 3) after 90° EXIF transpose
            self.assertEqual(seen_shapes[0][:2], (40, 20))

    def test_get_ocr_thread_safe_single_init(self):
        init_count = {'n': 0}

        class FakeRapidOCR:
            def __init__(self, **kwargs):
                time.sleep(0.02)
                init_count['n'] += 1

        fake_mod = type(sys)('rapidocr_onnxruntime')
        fake_mod.RapidOCR = FakeRapidOCR

        old_engine = ocr_ops._OCR_ENGINE
        ocr_ops._OCR_ENGINE = None
        results = []
        try:
            with mock.patch.dict(sys.modules, {'rapidocr_onnxruntime': fake_mod}):
                def worker():
                    results.append(ocr_ops._get_ocr())

                threads = [threading.Thread(target=worker) for _ in range(6)]
                for t in threads:
                    t.start()
                for t in threads:
                    t.join()
        finally:
            ocr_ops._OCR_ENGINE = old_engine

        self.assertEqual(init_count['n'], 1)
        self.assertEqual(len({id(x) for x in results}), 1)


class TestStaticQualityGuards(unittest.TestCase):
    def test_no_non_bmp_emojis_in_app_ui(self):
        bad = []
        for py in (ROOT / 'app').rglob('*.py'):
            txt = py.read_text(encoding='utf-8')
            for lineno, line in enumerate(txt.splitlines(), 1):
                for ch in line:
                    if ord(ch) > 0xFFFF:
                        bad.append(f'{py.relative_to(ROOT)}:{lineno}: U+{ord(ch):X}')
        self.assertEqual(bad, [], msg='UI 代码中禁止出现非 BMP Emoji')

    def test_all_python_files_parse_cleanly(self):
        for py in ROOT.rglob('*.py'):
            if any(part in {'.git', '__pycache__', 'build', 'dist', '.verification_data'} for part in py.parts):
                continue
            ast.parse(py.read_text(encoding='utf-8'), filename=str(py))

    def test_no_undefined_globals_in_app_and_engine(self):
        import builtins
        import symtable

        builtin_names = set(dir(builtins)) | {
            '__file__', '__name__', '__doc__', '__package__',
            '__spec__', '__annotations__', '__class__', 'WindowsError',
        }

        def scan(tbl, mod_assigned, rel):
            found = []
            for sym in tbl.get_symbols():
                if sym.is_global() and sym.is_referenced() and not sym.is_assigned() and not sym.is_imported():
                    name = sym.get_name()
                    if name not in mod_assigned and name not in builtin_names:
                        found.append(f'{rel}:{tbl.get_name()}:{name}')
            for child in tbl.get_children():
                found.extend(scan(child, mod_assigned, rel))
            return found

        missing = []
        scan_paths = []
        for sub in ('app', 'engine'):
            scan_paths.extend(sorted((ROOT / sub).rglob('*.py')))
        for root_py in ('installer_entry.py', 'make_installer.py', 'main.py', 'smoke_test.py'):
            cand = ROOT / root_py
            if cand.is_file():
                scan_paths.append(cand)
        if (ROOT / 'scripts').is_dir():
            scan_paths.extend(sorted((ROOT / 'scripts').glob('*.py')))
        for py in scan_paths:
            st = symtable.symtable(py.read_text(encoding='utf-8'), str(py), 'exec')
            mod_assigned = {
                s.get_name() for s in st.get_symbols()
                if s.is_assigned() or s.is_imported() or s.is_namespace()
            }
            missing.extend(scan(st, mod_assigned, py.relative_to(ROOT)))
        self.assertEqual(missing, [], msg=f'发现未定义全局引用/缺失 import: {missing}')




class TestWebAiBridge(unittest.TestCase):
    def test_all_seven_domestic_web_channels_registered(self):
        self.assertEqual(len(web_ai_bridge.WEB_AI_CHANNELS), 7)
        preset_urls = {u for _n, u, _m in ai_ops.AI_PRESETS}
        for ch in web_ai_bridge.WEB_AI_CHANNELS:
            self.assertIn(web_ai_bridge.WEB_BRIDGE_PREFIX + ch['key'], preset_urls)
        self.assertIn('http://127.0.0.1:8000/v1', preset_urls)

    def test_resolve_builtin_and_custom_channels(self):
        ch = web_ai_bridge.resolve_web_channel('web_bridge://deepseek-web')
        self.assertIsNotNone(ch)
        self.assertEqual(ch['url'], 'https://chat.deepseek.com')
        custom = web_ai_bridge.resolve_web_channel('web_bridge://https://chat.example.com/app')
        self.assertIsNotNone(custom)
        self.assertEqual(custom['url'], 'https://chat.example.com/app')
        self.assertIsNone(web_ai_bridge.resolve_web_channel('web_bridge://invalid'))

    def test_web_bridge_test_connection_is_offline_ready(self):
        ok, msg = ai_ops.test_connection({'base_url': 'web_bridge://kimi-web', 'model': 'kimi-web'})
        self.assertTrue(ok)
        self.assertIn('Kimi', msg)

    def test_profile_lifecycle_and_prompt_formatting(self):
        with tempfile.TemporaryDirectory() as td:
            with mock.patch('engine.web_ai_bridge.data_dir', return_value=td):
                pdir = Path(web_ai_bridge.profile_dir_for_channel('deepseek-web'))
                self.assertFalse(web_ai_bridge.has_saved_profile('deepseek-web'))
                pdir.mkdir(parents=True, exist_ok=True)
                (pdir / 'Cookies').write_text('dummy', encoding='utf-8')
                self.assertTrue(web_ai_bridge.has_saved_profile('deepseek-web'))
                ok, _msg = web_ai_bridge.clear_web_ai_profile('deepseek-web')
                self.assertTrue(ok)
                self.assertFalse(web_ai_bridge.has_saved_profile('deepseek-web'))

        prompt = web_ai_bridge.format_messages_for_web_prompt([
            {'role': 'system', 'content': '只输出 JSON'},
            {'role': 'user', 'content': '帮我汇总合同'},
        ])
        self.assertIn('只输出 JSON', prompt)
        self.assertIn('帮我汇总合同', prompt)




class TestAiPracticalUpgrades(unittest.TestCase):
    def test_fetch_models_openai_ollama_and_web_bridge(self):
        # 1. web_bridge offline mode
        ok, models, _msg = ai_ops.fetch_models({'base_url': 'web_bridge://deepseek-web'})
        self.assertTrue(ok)
        self.assertEqual(models, ['deepseek-web'])

        # 2. OpenAI /v1/models
        class FakeResp:
            def __init__(self, body: bytes):
                self._body = body
            def read(self):
                return self._body
            def __enter__(self):
                return self
            def __exit__(self, *args):
                return False

        with mock.patch(
            'engine.ai_ops.urllib.request.urlopen',
            return_value=FakeResp(b'{"data": [{"id": "deepseek-reasoner"}, {"id": "deepseek-chat"}]}'),
        ):
            ok, models, _msg = ai_ops.fetch_models({'base_url': 'https://api.deepseek.com/v1', 'api_key': 'sk-1'})
        self.assertTrue(ok)
        self.assertEqual(models, ['deepseek-chat', 'deepseek-reasoner'])

        # 3. Ollama fallback /api/tags
        calls = {'n': 0}
        def fake_ollama(req, timeout=12):
            calls['n'] += 1
            if calls['n'] == 1:
                raise urllib.error.URLError('not found')
            return FakeResp(b'{"models": [{"name": "qwen2.5:14b"}, {"name": "qwen2.5:7b"}]}')

        with mock.patch('engine.ai_ops.urllib.request.urlopen', side_effect=fake_ollama):
            ok, models, _msg = ai_ops.fetch_models({'base_url': 'http://127.0.0.1:11434/v1'})
        self.assertTrue(ok)
        self.assertEqual(models, ['qwen2.5:14b', 'qwen2.5:7b'])

    def test_param_store_ai_templates_crud(self):
        with tempfile.TemporaryDirectory() as td:
            ps = store.ParamStore(os.path.join(td, 'params.json'))
            ps.save_ai_template('月度发票汇总', '提取所有发票号与金额生成 Excel')
            tpls = ps.load_ai_templates()
            self.assertIn('月度发票汇总', tpls)
            self.assertEqual(tpls['月度发票汇总']['prompt'], '提取所有发票号与金额生成 Excel')
            ps.delete_ai_template('月度发票汇总')
            self.assertEqual(ps.load_ai_templates(), {})

    def test_export_ai_run_report(self):
        with tempfile.TemporaryDirectory() as td:
            rpt = ai_ops.export_ai_run_report(
                td,
                '汇总三份合同为 Excel 台账',
                [{'title': '提取合同字段', 'status': '完成', 'detail': '3 份'}],
                [os.path.join(td, '合同台账.xlsx')],
            )
            self.assertTrue(os.path.isfile(rpt))
            body = Path(rpt).read_text(encoding='utf-8')
            self.assertIn('汇总三份合同为 Excel 台账', body)
            self.assertIn('合同台账.xlsx', body)


if __name__ == '__main__':
    unittest.main(verbosity=2)
