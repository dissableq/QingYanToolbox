# -*- coding: utf-8 -*-
"""Phase 1 hardening regression tests (security, data integrity, updater, CLI & installer).

Core tests run using only Python's standard library (plus unittest.mock) so they
can execute in minimal CI/Linux environments. Tests that require optional third-party
libraries (openpyxl/docx/pptx/pypdf/pymupdf) automatically skip when unavailable.
"""
from __future__ import annotations

import hashlib
import importlib.util
import io
import json
import os
import sys
import tempfile
import threading
import time
import unittest
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime
from pathlib import Path
from unittest import mock

ROOT = Path(__file__).resolve().parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from engine import ai_ops, ai_sandbox, archive_ops, backups, core, ops, store, update_ops  # noqa: E402
from engine.ops_modules import media_files_ops  # noqa: E402
import installer_entry  # noqa: E402

HAS_OPENPYXL = importlib.util.find_spec('openpyxl') is not None
HAS_DOCX = importlib.util.find_spec('docx') is not None
HAS_PPTX = importlib.util.find_spec('pptx') is not None
HAS_PYMUPDF = importlib.util.find_spec('pymupdf') is not None


class _FakeStreamResp(io.BytesIO):
    def __init__(self, data: bytes, ctype: str, content_length: int | None = None):
        super().__init__(data)
        total = len(data) if content_length is None else content_length
        self.headers = {'Content-Type': ctype, 'Content-Length': str(total)}

    def __enter__(self):
        return self

    def __exit__(self, *args):
        self.close()


class _FakeOpener:
    def __init__(self, data: bytes, ctype: str, content_length: int | None = None):
        self._data = data
        self._ctype = ctype
        self._content_length = content_length

    def open(self, req, timeout=25.0):
        return _FakeStreamResp(self._data, self._ctype, self._content_length)


class TestAiSandboxHardening(unittest.TestCase):
    def test_ast_blocks_dangerous_module_attrs_and_format_map(self):
        for bad in (
            'import engine.safety as s\ns.threading.Thread(target=lambda: None)\n',
            'import engine.safety as s\ns.os.system("whoami")\n',
            'x = "{a}".format_map({"a": 1})\n',
        ):
            with self.assertRaises(ValueError, msg=bad):
                ai_sandbox.validate_script_ast(bad)
        # os.path must remain allowed
        ai_sandbox.validate_script_ast('import os.path\np = os.path.join("a", "b")\n')

    def test_process_wide_audit_hook_blocks_child_thread_escape(self):
        with tempfile.TemporaryDirectory() as td:
            out_dir = os.path.join(td, 'out')
            outside = os.path.join(td, 'secret.txt')
            Path(outside).write_text('TOP_SECRET', encoding='utf-8')
            os.makedirs(out_dir, exist_ok=True)
            state = ai_sandbox._build_read_allowlist([], os.path.realpath(out_dir))
            state['work_tmp'] = os.path.join(out_dir, '_work_tmp')
            state['allow_net'] = False

            ai_sandbox._install_audit_hook()
            prev = ai_sandbox._PROCESS_SANDBOX_STATE
            ai_sandbox._PROCESS_SANDBOX_STATE = state
            errors = []
            try:
                def child():
                    try:
                        with open(outside, encoding='utf-8') as fh:
                            fh.read()
                    except PermissionError as exc:
                        errors.append(str(exc))

                t = threading.Thread(target=child)
                t.start()
                t.join(timeout=5.0)
            finally:
                ai_sandbox._PROCESS_SANDBOX_STATE = prev

            self.assertEqual(len(errors), 1, 'Child thread must be blocked by process-wide audit hook')

    def test_safe_import_wraps_from_pymupdf_import(self):
        """Run _execute_in_current_process check without needing real pymupdf installed."""
        fake_pymupdf = type(sys)('pymupdf')
        fake_pymupdf.open = lambda *a, **k: 'RAW_OPEN'
        fake_pymupdf.Document = lambda *a, **k: 'RAW_DOC'
        fake_pymupdf.Rect = lambda *a: ('RECT', a)

        # Validate the _safe_import logic directly by inspecting the module's source behavior
        # via a minimal mock of the sibling imports used inside _execute_in_current_process.
        fake_docx = type(sys)('docx')
        fake_openpyxl = type(sys)('openpyxl')
        fake_pil = type(sys)('PIL')
        fake_pil.Image = object
        fake_pil.ImageDraw = object
        fake_pil.ImageFilter = object
        fake_pil.ImageOps = object
        fake_pptx = type(sys)('pptx')
        fake_pptx.Presentation = object

        with tempfile.TemporaryDirectory() as td:
            out_dir = os.path.join(td, 'out')
            outside = os.path.join(td, 'outside.pdf')
            Path(outside).write_bytes(b'%PDF-1.4')
            with mock.patch.dict(sys.modules, {
                'pymupdf': fake_pymupdf,
                'docx': fake_docx,
                'openpyxl': fake_openpyxl,
                'PIL': fake_pil,
                'pptx': fake_pptx,
            }):
                res = ai_sandbox._execute_in_current_process(
                    f'from pymupdf import open as pdf_open\npdf_open({outside!r})\n',
                    input_files=[],
                    out_dir=out_dir,
                )
            self.assertFalse(res['ok'])
            self.assertIn('PermissionError', res['error'])

    def test_run_sandbox_script_filters_secret_env_and_caps_ai_ask(self):
        captured_env = {}

        class FakeProc:
            def __init__(self, cmd, **kw):
                captured_env.update(kw.get('env') or {})
                self.stdin = io.StringIO()
                asks = [
                    ai_sandbox._PROTO_ASK + json.dumps({'prompt': f'p{i}'}) + '\n'
                    for i in range(ai_sandbox._MAX_AI_ASKS + 3)
                ]
                asks.append(ai_sandbox._PROTO_RES + json.dumps({'ok': True, 'logs': 'done', 'error': ''}) + '\n')
                self.stdout = io.StringIO(''.join(asks))
                self.stderr = io.StringIO('')
                self.returncode = 0

            def poll(self):
                return 0

            def wait(self, timeout=None):
                return 0

            def terminate(self):
                pass

            def kill(self):
                pass

        ask_calls = {'n': 0}

        def fake_ask(prompt: str) -> str:
            ask_calls['n'] += 1
            return 'ok:' + prompt

        with tempfile.TemporaryDirectory() as td, \
             mock.patch.dict(os.environ, {'OPENAI_API_KEY': 'sk-secret', 'MY_CLOUD_TOKEN': 'tok-xyz'}), \
             mock.patch('engine.ai_sandbox.subprocess.Popen', side_effect=FakeProc):
            res = ai_sandbox.run_sandbox_script('print("hi")\n', [], td, ai_ask_fn=fake_ask, timeout_sec=10.0)

        self.assertTrue(res['ok'])
        self.assertNotIn('OPENAI_API_KEY', captured_env)
        self.assertNotIn('MY_CLOUD_TOKEN', captured_env)
        self.assertEqual(ask_calls['n'], ai_sandbox._MAX_AI_ASKS)


class TestUpdateOpsHardening(unittest.TestCase):
    def test_semver_dotted_prerelease_comparison(self):
        self.assertTrue(update_ops.is_newer_version('5.14.0-rc.2', '5.14.0-rc.1'))
        self.assertTrue(update_ops.is_newer_version('5.14.0-rc.1', '5.14.0-beta.3'))
        self.assertTrue(update_ops.is_newer_version('5.14.0', '5.14.0-rc.2'))
        self.assertFalse(update_ops.is_newer_version('5.14.0-rc.1', '5.14.0'))

    def test_parse_releases_atom_skips_invalid_and_prefers_final(self):
        atom = b'''<?xml version="1.0" encoding="UTF-8"?>
        <feed xmlns="http://www.w3.org/2005/Atom">
          <entry>
            <id>tag:github.com,2008:Repository/1/nightly</id>
            <title>Nightly</title>
            <updated>2026-12-25T00:00:00Z</updated>
            <link rel="alternate" href="https://github.com/dissableq/QingYanToolbox/releases/tag/nightly"/>
          </entry>
          <entry>
            <id>tag:github.com,2008:Repository/1/v5.14.0-rc.1</id>
            <title>v5.14.0-rc.1</title>
            <updated>2026-12-24T00:00:00Z</updated>
            <link rel="alternate" href="https://github.com/dissableq/QingYanToolbox/releases/tag/v5.14.0-rc.1"/>
          </entry>
          <entry>
            <id>tag:github.com,2008:Repository/1/v5.13.1</id>
            <title>v5.13.1</title>
            <updated>2026-12-23T00:00:00Z</updated>
            <link rel="alternate" href="https://github.com/dissableq/QingYanToolbox/releases/tag/v5.13.1"/>
          </entry>
        </feed>'''
        with mock.patch('engine.update_ops.safe_xml_fromstring', side_effect=ET.fromstring):
            info = update_ops.parse_releases_atom(atom)
        self.assertEqual(info['version'], '5.13.1')
        self.assertEqual(info['tag'], 'v5.13.1')

    def test_download_rejects_unverified_mirror_truncated_and_json_body(self):
        payload = b'MZ-binary-payload-data'
        sha = hashlib.sha256(payload).hexdigest()
        mirror = {'id': 'm1', 'label': 'mirror-1', 'kind': 'mirror', 'prefix': 'https://m.example/', 'use_system_proxy': False}
        url = 'https://github.com/dissableq/QingYanToolbox/releases/download/v5.14.0/setup.exe'

        with tempfile.TemporaryDirectory() as td:
            dest = os.path.join(td, 'setup.exe')
            # 1) Mirror without SHA-256 must be rejected by default
            with mock.patch('engine.update_ops._build_opener', return_value=_FakeOpener(payload, 'application/octet-stream')):
                with self.assertRaises(RuntimeError) as ctx:
                    update_ops.download_release_asset(url, dest, mirror, expected_sha256='')
            self.assertIn('SHA-256', str(ctx.exception))
            self.assertFalse(os.path.exists(dest))

            # 2) Truncated Content-Length must be rejected
            with mock.patch('engine.update_ops._build_opener', return_value=_FakeOpener(payload, 'application/octet-stream', content_length=len(payload) + 100)):
                with self.assertRaises(RuntimeError) as ctx:
                    update_ops.download_release_asset(url, dest, mirror, expected_sha256=sha)
            self.assertIn('不完整', str(ctx.exception))
            self.assertFalse(os.path.exists(dest))

            # 3) JSON error body must be rejected for binary assets
            with mock.patch('engine.update_ops._build_opener', return_value=_FakeOpener(b'{"error":"bad"}', 'application/json')):
                with self.assertRaises(RuntimeError):
                    update_ops.download_release_asset(url, dest, mirror, expected_sha256=sha)
            self.assertFalse(os.path.exists(dest))

    def test_download_retries_os_replace_on_permission_error(self):
        payload = b'MZ-binary-payload-retry'
        sha = hashlib.sha256(payload).hexdigest()
        direct = {'id': 'd1', 'label': 'direct', 'kind': 'direct', 'prefix': '', 'use_system_proxy': False}
        url = 'https://github.com/dissableq/QingYanToolbox/releases/download/v5.14.0/setup.exe'
        real_replace = os.replace
        calls = {'n': 0}

        def flaky(src, dst):
            calls['n'] += 1
            if calls['n'] < 3:
                raise PermissionError('Defender lock')
            return real_replace(src, dst)

        with tempfile.TemporaryDirectory() as td:
            dest = os.path.join(td, 'setup.exe')
            with mock.patch('engine.update_ops._build_opener', return_value=_FakeOpener(payload, 'application/octet-stream')), \
                 mock.patch('engine.update_ops.os.replace', side_effect=flaky), \
                 mock.patch('engine.update_ops.time.sleep'):
                res = update_ops.download_release_asset(url, dest, direct, expected_sha256=sha)
            self.assertEqual(calls['n'], 3)
            self.assertTrue(res['verified'])
            self.assertEqual(Path(dest).read_bytes(), payload)


class TestArchiveAndDataIntegrity(unittest.TestCase):
    def test_extract_zip_rejects_leading_slash_and_zip_bomb(self):
        with tempfile.TemporaryDirectory() as td:
            evil_abs = os.path.join(td, 'abs.zip')
            with zipfile.ZipFile(evil_abs, 'w') as zf:
                zf.writestr('/etc/passwd', b'root:x:0:0')
            out_dir = os.path.join(td, 'out_abs')
            self.assertEqual(archive_ops.extract_zip_utf8(evil_abs, out_dir), [])
            self.assertFalse(os.path.exists(os.path.join(out_dir, 'etc', 'passwd')))

            big_zip = os.path.join(td, 'big.zip')
            with zipfile.ZipFile(big_zip, 'w', compression=zipfile.ZIP_DEFLATED) as zf:
                zf.writestr('bomb.txt', b'A' * 4096)
            with self.assertRaises(ValueError):
                archive_ops.extract_zip_utf8(big_zip, os.path.join(td, 'out_big'), max_total_bytes=1024)

            res = ops.process_zip(big_zip, {'out_dir': os.path.join(td, 'out_ops'), 'max_extract_bytes': 1024})
            self.assertEqual(res.status, 'fail')

    def test_param_store_preserves_config_on_permission_error_and_backs_up_corrupt(self):
        with tempfile.TemporaryDirectory() as td:
            cfg_path = os.path.join(td, 'params.json')
            ps = store.ParamStore(cfg_path)
            ps.save_preset('重要方案', 'Word 工具', '查找替换', {'find': 'A'})

            real_open = open

            def flaky_open(file, *args, **kwargs):
                if os.path.abspath(str(file)) == os.path.abspath(cfg_path) and ('r' in str(args[0]) if args else True):
                    raise PermissionError('locked')
                return real_open(file, *args, **kwargs)

            with mock.patch('builtins.open', side_effect=flaky_open), \
                 mock.patch('engine.store.time.sleep'):
                with self.assertRaises(PermissionError):
                    ps.save_ui({'last_page': '首页'})
            # Original preset must NOT be wiped
            self.assertIn('重要方案', ps.load_presets())

            # Corrupt JSON must be backed up before reset
            Path(cfg_path).write_text('{bad json', encoding='utf-8')
            self.assertEqual(ps.load_presets(), {})
            corrupt_baks = [f for f in os.listdir(td) if f.startswith('params.json.corrupt.')]
            self.assertEqual(len(corrupt_baks), 1)

    def test_user_backup_folder_not_blocked_while_app_backup_is_excluded(self):
        with tempfile.TemporaryDirectory() as td:
            env = mock.patch.dict(os.environ, {'APPDATA': os.path.join(td, 'appdata')})
            env.start()
            try:
                user_bak_dir = Path(td) / '备份'
                user_bak_dir.mkdir()
                user_doc = user_bak_dir / '合同.txt'
                user_doc.write_text('hello', encoding='utf-8')
                self.assertFalse(backups.is_backup_path(user_doc))

                work_dir = Path(td) / 'work'
                work_dir.mkdir()
                src = work_dir / 'a.txt'
                src.write_text('v1', encoding='utf-8')
                bak = Path(backups.create_backup(src))
                self.assertTrue(backups.is_backup_path(bak))
                self.assertTrue((bak.parent / backups._MARKER).is_file())
                collected = core.collect_files(str(work_dir), recursive=True)
                self.assertEqual([Path(p).name for p in collected], ['a.txt'])
                removed, errs = backups.cleanup({r['id'] for r in backups.existing()})
                self.assertEqual(errs, [])
                self.assertEqual(len(removed), 1)
                self.assertFalse(bak.parent.exists())
            finally:
                env.stop()

    def test_preview_batch_worker_does_not_overwrite_undo_and_skips_failed_undo(self):
        class _DummySig:
            def emit(self, *args, **kwargs):
                pass

        def _attach_sigs(worker):
            for name in ('progress', 'file_done', 'finished_all', 'cancelled'):
                if getattr(worker, name, None) is None:
                    setattr(worker, name, _DummySig())

        with tempfile.TemporaryDirectory() as td:
            manifest = Path(td) / 'last_undo.json'
            prev_payload = {'task_id': 'prev', 'actions': [{'src': 'a', 'dst': 'b'}]}
            manifest.write_text(json.dumps(prev_payload), encoding='utf-8')

            w_prev = core.BatchWorker(
                core.TaskSpec('word', 'preview', ['f.docx'], preview_only=True),
                lambda p, o: core.FileResult(p, 'ok', undo=[{'src': 'x', 'dst': 'y'}]),
                os.path.join(td, 'records'),
                str(manifest),
            )
            _attach_sigs(w_prev)
            w_prev.run()
            self.assertEqual(json.loads(manifest.read_text(encoding='utf-8')), prev_payload)

            w_fail = core.BatchWorker(
                core.TaskSpec('word', 'run', ['f.docx']),
                lambda p, o: core.FileResult(p, 'fail', 'err', undo=[{'src': 'x', 'dst': 'y', 'kind': 'restore'}]),
                os.path.join(td, 'records'),
                str(manifest),
            )
            _attach_sigs(w_fail)
            w_fail.run()
            self.assertEqual(w_fail.undo_actions, [])

    def test_files_merge_folders_returns_3tuple_and_handles_cross_drive(self):
        self.assertEqual(media_files_ops.files_merge_folders([], {}), (0, '', []))
        with tempfile.TemporaryDirectory() as td:
            src = os.path.join(td, 'src')
            dst = os.path.join(td, 'dst')
            os.makedirs(src)
            Path(src, 'a.txt').write_text('ok', encoding='utf-8')
            real_relpath = os.path.relpath

            def cross_drive_rel(path, start):
                if os.path.abspath(path) == os.path.abspath(dst) and os.path.abspath(start) == os.path.abspath(src):
                    raise ValueError('path is on mount C:, start on mount D:')
                return real_relpath(path, start)

            with mock.patch('engine.ops_modules.media_files_ops.os.path.relpath', side_effect=cross_drive_rel):
                n, target, fails = media_files_ops.files_merge_folders([src], {'merge_target': dst})
            self.assertEqual(n, 1)
            self.assertEqual(fails, [])
            self.assertTrue(os.path.isfile(os.path.join(target, 'a.txt')))

    def test_move_to_trash_avoids_same_basename_collisions(self):
        with tempfile.TemporaryDirectory() as td:
            trash = os.path.join(td, 'trash')
            mf = store.TrashManifest(os.path.join(td, 'trash_manifest.json'))
            d1 = os.path.join(td, 'd1')
            d2 = os.path.join(td, 'd2')
            os.makedirs(d1)
            os.makedirs(d2)
            f1 = os.path.join(d1, 'same.txt')
            f2 = os.path.join(d2, 'same.txt')
            Path(f1).write_text('first', encoding='utf-8')
            Path(f2).write_text('second', encoding='utf-8')
            t1 = ops._move_to_trash(f1, trash, mf)
            t2 = ops._move_to_trash(f2, trash, mf)
            self.assertNotEqual(t1, t2)
            self.assertEqual(Path(t1).read_text(encoding='utf-8'), 'first')
            self.assertEqual(Path(t2).read_text(encoding='utf-8'), 'second')

    def test_ai_apply_classify_plan_skips_file_already_at_dest(self):
        with tempfile.TemporaryDirectory() as td:
            f = os.path.join(td, 'report.txt')
            Path(f).write_text('data', encoding='utf-8')
            results, undos = ai_ops.ai_apply_classify_plan(
                [{'path': f, 'dest': f, 'category': '报告'}],
                copy_mode=False,
            )
            self.assertEqual(results[0].status, 'skipped')
            self.assertEqual(undos, [])
            self.assertEqual(os.listdir(td), ['report.txt'])

    def test_installer_arg_parser_does_not_misread_drive_letters(self):
        p1 = installer_entry.parse_installer_args([r'S:\Apps\QingYan', r'U:\Backup'])
        self.assertFalse(p1['silent'])
        self.assertFalse(p1['uninstall'])
        p2 = installer_entry.parse_installer_args(['/S', '/DIR=D:\\QY', '/CONTEXTMENU', '/NOSHORTCUTS'])
        self.assertTrue(p2['silent'])
        self.assertFalse(p2['uninstall'])
        self.assertTrue(p2['context_menu'])
        self.assertTrue(p2['no_shortcuts'])
        self.assertIn('QY', p2['dir'])
        p3 = installer_entry.parse_installer_args(['-U'])
        self.assertTrue(p3['uninstall'])
        p4 = installer_entry.parse_installer_args(['S:/'])
        self.assertTrue(p4['silent'])


@unittest.skipUnless(HAS_OPENPYXL and HAS_DOCX and HAS_PPTX, 'Requires openpyxl, python-docx, python-pptx')
class TestOfficeAndConvertRegressions(unittest.TestCase):
    def test_xlsx_replace_regex_and_preserves_formulas(self):
        import openpyxl
        from engine import office_ops

        with tempfile.TemporaryDirectory() as td:
            fp = os.path.join(td, 't.xlsx')
            wb = openpyxl.Workbook()
            ws = wb.active
            ws['A1'] = 'hello 123'
            ws['B1'] = '=SUM(1,2)'
            wb.save(fp)
            wb.close()

            res = office_ops.xlsx_replace(fp, {'find': r'\d+', 'replace': r'C:\new', 'regex': True, 'out_dir': td})
            self.assertEqual(res.status, 'ok', res.detail)
            out_wb = openpyxl.load_workbook(res.output)
            try:
                self.assertEqual(out_wb.active['A1'].value, r'hello C:\new')
                self.assertEqual(out_wb.active['B1'].value, '=SUM(1,2)')
            finally:
                out_wb.close()

    def test_docx_clear_blank_keeps_valid_empty_table_cell(self):
        import docx
        from engine import office_ops

        with tempfile.TemporaryDirectory() as td:
            fp = os.path.join(td, 'tbl.docx')
            d = docx.Document()
            t = d.add_table(rows=1, cols=1)
            t.cell(0, 0).add_paragraph('')
            d.save(fp)
            res = office_ops.docx_clear_blank(fp, {'out_dir': td})
            self.assertEqual(res.status, 'ok', res.detail)
            out_d = docx.Document(res.output)
            self.assertEqual(len(out_d.tables[0].cell(0, 0).paragraphs), 1)

    def test_pptx_delete_blank_slides_removes_multiple_blank_slides(self):
        from pptx import Presentation
        from pptx.util import Inches
        from engine import office_ops

        with tempfile.TemporaryDirectory() as td:
            fp = os.path.join(td, 'p.pptx')
            prs = Presentation()
            s0 = prs.slides.add_slide(prs.slide_layouts[6])
            s0.shapes.add_textbox(Inches(1), Inches(1), Inches(2), Inches(1)).text = 'keep1'
            prs.slides.add_slide(prs.slide_layouts[6])
            prs.slides.add_slide(prs.slide_layouts[6])
            s3 = prs.slides.add_slide(prs.slide_layouts[6])
            s3.shapes.add_textbox(Inches(1), Inches(1), Inches(2), Inches(1)).text = 'keep2'
            prs.save(fp)
            res = office_ops.pptx_delete_blank_slides(fp, {'out_dir': td})
            self.assertEqual(res.status, 'ok', res.detail)
            out_prs = Presentation(res.output)
            self.assertEqual(len(out_prs.slides), 2)

    def test_convert_html_and_excel_fixes(self):
        import docx
        import openpyxl
        from openpyxl.styles import Font
        from engine.convert_modules import table_doc_export as td_exp

        with tempfile.TemporaryDirectory() as td:
            hp = os.path.join(td, 'a.html')
            Path(hp).write_text(
                '<!DOCTYPE html><html><head><meta charset="utf-8"><link rel="stylesheet" href="x.css"></head>'
                '<body><h1>Title</h1><p>Hello <b>World</b>!</p></body></html>',
                encoding='utf-8',
            )
            r_h = td_exp.convert_html_to_word(hp, {'out_dir': td})
            self.assertEqual(r_h.status, 'ok', r_h.detail)
            hd = docx.Document(r_h.output)
            self.assertIn('Title', '\n'.join(p.text for p in hd.paragraphs))
            self.assertIn('Hello World!', '\n'.join(p.text for p in hd.paragraphs))

            xp = os.path.join(td, 'b.xlsx')
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append([None, None])
            ws.append(['Name', 'Date'])
            ws['A2'].font = Font(size=14, color='FF0000')
            ws.append(['Alice', datetime(2026, 12, 1)])
            wb.save(xp)
            wb.close()

            r_j = td_exp.convert_excel_to_json(xp, {'out_dir': td})
            self.assertEqual(r_j.status, 'ok', r_j.detail)
            r_w = td_exp.convert_excel_to_word(xp, {'out_dir': td})
            self.assertEqual(r_w.status, 'ok', r_w.detail)
            wd = docx.Document(r_w.output)
            self.assertEqual(wd.tables[0].cell(0, 0).text, 'Name')


if __name__ == '__main__':
    unittest.main(verbosity=2)
