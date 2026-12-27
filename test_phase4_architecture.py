# -*- coding: utf-8 -*-
"""Phase 4 architecture tests: io_utils, circular imports, facades, headless pipeline, dead code."""
from __future__ import annotations

import ast
import importlib.util
import io
import os
import pathlib
import subprocess
import sys
import tempfile
import unittest
from contextlib import redirect_stdout
from unittest import mock

ROOT = pathlib.Path(__file__).resolve().parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from app import cli
from app.widgets import file_picker_panel
from engine import (
    io_utils,
    ocr_layout,
    pdf_studio_ops,
    pipeline_runner,
    print_ops,
    registry,
    version,
)


class TestIoUtils(unittest.TestCase):
    def test_helpers(self):
        self.assertEqual(io_utils.format_bytes(512), '512 B')
        self.assertEqual(io_utils.format_bytes(2048), '2.0 KB')
        self.assertEqual(io_utils.safe_filename('a/b:c*d?.txt'), 'a_b_c_d_.txt')
        self.assertEqual(io_utils.parse_page_indices_1based('1, 3-5, 9-', 10), [0, 2, 3, 4, 8, 9])
        self.assertEqual(io_utils.parse_page_indices_1based('', 4), [0, 1, 2, 3])
        self.assertEqual(
            io_utils.extract_json_object('前文\n```json\n{"ok": true, "n": 3}\n```\n后文'),
            {'ok': True, 'n': 3},
        )
        blocks = io_utils.parse_markdown_blocks('# 标题\n\n| A | B |\n|---|---|\n| 1 | 2 |\n正文')
        self.assertEqual([b['type'] for b in blocks], ['heading', 'table', 'paragraph'])


class TestCircularImportsAndRegistry(unittest.TestCase):
    def test_comment_and_macro_cleanup_do_not_import_advanced_ops(self):
        files = {
            'engine.comment_cleanup': ROOT / 'engine' / 'comment_cleanup.py',
            'engine.macro_cleanup': ROOT / 'engine' / 'macro_cleanup.py',
        }
        has_lxml = importlib.util.find_spec('lxml') is not None
        for mod_name, path in files.items():
            tree = ast.parse(path.read_text(encoding='utf-8'), filename=str(path))
            bad_imports = []
            for node in ast.walk(tree):
                if isinstance(node, ast.Import):
                    for alias in node.names:
                        if alias.name == 'engine.advanced_ops' or alias.name.startswith('engine.advanced_ops.'):
                            bad_imports.append(alias.name)
                elif isinstance(node, ast.ImportFrom):
                    mod = node.module or ''
                    if mod == 'engine.advanced_ops' or mod.startswith('engine.advanced_ops.') or (node.level and mod == 'advanced_ops'):
                        bad_imports.append(mod)
            self.assertEqual(bad_imports, [], msg=f'{mod_name} imports advanced_ops: {bad_imports}')
            if has_lxml:
                code = (
                    f"import sys, importlib; sys.path.insert(0, {str(ROOT)!r}); "
                    f"importlib.import_module({mod_name!r}); "
                    "assert 'engine.advanced_ops' not in sys.modules, 'circular import leaked advanced_ops'"
                )
                proc = subprocess.run([sys.executable, '-B', '-c', code], capture_output=True, text=True)
                self.assertEqual(proc.returncode, 0, msg=f'{mod_name} failed: {proc.stderr}')

    def test_all_registered_handlers_resolve(self):
        missing = []
        for spec in registry.OPERATION_SPECS:
            try:
                fn = registry.resolve_handler(spec)
                if not callable(fn):
                    missing.append((spec.op_id, spec.handler, 'NOT_CALLABLE'))
            except Exception as exc:
                missing.append((spec.op_id, spec.handler, f'{type(exc).__name__}: {exc}'))
        self.assertEqual(missing, [], msg=f'Unresolved registry handlers: {missing}')


class TestSplitFacadesAndMockHooks(unittest.TestCase):
    def test_facades_export_expected_symbols(self):
        for name in (
            'list_printers', 'default_printer', 'normalize_print_options',
            'parse_page_range', 'resolve_orientation_and_grid', 'compose_nup_sheets',
            'print_file', 'print_files_combined', 'render_print_preview',
            'export_print_sheets_to_pdf', '_extract_file_pages',
            '_extract_file_page_images', '_extract_file_preview_pages',
        ):
            self.assertTrue(hasattr(print_ops, name), f'print_ops missing {name}')

        for name in (
            '_open_fitz', '_find_cjk_fontfile', 'parse_page_indices_1based',
            'parse_split_ranges', 'pdf_merge_with_bookmarks', 'pdf_interleave_merge',
            'pdf_split_by_ranges', 'pdf_split_by_bookmarks', 'pdf_split_by_size_mb',
            'pdf_compress_strong', 'pdf_add_page_numbers', 'pdf_add_stamp',
            'pdf_redact_text', 'pdf_flatten_to_images', 'pdf_clean_annots_and_forms',
            'pdf_insert_pdf_at_page',
        ):
            self.assertTrue(hasattr(pdf_studio_ops, name), f'pdf_studio_ops missing {name}')

        for name in (
            'smart_join_segments', 'preprocess_scan_image', 'detect_bordered_tables',
            'fill_bordered_table', 'extract_borderless_table', 'reconstruct_page_blocks',
            'merge_table_pages', '_extract_json_obj', '_parse_markdown_blocks',
            'ai_vision_extract_page',
        ):
            self.assertTrue(hasattr(ocr_layout, name), f'ocr_layout missing {name}')

        # Verify pdf_organizer_dialog re-exports PdfOperationPreviewDialog via AST without PySide6
        org_src = (ROOT / 'app' / 'pdf_organizer_dialog.py').read_text(encoding='utf-8')
        tree = ast.parse(org_src)
        reexported = {
            a.name
            for n in ast.walk(tree)
            if isinstance(n, ast.ImportFrom) and n.module == 'app.pdf_preview_dialog'
            for a in n.names
        }
        self.assertIn('PdfOperationPreviewDialog', reexported)
        self.assertIn('parse_delete_pages_1based', reexported)

    def test_pdf_studio_facade_mock_patch_propagates(self):
        fake_page = mock.MagicMock()
        fake_page.rect.width = 595.0
        fake_page.rect.height = 842.0
        fake_doc = mock.MagicMock()
        fake_doc.__len__.return_value = 1
        fake_doc.__iter__.return_value = iter([fake_page])
        fake_doc.subset_fonts = mock.MagicMock()

        fake_pymupdf = mock.MagicMock()
        fake_pymupdf.Rect = lambda x0, y0, x1, y1: (x0, y0, x1, y1)
        fake_pymupdf.TEXT_ALIGN_LEFT = 0
        fake_pymupdf.TEXT_ALIGN_CENTER = 1
        fake_pymupdf.TEXT_ALIGN_RIGHT = 2

        with tempfile.TemporaryDirectory() as td:
            src = os.path.join(td, 'in.pdf')
            with open(src, 'wb') as fh:
                fh.write(b'%PDF-1.4\n')

            def _fake_save(tmp_path, **_kw):
                with open(tmp_path, 'wb') as fh:
                    fh.write(b'%PDF-1.4\n%out')

            fake_doc.save.side_effect = _fake_save
            with mock.patch.dict(sys.modules, {'pymupdf': fake_pymupdf}), \
                    mock.patch.object(pdf_studio_ops, '_open_fitz', return_value=fake_doc), \
                    mock.patch.object(pdf_studio_ops, '_find_cjk_fontfile', return_value='C:/fake.ttc'):
                res = pdf_studio_ops.pdf_add_page_numbers(src, {'out_dir': td})

        self.assertEqual(res.status, 'ok', res.detail)
        fake_doc.subset_fonts.assert_called_once()


class TestHeadlessPipelineAndCli(unittest.TestCase):
    def test_multistep_headless_pipeline_without_pyside6(self):
        with tempfile.TemporaryDirectory() as td:
            src = os.path.join(td, 'sample.txt')
            out_dir = os.path.join(td, 'out')
            with open(src, 'w', encoding='utf-8') as fh:
                fh.write('hello world   \n\nfoo bar   \n')

            steps = [
                {'page': '文本工具', 'op': '清理行尾空格', 'options': {'out_dir': os.path.join(td, 's1')}},
                {'page': '文本工具', 'op': '查找替换', 'options': {'find': 'foo', 'replace': 'baz', 'out_dir': os.path.join(td, 's2')}},
                {'page': '文本工具', 'op': '删除空行', 'options': {'out_dir': out_dir}},
            ]
            self.assertTrue(pipeline_runner.can_run_headless(steps))
            self.assertFalse(pipeline_runner.can_run_headless([{'page': '未知页', 'op': '未知操作'}]))

            code = f"""
import os, sys, json
class _BlockPySide6:
    def find_spec(self, fullname, path, target=None):
        if fullname == 'PySide6' or fullname.startswith('PySide6.'):
            raise AssertionError('Attempted to import PySide6 in headless mode: ' + fullname)
        return None
sys.meta_path.insert(0, _BlockPySide6())
sys.path.insert(0, {str(ROOT)!r})
from engine.pipeline_runner import run_pipeline_headless
res = run_pipeline_headless('demo', [{src!r}], steps={steps!r}, records_dir={os.path.join(td, 'recs')!r})
assert 'PySide6' not in sys.modules, 'PySide6 must not be imported in headless runner'
assert res['ok'] == 3 and res['fail'] == 0, res
final_text = open(res['outputs'][-1], encoding='utf-8').read()
assert final_text == 'hello world\\nbaz bar\\n', repr(final_text)
print('HEADLESS_OK')
"""
            proc = subprocess.run([sys.executable, '-B', '-c', code], capture_output=True, text=True)
            self.assertEqual(proc.returncode, 0, msg=proc.stdout + proc.stderr)
            self.assertIn('HEADLESS_OK', proc.stdout)

    def test_cli_info_runs_without_pyside6(self):
        code = f"""
import sys
sys.path.insert(0, {str(ROOT)!r})
from app import cli
rc = cli.run_info_command({{'mode': 'version'}})
assert rc == 0
assert 'PySide6' not in sys.modules, 'PySide6 imported for --version'
"""
        proc = subprocess.run([sys.executable, '-B', '-c', code], capture_output=True, text=True)
        self.assertEqual(proc.returncode, 0, msg=proc.stdout + proc.stderr)
        self.assertIn(version.APP_VERSION, proc.stdout)

    def test_cli_help_output(self):
        buf = io.StringIO()
        with redirect_stdout(buf):
            rc = cli.run_info_command({'mode': 'help'})
        self.assertEqual(rc, 0)
        self.assertIn('--pipeline', buf.getvalue())


class TestDeadCodeAndFileFilters(unittest.TestCase):
    def test_dead_code_removed_and_section_header_kept(self):
        main_src = (ROOT / 'app' / 'main.py').read_text(encoding='utf-8')
        self.assertNotIn('def _maybe_welcome', main_src)
        base_src = (ROOT / 'app' / 'pages' / 'base.py').read_text(encoding='utf-8')
        self.assertNotIn('def _open_path', base_src)
        self.assertNotIn('_noparam_hint', base_src)
        mm_src = (ROOT / 'engine' / 'mail_merge_ops.py').read_text(encoding='utf-8')
        self.assertNotIn('def _replace_in_paragraph(', mm_src)
        helpers_src = (ROOT / 'app' / 'pages' / 'special' / 'helpers.py').read_text(encoding='utf-8')
        self.assertIn('def _section_header', helpers_src)

    def test_match_file_filters_pure_stdlib(self):
        with tempfile.TemporaryDirectory() as td:
            small = os.path.join(td, 'small.txt')
            big = os.path.join(td, 'big.txt')
            with open(small, 'wb') as fh:
                fh.write(b'x' * 100)
            with open(big, 'wb') as fh:
                fh.write(b'x' * 3000)

            out, err = file_picker_panel.match_file_filters(
                [small, big, small], min_kb=2, date_from='bad-date',
            )
            self.assertEqual(out, [big])
            self.assertIn('日期格式错误', err)

            excl = {os.path.normcase(os.path.abspath(big))}
            out2, err2 = file_picker_panel.match_file_filters([small, big], excluded=excl)
            self.assertEqual(out2, [small])
            self.assertEqual(err2, '')

    def test_windows_ci_regressions(self):
        # 1) WrapRow.addWidget calls on r1/r2 in ai_page.py must pass only 1 arg.
        ai_tree = ast.parse((ROOT / 'app' / 'pages' / 'ai_page.py').read_text(encoding='utf-8'))
        bad_wrap_calls = []
        for node in ast.walk(ai_tree):
            if (isinstance(node, ast.Call)
                    and isinstance(node.func, ast.Attribute)
                    and node.func.attr == 'addWidget'
                    and isinstance(node.func.value, ast.Name)
                    and node.func.value.id in ('r1', 'r2')
                    and len(node.args) != 1):
                bad_wrap_calls.append((node.lineno, node.func.value.id, len(node.args)))
        self.assertEqual(bad_wrap_calls, [], msg=f'WrapRow.addWidget extra args: {bad_wrap_calls}')

        # 2) ocr_ops.py must not put unhashable PIL.Image objects into a set literal.
        ocr_tree = ast.parse((ROOT / 'engine' / 'ocr_ops.py').read_text(encoding='utf-8'))
        bad_set_loops = [
            node.lineno for node in ast.walk(ocr_tree)
            if isinstance(node, ast.For) and isinstance(node.iter, ast.Set)
        ]
        self.assertEqual(bad_set_loops, [], msg=f'Set literal loop in ocr_ops.py: {bad_set_loops}')

        # 3) archive_ops.pdf_merge_with_bookmarks must not double-close PyMuPDF docs.
        from engine import archive_ops

        class _StrictDoc:
            def __init__(self, pages=0):
                self._pages = pages
                self.needs_pass = False
                self.is_closed = False
                self.toc = []

            def __len__(self):
                return self._pages

            def insert_pdf(self, src):
                self._pages += len(src)

            def set_toc(self, toc):
                self.toc = list(toc)

            def save(self, dst, **_kw):
                with open(dst, 'wb') as fh:
                    fh.write(b'%PDF-1.4\n')

            def close(self):
                if self.is_closed:
                    raise ValueError('document closed')
                self.is_closed = True

        fake_fitz = mock.MagicMock()
        fake_fitz.open.side_effect = lambda path=None: _StrictDoc(pages=1 if path else 0)
        with tempfile.TemporaryDirectory() as td:
            p1 = os.path.join(td, 'a.pdf')
            p2 = os.path.join(td, 'b.pdf')
            merged = os.path.join(td, 'merged.pdf')
            for p in (p1, p2):
                with open(p, 'wb') as fh:
                    fh.write(b'%PDF-1.4\n')
            with mock.patch.dict(sys.modules, {'pymupdf': fake_fitz}):
                out_p, total = archive_ops.pdf_merge_with_bookmarks([p1, p2], merged)
            self.assertEqual(out_p, merged)
            self.assertEqual(total, 2)
            self.assertTrue(os.path.isfile(merged))

        # 4) Every _refresh_file_list override under app/ must accept (self, files=None).
        bad_refresh_sigs = []
        for py in sorted((ROOT / 'app').rglob('*.py')):
            tree = ast.parse(py.read_text(encoding='utf-8'), filename=str(py))
            for node in ast.walk(tree):
                if isinstance(node, ast.FunctionDef) and node.name == '_refresh_file_list':
                    pos_count = len(node.args.posonlyargs) + len(node.args.args)
                    if pos_count < 2 and node.args.vararg is None:
                        bad_refresh_sigs.append((py.relative_to(ROOT).as_posix(), node.lineno, pos_count))
        self.assertEqual(bad_refresh_sigs, [], msg=f'_refresh_file_list signature drift: {bad_refresh_sigs}')


if __name__ == '__main__':
    unittest.main(verbosity=2)
