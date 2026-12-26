# -*- coding: utf-8 -*-
"""Phase 2 verification: search quality, UX contracts, PDF/OCR/WatchFolder optimizations."""
from __future__ import annotations

import ast
import os
import sys
import tempfile
import threading
import time
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

ROOT = Path(__file__).resolve().parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))


class TestSearchUtilsPhase2(unittest.TestCase):
    def test_polyphone_cartesian_variants(self):
        from app import search_utils

        # "重置行高" contains two polyphones: 重(cz) and 行(hx)
        variants = search_utils.pinyin_initials_variants('重置行高')
        self.assertIn('czhg', variants)
        self.assertIn('zzhg', variants)
        self.assertIn('czxg', variants)
        self.assertIn('zzxg', variants)
        self.assertGreater(search_utils.score_match('czxg', '重置行高'), 0)
        self.assertGreater(search_utils.score_match('zzhg', '重置行高'), 0)

    def test_alnum_and_synonym_substring(self):
        from app import search_utils

        self.assertGreater(search_utils.score_match('a4', '证照 1:1 A4 拼版'), 0)
        # Substring synonym fallback: "瘦身一下" should match "压缩" via synonym "瘦身"
        self.assertGreater(search_utils.score_match('瘦身一下', '图片压缩工具'), 0)
        # Mixed alphanumeric pinyin initial check (failed previously due to tok.isalpha())
        self.assertGreater(search_utils.score_match('a4pb', '证照 A4 拼版'), 0)
        self.assertGreater(search_utils.score_match('pdf2w', 'PDF2Word 转换'), 0)


class TestPdfExportPhase2(unittest.TestCase):
    def test_num_cell_protects_ids_leading_zeros_and_nan(self):
        from engine.convert_modules.pdf_export import _num_cell

        self.assertEqual(_num_cell('00123'), '00123')
        self.assertEqual(_num_cell('007'), '007')
        self.assertEqual(_num_cell('110101199001011234'), '110101199001011234')
        self.assertEqual(_num_cell('6222021234567890123'), '6222021234567890123')
        self.assertEqual(_num_cell('NaN'), 'NaN')
        self.assertEqual(_num_cell('inf'), 'inf')
        self.assertEqual(_num_cell('-inf'), '-inf')
        self.assertEqual(_num_cell('¥1,234.50'), 1234.5)
        self.assertEqual(_num_cell('42'), 42)
        self.assertEqual(_num_cell('(100)'), -100)
        self.assertAlmostEqual(_num_cell('12.5%'), 0.125)

    def test_underline_spans_uses_cached_hlines(self):
        from engine.convert_modules.pdf_export import _underline_spans

        class _BoomPage:
            def get_drawings(self):
                raise AssertionError('get_drawings should not be called when cached hlines are passed')

        cached = [(102.0, 10.0, 80.0)]
        self.assertTrue(_underline_spans(_BoomPage(), (15.0, 90.0, 60.0, 100.0), hlines=cached))
        self.assertFalse(_underline_spans(_BoomPage(), (15.0, 50.0, 60.0, 60.0), hlines=cached))


class TestWatchFolderPhase2(unittest.TestCase):
    def test_empty_dir_baseline_and_modified_retrigger(self):
        from engine.watch_folder import WatchFolderService

        with tempfile.TemporaryDirectory() as td:
            seen = []
            svc = WatchFolderService(td, seen.append, poll_interval_sec=0.1, extensions=('.txt',))
            # Initial baseline on empty dir must mark initialized
            self.assertEqual(svc.scan_once(trigger_existing=False), [])
            f = Path(td) / 'doc.txt'
            f.write_text('hello', encoding='utf-8')
            # First observation records signature
            self.assertEqual(svc.scan_once(trigger_existing=True), [])
            # Second identical observation triggers
            triggered = svc.scan_once(trigger_existing=True)
            self.assertEqual(len(triggered), 1)
            self.assertEqual(len(seen), 1)
            # No change => no re-trigger
            self.assertEqual(svc.scan_once(trigger_existing=True), [])
            # Modify file (different size/mtime) => re-triggers after stabilizing
            f.write_text('hello world updated content', encoding='utf-8')
            self.assertEqual(svc.scan_once(trigger_existing=True), [])
            triggered2 = svc.scan_once(trigger_existing=True)
            self.assertEqual(len(triggered2), 1)
            self.assertEqual(len(seen), 2)

    def test_concurrent_start_stop_safe(self):
        from engine.watch_folder import WatchFolderService

        with tempfile.TemporaryDirectory() as td:
            svc = WatchFolderService(td, lambda _p: None, poll_interval_sec=0.1)
            svc.start()
            svc.start()
            self.assertTrue(svc.is_running())
            svc.stop()
            svc.stop()
            self.assertFalse(svc.is_running())


class TestPdfAndOcrPhase2(unittest.TestCase):
    def test_ocr_infer_lock_exists(self):
        from engine import ocr_ops

        self.assertTrue(hasattr(ocr_ops, '_OCR_INFER_LOCK'))
        self.assertTrue(hasattr(ocr_ops._OCR_INFER_LOCK, 'acquire'))
        self.assertTrue(hasattr(ocr_ops, '_iter_scan_page_images'))

    def test_pdf_split_by_bookmarks_preserves_front_matter(self):
        from engine import pdf_studio_ops

        class _FakeDoc:
            def __init__(self, n=5, toc=None):
                self._n = n
                self._toc = toc or []
                self.is_encrypted = False
                self.inserted_ranges = []

            def __len__(self):
                return self._n

            def get_toc(self):
                return list(self._toc)

            def insert_pdf(self, _src, from_page=0, to_page=0):
                self.inserted_ranges.append((from_page, to_page))

            def save(self, dst, **_kw):
                Path(dst).write_bytes(b'%PDF-1.4\n')

            def close(self):
                pass

        created = []

        def _fake_open(*args, **kwargs):
            if args:
                return _FakeDoc(n=5, toc=[[1, 'Chapter 1', 3]])
            d = _FakeDoc(n=0)
            created.append(d)
            return d

        fake_fitz = SimpleNamespace(open=_fake_open)
        with tempfile.TemporaryDirectory() as td:
            src = Path(td) / 'book.pdf'
            src.write_bytes(b'%PDF-1.4\n')
            with patch.dict(sys.modules, {'pymupdf': fake_fitz}):
                res = pdf_studio_ops.pdf_split_by_bookmarks(str(src), {'out_dir': td})
            self.assertEqual(res.status, 'ok')
            self.assertEqual(len(res.outputs), 2)
            self.assertTrue(any('封面与前言' in Path(p).name for p in res.outputs))
            self.assertEqual(created[0].inserted_ranges, [(0, 1)])
            self.assertEqual(created[1].inserted_ranges, [(2, 4)])

    def test_pdf_add_page_numbers_calls_subset_fonts(self):
        from engine import pdf_studio_ops

        calls = {'subset': 0}

        class _FakePage:
            rect = SimpleNamespace(width=595.0, height=842.0)

            def insert_textbox(self, *_a, **_kw):
                return 1

        class _FakeDoc:
            is_encrypted = False

            def __len__(self):
                return 2

            def __iter__(self):
                return iter([_FakePage(), _FakePage()])

            def subset_fonts(self):
                calls['subset'] += 1

            def save(self, dst, **_kw):
                Path(dst).write_bytes(b'%PDF-1.4\n')

            def close(self):
                pass

        fake_fitz = SimpleNamespace(
            open=lambda *_a, **_kw: _FakeDoc(),
            Rect=lambda *a: a,
            TEXT_ALIGN_LEFT=0,
            TEXT_ALIGN_CENTER=1,
            TEXT_ALIGN_RIGHT=2,
        )
        with tempfile.TemporaryDirectory() as td:
            src = Path(td) / 'doc.pdf'
            src.write_bytes(b'%PDF-1.4\n')
            with patch.dict(sys.modules, {'pymupdf': fake_fitz}), \
                 patch.object(pdf_studio_ops, '_find_cjk_fontfile', return_value='C:/fake.ttc'):
                res = pdf_studio_ops.pdf_add_page_numbers(str(src), {'out_dir': td})
            self.assertEqual(res.status, 'ok')
            self.assertEqual(calls['subset'], 1)


class TestStaticUxContractsPhase2(unittest.TestCase):
    def test_no_orphaned_reorder_mode_and_gif_aligned(self):
        excel_src = (ROOT / 'app/pages/features/excel_page.py').read_text(encoding='utf-8')
        ppt_src = (ROOT / 'app/pages/features/ppt_page.py').read_text(encoding='utf-8')
        img_src = (ROOT / 'app/pages/features/image_page.py').read_text(encoding='utf-8')
        pdf_src = (ROOT / 'app/pages/features/pdf_page.py').read_text(encoding='utf-8')
        self.assertNotIn('reorder_mode', excel_src)
        self.assertNotIn('reorder_mode', ppt_src)
        self.assertIn("'meta_title'", excel_src)
        self.assertIn("'meta_title'", ppt_src)
        self.assertIn("'meta_title'", pdf_src)
        self.assertNotIn("'.gif'", img_src)

    def test_no_raw_startfile_outside_ui_utils(self):
        offenders = []
        for py in (ROOT / 'app').rglob('*.py'):
            if py.name == 'ui_utils.py':
                continue
            src = py.read_text(encoding='utf-8')
            if 'os.startfile(' in src:
                offenders.append(str(py.relative_to(ROOT)))
        self.assertEqual(offenders, [], f'Unexpected raw os.startfile calls: {offenders}')

    def test_make_combo_used_on_target_pages(self):
        for rel in (
            'app/pages/special/settings_page.py',
            'app/pages/special/pipeline_page.py',
            'app/pages/special/tools_page.py',
            'app/pages/special/info_pages.py',
            'app/pages/ai_page.py',
            'app/update_dialog.py',
            'app/advanced_tools_dialog.py',
        ):
            src = (ROOT / rel).read_text(encoding='utf-8')
            self.assertNotIn('QComboBox(', src, f'Raw QComboBox( remains in {rel}')

    def test_icons_no_opaque_white_cutout(self):
        src = (ROOT / 'app/icons.py').read_text(encoding='utf-8')
        self.assertNotIn("QColor('#FFFFFF')", src)
        self.assertIn('OrderedDict', src)

    def test_shell_integration_checks_real_exe_path(self):
        from app import shell_integration

        self.assertEqual(
            shell_integration._extract_command_executable('"C:\\Program Files\\QY\\app.exe" "%1"'),
            'C:\\Program Files\\QY\\app.exe',
        )


if __name__ == '__main__':
    unittest.main(verbosity=2)
