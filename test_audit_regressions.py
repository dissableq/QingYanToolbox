"""Reproduce document, encoding and timestamp bugs found in the November audit."""
import codecs
import os
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

import docx
from docx.oxml import parse_xml
from lxml import etree as ET

from engine import unified_replace as unified
from engine.office_ops import docx_replace
from engine.ops import detect_encoding, process_text, read_text_auto, touch_timestamps
from engine.undo import undo_actions


class AuditRegressions(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.env = patch.dict(os.environ, APPDATA=str(self.root / 'profile'))
        self.env.start()
        self.addCleanup(self.env.stop)

    def textbox_document(self, outer='', inner='token'):
        document = docx.Document()
        p = document.add_paragraph(outer)
        box = parse_xml(
            '<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
            'xmlns:v="urn:schemas-microsoft-com:vml"><w:pict><v:shape id="box" '
            'style="width:100pt;height:30pt"><v:textbox><w:txbxContent><w:p>'
            '<w:r><w:rPr><w:b/></w:rPr><w:t>' + inner + '</w:t></w:r>'
            '</w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r>')
        p._p.append(box)
        path = self.root / 'textbox.docx'
        document.save(path)
        return path

    def test_unified_textbox_replaces_each_text_node_once(self):
        path = self.textbox_document()
        before = path.read_bytes()
        payload, hits = unified.transformed(path, [{'find': 'token', 'replace': 'token token'}])
        self.assertEqual(hits, 1)
        tree = ET.fromstring(payload['word/document.xml'])
        self.assertEqual([n.text for n in tree.iter('{' + unified.W + '}t')], ['token token'])
        self.assertEqual(len(list(tree.iter('{' + unified.W + '}b'))), 1)
        self.assertEqual(path.read_bytes(), before, 'Preview must not write the document')

    def test_unified_does_not_match_across_textbox_boundary(self):
        path = self.textbox_document(outer='left', inner='right')
        payload, hits = unified.transformed(path, [{'find': 'leftright', 'replace': 'WRONG'}])
        self.assertIsNone(payload)
        self.assertEqual(hits, 0)

    def test_linked_word_headers_and_footers_are_replaced_once(self):
        path = self.root / 'sections.docx'
        document = docx.Document()
        document.sections[0].header.paragraphs[0].text = 'token'
        document.sections[0].footer.paragraphs[0].text = 'token'
        document.add_section()
        document.save(path)
        result = docx_replace(str(path), {'find': 'token', 'replace': 'token token'})
        self.assertEqual(result.status, 'ok')
        edited = docx.Document(path)
        for section in edited.sections:
            self.assertEqual(section.header.paragraphs[0].text, 'token token')
            self.assertEqual(section.footer.paragraphs[0].text, 'token token')
        self.assertIn('2', result.detail)
        _, remaining, errors = undo_actions(result.undo)
        self.assertFalse(remaining, errors)
        self.assertEqual(docx.Document(path).sections[0].header.paragraphs[0].text, 'token')

    def test_utf32_detection_and_exact_replacement(self):
        for codec, bom in [('utf-32-le', codecs.BOM_UTF32_LE),
                           ('utf-32-be', codecs.BOM_UTF32_BE)]:
            with self.subTest(codec=codec):
                path = self.root / (codec + '.txt')
                original = bom + 'old公司\r\n'.encode(codec)
                path.write_bytes(original)
                self.assertEqual(read_text_auto(str(path)), 'old公司\n')
                self.assertEqual(original.decode(detect_encoding(str(path))), 'old公司\r\n')
                payload, hits = unified.transformed(path, [{'find': 'old', 'replace': '新'}])
                self.assertEqual(hits, 1)
                self.assertEqual(payload, bom + '新公司\r\n'.encode(codec))
                self.assertEqual(path.read_bytes(), original)

    def test_timestamp_changes_have_exact_undo(self):
        path = self.root / 'time.txt'
        path.write_bytes(b'unchanged')
        original = (1_650_000_000_123_456_700, 1_660_000_000_987_654_300)
        os.utime(path, ns=original)
        original = (path.stat().st_atime_ns, path.stat().st_mtime_ns)
        result = touch_timestamps(str(path), {'mode': 'fixed', 'ts_fixed': '2026-01-02 03:04:05'})
        self.assertEqual(result.status, 'ok')
        self.assertEqual(len(result.undo), 1)
        self.assertNotEqual(path.stat().st_mtime_ns, original[1])
        _, remaining, errors = undo_actions(result.undo)
        self.assertFalse(remaining, errors)
        self.assertEqual((path.stat().st_atime_ns, path.stat().st_mtime_ns), original)
        self.assertEqual(path.read_bytes(), b'unchanged')

    def test_short_gbk_text_is_not_misdetected_or_corrupted(self):
        path = self.root / 'short.txt'
        original = 'A中'.encode('gb18030')
        path.write_bytes(original)
        self.assertEqual(detect_encoding(str(path)), 'gb18030')
        result = process_text(str(path), {'op': 'replace', 'find': 'A', 'replace': 'B'})
        self.assertEqual(result.status, 'ok')
        self.assertEqual(path.read_bytes(), 'B中'.encode('gb18030'))
        _, remaining, errors = undo_actions(result.undo)
        self.assertFalse(remaining, errors)
        self.assertEqual(path.read_bytes(), original)
        payload, hits = unified.transformed(path, [{'find': 'A', 'replace': 'B'}])
        self.assertEqual((payload, hits), ('B中'.encode('gb18030'), 1))

    def test_text_split_exposes_all_parts_for_following_pipeline_steps(self):
        path = self.root / 'lines.txt'
        path.write_bytes(b'one\ntwo\nthree\n')
        result = process_text(str(path), {'op': 'split_lines', 'lines_per': 1})
        self.assertEqual(result.status, 'ok')
        self.assertEqual(len(result.outputs), 3)
        self.assertEqual([Path(p).read_bytes() for p in result.outputs],
                         [b'one\n', b'two\n', b'three\n'])
        self.assertEqual(path.read_bytes(), b'one\ntwo\nthree\n')

    def test_invalid_filename_date_is_not_silently_normalized(self):
        path = self.root / 'report_2026-02-31.txt'
        path.write_bytes(b'unchanged')
        before = path.stat().st_mtime_ns
        result = touch_timestamps(str(path), {'mode': 'from_name'})
        self.assertEqual(path.stat().st_mtime_ns, before)
        self.assertEqual(result.status, 'skipped')
        self.assertFalse(result.undo)

    def test_timestamp_permission_failure_is_not_reported_as_success(self):
        path = self.root / 'locked.txt'
        path.write_bytes(b'unchanged')
        with patch('engine.ops.os.utime', side_effect=PermissionError('locked fixture')):
            result = touch_timestamps(str(path), {'mode': 'fixed', 'ts_fixed': '2026-01-02 03:04:05'})
        self.assertEqual(result.status, 'fail')
        self.assertIn('locked fixture', result.detail)
        self.assertFalse(result.undo)

    def test_timestamp_then_rename_can_be_undone_in_reverse(self):
        source = self.root / 'before.txt'
        source.write_bytes(b'keep')
        original = source.stat().st_mtime_ns
        result = touch_timestamps(str(source), {'mode': 'fixed', 'ts_fixed': '2026-01-02 03:04:05'})
        destination = source.with_name('after.txt')
        source.rename(destination)
        actions = result.undo + [dict(src=str(source), dst=str(destination), kind='move')]
        _, remaining, errors = undo_actions(actions)
        self.assertFalse(remaining, errors)
        self.assertEqual(source.stat().st_mtime_ns, original)
        self.assertFalse(destination.exists())

    def test_timestamp_partial_failure_keeps_successful_undo(self):
        folder = self.root / 'times'
        folder.mkdir()
        first, second = folder / 'a.txt', folder / 'b.txt'
        first.write_bytes(b'a'); second.write_bytes(b'b')
        before = first.stat().st_mtime_ns
        real_utime = os.utime
        def fail_second(path, *args, **kwargs):
            if Path(path) == second:
                raise PermissionError('locked fixture')
            return real_utime(path, *args, **kwargs)
        with patch('engine.ops.os.utime', side_effect=fail_second):
            result = touch_timestamps(str(folder), {'mode': 'fixed', 'ts_fixed': '2026-01-02 03:04:05'})
        self.assertEqual(result.status, 'fail')
        self.assertEqual(len(result.undo), 1)
        _, remaining, errors = undo_actions(result.undo)
        self.assertFalse(remaining, errors)
        self.assertEqual(first.stat().st_mtime_ns, before)


if __name__ == '__main__':
    unittest.main(verbosity=2)
