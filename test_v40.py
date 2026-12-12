# -*- coding: utf-8 -*-
"""v4.0 regressions: 18+ new local batch ops, offline RapidOCR, AI workbench, and Studio UI."""
from __future__ import annotations

import json
import os
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

os.environ.setdefault('QT_QPA_PLATFORM', 'offscreen')

import docx
import openpyxl
import pymupdf
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from PySide6.QtWidgets import QApplication

from app.command_palette import CommandPaletteDialog
from app.main import MainWindow
from engine import ai_ops, extra_ops, merge_ops, ocr_ops, ops
from engine.store import ParamStore
from engine.undo import undo_actions

APP = QApplication.instance() or QApplication([])


class V40FeatureTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory(prefix='qy_v40_')
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)
        self.env = patch.dict(os.environ, APPDATA=str(self.root / 'appdata'))
        self.env.start()
        self.addCleanup(self.env.stop)

    def test_word_desensitize_tables_split_and_stats(self):
        p = self.root / 'contract.docx'
        d = docx.Document()
        d.add_heading('第一章 总则', level=1)
        d.add_paragraph('联系人手机 13812345678，邮箱 alice@example.com，身份证 110101199001011234。')
        d.add_heading('第二章 附件', level=1)
        t = d.add_table(rows=2, cols=2)
        t.cell(0, 0).text = '姓名'
        t.cell(0, 1).text = '手机'
        t.cell(1, 0).text = '张三'
        t.cell(1, 1).text = '13987654321'
        d.save(p)
        before = p.read_bytes()

        r1 = extra_ops.docx_desensitize(str(p), {})
        self.assertEqual(r1.status, 'ok')
        masked = docx.Document(p)
        full = '\n'.join(x.text for x in masked.paragraphs)
        self.assertIn('138****5678', full)
        self.assertIn('a***@example.com', full)
        self.assertIn('110101********1234', full)
        self.assertEqual(masked.tables[0].cell(1, 1).text, '139****4321')
        _, left, err = undo_actions(r1.undo)
        self.assertFalse(left or err)
        self.assertEqual(p.read_bytes(), before)

        out = self.root / 'out'
        r2 = extra_ops.docx_extract_tables_excel(str(p), {'out_dir': str(out)})
        self.assertEqual(r2.status, 'ok')
        wb = openpyxl.load_workbook(r2.output)
        self.assertEqual(wb.active['B2'].value, '13987654321')
        wb.close()

        r3 = extra_ops.docx_split_by_heading(str(p), {'out_dir': str(out / 'split')})
        self.assertEqual(r3.status, 'ok')
        self.assertEqual(len(r3.outputs), 2)

        r4 = extra_ops.docx_word_stats(str(p), {'out_dir': str(out)})
        self.assertEqual(r4.status, 'ok')
        wb2 = openpyxl.load_workbook(r4.output)
        self.assertEqual(wb2.active['E2'].value, 1)
        wb2.close()

    def test_excel_desensitize_beautify_and_vertical_merge(self):
        a = self.root / 'jan.xlsx'
        b = self.root / 'feb.xlsx'
        for fp, val in ((a, '13800138000'), (b, '13900139000')):
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append(['姓名', '电话', '公式'])
            ws.append(['王五', val, '=1+1'])
            wb.save(fp)
            wb.close()

        r1 = extra_ops.xlsx_desensitize(str(a), {})
        self.assertEqual(r1.status, 'ok')
        wb_a = openpyxl.load_workbook(a)
        self.assertEqual(wb_a.active['B2'].value, '138****8000')
        self.assertEqual(wb_a.active['C2'].value, '=1+1')
        wb_a.close()
        _, left, err = undo_actions(r1.undo)
        self.assertFalse(left or err)

        r2 = extra_ops.xlsx_beautify(str(a), {})
        self.assertEqual(r2.status, 'ok')
        wb_b = openpyxl.load_workbook(a)
        self.assertEqual(wb_b.active.freeze_panes, 'A2')
        self.assertTrue(wb_b.active['A1'].font.bold)
        wb_b.close()

        merged = self.root / 'merged.xlsx'
        merge_ops.merge_files(str(a), {
            'files': [str(a), str(b)],
            'type': 'Excel 纵向合并(同结构单 Sheet)',
            'destination': str(merged),
        })
        wb_m = openpyxl.load_workbook(merged)
        self.assertEqual(wb_m.active.max_row, 3)
        self.assertEqual(wb_m.active['A1'].value, '来源文件')
        wb_m.close()

    def test_pdf_reorder_toc_and_ppt_delete_pages_spec(self):
        pdf_path = self.root / 'sample.pdf'
        doc = pymupdf.open()
        for i in range(1, 5):
            pg = doc.new_page()
            pg.insert_text((72, 72), f'Page {i}')
        doc.set_toc([[1, 'Intro', 1], [2, 'Body', 3]])
        doc.save(pdf_path)
        doc.close()

        out = self.root / 'out'
        r_rev = extra_ops.pdf_reorder_pages(str(pdf_path), {'reorder_mode': '页面倒序', 'out_dir': str(out)})
        self.assertEqual(r_rev.status, 'ok')
        with pymupdf.open(r_rev.output) as d_rev:
            self.assertIn('Page 4', d_rev[0].get_text())
            self.assertIn('Page 1', d_rev[3].get_text())

        r_odd = extra_ops.pdf_reorder_pages(str(pdf_path), {'reorder_mode': '仅保留奇数页', 'out_dir': str(out)})
        self.assertEqual(r_odd.status, 'ok')
        with pymupdf.open(r_odd.output) as d_odd:
            self.assertEqual(len(d_odd), 2)

        r_toc = extra_ops.pdf_extract_toc(str(pdf_path), {'out_dir': str(out)})
        self.assertEqual(r_toc.status, 'ok')
        self.assertIn('Intro', Path(r_toc.output).read_text(encoding='utf-8'))

        from engine.office_ops import pptx_delete_pages
        ppt = self.root / 'deck.pptx'
        prs = Presentation()
        for _ in range(3):
            prs.slides.add_slide(prs.slide_layouts[6])
        prs.save(ppt)
        rp = pptx_delete_pages(str(ppt), {'pages_spec': '2', 'out_dir': str(out)})
        self.assertEqual(rp.status, 'ok')
        self.assertEqual(len(Presentation(rp.output).slides), 2)

    def test_image_compress_kb_and_trim_border(self):
        img_path = self.root / 'photo.png'
        im = Image.new('RGB', (800, 600), 'white')
        dr = ImageDraw.Draw(im)
        for x in range(100, 700, 20):
            dr.rectangle((x, 120, x + 10, 480), fill=((x * 7) % 255, (x * 3) % 255, 140))
        im.save(img_path)

        out = self.root / 'out'
        r1 = extra_ops.image_compress_to_kb(str(img_path), {'target_kb': 30, 'out_dir': str(out)})
        self.assertEqual(r1.status, 'ok')
        self.assertLessEqual(os.path.getsize(r1.output), 30 * 1024)

        r2 = extra_ops.image_trim_border(str(img_path), {'trim_tol': 15, 'out_dir': str(out)})
        self.assertEqual(r2.status, 'ok')
        with Image.open(r2.output) as trimmed:
            self.assertLess(trimmed.width, 800)
            self.assertLess(trimmed.height, 600)

    def test_text_extra_rename_modes_flatten_and_diff(self):
        txt = self.root / 'notes.txt'
        raw = b'\xef\xbb\xbfzebra 13812345678\r\nalpha user@test.com\r\n'
        txt.write_bytes(raw)
        r_mask = extra_ops.text_desensitize(str(txt), {})
        self.assertEqual(r_mask.status, 'ok')
        self.assertTrue(txt.read_bytes().startswith(b'\xef\xbb\xbf'))
        self.assertIn('138****5678', txt.read_text(encoding='utf-8-sig'))
        _, left, err = undo_actions(r_mask.undo)
        self.assertFalse(left or err)
        self.assertEqual(txt.read_bytes(), raw)

        out = self.root / 'out'
        r_ent = extra_ops.text_extract_entities(str(txt), {'out_dir': str(out)})
        self.assertEqual(r_ent.status, 'ok')
        wb = openpyxl.load_workbook(r_ent.output)
        self.assertGreaterEqual(wb.active.max_row, 3)
        wb.close()

        r_sort = extra_ops.text_line_transform(str(txt), {'line_mode': '行升序排序', 'out_dir': str(out)})
        self.assertEqual(r_sort.status, 'ok')
        self.assertTrue(Path(r_sort.output).read_text(encoding='utf-8-sig').startswith('alpha'))

        # Rename case & sanitize
        f_bad = self.root / 'My Report (Final)#1.txt'
        f_bad.write_text('x', encoding='utf-8')
        p_case = ops.build_rename_plan([str(f_bad)], {'mode': 'case', 'case_mode': '全小写'})
        self.assertEqual(p_case[0][2], 'my report (final)#1.txt')
        p_san = ops.build_rename_plan([str(f_bad)], {'mode': 'sanitize'})
        self.assertNotIn('#', p_san[0][2])
        self.assertNotIn(' ', p_san[0][2])

        # Flatten & diff
        left_d = self.root / 'left'
        right_d = self.root / 'right'
        (left_d / 'sub').mkdir(parents=True)
        (right_d).mkdir()
        (left_d / 'sub' / 'a.txt').write_text('one', encoding='utf-8')
        (right_d / 'b.txt').write_text('two', encoding='utf-8')
        r_diff = extra_ops.files_diff_dirs(str(left_d), {'compare_dir': str(right_d), 'out_dir': str(out)})
        self.assertEqual(r_diff.status, 'ok')

        r_flat = extra_ops.files_flatten_dir(str(left_d), {})
        self.assertEqual(r_flat.status, 'ok')
        self.assertTrue((left_d / 'a.txt').is_file())
        _, left, err = undo_actions(r_flat.undo)
        self.assertFalse(left or err)
        self.assertTrue((left_d / 'sub' / 'a.txt').is_file())

    def test_offline_ocr_image_and_scanned_pdf(self):
        net = []

        def hook(ev, _args):
            if ev in ('socket.connect', 'socket.getaddrinfo', 'urllib.Request', 'http.client.connect'):
                net.append(ev)

        img_path = self.root / 'scan.png'
        im = Image.new('RGB', (520, 140), 'white')
        dr = ImageDraw.Draw(im)
        font = ImageFont.load_default(size=36)
        dr.text((24, 40), 'QingYan OCR 2026', fill='black', font=font)
        im.save(img_path)

        pdf_path = self.root / 'scan.pdf'
        pdf = pymupdf.open()
        pg = pdf.new_page(width=520, height=140)
        pg.insert_image(pg.rect, filename=str(img_path))
        pdf.save(pdf_path)
        pdf.close()

        sys.addaudithook(hook)
        out = self.root / 'ocr_out'
        r_txt = ocr_ops.ocr_file_to_txt(str(img_path), {'out_dir': str(out)})
        self.assertEqual(r_txt.status, 'ok', r_txt.detail)
        recognized = Path(r_txt.output).read_text(encoding='utf-8')
        self.assertTrue('2026' in recognized or 'QingYan' in recognized, recognized)

        r_doc = ocr_ops.ocr_file_to_docx(str(pdf_path), {'out_dir': str(out)})
        self.assertEqual(r_doc.status, 'ok', r_doc.detail)
        doc_txt = '\n'.join(p.text for p in docx.Document(r_doc.output).paragraphs)
        self.assertTrue('2026' in doc_txt or 'QingYan' in doc_txt, doc_txt)
        self.assertFalse(net, f'Unexpected network calls during offline OCR: {net}')

    def test_ai_engine_workflows_with_mock_client(self):
        doc_p = self.root / 'report.txt'
        doc_p.write_text('2026年3月某公司与青雁科技签署合作协议，金额50万元。', encoding='utf-8')
        out = self.root / 'ai_out'
        cfg = {'base_url': 'http://127.0.0.1:11434/v1', 'model': 'qwen2.5:7b', 'api_key': ''}

        def fake_client(_cfg, messages, **_kw):
            text = messages[-1]['content']
            if '摘要' in text:
                return json.dumps({'summary': '签署合作协议', 'key_points': ['金额50万元'], 'category': '合同'})
            if '提取这些字段' in text:
                return json.dumps({'公司': '青雁科技', '金额': '50万元'})
            if '新主文件名' in text:
                return json.dumps({'stem': '202603_青雁科技_合作协议', 'reason': '含日期和主体'})
            if '分类目录' in text:
                return json.dumps({'category': '合同协议', 'reason': '属于合作协议'})
            if '翻译' in text:
                return 'Cooperation agreement signed in March 2026.'
            return json.dumps({
                'recommended': [{'page': '文本工具', 'op': '敏感信息一键脱敏', 'reason': '适合打码'}],
                'regex': r'1[3-9]\d{9}',
                'explanation': '建议使用脱敏工具',
            })

        res_sum, sum_xlsx = ai_ops.ai_summarize_files([str(doc_p)], cfg, str(out), client_fn=fake_client)
        self.assertEqual(res_sum[0].status, 'ok')
        self.assertTrue(Path(sum_xlsx).is_file())

        res_ext, ext_xlsx = ai_ops.ai_extract_to_excel([str(doc_p)], cfg, ['公司', '金额'], str(out), client_fn=fake_client)
        self.assertEqual(res_ext[0].status, 'ok')
        wb = openpyxl.load_workbook(ext_xlsx)
        self.assertEqual(wb.active['B2'].value, '青雁科技')
        wb.close()

        rplan = ai_ops.ai_plan_smart_rename([str(doc_p)], cfg, '日期_主体', client_fn=fake_client)
        self.assertEqual(rplan[0]['new_name'], '202603_青雁科技_合作协议.txt')
        rr, rundo = ai_ops.ai_apply_rename_plan(rplan)
        self.assertEqual(rr[0].status, 'ok')
        self.assertTrue((self.root / '202603_青雁科技_合作协议.txt').is_file())
        _, left, err = undo_actions(rundo)
        self.assertFalse(left or err)
        self.assertTrue(doc_p.is_file())

        cplan = ai_ops.ai_plan_smart_classify([str(doc_p)], cfg, ['合同协议', '财务'], str(self.root / 'sorted'), client_fn=fake_client)
        cr, cundo = ai_ops.ai_apply_classify_plan(cplan)
        self.assertEqual(cr[0].status, 'ok')
        self.assertTrue((self.root / 'sorted' / '合同协议' / 'report.txt').is_file())
        _, left, err = undo_actions(cundo)
        self.assertFalse(left or err)
        self.assertTrue(doc_p.is_file())

        tr = ai_ops.ai_translate_or_polish([str(doc_p)], cfg, 'translate', '英文', str(out), client_fn=fake_client)
        self.assertEqual(tr[0].status, 'ok')
        self.assertTrue(Path(tr[0].output).is_file())

        # Offline fallback NL assistant (no base_url, no client_fn -> zero network)
        nl = ai_ops.ai_nl_assistant('我想把扫描件里的手机号脱敏', {}, [('文本工具', '敏感信息一键脱敏', '打码')], client_fn=None)
        self.assertTrue(nl['recommended'])
        self.assertIn('1[3-9]', nl['regex'])

    def test_v4_studio_ui_sidebar_palette_ai_page_and_no_emojis(self):
        win = MainWindow()
        win.show()
        APP.processEvents()
        try:
            self.assertEqual(len(win.pages), 23)
            self.assertEqual(win.pages[5].kind, 'text')
            self.assertEqual(win.pages[17].title, '任务流水线')
            self.assertEqual(win.pages[22].title, 'AI 智能工作台')

            # Sidebar collapse/expand preserves indices
            self.assertEqual(win.nav.width(), 216)
            win.toggle_sidebar(True)
            APP.processEvents()
            self.assertEqual(win.nav.width(), 64)
            win.toggle_sidebar(False)
            APP.processEvents()
            self.assertEqual(win.nav.width(), 216)

            # Command palette filtering and navigation
            dlg = CommandPaletteDialog(win)
            dlg.search_edit.setText('敏感信息一键脱敏')
            APP.processEvents()
            self.assertGreater(dlg.listw.count(), 0)
            dlg._activate(dlg.listw.item(0))
            APP.processEvents()
            self.assertEqual(win.stack.currentWidget().kind, 'word')

            # Hero quick-launch tile jumps to AI workbench
            win.goto_page(0)
            APP.processEvents()
            win.pages[0].findChild(type(win.logo_btn), 'heroTile_1').click()
            APP.processEvents()
            self.assertEqual(win.stack.currentWidget().title, 'AI 智能工作台')

            # Session-only key does not persist API key on disk
            ai_pg = win.pages[22]
            ai_pg.session_key_cb.setChecked(True)
            ai_pg.api_key_edit.setText('sk-secret-do-not-save')
            ai_pg._save_config()
            saved = ParamStore().load_ai_config()
            self.assertEqual(saved.get('api_key'), '')

            for p in Path('app').rglob('*.py'):
                for ln, line in enumerate(p.read_text(encoding='utf-8').splitlines(), 1):
                    bad = [ch for ch in line if ord(ch) > 0xFFFF]
                    self.assertFalse(bad, f'{p}:{ln} contains non-BMP emoji {bad}')
        finally:
            win.close()


if __name__ == '__main__':
    unittest.main(verbosity=2)
