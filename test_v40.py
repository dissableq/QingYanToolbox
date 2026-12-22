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
from engine import ai_agent, ai_builders, ai_ops, ai_sandbox, extra_ops, merge_ops, ocr_ops, ops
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

            # Redesigned direct-requirement AI UI controls
            self.assertFalse(ai_pg.allow_inplace_cb.isChecked())
            self.assertTrue(ai_pg.allow_sandbox_cb.isChecked())
            self.assertFalse(ai_pg.preview_first_cb.isChecked())
            self.assertEqual(ai_pg.run_btn.text(), '按需求直接执行')
            self.assertGreaterEqual(len(ai_pg.example_chips), 6)
            ai_pg.example_chips[0].click()
            APP.processEvents()
            self.assertIn('.xlsx', ai_pg.prompt_edit.toPlainText())
            ai_pg.preview_first_cb.setChecked(True)
            APP.processEvents()
            self.assertEqual(ai_pg.run_btn.text(), '生成执行方案')

            for p in [*Path('app').rglob('*.py'), Path('installer_entry.py')]:
                for ln, line in enumerate(p.read_text(encoding='utf-8').splitlines(), 1):
                    bad = [ch for ch in line if ord(ch) > 0xFFFF]
                    self.assertFalse(bad, f'{p}:{ln} contains non-BMP emoji {bad}')
        finally:
            win.close()

    def test_v50_porcelain_atelier_and_installer_ui(self):
        import zipfile
        import installer_entry as ie
        from app import icons

        # Verify zero raw Dingbat symbols remain in UI source files
        raw_dingbats = set('✔✘⚠✕▾①②③●○')
        for p in [*Path('app').rglob('*.py'), Path('installer_entry.py')]:
            for ln, line in enumerate(p.read_text(encoding='utf-8').splitlines(), 1):
                hit = [ch for ch in line if ch in raw_dingbats]
                self.assertFalse(hit, f'{p}:{ln} contains raw Dingbat {hit}')

        # Verify HiDPI 2x vector icon rasterization & rounded SVGs
        pm = icons.get_icon_pixmap('pdf', 16, '#0F6B6B')
        self.assertEqual(pm.devicePixelRatio(), 2.0)
        for key in ('upload', 'star_outline', 'status_ok', 'status_fail',
                    'status_warn', 'status_skip', 'backup', 'undo', 'play',
                    'folder_open', 'clock'):
            kpm = icons.get_icon_pixmap(key, 16, '#0F6B6B')
            self.assertFalse(kpm.isNull(), key)
            self.assertEqual(kpm.devicePixelRatio(), 2.0, key)
        for svg in ('check.svg', 'chevron.svg', 'chevron_up.svg', 'chevron_down.svg'):
            self.assertTrue((Path('app/assets') / svg).is_file(), svg)

        win = MainWindow()
        win.show()
        APP.processEvents()
        try:
            # Default Porcelain & Ink Atelier celadon accent
            self.assertEqual(win.theme.accent.upper(), '#0F6B6B')
            self.assertEqual(win.pages[1].file_box.property('dropZone'), True)

            # Empty favorites stays hidden on organic Home workspace
            self.assertFalse(win.pages[0]._fav_title.isVisible())

            # Quick studio 2x2 dock omits duplicate 首页 and syncs nav selection
            self.assertNotIn(0, win._pinned_btns)
            pin_ai = win._pinned_btns[22]
            pin_ai.click()
            APP.processEvents()
            self.assertEqual(win.nav.currentRow(), 22)
            self.assertTrue(pin_ai.isChecked())
            self.assertFalse(win._pinned_btns[18].isChecked())
        finally:
            win.close()

        # Installer Splash + Wizard across Setup -> Progress -> Finish
        zip_p = self.root / 'payload.zip'
        with zipfile.ZipFile(zip_p, 'w') as zf:
            zf.writestr('青雁批量工具箱.exe', b'exe')
            zf.writestr('_internal/ok.txt', b'1')
        splash = ie._show_splash(APP)
        self.assertIsNotNone(splash)
        wiz = ie.InstallWizard(str(zip_p), {'exe': '青雁批量工具箱.exe', 'version': ie.VERSION}, splash=splash)
        try:
            self.assertEqual(wiz.stack.currentIndex(), 0)
            self.assertTrue(wiz.cb_shortcut.isChecked())
            wiz.cb_shortcut.click()
            APP.processEvents()
            self.assertFalse(wiz.cb_shortcut.isChecked())
            wiz.ed_path.setText(str(self.root / 'installed'))
            APP.processEvents()
            self.assertTrue(wiz.btn_ok.isEnabled())
            wiz._switch_page(1)
            wiz._timeline.set_step(1)
            wiz._on_progress(1, 2, '_internal/ok.txt')
            APP.processEvents()
            self.assertEqual(wiz.lbl_pct.text(), '50%')
            wiz._on_finish(str(self.root / 'installed'), 0)
            APP.processEvents()
            self.assertEqual(wiz.stack.currentIndex(), 2)
            self.assertEqual(wiz.lbl_finish_title.text(), '安装已完成')
        finally:
            wiz.w.close()

    def test_v52_atelier_full_surface_polish(self):
        from app.design import PageHeader, stylesheet

        win = MainWindow()
        win.show()
        APP.processEvents()
        try:
            qss = stylesheet(win.theme)
            self.assertIn('QScrollBar::add-page:vertical', qss)
            self.assertIn('QScrollBar::add-page:horizontal', qss)

            for title in (
                'Word 工具', '合并与拆分', '辅助工具', '任务台账',
                '回收站', '任务流水线', '统一替换', '帮助中心',
                '全局设置', '办公模板库', 'AI 智能工作台',
            ):
                page = win.pages[win.page_index_by_title[title]]
                self.assertTrue(
                    bool(page.findChildren(PageHeader)),
                    f'{title} missing PageHeader',
                )

            about_page = win.pages[win.page_index_by_title['关于']]
            self.assertTrue(hasattr(about_page, '_about_emblem'))
            self.assertFalse(about_page._about_emblem.pixmap().isNull())

            settings_page = win.pages[win.page_index_by_title['全局设置']]
            self.assertFalse(settings_page.preset_table.verticalHeader().isVisible())
            records_page = win.pages[win.page_index_by_title['任务台账']]
            self.assertEqual(len(records_page._stat_frames), 5)
            self.assertTrue(all(f.property('statCard') for f in records_page._stat_frames))

            # Full light -> dark -> accent switch across all 23 pages without errors
            win.toggle_theme_mode()
            APP.processEvents()
            self.assertEqual(win.theme.mode, 'dark')

            win.apply_theme('light', '#1D6391', 1.0)
            APP.processEvents()
            self.assertEqual(settings_page._accent_name_lbl.text(), '天青')

            # Restore default theme
            win.apply_theme('light', '#0F6B6B', 1.0)
            APP.processEvents()
            self.assertEqual(settings_page._accent_name_lbl.text(), '青黛')
        finally:
            win.close()

    def test_v53_p0_ux_triage_search_toast_dwm(self):
        from app import search_utils, win32_dwm
        from app.command_palette import CommandPaletteDialog
        from app.design import stylesheet
        from app.home_workspace import clear_triage, show_triage, suggest_triage_actions

        # 1) Pinyin initials, multi-token, and synonym scoring
        self.assertGreater(search_utils.score_match('tm', '敏感信息脱敏', 'Word 工具'), 0)
        self.assertGreater(search_utils.score_match('hb', '合并与拆分', '功能页面'), 0)
        self.assertGreater(search_utils.score_match('cmm', '重命名', '重命名工具'), 0)
        self.assertGreater(search_utils.score_match('pdf 水印', '添加水印', 'PDF 工具'), 0)
        self.assertGreater(search_utils.score_match('变小', '按目标体积(KB)压缩', '图片工具'), 0)
        self.assertEqual(search_utils.score_match('totally_missing_xyz', '添加水印', 'PDF 工具'), 0)

        # Zero raw Dingbats or non-BMP emojis in P0 modules too
        raw_dingbats = set('✔✘⚠✕▾①②③●○')
        for p in [*Path('app').rglob('*.py'), Path('installer_entry.py')]:
            for ln, line in enumerate(p.read_text(encoding='utf-8').splitlines(), 1):
                hit = [ch for ch in line if ch in raw_dingbats or ord(ch) > 0xFFFF]
                self.assertFalse(hit, f'{p}:{ln} contains disallowed char {hit}')

        # Prepare real sample paths for triage
        tdir = self.root / 'triage'
        sub = tdir / 'folder_a'
        sub.mkdir(parents=True)
        pdf_p = tdir / 'scan.pdf'
        img_p = tdir / 'pic.png'
        doc_p = tdir / 'note.docx'
        xls_p = tdir / 'data.xlsx'
        for p, data in ((pdf_p, b'%PDF'), (img_p, b'PNG'), (doc_p, b'PK'), (xls_p, b'PK')):
            p.write_bytes(data)

        _, pdf_acts = suggest_triage_actions([str(pdf_p)])
        self.assertEqual(pdf_acts[0][1], '格式转换')
        _, img_acts = suggest_triage_actions([str(img_p)])
        self.assertEqual(img_acts[0][1], '格式转换')
        _, doc_acts = suggest_triage_actions([str(doc_p)])
        self.assertEqual(doc_acts[0][1], 'Word 工具')
        _, xls_acts = suggest_triage_actions([str(xls_p)])
        self.assertEqual(xls_acts[0][1], 'Excel 工具')
        _, dir_acts = suggest_triage_actions([str(sub)])
        self.assertEqual(dir_acts[0][1], '统一替换')

        win = MainWindow()
        win.show()
        APP.processEvents()
        try:
            # 2) DWM safe offscreen behavior + QSS rules
            self.assertFalse(win32_dwm.apply_window_chrome(win, True))
            qss = stylesheet(win.theme)
            for needle in ('QMessageBox', 'QInputDialog', 'QFrame#toastPill', 'QFrame[triageBar="true"]'):
                self.assertIn(needle, qss)

            # 3) Floating Toast notification works cleanly in offscreen mode
            win.show_toast('已保存方案：测试', tone='ok')
            self.assertEqual(win._toast.text(), '已保存方案：测试')
            self.assertTrue(win._toast.isVisible())

            # 4) CommandPalette Pinyin & multi-token filtering
            pal = CommandPaletteDialog(win)
            pal.search_edit.setText('tm')
            APP.processEvents()
            self.assertGreater(pal.listw.count(), 0)
            pal.close()

            # 5) HomePage search + triage flow + goto_with_files
            home = win.pages[0]
            home.search_edit.setText('pdf 水印')
            APP.processEvents()
            self.assertGreater(len(home.tool_area.cards), 0)
            home.search_edit.clear()
            APP.processEvents()

            show_triage(home, [str(pdf_p)])
            self.assertTrue(home.triage_bar.isVisible())
            win.goto_with_files('PDF 工具', None, [str(pdf_p)])
            APP.processEvents()
            self.assertEqual(win.nav.currentRow(), win.page_index_by_title['PDF 工具'])
            self.assertIn('scan.pdf', win.pages[win.page_index_by_title['PDF 工具']].file_edit.text())

            win.goto_with_files('统一替换', None, [str(sub)])
            self.assertIn('folder_a', win.pages[win.page_index_by_title['统一替换']].root_edit.text())

            win.goto_with_files('合并与拆分', None, [str(pdf_p), str(doc_p)])
            self.assertEqual(win.pages[win.page_index_by_title['合并与拆分']].listw.count(), 2)
            clear_triage(home)
            self.assertFalse(home.triage_bar.isVisible())
        finally:
            win.close()

    def test_v41_ai_builders_sandbox_security_and_agent_execution(self):
        out = self.root / 'agent_out'
        out.mkdir()

        # 1) All 5 builders produce valid, inspectable CJK files
        docx_p = ai_builders.build_docx(
            str(out / 'report.docx'),
            title='测试报告',
            content='# 概览\n\n- 要点一\n- 要点二\n\n| 部门 | 预算 |\n| --- | --- |\n| 研发 | 120万 |',
        )
        d = docx.Document(docx_p)
        self.assertTrue(any('测试报告' in p.text for p in d.paragraphs))
        self.assertEqual(d.tables[0].cell(1, 0).text, '研发')

        xlsx_p = ai_builders.build_xlsx(str(out / 'data.xlsx'), [
            {'name': '明细', 'headers': ['部门', '费用'], 'rows': [['研发', 100], ['市场', '=50+50']]},
        ])
        wb = openpyxl.load_workbook(xlsx_p)
        self.assertEqual(wb['明细']['B3'].value, '=50+50')
        wb.close()

        pptx_p = ai_builders.build_pptx(str(out / 'deck.pptx'), [
            {'title': '季度总结', 'subtitle': '2026 Q4', 'bullets': ['营收增长 35%'],
             'table': {'headers': ['指标', '数值'], 'rows': [['签单', '88 份']]}, 'notes': '备注'},
        ])
        prs = Presentation(pptx_p)
        self.assertEqual(len(prs.slides), 1)

        pdf_p = ai_builders.build_pdf(str(out / 'summary.pdf'), title='总结文件', content='## 结论\n\n- 全部达标')
        with pymupdf.open(pdf_p) as pd:
            self.assertGreater(len(pd), 0)
            self.assertIn('总结文件', pd[0].get_text())

        txt_p = ai_builders.build_text(str(out / 'note.md'), '# hello')
        self.assertEqual(Path(txt_p).read_text(encoding='utf-8'), '# hello')

        # 2) Sandbox runs complex aggregation safely while protecting originals
        src_dir = self.root / 'src_data'
        src_dir.mkdir()
        sales_wb = openpyxl.Workbook()
        sales_ws = sales_wb.active
        sales_ws.append(['类别', '金额'])
        sales_ws.append(['办公', 120])
        sales_ws.append(['差旅', 300])
        sales_ws.append(['办公', 80])
        sales_xlsx = src_dir / 'expenses.xlsx'
        sales_wb.save(sales_xlsx)
        sales_wb.close()
        orig_bytes = sales_xlsx.read_bytes()

        sb_out = self.root / 'sb_out'
        script_ok = """
totals = collections.defaultdict(float)
for p in INPUT_FILES:
    wb = openpyxl.load_workbook(p, data_only=True)
    ws = wb.active
    for cat, amt in ws.iter_rows(min_row=2, values_only=True):
        if cat:
            totals[str(cat)] += float(amt or 0)
    wb.close()
rows = [[k, v] for k, v in sorted(totals.items())]
save_xlsx('费用分类汇总.xlsx', [{'name': '汇总', 'headers': ['类别', '合计'], 'rows': rows}])
"""
        sb_res = ai_sandbox.run_sandbox_script(script_ok, [str(sales_xlsx)], str(sb_out))
        self.assertTrue(sb_res['ok'], sb_res['error'])
        self.assertEqual(sales_xlsx.read_bytes(), orig_bytes)
        self.assertEqual(len(sb_res['created_files']), 1)
        wb_agg = openpyxl.load_workbook(sb_res['created_files'][0])
        self.assertEqual(wb_agg['汇总']['A2'].value, '办公')
        self.assertEqual(wb_agg['汇总']['B2'].value, 200)
        wb_agg.close()

        # 3) Sandbox security blocks forbidden imports, dunders, outside writes/deletes, network
        outside_file = self.root / 'outside.txt'
        outside_file.write_text('keep me', encoding='utf-8')
        bad_scripts = [
            'import subprocess\nsubprocess.run(["whoami"])',
            'import socket\nsocket.getaddrinfo("example.com", 80)',
            'import os\nos.remove("x")',
            'x = ().__class__.__bases__[0].__subclasses__()',
            f'open({repr(str(outside_file))}, "w").write("pwn")',
            'getattr(open, "__closure__")',
            f'd = pymupdf.open(); d.new_page(); d.save({repr(str(self.root / "outside.pdf"))})',
        ]
        for code in bad_scripts:
            bad = ai_sandbox.run_sandbox_script(code, [str(sales_xlsx)], str(sb_out))
            self.assertFalse(bad['ok'], f'Security vector unexpectedly succeeded: {code}')
        self.assertEqual(outside_file.read_text(encoding='utf-8'), 'keep me')
        self.assertFalse((self.root / 'outside.pdf').exists())

        # 4) Autonomous agent chains toolbox_op + self-healing run_python + write_docx
        scan_img = src_dir / 'phone_scan.png'
        im = Image.new('RGB', (560, 140), 'white')
        dr = ImageDraw.Draw(im)
        dr.text((24, 40), 'Tel 13812345678', fill='black', font=ImageFont.load_default(size=36))
        im.save(scan_img)

        llm_calls = []

        def agent_mock(_cfg, messages, **_kw):
            u = messages[-1]['content']
            llm_calls.append(u[:40])
            if '修复并返回新的完整脚本' in u:
                return json.dumps({
                    'code': "save_xlsx('自愈汇总.xlsx', [{'name': '结果', 'headers': ['项', '值'], 'rows': [['修复成功', 42]]}])",
                })
            return json.dumps({
                'summary': '识别图片、脱敏敏感信息并生成修复后的汇总 Excel 与说明 Word',
                'steps': [
                    {'action': 'toolbox_op', 'title': '离线 OCR 转 Word', 'op_name': 'ocr_to_docx'},
                    {'action': 'toolbox_op', 'title': '手机号脱敏', 'op_name': 'desensitize', 'use_previous_outputs': True},
                    {'action': 'run_python', 'title': '定制统计脚本（触发自动修复）',
                     'code': "d = {}\nx = d['missing_key']"},
                    {'action': 'write_docx', 'title': '输出总结文档',
                     'filename': '交付总结.docx', 'title_doc': '交付总结',
                     'content': '已完成扫描件脱敏与汇总制表。'},
                ],
            })

        agent_out = self.root / 'agent_deliver'
        res = ai_agent.run_ai_requirement(
            '把图片转Word并脱敏，顺便出一份汇总表和总结Word',
            [str(scan_img)],
            {'base_url': 'http://127.0.0.1:11434/v1', 'model': 'qwen2.5:7b', 'api_key': ''},
            str(agent_out),
            allow_inplace=False,
            allow_sandbox=True,
            use_ocr=True,
            client_fn=agent_mock,
        )
        self.assertTrue(res['ok'], res.get('error'))
        self.assertTrue(any(p.endswith('.docx') for p in res['outputs']))
        self.assertTrue(any('自愈汇总' in os.path.basename(p) for p in res['outputs']))
        self.assertIn('自动修复', res['steps'][2]['detail'])

        # 5) Preview-first + allow_inplace rename + undo
        ren_f = src_dir / 'old_note.txt'
        ren_f.write_text('客户回访记录', encoding='utf-8')
        plan = ai_agent.plan_ai_task(
            '重命名为回访记录',
            [str(ren_f)],
            {'base_url': 'http://127.0.0.1:11434/v1', 'model': 'qwen2.5:7b'},
            str(agent_out),
            allow_inplace=True,
            client_fn=lambda _c, _m, **_k: json.dumps({
                'summary': '原地重命名（可撤销）',
                'steps': [{'action': 'batch_ai_files', 'title': '智能重命名', 'task': 'smart_rename', 'rule': '回访记录'}],
            }),
        )
        ex = ai_agent.execute_ai_plan(
            plan, [str(ren_f)],
            {'base_url': 'http://127.0.0.1:11434/v1', 'model': 'qwen2.5:7b'},
            str(agent_out), allow_inplace=True,
            client_fn=lambda _c, _m, **_k: json.dumps({'stem': '202612_客户回访', 'reason': '匹配内容'}),
        )
        self.assertTrue(ex['ok'], ex.get('error'))
        self.assertTrue((src_dir / '202612_客户回访.txt').is_file())
        self.assertFalse(ren_f.exists())
        _, left, err = undo_actions(ex['undo_actions'])
        self.assertFalse(left or err)
        self.assertTrue(ren_f.is_file())

    def test_v54_p1_security_and_performance(self):
        import io
        import time
        import urllib.error
        from PySide6.QtWidgets import QMessageBox
        from engine import crypto
        from engine.core import BatchWorker, FileResult, TaskSpec
        from engine.store import load_recent, load_records_index

        # 1) Windows DPAPI encryption + legacy plaintext auto-migration
        enc = crypto.protect_secret('sk-dpapi-test-key')
        if sys.platform == 'win32':
            self.assertTrue(crypto.is_protected(enc))
            self.assertNotIn('sk-dpapi-test-key', enc)
            self.assertEqual(crypto.unprotect_secret(enc), 'sk-dpapi-test-key')

        store = ParamStore()
        store.save_ai_config({
            'preset': 'DeepSeek',
            'base_url': 'https://api.deepseek.com/v1',
            'model': 'deepseek-chat',
            'api_key': 'sk-dpapi-test-key',
            'session_only_key': False,
        })
        raw_params = Path(store.path).read_text(encoding='utf-8')
        if sys.platform == 'win32':
            self.assertNotIn('sk-dpapi-test-key', raw_params)
            self.assertIn('dpapi:', raw_params)
        self.assertEqual(store.load_ai_config().get('api_key'), 'sk-dpapi-test-key')

        # Simulate legacy plaintext key on disk and confirm automatic migration
        all_data = json.loads(raw_params)
        all_data['ai_config']['api_key'] = 'sk-legacy-plain-999'
        Path(store.path).write_text(json.dumps(all_data, ensure_ascii=False), encoding='utf-8')
        migrated_cfg = store.load_ai_config()
        self.assertEqual(migrated_cfg.get('api_key'), 'sk-legacy-plain-999')
        if sys.platform == 'win32':
            migrated_raw = Path(store.path).read_text(encoding='utf-8')
            self.assertNotIn('sk-legacy-plain-999', migrated_raw)
            self.assertIn('dpapi:', migrated_raw)

        # 2) Subprocess AI sandbox: timeout, cancel, read allowlist & IPC ai_ask
        sb_dir = self.root / 'sb_p1'
        sb_dir.mkdir()
        in_file = self.root / 'allowed_input.txt'
        in_file.write_text('hello sandbox', encoding='utf-8')
        outside_secret = self.root / 'secret_outside.txt'
        outside_secret.write_text('TOP_SECRET_VALUE', encoding='utf-8')
        outside_pdf = self.root / 'secret_outside.pdf'
        doc_sec = pymupdf.open()
        doc_sec.new_page().insert_text((40, 40), 'PDF SECRET')
        doc_sec.save(outside_pdf)
        doc_sec.close()

        t_start = time.monotonic()
        r_to = ai_sandbox.run_sandbox_script(
            'while True:\n    pass\n', [str(in_file)], str(sb_dir), timeout_sec=1.2,
        )
        self.assertFalse(r_to['ok'])
        self.assertIn('超时', r_to['error'])
        self.assertLess(time.monotonic() - t_start, 8.0)

        cancel_ticks = [0]

        def cancel_after_three():
            cancel_ticks[0] += 1
            return cancel_ticks[0] >= 3

        r_cancel = ai_sandbox.run_sandbox_script(
            'while True:\n    pass\n', [str(in_file)], str(sb_dir),
            cancel=cancel_after_three, timeout_sec=15.0,
        )
        self.assertFalse(r_cancel['ok'])
        self.assertIn('取消', r_cancel['error'])

        for blocked_read in (
            f'txt = open({repr(str(outside_secret))}, "r", encoding="utf-8").read()\nsave_text("leak.txt", txt)',
            f'txt = read_text({repr(str(outside_secret))})\nsave_text("leak2.txt", txt)',
            f'txt = open({repr(str(store.path))}, "r", encoding="utf-8").read()\nsave_text("leak3.txt", txt)',
            f'd = pymupdf.open({repr(str(outside_pdf))})\nsave_text("leak4.txt", d[0].get_text())',
        ):
            r_blk = ai_sandbox.run_sandbox_script(blocked_read, [str(in_file)], str(sb_dir))
            self.assertFalse(r_blk['ok'], f'Blocked read unexpectedly succeeded: {blocked_read}')
            self.assertFalse(r_blk['created_files'])

        r_ipc = ai_sandbox.run_sandbox_script(
            'txt = read_text(INPUT_FILES[0])\nans = ai_ask("ask:" + txt)\nsave_text("ipc_out.txt", ans)\n',
            [str(in_file)],
            str(sb_dir),
            ai_ask_fn=lambda p: f'pong[{p}]',
        )
        self.assertTrue(r_ipc['ok'], r_ipc['error'])
        self.assertEqual(len(r_ipc['created_files']), 1)
        self.assertIn('pong[ask:hello sandbox]', Path(r_ipc['created_files'][0]).read_text(encoding='utf-8'))

        # 3) AI request exponential backoff retry (retry 503/429, fail fast on 401)
        calls = []

        class _FakeResp:
            def __init__(self, payload: bytes):
                self._payload = payload

            def read(self):
                return self._payload

            def __enter__(self):
                return self

            def __exit__(self, *args):
                return False

        def flaky_urlopen(req, timeout=60):
            calls.append(len(calls) + 1)
            if len(calls) == 1:
                raise urllib.error.HTTPError(req.full_url, 503, 'Service Unavailable', {}, io.BytesIO(b'busy'))
            if len(calls) == 2:
                raise urllib.error.HTTPError(req.full_url, 429, 'Too Many Requests', {}, io.BytesIO(b'rate'))
            return _FakeResp(json.dumps({'choices': [{'message': {'content': 'OK_AFTER_RETRY'}}]}).encode('utf-8'))

        with patch('engine.ai_ops.urllib.request.urlopen', side_effect=flaky_urlopen), \
             patch('engine.ai_ops.time.sleep') as mock_sleep:
            reply = ai_ops.chat_completion(
                {'base_url': 'http://127.0.0.1:11434/v1', 'model': 'qwen2.5:7b'},
                [{'role': 'user', 'content': 'hi'}],
            )
            self.assertEqual(reply, 'OK_AFTER_RETRY')
            self.assertEqual(len(calls), 3)
            self.assertEqual(mock_sleep.call_count, 2)

        auth_calls = []

        def unauth_urlopen(req, timeout=60):
            auth_calls.append(1)
            raise urllib.error.HTTPError(req.full_url, 401, 'Unauthorized', {}, io.BytesIO(b'bad key'))

        with patch('engine.ai_ops.urllib.request.urlopen', side_effect=unauth_urlopen), \
             patch('engine.ai_ops.time.sleep') as mock_sleep2:
            with self.assertRaises(RuntimeError) as ctx:
                ai_ops.chat_completion(
                    {'base_url': 'http://127.0.0.1:11434/v1', 'model': 'qwen2.5:7b'},
                    [{'role': 'user', 'content': 'hi'}],
                )
            self.assertIn('401', str(ctx.exception))
            self.assertEqual(len(auth_calls), 1)
            self.assertEqual(mock_sleep2.call_count, 0)

        # 4) Deferred page loading, records_index.json outside records/, multi-task undo & parallel BatchWorker
        win = MainWindow()
        win.show()
        APP.processEvents()
        try:
            rec_page = win.pages[win.page_index_by_title['任务台账']]
            trash_page = win.pages[win.page_index_by_title['回收站']]
            settings_page = win.pages[win.page_index_by_title['全局设置']]
            self.assertFalse(rec_page._loaded)
            self.assertFalse(trash_page._loaded)
            self.assertFalse(settings_page._presets_loaded)

            # Settings workers_combo persistence
            self.assertTrue(hasattr(settings_page, 'workers_combo'))
            win.goto_page(win.page_index_by_title['全局设置'])
            APP.processEvents()
            self.assertTrue(settings_page._presets_loaded)
            idx_8 = settings_page.workers_combo.findData(8)
            self.assertGreaterEqual(idx_8, 0)
            settings_page.workers_combo.setCurrentIndex(idx_8)
            APP.processEvents()
            self.assertEqual(ParamStore().get_max_workers(), 8)
            idx_4 = settings_page.workers_combo.findData(4)
            settings_page.workers_combo.setCurrentIndex(idx_4)
            APP.processEvents()
            self.assertEqual(ParamStore().get_max_workers(), 4)

            # Task A then Task B, undo Task A selectively from RecordsPage
            f_a = self.root / 'task_a.txt'
            f_a_dst = self.root / 'task_a_renamed.txt'
            f_b = self.root / 'task_b.txt'
            f_b_dst = self.root / 'task_b_renamed.txt'
            f_a.write_text('alpha', encoding='utf-8')
            f_b.write_text('beta', encoding='utf-8')

            def _move_proc(dst_path):
                def _fn(src, _opts):
                    os.rename(src, dst_path)
                    act = {'src': src, 'dst': dst_path, 'kind': 'move'}
                    return FileResult(src, 'ok', 'moved', dst_path, undo=[act])
                return _fn

            w_a = BatchWorker(
                TaskSpec('rename', '任务A重命名', [str(f_a)], {'op_name': '测试A'}),
                _move_proc(str(f_a_dst)), win.RECORDS_DIR, win.UNDO_MANIFEST, max_workers=4,
            )
            self.assertEqual(w_a._effective_workers(4), 1)
            w_a.start()
            self.assertTrue(w_a.wait(5000))
            time.sleep(0.02)
            w_b = BatchWorker(
                TaskSpec('rename', '任务B重命名', [str(f_b)], {'op_name': '测试B'}),
                _move_proc(str(f_b_dst)), win.RECORDS_DIR, win.UNDO_MANIFEST, max_workers=4,
            )
            w_b.start()
            self.assertTrue(w_b.wait(5000))

            self.assertTrue(f_a_dst.is_file() and f_b_dst.is_file())
            self.assertTrue(all(fn != 'records_index.json' for fn in os.listdir(win.RECORDS_DIR)))
            self.assertTrue((Path(win.APP_DATA_DIR) / 'records_index.json').is_file())
            self.assertEqual(len(load_records_index(win.RECORDS_DIR)), 2)
            self.assertTrue(load_recent(win.RECORDS_DIR, 5))

            win.goto_page(win.page_index_by_title['任务台账'])
            APP.processEvents()
            self.assertTrue(rec_page._loaded)
            self.assertEqual(rec_page.table.columnCount(), 7)
            self.assertEqual(rec_page.table.rowCount(), 2)

            row_a = -1
            row_b = -1
            for r_i in range(rec_page.table.rowCount()):
                title_txt = rec_page.table.item(r_i, 2).text()
                if '任务A' in title_txt:
                    row_a = r_i
                elif '任务B' in title_txt:
                    row_b = r_i
            self.assertGreaterEqual(row_a, 0)
            self.assertGreaterEqual(row_b, 0)
            self.assertEqual(rec_page.table.item(row_a, 6).text(), '1 项')
            self.assertEqual(rec_page.table.item(row_b, 6).text(), '1 项')

            rec_page.table.selectRow(row_a)
            with patch.object(QMessageBox, 'question', return_value=QMessageBox.Yes), \
                 patch.object(QMessageBox, 'information'):
                rec_page.undo_selected()
            APP.processEvents()
            self.assertTrue(f_a.is_file())
            self.assertFalse(f_a_dst.exists())
            self.assertTrue(f_b_dst.is_file())
            for r_i in range(rec_page.table.rowCount()):
                title_txt = rec_page.table.item(r_i, 2).text()
                if '任务A' in title_txt:
                    self.assertEqual(rec_page.table.item(r_i, 6).text(), '—')
                elif '任务B' in title_txt:
                    self.assertEqual(rec_page.table.item(r_i, 6).text(), '1 项')

            # Parallel BatchWorker check across 6 files
            par_dir = self.root / 'parallel_docs'
            par_dir.mkdir()
            par_files = []
            for k in range(6):
                fp = par_dir / f'doc_{k}.txt'
                fp.write_text(f'line_{k}', encoding='utf-8')
                par_files.append(str(fp))
            seen_threads = set()
            par_worker = BatchWorker(
                TaskSpec('text', '并发文本处理', par_files, {'op_name': '查找替换'}),
                lambda p, _o: (seen_threads.add(__import__('threading').get_ident()), FileResult(p, 'ok', 'done'))[1],
                win.RECORDS_DIR,
                win.UNDO_MANIFEST,
                max_workers=4,
            )
            self.assertEqual(par_worker._effective_workers(len(par_files)), 4)
            par_worker.start()
            self.assertTrue(par_worker.wait(5000))
            self.assertEqual(len(par_worker.results), 6)
            self.assertTrue(all(r.status == 'ok' for r in par_worker.results))
            self.assertEqual(
                BatchWorker(TaskSpec('convert', '格式转换', par_files, {'op_name': 'Word 转 PDF'}),
                            lambda p, _o: FileResult(p), win.RECORDS_DIR, max_workers=4)._effective_workers(6),
                1,
            )
            self.assertEqual(
                BatchWorker(TaskSpec('pdf', 'PDF 工具', par_files, {'op_name': '每N页拆分合并'}),
                            lambda p, _o: FileResult(p), win.RECORDS_DIR, max_workers=4)._effective_workers(6),
                1,
            )
        finally:
            win.close()

    def test_v55_p2_ocr_preview_ai_shell_cli(self):
        import io
        import zipfile
        import installer_entry as ie
        from app import cli, shell_integration
        from app.preview_drawer import FilePreviewDrawer
        from engine import convert_ops

        # 1) Offline dual-layer searchable PDF from image, scanned PDF, and blank image
        net = []

        def hook(ev, _args):
            if ev in ('socket.connect', 'socket.getaddrinfo', 'urllib.Request', 'http.client.connect'):
                net.append(ev)

        scan_img = self.root / 'scan_layer.png'
        im = Image.new('RGB', (560, 140), 'white')
        dr = ImageDraw.Draw(im)
        dr.text((24, 40), 'QingYan Searchable 2026', fill='black', font=ImageFont.load_default(size=36))
        im.save(scan_img)

        scan_pdf = self.root / 'scan_layer.pdf'
        doc_raw = pymupdf.open()
        pg_raw = doc_raw.new_page(width=560, height=140)
        pg_raw.insert_image(pg_raw.rect, filename=str(scan_img))
        doc_raw.save(scan_pdf)
        doc_raw.close()

        solid_img = self.root / 'solid.png'
        Image.new('RGB', (120, 80), '#1D6391').save(solid_img)

        sys.addaudithook(hook)
        ocr_out = self.root / 'searchable_out'
        r_img_pdf = convert_ops.convert_file(str(scan_img), {'convert': 'img_ocr_pdf', 'out_dir': str(ocr_out)})
        self.assertEqual(r_img_pdf.status, 'ok', r_img_pdf.detail)
        with pymupdf.open(r_img_pdf.output) as d1:
            t1 = d1[0].get_text('text')
            self.assertTrue('2026' in t1 or 'QingYan' in t1 or 'Searchable' in t1, repr(t1))

        r_pdf_pdf = convert_ops.convert_file(str(scan_pdf), {'convert': 'pdf_ocr_pdf', 'out_dir': str(ocr_out)})
        self.assertEqual(r_pdf_pdf.status, 'ok', r_pdf_pdf.detail)
        with pymupdf.open(r_pdf_pdf.output) as d2:
            t2 = d2[0].get_text('text')
            self.assertTrue('2026' in t2 or 'QingYan' in t2 or 'Searchable' in t2, repr(t2))

        r_solid = convert_ops.convert_file(str(solid_img), {'convert': 'img_ocr_pdf', 'out_dir': str(ocr_out)})
        self.assertEqual(r_solid.status, 'ok', r_solid.detail)
        self.assertTrue(Path(r_solid.output).is_file())
        self.assertFalse(net, f'Unexpected network during searchable PDF OCR: {net}')

        # 2) Inline FilePreviewDrawer across 6 formats + empty
        pv_dir = self.root / 'preview_samples'
        pv_dir.mkdir()
        pv_txt = pv_dir / 'note.txt'
        pv_txt.write_text('Hello Preview\n第二行', encoding='utf-8')
        pv_docx = pv_dir / 'doc.docx'
        d_doc = docx.Document()
        d_doc.add_paragraph('Word 预览段落')
        d_doc.save(pv_docx)
        pv_xlsx = pv_dir / 'book.xlsx'
        wb = openpyxl.Workbook()
        wb.active.append(['列A', '列B'])
        wb.active.append(['值1', '值2'])
        wb.save(pv_xlsx)
        wb.close()
        pv_pptx = pv_dir / 'slides.pptx'
        prs = Presentation()
        prs.slides.add_slide(prs.slide_layouts[6])
        prs.save(pv_pptx)

        drawer = FilePreviewDrawer()
        try:
            self.assertEqual(drawer.preview_file(str(scan_img)), 'image')
            self.assertEqual(drawer.preview_file(r_img_pdf.output), 'pdf')
            self.assertEqual(drawer.preview_file(str(pv_txt)), 'text')
            self.assertIn('Hello Preview', drawer.text_edit.toPlainText())
            self.assertEqual(drawer.preview_file(str(pv_docx)), 'docx')
            self.assertIn('Word 预览段落', drawer.text_edit.toPlainText())
            self.assertEqual(drawer.preview_file(str(pv_xlsx)), 'xlsx')
            self.assertEqual(drawer.table_widget.rowCount(), 1)
            self.assertEqual(drawer.preview_file(str(pv_pptx)), 'pptx')
            self.assertEqual(drawer.preview_file(str(self.root / 'missing.xyz')), 'empty')
        finally:
            drawer.close()

        # 3) AI SSE streaming parser & chat_completion_stream + multi-turn follow-up
        self.assertEqual(ai_ops.parse_sse_chunk('data: {"choices":[{"delta":{"content":"青"}}]}'), '青')
        self.assertIsNone(ai_ops.parse_sse_chunk('data: [DONE]'))

        class _FakeStreamResp:
            def __init__(self, lines):
                self._lines = lines
                self.headers = {'Content-Type': 'text/event-stream'}

            def __iter__(self):
                return iter(self._lines)

            def __enter__(self):
                return self

            def __exit__(self, *args):
                return False

        sse_lines = [
            b'data: {"choices":[{"delta":{"content":"\xe4\xbd\xa0"}}]}\n',
            b'data: {"choices":[{"delta":{"content":"\xe5\xa5\xbd"}}]}\n',
            b'data: [DONE]\n',
        ]
        streamed_deltas = []
        with patch('engine.ai_ops.urllib.request.urlopen', return_value=_FakeStreamResp(sse_lines)):
            full = ai_ops.chat_completion_stream(
                {'base_url': 'http://127.0.0.1:11434/v1', 'model': 'qwen2.5:7b'},
                [{'role': 'user', 'content': 'say hi'}],
                on_chunk=lambda delta, _full: streamed_deltas.append(delta),
            )
        self.assertEqual(full, '你好')
        self.assertEqual(streamed_deltas, ['你', '好'])

        follow_out = self.root / 'ai_followup_out'
        res_t1 = ai_agent.run_ai_requirement(
            '生成初版表格',
            [],
            {'base_url': 'http://127.0.0.1:11434/v1', 'model': 'qwen2.5:7b'},
            str(follow_out),
            client_fn=lambda _c, _m, **_k: json.dumps({
                'summary': '已生成初表 draft.xlsx',
                'steps': [{'action': 'write_xlsx', 'title': '写入表格', 'filename': 'draft.xlsx',
                           'sheets': [{'name': 'Sheet1', 'headers': ['项', '数'], 'rows': [['A', 10]]}]}],
            }),
        )
        self.assertTrue(res_t1['ok'])
        draft_p = res_t1['outputs'][0]
        seen_followup_prompt = []

        def _turn2_client(_cfg, messages, **_kw):
            u = messages[-1]['content']
            seen_followup_prompt.append(u)
            return json.dumps({
                'summary': '读取上一轮产出并另存汇总文本',
                'steps': [{
                    'action': 'run_python',
                    'title': '基于上一轮文件继续处理',
                    'code': 'save_text("followup.txt", "count=" + str(len(INPUT_FILES)) + "|" + os_path.basename(INPUT_FILES[0]))',
                }],
            })

        res_t2 = ai_agent.run_ai_requirement(
            '在上一轮结果基础上加一份文本说明',
            [],
            {'base_url': 'http://127.0.0.1:11434/v1', 'model': 'qwen2.5:7b'},
            str(follow_out),
            history=[{'requirement': '生成初版表格', 'summary': '已生成初表 draft.xlsx'}],
            previous_outputs=[draft_p],
            client_fn=_turn2_client,
        )
        self.assertTrue(res_t2['ok'], res_t2.get('error'))
        self.assertIn('多轮上下文', seen_followup_prompt[0])
        self.assertIn('draft.xlsx', seen_followup_prompt[0])
        self.assertIn('draft.xlsx', Path(res_t2['outputs'][0]).read_text(encoding='utf-8'))

        # 4) Mocked HKCU Registry, Installer unchecked checkbox, CLI & UI wiring (ZERO host registry mutation)
        class _FakeKey:
            def __init__(self, store_dict, path):
                self._store = store_dict
                self._path = path
                store_dict.setdefault(path, {})

            def __enter__(self):
                return self

            def __exit__(self, *args):
                return False

        class _FakeReg:
            HKEY_CURRENT_USER = object()
            REG_SZ = 1

            def __init__(self):
                self.data = {}

            def CreateKey(self, _root, subkey):
                return _FakeKey(self.data, subkey)

            def OpenKey(self, _root, subkey):
                if subkey not in self.data:
                    raise FileNotFoundError(subkey)
                return _FakeKey(self.data, subkey)

            def SetValueEx(self, key, name, _res, _typ, val):
                self.data[key._path][name] = val

            def QueryValueEx(self, key, name):
                vals = self.data.get(key._path, {})
                if name not in vals:
                    raise FileNotFoundError(name)
                return vals[name], self.REG_SZ

            def DeleteKey(self, _root, subkey):
                if subkey not in self.data:
                    raise FileNotFoundError(subkey)
                del self.data[subkey]

        fake_reg = _FakeReg()
        self.assertFalse(shell_integration.is_context_menu_enabled(_reg=fake_reg))
        self.assertTrue(shell_integration.register_context_menu(exe_path=r'C:\Apps\QY.exe', _reg=fake_reg))
        self.assertTrue(shell_integration.is_context_menu_enabled(_reg=fake_reg))
        self.assertTrue(shell_integration.unregister_context_menu(_reg=fake_reg))
        self.assertFalse(shell_integration.is_context_menu_enabled(_reg=fake_reg))

        cleanup_ps = ie.shortcut_cleanup_script(r'C:\Apps\QY')
        self.assertIn('QingYanToolbox', cleanup_ps)

        zip_p = self.root / 'p2_payload.zip'
        with zipfile.ZipFile(zip_p, 'w') as zf:
            zf.writestr('青雁批量工具箱.exe', b'exe')
        wiz = ie.InstallWizard(str(zip_p), {'exe': '青雁批量工具箱.exe', 'version': ie.VERSION})
        try:
            self.assertFalse(wiz.cb_context_menu.isChecked())
        finally:
            wiz.w.close()

        # CLI argument parser & headless pipeline runner
        parsed_pipe = cli.parse_cli_args(['--pipeline', 'demo_pipe', '--input', 'a.txt', '--out', 'out_d'])
        self.assertEqual(parsed_pipe['mode'], 'pipeline')
        self.assertEqual(parsed_pipe['pipeline'], 'demo_pipe')
        self.assertEqual(parsed_pipe['inputs'], ['a.txt'])
        self.assertEqual(parsed_pipe['out_dir'], 'out_d')
        parsed_gui = cli.parse_cli_args([str(scan_pdf)])
        self.assertEqual(parsed_gui['mode'], 'gui')
        self.assertEqual(parsed_gui['paths'], [str(scan_pdf)])

        cli_in_dir = self.root / 'cli_in'
        cli_out_dir = self.root / 'cli_out'
        cli_in_dir.mkdir()
        (cli_in_dir / 'hello.txt').write_text('OLD_TXT_VAL', encoding='utf-8')
        ParamStore().save_pipeline('cli_demo', [{
            'page': '文本工具',
            'op': '查找替换',
            'options': {'op': 'replace', 'op_name': '查找替换', 'find': 'OLD_TXT_VAL', 'replace': 'NEW_TXT_VAL'},
            'ui_state': {'op': '查找替换', 'find': 'OLD_TXT_VAL', 'replace': 'NEW_TXT_VAL'},
        }])
        rc = cli.run_headless_pipeline('cli_demo', [str(cli_in_dir / 'hello.txt')], out_dir=str(cli_out_dir))
        self.assertEqual(rc, 0)
        cli_outs = list(cli_out_dir.glob('*.txt'))
        self.assertTrue(cli_outs)
        self.assertIn('NEW_TXT_VAL', cli_outs[0].read_text(encoding='utf-8'))

        # MainWindow integration: Settings checkbox (mocked), preview drawers, AI followup box & external paths
        with patch('app.shell_integration.is_context_menu_enabled', return_value=False), \
             patch('app.shell_integration.register_context_menu', return_value=True) as mock_reg_cm, \
             patch('app.shell_integration.unregister_context_menu', return_value=True) as mock_unreg_cm:
            win = MainWindow()
            win.show()
            APP.processEvents()
            try:
                sp = win.pages[win.page_index_by_title['全局设置']]
                self.assertFalse(sp.context_menu_cb.isChecked())
                sp.context_menu_cb.setChecked(True)
                APP.processEvents()
                self.assertTrue(mock_reg_cm.called)
                sp.context_menu_cb.setChecked(False)
                APP.processEvents()
                self.assertTrue(mock_unreg_cm.called)

                wp = win.pages[win.page_index_by_title['Word 工具']]
                win.goto_page(win.page_index_by_title['Word 工具'])
                APP.processEvents()
                self.assertFalse(wp.preview_drawer.isVisible())
                wp.preview_drawer_btn.click()
                APP.processEvents()
                self.assertTrue(wp.preview_drawer.isVisible())
                wp.preview_drawer.close_btn.click()
                APP.processEvents()
                self.assertFalse(wp.preview_drawer.isVisible())
                self.assertFalse(wp.preview_drawer_btn.isChecked())

                ap = win.pages[win.page_index_by_title['AI 智能工作台']]
                self.assertTrue(hasattr(ap, 'followup_box'))
                self.assertTrue(hasattr(ap, 'preview_drawer'))
                self.assertEqual(win.handle_external_paths([str(scan_pdf)]), 1)
                APP.processEvents()
                self.assertTrue(win.pages[0].triage_bar.isVisible())

                raw_dingbats = set('✔✘⚠✕▾①②③●○')
                for p in [*Path('app').rglob('*.py'), Path('installer_entry.py')]:
                    for ln, line in enumerate(p.read_text(encoding='utf-8').splitlines(), 1):
                        hit = [ch for ch in line if ch in raw_dingbats or ord(ch) > 0xFFFF]
                        self.assertFalse(hit, f'{p}:{ln} contains disallowed char {hit}')
            finally:
                win.close()

    def test_v56_p3_modular_com_migration_deps(self):
        import types
        import installer_entry as ie
        from app.pages import special_pages as sp
        from engine import advanced_ops as ao
        from engine import convert_ops, ops
        from engine.core import BatchWorker, TaskSpec

        # 1. Modularization facades preserve 100% of exports and compact file sizes
        expected_sp = (
            '_to_int', '_rec_files', '_section_header', 'page_index',
            'HomePage', 'FileDropList', 'MergePage', 'ToolsPage',
            'RecordsPage', 'TrashPage', 'PipelinePage', 'SettingsPage',
            'HelpPage', 'AboutPage', 'OfficeTemplatesPage',
        )
        for name in expected_sp:
            self.assertTrue(hasattr(sp, name), f'special_pages missing {name}')

        expected_ao = (
            '_replace', '_uniq_out', '_bak', '_out', '_drop_bak', '_zip_ok',
            '_word_xml_ops', 'docx_remove_comments', 'docx_remove_links',
            'docx_remove_fields', 'docx_accept_revisions', 'docx_remove_macros',
            'docx_remove_watermark', 'docx_remove_header_footer',
            'docx_set_background', 'docx_extract_images', 'docx_set_content_style',
            'docx_set_page_style', 'docx_meta', 'docx_split_by_paragraphs',
            'xlsx_remove_images', 'xlsx_remove_header_footer', 'xlsx_set_header_footer',
            'xlsx_remove_macros', 'xlsx_convert_format', 'xlsx_split',
            'xlsx_merge_files', 'xlsx_sheet_delete_replace', 'xlsx_sheet_insert',
            'xlsx_extract_images', 'xlsx_meta',
            'pptx_remove_images', 'pptx_remove_notes', 'pptx_extract_notes',
            'pptx_remove_header_footer', 'pptx_remove_macros', 'pptx_set_background',
            '_clone_slide', 'pptx_split', 'pptx_merge_files', 'pptx_extract_slides',
            'pptx_extract_images', 'pptx_compress', 'pptx_meta',
            '_pdf_reader', 'pdf_delete_blank_pages', 'pdf_delete_pages',
            'pdf_extract_images', 'pdf_meta', 'pdf_compress', 'pdf_add_link',
            'pdf_remove_links', 'pdf_crop', 'pdf_resize', 'pdf_grayscale',
            'pdf_remove_header_footer', 'pdf_add_seal',
            '_sniff', '_text_out', '_orig_eol', 'text_delete_replace_lines',
            'text_insert_lines', 'text_md_to_docx', 'text_html_to_docx',
            'text_json_convert', 'text_replace_by_excel',
            'image_erase', 'image_merge_files',
            'files_merge_folders', 'files_delete_folder',
            'files_create_from_excel', 'files_copy_by_excel', 'regexp_builder',
        )
        for name in expected_ao:
            self.assertTrue(callable(getattr(ao, name, None)), f'advanced_ops missing {name}')

        raw_dingbats = set('✔✘⚠✕▾①②③●○')
        for p in [*Path('app/pages/special').glob('*.py'), *Path('engine/ops_modules').glob('*.py')]:
            lines = p.read_text(encoding='utf-8').splitlines()
            self.assertLess(len(lines), 550, f'{p} exceeds 550 lines ({len(lines)})')
            for ln, line in enumerate(lines, 1):
                hit = [ch for ch in line if ch in raw_dingbats or ord(ch) > 0xFFFF]
                self.assertFalse(hit, f'{p}:{ln} contains disallowed char {hit}')

        # 2. ComOfficeSession reuses single COM instance per batch and recovers on error
        state = {'dispatches': [], 'co_init': 0, 'co_uninit': 0, 'fail_once': False}

        class _FakeDoc:
            def __init__(self, app_rec):
                self._rec = app_rec

            def ExportAsFixedFormat(self, out_path, fmt):
                self._rec['exports'] += 1
                Path(out_path).write_bytes(b'%PDF-1.4\n%fake')

            def Close(self, save=False):
                self._rec['closes'] += 1

        class _FakeDocs:
            def __init__(self, app_rec):
                self._rec = app_rec

            def Open(self, path, ReadOnly=True):
                self._rec['opens'] += 1
                if state['fail_once']:
                    state['fail_once'] = False
                    raise RuntimeError('simulated COM busy')
                return _FakeDoc(self._rec)

        class _FakeWordApp:
            def __init__(self, prog):
                self._rec = {'prog': prog, 'opens': 0, 'exports': 0, 'closes': 0, 'quits': 0}
                state['dispatches'].append(self._rec)
                self.Documents = _FakeDocs(self._rec)
                self.Visible = True
                self.DisplayAlerts = 1

            def Quit(self):
                self._rec['quits'] += 1

        fake_client = types.ModuleType('win32com.client')
        fake_client.DispatchEx = lambda prog: _FakeWordApp(prog)
        fake_win32com = types.ModuleType('win32com')
        fake_win32com.client = fake_client
        fake_pythoncom = types.ModuleType('pythoncom')
        fake_pythoncom.CoInitialize = lambda: state.__setitem__('co_init', state['co_init'] + 1)
        fake_pythoncom.CoUninitialize = lambda: state.__setitem__('co_uninit', state['co_uninit'] + 1)

        with patch.dict(sys.modules, {
            'win32com': fake_win32com,
            'win32com.client': fake_client,
            'pythoncom': fake_pythoncom,
        }):
            com_dir = self.root / 'com_docs'
            com_dir.mkdir()
            docs = []
            for i in range(3):
                fp = com_dir / f'd{i}.docx'
                fp.write_bytes(b'docx')
                docs.append(str(fp))

            with convert_ops.ComOfficeSession():
                for i, fp in enumerate(docs):
                    out_pdf = str(com_dir / f'out_{i}.pdf')
                    convert_ops._office_to_pdf(fp, out_pdf)
                self.assertEqual(len(state['dispatches']), 1)
                self.assertEqual(state['dispatches'][0]['opens'], 3)
                self.assertEqual(state['dispatches'][0]['closes'], 3)
                self.assertEqual(state['dispatches'][0]['quits'], 0)
            self.assertEqual(state['dispatches'][0]['quits'], 1)
            self.assertEqual(state['co_uninit'], 1)

            # Error recovery: drop failed COM instance and retry cleanly with a new one
            state['dispatches'].clear()
            state['co_init'] = 0
            state['co_uninit'] = 0
            state['fail_once'] = True
            with convert_ops.ComOfficeSession():
                convert_ops._office_to_pdf(docs[0], str(com_dir / 'rec_0.pdf'))
                convert_ops._office_to_pdf(docs[1], str(com_dir / 'rec_1.pdf'))
            self.assertEqual(len(state['dispatches']), 2)
            self.assertEqual(state['dispatches'][0]['quits'], 1)
            self.assertEqual(state['dispatches'][1]['quits'], 1)

            # BatchWorker integration reuses one COM instance for convert batch
            state['dispatches'].clear()
            out_batch = self.root / 'com_batch_out'
            worker = BatchWorker(
                TaskSpec('convert', '格式转换', docs[:2], {'convert': 'office2pdf', 'out_dir': str(out_batch)}),
                convert_ops.convert_file,
                str(self.root / 'rec'),
            )
            worker.run()
            self.assertEqual(len(state['dispatches']), 1)
            self.assertEqual(state['dispatches'][0]['opens'], 2)
            self.assertEqual(state['dispatches'][0]['quits'], 1)

        # 3. Executable rename + legacy upgrade cleanup assertions
        self.assertEqual(ie.APP_DIR, '青雁批量工具箱')
        self.assertTrue(ie.default_install_dir().endswith(os.path.join('Programs', '青雁批量工具箱')))
        cleanup_ps = ie.shortcut_cleanup_script(r'C:\Apps\QY')
        self.assertIn('青雁批量工具箱.lnk', cleanup_ps)
        self.assertIn('青雁批量工具箱v3.lnk', cleanup_ps)
        uninst_dir = self.root / 'uninst_chk'
        uninst_dir.mkdir()
        ie.write_uninstaller(str(uninst_dir), {'exe': '青雁批量工具箱.exe'})
        ps_txt = (uninst_dir / 'uninstall.ps1').read_text(encoding='utf-8-sig')
        self.assertIn("'青雁批量工具箱', '青雁批量工具箱v3'", ps_txt)

        # 4. detect_encoding works purely via charset_normalizer without chardet
        enc_dir = self.root / 'enc_chk'
        enc_dir.mkdir()
        p_utf8 = enc_dir / 'u8.txt'
        p_utf8.write_text('青雁工具箱 UTF-8 测试内容', encoding='utf-8')
        p_gbk = enc_dir / 'gbk.txt'
        p_gbk.write_bytes('青雁工具箱简体中文编码探测测试'.encode('gb18030'))
        p_big5 = enc_dir / 'big5.txt'
        p_big5.write_bytes(('繁體中文編碼測試檔案內容，請正確識別為正體中文編碼格式。' * 4).encode('big5'))
        with patch.dict(sys.modules, {'chardet': None}):
            self.assertEqual(ops.detect_encoding(str(p_utf8)), 'utf-8')
            self.assertEqual(ops.detect_encoding(str(p_gbk)), 'gb18030')
            big5_enc = ops.detect_encoding(str(p_big5))
            self.assertTrue(big5_enc)
            p_big5.read_bytes().decode(big5_enc)

    def test_v57_hardening_perf_modular(self):
        import glob
        import logging
        import logging.handlers
        import stat
        import subprocess
        import threading
        import xml.etree.ElementTree as ET
        import zipfile
        from PySide6.QtCore import qInstallMessageHandler
        from pypdf import PdfWriter

        import app.main as app_main
        import installer_entry as ie
        from app import shell_integration
        from app.pages import base as page_base, feature_pages, features as feat_pkg
        from app.preview_drawer import FilePreviewDrawer
        from engine import convert_modules, convert_ops, office_ops, print_ops, safety
        from engine.core import BatchWorker, FileResult, TaskSpec

        # 1. Zip Slip & symlink pre-validation in safety + ops.process_zip
        uz_dir = self.root / 'zip_sec'
        uz_dir.mkdir()
        evil_zip = uz_dir / 'evil.zip'
        with zipfile.ZipFile(evil_zip, 'w') as zf:
            zf.writestr('ok.txt', 'hello')
            zf.writestr('../evil.txt', 'pwn')
        evil_out = uz_dir / 'out_evil'
        r_evil = ops.process_zip(str(evil_zip), {'out_dir': str(evil_out)})
        self.assertEqual(r_evil.status, 'fail')
        self.assertFalse((self.root / 'evil.txt').exists())
        self.assertFalse((evil_out / 'ok.txt').exists())

        sym_zip = uz_dir / 'sym.zip'
        with zipfile.ZipFile(sym_zip, 'w') as zf:
            zf.writestr('good.txt', 'data')
            zi = zipfile.ZipInfo('link.txt')
            zi.external_attr = (stat.S_IFLNK | 0o777) << 16
            self.assertTrue(safety.is_zip_symlink(zi))
            zf.writestr(zi, '../target.txt')
        sym_out = uz_dir / 'out_sym'
        r_sym = ops.process_zip(str(sym_zip), {'out_dir': str(sym_out)})
        self.assertEqual(r_sym.status, 'fail')
        self.assertFalse((sym_out / 'good.txt').exists())
        for bad_member in ('../escape', '/abs/path.txt', 'C:/drive/x.txt'):
            with self.assertRaises(ValueError):
                safety.safe_extract_member_path(str(uz_dir), bad_member)

        # 2. Atomic PDF write preserves original on error + in-place encrypt/decrypt closes handle
        pdf_dir = self.root / 'atomic_pdf'
        pdf_dir.mkdir()
        in_pdf = pdf_dir / 'sample.pdf'
        w_init = PdfWriter()
        w_init.add_blank_page(width=200, height=200)
        with open(in_pdf, 'wb') as fh:
            w_init.write(fh)
        orig_bytes = in_pdf.read_bytes()

        class _BoomWriter:
            def write(self, fh):
                fh.write(b'%PDF-broken')
                raise RuntimeError('simulated write failure')

        reader = safety.open_pdf_reader(str(in_pdf))
        with self.assertRaises(RuntimeError):
            safety.atomic_write_pdf(_BoomWriter(), str(in_pdf), reader=reader)
        self.assertEqual(in_pdf.read_bytes(), orig_bytes)
        self.assertFalse(any(p.name.startswith('.qingyan_') for p in pdf_dir.iterdir()))

        r_enc = office_ops.pdf_ops(str(in_pdf), {'pdf_op': 'encrypt', 'password': 'pw'})
        self.assertEqual(r_enc.status, 'ok', r_enc.detail)
        r_dec = office_ops.pdf_ops(str(in_pdf), {'pdf_op': 'decrypt', 'password': 'pw'})
        self.assertEqual(r_dec.status, 'ok', r_dec.detail)

        # 3. XXE-safe XML parsing
        xxe_payload = b'<!DOCTYPE foo [<!ENTITY xxe SYSTEM "file:///C:/nonexistent">]><root>&xxe;</root>'
        with self.assertRaises((ValueError, ET.ParseError)):
            safety.safe_xml_fromstring(xxe_payload)
        self.assertEqual(safety.safe_xml_fromstring(b'<root><item>ok</item></root>').findtext('item'), 'ok')

        # 4. AI Base URL allowlist
        self.assertEqual(
            ai_ops._validate_ai_base_url('https://api.example.com/v1/'),
            'https://api.example.com/v1',
        )
        for bad_url in ('', 'file:///etc/passwd', 'ftp://example.com/v1', 'http:///no-host'):
            with self.assertRaises(ValueError):
                ai_ops._validate_ai_base_url(bad_url)
        with self.assertRaises(ValueError):
            ai_ops.chat_completion({'base_url': 'file:///tmp/x', 'model': 'm'}, [{'role': 'user', 'content': 'hi'}])

        # 5. Concurrent unique_output_path deduplication
        uniq_dir = self.root / 'uniq_conc'
        uniq_dir.mkdir()
        target_dup = uniq_dir / 'dup.txt'
        target_dup.write_text('seed', encoding='utf-8')
        barrier = threading.Barrier(16)
        uniq_results = []
        uniq_lock = threading.Lock()

        def _worker():
            barrier.wait()
            out_p = safety.unique_output_path(str(target_dup))
            with uniq_lock:
                uniq_results.append(out_p)

        threads = [threading.Thread(target=_worker) for _ in range(16)]
        for t in threads:
            t.start()
        for t in threads:
            t.join(timeout=10)
        self.assertEqual(len(uniq_results), 16)
        self.assertEqual(len(set(uniq_results)), 16)

        # 6. Bounded read_text_head + FilePreviewDrawer guards
        prev_dir = self.root / 'preview_guard'
        prev_dir.mkdir()
        big_txt = prev_dir / 'large.txt'
        big_txt.write_text('青雁预览测' * 110000, encoding='utf-8')
        head, trunc = ops.read_text_head(str(big_txt), max_bytes=4096, max_chars=500)
        self.assertTrue(trunc)
        self.assertLessEqual(len(head), 500)

        drawer = FilePreviewDrawer()
        try:
            self.assertEqual(drawer.preview_file(str(big_txt)), 'text')
            self.assertIn('...(文件较大，仅展示前 12000 字)', drawer.text_edit.toPlainText())

            big_png = prev_dir / 'huge.png'
            Image.new('RGB', (4, 4), (10, 20, 30)).save(big_png)
            orig_getsize = os.path.getsize

            def _fake_getsize(p):
                if os.path.abspath(p) == os.path.abspath(big_png):
                    return 45 * 1024 * 1024
                return orig_getsize(p)

            with patch('os.path.getsize', side_effect=_fake_getsize):
                self.assertEqual(drawer.preview_file(str(big_png)), 'unsupported')
            self.assertIn('40 MB', drawer.empty_lbl.text())
        finally:
            drawer.deleteLater()

        # 7. print_ops._office_to_pdf delegation + BatchWorker print COM session reuse
        p_work = self.root / 'print_del'
        p_work.mkdir()
        seen_calls = []

        def _fake_office_to_pdf(src, dst):
            seen_calls.append((src, dst))
            Path(dst).write_bytes(b'%PDF-1.4\n')

        with patch.object(convert_ops, '_office_to_pdf', side_effect=_fake_office_to_pdf):
            out_conv = print_ops._office_to_pdf(str(p_work / 'a.docx'), str(p_work))
        self.assertEqual(len(seen_calls), 1)
        self.assertTrue(out_conv.endswith('conv.pdf'))

        p1, p2 = p_work / 'p1.txt', p_work / 'p2.txt'
        p1.write_text('one', encoding='utf-8')
        p2.write_text('two', encoding='utf-8')
        sessions = []

        def _stub_print(path, _opt):
            sessions.append(convert_ops.active_com_session())
            return FileResult(path, 'ok', 'printed', path)

        worker = BatchWorker(
            TaskSpec('print', '批量打印', [str(p1), str(p2)], {}),
            _stub_print,
            str(self.root / 'print_rec'),
        )
        worker.run()
        self.assertEqual(len(sessions), 2)
        if sys.platform == 'win32':
            self.assertIsNotNone(sessions[0])
            self.assertIs(sessions[0], sessions[1])
        self.assertIsNone(convert_ops.active_com_session())

        # 8. Idempotent RotatingFileHandler in app.main._setup_logging
        root_log = logging.getLogger('qingyan')
        orig_handlers = list(root_log.handlers)
        orig_level = root_log.level
        try:
            with patch.dict(os.environ, APPDATA=str(self.root / 'log_a')):
                p_a = app_main._setup_logging()
                app_main._setup_logging()
            qy_hs = [h for h in root_log.handlers if getattr(h, '_qy_file_handler', False)]
            self.assertEqual(len(qy_hs), 1)
            self.assertIsInstance(qy_hs[0], logging.handlers.RotatingFileHandler)
            self.assertEqual(qy_hs[0].maxBytes, 2 * 1024 * 1024)
            self.assertEqual(qy_hs[0].backupCount, 3)
            self.assertEqual(os.path.normcase(os.path.abspath(qy_hs[0].baseFilename)), os.path.normcase(os.path.abspath(p_a)))

            first_handler = qy_hs[0]
            with patch.dict(os.environ, APPDATA=str(self.root / 'log_b')):
                p_b = app_main._setup_logging()
            qy_hs2 = [h for h in root_log.handlers if getattr(h, '_qy_file_handler', False)]
            self.assertEqual(len(qy_hs2), 1)
            self.assertIsNot(qy_hs2[0], first_handler)
            self.assertEqual(os.path.normcase(os.path.abspath(qy_hs2[0].baseFilename)), os.path.normcase(os.path.abspath(p_b)))
        finally:
            for h in list(root_log.handlers):
                if h not in orig_handlers and getattr(h, '_qy_file_handler', False):
                    root_log.removeHandler(h)
                    try:
                        h.close()
                    except Exception:
                        pass
            root_log.handlers[:] = orig_handlers
            root_log.setLevel(orig_level)
            qInstallMessageHandler(None)

        # 9. CLI info commands (--help / --version / --list-pipelines)
        proj_root = Path(__file__).resolve().parent
        cli_env = os.environ.copy()
        cli_env.update(
            APPDATA=str(self.root / 'cli_app'),
            LOCALAPPDATA=str(self.root / 'cli_local'),
            PYTHONUTF8='1',
            PYTHONDONTWRITEBYTECODE='1',
        )
        r_help = subprocess.run(
            [sys.executable, '-B', 'main.py', '--help'],
            cwd=str(proj_root), env=cli_env, capture_output=True, text=True, encoding='utf-8', timeout=20,
        )
        self.assertEqual(r_help.returncode, 0, r_help.stderr)
        self.assertIn('--pipeline', r_help.stdout)
        self.assertIn('--list-pipelines', r_help.stdout)

        r_ver = subprocess.run(
            [sys.executable, '-B', 'main.py', '--version'],
            cwd=str(proj_root), env=cli_env, capture_output=True, text=True, encoding='utf-8', timeout=20,
        )
        self.assertEqual(r_ver.returncode, 0, r_ver.stderr)
        self.assertIn(app_main.APP_VERSION, r_ver.stdout)

        r_lp = subprocess.run(
            [sys.executable, '-B', 'main.py', '--list-pipelines'],
            cwd=str(proj_root), env=cli_env, capture_output=True, text=True, encoding='utf-8', timeout=20,
        )
        self.assertEqual(r_lp.returncode, 0, r_lp.stderr)

        # 10. Shell parity + modular facades + zero dingbat/emoji + sandbox convert_ops import
        self.assertEqual(shell_integration.MENU_LABEL, ie._CONTEXT_MENU_LABEL)
        self.assertEqual(shell_integration.ALL_KEYS, ie._CONTEXT_MENU_KEYS)

        self.assertIs(feature_pages._combo, page_base.make_combo)
        for cls_name in feat_pkg.__all__:
            self.assertIs(getattr(feature_pages, cls_name), getattr(feat_pkg, cls_name))

        for sym in ('CONVERTERS', 'convert_file', 'supported_exts', 'ComOfficeSession',
                    '_office_to_pdf', '_NoOfficeError', '_runs_md', 'IMG_EXTS', 'OFFICE_EXTS'):
            self.assertIs(getattr(convert_ops, sym), getattr(convert_modules, sym))

        forbidden_dingbats = set('✔✘⚠✕▾①②③●○')
        for fpath in glob.glob(str(proj_root / 'app' / 'pages' / 'features' / '*.py')):
            txt = Path(fpath).read_text(encoding='utf-8')
            bad_chars = [ch for ch in txt if ch in forbidden_dingbats or ord(ch) > 0xFFFF]
            self.assertFalse(bad_chars, f'Forbidden symbol/emoji in {fpath}: {bad_chars[:5]}')

        sb_out = self.root / 'v57_sb_out'
        sb_res = ai_sandbox.run_sandbox_script(
            "import engine.convert_ops\nsave_text('sb_check.txt', 'yes' if 'pdf2word' in engine.convert_ops.CONVERTERS else 'no')\n",
            [],
            str(sb_out),
        )
        self.assertTrue(sb_res['ok'], sb_res.get('error'))
        self.assertEqual(Path(sb_res['created_files'][0]).read_text(encoding='utf-8'), 'yes')

    def test_v571_zero_startup_flash_and_foreground(self):
        from PySide6.QtCore import QEvent, QObject
        from PySide6.QtWidgets import QWidget

        import app.main as app_main

        shown_during_init = []

        class _ShowTracer(QObject):
            def eventFilter(self, obj, ev):
                if ev.type() == QEvent.Show and isinstance(obj, QWidget) and obj.isWindow():
                    shown_during_init.append((type(obj).__name__, obj.objectName()))
                return False

        before_ids = {id(w) for w in APP.topLevelWidgets()}
        tracer = _ShowTracer()
        APP.installEventFilter(tracer)
        win = None
        try:
            win = MainWindow()
        finally:
            APP.removeEventFilter(tracer)

        try:
            self.assertEqual(shown_during_init, [], f'Unexpected top-level Show events during init: {shown_during_init}')
            orphans = [
                (type(w).__name__, w.objectName())
                for w in APP.topLevelWidgets()
                if id(w) not in before_ids and w is not win and type(w).__name__ not in ('QMenu', 'QFrame')
            ]
            self.assertEqual(orphans, [], f'Unexpected unparented top-level widgets: {orphans}')
            forbidden_names = {'toolCategory', 'HomePage__recent_hint', 'SettingsPage_accent_combo'}
            leaked = [
                w.objectName() for w in APP.topLevelWidgets()
                if w.objectName() in forbidden_names or w.objectName().endswith('_fail_only_cb')
            ]
            self.assertEqual(leaked, [], f'Fixed orphan controls leaked to top-level: {leaked}')
        finally:
            if win is not None:
                win.close()
                win.deleteLater()

        ParamStore().save_ui({'pos': [0, -8], 'size': [1920, 1017], 'maximized': True})
        win_max = MainWindow()
        try:
            self.assertTrue(win_max._start_maximized)
            self.assertGreaterEqual(win_max.y(), 0)
        finally:
            win_max.close()
            win_max.deleteLater()

        ParamStore().save_ui({'pos': [99999, 99999], 'size': [1380, 900], 'maximized': False})
        win_clamp = MainWindow()
        try:
            self.assertFalse(win_clamp._start_maximized)
            self.assertLess(win_clamp.x(), 99999)
            self.assertLess(win_clamp.y(), 99999)
        finally:
            win_clamp.close()
            win_clamp.deleteLater()

        self.assertFalse(app_main._focus_existing_instance())

    def test_v58_print_styles_and_nup(self):
        from PIL import Image
        from app.pages.print_page import PrintPage
        from engine import print_ops

        # 1. Option normalization & backward compatibility
        d_def = print_ops.normalize_print_options({})
        self.assertEqual(d_def['orientation'], 'portrait')
        self.assertEqual(d_def['paper_size'], 'default')
        self.assertEqual(d_def['pages_per_sheet'], 1)
        self.assertEqual(d_def['combine_mode'], 'per_file')
        self.assertEqual(d_def['scale_mode'], 'fit')
        self.assertEqual(d_def['margin_mm'], 10.0)
        self.assertEqual(d_def['text_font_size'], 11)
        self.assertEqual(print_ops.normalize_print_options({'fit_page': False})['scale_mode'], 'actual')

        # 2. Page range & odd/even parity parsing
        self.assertEqual(print_ops.parse_page_range('1, 3-5', 6, 'all'), [0, 2, 3, 4])
        self.assertEqual(print_ops.parse_page_range('1-6', 6, 'odd'), [0, 2, 4])
        self.assertEqual(print_ops.parse_page_range('1-6', 6, 'even'), [1, 3, 5])
        self.assertEqual(print_ops.parse_page_range('-2，5-', 6, 'all'), [0, 1, 4, 5])
        for bad in ('5-2', 'abc', '0', '1-2-3'):
            with self.assertRaises(ValueError):
                print_ops.parse_page_range(bad, 10, 'all')

        # 3. Orientation & grid resolution (including 'auto')
        self.assertEqual(print_ops.resolve_orientation_and_grid(4, 'landscape'), ('landscape', 2, 2))
        self.assertEqual(print_ops.resolve_orientation_and_grid(6, 'portrait'), ('portrait', 2, 3))
        self.assertEqual(print_ops.resolve_orientation_and_grid(6, 'landscape'), ('landscape', 3, 2))
        self.assertEqual(print_ops.resolve_orientation_and_grid(2, 'auto', [(600, 900)]), ('landscape', 2, 1))
        self.assertEqual(print_ops.resolve_orientation_and_grid(1, 'auto', [(1200, 600)]), ('landscape', 1, 1))

        # 4. N-up composition (sheet count, grayscale, border, label, fit vs fill, text bitmap)
        imgs = [
            (Image.new('RGB', (300, 200), (220, 40, 40)), '发票A.png'),
            (Image.new('RGB', (300, 200), (40, 180, 70)), '发票B.png'),
            (Image.new('RGB', (300, 200), (40, 90, 220)), '发票C.png'),
            (Image.new('RGB', (300, 200), (220, 180, 30)), '发票D.png'),
            (Image.new('RGB', (300, 200), (140, 40, 200)), '发票E.png'),
        ]
        sheets = print_ops.compose_nup_sheets(
            imgs, 1200, 850, 150, cols=2, rows=2,
            margin_mm=8.0, scale_mode='fit', color_mode='grayscale',
            draw_border=True, print_label=True,
        )
        self.assertEqual(len(sheets), 2)
        self.assertEqual(sheets[0].size, (1200, 850))
        px = sheets[0].getpixel((300, 210))
        self.assertLessEqual(max(abs(px[0] - px[1]), abs(px[1] - px[2])), 4)

        t_imgs = print_ops._render_text_to_images('第一行中文\n' + '超长一行内容' * 40, 800, 1000, 150, 10.0, 12)
        self.assertGreaterEqual(len(t_imgs), 1)
        self.assertEqual(t_imgs[0].size, (800, 1000))

        # 5. PrintPage UI controls, preview repaint, presets/reset & cleanliness
        win = MainWindow()
        try:
            pp = next(p for p in win.pages if isinstance(p, PrintPage))
            for key in ('printer', 'orientation', 'paper_size', 'pages_per_sheet',
                        'combine_mode', 'draw_border', 'print_label', 'duplex',
                        'color_mode', 'scale_mode', 'margin_mode', 'page_range',
                        'page_parity', 'copies', 'collate', 'text_font_size', 'pdf_out_dir'):
                self.assertIn(key, pp._widgets)

            pp._widgets['orientation'].setCurrentText('横向（横版）')
            pp._widgets['paper_size'].setCurrentText('A3 (297×420mm)')
            pp._widgets['pages_per_sheet'].setCurrentText('6 合 1（2×3 网格）')
            pp._widgets['combine_mode'].setCurrentText('多文件合并拼版（不同文件排进同一张纸）')
            pp._widgets['draw_border'].setChecked(True)
            pp._widgets['print_label'].setChecked(True)
            pp._widgets['duplex'].setCurrentText('双面（长边翻页 · 书籍式）')
            pp._widgets['color_mode'].setCurrentText('黑白 / 灰度（省彩墨）')
            pp._widgets['scale_mode'].setCurrentText('铺满填充（居中裁切无白边）')
            pp._widgets['margin_mode'].setCurrentText('窄边距 (5mm)')
            pp._widgets['page_range'].setText('1-4')
            pp._widgets['page_parity'].setCurrentText('仅奇数页')
            pp._widgets['copies'].setValue(2)
            pp._widgets['collate'].setChecked(False)
            pp._widgets['text_font_size'].setValue(14)

            opts = pp.collect_options()
            self.assertEqual(opts['orientation'], 'landscape')
            self.assertEqual(opts['paper_size'], 'A3')
            self.assertEqual(opts['pages_per_sheet'], 6)
            self.assertEqual(opts['combine_mode'], 'across_files')
            self.assertTrue(opts['draw_border'])
            self.assertTrue(opts['print_label'])
            self.assertEqual(opts['duplex'], 'long_edge')
            self.assertEqual(opts['color_mode'], 'grayscale')
            self.assertEqual(opts['scale_mode'], 'fill')
            self.assertEqual(opts['margin_mm'], 5.0)
            self.assertEqual(opts['page_range'], '1-4')
            self.assertEqual(opts['page_parity'], 'odd')
            self.assertEqual(opts['copies'], 2)
            self.assertFalse(opts['collate'])
            self.assertEqual(opts['text_font_size'], 14)

            self.assertIn('6 合 1', pp._layout_preview.title_lbl.text())
            self.assertIn('横向', pp._layout_preview.title_lbl.text())
            self.assertIn('A3', pp._layout_preview.title_lbl.text())
            self.assertFalse(pp._layout_preview.grab().isNull())

            prows = pp.build_preview(['a.png', 'b.pdf'], opts)
            self.assertGreaterEqual(len(prows), 3)
            self.assertIn('跨文件', prows[1][1])

            pp._reset_params()
            self.assertEqual(pp._widgets['copies'].value(), 1)
            self.assertTrue(pp._widgets['collate'].isChecked())
            self.assertEqual(pp._widgets['text_font_size'].value(), 11)
        finally:
            win.close()
            win.deleteLater()

        src_txt = (Path(__file__).resolve().parent / 'app' / 'pages' / 'print_page.py').read_text(encoding='utf-8')
        forbidden = set('✔✘⚠✕▾①②③●○')
        bad_chars = [ch for ch in src_txt if ch in forbidden or ord(ch) > 0xFFFF]
        self.assertEqual(bad_chars, [], f'Unexpected dingbat/emoji in print_page.py: {bad_chars[:5]}')

    def test_v581_high_dpi_print_sharpness(self):
        import pymupdf
        from reportlab.pdfgen import canvas
        from app.pages.print_page import PrintPage
        from engine import print_ops

        # 1. print_dpi & smart auto margin options
        d_def = print_ops.normalize_print_options({})
        self.assertEqual(d_def['print_dpi'], 300)
        self.assertTrue(d_def['margin_auto'])
        self.assertEqual(print_ops._effective_margin_mm(d_def, 'pdf', is_nup=False), 0.0)
        self.assertEqual(print_ops._effective_margin_mm(d_def, 'office', is_nup=False), 0.0)
        self.assertEqual(print_ops._effective_margin_mm(d_def, 'image', is_nup=False), 10.0)
        self.assertEqual(print_ops._effective_margin_mm(d_def, 'pdf', is_nup=True), 6.0)

        d_exp = print_ops.normalize_print_options({'margin_mm': 5.0, 'print_dpi': 600})
        self.assertFalse(d_exp['margin_auto'])
        self.assertEqual(d_exp['print_dpi'], 600)
        self.assertEqual(print_ops._effective_margin_mm(d_exp, 'pdf', is_nup=False), 5.0)
        self.assertEqual(print_ops._effective_margin_mm(d_exp, 'pdf', is_nup=True), 5.0)

        # 2. Adaptive N-up source DPI scaling
        self.assertEqual(print_ops._source_render_dpi(d_def, 1, 1), 300)
        self.assertGreaterEqual(print_ops._source_render_dpi(d_def, 2, 2), 200)
        self.assertGreaterEqual(print_ops._source_render_dpi(d_exp, 2, 2), 400)
        self.assertGreaterEqual(print_ops._source_render_dpi(d_exp, 3, 3), 260)

        # 3. Selective high-DPI & grayscale _pdf_to_images
        pdf_p = self.root / 'hd.pdf'
        c = canvas.Canvas(str(pdf_p))
        for idx in range(3):
            c.setFillColorRGB(0.85, 0.1, 0.1)
            c.setFont('Helvetica', 16)
            c.drawString(80, 700, f'Page-{idx + 1}')
            c.showPage()
        c.save()

        imgs = print_ops._pdf_to_images(str(pdf_p), dpi=300, grayscale=True, page_indices=[1])
        self.assertEqual(len(imgs), 1)
        self.assertGreaterEqual(imgs[0].width, 2400)
        self.assertEqual(imgs[0].mode, 'L')

        # 4. PrintPage print_dpi & auto-margin UI wiring + reset + cleanliness
        win = MainWindow()
        try:
            pp = next(p for p in win.pages if isinstance(p, PrintPage))
            self.assertIn('print_dpi', pp._widgets)
            opts_default = pp.collect_options()
            self.assertEqual(opts_default['print_dpi'], 300)
            self.assertEqual(opts_default['margin_mm'], 'auto')
            self.assertIn('300 DPI', pp._layout_preview.detail_lbl.text())
            self.assertIn('自动边距', pp._layout_preview.detail_lbl.text())

            pp._widgets['print_dpi'].setCurrentText('超清 600 DPI（矢量级锐利，适合发票/小字）')
            pp._widgets['margin_mode'].setCurrentText('窄边距 (5mm)')
            opts_hd = pp.collect_options()
            self.assertEqual(opts_hd['print_dpi'], 600)
            self.assertEqual(opts_hd['margin_mm'], 5.0)
            self.assertIn('600 DPI', pp._layout_preview.detail_lbl.text())

            pp._reset_params()
            self.assertEqual(pp.collect_options()['print_dpi'], 300)
            self.assertEqual(pp.collect_options()['margin_mm'], 'auto')
        finally:
            win.close()
            win.deleteLater()

        src_txt = (Path(__file__).resolve().parent / 'app' / 'pages' / 'print_page.py').read_text(encoding='utf-8')
        forbidden = set('✔✘⚠✕▾①②③●○')
        bad_chars = [ch for ch in src_txt if ch in forbidden or ord(ch) > 0xFFFF]
        self.assertEqual(bad_chars, [], f'Unexpected dingbat/emoji in print_page.py: {bad_chars[:5]}')

    def test_v59_print_content_preview_reorder_and_scrollbars(self):
        import time
        import pymupdf
        from reportlab.pdfgen import canvas
        from PySide6.QtCore import QEventLoop, QPoint, QPointF, QTimer, Qt
        from PySide6.QtGui import QWheelEvent
        from PySide6.QtWidgets import QScrollArea, QSpinBox, QVBoxLayout, QWidget
        from app.design import stylesheet
        from app.pages.base import install_scroll_wheel_guard, make_combo
        from app.pages.print_page import PrintPage
        from app.print_preview_dialog import PrintPreviewDialog
        from app.theme import Theme
        from engine import print_ops

        # 1. Sample inputs: asymmetric split-color landscape image, portrait image, text, 3-page PDF
        img1 = self.root / '01_asym.png'
        im1 = Image.new('RGB', (240, 120), (220, 40, 40))
        im1.paste(Image.new('RGB', (240, 60), (40, 90, 220)), (0, 60))
        im1.save(img1, 'PNG')

        img2 = self.root / '02_tall.png'
        Image.new('RGB', (140, 260), (30, 170, 80)).save(img2, 'PNG')

        note = self.root / '03_note.txt'
        note.write_text('青雁所见即所得打印预览\n第二行测试内容\n', encoding='utf-8')

        pdf_p = self.root / '04_doc.pdf'
        c = canvas.Canvas(str(pdf_p))
        for idx in range(3):
            c.setFont('Helvetica', 20)
            c.drawString(80, 700, f'PreviewDoc Page {idx + 1}')
            c.showPage()
        c.save()

        # 2. Engine render_print_preview: across_files order, N-up, grayscale, rotation, truncation
        prev_res = print_ops.render_print_preview(
            [str(img1), str(note), str(pdf_p)],
            {
                'combine_mode': 'across_files',
                'pages_per_sheet': 4,
                'orientation': 'landscape',
                'paper_size': 'A4',
                'color_mode': 'grayscale',
                'draw_border': True,
                'print_label': True,
                'file_rotations': {str(img1): 90},
            },
            preview_dpi=120,
            max_sheets=12,
        )
        self.assertFalse(prev_res['cancelled'])
        self.assertEqual(prev_res['total_logical_pages'], 5)
        self.assertEqual(prev_res['total_sheets'], 2)
        self.assertEqual(len(prev_res['sheets']), 2)
        self.assertFalse(prev_res['truncated'])
        self.assertGreater(prev_res['sheets'][0].width, prev_res['sheets'][0].height)
        self.assertEqual(prev_res['sheet_meta'][0]['sources'], ['01_asym.png', '03_note.txt', '04_doc.pdf'])
        # Confirm grayscale output
        px = prev_res['sheets'][0].getpixel((120, 100))
        self.assertLessEqual(max(abs(px[0] - px[1]), abs(px[1] - px[2])), 4)

        # Reordering puts 04_doc.pdf pages first on sheet 1
        prev_rev = print_ops.render_print_preview(
            [str(pdf_p), str(note), str(img1)],
            {'combine_mode': 'across_files', 'pages_per_sheet': 4, 'orientation': 'landscape'},
            preview_dpi=100,
        )
        self.assertEqual(prev_rev['sheet_meta'][0]['sources'], ['04_doc.pdf', '03_note.txt'])

        # Rotation changes cell content orientation (0 vs 90 CW on top-red/bottom-blue img1)
        prev_r0 = print_ops.render_print_preview([str(img1)], {'orientation': 'portrait', 'pages_per_sheet': 1}, preview_dpi=100)
        prev_r90 = print_ops.render_print_preview(
            [str(img1)], {'orientation': 'portrait', 'pages_per_sheet': 1, 'file_rotations': {str(img1): 90}}, preview_dpi=100,
        )
        s0, s90 = prev_r0['sheets'][0], prev_r90['sheets'][0]
        # Rotated 90° CW: top-red -> right half, bottom-blue -> left half
        left_rgb = s90.getpixel((round(s90.width * 0.30), round(s90.height * 0.50)))
        right_rgb = s90.getpixel((round(s90.width * 0.70), round(s90.height * 0.50)))
        self.assertGreater(left_rgb[2], left_rgb[0] + 60)
        self.assertGreater(right_rgb[0], right_rgb[2] + 60)
        top_rgb = s0.getpixel((round(s0.width * 0.50), round(s0.height * 0.42)))
        bot_rgb = s0.getpixel((round(s0.width * 0.50), round(s0.height * 0.58)))
        self.assertGreater(top_rgb[0], top_rgb[2] + 60)
        self.assertGreater(bot_rgb[2], bot_rgb[0] + 60)

        # Truncation in per_file mode preserves accurate total_sheets count
        prev_trunc = print_ops.render_print_preview(
            [str(pdf_p), str(img2)],
            {'combine_mode': 'per_file', 'pages_per_sheet': 1},
            preview_dpi=96,
            max_sheets=1,
        )
        self.assertTrue(prev_trunc['truncated'])
        self.assertEqual(prev_trunc['total_sheets'], 4)
        self.assertEqual(len(prev_trunc['sheets']), 1)

        with self.assertRaises(ValueError):
            print_ops.render_print_preview([str(img1)], {'page_range': '9-3'})

        # 3. Direct merged PDF export
        exported_pdf = self.root / 'preview_merged.pdf'
        exp_res = print_ops.export_print_sheets_to_pdf(
            [str(img1), str(img2), str(note)],
            {
                'combine_mode': 'across_files',
                'pages_per_sheet': 2,
                'orientation': 'landscape',
                'paper_size': 'A4',
                'file_rotations': {str(img1): 90},
            },
            str(exported_pdf),
            export_dpi=150,
        )
        self.assertEqual(exp_res.status, 'ok', exp_res.detail)
        self.assertTrue(exported_pdf.is_file())
        with pymupdf.open(str(exported_pdf)) as out_doc:
            self.assertEqual(len(out_doc), 2)
            self.assertGreater(out_doc[0].rect.width, out_doc[0].rect.height)
            self.assertGreaterEqual(len(out_doc[0].get_images(full=True)), 1)

        # 4. GUI PrintPreviewDialog live sync: reorder, rotate, style update, remove & teardown
        def wait_preview(dlg_obj, timeout=15.0):
            deadline = time.monotonic() + timeout
            while dlg_obj._debounce.isActive() or dlg_obj._pending_render or (
                dlg_obj._worker is not None and dlg_obj._worker.isRunning()
            ):
                if time.monotonic() > deadline:
                    raise TimeoutError('Print preview render timed out')
                loop = QEventLoop()
                QTimer.singleShot(15, loop.quit)
                loop.exec()
                APP.processEvents()
            APP.processEvents()

        win = MainWindow()
        try:
            pp = next(p for p in win.pages if isinstance(p, PrintPage))
            self.assertEqual(pp.preview_btn.text(), '内容预览与调序')
            self.assertEqual(pp._layout_preview.open_preview_btn.text(), '内容预览与调序')
            pp.file_edit.setText('||'.join([str(img1), str(img2), str(pdf_p)]))

            dlg = PrintPreviewDialog(pp, pp.current_files(), parent=pp)
            try:
                wait_preview(dlg)
                self.assertEqual(dlg.queue_list.count(), 3)
                self.assertGreaterEqual(len(dlg._sheets_pix), 1)
                self.assertEqual(dlg._total_sheets, 5)  # per_file: 1 + 1 + 3

                # Move row 0 down + rotate it
                dlg.queue_list.setCurrentRow(0)
                dlg._move_down()
                wait_preview(dlg)
                self.assertEqual(pp.current_files(), [str(img2), str(img1), str(pdf_p)])

                dlg._rotate_selected()
                wait_preview(dlg)
                self.assertIn('[旋转90°]', dlg.queue_list.item(1).text())
                self.assertEqual(print_ops._get_file_rotation(str(img1), pp.collect_options()), 90)

                # Switch to combined 4-up landscape and check live sync back to PrintPage
                dlg._style_widgets['combine_mode'].setCurrentText('多文件合并拼版（不同文件排进同一张纸）')
                dlg._style_widgets['pages_per_sheet'].setCurrentText('4 合 1（2×2 网格）')
                dlg._style_widgets['orientation'].setCurrentText('横向（横版）')
                wait_preview(dlg)
                self.assertEqual(dlg._total_sheets, 2)
                opts_synced = pp.collect_options()
                self.assertEqual(opts_synced['combine_mode'], 'across_files')
                self.assertEqual(opts_synced['pages_per_sheet'], 4)
                self.assertEqual(opts_synced['orientation'], 'landscape')

                # Remove the 3-page PDF -> remaining 2 images -> 1 merged sheet
                dlg.queue_list.setCurrentRow(2)
                dlg._remove_selected()
                wait_preview(dlg)
                self.assertEqual(dlg.queue_list.count(), 2)
                self.assertEqual(dlg._total_sheets, 1)
                self.assertEqual(len(pp.current_files()), 2)
            finally:
                cache_dir = dlg._office_cache_dir
                dlg.reject()
                APP.processEvents()
                self.assertFalse(Path(cache_dir).exists())
        finally:
            win.close()
            win.deleteLater()

        # 5. Global ergonomic scrollbars + wheel pass-through
        for mode in ('light', 'dark'):
            qss = stylesheet(Theme(mode))
            self.assertIn('width:14px;', qss)
            self.assertIn('height:14px;', qss)
            self.assertIn('min-height:44px;', qss)
            self.assertIn('min-width:44px;', qss)

        cb = make_combo(['第一项', '第二项', '第三项'])
        cb.resize(160, 32)
        wev = QWheelEvent(
            QPointF(20, 16), QPointF(20, 16),
            QPoint(0, -120), QPoint(0, -120),
            Qt.NoButton, Qt.NoModifier, Qt.NoScrollPhase, False,
        )
        APP.sendEvent(cb, wev)
        self.assertEqual(cb.currentIndex(), 0)
        self.assertFalse(wev.isAccepted())

        sa = QScrollArea()
        sa.resize(300, 160)
        inner = QWidget(sa)
        iv = QVBoxLayout(inner)
        sp = QSpinBox(inner)
        sp.setRange(1, 50)
        sp.setValue(10)
        install_scroll_wheel_guard(sp)
        iv.addWidget(sp)
        iv.addSpacing(500)
        sa.setWidget(inner)
        sa.setWidgetResizable(True)
        sa.show()
        APP.processEvents()
        wev2 = QWheelEvent(
            QPointF(20, 16), QPointF(20, 16),
            QPoint(0, -120), QPoint(0, -120),
            Qt.NoButton, Qt.NoModifier, Qt.NoScrollPhase, False,
        )
        APP.sendEvent(sp, wev2)
        self.assertEqual(sp.value(), 10)
        sa.close()
        sa.deleteLater()
        cb.deleteLater()

        # 6. Zero forbidden dingbats or non-BMP emojis across updated UI files
        root_dir = Path(__file__).resolve().parent
        forbidden = set('✔✘⚠✕▾①②③●○')
        for rel in (
            'app/print_preview_dialog.py',
            'app/pages/print_page.py',
            'app/pages/base.py',
            'app/design.py',
        ):
            txt = (root_dir / rel).read_text(encoding='utf-8')
            bad = [ch for ch in txt if ch in forbidden or ord(ch) > 0xFFFF]
            self.assertEqual(bad, [], f'Unexpected dingbat/emoji in {rel}: {bad[:5]}')

    def test_v510_scan_pdf_ocr_to_word_excel_and_vision(self):
        import numpy as np
        from engine import convert_ops, ocr_layout, ocr_ops
        from app.home_workspace import suggest_triage_actions
        from app.pages.convert_page import ConvertPage

        def pick_font(sz: int):
            wdir = os.environ.get('WINDIR', r'C:\Windows')
            for fn in ('msyh.ttc', 'simhei.ttf', 'simsun.ttc'):
                fp = Path(wdir) / 'Fonts' / fn
                if fp.is_file():
                    try:
                        return ImageFont.truetype(str(fp), sz)
                    except Exception:
                        continue
            return ImageFont.load_default(size=sz)

        f26 = pick_font(26)
        f22 = pick_font(22)
        f34 = pick_font(34)

        out_dir = self.root / 'v510_out'
        out_dir.mkdir()

        # Track network calls to confirm offline mode stays zero-network
        net_calls = []

        def _net_hook(ev, _args):
            if ev in ('socket.connect', 'socket.getaddrinfo', 'urllib.Request', 'http.client.connect'):
                net_calls.append(ev)

        sys.addaudithook(_net_hook)

        # 1) Bordered table scan image with merged header row -> Excel
        tbl_img = self.root / 'bordered_table.png'
        im = Image.new('RGB', (960, 480), 'white')
        dr = ImageDraw.Draw(im)
        xs = [60, 420, 660, 900]
        ys = [60, 140, 220, 300, 380]
        # Outer box & horizontal rows
        for y in ys:
            dr.line([(xs[0], y), (xs[-1], y)], fill='black', width=3)
        # Outer verticals full height
        dr.line([(xs[0], ys[0]), (xs[0], ys[-1])], fill='black', width=3)
        dr.line([(xs[-1], ys[0]), (xs[-1], ys[-1])], fill='black', width=3)
        # Inner verticals start from row 1 (leaving row 0 merged A1:C1)
        dr.line([(xs[1], ys[1]), (xs[1], ys[-1])], fill='black', width=3)
        dr.line([(xs[2], ys[1]), (xs[2], ys[-1])], fill='black', width=3)

        dr.text((380, 82), '费用汇总表', fill='black', font=f26)
        rows_txt = [
            ('项目名称', '数量', '金额'),
            ('办公耗材', '12', '360.5'),
            ('打印纸张', '8', '240'),
        ]
        for r_i, row in enumerate(rows_txt, 1):
            for c_i, val in enumerate(row):
                dr.text((xs[c_i] + 24, ys[r_i] + 22), val, fill='black', font=f26)
        im.save(tbl_img, 'PNG')

        r_img_xls = convert_ops.convert_file(str(tbl_img), {'convert': 'img_ocr_excel', 'out_dir': str(out_dir)})
        self.assertEqual(r_img_xls.status, 'ok', r_img_xls.detail)
        wb1 = openpyxl.load_workbook(r_img_xls.output)
        ws1 = wb1.active
        self.assertGreaterEqual(ws1.max_row, 4)
        self.assertEqual(ws1.max_column, 3)
        self.assertGreaterEqual(len(ws1.merged_cells.ranges), 1)
        self.assertTrue(ws1['A1'].font.bold)
        all_vals1 = [ws1.cell(r, c).value for r in range(1, ws1.max_row + 1) for c in range(1, ws1.max_column + 1)]
        self.assertTrue(any(v == 12 for v in all_vals1), repr(all_vals1))
        self.assertTrue(any(isinstance(v, float) and abs(v - 360.5) < 0.01 for v in all_vals1), repr(all_vals1))
        self.assertTrue(any(v == 240 for v in all_vals1), repr(all_vals1))
        wb1.close()

        # 2) 2-page scanned PDF -> Excel (per-page & ocr_merge_pages=True)
        def make_table_page_img(item_name: str, price: str, stock: str):
            pg = Image.new('RGB', (960, 420), 'white')
            pdr = ImageDraw.Draw(pg)
            pxs = [60, 420, 680, 900]
            pys = [60, 150, 240, 330]
            for y in pys:
                pdr.line([(pxs[0], y), (pxs[-1], y)], fill='black', width=3)
            for x in pxs:
                pdr.line([(x, pys[0]), (x, pys[-1])], fill='black', width=3)
            grid_data = [
                ('产品名称', '单价', '库存'),
                (item_name, price, stock),
                ('合计', price, stock),
            ]
            for ri, rw in enumerate(grid_data):
                for ci, val in enumerate(rw):
                    pdr.text((pxs[ci] + 24, pys[ri] + 26), val, fill='black', font=f26)
            return pg

        scan_tbl_pdf = self.root / 'scan_tables.pdf'
        d_tbl = pymupdf.open()
        for idx_p, (nm, pr, st) in enumerate([('Notebook', '4500', '10'), ('Mouse', '99', '50')], 1):
            pimg_path = self.root / f'tbl_p{idx_p}.png'
            make_table_page_img(nm, pr, st).save(pimg_path, 'PNG')
            pg_obj = d_tbl.new_page(width=720, height=315)
            pg_obj.insert_image(pg_obj.rect, filename=str(pimg_path))
        d_tbl.save(scan_tbl_pdf)
        d_tbl.close()

        r_sep = convert_ops.convert_file(str(scan_tbl_pdf), {
            'convert': 'pdf_ocr_excel', 'out_dir': str(out_dir), 'ocr_merge_pages': False,
        })
        self.assertEqual(r_sep.status, 'ok', r_sep.detail)
        wb_sep = openpyxl.load_workbook(r_sep.output)
        self.assertEqual(len(wb_sep.sheetnames), 2)
        wb_sep.close()

        r_mrg = convert_ops.convert_file(str(scan_tbl_pdf), {
            'convert': 'pdf_ocr_excel', 'out_dir': str(out_dir), 'ocr_merge_pages': True,
        })
        self.assertEqual(r_mrg.status, 'ok', r_mrg.detail)
        wb_mrg = openpyxl.load_workbook(r_mrg.output)
        self.assertEqual(len(wb_mrg.sheetnames), 1)
        ws_mrg = wb_mrg.active
        mrg_vals = [ws_mrg.cell(r, c).value for r in range(1, ws_mrg.max_row + 1) for c in range(1, ws_mrg.max_column + 1)]
        self.assertTrue(any(v == 4500 for v in mrg_vals), repr(mrg_vals))
        self.assertTrue(any(v == 99 for v in mrg_vals), repr(mrg_vals))
        self.assertEqual(ws_mrg.max_row, 5)  # 1 shared header + 2 rows p1 + 2 rows p2
        wb_mrg.close()

        # 3) Borderless multi-column scanned table -> Excel
        bl_img = self.root / 'borderless.png'
        im_bl = Image.new('RGB', (960, 340), 'white')
        dr_bl = ImageDraw.Draw(im_bl)
        bl_rows = [
            ('Name', 'Code', 'Score'),
            ('Alice', 'A01', '95'),
            ('Bob', 'B02', '88'),
            ('Carol', 'C03', '92'),
        ]
        for r_i, (c1, c2, c3) in enumerate(bl_rows):
            yy = 40 + r_i * 70
            dr_bl.text((60, yy), c1, fill='black', font=f26)
            dr_bl.text((380, yy), c2, fill='black', font=f26)
            dr_bl.text((700, yy), c3, fill='black', font=f26)
        im_bl.save(bl_img, 'PNG')

        r_bl = ocr_ops.ocr_file_to_excel(str(bl_img), {
            'out_dir': str(out_dir), 'ocr_table_mode': 'borderless',
        })
        self.assertEqual(r_bl.status, 'ok', r_bl.detail)
        wb_bl = openpyxl.load_workbook(r_bl.output)
        ws_bl = wb_bl.active
        self.assertGreaterEqual(ws_bl.max_column, 3)
        bl_vals = [ws_bl.cell(r, c).value for r in range(1, ws_bl.max_row + 1) for c in range(1, ws_bl.max_column + 1)]
        self.assertTrue(any(v == 95 for v in bl_vals), repr(bl_vals))
        self.assertTrue(any(v == 88 for v in bl_vals), repr(bl_vals))
        wb_bl.close()

        # 4) Skewed + shadowed scan preprocessing
        skew_src = Image.new('RGB', (900, 400), (225, 225, 225))
        sdr = ImageDraw.Draw(skew_src)
        for y in (90, 170, 250, 310):
            sdr.line([(80, y), (820, y)], fill=(15, 15, 15), width=4)
        sdr.text((120, 110), 'Skew Deskew Test Line 2026', fill=(15, 15, 15), font=f26)
        skew_tilted = skew_src.rotate(4.2, expand=False, fillcolor=(195, 195, 195))
        clean_im, prep_meta = ocr_layout.preprocess_scan_image(skew_tilted, enhance=True, deskew=True)
        self.assertGreater(abs(prep_meta['angle']), 1.0, prep_meta)
        self.assertTrue(prep_meta['enhanced'])
        self.assertEqual(clean_im.size, skew_tilted.size)

        # 5) Mixed layout scanned PDF (heading + prose + table) -> Word + auto_ocr fallback
        mix_img_p = self.root / 'mix_scan.png'
        im_mix = Image.new('RGB', (1000, 720), 'white')
        mdr = ImageDraw.Draw(im_mix)
        mdr.text((340, 45), '项目验收汇报', fill='black', font=f34)
        mdr.text((80, 145), '本阶段离线识别系统已完成全部功能测试，整体数据表现稳定。', fill='black', font=f22)
        mxs = [80, 480, 900]
        mys = [260, 360, 460]
        for y in mys:
            mdr.line([(mxs[0], y), (mxs[-1], y)], fill='black', width=3)
        for x in mxs:
            mdr.line([(x, mys[0]), (x, mys[-1])], fill='black', width=3)
        mdr.text((120, 285), '测试项目', fill='black', font=f26)
        mdr.text((540, 285), '验收结论', fill='black', font=f26)
        mdr.text((120, 385), '扫描转表', fill='black', font=f26)
        mdr.text((540, 385), '通过', fill='black', font=f26)
        im_mix.save(mix_img_p, 'PNG')

        scan_mix_pdf = self.root / 'scan_mix.pdf'
        dmix = pymupdf.open()
        pmix = dmix.new_page(width=750, height=540)
        pmix.insert_image(pmix.rect, filename=str(mix_img_p))
        dmix.save(scan_mix_pdf)
        dmix.close()

        r_mix_doc = convert_ops.convert_file(str(scan_mix_pdf), {'convert': 'pdf_ocr_word', 'out_dir': str(out_dir)})
        self.assertEqual(r_mix_doc.status, 'ok', r_mix_doc.detail)
        wdoc = docx.Document(r_mix_doc.output)
        self.assertGreaterEqual(len(wdoc.tables), 1)
        w_text = '\n'.join(p.text for p in wdoc.paragraphs)
        t_text = '\n'.join(c.text for tb in wdoc.tables for r in tb.rows for c in r.cells)
        self.assertIn('汇报', w_text)
        self.assertTrue('通过' in t_text or '扫描' in t_text, repr(t_text))

        # Regular PDF->Word and PDF->Excel respect auto_ocr flag cleanly
        r_no_auto_w = convert_ops.convert_pdf_to_word(str(scan_mix_pdf), {'out_dir': str(out_dir), 'auto_ocr': False})
        self.assertEqual(r_no_auto_w.status, 'fail')
        r_auto_w = convert_ops.convert_pdf_to_word(str(scan_mix_pdf), {'out_dir': str(out_dir), 'auto_ocr': True})
        self.assertEqual(r_auto_w.status, 'ok', r_auto_w.detail)
        self.assertIn('扫描件自动 OCR', r_auto_w.detail)

        r_no_auto_x = convert_ops.convert_pdf_to_excel(str(scan_tbl_pdf), {'out_dir': str(out_dir), 'auto_ocr': False})
        self.assertEqual(r_no_auto_x.status, 'fail')
        r_auto_x = convert_ops.convert_pdf_to_excel(str(scan_tbl_pdf), {'out_dir': str(out_dir), 'auto_ocr': True})
        self.assertEqual(r_auto_x.status, 'ok', r_auto_x.detail)
        self.assertIn('扫描件自动 OCR', r_auto_x.detail)
        self.assertFalse(net_calls, f'Unexpected network event in offline OCR paths: {net_calls}')

        # 6) Optional AI Vision High-Precision mode (mocked client + missing config validation)
        r_missing_v = ocr_ops.ocr_file_to_excel(str(tbl_img), {
            'out_dir': str(out_dir), 'use_ai_vision': True, 'ai_config': {},
        })
        self.assertEqual(r_missing_v.status, 'fail')
        self.assertIn('AI', r_missing_v.detail)

        vcfg = {'base_url': 'http://127.0.0.1:11434/v1', 'model': 'qwen2.5vl'}
        r_vx = ocr_ops.ocr_file_to_excel(str(tbl_img), {
            'out_dir': str(out_dir),
            'use_ai_vision': True,
            'ai_config': vcfg,
            'vision_client_fn': lambda _c, _m: json.dumps({
                'tables': [{
                    'title': '手写报销单',
                    'rows': [['报销单据', ''], ['类别', '金额'], ['差旅费', '1250']],
                    'merges': [[0, 0, 0, 1]],
                }],
            }, ensure_ascii=False),
        })
        self.assertEqual(r_vx.status, 'ok', r_vx.detail)
        wb_vx = openpyxl.load_workbook(r_vx.output)
        ws_vx = wb_vx['手写报销单']
        self.assertEqual(ws_vx['B3'].value, 1250)
        self.assertGreaterEqual(len(ws_vx.merged_cells.ranges), 1)
        wb_vx.close()

        r_vw = ocr_ops.ocr_file_to_docx(str(tbl_img), {
            'out_dir': str(out_dir),
            'use_ai_vision': True,
            'ai_config': vcfg,
            'vision_client_fn': lambda _c, _m: (
                '# 手写签批件\n同意按以下清单报销。\n'
                '| 事项 | 金额 |\n| --- | --- |\n| 交通费 | 380 |\n'
            ),
        })
        self.assertEqual(r_vw.status, 'ok', r_vw.detail)
        wd_vw = docx.Document(r_vw.output)
        self.assertEqual(len(wd_vw.tables), 1)
        self.assertIn('手写签批件', '\n'.join(p.text for p in wd_vw.paragraphs))

        # 7) UI wiring, triage, and zero forbidden chars
        self.assertIn('扫描 PDF → Excel (离线 OCR)', [a[2] for a in suggest_triage_actions([str(scan_tbl_pdf)])[1]])
        self.assertIn('图片 → Excel (离线 OCR)', [a[2] for a in suggest_triage_actions([str(tbl_img)])[1]])

        win = MainWindow()
        try:
            cp = next(p for p in win.pages if isinstance(p, ConvertPage))
            op_cb = cp._widgets['op']
            op_items = [op_cb.itemText(i) for i in range(op_cb.count())]
            self.assertIn('图片 → Excel (离线 OCR)', op_items)
            self.assertIn('扫描 PDF → Excel (离线 OCR)', op_items)

            op_cb.setCurrentText('Office → PDF')
            self.assertTrue(cp._widgets['auto_ocr'].isHidden())
            self.assertTrue(cp._widgets['use_ai_vision'].isHidden())

            op_cb.setCurrentText('扫描 PDF → Excel (离线 OCR)')
            self.assertFalse(cp._widgets['ocr_preprocess'].isHidden())
            self.assertFalse(cp._widgets['ocr_table_mode'].isHidden())
            self.assertFalse(cp._widgets['ocr_merge_pages'].isHidden())
            self.assertFalse(cp._widgets['use_ai_vision'].isHidden())

            opts = cp.collect_options()
            self.assertEqual(opts['convert'], 'pdf_ocr_excel')
            self.assertTrue(opts['auto_ocr'])
            self.assertTrue(opts['ocr_preprocess'])
            self.assertFalse(opts['ocr_merge_pages'])
            self.assertFalse(opts['use_ai_vision'])
            self.assertNotIn('ai_config', opts)
        finally:
            win.close()
            win.deleteLater()

        root_dir = Path(__file__).resolve().parent
        forbidden = set('✔✘⚠✕▾①②③●○')
        for rel in (
            'app/pages/convert_page.py',
            'app/home_workspace.py',
            'app/main.py',
            'engine/ocr_layout.py',
            'engine/ocr_ops.py',
        ):
            txt = (root_dir / rel).read_text(encoding='utf-8')
            bad = [ch for ch in txt if ch in forbidden or ord(ch) > 0xFFFF]
            self.assertEqual(bad, [], f'Unexpected dingbat/emoji in {rel}: {bad[:5]}')

    def test_v512_pdf_studio_and_organizer(self):
        import random
        import time
        from PySide6.QtCore import QEventLoop, QTimer
        from app.pages.features.pdf_page import PdfPage
        from app.pages.special.merge_page import MergePage
        from app.pdf_organizer_dialog import PdfOrganizerDialog
        from engine import pdf_studio_ops

        pdf_dir = self.root / 'pdf_v511'
        out_dir = self.root / 'pdf_v511_out'
        pdf_dir.mkdir()
        out_dir.mkdir()

        def make_text_pdf(fname: str, labels: list[str], toc_entries: list | None = None):
            p = pdf_dir / fname
            d = pymupdf.open()
            for lbl in labels:
                pg = d.new_page(width=595, height=842)
                pg.insert_text((72, 120), lbl, fontsize=20)
            if toc_entries:
                d.set_toc(toc_entries)
            d.save(p)
            d.close()
            return p

        # 1) Merge with auto TOC bookmarks + nested child bookmark preservation
        ch_a = make_text_pdf('chapter_alpha.pdf', ['Alpha-1', 'Alpha-2'], [[1, 'SubAlpha', 1]])
        ch_b = make_text_pdf('chapter_beta.pdf', ['Beta-1', 'Beta-2'])
        merged_toc = out_dir / 'merged_toc.pdf'
        r_mt = pdf_studio_ops.pdf_merge_with_bookmarks([str(ch_a), str(ch_b)], str(merged_toc), add_bookmarks=True)
        self.assertEqual(r_mt.status, 'ok', r_mt.detail)
        with pymupdf.open(merged_toc) as dm:
            self.assertEqual(len(dm), 4)
            toc = dm.get_toc()
            titles = [t[1] for t in toc]
            self.assertIn('chapter_alpha', titles)
            self.assertIn('SubAlpha', titles)
            self.assertIn('chapter_beta', titles)
            beta_entry = next(t for t in toc if t[1] == 'chapter_beta')
            self.assertEqual(beta_entry[2], 3)

        # 2) Duplex scan odd/even interleave merge (reversed even back scan)
        odd_p = make_text_pdf('odd_front.pdf', ['Page-1', 'Page-3', 'Page-5'])
        even_p = make_text_pdf('even_back_rev.pdf', ['Page-6', 'Page-4', 'Page-2'])
        inter_p = out_dir / 'duplex_restored.pdf'
        r_dup = pdf_studio_ops.pdf_interleave_merge(str(odd_p), str(even_p), str(inter_p), reverse_even=True)
        self.assertEqual(r_dup.status, 'ok', r_dup.detail)
        with pymupdf.open(inter_p) as di:
            self.assertEqual(len(di), 6)
            texts = [pg.get_text('text').strip() for pg in di]
            self.assertEqual(texts, ['Page-1', 'Page-2', 'Page-3', 'Page-4', 'Page-5', 'Page-6'])

        # 3) Multi-range custom split (1-2; 3-5; 6)
        r_sr = pdf_studio_ops.pdf_split_by_ranges(str(inter_p), {
            'split_ranges': '1-2; 3-5; 6', 'out_dir': str(out_dir / 'split_rng'),
        })
        self.assertEqual(r_sr.status, 'ok', r_sr.detail)
        self.assertEqual(len(r_sr.outputs), 3)
        counts_sr = []
        for fp in r_sr.outputs:
            with pymupdf.open(fp) as df:
                counts_sr.append(len(df))
        self.assertEqual(counts_sr, [2, 3, 1])

        # 4) Bookmark/chapter split
        r_sb = pdf_studio_ops.pdf_split_by_bookmarks(str(merged_toc), {'out_dir': str(out_dir / 'split_bm')})
        self.assertEqual(r_sb.status, 'ok', r_sb.detail)
        self.assertEqual(len(r_sb.outputs), 2)
        self.assertIn('chapter_alpha', os.path.basename(r_sb.outputs[0]))
        self.assertIn('chapter_beta', os.path.basename(r_sb.outputs[1]))

        # 5) Size-limit split & Strong compression on high-entropy image PDF
        rng = random.Random(42)
        big_pdf = pdf_dir / 'heavy_scans.pdf'
        db = pymupdf.open()
        for pi in range(3):
            arr_bytes = bytes(rng.randrange(0, 256) for _ in range(900 * 600 * 3))
            noisy = Image.frombytes('RGB', (900, 600), arr_bytes)
            img_fp = pdf_dir / f'heavy_{pi}.png'
            noisy.save(img_fp, 'PNG')
            pg = db.new_page(width=595, height=400)
            pg.insert_text((30, 30), f'Selectable Scan Caption {pi + 1}', fontsize=14)
            pg.insert_image(pymupdf.Rect(30, 50, 565, 380), filename=str(img_fp))
        db.save(big_pdf)
        db.close()

        r_sz = pdf_studio_ops.pdf_split_by_size_mb(str(big_pdf), {'max_mb': 0.8, 'out_dir': str(out_dir / 'split_sz')})
        self.assertEqual(r_sz.status, 'ok', r_sz.detail)
        self.assertGreaterEqual(len(r_sz.outputs), 2)

        orig_heavy_size = big_pdf.stat().st_size
        r_comp = pdf_studio_ops.pdf_compress_strong(str(big_pdf), {
            'compress_level': '极限瘦身（小体积 · 100 DPI）',
            'out_dir': str(out_dir / 'slim'),
        })
        self.assertEqual(r_comp.status, 'ok', r_comp.detail)
        slim_size = Path(r_comp.output).stat().st_size
        self.assertLess(slim_size, orig_heavy_size * 0.65, f'{orig_heavy_size} -> {slim_size}')
        with pymupdf.open(r_comp.output) as ds:
            self.assertIn('Selectable Scan Caption 1', ds[0].get_text('text'))

        # 6) Dynamic page numbers (skip cover page)
        three_p = make_text_pdf('book3.pdf', ['Cover Page', 'Body Page 1', 'Body Page 2'])
        r_pn = pdf_studio_ops.pdf_add_page_numbers(str(three_p), {
            'pn_template': '第 {page} 页 / 共 {total} 页',
            'pn_position': '底部居中',
            'pn_start': 1,
            'pn_skip_first': True,
            'pn_font_size': 11,
            'out_dir': str(out_dir / 'num'),
        })
        self.assertEqual(r_pn.status, 'ok', r_pn.detail)
        with pymupdf.open(r_pn.output) as dp:
            self.assertNotIn('共', dp[0].get_text('text'))
            self.assertIn('第 1 页 / 共 2 页', dp[1].get_text('text').replace('\xa0', ' '))
            self.assertIn('第 2 页 / 共 2 页', dp[2].get_text('text').replace('\xa0', ' '))

        # 7) Single-page transparent stamp on first page only
        stamp_img = pdf_dir / 'seal.png'
        sim = Image.new('RGBA', (160, 160), (200, 30, 30, 190))
        sim.save(stamp_img, 'PNG')
        r_st = pdf_studio_ops.pdf_add_stamp(str(three_p), {
            'stamp_image': str(stamp_img),
            'stamp_pages': '仅首页',
            'stamp_position': '右下角',
            'stamp_scale_pct': 20,
            'stamp_opacity': 80,
            'out_dir': str(out_dir / 'stamp'),
        })
        self.assertEqual(r_st.status, 'ok', r_st.detail)
        with pymupdf.open(r_st.output) as dst_doc:
            self.assertEqual(len(dst_doc[0].get_images(full=True)), 1)
            self.assertEqual(len(dst_doc[1].get_images(full=True)), 0)

        # 8) Permanent text redaction (true removal from underlying text stream)
        sec_pdf = pdf_dir / 'secret.pdf'
        dsec = pymupdf.open()
        psec = dsec.new_page()
        psec.insert_text((72, 100), 'Tel 13812345678 ID 110101199001011234 Code QUOTATION_99K', fontsize=14)
        psec.insert_text((72, 140), 'Public Contract Line Keep This', fontsize=14)
        dsec.save(sec_pdf)
        dsec.close()

        r_red = pdf_studio_ops.pdf_redact_text(str(sec_pdf), {
            'redact_preset': '手机号 + 身份证 + 邮箱 + 银行卡（全部敏感信息）',
            'redact_keywords': 'QUOTATION_99K',
            'redact_regex': False,
            'out_dir': str(out_dir / 'redact'),
        })
        self.assertEqual(r_red.status, 'ok', r_red.detail)
        with pymupdf.open(r_red.output) as dred:
            red_txt = dred[0].get_text('text')
            self.assertNotIn('13812345678', red_txt)
            self.assertNotIn('110101199001011234', red_txt)
            self.assertNotIn('QUOTATION_99K', red_txt)
            self.assertIn('Public Contract Line', red_txt)

        # 9) Anti-copy flatten to image PDF
        r_fl = pdf_studio_ops.pdf_flatten_to_images(str(three_p), {
            'flatten_dpi': 150, 'out_dir': str(out_dir / 'flat'),
        })
        self.assertEqual(r_fl.status, 'ok', r_fl.detail)
        with pymupdf.open(r_fl.output) as dfl:
            self.assertEqual(len(dfl), 3)
            self.assertEqual(dfl[0].get_text('text').strip(), '')
            self.assertEqual(len(dfl[0].get_images(full=True)), 1)

        # 10) Annotation cleanup
        annot_pdf = pdf_dir / 'annotated.pdf'
        da = pymupdf.open()
        pa = da.new_page()
        pa.insert_text((72, 100), 'Review target sentence', fontsize=14)
        pa.add_text_annot((200, 100), 'Please check this note')
        da.save(annot_pdf)
        da.close()
        r_cl = pdf_studio_ops.pdf_clean_annots_and_forms(str(annot_pdf), {
            'clean_mode': '仅清理批注与高亮', 'out_dir': str(out_dir / 'clean'),
        })
        self.assertEqual(r_cl.status, 'ok', r_cl.detail)
        with pymupdf.open(r_cl.output) as dcl:
            self.assertEqual(list(dcl[0].annots() or ()), [])

        # 11) Visual PDF Organizer Dialog & UI wiring
        def wait_org(dlg_obj, timeout=12.0):
            end = time.monotonic() + timeout
            while dlg_obj._worker is not None and dlg_obj._worker.isRunning():
                if time.monotonic() > end:
                    raise TimeoutError('PdfOrganizerDialog thumbnail load timed out')
                loop = QEventLoop()
                QTimer.singleShot(15, loop.quit)
                loop.exec()
                APP.processEvents()
            APP.processEvents()

        win = MainWindow()
        try:
            pdf_pg = next(p for p in win.pages if isinstance(p, PdfPage))
            merge_pg = next(p for p in win.pages if isinstance(p, MergePage))
            self.assertEqual(len(pdf_pg.OPS), 37)
            self.assertTrue(hasattr(pdf_pg, 'organizer_btn'))
            merge_items = [merge_pg.type_box.itemText(i) for i in range(merge_pg.type_box.count())]
            self.assertIn('PDF 合并(自动生成书签目录)', merge_items)
            self.assertIn('PDF 双面扫描奇偶交叉合并', merge_items)

            dlg = PdfOrganizerDialog(win, initial_pdfs=[str(ch_a), str(ch_b)], parent=pdf_pg)
            try:
                wait_org(dlg)
                self.assertEqual(len(dlg._pages), 4)
                dlg.page_list.setCurrentRow(0)
                dlg._rotate_selected(90)
                dlg._insert_blank_page()
                dlg._duplicate_selected()
                # Now 6 pages total; toggle split marker after index 1
                dlg.page_list.clearSelection()
                dlg.page_list.setCurrentRow(1)
                dlg._toggle_split_mark()
                self.assertEqual(len(dlg._pages), 6)

                org_out = out_dir / 'org_merged.pdf'
                res_org = pdf_studio_ops.pdf_build_from_page_specs(dlg._pages, str(org_out))
                self.assertEqual(res_org.status, 'ok', res_org.detail)
                with pymupdf.open(org_out) as do:
                    self.assertEqual(len(do), 6)
                    self.assertEqual(do[0].rotation % 360, 90)

                cut_idx = [i for i, p in enumerate(dlg._pages[:-1]) if p['uid'] in dlg._split_uids]
                res_sp = pdf_studio_ops.pdf_split_from_page_specs(dlg._pages, cut_idx, str(out_dir / 'org_split'))
                self.assertEqual(res_sp.status, 'ok', res_sp.detail)
                self.assertEqual(len(res_sp.outputs), 2)
            finally:
                dlg.reject()
                APP.processEvents()
        finally:
            win.close()
            win.deleteLater()

        # 12) Zero dingbats or non-BMP emojis across updated modules
        root_dir = Path(__file__).resolve().parent
        forbidden = set('✔✘⚠✕▾①②③●○')
        for rel in (
            'app/pdf_organizer_dialog.py',
            'app/pages/features/pdf_page.py',
            'app/pages/special/merge_page.py',
            'app/home_registry.py',
            'engine/pdf_studio_ops.py',
        ):
            txt = (root_dir / rel).read_text(encoding='utf-8')
            bad = [ch for ch in txt if ch in forbidden or ord(ch) > 0xFFFF]
            self.assertEqual(bad, [], f'Unexpected dingbat/emoji in {rel}: {bad[:5]}')

    def test_v513_pdf_insert_at_page_visual_preview_and_organizer_fixes(self):
        from PySide6.QtCore import QEventLoop, QTimer
        from app.pages.features.pdf_page import PdfPage
        from app.pdf_organizer_dialog import PdfOperationPreviewDialog, PdfOrganizerDialog
        from app.preview_drawer import FilePreviewDrawer
        from engine import pdf_studio_ops

        pdf_dir = self.root / 'pdf_v513'
        out_dir = self.root / 'pdf_v513_out'
        pdf_dir.mkdir(parents=True, exist_ok=True)
        out_dir.mkdir(parents=True, exist_ok=True)

        def make_pdf(filename: str, labels: list[str]) -> Path:
            p = pdf_dir / filename
            doc = pymupdf.open()
            for lbl in labels:
                pg = doc.new_page(width=400, height=560)
                pg.insert_text((48, 90), lbl, fontsize=18)
            doc.save(str(p))
            doc.close()
            return p

        def read_pages(path: str) -> list[str]:
            with pymupdf.open(path) as d:
                return [pg.get_text('text').strip() for pg in d]

        base_p = make_pdf('base.pdf', ['B1', 'B2', 'B3'])
        ins_p = make_pdf('ins.pdf', ['I1', 'I2'])

        # 1) Engine: pdf_insert_pdf_at_page before/after/end/self/empty
        r_skip = pdf_studio_ops.pdf_insert_pdf_at_page(str(base_p), {'insert_pdf_path': ''})
        self.assertEqual(r_skip.status, 'skipped')

        r_b1 = pdf_studio_ops.pdf_insert_pdf_at_page(str(base_p), {
            'insert_pdf_path': str(ins_p), 'insert_at': 1, 'insert_position': '指定页之前',
            'out_dir': str(out_dir / 'b1'),
        })
        self.assertEqual(r_b1.status, 'ok', r_b1.detail)
        self.assertEqual(read_pages(r_b1.output), ['I1', 'I2', 'B1', 'B2', 'B3'])

        r_a1 = pdf_studio_ops.pdf_insert_pdf_at_page(str(base_p), {
            'insert_pdf_path': str(ins_p), 'insert_at': 1, 'insert_position': '指定页之后',
            'out_dir': str(out_dir / 'a1'),
        })
        self.assertEqual(r_a1.status, 'ok', r_a1.detail)
        self.assertEqual(read_pages(r_a1.output), ['B1', 'I1', 'I2', 'B2', 'B3'])

        r_b3 = pdf_studio_ops.pdf_insert_pdf_at_page(str(base_p), {
            'insert_pdf_path': str(ins_p), 'insert_at': 3, 'insert_position': '指定页之前',
            'out_dir': str(out_dir / 'b3'),
        })
        self.assertEqual(r_b3.status, 'ok', r_b3.detail)
        self.assertEqual(read_pages(r_b3.output), ['B1', 'B2', 'I1', 'I2', 'B3'])

        r_end = pdf_studio_ops.pdf_insert_pdf_at_page(str(base_p), {
            'insert_pdf_path': str(ins_p), 'insert_at': 99, 'insert_position': '指定页之后',
            'out_dir': str(out_dir / 'end'),
        })
        self.assertEqual(r_end.status, 'ok', r_end.detail)
        self.assertEqual(read_pages(r_end.output), ['B1', 'B2', 'B3', 'I1', 'I2'])

        r_self = pdf_studio_ops.pdf_insert_pdf_at_page(str(base_p), {
            'insert_pdf_path': str(base_p), 'insert_at': 2, 'insert_position': '指定页之后',
            'out_dir': str(out_dir / 'self'),
        })
        self.assertEqual(r_self.status, 'ok', r_self.detail)
        self.assertEqual(read_pages(r_self.output), ['B1', 'B2', 'B1', 'B2', 'B3', 'B3'])

        # 2) FilePreviewDrawer multi-page PDF pagination
        drawer = FilePreviewDrawer()
        try:
            self.assertEqual(drawer.preview_file(str(base_p)), 'pdf')
            self.assertEqual(drawer.pdf_page_lbl.text(), '1 / 3')
            self.assertFalse(drawer.pdf_prev_btn.isEnabled())
            self.assertTrue(drawer.pdf_next_btn.isEnabled())
            drawer.pdf_next_btn.click()
            self.assertEqual(drawer.pdf_page_lbl.text(), '2 / 3')
            self.assertTrue(drawer.pdf_prev_btn.isEnabled())
            drawer.pdf_next_btn.click()
            self.assertEqual(drawer.pdf_page_lbl.text(), '3 / 3')
            self.assertFalse(drawer.pdf_next_btn.isEnabled())
            drawer.pdf_prev_btn.click()
            self.assertEqual(drawer.pdf_page_lbl.text(), '2 / 3')
        finally:
            drawer.close()

        # 3) MainWindow: PdfPage.open_organizer() crash fix + pre-run preview + visual preview dialog
        from app.main import MainWindow

        def wait_for(dlg_obj, cond):
            loop = QEventLoop()
            timer = QTimer()
            timer.setInterval(40)
            elapsed = {'ms': 0}

            def tick():
                elapsed['ms'] += 40
                if cond() or elapsed['ms'] > 8000:
                    timer.stop()
                    loop.quit()

            timer.timeout.connect(tick)
            timer.start()
            loop.exec()
            self.assertTrue(cond(), 'Timed out waiting for organizer worker')

        win = MainWindow()
        try:
            pdf_pg = next(p for p in win.pages if isinstance(p, PdfPage))
            pdf_pg.file_edit.setText(str(base_p))
            pdf_pg._refresh_file_stats()

            # Pre-run drawer preview falls back to selected input PDF
            pdf_pg.preview_drawer_btn.setChecked(True)
            APP.processEvents()
            self.assertIn('base.pdf', pdf_pg.preview_drawer.title_lbl.text())
            self.assertEqual(pdf_pg.preview_drawer.pdf_page_lbl.text(), '1 / 3')
            pdf_pg.preview_drawer_btn.setChecked(False)

            # PdfPage.open_organizer() no longer raises NameError: os
            captured = {}

            def fake_exec(dlg_self):
                captured['dlg'] = dlg_self
                wait_for(dlg_self, lambda: dlg_self._worker is None and len(dlg_self._pages) == 3)
                return 0

            with patch.object(PdfOrganizerDialog, 'exec', fake_exec):
                pdf_pg.open_organizer()
            self.assertIn('dlg', captured)
            self.assertEqual(len(captured['dlg']._pages), 3)

            # PdfPage.build_preview + PdfOperationPreviewDialog for delete & insert_pdf
            del_opts = {'op': '删除指定页', 'pdf_op': 'del_pages', 'pages_spec': '2', 'out_dir': str(out_dir)}
            hdr, rows = pdf_pg.build_preview([str(base_p)], del_opts)
            self.assertEqual(len(rows), 1)
            self.assertIn('删除 1 页', rows[0][2])
            pdlg = PdfOperationPreviewDialog(win, [str(base_p)], del_opts, parent=pdf_pg)
            try:
                self.assertIn('删除 1 页', pdlg.summary_lbl.text())
                self.assertEqual(pdlg.preview_list.count(), 3)
                self.assertEqual(pdlg._cards[1]['badge'], 'delete')
            finally:
                pdlg.close()

            ins_opts = {
                'op': '在指定页前/后插入合并 PDF',
                'pdf_op': 'insert_pdf',
                'insert_pdf_path': str(ins_p),
                'insert_at': 2,
                'insert_position': '指定页之后',
                'out_dir': str(out_dir),
            }
            idlg = PdfOperationPreviewDialog(win, [str(base_p)], ins_opts, parent=pdf_pg)
            try:
                self.assertEqual(idlg.preview_list.count(), 5)
                self.assertEqual([c['badge'] for c in idlg._cards], ['', '', 'insert', 'insert', ''])
            finally:
                idlg.close()

            # 4) PdfOrganizerDialog: insert before/after + queued worker + delete + export
            odlg = PdfOrganizerDialog(win, initial_pdfs=[str(base_p)], parent=pdf_pg)
            try:
                wait_for(odlg, lambda: odlg._worker is None and len(odlg._pages) == 3)
                # Insert ins.pdf AFTER page 2 (index 1) and BEFORE page 1 (index 0) back-to-back to exercise queue
                uid_p2 = odlg._pages[1]['uid']
                uid_p1 = odlg._pages[0]['uid']
                odlg._queue_load_pdfs([str(ins_p)], anchor_uid=uid_p2, mode='after')
                odlg._queue_load_pdfs([str(ins_p)], anchor_uid=uid_p1, mode='before')
                wait_for(odlg, lambda: odlg._worker is None and len(odlg._pages) == 7)
                exp_p = str(out_dir / 'org_queued.pdf')
                res_q = pdf_studio_ops.pdf_build_from_page_specs(odlg._pages, exp_p)
                self.assertEqual(res_q.status, 'ok', res_q.detail)
                self.assertEqual(read_pages(exp_p), ['I1', 'I2', 'B1', 'B2', 'I1', 'I2', 'B3'])

                # Delete first page (index 0 = I1) and verify remaining sequence
                odlg.page_list.clearSelection()
                odlg.page_list.setCurrentRow(0)
                odlg._delete_selected()
                self.assertEqual(len(odlg._pages), 6)
            finally:
                odlg.reject()
                APP.processEvents()
        finally:
            win.close()
            win.deleteLater()

        # 5) Zero dingbats or non-BMP emojis across touched modules
        root_dir = Path(__file__).resolve().parent
        forbidden = set('✔✘⚠✕▾①②③●○')
        for rel in (
            'app/pdf_organizer_dialog.py',
            'app/preview_drawer.py',
            'app/pages/base.py',
            'app/pages/features/pdf_page.py',
            'engine/pdf_studio_ops.py',
        ):
            txt = (root_dir / rel).read_text(encoding='utf-8')
            bad = [ch for ch in txt if ch in forbidden or ord(ch) > 0xFFFF]
            self.assertEqual(bad, [], f'Unexpected dingbat/emoji in {rel}: {bad[:5]}')


if __name__ == '__main__':
    unittest.main(verbosity=2)
