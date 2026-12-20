# -*- coding: utf-8 -*-
"""端到端回归测试：Excel 对账与智能合并、证照 1:1 A4 拼版、发票识别台账、监控目录与扫描增强。

本测试不依赖 PySide6 / pymupdf / RapidOCR 即可在任意环境独立运行：
    python test_v511_features.py
"""
from __future__ import annotations

import os
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from engine import archive_ops, imposition_ops, invoice_ops, mail_merge_ops, reconcile_ops, stamp_ops, watch_folder  # noqa: E402


class TestReconcileAndSmartMerge(unittest.TestCase):
    def test_reconcile_excel_tables_detects_all_diff_types(self):
        import openpyxl

        with tempfile.TemporaryDirectory() as td:
            left = os.path.join(td, 'left.xlsx')
            right = os.path.join(td, 'right.xlsx')
            wb_l = openpyxl.Workbook()
            ws_l = wb_l.active
            ws_l.append(['订单号', '客户', '金额'])
            ws_l.append(['ORD001', '甲公司', 100])
            ws_l.append(['ORD002', '乙公司', 200])
            ws_l.append(['ORD003', '丙公司', 300])
            wb_l.save(left)

            wb_r = openpyxl.Workbook()
            ws_r = wb_r.active
            ws_r.append(['订单号', '客户', '金额'])
            ws_r.append(['ORD001', '甲公司', 100])
            ws_r.append(['ORD002', '乙公司', 250])  # 金额差异
            ws_r.append(['ORD004', '丁公司', 400])  # 仅右表
            wb_r.save(right)

            summary, out_path = reconcile_ops.reconcile_excel_tables(left, right, '订单号', td)
            self.assertTrue(os.path.isfile(out_path))
            self.assertEqual(summary['exact_match'], 1)
            self.assertEqual(summary['diff_cells'], 1)
            self.assertEqual(summary['only_left'], 1)
            self.assertEqual(summary['only_right'], 1)

            wb_out = openpyxl.load_workbook(out_path, read_only=True)
            try:
                self.assertEqual(wb_out.sheetnames, ['差异汇总', '字段差异', '仅左表', '仅右表'])
            finally:
                wb_out.close()

    def test_smart_merge_excel_files_aligns_columns(self):
        import openpyxl

        with tempfile.TemporaryDirectory() as td:
            f1 = os.path.join(td, 'jan.xlsx')
            f2 = os.path.join(td, 'feb.xlsx')
            wb1 = openpyxl.Workbook()
            wb1.active.append(['姓名', '金额'])
            wb1.active.append(['张三', 1000])
            wb1.save(f1)

            wb2 = openpyxl.Workbook()
            wb2.active.append(['金额', '备注', '姓名'])
            wb2.active.append([2000, '奖金', '李四'])
            wb2.save(f2)

            results, out_path = reconcile_ops.smart_merge_excel_files([f1, f2], td, add_source_col=True)
            self.assertEqual(sum(1 for r in results if r.status == 'ok'), 2)
            self.assertTrue(os.path.isfile(out_path))

            wb = openpyxl.load_workbook(out_path, read_only=True)
            try:
                rows = list(wb.active.iter_rows(values_only=True))
                self.assertEqual(rows[0], ('来源文件', '姓名', '金额', '备注'))
                self.assertEqual(rows[1], ('jan.xlsx', '张三', 1000, None))
                self.assertEqual(rows[2], ('feb.xlsx', '李四', 2000, '奖金'))
            finally:
                wb.close()


class TestImpositionPdf(unittest.TestCase):
    def test_id_card_and_receipts_a4_pdf(self):
        from PIL import Image

        with tempfile.TemporaryDirectory() as td:
            front = os.path.join(td, 'front.png')
            back = os.path.join(td, 'back.png')
            Image.new('RGB', (428, 270), (220, 235, 250)).save(front)
            Image.new('RGB', (428, 270), (245, 230, 220)).save(back)

            id_pdf = os.path.join(td, 'id_a4.pdf')
            imposition_ops.build_id_card_a4_pdf(front, back, id_pdf, grayscale=True, cut_marks=True)
            self.assertTrue(os.path.isfile(id_pdf))
            self.assertGreater(os.path.getsize(id_pdf), 1000)

            rec_pdf = os.path.join(td, 'receipts.pdf')
            out_path, pages = imposition_ops.build_receipts_a4_pdf(
                [front, back, front, back, front], rec_pdf, cols=2, rows=2, title='Receipts',
            )
            self.assertTrue(os.path.isfile(out_path))
            self.assertEqual(pages, 2)


class TestInvoiceExtractor(unittest.TestCase):
    def test_parse_invoice_fields_and_batch_rename(self):
        sample = (
            '电子发票（普通发票）\n'
            '发票代码：044031900111\n'
            '发票号码：12345678\n'
            '开票日期：2026年12月15日\n'
            '购买方名称：青雁测试科技有限公司\n'
            '销售方名称：星河云服务有限公司\n'
            '价税合计（小写） ¥1,280.50\n'
        )
        fields = invoice_ops.parse_invoice_fields(sample)
        self.assertEqual(fields['invoice_code'], '044031900111')
        self.assertEqual(fields['invoice_no'], '12345678')
        self.assertEqual(fields['date'], '2026-12-15')
        self.assertEqual(fields['amount'], '1280.50')
        self.assertEqual(fields['seller'], '星河云服务有限公司')
        self.assertEqual(fields['buyer'], '青雁测试科技有限公司')

        with tempfile.TemporaryDirectory() as td:
            f = os.path.join(td, 'scan_001.pdf')
            Path(f).write_bytes(b'%PDF-1.4 dummy')
            results, xlsx_path, undos = invoice_ops.batch_extract_invoices(
                [f], td, rename=True, ocr_fn=lambda _p: sample,
            )
            self.assertEqual(results[0].status, 'ok')
            self.assertTrue(os.path.isfile(xlsx_path))
            self.assertEqual(len(undos), 1)
            self.assertIn('2026-12-15_星河云服务有限公司_1280.50.pdf', os.path.basename(undos[0]['dst']))


class TestWatchFolderAndScanEnhance(unittest.TestCase):
    def test_watch_folder_triggers_on_new_stable_file_and_skips_tmp(self):
        with tempfile.TemporaryDirectory() as td:
            existing = os.path.join(td, 'old.pdf')
            Path(existing).write_bytes(b'old')
            triggered = []
            svc = watch_folder.WatchFolderService(td, triggered.append, extensions=['.pdf'])
            # 首次基线扫描不触发旧文件
            self.assertEqual(svc.scan_once(trigger_existing=False), [])

            # 临时下载文件被忽略
            tmp_f = os.path.join(td, 'new.pdf.crdownload')
            Path(tmp_f).write_bytes(b'partial')
            self.assertEqual(svc.scan_once(trigger_existing=True), [])

            # 新文件需连续两轮稳定才触发
            new_f = os.path.join(td, 'invoice.pdf')
            Path(new_f).write_bytes(b'complete-data')
            self.assertEqual(svc.scan_once(trigger_existing=True), [])
            hit = svc.scan_once(trigger_existing=True)
            self.assertEqual(hit, [os.path.abspath(new_f)])
            self.assertEqual(triggered, [os.path.abspath(new_f)])

    def test_remove_background_shadow_and_red_stamp(self):
        import numpy as np
        from PIL import Image

        # 构造暗底白字 + 红色印章测试图
        arr = np.full((120, 160, 3), 180, dtype=np.uint8)
        arr[20:40, 20:100] = (30, 30, 30)       # 黑色文字区域
        arr[60:95, 80:120] = (220, 30, 30)      # 红色印章区域
        im = Image.fromarray(arr, mode='RGB')

        no_shadow = stamp_ops.remove_background_shadow(im)
        self.assertEqual(no_shadow.size, im.size)
        ns_arr = np.asarray(no_shadow)
        self.assertGreater(float(ns_arr[5, 5, 0]), 230.0)

        no_red = stamp_ops.remove_red_stamp(im)
        nr_arr = np.asarray(no_red)
        # 红色印章已被漂白为白色，黑色文字保留
        self.assertEqual(tuple(nr_arr[75, 100]), (255, 255, 255))
        self.assertEqual(tuple(nr_arr[30, 50]), (30, 30, 30))

        # 组合流程：先去红章再去阴影漂白，红章应保持亮白，黑字保持深色
        combined = stamp_ops.remove_background_shadow(no_red)
        cb_arr = np.asarray(combined)
        self.assertGreater(float(cb_arr[75, 100, 0]), 230.0)
        self.assertLess(float(cb_arr[30, 50, 0]), 80.0)



class TestMailMergeAndArchive(unittest.TestCase):
    def test_batch_mail_merge_docx_replaces_paragraphs_and_tables(self):
        import docx
        import openpyxl

        with tempfile.TemporaryDirectory() as td:
            tpl = os.path.join(td, 'template.docx')
            d = docx.Document()
            d.add_paragraph('尊敬的 {{姓名}}：您的编号为 {{编号}}。')
            tbl = d.add_table(rows=1, cols=2)
            tbl.cell(0, 0).text = '部门'
            tbl.cell(0, 1).text = '{{部门}}'
            d.save(tpl)

            xlsx = os.path.join(td, 'data.xlsx')
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append(['姓名', '编号', '部门'])
            ws.append(['张三', 'A01', '财务部'])
            ws.append(['李四', 'A02', '人事部'])
            wb.save(xlsx)

            out_dir = os.path.join(td, 'out')
            results, outputs = mail_merge_ops.batch_mail_merge_docx(tpl, xlsx, out_dir, filename_col='姓名')
            self.assertEqual(len(results), 2)
            self.assertEqual(len(outputs), 2)
            self.assertTrue(all(r.status == 'ok' for r in results))

            out_doc = docx.Document(os.path.join(out_dir, 'template_张三.docx'))
            self.assertIn('尊敬的 张三：您的编号为 A01。', out_doc.paragraphs[0].text)
            self.assertEqual(out_doc.tables[0].cell(0, 1).text, '财务部')

    def test_extract_zip_utf8_and_zip_slip_guard(self):
        import zipfile

        with tempfile.TemporaryDirectory() as td:
            zpath = os.path.join(td, 'test.zip')
            with zipfile.ZipFile(zpath, 'w') as zf:
                zf.writestr('子目录/说明.txt', '你好青雁'.encode('utf-8'))

            out_dir = os.path.join(td, 'extracted')
            files = archive_ops.extract_zip_utf8(zpath, out_dir)
            self.assertEqual(len(files), 1)
            self.assertTrue(files[0].endswith(os.path.join('子目录', '说明.txt')))
            self.assertEqual(Path(files[0]).read_text(encoding='utf-8'), '你好青雁')

            bad_zip = os.path.join(td, 'evil.zip')
            with zipfile.ZipFile(bad_zip, 'w') as zf:
                zf.writestr('../escape.txt', b'bad')
            safe_dir = os.path.join(td, 'safe')
            escaped_files = archive_ops.extract_zip_utf8(bad_zip, safe_dir)
            self.assertEqual(escaped_files, [])
            self.assertFalse(os.path.exists(os.path.join(td, 'escape.txt')))

    def test_mail_merge_preserves_formatting_headers_nested_tables_and_reserved_names(self):
        import docx
        import openpyxl

        with tempfile.TemporaryDirectory() as td:
            tpl = os.path.join(td, 'tpl.docx')
            d = docx.Document()
            p = d.add_paragraph()
            r1 = p.add_run('客户：')
            r1.bold = True
            r2 = p.add_run('{{姓名}}')
            r2.italic = True
            r3 = p.add_run('（VIP）')
            r3.bold = True
            d.sections[0].header.paragraphs[0].text = '抬头-{{部门}}'
            outer = d.add_table(rows=1, cols=1)
            nested = outer.cell(0, 0).add_table(rows=1, cols=1)
            nested.cell(0, 0).text = '嵌套-{{部门}}'
            d.save(tpl)

            xlsx = os.path.join(td, 'rows.xlsx')
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append(['姓名', '部门'])
            ws.append(['CON', '技术部'])
            wb.save(xlsx)

            out_dir = os.path.join(td, 'out')
            results, outputs = mail_merge_ops.batch_mail_merge_docx(tpl, xlsx, out_dir, filename_col='姓名')
            self.assertEqual(len(results), 1)
            self.assertEqual(results[0].status, 'ok')
            self.assertEqual(len(outputs), 1)
            # Windows 保留名 CON 必须被安全前缀转义
            self.assertEqual(os.path.basename(outputs[0]), 'tpl__CON.docx')

            out_doc = docx.Document(outputs[0])
            self.assertEqual(out_doc.paragraphs[0].text, '客户：CON（VIP）')
            runs = out_doc.paragraphs[0].runs
            self.assertTrue(runs[0].bold)
            self.assertTrue(runs[1].italic)
            self.assertTrue(runs[2].bold)
            self.assertEqual(out_doc.sections[0].header.paragraphs[0].text, '抬头-技术部')
            self.assertEqual(out_doc.tables[0].cell(0, 0).tables[0].cell(0, 0).text, '嵌套-技术部')

    def test_archive_symlink_guard_and_pdf_merge_bookmarks(self):
        import zipfile
        import pymupdf

        with tempfile.TemporaryDirectory() as td:
            zpath = os.path.join(td, 'sym.zip')
            with zipfile.ZipFile(zpath, 'w') as zf:
                zi = zipfile.ZipInfo('evil_link')
                zi.external_attr = 0o120777 << 16
                zf.writestr(zi, b'/etc/passwd')
                zf.writestr('safe.txt', b'ok')
            out_dir = os.path.join(td, 'ext')
            files = archive_ops.extract_zip_utf8(zpath, out_dir)
            self.assertEqual([os.path.basename(p) for p in files], ['safe.txt'])
            self.assertFalse(os.path.exists(os.path.join(out_dir, 'evil_link')))

            p1 = os.path.join(td, '第一章.pdf')
            p2 = os.path.join(td, '第二章.pdf')
            for p, pages in ((p1, 1), (p2, 2)):
                doc = pymupdf.open()
                for _ in range(pages):
                    doc.new_page()
                doc.save(p)
                doc.close()
            merged = os.path.join(td, 'merged.pdf')
            out_p, total = archive_ops.pdf_merge_with_bookmarks([p1, p2], merged)
            self.assertEqual(total, 3)
            self.assertTrue(os.path.isfile(out_p))
            with pymupdf.open(out_p) as mdoc:
                toc = mdoc.get_toc()
                self.assertEqual(toc, [[1, '第一章', 1], [1, '第二章', 2]])

    def test_process_zip_utf8_and_gb18030_names(self):
        import zipfile
        from engine import ops

        with tempfile.TemporaryDirectory() as td:
            z_utf8 = os.path.join(td, 'utf8.zip')
            with zipfile.ZipFile(z_utf8, 'w') as zf:
                zf.writestr('中文目录/文档.txt', '内容'.encode('utf-8'))
            r1 = ops.process_zip(z_utf8, {'out_dir': os.path.join(td, 'o1')})
            self.assertEqual(r1.status, 'ok')
            self.assertTrue(os.path.isfile(os.path.join(td, 'o1', '中文目录', '文档.txt')))

            z_gbk = os.path.join(td, 'gbk.zip')
            gb_bytes = '中文旧包/测试.txt'.encode('gb18030')
            placeholder = b'a' * (len(gb_bytes) - 4) + b'.txt'
            with zipfile.ZipFile(z_gbk, 'w') as zf:
                zf.writestr(placeholder.decode('ascii'), b'gbk-ok')
            raw = Path(z_gbk).read_bytes().replace(placeholder, gb_bytes)
            Path(z_gbk).write_bytes(raw)
            r2 = ops.process_zip(z_gbk, {'out_dir': os.path.join(td, 'o2')})
            self.assertEqual(r2.status, 'ok')
            self.assertTrue(os.path.isfile(os.path.join(td, 'o2', '中文旧包', '测试.txt')))

    def test_ai_sandbox_allows_new_offline_engines(self):
        from engine import ai_sandbox

        for mod in (
            'engine.reconcile_ops',
            'engine.imposition_ops',
            'engine.invoice_ops',
            'engine.mail_merge_ops',
            'engine.stamp_ops',
            'engine.archive_ops',
        ):
            ai_sandbox.validate_script_ast(f'import {mod}\n')


class TestFluentScrollbarsAndUiIntegration(unittest.TestCase):
    def test_fluent_scrollbar_hover_press_and_paint(self):
        try:
            os.environ.setdefault('QT_QPA_PLATFORM', 'offscreen')
            from PySide6.QtCore import QEvent, QEventLoop, QPoint, QPointF, Qt, QTimer
            from PySide6.QtGui import QEnterEvent, QMouseEvent
            from PySide6.QtWidgets import QApplication, QLabel, QScrollArea
            from app.fluent_scrollbar import install_fluent_scrollbars
            from app.theme import Theme
        except ImportError:
            self.skipTest('PySide6 unavailable')

        app = QApplication.instance() or QApplication([])
        flt = install_fluent_scrollbars(app, Theme('light', '#0F6B6B', 1.0))

        area = QScrollArea()
        area.resize(220, 160)
        lbl = QLabel('x' * 300 + '\n' * 40)
        lbl.setFixedSize(900, 1200)
        area.setWidget(lbl)
        area.show()
        app.processEvents()

        try:
            for sb in (area.verticalScrollBar(), area.horizontalScrollBar()):
                self.assertGreater(sb.maximum(), sb.minimum())
                st = flt._state_for(sb)
                self.assertEqual(st.expand, 0.0)
                pm_idle = sb.grab()
                self.assertFalse(pm_idle.isNull())

                enter = QEnterEvent(QPointF(6, 6), QPointF(6, 6), QPointF(6, 6))
                app.sendEvent(sb, enter)
                app.processEvents()
                self.assertEqual(st.expand, 1.0)
                pm_hover = sb.grab()
                self.assertFalse(pm_hover.isNull())

                press = QMouseEvent(
                    QEvent.MouseButtonPress, QPointF(6, 6), QPointF(6, 6),
                    Qt.LeftButton, Qt.LeftButton, Qt.NoModifier,
                )
                app.sendEvent(sb, press)
                app.sendEvent(sb, QEvent(QEvent.Leave))
                app.processEvents()
                self.assertEqual(st.expand, 1.0)

                release = QMouseEvent(
                    QEvent.MouseButtonRelease, QPointF(6, 6), QPointF(6, 6),
                    Qt.LeftButton, Qt.NoButton, Qt.NoModifier,
                )
                app.sendEvent(sb, release)
                app.processEvents()
                self.assertEqual(st.expand, 0.0)
        finally:
            area.close()

    def test_ui_wiring_advanced_dialog_merge_page_and_palette(self):
        try:
            os.environ.setdefault('QT_QPA_PLATFORM', 'offscreen')
            from PySide6.QtCore import QEventLoop, QTimer
            from PySide6.QtWidgets import QApplication, QMessageBox
            from unittest import mock
            from app.advanced_tools_dialog import AdvancedToolsDialog, _DropLineEdit
            from app.command_palette import CommandPaletteDialog
            from app.main import MainWindow
        except ImportError:
            self.skipTest('PySide6 unavailable')

        app = QApplication.instance() or QApplication([])
        win = MainWindow()
        try:
            self.assertFalse(win.advanced_tools_button.icon().isNull())

            merge_page = win.pages[win.page_index_by_title['合并与拆分']]
            self.assertTrue(merge_page.acceptDrops())
            self.assertTrue(hasattr(merge_page, 'pdf_bookmarks_cb'))
            self.assertTrue(hasattr(merge_page, 'open_out_btn'))
            merge_page.listw.addItem('dummy.pdf')
            merge_page.clear_list()
            self.assertEqual(merge_page.listw.count(), 0)

            pal = CommandPaletteDialog(win)
            try:
                for kw in ('对账', '发票'):
                    pal.search_edit.setText(kw)
                    app.processEvents()
                    self.assertGreater(pal.listw.count(), 0, f'CommandPalette missing results for {kw}')
            finally:
                pal.close()

            dlg = AdvancedToolsDialog(win)
            try:
                self.assertEqual(dlg.tabs.count(), 7)
                self.assertIsInstance(dlg.rec_left, _DropLineEdit)
                with tempfile.TemporaryDirectory() as td:
                    out_file = os.path.join(td, 'ok.txt')
                    Path(out_file).write_text('ok', encoding='utf-8')
                    done_flag = {'ok': False}
                    loop = QEventLoop()

                    def _ok(path):
                        dlg._remember_output(path)
                        done_flag['ok'] = True
                        loop.quit()

                    with mock.patch.object(QMessageBox, 'warning'):
                        dlg._run_async('测试中…', lambda: out_file, _ok, '测试失败')
                        QTimer.singleShot(5000, loop.quit)
                        loop.exec()
                    self.assertTrue(done_flag['ok'])
                    self.assertEqual(dlg._last_out_dir, td)
                    self.assertFalse(dlg.open_out_btn.isHidden())
            finally:
                dlg.close()
        finally:
            win.close()

if __name__ == '__main__':
    unittest.main(verbosity=2)
