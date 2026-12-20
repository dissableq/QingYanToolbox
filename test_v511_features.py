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

if __name__ == '__main__':
    unittest.main(verbosity=2)
