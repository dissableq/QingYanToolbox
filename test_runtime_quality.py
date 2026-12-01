"""Async pipeline, cancellation and malformed-file regressions using disposable data."""
from pathlib import Path
import os
import tempfile
import time
import unittest
from unittest.mock import patch
import docx
from PySide6.QtCore import QEventLoop, QTimer
from PySide6.QtGui import QCloseEvent
from PySide6.QtWidgets import QApplication, QMessageBox
from app.main import MainWindow
from engine.core import FileResult, TaskSpec, BatchWorker
from engine import office_ops as office

APP = QApplication.instance() or QApplication([])


def wait_until(predicate, timeout=15):
    end=time.monotonic()+timeout
    while not predicate():
        if time.monotonic()>end: raise AssertionError('任务未在限定时间内完成')
        loop=QEventLoop(); QTimer.singleShot(10,loop.quit); loop.exec()
    APP.processEvents()


class RuntimeQualityTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory(prefix='qy_runtime_')
        self.root=Path(self.tmp.name)
        self.win=MainWindow()
        self.word=next(p for p in self.win.pages if getattr(p,'kind','')=='word')
        self.pipe=next(p for p in self.win.pages if getattr(p,'title','')=='任务流水线')
        self.patches=[patch.object(QMessageBox,n,return_value=QMessageBox.Yes)
                      for n in ('warning','information','question')]
        for p in self.patches:p.start()

    def tearDown(self):
        for p in self.win.pages:
            w=getattr(p,'worker',None)
            if w is not None and w.isRunning():w.cancel();w.wait(3000)
        APP.processEvents()
        from app.backup_dialog import BackupDialog
        with patch.object(BackupDialog, 'exec', return_value=BackupDialog.Accepted):self.win.close()
        for p in self.patches:p.stop()
        self.tmp.cleanup()

    def step(self,operation,**opts):
        self.word.restore_state({'op':operation,**opts})
        return {'page':self.word.title,'op':operation,'page_obj':self.word,
                'ui_state':self.word.capture_state()}

    def test_pipeline_split_passes_every_output_to_next_stage(self):
        path=self.root/'source.docx'; d=docx.Document()
        for i in range(3):d.add_paragraph('target '+str(i))
        d.save(path)
        self.pipe._steps=[self.step('按段落拆分',file_edit=str(path),docx_chunk=1,out_dir=str(self.root/'split')),
                          self.step('查找替换',find='target',replace='changed',out_dir=str(self.root/'final'))]
        self.pipe.run_pipeline();wait_until(lambda:self.pipe.run_btn.isEnabled())
        files=list((self.root/'final').glob('*.docx'))
        self.assertEqual(len(files),3,self.pipe.status.text())
        self.assertEqual(sorted(docx.Document(p).paragraphs[0].text for p in files),
                         ['changed 0','changed 1','changed 2'])

    def test_pipeline_keeps_unchanged_file_for_later_stage(self):
        path=self.root/'source.docx';d=docx.Document();d.add_paragraph('target');d.save(path)
        self.pipe._steps=[self.step('删除空白段落',file_edit=str(path),out_dir=str(self.root/'first')),
                          self.step('查找替换',find='target',replace='next',out_dir=str(self.root/'second'))]
        self.pipe.run_pipeline();wait_until(lambda:self.pipe.run_btn.isEnabled())
        files=list((self.root/'second').glob('*.docx'))
        self.assertEqual(len(files),1,self.pipe.status.text())
        self.assertEqual(docx.Document(files[0]).paragraphs[0].text,'next')

    def test_text_split_pipeline_processes_every_part(self):
        tool=next(p for p in self.win.pages if getattr(p,'kind','')=='text')
        source=self.root/'source.txt';source.write_text('target 1\ntarget 2\ntarget 3\n',encoding='utf-8')
        tool.restore_state({'op':'按行数拆分','file_edit':str(source),'lines_per':1,
                            'out_dir':str(self.root/'split')})
        first={'page':tool.title,'op':'按行数拆分','page_obj':tool,'ui_state':tool.capture_state()}
        tool.restore_state({'op':'查找替换','find':'target','replace':'changed',
                            'out_dir':str(self.root/'final')})
        second={'page':tool.title,'op':'查找替换','page_obj':tool,'ui_state':tool.capture_state()}
        self.pipe._steps=[first,second]
        self.pipe.run_pipeline();wait_until(lambda:self.pipe.run_btn.isEnabled())
        outputs=list((self.root/'final').glob('*.txt'))
        self.assertEqual(len(outputs),3,self.pipe.status.text())
        self.assertEqual(sorted(p.read_text(encoding='utf-8').strip() for p in outputs),
                         ['changed 1','changed 2','changed 3'])

    def test_timestamp_page_exposes_working_undo_button(self):
        tool=next(p for p in self.win.pages if getattr(p,'kind','')=='files')
        source=self.root/'timestamp.txt';source.write_bytes(b'keep')
        os.utime(source,ns=(1_650_000_000_000_000_000,1_660_000_000_000_000_000))
        before=source.stat().st_mtime_ns
        tool.restore_state({'op':'修改时间批改(固定时间)','file_edit':str(source),
                            'ts_fixed':'2026-01-02 03:04:05'})
        tool.open_out_cb.setChecked(False)
        tool.do_run();wait_until(lambda:tool.run_btn.isEnabled())
        self.assertNotEqual(source.stat().st_mtime_ns,before)
        self.assertEqual(len(tool._banner_undo_actions),1)
        self.assertFalse(tool.banner_undo_btn.isHidden())
        tool.banner_undo_btn.click()
        self.assertEqual(source.stat().st_mtime_ns,before)
        self.assertFalse(tool._banner_undo_actions)

    def test_cancel_keeps_completed_results_and_skips_remaining(self):
        calls=[]
        def process(path, options):
            calls.append(path);worker.cancel();return FileResult(path,'ok')
        worker=BatchWorker(TaskSpec('test','test',['first','second']),process,str(self.root/'records'))
        worker.start();wait_until(lambda:not worker.isRunning())
        self.assertEqual(calls,['first']);self.assertEqual(len(worker.results),1)

    def test_no_to_close_preserves_running_window(self):
        class Busy:
            def isRunning(self):return True
            def cancel(self):raise AssertionError('不应取消')
        self.word.worker=Busy()
        try:
            with patch.object(QMessageBox,'question',return_value=QMessageBox.No):
                event=QCloseEvent();self.win.closeEvent(event)
            self.assertFalse(event.isAccepted())
        finally:self.word.worker=None

    def test_global_guard_covers_gap_between_pipeline_steps(self):
        self.win._task_running=True
        self.word._start_worker(TaskSpec('test','test',['file']),lambda p,o:FileResult(p))
        self.assertIsNone(self.word.worker)
        self.win._task_running=False

    def test_header_theme_toggle_syncs_settings_and_no_emojis_in_app(self):
        settings=next(p for p in self.win.pages if getattr(p,'title','')=='全局设置')
        before=(self.win.theme.mode,self.win.theme.accent,self.win.theme.font_scale)
        try:
            self.win.theme_toggle_btn.click()
            APP.processEvents()
            expected_mode='dark' if before[0]=='light' else 'light'
            self.assertEqual(self.win.theme.mode,expected_mode)
            self.assertEqual(settings.mode_combo.currentText(),'深色' if expected_mode=='dark' else '浅色')
        finally:
            self.win.apply_theme(*before)
        for p in Path('app').rglob('*.py'):
            for ln,line in enumerate(p.read_text(encoding='utf-8').splitlines(),1):
                bad=[ch for ch in line if ord(ch)>0xFFFF]
                self.assertFalse(bad,f'{p}:{ln} contains non-BMP emoji {bad}')

    def test_home_card_badges_click_and_category_pills(self):
        home=self.win.pages[0]
        self.assertIn('Word 工具',home._cat_pills)
        home._cat_pills['Word 工具'].click()
        APP.processEvents()
        self.assertEqual(home.category.currentText(),'Word 工具')
        visible=[g for b,g,_f,_tp in home._buttons.values() if not b.isHidden()]
        self.assertTrue(visible and all(g=='Word 工具' for g in visible))
        badge=home.tool_area.cards[0].findChild(type(home._fav_title),'badge_Word 工具_查找替换')
        self.assertIsNotNone(badge)
        self.assertEqual(badge.property('role'),'badge')
        home._cat_pills['全部分类'].click()
        APP.processEvents()
        self.assertEqual(home.category.currentText(),'全部分类')
        btn,_,_,_=home._buttons[('Word 工具','查找替换')]
        btn.click()
        APP.processEvents()
        self.assertIs(self.win.stack.currentWidget(),self.word)

    def test_function_page_clear_files_result_filters_and_semantic_banner(self):
        sample=self.root/'sample.docx'
        docx.Document().save(sample)
        self.word.file_edit.setText(str(sample))
        APP.processEvents()
        self.assertEqual(self.word.run_hint.property('role'),'runHint')
        self.assertIn(self.word.run_hint.property('tone'),('ok','warn'))
        self.word.clear_files_btn.click()
        APP.processEvents()
        self.assertEqual(self.word.file_edit.text(),'')
        self.assertEqual(self.word.run_hint.property('tone'),'muted')
        self.word.on_file_done(FileResult('a.docx','ok','完成'))
        self.word.on_file_done(FileResult('b.docx','fail','失败原因'))
        self.word.on_file_done(FileResult('c.docx','skipped','跳过'))
        self.word._result_filters['fail'].click()
        APP.processEvents()
        self.assertTrue(self.word.fail_only_cb.isChecked())
        self.assertTrue(self.word.result_table.isRowHidden(0))
        self.assertFalse(self.word.result_table.isRowHidden(1))
        self.assertTrue(self.word.result_table.isRowHidden(2))
        self.word._result_filters['all'].click()
        APP.processEvents()
        self.assertFalse(any(self.word.result_table.isRowHidden(r) for r in range(3)))
        self.win.goto_page(self.win.page_index_by_title['Word 工具'])
        with patch.object(self.word,'do_run') as mocked_run:
            self.win._trigger_current_run()
            mocked_run.assert_called_once()

    def test_unified_page_initial_prompt_and_cta_accent_shift(self):
        unified=next(p for p in self.win.pages if getattr(p,'kind','')=='unified')
        self.assertIn('填写目标文件夹',unified.summary.text())
        self.assertTrue(unified.preview_btn.property('accent'))
        self.assertFalse(unified.run_btn.property('accent'))
        before_rows=unified.rules.rowCount()
        unified.add_rule({'find':'foo','replace':'bar'})
        self.assertEqual(unified.rules.rowCount(),before_rows+1)
        holder=unified.rules.cellWidget(unified.rules.rowCount()-1,2)
        holder.findChildren(type(unified.preview_btn))[0].click()
        self.assertEqual(unified.rules.rowCount(),before_rows)
        unified.completed({'rows':[{'path':'a.txt','final_path':'b.txt','name':'a.txt',
                                    'new_name':'b.txt','content':False,'directory':False,
                                    'hits':0,'error':'','note':''}]})
        self.assertTrue(unified.run_btn.property('accent'))
        self.assertFalse(unified.preview_btn.property('accent'))

    def test_bad_office_files_fail_without_changing_bytes(self):
        for extension,processor,options in [('.docx',office.docx_replace,{'find':'x','replace':'y'}),
                                           ('.xlsx',office.xlsx_replace,{'find':'x','replace':'y'}),
                                           ('.pptx',office.pptx_replace,{'find':'x','replace':'y'})]:
            p=self.root/('broken'+extension);p.write_bytes(b'PK truncated')
            worker=BatchWorker(TaskSpec('test','test',[str(p)],options),processor,str(self.root/'records'))
            worker.run()
            self.assertEqual(worker.results[0].status,'fail')
            self.assertEqual(p.read_bytes(),b'PK truncated')


if __name__=='__main__':unittest.main(verbosity=2)
