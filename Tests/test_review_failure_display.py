import csv,json,sys,tempfile,unittest
from pathlib import Path
from unittest.mock import patch
sys.path.insert(0,str(Path(__file__).resolve().parents[1]))
import convert as core
import pipeline
import review_manager as review
from reports import build_excel


class Tests(unittest.TestCase):
    def test_open_error_retries_once_at_shorter_path_with_same_name(self):
        with tempfile.TemporaryDirectory() as directory:
            root=Path(directory);sub=root/'generated-first-copy';sub.mkdir()
            source=sub/'Original.docx';source.write_bytes(b'Prepared Word contents')
            worker=pipeline.WordSession.__new__(pipeline.WordSession)
            worker.workspace=root;worker.debug=pipeline.DebugLog()
            calls=[]
            def wait(_,tick):
                job=json.loads((root/'job.json').read_text())
                calls.append(job)
                self.assertEqual(Path(job['source']).read_bytes(),source.read_bytes())
                self.assertEqual(job['originalName'],source.name)
                self.assertTrue(job['referenceOnly'])
                if len(calls)==1:
                    raise pipeline.WordDocumentError('Command failed',
                        dict(wordStage='Opening temporary document',wordHResult='800A1066'))
                return {'ok':True,'audit':{}}
            worker.wait=wait
            answer=worker.export(source,root/'raw.pdf',lambda:None,reference_only=True)
            self.assertEqual(len(calls),2)
            self.assertEqual(Path(calls[1]['source']),root/source.name)
            self.assertFalse((root/source.name).exists())
            self.assertEqual(answer['audit']['wordOpenRetry']['outcome'],'Recovered')
            self.assertTrue(source.exists())

    def test_post_open_error_is_not_retried(self):
        from unittest.mock import Mock
        with tempfile.TemporaryDirectory() as directory:
            root=Path(directory);source=root/'Fixture.doc';source.write_bytes(b'Fixture')
            worker=pipeline.WordSession.__new__(pipeline.WordSession)
            worker.workspace=root;worker.debug=pipeline.DebugLog()
            worker.wait=Mock(side_effect=pipeline.WordDocumentError('Command failed',
                dict(wordStage='Exporting prepared PDF',wordHResult='800A1066')))
            with self.assertRaisesRegex(pipeline.WordDocumentError,'Command failed'):
                worker.export(source,root/'raw.pdf',lambda:None)
            worker.wait.assert_called_once()

    def test_open_retry_is_skipped_when_path_is_already_compact(self):
        from unittest.mock import Mock
        with tempfile.TemporaryDirectory() as directory:
            root=Path(directory);source=root/'Fixture.doc';source.write_bytes(b'Fixture')
            worker=pipeline.WordSession.__new__(pipeline.WordSession)
            worker.workspace=root;worker.debug=pipeline.DebugLog()
            worker.wait=Mock(side_effect=pipeline.WordDocumentError('Command failed',
                dict(wordStage='Opening temporary document',wordHResult='0x800a1066')))
            with self.assertRaises(pipeline.WordDocumentError) as failed:
                worker.export(source,root/'raw.pdf',lambda:None)
            self.assertEqual(failed.exception.audit['wordOpenRetry']['outcome'],'Skipped')
            worker.wait.assert_called_once()

    def test_word_exception_summary_keeps_actual_error_not_squiggle(self):
        text='Traceback (most recent call last):\n  File "worker.py", line 3\npipeline.WordDocumentError: System.Management.Automation.RuntimeException: Unfrozen TIME field cannot retain its saved display. at At C:\\Program\\worker.ps1:43 char:87\n\n+ ... throw message\n+             ~~~~~~~~~~~~~~~~~~~~~~\n'
        self.assertEqual(pipeline.concise_error(text),'Unfrozen TIME field cannot retain its saved display.')
        self.assertEqual(pipeline.concise_error('ValueError: Appearance changed\n'),'ValueError: Appearance changed')

    def test_missing_pdf_is_explicit_and_original_falls_back_to_retained_source(self):
        with tempfile.TemporaryDirectory() as directory:
            root=Path(directory);source=root/'Letter.doc';source.write_bytes(b'original')
            view=review.review_display_fields(source,source.with_suffix('.pdf'),(root/'missing-review.doc',root/'missing-archive.doc'),'FAILED; SOURCE RETAINED')
            self.assertEqual(view['original'],str(source));self.assertTrue(view['originalAvailable'])
            self.assertFalse(view['convertedAvailable']);self.assertEqual(view['convertedLabel'],'Not converted (no PDF)')

    def test_old_report_error_is_recovered_from_local_sidecar_without_editing_report(self):
        with tempfile.TemporaryDirectory() as directory:
            root=Path(directory);logs=root/'Logs';logs.mkdir();source=root/'Retained.doc';source.write_bytes(b'original')
            report=root/'Source [time] - review-report ERRORS.xlsx';journal=root/'rows.csvlog'
            with journal.open('w',newline='',encoding='utf-8-sig') as stream:
                writer=csv.writer(stream);writer.writerow(['Document','PDF','Outcome','Reasons for review','Review copy'])
                writer.writerow([source,source.with_suffix('.pdf'),'FAILED; SOURCE RETAINED','Document not fully converted/archived: + ~~~~~~~~~~',root/'Missing.doc'])
            build_excel(journal,report,'Review');before=report.read_bytes()
            trace='pipeline.WordDocumentError: System.Management.Automation.RuntimeException: Unfrozen DATE field cannot retain saved display. at At worker.ps1:43 char:87\n+ ~~~~~'
            (logs/'Source [time] - diagnostics ERRORS.jsonl').write_text(json.dumps({'event':'document','source':str(source),'status':'FAILED; SOURCE RETAINED','details':trace})+'\n')
            with patch.object(core,'HERE',root),patch.object(review,'DECISION_ROOT',root/'decisions'):
                rows=review.review_rows(report,report)
            self.assertEqual(len(rows),1);self.assertIn('Unfrozen DATE field',rows[0]['reason']);self.assertFalse(rows[0]['convertedAvailable'])
            self.assertTrue(rows[0]['canRecover']);self.assertFalse(rows[0]['canDecide'])
            self.assertIn('worker.ps1:43',rows[0]['detailText'])
            self.assertEqual(report.read_bytes(),before)

    def test_failed_row_with_blank_reason_is_still_in_detailed_review(self):
        with tempfile.TemporaryDirectory() as directory:
            root=Path(directory);source=root/'Retained.doc';source.write_bytes(b'original');journal=root/'rows.csvlog';report=root/'Review.xlsx'
            with journal.open('w',newline='',encoding='utf-8-sig') as stream:
                csv.writer(stream).writerows([['Document','PDF','Outcome','Reasons for review'],[source,source.with_suffix('.pdf'),'FAILED; SOURCE RETAINED','']])
            build_excel(journal,report,'Review')
            with patch.object(review,'DECISION_ROOT',root/'decisions'):rows=review.review_rows(report,report)
            self.assertEqual(len(rows),1);self.assertIn('did not complete',rows[0]['reason'])

if __name__=='__main__':unittest.main()
