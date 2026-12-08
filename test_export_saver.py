from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch
import openpyxl
import export_saver
import json
import threading
import urllib.request
import urllib.error
import bom_web

class ExportSaveTests(unittest.TestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory();self.addCleanup(self.temp.cleanup)
        self.root=Path(self.temp.name);self.source=self.root/'backup.xlsx'
        w=openpyxl.Workbook();w.active['A1']='保存验证';w.save(self.source);w.close()

    def test_saved_file_matches_backup_and_has_valid_workbook(self):
        dest=self.root/'中文 目录';dest.mkdir();dest=dest/'NEWbom_处理完成.xlsx'
        result=export_saver.save_copy(self.source,dest)
        self.assertTrue(result['verified']);self.assertEqual(dest.read_bytes(),self.source.read_bytes())
        w=openpyxl.load_workbook(dest);self.assertEqual(w.active['A1'].value,'保存验证');w.close()

    def test_zero_byte_destination_replaced_by_valid_workbook(self):
        target=self.root/'empty.xlsx';target.write_bytes(b'')
        export_saver.save_copy(self.source,target)
        self.assertGreater(target.stat().st_size,0);export_saver.validate(target)

    def test_invalid_source_never_damages_existing_destination(self):
        target=self.root/'existing.xlsx';target.write_bytes(self.source.read_bytes());before=target.read_bytes()
        self.source.write_bytes(b'')
        with self.assertRaises(ValueError):export_saver.save_copy(self.source,target)
        self.assertEqual(target.read_bytes(),before)

    def test_failed_replace_leaves_existing_file_intact_and_cleans_temp(self):
        target=self.root/'existing.xlsx';target.write_bytes(b'keep-original')
        with patch.object(export_saver.os,'replace',side_effect=PermissionError('file locked')):
            with self.assertRaises(PermissionError):export_saver.save_copy(self.source,target)
        self.assertEqual(target.read_bytes(),b'keep-original')
        self.assertEqual(list(self.root.glob('.bom_save_*')),[])

    def test_missing_extension_and_save_to_backup_itself(self):
        result=export_saver.save_copy(self.source,self.root/'no_extension')
        self.assertEqual(Path(result['path']).suffix,'.xlsx')
        before=self.source.read_bytes();export_saver.save_copy(self.source,self.source)
        self.assertEqual(self.source.read_bytes(),before)

    def test_save_endpoint_uses_valid_backup_and_reports_cancel_and_errors(self):
        old=bom_web.STATE.copy()
        bom_web.STATE.clear();bom_web.STATE.update(paths={},results=[],bom_name='NEWbom',last_export={'path':str(self.source)})
        server=bom_web.ThreadingHTTPServer(('127.0.0.1',0),bom_web.Handler)
        thread=threading.Thread(target=server.serve_forever,daemon=True);thread.start()
        def post():
            req=urllib.request.Request(f'http://127.0.0.1:{server.server_port}/save-export',data=b'{}',headers={'X-BOM-Token':bom_web.TOKEN,'Content-Type':'application/json'},method='POST')
            with urllib.request.urlopen(req,timeout=5) as response:return json.load(response)
        try:
            target=self.root/'NEWbom_处理完成.xlsx'
            with patch.object(export_saver,'choose_destination',return_value=target):
                response=post();self.assertTrue(response['verified'])
                self.assertEqual(target.read_bytes(),self.source.read_bytes())
            before=target.read_bytes()
            with patch.object(export_saver,'choose_destination',return_value=None):
                self.assertTrue(post()['cancelled']);self.assertEqual(target.read_bytes(),before)
            with patch.object(export_saver,'choose_destination',return_value=target),patch.object(export_saver,'save_copy',side_effect=PermissionError('locked')):
                with self.assertRaises(urllib.error.HTTPError) as caught:post()
                self.assertEqual(caught.exception.code,400)
                self.assertEqual(target.read_bytes(),before)
        finally:
            server.shutdown();server.server_close();thread.join(timeout=5)
            bom_web.STATE.clear();bom_web.STATE.update(old)

if __name__=='__main__':unittest.main()
