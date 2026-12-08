import copy
import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
import openpyxl
import bom_web
import history_store
from bom_tool import Engine, read_table
from library_store import supplement_plan


def material(code='NEW001',desc='连接器-CONN12-12芯'):
    return dict(code=code,description=desc,type='连接器',part='CONN12',footprint='CONN12',refs='J1',quantity=1,_sheet='已确认',_row=5)


class LibraryLearningTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory();self.addCleanup(self.tmp.cleanup)
        self.folder=Path(self.tmp.name)
        self.old_config=bom_web.CONFIG_DIR;self.old_state=copy.deepcopy(bom_web.STATE)
        bom_web.CONFIG_DIR=self.folder
        self.source=self.folder/'original.xlsx'
        w=openpyxl.Workbook();s=w.active;s.title='MASTER'
        s.append(['企业总表',None,'标题保留']);s.append(['物料编码','物料描述','品牌'])
        s.append(['OLD','电阻-10K±1%-0402','品牌保留']);s['C3'].font=openpyxl.styles.Font(bold=True)
        w.create_sheet('其他页')['A1']='原内容';w.save(self.source);w.close()
        self.original_bytes=self.source.read_bytes()
        bom_web.STATE.clear();bom_web.STATE.update(paths={'library':str(self.source)},library=read_table(self.source,('code','description')),results=[])

    def tearDown(self):
        bom_web.CONFIG_DIR=self.old_config;bom_web.STATE.clear();bom_web.STATE.update(self.old_state)

    def test_new_material_persists_and_matches_after_restart(self):
        out=bom_web.import_confirmed_history([material()],'确认过.xlsx')
        self.assertEqual(out['event']['library']['added'],1)
        self.assertEqual(out['library']['count'],2)
        saved=Path(bom_web.STATE['paths']['library']);self.assertNotEqual(saved,self.source)
        w=openpyxl.load_workbook(saved);self.assertEqual(w['MASTER']['C3'].value,'品牌保留')
        self.assertTrue(w['MASTER']['C3'].font.bold);self.assertEqual(w['其他页']['A1'].value,'原内容');w.close()
        self.assertEqual(self.source.read_bytes(),self.original_bytes)
        bom_web.STATE.clear();bom_web.STATE.update(paths={},results=[])
        bom_web.load_defaults()
        self.assertEqual(len(bom_web.STATE['library']),2)
        source=material();source.update(code='',description='')
        result=Engine(bom_web.STATE['library'],history_store.load(self.folder)['records']).check(source)
        self.assertEqual(result.output['code'],'NEW001')
        self.assertEqual(result.output['description'],'连接器-CONN12-12芯')
        new=next(d for d in bom_web.STATE['library'] if d['code']=='NEW001')
        self.assertEqual((new['type'],new['part'],new['footprint']),('连接器','CONN12','CONN12'))

    def test_repeat_does_not_duplicate_master_or_rewrite_it(self):
        bom_web.import_confirmed_history([material()],'确认.xlsx');saved=bom_web.STATE['paths']['library']
        out=bom_web.import_confirmed_history([material()],'再次.xlsx')
        self.assertEqual(out['event']['library']['added'],0)
        self.assertEqual(out['event']['library']['existing'],1)
        self.assertEqual(bom_web.STATE['paths']['library'],saved)
        self.assertEqual(len(bom_web.STATE['library']),2)
        self.assertEqual(len(history_store.load(self.folder)['imports']),2)

    def test_missing_or_merged_specs_can_supplement_without_learning_pair(self):
        items=[dict(code='NO-PAIR',description='已确认物料'),material('MERGED')]
        items[1].update(part='CONN12 | CONN14',footprint='FP12 | FP14')
        out=bom_web.import_confirmed_history([],'合并BOM.xlsx',master_rows=items)
        self.assertEqual(out['event']['library']['added'],2)
        self.assertEqual(out['event']['library']['mapping_skipped'],2)
        self.assertEqual(out['count'],0)
        self.assertEqual(out['event']['added'],0)
        self.assertIn('NO-PAIR',[d['code'] for d in bom_web.STATE['library']])

    def test_existing_description_conflict_never_overwrites(self):
        out=bom_web.import_confirmed_history([material('OLD','连接器-错误描述')],'冲突.xlsx')
        self.assertEqual(out['event']['library']['conflicts'],1)
        self.assertEqual(bom_web.STATE['library'][0]['description'],'电阻-10K±1%-0402')
        self.assertEqual(out['event']['library']['changes'][0]['result'],'总表描述冲突，未覆盖')
        self.assertFalse((self.folder/'settings.json').exists())

    def test_incoming_duplicate_code_conflict_and_missing_description_skip(self):
        entries=[material('CONFLICT','连接器-12芯'),material('CONFLICT','连接器-14芯'),material('EMPTY',''),material('NA','连接器')]
        additions,report=supplement_plan(bom_web.STATE['library'],entries)
        self.assertEqual(additions,[])
        self.assertEqual((report['conflicts'],report['skipped']),(1,1))

    def test_shared_code_variants_keep_all_specs_without_duplicate_identity(self):
        first=material();second=material();second.update(part='CONN12_B',footprint='CONN12_B')
        out=bom_web.import_confirmed_history([first,second],'多规格.xlsx')
        self.assertEqual(out['event']['library']['added'],1)
        self.assertEqual(history_store.info(self.folder)['count'],2)
        self.assertEqual(bom_web.STATE['library'][-1]['footprint'],'CONN12 | CONN12_B')

    def test_literal_text_and_leading_zero_code(self):
        out=bom_web.import_confirmed_history([material('000123','=literal description')],'文本.xlsx')
        new=read_table(bom_web.STATE['paths']['library'],('code','description'))[-1]
        self.assertEqual(new['code'],'000123');self.assertEqual(new['description'],'=literal description')

    def test_master_save_failure_rolls_back_history_and_keeps_old_master(self):
        history_store.import_rows(self.folder,[material('BEFORE')],'之前.xlsx')
        before=history_store.load(self.folder)
        with patch.object(bom_web,'remember',side_effect=OSError('disk full')):
            with self.assertRaises(OSError):bom_web.import_confirmed_history([material()],'新.xlsx')
        self.assertEqual(history_store.load(self.folder),before)
        self.assertEqual(bom_web.STATE['paths']['library'],str(self.source))
        self.assertEqual(len(bom_web.STATE['library']),1)

    def test_corrupt_history_does_not_change_master(self):
        (self.folder/'history_store.json').write_text('broken',encoding='utf-8')
        with self.assertRaises(ValueError):bom_web.import_confirmed_history([material()],'新.xlsx')
        self.assertFalse((self.folder/'settings.json').exists())
        self.assertEqual(self.source.read_bytes(),self.original_bytes)

    def test_clearing_learning_does_not_remove_materials(self):
        bom_web.import_confirmed_history([material()],'新.xlsx');history_store.clear(self.folder)
        bom_web.STATE.clear();bom_web.STATE.update(paths={},results=[]);bom_web.load_defaults()
        self.assertIn('NEW001',[d['code'] for d in bom_web.STATE['library']])


if __name__=='__main__':unittest.main()
