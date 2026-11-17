import copy
import tempfile
import unittest
from pathlib import Path
import openpyxl
from bom_tool import Engine, scalar, filter_reason, merged, Result, read_table, export_file

ROOT=Path(__file__).resolve().parent
TEMPLATE=ROOT/'builtin/template.xlsx'
BOM=ROOT/'examples/原始BOM_练习.xlsx'

def row(**kw):
    d=dict(code='OLD',description='电阻-10K±1%-0402',part='10K/1%',footprint='SR0402',refs='R1',quantity=1,_row=6)
    d.update(kw);return d

class Tests(unittest.TestCase):
    def test_history_matching(self):
        lib=[dict(code='A',description='电容-0402-10uF-6.3V'),dict(code='B',description='电容-0402-10uF-25V')]
        source=row(code='',description='',refs='C1',part='10uF',footprint='SC0402')
        self.assertEqual(Engine(lib).check(source).output['code'],'NA')
        history=[dict(code='B',part='10uF',footprint='SC0402')]
        r=Engine(lib,history).check(source)
        self.assertEqual(r.output['code'],'B');self.assertIn('历史确认',r.resolution)
        self.assertEqual(Engine(lib,history+[dict(code='A',part='10uF',footprint='SC0402')]).check(source).output['code'],'NA')
        source.update(code='A',description=lib[0]['description'])
        self.assertEqual(Engine(lib,history).check(source).output['code'],'A')
        source.update(code='',description='',part='10uF/25V')
        wrong=[dict(code='A',part='10uF/25V',footprint='SC0402')]
        self.assertEqual(Engine(lib,wrong).check(source).output['code'],'NA')
    def test_missing_identity_columns_import(self):
        with tempfile.TemporaryDirectory() as tmp:
            p=Path(tmp)/'minimal.xlsx';w=openpyxl.Workbook();s=w.active
            s.append(['Reference','Quantity','Part','PCB footprint'])
            s.append(['R1',1,'10K/1%','SR0402']);s.append(['J1',1,'CONN2','CONN2'])
            w.save(p);w.close()
            data=read_table(p,('part','footprint','quantity','refs'))
            self.assertEqual(data[0]['code'],'')
            lib=[dict(code='R001',type='贴片电阻',description='电阻-10K±1%-0402'),
                 dict(code='J001',type='连接器',description='连接器-2芯',part='CONN2',footprint='CONN2')]
            results=Engine(lib).process(data)
            self.assertEqual([r.output['code'] for r in results],['R001','J001'])
            self.assertEqual(results[1].output['type'],'连接器')
            ambiguous=Engine(lib+[dict(code='R002',description='电阻-10K±1%-0402')]).check(data[0])
            self.assertEqual(ambiguous.output['code'],'NA')
            self.assertEqual(len(ambiguous.candidates),2)
    def test_selection_updates_current_description(self):
        e=Engine([dict(code='OLD',description='电阻-10K±1%-0402'),dict(code='NEW',description='电阻-10K±1%-0201',type='贴片电阻')])
        r=e.check(row(code='OLD',footprint='SR0201'))
        original=copy.deepcopy(r.original)
        e.select(r,'NEW')
        self.assertEqual(r.output['description'],'电阻-10K±1%-0201')
        self.assertEqual(r.selected_part_status,'可检查参数一致')
        self.assertEqual(r.original,original)
        self.assertTrue(r.selection_made)
        e.select(r,'NA')
        self.assertEqual(r.output['description'],'NA')
    def test_empty_bom_rows(self):
        with tempfile.TemporaryDirectory() as tmp:
            p=Path(tmp)/'blank_rows.xlsx'
            w=openpyxl.Workbook();s=w.active
            s.append(['Item','Part number','Part Type','Description','Quantity','Reference','Part','PCB footprint'])
            s.append([1,None,None,None,0,None,None,None])
            s.append([None]*8)
            s.append([2,None,None,None,1,'R1','10K','SR0402'])
            s.append([3,'CODE',None,None,1,None,None,None])
            w.save(p);w.close()
            data=read_table(p,('code','description','part','footprint','quantity','refs'))
            self.assertEqual(len(data),2)
            self.assertEqual(data[0]['refs'],'R1')
            self.assertEqual(data[0]['_row'],4)
            self.assertEqual(data[1]['code'],'CODE')
    def test_units(self):
        for t,k,n in [('4k7','R',4700),('1M2','R',1200000),('0.1µF','C',100000),('4u7','C',4700000),('100','R',100),('1.25mm','R',None),('ML624R','R',None),('电容-10uF±20-6.3V','%',20)]:self.assertEqual(scalar(t,k),n)
        for t,k,n in [('２５Ｖ','V',25),('2KV','V',2000),('2000V','V',2000),('500mV','V',.5),('４Ｋ７','R',4700)]:self.assertEqual(scalar(t,k),n)
    def test_filter(self):
        self.assertTrue(filter_reason(row(part='NC/10K')))
        self.assertTrue(filter_reason(row(refs='R1,TP2')))
        self.assertFalse(filter_reason(row(part='NCV1117')))
    def test_keyword_search(self):
        lib=[dict(code='LED001',description='发光二极管-绿色-0603',part='GREEN_LED',footprint='0603LED'),
             dict(code='LED002',description='发光二极管-红色-0805'),
             dict(code='R001',description='电阻-10K±1%-0402')]
        e=Engine(lib)
        self.assertEqual(e.search('led')['total'],2)
        self.assertEqual(e.search('绿色 0603')['items'][0]['code'],'LED001')
        self.assertEqual(e.search('led 0805')['items'][0]['code'],'LED002')
        self.assertEqual(e.search('10K 0402')['items'][0]['code'],'R001')
        self.assertEqual(e.search('')['total'],0)
        self.assertEqual(e.search('不存在关键词')['total'],0)
        self.assertEqual(e.search('LED001')['items'][0]['code'],'LED001')
    def test_unsupported_non_rc_keeps_known_code(self):
        lib=[dict(code='BEAD',description='磁珠-300Ω@100MHz-1A-0603')]
        r=Engine(lib).check(row(code='BEAD',refs='B1',part='300R@100MHz',footprint='0603L'))
        self.assertEqual(r.output['code'],'BEAD')
        self.assertEqual(r.status,'待确认')
        lib=[dict(code='FLASH',description='芯片-XM25QH256DXIQT-WSON8',part='GD25Q128ESIGR',footprint='WSON8')]
        r=Engine(lib).check(row(code='FLASH',refs='U3',part='GD25Q128ESIGR',footprint='WSON8'))
        self.assertEqual(r.output['code'],'NA')
    def test_original_code_priority(self):
        lib=[dict(code='OLD',description='电阻-10K-0402'),dict(code='NEW',description='电阻-10K±1%-0402')]
        r=Engine(lib).check(row(code='OLD',part='10K/1%',description='过时描述'))
        self.assertEqual(r.output['code'],'OLD')
        self.assertEqual(r.output['description'],'电阻-10K-0402')
        self.assertEqual(r.status,'待确认')
        lib=[dict(code='OLD',description='电阻-10K±1%-0603'),dict(code='NEW',description='电阻-10K±1%-0402')]
        r=Engine(lib).check(row(code='OLD'))
        self.assertEqual(r.output['code'],'NEW')
    def test_matching(self):
        lib=[dict(code='A',description='电阻-10K±1%-0402'),dict(code='B',description='电阻-10K±5%-0402')]
        e=Engine(lib)
        self.assertEqual(e.check(row()).output['code'],'A')
        self.assertEqual(e.check(row(part='10K')).output['code'],'NA')
        self.assertEqual(e.check(row(code='B',part='10K')).output['code'],'B')
        self.assertEqual(e.check(row(footprint='SR0201')).output['code'],'NA')
        self.assertEqual(Engine(lib+[dict(code='A',description='电阻-20K±1%-0402')]).check(row()).output['code'],'NA')
    def test_independent_audit_stages(self):
        lib=[dict(code='A',description='电阻-10K±1%-0402'),dict(code='B',description='电阻-10K±1%-0201')]
        r=Engine(lib).check(row(code='A',footprint='SR0201'))
        self.assertIn('描述一致',r.library_status)
        self.assertEqual(r.part_status,'参数冲突')
        self.assertEqual(r.standard_part_status,'参数冲突')
        self.assertEqual(r.output['code'],'A')
        self.assertIn('保留原料号',r.resolution)
        r=Engine(lib).check(row(code='A',description='旧错误文字'))
        self.assertEqual(r.library_status,'描述不一致')
        self.assertEqual(r.output['description'],lib[0]['description'])
    def test_merge_and_duplicates(self):
        rr=[Result(row(),row(code='A')),Result(row(refs='R10',_row=7),row(code='A',refs='R10',_row=7))]
        out=merged(rr);self.assertEqual(out[0]['quantity'],2);self.assertEqual(out[0]['refs'],'R1,R10')
        rr[1].output['refs']='R1'
        with self.assertRaises(ValueError):merged(rr)
        rr[1].excluded=True;self.assertEqual(len(merged(rr)),1)
        rr=[Result(row(),row(code='NA')),Result(row(),row(code='NA',refs='R2'))]
        self.assertEqual(len(merged(rr)),2)
        with self.assertRaisesRegex(ValueError,'缺少位号'):merged([Result(row(),row(refs=''))])
    def test_real_template_export(self):
        lib=read_table(ROOT/'builtin/library.xlsx',('code','description'))
        rows=read_table(BOM,('code','description','part','footprint','quantity','refs'))
        results=Engine(lib).process(rows);data=merged(results)
        self.assertEqual(len(rows),12)
        with tempfile.TemporaryDirectory() as tmp:
            path=Path(tmp)/'out.xlsx'
            n=export_file(path,TEMPLATE,'BOM',2,dict(item=1,code=2,type=3,description=4,quantity=5,refs=6,part=7,footprint=8),results,5,dict(name='NEW_BOARD_模组',board='NEW_BOARD',pcba='PCA',pcb='PCB'))
            w=openpyxl.load_workbook(path);s=w.worksheets[0]
            self.assertEqual(s['D1'].value,'=D3');self.assertEqual(s['D3'].value,'NEW_BOARD_模组');self.assertEqual(s['B4'].value,'PCB')
            self.assertEqual(s['A5'].value,3);self.assertIn('D1:F1',list(map(str,s.merged_cells.ranges)))
            self.assertEqual(w.sheetnames,['BOM','处理记录','过滤记录'])
            self.assertEqual(sum(len(d['refs'].split(',')) for d in data),sum(len(str(r.output['refs']).split(',')) for r in results if not r.excluded))
            for i in range(5,5+n):
                self.assertEqual(s.cell(i,5).data_type,'f')
                self.assertIn(f'SUBSTITUTE(F{i},",","")',s.cell(i,5).value)
                self.assertIn(f'SUBSTITUTE(F{i},"，","")',s.cell(i,5).value)
            self.assertEqual(s['E4'].value,1)
            self.assertTrue(w.calculation.fullCalcOnLoad)
            self.assertTrue(all(s.cell(i,2).data_type=='s' for i in range(5,5+n)))
            original=openpyxl.load_workbook(TEMPLATE)
            self.assertEqual(copy.copy(s['D5'].border),copy.copy(original.worksheets[0]['D5'].border))
            self.assertEqual(copy.copy(s['D5'].fill),copy.copy(original.worksheets[0]['D5'].fill))
            self.assertEqual(s['D5'].font.sz,original.worksheets[0]['D5'].font.sz)
            self.assertTrue(all(c.font.name=='宋体' for sheet in w for row in sheet for c in row if c.value is not None))
            original.close();w.close()
    def test_custom_column_formula_and_selection_record(self):
        with tempfile.TemporaryDirectory() as tmp:
            template=Path(tmp)/'template.xlsx';dest=Path(tmp)/'out.xlsx'
            w=openpyxl.Workbook();w.active.title='BOM';w.active.append(['料号','描述','用量','名称','值','封装','序号','位号']);w.save(template);w.close()
            e=Engine([dict(code='A',description='电阻-10K±1%-0402')]);r=e.check(row())
            e.select(r,'A');r.review_confirmed=True
            export_file(dest,template,'BOM',1,dict(code=1,description=2,quantity=3,type=4,part=5,footprint=6,item=7,refs=8),[r])
            w=openpyxl.load_workbook(dest)
            self.assertIn('LEN(H2)',w['BOM']['C2'].value)
            self.assertEqual(w['BOM']['A2'].value,'A')
            audit=w['处理记录'];columns={c.value:c.column for c in audit[1]}
            self.assertEqual(audit.cell(2,columns['当前选料核对']).value,'可检查参数一致')
            self.assertEqual(audit.cell(2,columns['人工核对已确认']).value,'是')
            w.close()

if __name__=='__main__':unittest.main(verbosity=2)
