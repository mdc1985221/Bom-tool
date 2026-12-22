import tempfile
import unittest
from pathlib import Path
import openpyxl
from bom_tool import Engine
import manual_learning as ml


class ManualLearning(unittest.TestCase):
    def setUp(self):
        folder=tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.p=Path(folder.name)/'master.xlsx'
        openpyxl.Workbook().save(self.p)
        self.row=dict(refs='TVS1',quantity=1,part='DEMO4200-2C',footprint='smb-t-3p')
        self.master=dict(part='DEMO4200-2C',footprint='SMB',code='A',description='固体放电管-DEMO4200-2C-SMB')

    def learn(self,alias=False):
        target=self.p.with_name('copy.xlsx')
        ml.save(self.p,target,self.row,self.master,alias,'test')
        if target.exists():target.replace(self.p)
        return ml.read(self.p)

    def test_alias_and_repeat(self):
        self.assertEqual(Engine([self.master],manual=self.learn()).check(self.row).output['code'],'NA')
        self.learn(True)
        records=self.learn(True)
        self.assertEqual(len(records),2)
        e=Engine([self.master],manual=records)
        self.assertEqual(e.check(self.row).output['code'],'A')
        self.assertEqual(e.check(dict(self.row,footprint='OTHER')).output['code'],'NA')
        changed=dict(self.master,description='新描述')
        self.assertEqual(Engine([changed],manual=records).check(self.row).output['code'],'NA')
        self.assertEqual(Engine([],manual=records).check(self.row).candidates,[])
        other=dict(self.master,code='B')
        self.master=other
        self.assertEqual(Engine([other,dict(other,code='A')],manual=self.learn(True)).check(self.row).output['code'],'NA')

    def test_model_and_precision_conflicts(self):
        for ref,value,part,fp,desc in [
                ('BT1','BT624X+3V','BT614X','BA','电池-BT614X-3.3V'),
                ('U6','TEST1G001','TEST1G002','WSOP8','芯片-TEST1G002-WSON8'),
                ('R1','200K_1%_02','200K_5%_02','0402R','电阻-200K±5%-0402')]:
            self.row.update(part=value,footprint=fp,refs=ref)
            self.master.update(part=part,footprint=fp,description=desc)
            r=Engine([self.master],manual=self.learn(True)).check(self.row)
            self.assertEqual(r.output['code'],'NA')
            self.assertEqual(r.candidates,[self.master])
            self.assertEqual(r.status,'待确认')
