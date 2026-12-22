import copy
import tempfile
import unittest
from pathlib import Path
import openpyxl
from bom_tool import Engine, scalar, filter_reason, merged, Result, read_table, export_file, footprint_key, compare

ROOT=Path(__file__).resolve().parent
TEMPLATE=ROOT/'builtin/template.xlsx'
BOM=ROOT/'examples/原始BOM_练习.xlsx'

def row(**kw):
    d=dict(code='OLD',description='电阻-10K±1%-0402',part='10K/1%',footprint='SR0402',refs='R1',quantity=1,_row=6)
    d.update(kw);return d

class Tests(unittest.TestCase):
    def test_headerless_orcad_only_for_raw_bom(self):
        with tempfile.TemporaryDirectory() as tmp:
            path=Path(tmp)/'raw.xlsx'
            w=openpyxl.Workbook();s=w.active
            s.append([1,None,'电池','示例',1,'BT1','3V','BAT'])
            s.append([2,None,None,None,3,'TP1,5V,3.3V','NC','TPC'])
            w.save(path)
            required=('part','footprint','quantity','refs')
            rows=read_table(path,required)
            self.assertEqual([(d['_row'],d['refs'],d['part']) for d in rows],[(1,'BT1','3V'),(2,'TP1,5V,3.3V','NC')])
            for other in [('code','description'),('code','part','footprint')]:
                with self.assertRaises(ValueError):read_table(path,other)
            s['E2']='R2';s['F2']=1;w.save(path)
            with self.assertRaises(ValueError):read_table(path,required)
            s['E2']=1;s['F2']='R2'
            t=w.create_sheet('表头优先');t.append(['Reference','Quantity','PCB footprint','Value'])
            t.append(['C9',1,'0402C','1uF']);w.save(path);w.close()
            self.assertEqual(read_table(path,required)[0]['refs'],'C9')

    def test_export_removes_unused_template_rows_and_slash_spaces(self):
        from bom_tool import spec_variants
        with tempfile.TemporaryDirectory() as tmp:
            template=Path(tmp)/'template.xlsx';dest=Path(tmp)/'out.xlsx'
            w=openpyxl.Workbook();s=w.active;s.title='PCB'
            s.append(['BOM名称']);s.append(['序号','料号','描述','用量','位号','Part','封装'])
            s['C3']='PCBA';s['C4']='PCB';s.merge_cells('C1:F1')
            for rn in range(5,76):
                s.row_dimensions[rn].height=27
                for col in range(1,8):s.cell(rn,col).fill=openpyxl.styles.PatternFill('solid',fgColor='EEEEEE')
            s.merge_cells('F74:G75');s.row_dimensions[100].height=30
            w.save(template);w.close()
            records=[Result(row(),row(code='CAP',part='100nF',refs='C1')),Result(row(),row(code='CAP',part='0.1uF_5%_01_6.3V',refs='C2'))]
            mapping=dict(item=1,code=2,description=3,quantity=4,refs=5,part=6,footprint=7)
            export_file(dest,template,'PCB',2,mapping,records,start=5)
            w=openpyxl.load_workbook(dest);s=w['PCB']
            self.assertEqual(s.max_row,5)
            self.assertTrue(all(rn<=5 for rn in s.row_dimensions))
            self.assertEqual(s['F5'].value,'100nF/0.1uF_5%_01_6.3V')
            self.assertEqual(s.auto_filter.ref,'A2:G5');self.assertIn('G$5',str(s.print_area))
            self.assertEqual(str(s.merged_cells),'C1:F1');w.close()
            export_file(dest,template,'PCB',2,mapping,[],start=5)
            w=openpyxl.load_workbook(dest);self.assertEqual(w['PCB'].max_row,4);self.assertEqual(w['PCB']['C4'].value,'PCB');w.close()
        self.assertEqual(spec_variants('100nF/0.1uF_5%_01_6.3V'),['100nF','0.1uF_5%_01_6.3V'])
        self.assertEqual(spec_variants('10uF/25V'),['10uF/25V'])
        self.assertEqual(spec_variants('10K/1%'),['10K/1%'])
        r=Result(row(),row(part='10K / 1%',footprint='SR0402 / R0402'))
        self.assertEqual(merged([r])[0]['part'],'10K/1%')
        self.assertEqual(merged([r])[0]['footprint'],'SR0402/R0402')


    def test_fpc_history_variant_recommends_without_assuming_contact_direction(self):
        lib=[dict(code='FPC45',description='FPC座-45P-间距0.5mm-翻盖-立式贴装')]
        history=[dict(code='FPC45',part='FPC-0.5-45pin',footprint='FPC-0_5-45PIN')]
        source=row(code='',description='',part='FPC-45PIN-F-0_5S',footprint='fpc-0_5-45pin',refs='J13')
        r=Engine(lib,history).check(source)
        self.assertEqual(r.output['code'],'NA')
        self.assertEqual([d['code'] for d in r.candidates],['FPC45'])
        self.assertIn('接触方向',r.resolution)
        Engine(lib,history).select(r,'FPC45')
        self.assertEqual(r.output['description'],lib[0]['description'])
        for changes in (dict(part='FPC-40PIN-F-0_5S'),dict(part='FPC-45PIN-F-0_3S'),dict(footprint='FPC-0_5-45PIN-B'),dict(part='FPC-45PIN-F')):
            self.assertFalse(Engine(lib,history).check({**source,**changes}).candidates)
        self.assertEqual(Engine(lib,history).check({**source,'part':history[0]['part']}).output['code'],'FPC45')
        self.assertFalse(Engine([],history).check(source).candidates)
        conflicting=lib+[dict(code='FPC45',description='FPC座-另一描述')]
        self.assertFalse(Engine(conflicting,history).check(source).candidates)
        multiple=history+[dict(history[0],code='OTHER')]
        r=Engine(lib+[dict(lib[0],code='OTHER')],multiple).check(source)
        self.assertEqual(r.output['code'],'NA');self.assertEqual(len(r.candidates),2)

    def test_orcad_underscore_decimal_voltage(self):
        for part,value in [('10uF_20%_02_6_3V',6.3),('4.7uF_20%_02_6_3V',6.3),('10uF_20%_02_25V',25),('6_3V',6.3),('3V',3),('6.3V',6.3),('1_8V',1.8),('2kv',2000),('300mv',.3)]:
            self.assertEqual(scalar(part,'V'),value,part)
        source=row(code='CAP',description='电容-0402-Y5V-10uF±20-6.3V',part='10uF_20%_02_6_3V',footprint='0402CH',refs='C1')
        r=Engine([dict(code='CAP',description=source['description'])]).check(source)
        self.assertEqual(r.output['code'],'CAP');self.assertEqual(r.status,'保留')
        self.assertNotIn('耐压:',r.reason)


    def test_export_sheet_tab_uses_pcb_name_and_preview_works(self):
        from bom_web import preview_html
        with tempfile.TemporaryDirectory() as tmp:
            template=Path(tmp)/'template.xlsx';dest=Path(tmp)/'out.xlsx'
            w=openpyxl.Workbook();w.active.title='OLD_PROJECT';w.active.append(['料号','描述','用量','位号','Part','封装']);w.save(template);w.close()
            mapping=dict(code=1,description=2,quantity=3,refs=4,part=5,footprint=6)
            records=[Result(row(),row(code='A',part='10uF/25V',refs='C1')),Result(row(),row(code='A',part='10uF',refs='C2')),Result(row(),row(code='A',part='10uF/6.3V',refs='C3'))]
            export_file(dest,template,'OLD_PROJECT',1,mapping,records,product={'board':'NEW_PCB_V02'})
            w=openpyxl.load_workbook(dest)
            self.assertEqual(w.sheetnames,['NEW_PCB_V02','处理记录','过滤记录'])
            self.assertEqual(w.worksheets[0]['E2'].value,'10uF/25V/10uF/10uF/6.3V');w.close()
            self.assertIn('10uF/25V/10uF/10uF/6.3V',preview_html(dest,'NEW_PCB_V02',mapping,2))
            for board in ('TOO_LONG_'+'X'*31,'A/B','处理记录'):
                with self.assertRaises(ValueError):export_file(dest,template,'OLD_PROJECT',1,mapping,records,product={'board':board})
    def test_merged_specs_use_compact_slash_preserve_parameter_slashes(self):
        specs=['10uF/25V','10uF','10uF/6.3V','10uF']
        results=[Result(row(),row(code='CAP',description='电容',part=v,footprint='SC0603',refs=f'C{i}',quantity=1)) for i,v in enumerate(specs,1)]
        result=merged(results)[0]
        self.assertEqual(result['part'],'10uF/25V/10uF/10uF/6.3V')
        self.assertEqual(result['refs'],'C1,C2,C3,C4')
        self.assertEqual(result['quantity'],4)
        old=Result(row(),row(code='CAP',description='电容',part='10uF/25V | 10uF | 10uF/6.3V',refs='C5',quantity=1))
        self.assertEqual(merged([old])[0]['part'],result['part'])
        self.assertEqual(merged([Result(row(),row(part='10K/1%',refs='R1'))])[0]['part'],'10K/1%')
        self.assertTrue(Engine([]).check(row(part='NC/10K / 20K/NC')).filter_auto)
        self.assertFalse(Engine([]).check(row(part='NC/10K / 20K')).filter_auto)

    def test_explicit_rc_conflict_overrides_matching_code_description(self):
        lib=[dict(code='OLD0402',description='电阻-10K±1%-0402-1/16W'),dict(code='NEW0201',description='电阻-10K±1%-0201-1/20W')]
        source=row(code='OLD0402',description=lib[0]['description'],refs='R2,R13,R15',quantity=3,footprint='SR0201')
        original=copy.deepcopy(source)
        r=Engine(lib).check(source)
        self.assertEqual(r.output['code'],'NEW0201');self.assertEqual(r.status,'已修正')
        self.assertEqual(r.original,original)
        self.assertIn('原料号不适用',r.library_status)
        for library in (lib[:1],lib+[dict(code='OTHER0201',description=lib[1]['description'])]):
            r=Engine(library).check(source)
            self.assertEqual(r.output['code'],'NA')
            self.assertEqual(r.output['description'],'NA')
        bad_history=[dict(code='OLD0402',part='10K/1%',footprint='0201R')]
        self.assertEqual(Engine(lib[:1],bad_history).check(source).output['code'],'NA')

    def test_rc_value_tolerance_voltage_conflicts_cannot_preserve_wrong_identity(self):
        cases=[('R1','20K/1%','SR0402','电阻-10K±1%-0402','电阻-20K±1%-0402'),
               ('R7','0R','SR0402','电阻-22R±5%-0402-1/16W','电阻-0R±5%-0402-1/16W'),
               ('R1','10K/1%','SR0402','电阻-10K±5%-0402','电阻-10K±1%-0402'),
               ('C1','10uF/25V','SC0402','电容-10uF-6.3V-0402','电容-10uF-25V-0402')]
        for ref,part,fp,wrong,correct in cases:
            with self.subTest(part=part):
                source=row(code='WRONG',description=wrong,refs=ref,part=part,footprint=fp)
                self.assertEqual(Engine([dict(code='WRONG',description=wrong),dict(code='RIGHT',description=correct)]).check(source).output['code'],'RIGHT')
                self.assertEqual(Engine([dict(code='WRONG',description=wrong)]).check(source).output['code'],'NA')

    def test_standalone_nc_automatically_filtered_without_matching(self):
        for part in ('22uF/NC','100nF/NC','NC/0.1uF','nc/10K','NC','ＮＣ／０．１ｕＦ','NC/10K | 20K/NC'):
            with self.subTest(part=part):
                source=row(part=part,refs='C21',footprint='SR0402',quantity=None)
                r=Engine([]).check(source)
                self.assertTrue(r.excluded);self.assertTrue(r.filter_confirmed);self.assertTrue(r.filter_auto)
                self.assertEqual(r.original,source);self.assertEqual(r.output,source)
                self.assertEqual(r.part_status,'NC不装，跳过参数核对')
                self.assertEqual(merged([r]),[])

    def test_nc_mixed_testpoint_nets_and_bead(self):
        e=Engine([])
        for part,rr,fp in [('NC','TP1,GND1,TP2,TP3,TP4,5V,1.5V,3.3V,0.95V','TPC'),
                           ('NC/300R100MHZ_02','B1','0603L'),
                           ('nc / 300R100MHZ_02','B1','0603L'),
                           ('ＮＣ／TestPAD','TP1，GND2，+1.8V1','TEST3')]:
            source=row(part=part,refs=rr,footprint=fp,quantity=len(rr.split(',')))
            result=e.check(source)
            self.assertTrue(result.excluded and result.filter_auto and result.filter_confirmed,part)
            self.assertEqual(merged([result]),[])
            self.assertEqual(result.original,source)
            self.assertFalse(e.check(source,auto_nc=False).filter_auto)
        self.assertFalse(e.check(row(part='NC',refs='TP1,GND1,R2',footprint='TPC')).filter_auto)

    def test_nc_boundaries_and_mixed_rows_still_require_review(self):
        for part in ('NCV1117','NC7WZ14','SN74LVC1G08','NCP1117','NC123','XNC','NOFIT','DNP','DNI'):
            with self.subTest(part=part):
                r=Engine([]).check(row(part=part))
                self.assertFalse(r.filter_auto)
                if part in ('NOFIT','DNP','DNI'):
                    self.assertTrue(r.excluded);self.assertFalse(r.filter_confirmed)
        for source in (row(part='NC/10K | 10K'),row(part='10K/NC',refs='R1,TP2'),row(part='TP',refs='TP1,R1',footprint='TPC'),row(part='HOLE',refs='H1,U1',footprint='HOLE3'),row(part='MARK',refs='FID1',footprint='FID')):
            r=Engine([]).check(source)
            self.assertTrue(r.excluded);self.assertFalse(r.filter_confirmed);self.assertFalse(r.filter_auto)

    def test_automatic_testpoints_and_holes(self):
        for rr,part,fp in [('5V,1.5V,3.3V,0.95V,+1.5V1,1.8V1,2.9V1,GND','3.3V','TPC'),
                ('TP13,TP14','TestPAD','TEST3'),('H1,H2,H3,H4','HOLE2','hole40x30-c30x20'),
                ('H5,H6','HOLE2','HOLE22CIR40'),('TP1','TP','TPC'),('H1','HOLE','HOLE3')]:
            source=row(refs=rr,part=part,footprint=fp)
            r=Engine([]).check(source)
            self.assertTrue(r.excluded and r.filter_confirmed and r.filter_auto,rr)
            self.assertEqual(merged([r]),[])
            self.assertFalse(Engine([]).check(source,auto_nc=False).filter_auto)
        for rr,part,fp in [('H1,U1','HOLE2','HOLE22CIR40'),('5V,R2','3.3V','TPC'),('TP1,R2','TestPAD','TEST3'),('H1','HEADER','HOLE3'),('U1','TPS5430','TPC')]:
            self.assertFalse(Engine([]).check(row(refs=rr,part=part,footprint=fp)).filter_auto)

    def test_empty_resistor_type(self):
        for part,ref,old in [('1K','R45',None),('100K','R60',''),('0R','R79','0402R')]:
            desc=f'电阻-{part}±5%-0201-1/20W'
            e=Engine([dict(code='X',description=desc,type=None)])
            r=e.check(row(refs=ref,part=part,footprint='0201R',type=old,code='X',description=desc))
            self.assertEqual(r.output['type'],'贴片电阻')
            e.select(r,'X')
            self.assertEqual(merged([r])[0]['type'],'贴片电阻')
            self.assertEqual(r.original['type'],old)

    def test_short_power_chip(self):
        for part,fp in [('TEST9130','SOT23-6'),('TEST3420','SOT23-5'),('TEST9320','SOT23-6')]:
            d=dict(code='A',part=part+'-'+fp+'-2A',footprint=fp,description='芯片-'+part+'-'+fp+'-2A')
            source=row(code='',refs='U7',part=part,footprint=fp,description=d['description'])
            self.assertEqual(Engine([d]).check(source).output['code'],'A')
            for change in (dict(part=part+'A'),dict(part=part[:-1]),dict(footprint='SOT23'),dict(description=d['description']+'B')):
                self.assertEqual(Engine([d]).check({**source,**change}).output['code'],'NA')
            self.assertEqual(Engine([d,dict(d,code='B')]).check(source).output['code'],'NA')

    def test_r61_ambiguous_precision(self):
        engine=Engine([row(code=str(t),description=f'电阻-1K±{t}%-0402',footprint='0402R') for t in (1,5)])
        for fp in ('SR0402','R0402','0402R'):
            r=engine.check(row(refs='R61',part='1K',description='R115',code='',footprint=fp))
            self.assertEqual(len(r.candidates),2)
            self.assertEqual(r.output['code'],'NA')
            self.assertIn('已识别R0402',''.join(r.part_details))
            self.assertIn('±1%、±5%',r.resolution)
            self.assertEqual(engine.check(row(part='1K/1%',footprint=fp)).output['code'],'1')

    def test_restoring_nc_runs_normal_checks(self):
        source=row(code='',description='',refs='C21',part='NC/100nF',footprint='SR0402')
        engine=Engine([dict(code='CAP',description='电容-100nF-0402')])
        self.assertTrue(engine.check(source).filter_auto)
        restored=engine.check(source,auto_nc=False)
        self.assertFalse(restored.filter_auto)
        self.assertEqual(restored.part_status,'参数冲突')
        self.assertEqual(restored.output['code'],'NA')

    def test_resistor_alias_matching_and_cross_name_history(self):
        for size in ('01005','0201','0402','0603','0805','1206','1210','1812','2010','2512'):
            for alias in ('SR'+size,'R'+size,size+'R'):
                with self.subTest(size=size,alias=alias):
                    lib=[dict(code='A',description=f'电阻-10K±1%-{size}'),dict(code='B',description=f'电阻-10K±5%-{size}')]
                    source=row(code='',description='',part='10K/1%',footprint=alias)
                    result=Engine(lib).check(source)
                    self.assertEqual(result.output['code'],'A')
                    self.assertEqual(result.output['footprint'],alias)
                    source['part']='10K'
                    history=[dict(code='B',part='10K',footprint='SR'+size)]
                    result=Engine(lib,history).check(source)
                    self.assertEqual(result.output['code'],'B')
                    self.assertIn('历史确认',result.resolution)

    def test_resistor_alias_conflicts_and_boundaries(self):
        lib=[dict(code='A',description='电阻-10K±1%-0402'),dict(code='B',description='电阻-10K±5%-0402')]
        source=row(code='',description='',part='10K',footprint='0402R')
        history=[dict(code='A',part='10K',footprint='SR0402'),dict(code='B',part='10K',footprint='R0402')]
        self.assertEqual(Engine(lib,history).check(source).output['code'],'NA')
        for value in ('SC0402','0402C','SR0402_SPECIAL','R0402_4PAD','SOT0402','0402','SR04020'):
            self.assertNotEqual(footprint_key(value),footprint_key('SR0402'))
        self.assertEqual(footprint_key(' ｓｒ０４０２ '),'r0402')
        self.assertNotEqual(footprint_key('SR0603'),footprint_key('SR0402'))
        c=row(refs='C1',part='100nF',footprint='0402R',description='')
        bad,_=compare(c,'电容-100nF-0402')
        self.assertTrue(any('类型冲突' in detail for detail in bad))
        self.assertEqual(Engine([dict(code='CAP',description='电容-100nF-0402')]).check(c).output['code'],'NA')

    def test_non_rc_identity_rule_needs_no_repeat_confirmation(self):
        cases=[
            ('DEMO-J-012','J3','a1251awr_12_f14ma','a1251awr-12-f2ma','白插座-单排12芯-1.25mm间距-卧式贴装'),
            ('DEMO-U-485','U6','UM3085EESA_SOP8_RS485','SOP8EP-5x6-1_27','芯片-UM3085EESA - SOP8 - RS485接口转换芯片'),
            ('DEMO-U-AUDIO','U7','TCS7191CB-MH-MSOP8-3W-D','TCS7191CB','芯片-TCS7191CB-MH-MSOP8-3W-D类音频功放'),
            ('DEMO-U-DCDC','U18','RY9320-SOT23-6-2A/28V-500KHZ','SOT23-6','芯片-RY9320-SOT23-6-2A/28V-500KHZ-DCDC电源芯片'),
            ('DEMO-X-32768','X1','32.768k-12.5PF/30PPM','OSC4_69X14-SM','晶体-32.768k-12.5PF/30PPM-四脚贴片-1.4X7(MC-146)'),
            ('DEMO-X-24M','X2','24MHZ','HSX4-0302','晶体-24MHz--30ppm-20pF-四脚贴片-3.2X2.5'),
        ]
        for code,ref,part,footprint,desc in cases:
            with self.subTest(ref=ref):
                source=row(code=code,refs=ref,part=part,footprint=footprint,description=desc)
                original=copy.deepcopy(source)
                r=Engine([dict(code=code,description=desc)]).check(source)
                self.assertEqual(r.status,'保留')
                self.assertEqual(r.output['code'],code)
                self.assertEqual(r.output['description'],desc)
                self.assertEqual(r.original,original)
                self.assertEqual(r.part_status,'按原料号规则通过')
                self.assertNotIn('非阻容需人工确认',r.reason)
                self.assertIn('无需重复确认',r.resolution)

    def test_identity_rule_keeps_real_conflicts_pending(self):
        desc='芯片-XM25QH256DXIQT-WSON8'
        r=Engine([dict(code='FLASH',description=desc)]).check(row(code='FLASH',refs='U3',part='GD25Q128ESIGR',footprint='WSON8',description=desc))
        self.assertEqual(r.output['code'],'NA')
        self.assertEqual(r.status,'未匹配')
        self.assertEqual(r.part_status,'参数冲突')
        self.assertIn('型号',r.reason)
        r=Engine([dict(code='OLD',description='电阻-10K±1%-0402')]).check(row(part='20K/1%'))
        self.assertEqual(r.output['code'],'NA')
        self.assertEqual(r.status,'未匹配')
        self.assertEqual(r.part_status,'参数冲突')
        desc='连接器-12芯'
        r=Engine([dict(code='J001',description=desc)]).check(row(code='J001',description=desc,refs='J3',part='CONN12',footprint='CONN12',quantity=2))
        self.assertEqual(r.status,'待确认')
        self.assertIn('用量异常',r.resolution)

    def test_non_rc_identity_must_be_unique_and_description_must_agree(self):
        source=row(code='J001',refs='J3',part='CONN12',footprint='CONN12',description='旧描述')
        r=Engine([dict(code='J001',description='连接器-12芯')]).check(source)
        self.assertEqual(r.status,'待确认')
        self.assertNotEqual(r.part_status,'按原料号规则通过')
        r=Engine([dict(code='J001',description='连接器-12芯'),dict(code='J001',description='连接器-14芯')]).check(source)
        self.assertEqual(r.output['code'],'NA')
        self.assertEqual(r.library_status,'料号重复冲突')

    def test_value_before_history_and_identity(self):
        self.assertEqual(scalar('1000pF_10%_06_2KV','V'),2000)
        self.assertEqual(scalar('电阻-OR±5%','R'),0)
        self.assertEqual(scalar('电阻-O.25R±1%','R'),0.25)
        for ref,part,fp,desc in [('U18','TEST2G1646E-BCK0','FBGA96','芯片-TEST4G1646E-BYMA'),
                ('J5','FPC-12P_S_05P','SHD12','FPC座-10P-间距0.5mm'),
                ('BT1','BT624X+3V','BA','电池-BT614X-3V'),
                ('R129','200K_1%_02','0402R','电阻-200K±5%-0402')]:
            source=row(refs=ref,part=part,footprint=fp,description=desc)
            self.assertEqual(Engine([source],[source]).check(source).output['code'],'NA')
        old=row(refs='Q4',part='SI2301DS',footprint='SOT23-3',description='P-MOS管-SI2301DS-SOT23')
        new=dict(old,code='NEW',part='EX2035U-7',description='P-MOS管-EX2035U-7-SOT23')
        source=dict(old,part=new['part'])
        self.assertEqual(Engine([old,new],[source]).check(source).output['code'],'NEW')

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
        self.assertEqual(Engine(lib,wrong).check(source).output['code'],'B')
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
        self.assertEqual(r.output['code'],'B')
        self.assertIn('更换料号',r.resolution)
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
            self.assertEqual(w.sheetnames,['NEW_BOARD','处理记录','过滤记录'])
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
