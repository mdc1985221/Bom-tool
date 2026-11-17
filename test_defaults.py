import tempfile
import unittest
from pathlib import Path
import bom_web

class DefaultsTests(unittest.TestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory()
        self.original=bom_web.CONFIG_DIR
        bom_web.CONFIG_DIR=Path(self.temp.name)
    def tearDown(self):
        bom_web.CONFIG_DIR=self.original
        self.temp.cleanup()
    def test_builtin_load(self):
        d=bom_web.load_defaults()
        self.assertEqual(d['warnings'],[])
        self.assertIn('内置',d['library']['name'])
        self.assertEqual(d['template']['guess']['start'],5)
        bom_web.save_preferences({'template_config':{'sheet':d['template']['guess']['sheet'],'header':2,'start':5,'mapping':{'code':2}}})
        self.assertEqual(bom_web.load_defaults()['template']['config']['mapping']['code'],2)
    def test_replacement_and_mapping_survive_restart(self):
        bom_web.remember('template','builtin/template.xlsx','我的模板.xlsx')
        bom_web.remember('library','builtin/library.xlsx','我的总表.xlsx')
        prefs=bom_web.preferences();prefs['template_config']={'sheet':'BOM','header':2,'start':5,'mapping':{'code':2}}
        bom_web.save_preferences(prefs)
        bom_web.STATE['paths']={}
        d=bom_web.load_defaults()
        self.assertEqual(d['template']['name'],'我的模板.xlsx')
        self.assertEqual(d['library']['name'],'我的总表.xlsx')
        self.assertEqual(d['template']['config']['mapping']['code'],2)
        bom_web.remember('template','builtin/template.xlsx','另一个模板.xlsx')
        self.assertNotIn('template_config',bom_web.preferences())

if __name__=='__main__':unittest.main(verbosity=2)
