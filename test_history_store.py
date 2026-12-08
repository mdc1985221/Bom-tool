import json
import tempfile
import unittest
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import history_store as store
from bom_tool import Engine


def row(code='A', part='10uF', description='电容-0402-10uF-25V', n=5):
    return dict(code=code, part=part, footprint='SC0402', description=description,
                _sheet='生产BOM', _row=n)


class HistoryTests(unittest.TestCase):
    def test_resistor_aliases_deduplicate_and_keep_footprint_sources(self):
        with tempfile.TemporaryDirectory() as folder:
            def resistor(fp,code='A'):
                return dict(code=code,part='10K',footprint=fp,description='电阻-10K±1%-0402',_row=5)
            store.import_rows(folder,[resistor('SR0402')],'原写法.xlsx')
            event=store.import_rows(folder,[resistor('0402R')],'另一写法.xlsx')
            self.assertEqual((event['added'],event['duplicates']),(0,1))
            self.assertEqual(store.info(folder)['count'],1)
            sources=store.load(folder)['records'][0]['_sources']
            self.assertEqual([s['footprint'] for s in sources],['SR0402','0402R'])
            event=store.import_rows(folder,[resistor('R0402','B')],'冲突.xlsx')
            self.assertEqual(event['changes'][0]['other_codes'],['A'])
            self.assertEqual(store.info(folder)['conflicts'],1)

    def test_existing_alias_records_merge_without_losing_provenance(self):
        with tempfile.TemporaryDirectory() as folder:
            originals=[dict(code='A',part='10K',footprint='SR0402',description='旧描述',_sources=[{'file':'一.xlsx'}]),
                       dict(code='A',part='10K',footprint='R0402',description='第二描述',_sources=[{'file':'二.xlsx'}])]
            store.write(folder,{'records':originals,'imports':[]})
            self.assertEqual(store.info(folder)['count'],1)
            store.import_rows(folder,[dict(code='A',part='10K',footprint='0402R',description='新描述')],'三.xlsx')
            record=store.load(folder)['records'][0]
            self.assertEqual([s['file'] for s in record['_sources']],['一.xlsx','二.xlsx','三.xlsx'])
            self.assertEqual(record['_variants'][0]['description'],'第二描述')
            self.assertEqual(record['_variants'][0]['footprint'],'R0402')

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.folder = Path(self.tmp.name)

    def test_repeat_and_different_files_accumulate(self):
        first = store.import_rows(self.folder, [row(), row(n=8)], '项目一.xlsx')
        second = store.import_rows(self.folder, [row()], '项目一.xlsx')
        third = store.import_rows(self.folder, [row(part='22uF')], '项目二.xlsx')
        self.assertEqual((first['added'], first['duplicates']), (1, 1))
        self.assertEqual((second['added'], second['duplicates']), (0, 1))
        self.assertEqual(third['added'], 1)
        self.assertEqual(store.info(self.folder)['count'], 2)
        db = store.load(self.folder)
        self.assertEqual(len(db['imports']), 3)
        self.assertEqual([s['row'] for s in db['records'][0]['_sources']], [5, 8, 5])
        self.assertEqual(db['records'][0]['_sources'][2]['import_id'], 2)

    def test_conflicts_preserved_and_not_used_to_guess(self):
        store.import_rows(self.folder, [row()], '旧BOM.xlsx')
        event = store.import_rows(self.folder, [row(code='B')], '新BOM.xlsx')
        self.assertEqual(event['changes'][0]['other_codes'], ['A'])
        self.assertEqual(store.info(self.folder)['conflicts'], 1)
        self.assertEqual({r['code'] for r in store.load(self.folder)['records']}, {'A', 'B'})
        lib = [row(), row(code='B', description='电容-0402-10uF-6.3V')]
        result = Engine(lib, store.load(self.folder)['records']).check(
            dict(code='', description='', part='10uF', footprint='SC0402', refs='C1', quantity=1))
        self.assertEqual(result.output['code'], 'NA')

    def test_same_file_conflict_reports_both_sides(self):
        event = store.import_rows(self.folder, [row(), row(code='B')], '混合.xlsx')
        self.assertEqual(event['conflicts'], 2)
        self.assertEqual(event['changes'][0]['other_codes'], ['B'])
        self.assertEqual(event['changes'][1]['other_codes'], ['A'])

    def test_description_change_does_not_erase_original(self):
        store.import_rows(self.folder, [row(description='此前描述')], '旧.xlsx')
        event = store.import_rows(self.folder, [row(description='新版描述')], '新.xlsx')
        self.assertEqual(event['description_changed'], 1)
        self.assertEqual(event['changes'][0]['previous_descriptions'], ['此前描述'])
        sources = store.load(self.folder)['records'][0]['_sources']
        self.assertEqual([s['description'] for s in sources], ['此前描述', '新版描述'])
        self.assertEqual(event['changes'][0]['sources'][0]['sheet'], '生产BOM')

    def test_migrate_legacy_and_clear_does_not_restore_it(self):
        old = json.dumps([row()], ensure_ascii=False)
        (self.folder / 'history.json').write_text(old, encoding='utf-8')
        self.assertEqual(store.info(self.folder)['count'], 1)
        store.import_rows(self.folder, [row(code='B')], '新.xlsx')
        self.assertEqual(store.info(self.folder)['count'], 2)
        self.assertEqual((self.folder / 'history.json').read_text(encoding='utf-8'), old)
        store.clear(self.folder)
        self.assertEqual(store.info(self.folder), dict(count=0, conflicts=0, imports=[]))

    def test_concurrent_imports_do_not_lose_events(self):
        with ThreadPoolExecutor(max_workers=4) as pool:
            events = list(pool.map(lambda n: store.import_rows(self.folder, [row(part=f'{n}uF')], f'{n}.xlsx'), range(8)))
        self.assertEqual(len({e['id'] for e in events}), 8)
        self.assertEqual(store.info(self.folder)['count'], 8)

    def test_corrupt_store_is_not_overwritten(self):
        target = self.folder / 'history_store.json'
        target.write_text('broken', encoding='utf-8')
        with self.assertRaises(ValueError):
            store.import_rows(self.folder, [row()], '新.xlsx')
        self.assertEqual(target.read_text(encoding='utf-8'), 'broken')


if __name__ == '__main__':
    unittest.main()
