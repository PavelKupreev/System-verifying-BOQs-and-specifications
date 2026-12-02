import copy
import json
import os
import unittest
from pathlib import Path

from checker import compare, compare_composition, read_vor


class CheckerTests(unittest.TestCase):
    def source(self):
        return {'filename':'test.pdf','records':[{'id':'p1-t1-r1','type':'1.1','direction':'Полы',
            'section':'Полы по фундаментной плите','area':9.29,'warnings':[], 'reviewed':True,
            'elements':[{'number':1,'text':'Плитка керамогранитная 800х1600х9мм - 9 мм'},
                        {'number':2,'text':'Клей Церезит CM 16 - 6 мм'},
                        {'number':3,'text':'Ж.б. фундаментная плита'}]}]}

    def workbook(self):
        return {'warnings':[], 'groups':[{'type':'1.1','direction':'Полы','section':'Полы по фундаментной плите',
            'sheet':'ВОР','header_row':11,'header_cell':'A11','header_area':9.25,
            'works':[{'text':'Устройство плитки керамогранитной 800х1600х9мм - 9 мм на клею Церезит CM 16 - 6 мм',
            'quantity':9.25,'cell':'D12','text_cell':'B12','row':12,'unit':'м2','formula':None}]}]}

    def test_combined_glue_exclusion_and_area(self):
        item=compare(self.source(),self.workbook())['items'][0]
        self.assertEqual([c['status'] for c in item['composition']],['match','match','excluded'])
        self.assertEqual(item['quantities'][1]['delta'],-.04)
        self.assertEqual(item['status'],'difference')

    def test_changed_thickness_is_not_a_match(self):
        w=self.workbook();w['groups'][0]['works'][0]['text']=w['groups'][0]['works'][0]['text'].replace('- 6 мм','- 8 мм')
        item=compare(self.source(),w)['items'][0]
        self.assertEqual(item['composition'][1]['status'],'difference')

    def test_ambiguity_units_and_uncached_formula(self):
        w=self.workbook();w['groups'].append(copy.deepcopy(w['groups'][0]))
        self.assertIsNone(compare(self.source(),w)['items'][0]['group'])
        w=self.workbook();w['groups'][0]['works'][0].update(unit='м3',quantity=None,formula='=A1')
        q=compare(self.source(),w)['items'][0]['quantities'][1]
        self.assertEqual(q['status'],'review')
        self.assertIsNone(q['delta'])

    def test_directions_and_tolerance(self):
        w=self.workbook();stairs=copy.deepcopy(w['groups'][0]);stairs['direction']='Лестницы';w['groups'].append(stairs)
        report=compare(self.source(),w,tolerance=.04)
        self.assertEqual(report['items'][0]['status'],'match')
        self.assertEqual(len(report['unmatched_excel']),1)
        with self.assertRaises(ValueError):compare(self.source(),w,tolerance=float('nan'))

    @unittest.skipUnless(os.environ.get('VOR_TEST_XLSX'),'Set VOR_TEST_XLSX for real workbook')
    def test_actual_type_1_1(self):
        workbook=read_vor(Path(os.environ['VOR_TEST_XLSX']).read_bytes())
        source=json.loads(Path('output/sheet25/data.json').read_text(encoding='utf-8'))
        item=compare(source,workbook)['items'][0]
        self.assertEqual(item['group']['header_row'],11)
        self.assertEqual([c['status'] for c in item['composition']],['match']*7+['excluded'])
        self.assertEqual([q['delta'] for q in item['quantities']],[-.04]*7)


if __name__=='__main__':unittest.main()
