import copy
import io
import openpyxl
import unittest

from checker import compare,read_vor
from corrections import plan_for_item,replacements,attach_plans
from excel_session import ExcelSession,inspect_excel,export_excel
from test_excel_session import fixture


class CorrectionTests(unittest.TestCase):
    def session(self):
        data=fixture();return ExcelSession(data,'test.xlsx',inspect_excel(data))

    def source(self,area=9.25):
        return {'filename':'test.pdf','records':[{'id':'r1','type':'1.1','direction':'Полы','section':'Полы по фундаментной плите',
                'area':area,'warnings':[],'reviewed':True,'elements':[{'number':1,'text':'Укладка пленки 200 мкм'}]}]}

    def test_green_block_and_invalidation(self):
        e=self.session();report=compare(self.source(),read_vor(e.original));e.annotate(report)
        self.assertEqual(e.marks['ВОР']['A4'],'verified');self.assertEqual(e.marks['ВОР']['A5'],'verified')
        e.edit('ВОР','D5',{'kind':'number','value':12})
        self.assertNotEqual(e.marks['ВОР'].get('A4'),'verified');self.assertNotEqual(e.marks['ВОР'].get('A5'),'verified')

    def test_batch_quantities_and_formula_preservation(self):
        e=self.session();source=self.source(9.29);report=compare(source,read_vor(e.original));attach_plans(report,e)
        plan=report['items'][0]['auto_plan'];self.assertEqual({c['cell'] for c in plan['changes']},{'A4','D5'})
        e.apply_plan(plan)
        self.assertEqual(e.cell('ВОР','A4')['value'],'Тип 1.1 (9,29 м2)')
        self.assertEqual(e.cell('ВОР','E5')['kind'],'formula')
        self.assertEqual(e.marks['ВОР']['A5'],'corrected')
        updated=compare(source,read_vor(e.original,e.patches));e.annotate(updated)
        self.assertEqual(updated['items'][0]['status'],'match');self.assertEqual(e.marks['ВОР']['A4'],'auto_changed')
        self.assertEqual(e.marks['ВОР']['D5'],'auto_changed')
        self.assertEqual(e.marks['ВОР']['A5'],'verified')
        e.annotate(updated)
        book=openpyxl.load_workbook(io.BytesIO(export_excel(e.original,e.patches,e.marks)))
        self.assertEqual(book['ВОР']['A4'].fill.fgColor.rgb,'FFBFE5FF')
        self.assertEqual(book['ВОР']['D5'].fill.fgColor.rgb,'FFBFE5FF')
        self.assertEqual(book['ВОР']['A5'].fill.fgColor.rgb,'FFC6EFCE')
        book.close()
        e.edit('ВОР','D5',{'kind':'number','value':10})
        e.annotate(compare(source,read_vor(e.original,e.patches)))
        self.assertEqual(e.marks['ВОР']['D5'],'difference')
        self.assertEqual(e.marks['ВОР']['A4'],'auto_changed')

    def test_numeric_characteristics_and_ambiguous_exclusion(self):
        e=self.session();target='Плитка керамогранитная 800х800х10 - 10 мм на клею CM 16 - 6 мм'
        e.edit('ВОР','B5',{'kind':'text','value':target})
        item={'group':{'sheet':'ВОР','header_cell':'A4'},'pdf':{'warnings':[]},'quantities':[],
              'composition':[{'element':1,'pdf':'Плитка керамогранитная 600х600х9 - 9 мм','excel':{'text_cell':'B5'},
                              'excel_component':target.split(' на клею')[0],'status':'difference','score':1,'ambiguous':False}]}
        plan=plan_for_item(item,e);self.assertEqual(len(plan['changes']),1)
        self.assertEqual(plan['changes'][0]['after']['value'],'Плитка керамогранитная 600х600х9 - 9 мм на клею CM 16 - 6 мм')
        item['composition'][0]['ambiguous']=True
        self.assertFalse(plan_for_item(item,e)['changes'])

    def test_stale_batch_is_atomic(self):
        e=self.session();r=compare(self.source(9.29),read_vor(e.original));plan=plan_for_item(r['items'][0],e)
        e.edit('ВОР','D5',{'kind':'number','value':10});before=copy.deepcopy(e.patches)
        with self.assertRaises(ValueError):e.apply_plan(plan)
        self.assertEqual(before,e.patches)

    def test_section_view_and_page_size(self):
        e=self.session();sections=e.sheets[0]['sections'];self.assertEqual(sections[0]['name'],'Полы')
        self.assertEqual(len(e.view('ВОР',1,2)['rows']),2)
        view=e.view('ВОР',1,1,sections[0]['id'],True)
        self.assertEqual(view['start'],2);self.assertEqual(len(view['rows']),4)

    def test_units_are_not_silently_converted(self):
        changes,skips=replacements('Пленка 200 мкм','Пленка 2 мм')
        self.assertFalse(changes);self.assertTrue(skips)
        changes,skips=replacements('Заведение на стену 100 мм, толщина 4 мм','Толщина 5 мм, заведение на стену 100 мм')
        self.assertFalse(changes);self.assertTrue(skips)


if __name__=='__main__':unittest.main()
