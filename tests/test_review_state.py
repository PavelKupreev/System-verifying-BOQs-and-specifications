import io
import unittest
import openpyxl
from checker import compare,read_vor
from excel_session import ExcelSession,inspect_excel,export_excel
from review_state import accept,clear,read_registry
from corrections import attach_plans
import test_generic


class ReviewStateTests(unittest.TestCase):
    def fixture(self):
        data=test_generic.workbook();excel=ExcelSession(data,'test',inspect_excel(data))
        source={'filename':'test','records':[test_generic.GenericTests().product()]}
        return excel,source

    def report(self,excel,source):
        report=compare(source,read_vor(excel.original,excel.patches));excel.annotate(report);attach_plans(report,excel);return report

    def test_accept_export_reload_clear(self):
        excel,source=self.fixture();report=self.report(excel,source)
        accept(excel,report['items'][0]);report=self.report(excel,source)
        self.assertEqual(report['items'][0]['status'],'accepted');self.assertFalse(report['bulk_plan']['changes'])
        self.assertTrue(excel.marks['ВОР']['D4'].startswith('restore:'))
        self.assertEqual(excel.marks['ВОР']['A4'],'verified')
        data=export_excel(excel.original,excel.patches,excel.marks)
        again=ExcelSession(data,'saved',inspect_excel(data));report=self.report(again,source)
        self.assertEqual(report['items'][0]['status'],'accepted')
        self.assertEqual(again.cell('ВОР','D4')['value'],3)
        clear(again);report=self.report(again,source)
        self.assertEqual(report['items'][0]['status'],'difference');self.assertFalse(read_registry(again))
        book=openpyxl.load_workbook(io.BytesIO(export_excel(again.original,again.patches,again.marks,False)))
        self.assertIsNone(book['ВОР']['Z1'].value);self.assertNotEqual(book['ВОР']['A4'].fill.fgColor.rgb,'FFC6EFCE')

    def test_changed_input_requires_review_again(self):
        excel,source=self.fixture();accept(excel,self.report(excel,source)['items'][0])
        source['records'][0]['area']=9;source['records'][0]['measurements'][0]['value']=9
        self.assertNotEqual(self.report(excel,source)['items'][0]['status'],'accepted')

    def test_existing_z_is_not_overwritten(self):
        excel,source=self.fixture();excel.sheet('ВОР')['cells']['Z1']={'kind':'text','value':'Пользовательские данные'}
        with self.assertRaises(ValueError):accept(excel,self.report(excel,source)['items'][0])
        clear(excel);self.assertEqual(excel.cell('ВОР','Z1')['value'],'Пользовательские данные')

    def test_accept_keeps_blue_auto_changes(self):
        excel,source=self.fixture();excel.auto_cells={'ВОР':{'D4'}}
        accept(excel,self.report(excel,source)['items'][0]);self.report(excel,source)
        self.assertEqual(excel.marks['ВОР']['D4'],'auto_changed')

    def test_manual_change_stays_blue_after_acceptance(self):
        excel,source=self.fixture()
        excel.edit('ВОР','D4',{'kind':'number','value':8},manual=True)
        self.assertEqual(excel.marks['ВОР']['D4'],'manual_changed')
        accept(excel,self.report(excel,source)['items'][0]);self.report(excel,source)
        self.assertEqual(excel.marks['ВОР']['D4'],'manual_changed')
        self.assertEqual(excel.marks['ВОР']['A4'],'verified')
        saved=export_excel(excel.original,excel.export_patches(),excel.marks)
        book=openpyxl.load_workbook(io.BytesIO(saved))
        self.assertEqual(book['ВОР']['D4'].fill.fgColor.rgb,'FFBFE5FF')
        self.assertEqual(book['ВОР']['A4'].fill.fgColor.rgb,'FFC6EFCE')
        excel.edit('ВОР','D4',{'kind':'number','value':3},manual=True)
        self.assertNotIn('D4',excel.manual_cells['ВОР'])
