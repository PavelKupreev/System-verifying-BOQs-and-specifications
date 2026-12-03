import io
import unittest
import openpyxl
import test_generic
from checker import compare,read_vor
from excel_session import ExcelSession,inspect_excel,export_excel
from review_notes import clear


class ReviewNotesTests(unittest.TestCase):
    def test_notes_update_export_and_clear_preserve_user_text(self):
        data=test_generic.workbook();excel=ExcelSession(data,'test',inspect_excel(data))
        excel.sheet('ВОР')['cells']['Y4']={'kind':'text','value':'Моя заметка'}
        record=test_generic.GenericTests().product();source={'filename':'test.pdf','records':[record]}
        excel.annotate(compare(source,read_vor(data)))
        value=excel.cell('ВОР','Y4')['value'];self.assertIn('ОШИБКА',value);self.assertIn('D4',value);self.assertTrue(value.startswith('Моя заметка'))
        self.assertNotIn('Y4',excel.patches.get('ВОР',{}))
        excel.annotate(compare(source,read_vor(data)))
        self.assertEqual(excel.cell('ВОР','Y4')['value'],value)
        saved=export_excel(data,excel.export_patches(),excel.marks)
        book=openpyxl.load_workbook(io.BytesIO(saved));self.assertEqual(book['ВОР']['Y4'].value,value)
        again=ExcelSession(saved,'test',inspect_excel(saved));clear(again)
        self.assertEqual(again.cell('ВОР','Y4')['value'],'Моя заметка')
        record['area']=3;record['measurements'][0]['value']=3
        excel.annotate(compare(source,read_vor(data)))
        self.assertEqual(excel.cell('ВОР','Y4')['value'],'Моя заметка')

    def test_formula_in_y_is_preserved(self):
        data=test_generic.workbook();excel=ExcelSession(data,'test',inspect_excel(data))
        excel.sheet('ВОР')['cells']['Y4']={'kind':'formula','value':'=1+1'}
        report=compare({'filename':'test','records':[test_generic.GenericTests().product()]},read_vor(data));excel.annotate(report)
        self.assertEqual(excel.cell('ВОР','Y4')['value'],'=1+1');self.assertTrue(any('Y4' in w for w in report['warnings']))
