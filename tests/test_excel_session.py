import io
import time
import unittest

import openpyxl
from openpyxl.styles import PatternFill

from checker import read_vor
from excel_session import ExcelSession, inspect_excel, export_excel
from jobs import bounded


def fixture():
    book=openpyxl.Workbook();sheet=book.active;sheet.title='ВОР'
    sheet.append(['№','Наименование работ','Ед. изм.','Объем работ'])
    sheet.append(['Полы.']);sheet.append(['Полы по фундаментной плите']);sheet.append(['Тип 1.1 (9,25 м2)'])
    sheet.append([1,'Укладка пленки 200 мкм','м2',9.25]);sheet['E5']='=D5*2'
    sheet['B5'].fill=PatternFill('solid',fgColor='FF12AB34')
    sheet.merge_cells('A4:E4');sheet.column_dimensions['B'].width=75
    extra=book.create_sheet('Другой лист');extra['A1']='Сохранить';extra['B1']=123
    out=io.BytesIO();book.save(out);return out.getvalue()


class ExcelSessionTests(unittest.TestCase):
    def test_accumulate_export_preserve_and_revert(self):
        data=fixture();session=ExcelSession(data,'test.xlsx',inspect_excel(data))
        session.edit('ВОР','D5',{'kind':'number','value':'9,29'})
        session.edit('Другой лист','A1',{'kind':'text','value':'=это текст'})
        session.marks={'ВОР':{'D5':'difference'}}
        exported=export_excel(data,session.patches,session.marks)
        book=openpyxl.load_workbook(io.BytesIO(exported))
        self.assertEqual(book['ВОР']['D5'].value,9.29)
        self.assertEqual(book['ВОР']['E5'].value,'=D5*2')
        self.assertEqual(book['ВОР']['B5'].fill.fgColor.rgb,'FF12AB34')
        self.assertEqual(book['ВОР'].column_dimensions['B'].width,75)
        self.assertIn('A4:E4',[str(m) for m in book['ВОР'].merged_cells.ranges])
        self.assertEqual(book['Другой лист']['A1'].data_type,'s')
        self.assertEqual(book['Другой лист']['B1'].value,123)
        self.assertEqual(book['ВОР']['D5'].fill.fgColor.rgb,'FFFFD9D9')
        plain=openpyxl.load_workbook(io.BytesIO(export_excel(data,session.patches,session.marks,False)))
        self.assertNotEqual(plain['ВОР']['D5'].fill.fgColor.rgb,'FFFFD9D9')
        session.edit('ВОР','D5',{'kind':'number','value':'9.25'})
        self.assertNotIn('D5',session.patches['ВОР'])
        with self.assertRaises(ValueError):session.edit('ВОР','B4',{'kind':'text','value':'no'})

    def test_explicit_empty_text_is_preserved(self):
        data=fixture()
        book=openpyxl.load_workbook(io.BytesIO(export_excel(data,{'Другой лист':{'A1':{'kind':'text','value':''}}},{})))
        self.assertEqual(book['Другой лист']['A1'].value,'')

    def test_checker_uses_edited_cells(self):
        data=fixture()
        result=read_vor(data,{'ВОР':{'D5':{'kind':'number','value':9.29}}})
        self.assertEqual(result['groups'][0]['works'][0]['quantity'],9.29)

    def test_worker_timeout_releases_next_job(self):
        with self.assertRaises(TimeoutError):bounded(time.sleep,10,timeout=.15)
        self.assertEqual(bounded(sum,[1,2,3],timeout=10),6)


if __name__=='__main__':unittest.main()
