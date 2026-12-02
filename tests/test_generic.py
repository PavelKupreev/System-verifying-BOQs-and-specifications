import copy
import io
import unittest
import openpyxl

from checker import compare, read_vor
from corrections import plan_for_item
from excel_session import ExcelSession, inspect_excel
from table_schema import schema_records, row_mark, mark_key, direction


def table(rows,title='Спецификация решеток лотков',tid='t1',context=None):
    info={'id':tid,'page':1,'title':title,'rows':rows,'bbox':[0,0,100,100],'warnings':[]}
    return info,schema_records(info,[[0,i*10,100,(i+1)*10] for i in range(len(rows))],lambda b:b[:],context)


def workbook():
    b=openpyxl.Workbook();s=b.active;s.title='ВОР'
    s.append(['№','Наименование работ','Ед. изм.','Объем работ','Формула расчета'])
    s.append(['Решетки лотков']);s.append([1,'Монтаж решеток РВ-1, РВ-2','м2',20,20])
    s.append([2,'РВ-1 Решетка водоприемная 500х1000х180 мм','шт',3,3])
    s.append(['Внутренняя отделка потолков']);s.append(['Тип П1 (12 м2)'])
    s.append([3,'Окраска матовой краской 2 слоя','м2',12,12])
    s.append(['Внутренняя отделка стен']);s.append(['Тип П1 (20 м2)'])
    s.append([4,'Окраска матовой краской 2 слоя','м2',20,20])
    data=io.BytesIO();b.save(data);return data.getvalue()


class GenericTests(unittest.TestCase):
    def product(self):
        return table([['Спецификация'],['Марка','Наименование','Кол-во, шт'],['РВ-1','Решетка водоприемная 500х1000х180 мм','4']])[1][0]

    def test_marks_preserve_suffix_and_ignore_summary(self):
        self.assertEqual(row_mark('Металлическая решетка РМ2. Настил'),'РМ2')
        self.assertEqual(row_mark('РП-1.2 Решетка'),'РП-1.2')
        self.assertEqual(row_mark('Монтаж РМ1 - РМ7:'),'')
        self.assertEqual(row_mark('ЛВ1, ЛВ2'),'')
        self.assertNotEqual(mark_key('РП-1'),mark_key('РП-1.1'))
        self.assertNotEqual(mark_key('ПК-2.3*'),mark_key('ПК-2.3'))

    def test_products_units_and_auto_changes(self):
        data=workbook();w=read_vor(data);r=self.product()
        item=compare({'filename':'test','records':[r]},w)['items'][0]
        self.assertEqual(item['group']['header_row'],4)
        self.assertEqual(item['quantities'][0]['delta'],-1)
        self.assertEqual(item['composition'][0]['status'],'match')
        e=ExcelSession(data,'test.xlsx',inspect_excel(data));plan=plan_for_item(item,e)
        self.assertEqual({c['cell'] for c in plan['changes']},{'D4','E4'})
        e.apply_plan(plan);e.annotate(compare({'filename':'test','records':[r]},read_vor(data,e.patches)))
        self.assertEqual(e.marks['ВОР']['D4'],'auto_changed');self.assertEqual(e.marks['ВОР']['A4'],'verified')
        r['unit']='м2';r['measurements'][0]['unit']='м2'
        item=compare({'filename':'test','records':[r]},w)['items'][0]
        self.assertEqual(item['quantities'][0]['status'],'review');self.assertFalse(plan_for_item(item,e)['changes'])

    def test_finishing_preserves_numbered_lines_and_direction(self):
        _,records=table([['Ведомость отделки потолков'],['Поз.','Наименование помещений','Тип отделки','Площадь, м²'],
            ['П1','Коридор','Подвесная система:\n1.Окраска матовой краской 2 слоя','12']],title='Ведомость отделки потолков')
        self.assertEqual(len(records[0]['elements']),1);self.assertFalse(records[0]['warnings'])
        item=compare({'filename':'test','records':records},read_vor(workbook()))['items'][0]
        self.assertEqual(item['group']['header_row'],6)
        self.assertEqual(item['status'],'match')

    def test_multiple_measures_remain_distinct(self):
        _,records=table([['Швы'],['Наименование','Длина, м','Площадь, м2'],['Шуманет 4 мм','100','10']],title='Ведомость шумоизоляционных швов')
        self.assertEqual(records[0]['area'],10)
        self.assertEqual([m['unit'] for m in records[0]['measurements']],['м','м2'])

    def test_missing_quantity_is_not_silently_dropped(self):
        info,records=table([['Спецификация'],['Марка','Наименование','Кол-во, шт'],['РВ-1','Решетка',''],['РВ-2','','3']])
        self.assertEqual(len(records),1);self.assertIsNone(records[0]['area']);self.assertTrue(records[0]['warnings'])
        self.assertIn('4',info['warnings'][0])

    def test_assembly_continues_across_columns_and_exact_marks(self):
        context={};title='Спецификация заполнений витражей'
        _,records=table([['Спецификация'],['Марка','Наименование','Кол-во, шт'],['Вн-1.1 (1000х2000 (h)) - 2 шт',None,None],['ПК-1','Панель 8 мм','4']],title,context=context)
        _,more=table([['Спецификация'],['Марка','Наименование','Кол-во, шт'],['ПК-1*','Панель 10 мм','1']],title,tid='t2',context=context)
        self.assertEqual(more,[]);r=records[0];self.assertEqual(len(r['elements']),2);self.assertEqual(r['area'],4)
        work={'text':'Вн-1.1 (1000х2000 (h)) - 2 шт:\nПК-1 Панель 8 мм Кол-во, шт - 4\nПК-1* Панель 10 мм Кол-во, шт - 1',
              'row':2,'cell':'D2','text_cell':'B2','unit':'м2','quantity':4,'formula':None}
        group={'sheet':'ВОР','header_row':2,'header_cell':'A2','direction':direction(title),'section':'','type':'Вн-1.1','record_kind':'assembly','assembly':r['assembly'],'works':[work]}
        item=compare({'filename':'test','records':records},{'warnings':[],'groups':[group]})['items'][0]
        self.assertEqual(item['status'],'match')
        group['works'][0]['text']=work['text'].replace('Кол-во, шт - 1','Кол-во, шт - 3')
        item=compare({'filename':'test','records':records},{'warnings':[],'groups':[group]})['items'][0]
        self.assertEqual(item['status'],'difference');self.assertEqual(item['quantities'][1]['delta'],2)

    def test_unknown_tables_and_missing_marks_are_reported(self):
        r=self.product();r['type']='РВ-1.1'
        report=compare({'filename':'test','records':[r],'tables':[{'id':'other','title':'Новый шаблон'}]},read_vor(workbook()))
        self.assertIsNone(report['items'][0]['group']);self.assertEqual(report['table_coverage'][0]['status'],'unparsed')
        self.assertTrue(report['warnings'])

    def test_manual_different_mark_is_not_green(self):
        r=self.product();r['type']='РВ-1.1';r['area']=3;r['measurements'][0]['value']=3;r['manual_group']={'sheet':'ВОР','row':4}
        item=compare({'filename':'test','records':[r]},read_vor(workbook()))['items'][0]
        self.assertEqual(item['group']['header_row'],4);self.assertEqual(item['status'],'review')

    def test_schema_override_works_without_known_headers(self):
        info={'id':'t1','page':1,'title':'Нестандартная ведомость','rows':[['Код','Материал','Всего'],['РВ-1','Решетка','12']],
              'bbox':[0,0,100,100],'warnings':[],'direction_override':'Решетки лотков',
              'schema_override':{'header':0,'name':1,'mark':0,'note':None,'unit':None,'designation':None,'layers':False,'measures':{2:('Объём','шт')}}}
        rows=schema_records(info,[[0,0,100,10],[0,10,100,20]],lambda b:b)
        self.assertEqual(rows[0]['area'],12);self.assertEqual(rows[0]['direction'],'Решетки лотков')


if __name__=='__main__':unittest.main()
