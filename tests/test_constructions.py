import unittest
from table_schema import schema_records, direction, row_mark, link_diagrams, assembly_header
from generic_check import embedded_components, description


def parse(rows, title, context=None, boxes=None):
    info={'id':'t1','page':1,'title':title,'rows':rows,'bbox':[0,0,100,100],'warnings':[]}
    boxes=boxes if boxes is not None else [[0,i,100,i+1] for i in range(len(rows))]
    info['row_boxes']=boxes
    return info,schema_records(info,boxes,lambda b:list(b),context)


class ConstructionTests(unittest.TestCase):
    def test_new_facade_and_skylight_directions(self):
        self.assertEqual(direction('Спецификация скатной части фонарей'),direction('Монтаж оконных фонарных остекленных покрытий'))
        self.assertEqual(direction('Спецификация стеклянных козырьков'),direction('Стеклянные козырьки'))
        self.assertEqual(direction('Ведомость панелей фасадной сетки'),direction('Монтаж фасадных алюминиевых конструкций'))
        self.assertEqual(row_mark('Монтаж стеклянных козырьков СК-1 - СК-13'),'')
        self.assertEqual(assembly_header('Вн-9.10 4390х9800 (h)) - 1 шт')['mark'],'Вн-9.10')

    def test_roof_layers_and_directions(self):
        _,r=parse([['Марка','Данные элементов покрытия, мм','Площадь, кв.м'],['К1','1. Стяжка 50 мм\n2. Утеплитель 100 мм','12']], 'Экспликация кровель')
        self.assertEqual((r[0]['direction'],r[0]['record_kind'],len(r[0]['elements'])),('Кровли','layers',2))
        self.assertEqual(direction('Наружние потолки'),'Наружные потолки')
        self.assertEqual(direction('Ведомость вертикальных лестниц'),'Вертикальные лестницы')

    def test_wall_subsections_continue(self):
        context={};header=['Марка','Описание','Площадь, м2']
        _,r=parse([header,['2. Стены внутренние','',''],['а','1. Кладка 100 мм','15']], 'Ведомость стен и перегородок',context)
        _,more=parse([header,['б','1. Кладка 200 мм','20']], 'Ведомость стен и перегородок',context)
        self.assertEqual(r[0]['direction'], 'Стены внутренние')
        self.assertEqual(more[0]['direction'],r[0]['direction'])

    def test_door_totals_not_first_floor(self):
        rows=[['Поз.','Наименование','Количество по этажам',None,'Кол.'],[None,None,'1','2',None],['1Нл','Дверь левая','2','3','5']]
        _,r=parse(rows,'Спецификация дверей')
        self.assertEqual(r[0]['area'],5)
        self.assertEqual([q['value'] for q in r[0]['floor_quantities']],[2,3])
        self.assertFalse(r[0]['warnings'])
        rows[2][-1]='6'
        self.assertTrue(parse(rows,'Спецификация дверей')[1][0]['warnings'])
        self.assertEqual(row_mark('4.1л* Дверь','Двери'),'4.1л*')

    def test_mixed_lengths_and_pieces(self):
        _,r=parse([['Марка','Описание','Длина/Кол-во, м.п./шт.'],['ОГ-1','Ограждение','12,5'],['К-1','Калитка','2 шт'],['ОГ-2','Ограждение','текст 30']], 'Ведомость ограждений')
        self.assertEqual([(x['area'],x['unit']) for x in r[:2]],[(12.5,'м'),(2,'шт')])
        self.assertIsNone(r[2]['area']);self.assertTrue(r[2]['warnings'])

    def test_internal_glazing_missing_box_and_inline_components(self):
        _,r=parse([['Марка','Наименование','Кол-во, шт'],['Вв-1.1 (1000х2000 (h)) - 2 шт','',''],['СПО-3','Стекло','4']], 'Спецификация заполнений витражей',boxes=[[0,0,100,1],None,[0,2,100,3]])
        self.assertEqual(r[0]['direction'],'Внутренние витражи')
        self.assertEqual(r[0]['area'],4);self.assertTrue(r[0]['warnings'])
        parts=embedded_components({'text':'ПК-1 Панель Кол-во, шт - 2             СПО-3 Стекло Кол-во, шт - 4','text_cell':'B2'})
        self.assertEqual([(p['mark'],p['quantity']) for p in parts],[('ПК-1',2),('СПО-3',4)])

    def test_door_execution_and_fire_rating(self):
        self.assertEqual(description('Дверь EIS60 левая',{'text':'Дверь EI60 правая'})['status'],'difference')

    def test_lintel_drawing_quantity_disagreement(self):
        _,r=parse([['Поз.','Наименование','Кол, шт'],['ПР-1','Перемычка','3']], 'Спецификация перемычек')
        t={'id':'sketch','page':1,'kind':'raw','title':'Ведомость бетонных перемычек','rows':[['Поз.','Схема сечения'],['ПР-1','(4 шт.)']],'row_boxes':[None,None],'bbox':[0,0,100,100]}
        link_diagrams({'tables':[t],'records':r},1,lambda b:list(b))
        self.assertEqual(t['kind'],'reference');self.assertFalse(r[0]['drawing_checks'][0]['matches'])
        self.assertTrue(r[0]['warnings'])
