import tempfile
import unittest
from pathlib import Path
from templates import read_templates, save_template, resolve_template, auto_apply_templates
from excel_session import ExcelSession, inspect_excel
from test_generic import workbook


class TemplateTests(unittest.TestCase):
    rows=[['Таблица'],['Марка','Состав','Площадь, м²','Примечание'],['К1','Слой','12','']]
    settings={'header':2,'mark':0,'name':1,'volume':2,'note':3,'unit':'м2','direction':'Кровли','layers':True}

    def test_persistence_update_and_reordered_columns(self):
        with tempfile.TemporaryDirectory() as folder:
            path=Path(folder)/'templates.json'
            save_template('Кровли',self.settings,self.rows,path)
            saved=read_templates(path)
            self.assertEqual(len(saved),1)
            result=resolve_template(saved[0],[['Примечание','ПЛОЩАДЬ, м²','марка','Состав'],['','12','К1','Слой']])
            self.assertEqual(result['settings']['header'],1)
            self.assertEqual([result['settings'][r] for r in ['mark','name','volume','note']],[2,3,1,0])
            self.assertFalse(result['warnings'])
            save_template('кровли',{**self.settings,'unit':'м3'},self.rows,path)
            self.assertEqual(len(read_templates(path)),1);self.assertEqual(read_templates(path)[0]['unit'],'м3')

    def test_unknown_headers_warn_and_duplicates_fail(self):
        with tempfile.TemporaryDirectory() as folder:
            t=save_template('Test',self.settings,self.rows,Path(folder)/'t.json')[0]
            result=resolve_template(t,[['Таблица'],['A','B','C','D'],['1','2','3','4']])
            self.assertEqual(len(result['warnings']),4)
            with self.assertRaises(ValueError):resolve_template(t,[['Таблица'],['Марка','Марка','Состав','Площадь, м²','Примечание'],['1','2','3','4','5']])

    def test_invalid_store_not_overwritten(self):
        with tempfile.TemporaryDirectory() as folder:
            path=Path(folder)/'t.json';path.write_text('broken')
            with self.assertRaises(ValueError):save_template('Test',self.settings,self.rows,path)
            self.assertEqual(path.read_text(),'broken')

    def test_sections_come_from_loaded_workbook(self):
        data=workbook();session=ExcelSession(data,'test.xlsx',inspect_excel(data))
        self.assertEqual(session.meta()['directions'],['Потолки','Решетки лотков','Стены'])

    def test_auto_apply_by_title_and_incompatible_headers(self):
        import copy
        source={'filename':'test.pdf','warnings':[],'records':[],
                'pages':[{'number':1,'bbox':[0,0,100,100],'width':100,'height':100}],
                'tables':[{'id':'t1','page':1,'title':'Экспликация кровель','kind':'raw','warnings':[],
                           'rows':copy.deepcopy(self.rows),'bbox':[0,0,100,30],
                           'row_boxes':[[0,i*10,100,(i+1)*10] for i in range(3)]}]}
        with tempfile.TemporaryDirectory() as folder:
            path=Path(folder)/'t.json';save_template('  ЭКСПЛИКАЦИЯ   КРОВЕЛЬ ',self.settings,self.rows,path)
            applied=auto_apply_templates(copy.deepcopy(source),['Кровли'],path)
            self.assertEqual(len(applied['records']),1);self.assertEqual(applied['records'][0]['area'],12)
            self.assertTrue(applied['tables'][0]['auto_template'])
            incompatible=copy.deepcopy(source);incompatible['tables'][0]['rows'][1][2]='Другое поле'
            skipped=auto_apply_templates(incompatible,['Кровли'],path)
            self.assertFalse(skipped['records']);self.assertTrue(skipped['warnings'])
            self.assertFalse(auto_apply_templates(copy.deepcopy(source),['Полы'],path)['records'])
            different=copy.deepcopy(source);different['tables'][0]['title']='Экспликация кровли'
            self.assertFalse(auto_apply_templates(different,['Кровли'],path)['records'])


if __name__=='__main__':unittest.main()
