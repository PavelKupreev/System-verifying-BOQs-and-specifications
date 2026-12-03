import unittest
import io
import zipfile
from unittest.mock import patch
from pdf_batch import identify,accumulate,source_page,export_batch
from excel_session import section_ranges


class BatchTests(unittest.TestCase):
    def test_same_page_numbers_have_distinct_ids_and_references(self):
        raw={'filename':'a','tables':[{'id':'t','page':1}], 'records':[{'id':'r','table_id':'t','page':1,'elements':[{'table_id':'t'}],'source_parts':[{'table_id':'t'}]}],'pages':[{'number':1}],'warnings':[]}
        a=identify(raw,1,{'filename':'a.pdf','page':1});b=identify(raw,2,{'filename':'b.pdf','page':1})
        merged=accumulate(a,b,2)
        self.assertEqual(len({t['id'] for t in merged['tables']}),2)
        self.assertEqual(merged['records'][1]['source_parts'][0]['table_id'],'s2-t')
        self.assertEqual(len(accumulate(merged,b,2)['records']),2)
        self.assertEqual(raw['records'][0]['id'],'r')

    def test_image_routes_to_original_page(self):
        session={'pdf_files':[{'data':b'a'},{'data':b'b'}],'pdf_pages':[{'file':0,'page':1},{'file':1,'page':3}]}
        data,ref=source_page(session,2)
        self.assertEqual((data,ref['page']),(b'b',3))
        with self.assertRaises(ValueError):source_page(session,0)

    def test_export_uses_each_original_document(self):
        result={'tables':[{'page':1},{'page':2}],'records':[{'page':1},{'page':2}],'pages':[{'number':1},{'number':2}]}
        with patch('pdf_batch.export_zip',return_value=b'zip') as export:
            data=export_batch(result,[{'data':b'a'},{'data':b'b'}],[{'file':0,'page':2,'filename':'a.pdf'},{'file':1,'page':1,'filename':'b.pdf'}])
        self.assertEqual([c.args[1] for c in export.call_args_list],[b'a',b'b'])
        self.assertEqual([c.args[0]['records'][0]['page'] for c in export.call_args_list],[2,1])
        self.assertEqual(len(zipfile.ZipFile(io.BytesIO(data)).namelist()),2)

    def test_flashing_heading_in_b(self):
        sheet={'rows':5,'cells':{}}
        for cell,value in {'B1':'Наименование работ','A2':'Кровли','A3':338,'B3':'Отливы','B4':'ОТ-1 Отлив','C4':'м','D4':10,'A5':'Стены'}.items():sheet['cells'][cell]={'value':value}
        sections=section_ranges(sheet)
        self.assertEqual([(s['name'],s['start'],s['end']) for s in sections],[('Кровли',2,2),('Отливы',3,4),('Стены',5,5)])
