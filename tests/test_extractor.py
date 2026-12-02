import io
import json
import os
import unittest
import zipfile
from unittest.mock import patch
from pathlib import Path

from extractor import csv_bytes, extract_pdf, extract_regions, number, split_elements, export_zip


class ExtractionTests(unittest.TestCase):
    def test_regions_keep_unique_ids_when_one_zone_contains_multiple_tables(self):
        def part(boxes):
            return {'tables':[{'id':f'p1-t{i}', 'bbox':b} for i,b in enumerate(boxes,1)],
                    'records':[{'id':f'p1-t{i}-r1','table_id':f'p1-t{i}'} for i in range(1,len(boxes)+1)],'warnings':[]}
        first=[0,0,10,10];second=[20,0,30,10];third=[40,0,50,10]
        with patch('extractor.extract_pdf', side_effect=[part([first]),part([second,third]),part([first])]):
            r=extract_regions(b'', 'x.pdf',1,[[0,0,1,1]]*3)
        self.assertEqual([r['id'] for r in r['records']],['p1-t1-r1','p1-t2-r1','p1-t3-r1'])
        self.assertEqual(r['tables'][0]['zones'],[1,3])
        with self.assertRaises(ValueError):extract_regions(b'','x.pdf',1,[[]])

    def test_multiline_and_dimensions_are_not_new_items(self):
        elements,warnings=split_elements('1. Плитка 800х1600х9мм\n(или аналог) – 9 мм\n2. Клей CM 16 – 6 мм')
        self.assertEqual(len(elements),2)
        self.assertIn('(или аналог)',elements[0]['text'])
        self.assertEqual(warnings,[])

    def test_missing_first_element_is_flagged(self):
        _,warnings=split_elements('Часть потерянной строки\n2. Клей\n3. Плита')
        self.assertEqual(len(warnings),2)

    def test_area_and_csv_safety(self):
        self.assertEqual(number('1 234,50'),1234.5)
        self.assertIsNone(number('12,4 / 8,2'))
        self.assertIn("'=HYPERLINK",csv_bytes([['=HYPERLINK("test")']]).decode('utf-8-sig'))

    @unittest.skipUnless(os.environ.get('VOR_TEST_PDF'),'Set VOR_TEST_PDF for real sheet integration test')
    def test_sheet25_source(self):
        data=Path(os.environ['VOR_TEST_PDF']).read_bytes()
        result=extract_pdf(data,'sheet25.pdf',[1])
        self.assertEqual(sum(t['kind']=='elements' for t in result['tables']),5)
        floor=next(r for r in result['records'] if r['direction']=='Полы' and r['type']=='1.1')
        self.assertEqual(floor['area'],9.29)
        self.assertEqual(len(floor['elements']),8)
        self.assertIn('фундаментная плита',floor['elements'][-1]['text'])
        self.assertEqual(floor['warnings'],[])
        for mark in ['2.1','14.3']:
            row=next(r for r in result['records'] if r['type']==mark and r['direction']=='Полы')
            self.assertEqual(row['elements'][0]['number'],1)
            self.assertTrue(row['elements'][0]['text'].startswith('Плитка' if mark=='2.1' else 'Линолеум'))
        stair=next(r for r in result['records'] if r['direction']=='Лестницы' and r['type']=='1')
        self.assertEqual(stair['area'],2130.85)
        self.assertEqual(len(stair['elements']),3)
        with zipfile.ZipFile(io.BytesIO(export_zip(result))) as archive:
            exported=json.loads(archive.read('data.json'))
            self.assertEqual(len(exported['records']),len(result['records']))
            self.assertTrue(archive.read('types.csv').startswith(b'\xef\xbb\xbf'))


if __name__=='__main__':unittest.main()
