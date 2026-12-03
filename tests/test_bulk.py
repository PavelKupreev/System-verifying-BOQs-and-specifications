import copy
import unittest
from corrections import combine_plans,attach_plans
from checker import compare,read_vor
from excel_session import ExcelSession,inspect_excel
import test_corrections


class BulkTests(unittest.TestCase):
    def item(self,mark='1',value=2):
        return {'pdf':{'id':mark,'type':mark},'status':'difference','group':{'sheet':'ВОР'},'composition':[],
                'quantities':[{'cell':'D5'}],'auto_plan':{'changes':[{'sheet':'ВОР','cell':'D5','before':{'kind':'number','value':1},'after':{'kind':'number','value':value}}],'skipped':[]}}

    def test_duplicates_and_conflicts(self):
        first=self.item();same=self.item('2')
        plan=combine_plans({'items':[first,same]});self.assertEqual(len(plan['changes']),1)
        same['auto_plan']['changes'][0]['after']['value']=3
        plan=combine_plans({'items':[first,same]});self.assertFalse(plan['changes']);self.assertTrue(plan['skipped'])

    def test_match_in_other_item_blocks_shared_cell_change(self):
        first=self.item();same=self.item('2');same['status']='match';same['auto_plan']['changes']=[]
        plan=combine_plans({'items':[first,same]});self.assertFalse(plan['changes'])

    def test_bulk_can_be_applied_and_rechecked(self):
        fixture=test_corrections.CorrectionTests();e=fixture.session();source=fixture.source(9.29)
        report=attach_plans(compare(source,read_vor(e.original)),e)
        self.assertEqual(len(report['bulk_plan']['changes']),2)
        candidate=copy.deepcopy(e);candidate.apply_plan(report['bulk_plan'])
        updated=attach_plans(compare(source,read_vor(e.original,candidate.patches)),candidate)
        candidate.annotate(updated)
        self.assertEqual(updated['items'][0]['status'],'match');self.assertFalse(updated['bulk_plan']['changes'])
        self.assertEqual(candidate.marks['ВОР']['D5'],'auto_changed');self.assertFalse(e.patches)
