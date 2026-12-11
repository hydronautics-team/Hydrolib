from pathlib import Path
import sys
import tempfile
import unittest
import openpyxl
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'tools/xlsm_merge'))
from merge import merge,Resolver,Conflict,workbook_changes
from references import References,ReferenceError

class RowMovesTests(unittest.TestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory();self.addCleanup(self.temp.cleanup)
        self.root=Path(self.temp.name)
        self.base,self.ours,self.theirs,self.out=[self.root/(x+'.xlsx') for x in ('base','ours','theirs','out')]
        w=openpyxl.Workbook();w.active.title='Parts'
        w.active.append(['Part Number','Value','Linked'])
        for p,v in [('A',10),('B',20),('C',30)]:w.active.append([p,v,None])
        other=w.create_sheet('Totals');other.append(['Part Number','Result']);other.append(['TOTAL',None])
        for path in (self.base,self.ours,self.theirs):w.save(path)

    def edit(self,p,callback):
        w=openpyxl.load_workbook(p);callback(w);w.save(p);w.close()

    def order(self,w,order):
        s=w['Parts'];records={s.cell(r,1).value:[c.value for c in s[r]] for r in range(2,5)}
        for r,key in enumerate(order,2):
            for col,v in enumerate(records[key],1):s.cell(r,col).value=v

    def run_merge(self,side='manual'):
        r=Resolver((self.base,self.ours,self.theirs),conflict_side=side)
        merge(self.base,self.ours,self.theirs,self.out,r)
        return openpyxl.load_workbook(self.out),r

    def test_move_and_other_branch_edit_keep_link_to_component(self):
        for p in (self.base,self.ours,self.theirs):
            self.edit(p,lambda w:setattr(w['Parts']['C2'],'value','=B3'))
        def move(w):
            self.order(w,['B','A','C']);w['Parts']['C3']='=B2'
        self.edit(self.ours,move)
        self.edit(self.theirs,lambda w:setattr(w['Parts']['B3'],'value',99))
        w,r=self.run_merge()
        self.assertEqual(w['Parts']['A2'].value,'B')
        self.assertEqual(w['Parts']['B2'].value,99)
        self.assertEqual(w['Parts']['C3'].value,'=B2')
        self.assertEqual(r.conflicts,[])

    def test_unedited_cross_sheet_formula_is_rewritten_from_other_branch(self):
        self.edit(self.ours,lambda w:self.order(w,['B','A','C']))
        self.edit(self.theirs,lambda w:setattr(w['Totals']['B2'],'value',"=Parts!$B$3+'Parts'!B2"))
        w,_=self.run_merge()
        self.assertEqual(w['Totals']['B2'].value,"=Parts!$B$2+'Parts'!B3")

    def test_order_change_in_target_branch_is_preserved(self):
        self.edit(self.theirs,lambda w:self.order(w,['C','A','B']))
        self.edit(self.ours,lambda w:setattr(w['Parts']['B2'],'value',11))
        w,_=self.run_merge()
        self.assertEqual([w['Parts'].cell(r,1).value for r in range(2,5)],['C','A','B'])
        self.assertEqual(w['Parts']['B3'].value,11)

    def test_competing_reorders_need_explicit_choice(self):
        self.edit(self.ours,lambda w:self.order(w,['B','A','C']))
        self.edit(self.theirs,lambda w:self.order(w,['C','A','B']))
        with self.assertRaisesRegex(Conflict,'unresolved'):self.run_merge()
        w,r=self.run_merge('theirs')
        self.assertEqual(w['Parts']['A2'].value,'C')
        self.assertTrue(any(c['kind']=='row_order' for c in r.conflicts))

    def test_non_contiguous_range_is_not_expanded_or_retargeted(self):
        self.edit(self.ours,lambda w:self.order(w,['A','C','B']))
        self.edit(self.theirs,lambda w:setattr(w['Totals']['B2'],'value','=SUM(Parts!B2:B3)'))
        self.out.write_bytes(b'original')
        with self.assertRaisesRegex(Conflict,'non-contiguous'):
            self.run_merge()
        self.assertEqual(self.out.read_bytes(),b'original')

    def test_reference_to_deleted_component_blocks_output(self):
        def delete(w):
            for c in w['Parts'][3]:c.value=None
        self.edit(self.ours,delete)
        self.edit(self.theirs,lambda w:setattr(w['Totals']['B2'],'value','=Parts!B3'))
        with self.assertRaisesRegex(Conflict,'deleted component'):self.run_merge()

    def test_range_can_follow_a_contiguous_moved_block(self):
        self.edit(self.ours,lambda w:self.order(w,['C','A','B']))
        self.edit(self.theirs,lambda w:setattr(w['Totals']['B2'],'value','=SUM(Parts!$B$2:C3)'))
        w,_=self.run_merge()
        self.assertEqual(w['Totals']['B2'].value,'=SUM(Parts!$B$3:C4)')

    def test_formula_diff_ignores_only_reference_address_changes(self):
        for p in (self.base,self.ours):self.edit(p,lambda w:setattr(w['Parts']['C2'],'value','=B3'))
        def move(w):
            self.order(w,['B','A','C']);w['Parts']['C3']='=B2'
        self.edit(self.ours,move)
        changes=workbook_changes(openpyxl.load_workbook(self.base),openpyxl.load_workbook(self.ours))
        self.assertEqual(changes['modified'],[])

    def test_named_and_external_references_are_not_guessed_after_move(self):
        for formula in ('=UnknownName',"='[outside.xlsx]Parts'!A2",'=INDIRECT("Parts!B3")'):
            self.edit(self.ours,lambda w:self.order(w,['B','A','C']))
            self.edit(self.theirs,lambda w,formula=formula:setattr(w['Totals']['B2'],'value',formula))
            with self.assertRaises(Conflict):self.run_merge()


    def test_explicit_named_reference_follows_component(self):
        from openpyxl.workbook.defined_name import DefinedName
        for path in (self.base,self.ours,self.theirs):
            self.edit(path,lambda w:w.defined_names.add(DefinedName('Chosen',attr_text="'Parts'!$B$3")))
        self.edit(self.theirs,lambda w:self.order(w,['B','A','C']))
        w,_=self.run_merge()
        self.assertEqual(w.defined_names['Chosen'].attr_text,"'Parts'!$B$2")

    def test_text_literals_stay_literal_and_mixed_references_follow_targets(self):
        self.edit(self.ours,lambda w:self.order(w,['B','A','C']))
        self.edit(self.theirs,lambda w:setattr(w['Totals']['B2'],'value','=Parts!$B3&"B3"&Parts!B$2'))
        w,r=self.run_merge()
        self.assertEqual(w['Totals']['B2'].value,'=Parts!$B2&"B3"&Parts!B$3')
        self.assertEqual(r.report('merged')['formula_moves'][0]['cell'],'B2')
