from copy import copy
from pathlib import Path
import sys
import tempfile
import unittest
from zipfile import ZipFile, ZIP_DEFLATED
from lxml import etree as E
import openpyxl
from openpyxl.styles import Font, PatternFill, Border, Side, NamedStyle
from openpyxl.formatting.rule import CellIsRule
from openpyxl.worksheet.table import Table
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'tools/xlsm_merge'))
from merge import merge, Resolver, Conflict, Q, style_signature

class StyleMergeTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.base, self.ours, self.theirs, self.out = [self.root / (s+'.xlsx') for s in ('base','ours','theirs','merged')]
        w = openpyxl.Workbook()
        s = w.active
        s.title = 'Parts'
        s.append(['Part Number','Value','Description'])
        s.append(['A',10,'base'])
        w.save(self.base)
        self.reset()

    def reset(self):
        self.ours.write_bytes(self.base.read_bytes())
        self.theirs.write_bytes(self.base.read_bytes())

    def edit(self, path, callback):
        w = openpyxl.load_workbook(path)
        callback(w)
        w.save(path)
        w.close()

    def rewrite(self, path, callback):
        with ZipFile(path) as z:
            parts = {n:z.read(n) for n in z.namelist()}
        callback(parts)
        with ZipFile(path,'w',ZIP_DEFLATED) as z:
            for n,data in parts.items():z.writestr(n,data)

    def run_merge(self, side='manual'):
        r = Resolver((self.base,self.ours,self.theirs), conflict_side=side)
        merge(self.base,self.ours,self.theirs,self.out,r)
        return openpyxl.load_workbook(self.out),r

    def test_font_change_and_content_change_in_same_cell(self):
        self.edit(self.ours,lambda w:setattr(w.active['B2'],'value',20))
        self.edit(self.theirs,lambda w:setattr(w.active['B2'],'font',Font(name='Arial',bold=True,color='00FF0000')))
        w,r=self.run_merge()
        self.assertEqual(w.active['B2'].value,20)
        self.assertEqual(w.active['B2'].font.name,'Arial')
        self.assertTrue(w.active['B2'].font.bold)
        self.assertEqual(r.conflicts,[])

    def test_independent_style_pools_and_custom_format_id_collisions(self):
        def ours(w):
            w.active['B2'].number_format='0.00000 "ours"'
            w.active['B2'].fill=PatternFill('solid',fgColor='00FF0000')
        def theirs(w):
            w.active['C2'].number_format='0.00000 "theirs"'
            w.active['C2'].font=Font(name='Arial',italic=True)
            w.active['C2'].border=Border(bottom=Side(style='double',color='000000FF'))
        self.edit(self.ours,ours);self.edit(self.theirs,theirs)
        w,r=self.run_merge()
        self.assertEqual(w.active['B2'].number_format,'0.00000 "ours"')
        self.assertEqual(w.active['C2'].number_format,'0.00000 "theirs"')
        self.assertEqual(w.active['B2'].fill.fgColor.rgb,'00FF0000')
        self.assertEqual(w.active['C2'].border.bottom.style,'double')
        self.assertEqual(len(r.report('merged')['style_changes']),1)

    def test_real_style_conflict_requires_choice_and_is_transactional(self):
        self.edit(self.ours,lambda w:setattr(w.active['B2'],'font',Font(name='Arial')))
        self.edit(self.theirs,lambda w:setattr(w.active['B2'],'font',Font(name='Courier New')))
        self.out.write_bytes(b'original')
        r=Resolver((self.base,self.ours,self.theirs))
        with self.assertRaisesRegex(Conflict,'unresolved'):
            merge(self.base,self.ours,self.theirs,self.out,r)
        self.assertEqual(self.out.read_bytes(),b'original')
        c=next(c for c in r.conflicts if c['kind']=='cell_style')
        self.assertEqual(c['ours']['Шрифт'],'Arial')
        self.assertEqual(c['theirs']['Шрифт'],'Courier New')
        for side,expected in [('ours','Arial'),('theirs','Courier New')]:
            w,_=self.run_merge(side)
            self.assertEqual(w.active['B2'].font.name,expected)

    def test_named_style_added_in_one_branch(self):
        def change(w):
            w.add_named_style(NamedStyle(name='Highlighted',font=Font(name='Arial',bold=True)))
            w.active['B2'].style='Highlighted'
        self.edit(self.ours,change)
        w,_=self.run_merge()
        self.assertIn('Highlighted',w.named_styles)
        self.assertEqual(w.active['B2'].style,'Highlighted')

    def test_dxf_reordering_preserves_conditional_and_table_formatting(self):
        def prepare(w):
            s=w.active
            for color in ('00FF0000','000000FF'):
                s.conditional_formatting.add('B2',CellIsRule(operator='greaterThan',formula=['0'],fill=PatternFill('solid',fgColor=color)))
            s.add_table(Table(displayName='PartsTable',ref='A1:C2'))
        self.edit(self.base,prepare)
        def table_refs(parts):
            table=E.fromstring(parts['xl/tables/table1.xml'])
            table.set('dataDxfId','0');table.set('headerRowDxfId','1')
            parts['xl/tables/table1.xml']=E.tostring(table)
        self.rewrite(self.base,table_refs);self.reset()
        def reorder(parts):
            styles=E.fromstring(parts['xl/styles.xml']);dxfs=styles.find(Q('dxfs'))
            dxfs[:]=list(reversed(dxfs));parts['xl/styles.xml']=E.tostring(styles)
            for path in ('xl/worksheets/sheet1.xml','xl/tables/table1.xml'):
                root=E.fromstring(parts[path])
                for e in root.iter():
                    for attr,v in list(e.attrib.items()):
                        if attr.lower().endswith('dxfid'):e.set(attr,str(1-int(v)))
                parts[path]=E.tostring(root)
        self.rewrite(self.ours,reorder)
        w,r=self.run_merge()
        self.assertEqual(r.conflicts,[])
        expected=openpyxl.load_workbook(self.base)
        actual_rules=next(iter(w.active.conditional_formatting.values())) if hasattr(w.active.conditional_formatting,'values') else list(w.active.conditional_formatting._cf_rules.values())[0]
        expected_rules=list(expected.active.conditional_formatting._cf_rules.values())[0]
        self.assertEqual([x.dxf.fill.fgColor.rgb for x in actual_rules],[x.dxf.fill.fgColor.rgb for x in expected_rules])
        with ZipFile(self.base) as a,ZipFile(self.out) as b:
            old_s=E.fromstring(a.read('xl/styles.xml')).find(Q('dxfs'))
            new_s=E.fromstring(b.read('xl/styles.xml')).find(Q('dxfs'))
            old_t=E.fromstring(a.read('xl/tables/table1.xml'));new_t=E.fromstring(b.read('xl/tables/table1.xml'))
            for attr in ('dataDxfId','headerRowDxfId'):
                self.assertEqual(style_signature(old_s[int(old_t.get(attr))]),style_signature(new_s[int(new_t.get(attr))]))

    def test_unknown_dxf_reference_is_rejected(self):
        def corrupt(parts):
            sheet=E.fromstring(parts['xl/worksheets/sheet1.xml'])
            sheet.set('dxfId','999999')
            parts['xl/worksheets/sheet1.xml']=E.tostring(sheet)
        self.rewrite(self.ours,corrupt)
        with self.assertRaisesRegex(Conflict,'Invalid dxfs'):
            self.run_merge()


    def test_changed_conditional_style_and_real_conflict(self):
        def prepare(w):
            w.active.conditional_formatting.add('B2',CellIsRule(operator='greaterThan',formula=['0'],fill=PatternFill('solid',fgColor='00FF0000')))
        self.edit(self.base,prepare);self.reset()
        def fill(w,color):
            rules=list(w.active.conditional_formatting._cf_rules.values())[0]
            rules[0].dxf.fill=PatternFill('solid',fgColor=color)
        self.edit(self.ours,lambda w:fill(w,'000000FF'))
        w,_=self.run_merge()
        self.assertEqual(list(w.active.conditional_formatting._cf_rules.values())[0][0].dxf.fill.fgColor.rgb,'000000FF')
        self.edit(self.theirs,lambda w:fill(w,'0000FF00'))
        with self.assertRaisesRegex(Conflict,'unresolved'):
            self.run_merge()
        w,r=self.run_merge('theirs')
        self.assertEqual(list(w.active.conditional_formatting._cf_rules.values())[0][0].dxf.fill.fgColor.rgb,'0000FF00')
        self.assertTrue(any(c['kind']=='conditional_format' for c in r.conflicts))


    def test_row_and_column_styles_remap_dependencies(self):
        self.edit(self.ours,lambda w:setattr(w.active.row_dimensions[2],'font',Font(name='Arial',bold=True)))
        self.edit(self.theirs,lambda w:setattr(w.active.column_dimensions['C'],'fill',PatternFill('solid',fgColor='000000FF')))
        w,_=self.run_merge()
        self.assertEqual(w.active.row_dimensions[2].font.name,'Arial')
        self.assertTrue(w.active.row_dimensions[2].font.bold)
        self.assertEqual(w.active.column_dimensions['C'].fill.fgColor.rgb,'000000FF')
