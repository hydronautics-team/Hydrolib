from pathlib import Path
import sys
import tempfile
import unittest
from zipfile import ZipFile, ZIP_DEFLATED
from lxml import etree as E
import openpyxl
from openpyxl.worksheet.table import Table
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'tools/xlsm_merge'))
from merge import merge,Resolver,Conflict,Q

class SheetMetadataTests(unittest.TestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory();self.addCleanup(self.temp.cleanup)
        self.root=Path(self.temp.name)
        self.base,self.ours,self.theirs,self.out=[self.root/(x+'.xlsx') for x in ('base','ours','theirs','out')]
        w=openpyxl.Workbook();w.active.title='Parts'
        w.active.append(['Part Number','Value','Description']);w.active.append(['A',10,'base'])
        w.active.add_table(Table(displayName='PartsTable',ref='A1:C2'))
        w.save(self.base);self.reset()

    def reset(self):
        for p in (self.ours,self.theirs):p.write_bytes(self.base.read_bytes())

    def edit(self,p,callback):
        w=openpyxl.load_workbook(p);callback(w);w.save(p);w.close()

    def rewrite(self,p,callback):
        with ZipFile(p) as z:parts={n:z.read(n) for n in z.namelist()}
        callback(parts)
        with ZipFile(p,'w',ZIP_DEFLATED) as z:
            for n,data in parts.items():z.writestr(n,data)

    def run_merge(self,side='manual'):
        r=Resolver((self.base,self.ours,self.theirs),conflict_side=side)
        merge(self.base,self.ours,self.theirs,self.out,r)
        return openpyxl.load_workbook(self.out),r

    def test_parallel_added_hyperlinks_follow_their_components(self):
        for p,part,url in [(self.ours,'OURS','https://example.com/ours'),(self.theirs,'THEIRS','https://example.com/theirs')]:
            def add(w,part=part,url=url):
                w.active.append([part,1,'link']);w.active['C3'].hyperlink=url
            self.edit(p,add)
        w,r=self.run_merge()
        self.assertEqual(r.conflicts,[])
        self.assertEqual(w.active['A3'].value,'OURS');self.assertEqual(w.active['A4'].value,'THEIRS')
        self.assertEqual(w.active['C3'].hyperlink.target,'https://example.com/ours')
        self.assertEqual(w.active['C4'].hyperlink.target,'https://example.com/theirs')
        self.assertEqual(w.active.tables['PartsTable'].ref,'A1:C4')

    def test_hyperlink_conflict_shows_urls_and_chooses_side(self):
        for p,url in [(self.base,'https://example.com/base'),(self.ours,'https://example.com/ours'),(self.theirs,'https://example.com/theirs')]:
            self.edit(p,lambda w,url=url:setattr(w.active['C2'],'hyperlink',url))
        r=Resolver((self.base,self.ours,self.theirs))
        with self.assertRaisesRegex(Conflict,'unresolved'):
            merge(self.base,self.ours,self.theirs,self.out,r)
        c=next(c for c in r.conflicts if c['kind']=='hyperlink')
        self.assertEqual(c['ours']['Адрес'],'https://example.com/ours')
        self.assertEqual(c['theirs']['Адрес'],'https://example.com/theirs')
        for side in ('ours','theirs'):
            w,_=self.run_merge(side)
            self.assertEqual(w.active['C2'].hyperlink.target,'https://example.com/'+side)

    def test_row_height_is_preserved_and_protection_still_blocks(self):
        self.edit(self.ours,lambda w:setattr(w.active.sheet_format,'defaultRowHeight',22))
        w,_=self.run_merge();self.assertEqual(w.active.sheet_format.defaultRowHeight,22)
        self.reset();self.edit(self.ours,lambda w:setattr(w.active.protection,'sheet',True))
        with self.assertRaisesRegex(Conflict,'worksheet metadata'):
            self.run_merge()

    def test_differing_row_heights_need_selection(self):
        self.edit(self.ours,lambda w:setattr(w.active.sheet_format,'defaultRowHeight',22))
        self.edit(self.theirs,lambda w:setattr(w.active.sheet_format,'defaultRowHeight',24))
        with self.assertRaisesRegex(Conflict,'unresolved'):
            self.run_merge()
        w,r=self.run_merge('theirs');self.assertEqual(w.active.sheet_format.defaultRowHeight,24)
        self.assertEqual(r.conflicts[0]['kind'],'sheet_layout')

    def test_hyperlink_deletion_is_preserved(self):
        self.edit(self.base,lambda w:setattr(w.active['C2'],'hyperlink','https://example.com/base'))
        self.reset();self.edit(self.ours,lambda w:setattr(w.active['C2'],'hyperlink',None))
        w,_=self.run_merge();self.assertIsNone(w.active['C2'].hyperlink)

    def test_calc_feature_metadata_can_change_but_unknown_extension_cannot(self):
        ns='http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures'
        def add(parts,known):
            root=E.fromstring(parts['xl/workbook.xml'])
            extlist=E.SubElement(root,Q('extLst'))
            ext=E.SubElement(extlist,Q('ext'),uri='{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}' if known else 'unknown')
            features=E.SubElement(ext,'{'+ns+'}calcFeatures')
            E.SubElement(features,'{'+ns+'}feature',name='microsoft.com:LET_WF')
            parts['xl/workbook.xml']=E.tostring(root)
        self.rewrite(self.ours,lambda parts:add(parts,True));self.run_merge()
        self.reset();self.rewrite(self.ours,lambda parts:add(parts,False))
        with self.assertRaisesRegex(Conflict,'Workbook structure'):
            self.run_merge()
