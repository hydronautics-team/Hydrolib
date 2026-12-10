"""Formula identities stay pinned; no cache or Excel evaluation is required."""
from copy import deepcopy
import json
from pathlib import Path
import sys
import tempfile
import unittest
import openpyxl
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'tools/xlsm_merge'))
from identity import IdentityError, formula_signature
from merge import Conflict, Resolver, merge, workbook_changes
from validate import validate

FORMULA = '=_xlfn.LET(_xlpm.raw,SUBSTITUTE(B2," ",""),_xlpm.id,LEFT(C2,4)&_xlpm.raw,_xlpm.id)'

class FormulaIdentityTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.base = self.root / 'base.xlsx'
        self.ours = self.root / 'ours.xlsx'
        self.theirs = self.root / 'theirs.xlsx'
        self.output = self.root / 'merged.xlsx'
        self.w = openpyxl.Workbook()
        s = self.w.active
        s.title = 'Resistors'
        s.append(['Part Number', 'Value', 'Package', 'Description', 'Author'])
        s.append([FORMULA, '1,0', '0603R', 'base', 'base'])
        for path in (self.base, self.ours, self.theirs):
            self.w.save(path)

    def edit(self, path, changes):
        w = openpyxl.load_workbook(path)
        for coord, value in changes.items():
            w.active[coord] = value
        w.save(path)
        w.close()

    def test_roundtrip_without_cached_values_and_preserves_formula(self):
        merge(self.base, self.ours, self.theirs, self.output)
        self.assertEqual(openpyxl.load_workbook(self.output).active['A2'].value, FORMULA)
        self.assertEqual(openpyxl.load_workbook(self.base, data_only=True).active['A2'].value, None)

    def test_independent_fields_merge_and_report_is_readable(self):
        self.edit(self.ours, {'D2': 'ours'})
        self.edit(self.theirs, {'E2': 'theirs'})
        resolver = Resolver((self.base, self.ours, self.theirs))
        merge(self.base, self.ours, self.theirs, self.output, resolver)
        s = openpyxl.load_workbook(self.output).active
        self.assertEqual((s['D2'].value, s['E2'].value), ('ours', 'theirs'))
        change = resolver.report('merged')['changes']['modified'][0]
        self.assertEqual(change['part'], 'Формула A2')
        self.assertEqual(change['field'], 'Description')

    def test_same_field_conflict_can_be_resolved_per_side(self):
        self.edit(self.ours, {'D2': 'ours'})
        self.edit(self.theirs, {'D2': 'theirs'})
        resolver = Resolver((self.base, self.ours, self.theirs))
        with self.assertRaisesRegex(Conflict, 'unresolved'):
            merge(self.base, self.ours, self.theirs, self.output, resolver)
        report = resolver.report('conflict')
        self.assertEqual(report['conflicts'][0]['part'], 'Формула A2')
        for side in ('ours', 'theirs'):
            report['conflicts'][0]['choice'] = side
            merge(self.base, self.ours, self.theirs, self.output,
                  Resolver((self.base, self.ours, self.theirs), report))
            self.assertEqual(openpyxl.load_workbook(self.output).active['D2'].value, side)

    def test_identity_source_or_formula_changes_do_not_replace_output(self):
        for changes in ({'B2': '2,0'}, {'A2': '=B2&"new"'}, {'A2': 'literal'},
                        {'C2': '=D2', 'D2': 'changed dependency'}):
            with self.subTest(changes=changes):
                self.w.save(self.ours)
                self.edit(self.ours, changes)
                self.output.write_bytes(b'untouched')
                with self.assertRaisesRegex(Conflict, 'formula identity'):
                    merge(self.base, self.ours, self.theirs, self.output)
                self.assertEqual(self.output.read_bytes(), b'untouched')

    def test_reordering_formula_rows_requires_manual_review(self):
        self.w.active.append([FORMULA.replace('2','3'), '2,0', '0603R', 'second', 'author'])
        for p in (self.base, self.ours, self.theirs):
            self.w.save(p)
        self.edit(self.ours, {'B2': '2,0', 'B3': '1,0'})
        with self.assertRaisesRegex(Conflict, 'formula identity'):
            merge(self.base, self.ours, self.theirs, self.output)

    def test_unsafe_formula_dependencies_are_rejected(self):
        for f in ('=B3', '=NOW()', '=INDIRECT("B2")', '=Other!B2', '=NamedRange',
                  '=LET(x,B2,x)&x', '=B2', '=B2+SUM(B2:B3)'):
            with self.subTest(formula=f):
                s = self.w.active
                s['A2'] = f
                s['B2'] = '=A2' if f == '=B2' else '1,0'
                with self.assertRaises(IdentityError):
                    formula_signature(s, 2)

    def test_validation_reports_one_notice_for_supported_formula_rows(self):
        self.w.active.append([FORMULA.replace('2','3'), '2,0', '0603R', 'second', 'author'])
        self.w.save(self.base)
        report = validate(self.base, self.base, self.root / 'validation.json', 'PR')
        self.assertEqual(report['errors'], 0)
        self.assertEqual(len([i for i in report['issues'] if i['code'] == 'formula_identity']), 1)

    def test_diff_rejects_identity_dependency_changes(self):
        before = deepcopy(self.w)
        self.w.active['B2'] = '2,0'
        with self.assertRaisesRegex(IdentityError, 'formula identity'):
            workbook_changes(before, self.w)
