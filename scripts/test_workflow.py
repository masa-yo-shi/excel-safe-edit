"""Synthetic regression tests; no user's workbook is touched."""
import hashlib
import json
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference

SCRIPT = Path(__file__).with_name('inspect_and_edit.py')


class WorkflowTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)
        w = Workbook(); s = w.active; s.title = 'Sheet1'
        s['A1'] = 'Header'; s['C5'] = 100; s['D5'] = '=C5*1.1'; s['E5'] = '=D5+1'
        s.merge_cells('A2:B2'); s.column_dimensions['C'].width = 18
        w.save(self.root / 'input.xlsx'); w.close()
        self.original = hashlib.sha256((self.root / 'input.xlsx').read_bytes()).hexdigest()

    def run_cli(self, cmd, success=True, **kwargs):
        args = [sys.executable, str(SCRIPT), cmd]
        for k, v in kwargs.items(): args.extend(['--' + k, str(v)])
        p = subprocess.run(args, cwd=self.root, capture_output=True, text=True)
        self.assertEqual(p.returncode == 0, success, p.stdout + p.stderr)
        return p

    def prepare(self, cell='C5', after=None, recalculate=False, success=True, **extra):
        self.run_cli('inspect', source='input.xlsx', out='inspection.json')
        x = {'sheet': 'Sheet1', 'cell': cell, 'after': after or {'type': 'n', 'value': 150}, 'reason': 'test', 'impact': 'D5, E5', **extra}
        (self.root / 'request.json').write_text(json.dumps({'changes': [x], 'recalculate': recalculate}))
        self.run_cli('plan', source='input.xlsx', inspection='inspection.json', request='request.json', out='plan.json', success=success)
        if success: return json.loads((self.root / 'plan.json').read_text())

    def apply(self, plan, success=True, approval=None):
        self.run_cli('apply', success, source='input.xlsx', inspection='inspection.json', plan='plan.json', approve=approval or plan['approval_sha256'], out='edited.xlsx', report='edit.json')

    def test_normal(self):
        p = self.prepare(); self.apply(p)
        self.run_cli('verify', source='input.xlsx', inspection='inspection.json', plan='plan.json', result='edited.xlsx', report='verify.json')
        r = json.loads((self.root / 'verify.json').read_text()); self.assertEqual(r['status'], 'CACHE_UNVERIFIED')
        self.assertEqual(hashlib.sha256((self.root / 'input.xlsx').read_bytes()).hexdigest(), self.original)
        self.assertEqual(p['changes'][0]['before']['value'], 100)
        w = load_workbook(self.root / 'edited.xlsx'); self.assertEqual(w.active['C5'].value, 150); self.assertEqual(w.active['D5'].value, '=C5*1.1'); self.assertTrue(w.calculation.fullCalcOnLoad); w.close()

    def test_formula_overwrite_denied(self):
        self.prepare(cell='D5', success=False)

    def test_formula_overwrite_approved(self):
        self.apply(self.prepare(cell='D5', allow_formula_overwrite=True))

    def test_wrong_approval(self):
        p = self.prepare(); self.apply(p, success=False, approval='wrong'); self.assertFalse((self.root / 'edited.xlsx').exists())

    def test_source_changed(self):
        p = self.prepare(); w = load_workbook(self.root / 'input.xlsx'); w.active['C5'] = 999; w.save(self.root / 'input.xlsx'); w.close(); self.apply(p, success=False)

    def test_plan_tampered(self):
        p = self.prepare(); p['changes'][0]['after']['value'] = 999; (self.root / 'plan.json').write_text(json.dumps(p)); self.apply(p, success=False)

    def test_merged_non_anchor(self):
        self.prepare(cell='B2', success=False)

    def test_chart_patch_only(self):
        w = load_workbook(self.root / 'input.xlsx'); s = w.active; chart = BarChart(); chart.add_data(Reference(s, min_col=3, min_row=5, max_row=5)); s.add_chart(chart, 'G5'); w.save(self.root / 'input.xlsx'); w.close()
        p = self.prepare(); self.assertEqual(p['route'], 'patch_only'); self.apply(p, success=False)

    def test_unplanned_edit_rejected(self):
        p = self.prepare(); self.apply(p); w = load_workbook(self.root / 'edited.xlsx'); w.active['E5'] = 42; w.save(self.root / 'edited.xlsx'); w.close()
        self.run_cli('verify', False, source='input.xlsx', inspection='inspection.json', plan='plan.json', result='edited.xlsx', report='verify.json')

    @unittest.skipUnless(shutil.which('soffice') or shutil.which('libreoffice'), 'LibreOffice not installed')
    def test_recalc(self):
        p = self.prepare(recalculate=True); self.apply(p)
        self.run_cli('recalc', source='input.xlsx', inspection='inspection.json', plan='plan.json', approve=p['approval_sha256'], edited='edited.xlsx', out='recalculated.xlsx', report='recalc.json')
        w = load_workbook(self.root / 'recalculated.xlsx', data_only=True); self.assertEqual(w.active['D5'].value, 165); self.assertEqual(w.active['E5'].value, 166); w.close()
        self.run_cli('verify', source='input.xlsx', inspection='inspection.json', plan='plan.json', result='recalculated.xlsx', report='verify.json')

    @unittest.skipUnless(shutil.which('soffice') or shutil.which('libreoffice'), 'LibreOffice not installed')
    def test_recalc_new_error_rejected(self):
        p = self.prepare(cell='D5', after={'type':'f','value':'=1/0'}, recalculate=True); self.apply(p)
        self.run_cli('recalc', False, source='input.xlsx', inspection='inspection.json', plan='plan.json', approve=p['approval_sha256'], edited='edited.xlsx', out='recalculated.xlsx', report='recalc.json')
        r = json.loads((self.root / 'recalc.json').read_text()); self.assertTrue(r['new_errors']); self.assertFalse((self.root / 'recalculated.xlsx').exists())


if __name__ == '__main__': unittest.main(verbosity=2)
