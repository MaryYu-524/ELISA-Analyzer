import unittest
from test_engine import r
from engine import analyze
from decimal import Decimal as D
from batch import combine
from test_import import ImportTests
from excel_import import scan
from server import write_book
from io import BytesIO
from openpyxl import load_workbook
class V03(unittest.TestCase):
 def test_mouse_specific(self):
  rows=[r('A1','.04','medium',mouse='M1'),r('A2','.06','medium',mouse='M2'),r('A3','.10',mouse='M1'),r('A4','.10',mouse='M2')]
  a=analyze(rows,mouse_controls=True);self.assertEqual([x['status'] for x in a['wells'][2:]],['阳性','阴性'])
 def test_shared_fallback(self):
  a=analyze([r('A1','.04','medium',mouse=''),r('A2','.09',mouse='M2'),r('A3','.09',mouse='M3')],mouse_controls=True);self.assertEqual(a['controls'][0]['applicable_mice'],'M2, M3');self.assertEqual(sum(x['positive'] for x in a['cell_summary']),2)
 def test_serum_report(self):
  rows=[r('A1','.04','blank_serum',dil='100'),r('A2','.10','serum',dil='100'),r('A3','.12','serum',dil='100')];a=analyze(rows);self.assertEqual(len(a['serum']),1);self.assertEqual(a['serum'][0]['mean_od'],D('.11'));self.assertFalse(a['cell_summary']);w=load_workbook(BytesIO(write_book(rows,a)));self.assertIn('血清统计',w.sheetnames)
 def test_batch(self):
  d=ImportTests().build();a=combine(scan(d,'layout')['candidates'],scan(d,'od')['candidates'],'batch');self.assertEqual(a['pairs'],1);self.assertEqual(a['rows'][28]['od'],'0.1234');self.assertEqual(a['rows'][28]['control_scope'],'batch');self.assertEqual(a['rows'][28]['mouse_id'],'')
 def test_batch_mismatch(self):
  d=ImportTests().build();o=scan(d,'od')['candidates'];o[0]['sheet']='other';a=combine(scan(d,'layout')['candidates'],o,'batch');self.assertEqual(a['pairs'],0);self.assertTrue(a['warnings'])
