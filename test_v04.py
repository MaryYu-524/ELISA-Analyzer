import unittest
from decimal import Decimal as D
from io import BytesIO
from openpyxl import load_workbook
from engine import analyze, OBSERVATION_COLORS
from server import write_book
from test_engine import r

class V04(unittest.TestCase):
    def rows(self):
        return [r('A1','.05','medium',mouse=''), r('A2','.05','medium',mouse=''),
                r('B1','.105',sid='positive'), r('B2','.0945',sid='boundary'),
                r('B3','.09449',sid='below'), r('C1','.09',sid='rep'),r('C2','.11',sid='rep'),
                r('D1','.05','blank_serum',dil='100'),r('D2','.10','serum',dil='100'),
                r('E1','',sid='missing'),r('E2','.10',sid='wrong-wave',wave='595'),
                r('F1','.10',sid='m3',mouse='M3')]
    def test_observation_boundary_and_order(self):
        a=analyze(self.rows(),90,mouse_controls=True)
        self.assertEqual([x['well'] for x in a['observations']],['C1','C2','F1','B2'])
        self.assertEqual(a['observations'][-1]['ratio'],D('.9'))
        self.assertEqual(a['observations'][0]['mean_od'],D('.10'))
        self.assertEqual(a['serum'][0]['status'],'阴性')
        self.assertEqual(sum(x['observation_wells'] for x in a['cell_summary']),4)
    def test_observation_off_and_positive_invariance(self):
        for pct in [None,100,90,50,0]:
            a=analyze(self.rows(),pct,mouse_controls=True)
            self.assertEqual([x['well'] for x in a['wells'] if x['status']=='阳性'],['B1'])
            if pct in (None,100):self.assertFalse(a['observations'])
            self.assertEqual([x['well'] for x in a['wells'] if x['status']=='待核验'],['E1','E2'])
        for pct in [-1,101,'abc']:
            with self.assertRaises(ValueError):analyze(self.rows(),pct)
    def test_excel_observation_and_serum(self):
        rows=self.rows();a=analyze(rows,90,mouse_controls=True);w=load_workbook(BytesIO(write_book(rows,a)))
        p=w['Plate 1'];self.assertEqual(p['B16'].fill.fgColor.rgb[-6:],'258D89')
        self.assertEqual(p['C16'].fill.fgColor.rgb[-6:],OBSERVATION_COLORS['M2'])
        self.assertEqual(p['B20'].fill.fgColor.rgb[-6:],OBSERVATION_COLORS['M3'])
        self.assertIsNone(p['C18'].fill.patternType)
        o=w['观察孔清单'];self.assertEqual(o.max_row,5);self.assertEqual(o['K2'].number_format,'0.00%')
        self.assertEqual(o['B2'].value,'C1');self.assertEqual(o['B5'].value,'B2')
        self.assertIn('90%',p['A25'].value)
        w=load_workbook(BytesIO(write_book(rows,analyze(rows,None,mouse_controls=True))))
        self.assertEqual(w['观察孔清单'].max_row,1)
