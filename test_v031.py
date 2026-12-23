import unittest
from decimal import Decimal as D
from io import BytesIO
from openpyxl import load_workbook
from engine import analyze
from server import write_book
from test_engine import r

class V031(unittest.TestCase):
    def test_serum_neutral_on_plate(self):
        rows=[r('A12','.05','medium'),r('B12','.05','medium'),r('C12','.07','blank_serum',dil='100'),r('D12','.07','blank_serum',dil='100'),r('E12','.32','serum',sid='DEMO-S2',dil='100'),r('F12','.36','serum',sid='DEMO-S2',dil='100'),r('G12','.24','serum',sid='DEMO-S3',mouse='M3',dil='100'),r('H12','.28','serum',sid='DEMO-S3',mouse='M3',dil='100'),r('B1','.14',sid='B1'),r('E7','.18',sid='E7'),r('E8','.25',sid='E8'),r('E9','.21',sid='E9')]
        a=analyze(rows)
        self.assertEqual(a['controls'][0]['cutoff'],D('.105'))
        self.assertEqual(a['controls'][1]['cutoff'],D('.147'))
        self.assertEqual([(s['mean_od'],s['status']) for s in a['serum']],[(D('.34'),'阳性'),(D('.26'),'阳性')])
        self.assertEqual(a['cell_summary'][0]['positive_wells'],4)
        w=load_workbook(BytesIO(write_book(rows,a)))
        p=w['Plate 1']
        for i,od in enumerate([.32,.36,.24,.28],19):
            self.assertEqual(p.cell(i,13).value,od)
            self.assertIsNone(p.cell(i,13).fill.patternType)
        for row,col in [(16,2),(19,8),(19,9),(19,10)]:
            self.assertEqual(p.cell(row,col).fill.fgColor.rgb[-6:],'258D89')
        self.assertEqual(w['血清统计'].cell(2,13).value,'阳性')
    def test_observation_only_for_cells(self):
        a=analyze([r('A1','.06','blank_serum',dil='100'),r('A2','.12','serum',dil='100'),r('A3','.06','medium'),r('A4','.12')],90)
        self.assertEqual(a['serum'][0]['status'],'阴性')
        self.assertEqual(a['wells'][-1]['status'],'观察')
