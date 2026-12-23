import unittest
from decimal import Decimal as D
from engine import analyze

def r(w,od,t='cell',sid='s',mouse='M2',plate='P',scope='',reagent='R',wave='450',dil=''):
    return dict(plate=plate,well=w,wavelength=wave,reagent=reagent,toxin='YH',sample_id=sid,sample_type=t,mouse_id=mouse,dilution=dil,control_scope=scope,od=od)
class Tests(unittest.TestCase):
    def test_synthetic_values(self):
        a=analyze([r('A1','.052','medium'),r('A2','.048','medium'),r('B1','.12'),r('B2','.10',sid='s2'),r('C1','.06','blank_serum',dil='100'),r('C2','.07','blank_serum',dil='100'),r('D1','.31','serum',sid='DEMO-S',dil='100'),r('D2','.35','serum',sid='DEMO-S',dil='100')],90)
        self.assertEqual(a['controls'][0]['cutoff'],D('.105'));self.assertEqual(a['controls'][1]['cutoff'],D('.1365')); self.assertEqual(a['wells'][2]['status'],'阳性');self.assertEqual(a['wells'][3]['status'],'观察');self.assertEqual(a['wells'][6]['mean_od'],D('.33'))
    def test_missing_and_replicates(self):
        a=analyze([r('A1','.04','medium'),r('A2','.08'),r('A3','')]);self.assertEqual(a['wells'][1]['status'],'待核验')
    def test_scope_and_reagent(self):
        rows=[r('A1','.04','medium',scope='S'),r('A2','.09',plate='Q',scope='S',reagent='X')]
        self.assertEqual(analyze(rows)['wells'][1]['status'],'待核验');self.assertEqual(analyze(rows,share_reagents=True)['wells'][1]['status'],'阳性')
    def test_wave_separate(self):
        self.assertEqual(analyze([r('A1','.04','medium'),r('A2','.09',wave='595')])['wells'][1]['status'],'待核验')
    def test_serum_dilution(self):
        self.assertEqual(analyze([r('A1','.04','blank_serum',dil='100'),r('A2','.09','serum',dil='200')])['wells'][1]['status'],'待核验')
    def test_duplicate_well(self):
        self.assertEqual(analyze([r('A1','.04','medium'),r('A1','.09')])['wells'][1]['status'],'待核验')
    def test_layout_permutation(self):
        a=analyze([r('A1','.04','medium'),r('A2','.09')]);b=analyze([r('H12','.04','medium'),r('C4','.09')]);self.assertEqual(a['wells'][1]['status'],b['wells'][1]['status'])
    def test_boundary(self):
        self.assertEqual(analyze([r('A1','.04','medium'),r('A2','.084')])['wells'][1]['status'],'阳性')
if __name__=='__main__':unittest.main()
