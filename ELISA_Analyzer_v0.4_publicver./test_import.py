import unittest
from io import BytesIO
from openpyxl import Workbook
from excel_import import scan
class ImportTests(unittest.TestCase):
    def build(self,split=False):
        w=Workbook();s=w.active;s.title='板1';s['A1']='实验排版';s['N1']='OD结果450nm'
        for i in range(12):s.cell(2,i+2,i+1);s.cell(2,i+15,i+1)
        for i,r in enumerate('ABCDEFGH'):
            rr=3+i*(3 if split else 1);s.cell(rr,1,r);s.cell(i+3,14,r)
            for j in range(12):
                parts=['YH-F(ab)2','YH毒',f'任意编号{r}{j+1}']
                if split:
                    for k,v in enumerate(parts):s.cell(rr+k,j+2,v)
                else:s.cell(rr,j+2,'\n'.join(parts))
                if (r,j)!=('H',11):s.cell(i+3,j+15,.1234 if (r,j)==('C',4) else .04)
        b=BytesIO();w.save(b);return b.getvalue()
    def test_both_layouts(self):
        for split in [True,False]:
            b=self.build(split);r=scan(b,'layout')['candidates'][0]['rows'];self.assertEqual(r[0]['sample_id'],'任意编号A1');self.assertEqual(r[-1]['sample_id'],'任意编号H12');self.assertEqual(r[0]['mouse_id'],'')
    def test_od_alignment(self):
        o=scan(self.build(),'od')['candidates'][0];self.assertEqual(o['wave'],'450');self.assertEqual(o['rows'][28]['od'],'0.1234');self.assertEqual(o['rows'][-1]['od'],'')
if __name__=='__main__':unittest.main()
