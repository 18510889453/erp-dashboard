import unittest
import pandas as pd
import numpy as np
from engine import *
class Test(unittest.TestCase):
 def test_codes(self): self.assertEqual(codes('000001,600519\n000001'),['000001','600519'])
 def test_math(self):
  d=pd.date_range('2020-01-01',periods=300); p=pd.DataFrame({'date':d,'close':100.}); pe=pd.DataFrame({'date':d,'pe':10.}); b=pd.DataFrame({'date':d,'bond':2.}); pe.loc[299,'pe']=-1
  x=combine(p,pe,b); self.assertEqual(x.erp.iloc[0],8); self.assertTrue(pd.isna(x.erp.iloc[-1])); self.assertTrue(pd.isna(x['rank'].iloc[250])); self.assertEqual(x['rank'].iloc[251],100)
 def test_delay(self):
  x=pd.DataFrame({'close':[100,110,121,133.1],'rank':[95,5,5,5]},index=pd.date_range('2020-01-01',periods=4)); r=backtest(x,0); self.assertAlmostEqual(r.strategy.iloc[0],0); self.assertAlmostEqual(r.strategy.iloc[1],.08); self.assertAlmostEqual(r.strategy.iloc[2],.02)
 def test_short_history(self):
  x=pd.DataFrame({'erp':np.arange(253,dtype=float)},index=pd.date_range('2020-01-01',periods=253)); y=stock_bands(x)
  self.assertTrue(pd.isna(y['rank'].iloc[119])); self.assertEqual(y['rank'].iloc[120],100); self.assertEqual(y.prior_count.iloc[252],252); self.assertEqual(y['mean'].iloc[120],59.5)
if __name__=='__main__': unittest.main()
