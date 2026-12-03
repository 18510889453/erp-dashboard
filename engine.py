import re
import numpy as np
import pandas as pd

def codes(text):
    return list(dict.fromkeys(re.findall(r'(?<!\d)\d{6}(?!\d)', text)))

def clean(raw, mapping):
    x=raw[list(mapping)].rename(columns=mapping).copy()
    x['date']=pd.to_datetime(x.date.astype(str),errors='coerce').dt.normalize()
    for c in x.columns.drop('date'): x[c]=pd.to_numeric(x[c],errors='coerce')
    return x.dropna(subset=['date']).sort_values('date').drop_duplicates('date',keep='last')

def rank(s, minimum=252):
    return s.rolling('3652D',min_periods=minimum).apply(lambda a: 100*np.sum(a[np.isfinite(a)]<=a[-1])/np.isfinite(a).sum() if np.isfinite(a[-1]) else np.nan,raw=True)

def combine(price,pe,bond,pb=None):
    x=price.merge(pe,on='date',how='left').merge(bond,on='date',how='left').sort_values('date').set_index('date')
    if pb is not None: x=x.join(pb.set_index('date'),how='left')
    x['pe']=x.pe.where(x.pe>0); x['bond']=x.bond.where(x.bond.between(-5,20)); x['erp']=100/x.pe-x.bond
    x['rank']=rank(x.erp); x['pe_rank']=rank(x.pe)
    if 'pb' in x: x['pb_rank']=rank(x.pb.where(x.pb>0))
    for n in [20,60,120,250]: x[f'MA{n}']=x.close.rolling(n).mean()
    return x

def backtest(x,cost=0.001):
    # Signal at close t; execute at close t+1; earn return starting t+2.
    x=x.copy(); target=pd.cut(x['rank'],[-1,10,30,70,90,101],labels=[.2,.35,.5,.65,.8],right=False).astype(float)
    target=target.ffill(); executed=target.shift(1); held=executed.shift(1)
    ret=x.close.pct_change(fill_method=None); turnover=executed.diff().abs().where(executed.shift(1).notna(),executed.abs())
    out=pd.DataFrame({'strategy':held.fillna(0)*ret.fillna(0)-turnover.fillna(0)*cost,'benchmark':ret,'weight':executed})
    out=out.loc[executed.first_valid_index():] if executed.notna().any() else out.iloc[:0]
    if len(out): out.iloc[0,out.columns.get_loc('benchmark')]=0
    return out

def metrics(r):
    nav=(1+r.fillna(0)).cumprod(); dd=nav/nav.cummax().clip(lower=1)-1
    return {'累计收益':nav.iloc[-1]-1,'最大回撤':dd.min(),'年化收益':nav.iloc[-1]**(252/len(nav))-1}

def bands(x, minimum=252):
    x=x.copy(); r=x.erp.rolling('3652D',min_periods=minimum,closed='left')
    x['mean']=r.mean(); x['std']=r.std(); x['z']=(x.erp-x['mean'])/x['std'].where(x['std']>0)
    return x

def band_backtest(x,cost=.001):
    x=x.copy(); x['rank']=pd.cut(x.z,[-np.inf,-2,-1,1,2,np.inf],labels=[5,20,50,80,95],right=False).astype(float)
    return backtest(x,cost)


def stock_bands(x):
    x=bands(x,120)
    r=x.erp.rolling('3652D',min_periods=1,closed='left')
    x['prior_count']=r.count().fillna(0).astype(int)
    x['rank']=np.nan
    for i,(d,v) in enumerate(x.erp.items()):
        if pd.notna(v) and x.prior_count.iloc[i]>=120:
            h=x.erp.loc[(x.index>=d-pd.Timedelta(days=3652))&(x.index<d)].dropna()
            x.loc[d,'rank']=100*(h<=v).mean()
    return x
