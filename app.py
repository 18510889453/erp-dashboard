from concurrent.futures import ThreadPoolExecutor, as_completed, wait
import time
import hashlib
import logging
import uuid
from threading import BoundedSemaphore, Lock
import pandas as pd
import streamlit as st
import akshare as ak
import backup_sources as backups
import plotly.graph_objects as go
from plotly.subplots import make_subplots

import re
import numpy as np
import pandas as pd

def excel_bytes(frame, include_index=False, percent_points=(), ratios=()):
    from io import BytesIO
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    from openpyxl.formatting.rule import ColorScaleRule
    import math
    data=frame.copy()
    if include_index:
        data=data.reset_index()
        if data.columns[0]=='index': data=data.rename(columns={'index':'日期'})
    wb=Workbook(); ws=wb.active; ws.title='分析数据'
    headers=[str(c) for c in data.columns]; ws.append(headers)
    points=set(percent_points); ratios=set(ratios)
    for row in data.itertuples(index=False,name=None):
        values=[]
        for h,v in zip(headers,row):
            if pd.isna(v): v=None
            elif isinstance(v,np.generic): v=v.item()
            if isinstance(v,float) and not math.isfinite(v): v=None
            if v is not None and h in ('代码','股票代码','证券代码','code'):
                v=str(v).removesuffix('.0').zfill(6)
            elif isinstance(v,(int,float)) and not isinstance(v,bool) and h in points: v=v/100
            elif isinstance(v,pd.Timestamp): v=v.to_pydatetime().replace(tzinfo=None)
            values.append(v)
        ws.append(values)
        for cell,h in zip(ws[ws.max_row],headers):
            if isinstance(cell.value,str): cell.data_type='s'
            if h in ('代码','股票代码','证券代码','code'): cell.number_format='@'
            elif h in points or h in ratios: cell.number_format='0.00%'
            elif h in ('ERP日变化','分位日变化','std'): cell.number_format='0.00" pp"'
            elif isinstance(cell.value,float): cell.number_format='0.00'
            elif isinstance(cell.value,__import__('datetime').datetime): cell.number_format='yyyy/mm/dd'
    for cell in ws[1]:
        cell.fill=PatternFill('solid',fgColor='17365D'); cell.font=Font(color='FFFFFF',bold=True); cell.alignment=Alignment(horizontal='center')
    ws.freeze_panes='A2'; ws.auto_filter.ref=ws.dimensions
    for i,h in enumerate(headers,1):
        letter=get_column_letter(i)
        ws.column_dimensions[letter].width=min(42,max(14,len(h)*2+4,max((len(str(c.value or ''))+2 for c in ws[letter][:101]),default=0)))
        if h in ('历史分位','rank','历史分位 (%)') and ws.max_row>1:
            ws.conditional_formatting.add(f'{letter}2:{letter}{ws.max_row}',ColorScaleRule(start_type='num',start_value=0,start_color='B9D5F2',mid_type='num',mid_value=.5,mid_color='FFFFFF',end_type='num',end_value=1,end_color='F4B8B8'))
    out=BytesIO(); wb.save(out); return out.getvalue()


def request_new(identity, adjust='', deep=False):
    return {'id':uuid.uuid4().hex, 'identity':identity, 'adjust':adjust, 'deep':bool(deep), 'status':'loading', 'frame':None}

def request_matches(current, token):
    return bool(current and token and all(current.get(k)==token.get(k) for k in ('id','identity','adjust','deep')))

def request_accept(current, token, frame):
    if not request_matches(current,token) or current['status']!='loading':
        raise ValueError('过期请求，拒绝结果')
    if frame.empty or not frame.index.is_monotonic_increasing or not frame.index.is_unique:
        raise ValueError('数据为空或日期无序/重复')
    actual=('stock:'+frame.attrs['stock_code'] if frame.attrs.get('stock_code') else 'idx:'+frame.attrs['index_code'] if frame.attrs.get('index_code') else frame.attrs.get('dataset_identity'))
    if actual!=token['identity'] or frame.attrs.get('adjust')!=token['adjust']:
        raise ValueError('数据身份或价格口径不一致')
    return dict(current,status='ready',frame=frame.copy(deep=True))

def clear_result_on_next_render():
    st.session_state['clear_result_v716'] = True
    st.session_state['result_generation_v716'] = st.session_state.get('result_generation_v716', 0) + 1


def invalidate_request():
    st.session_state.pop('watch_export_view', None)
    st.session_state.pop('active_query_v715', None)
    st.session_state.pop('submitted_stock_v715', None)
    clear_result_on_next_render()


def start_request(identity, adjust, deep):
    st.session_state['active_query_v715'] = request_new(identity, adjust, deep)
    clear_result_on_next_render()
    st.rerun()

def active_export_frame(active, identity, request_id):
    if not active or active['status'] != 'ready' or active['id'] != request_id:
        return None
    frame = active['frame']
    expected = 'stock:' + identity if re.fullmatch(r'[0-9]{6}', identity) else identity
    if active['identity'] != expected or frame is None or frame.empty:
        return None
    if active['adjust'] != frame.attrs.get('adjust'):
        return None
    actual = ('stock:' + frame.attrs['stock_code'] if frame.attrs.get('stock_code')
              else 'idx:' + frame.attrs['index_code'] if frame.attrs.get('index_code')
              else frame.attrs.get('dataset_identity'))
    return frame if actual == expected else None


@st.fragment
def export_buttons(frame, filename, include_index=False, percent_points=None, ratios=(), identity=None, request_id=None):
    active = st.session_state.get('active_query_v715')
    if identity is None or active_export_frame(active, identity, request_id) is None:
        st.warning('当前页面尚未接入请求校验，CSV / Excel 暂不可下载。')
        return

    format_requested = export_format(request_id)
    if format_requested is None:
        return

    current = st.session_state.get('active_query_v715')
    snapshot = active_export_frame(current, identity, request_id)
    if snapshot is None:
        st.warning('查询已经切换，请从当前结果重新发起下载。')
        return

    data = snapshot.rename_axis('日期').reset_index()
    metadata = {
        '数据集': current['identity'],
        '请求编号': request_id,
        '价格口径': current['adjust'],
        '查询模式': '深度' if current['deep'] else '极速',
        '行情来源': snapshot.attrs.get('price_source'),
        '估值来源': snapshot.attrs.get('valuation_source'),
        '国债来源': snapshot.attrs.get('bond_source'),
    }
    if current['identity'].startswith(('etf:', 'idx:')):
        data = data.rename(columns={'close': '基金收盘价' if current['identity'].startswith('etf:') else '指数收盘点位'})
        metadata['数据内容'] = '历史行情'
    for label, value in reversed(list(metadata.items())):
        data.insert(0, label, value)
    export_file(data, filename, request_id, format_requested, percent_points or (), ratios)


def export_format(request_id):
    csv_column, excel_column = st.columns(2)
    csv_clicked = csv_column.button('下载 CSV', key=f'csv_{request_id}')
    excel_clicked = excel_column.button('下载 Excel', key=f'excel_{request_id}')
    if csv_clicked:
        return 'csv'
    if excel_clicked:
        return 'xlsx'
    return None


def export_file(data, filename, request_id, format_requested, percent_points=(), ratios=()):
    if format_requested == 'csv':
        data = data.copy()
        for column in data.select_dtypes(include=['object', 'string']).columns:
            data[column] = data[column].map(
                lambda value: "'" + value if isinstance(value, str)
                and value.lstrip().startswith(('=', '+', '-', '@')) else value
            )
        content = data.to_csv(index=False).encode('utf-8-sig')
        extension, mime = 'csv', 'text/csv'
    else:
        content = excel_bytes(data, percent_points=percent_points, ratios=ratios)
        extension = 'xlsx'
        mime = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    deliver_export(content, f'{filename}_{request_id[:8]}.{extension}', mime)


def deliver_export(content, filename, mime):
    import base64

    delivery = st.components.v2.component(
        'erp_verified_export',
        html='<button type="button">保存文件</button> <span role="status"></span>',
        js="""
export default function({data, parentElement}) {
  const status = parentElement.querySelector('span');
  const button = parentElement.querySelector('button');
  const disable = () => { button.disabled = true; };
  const timer = setTimeout(() => {
    disable();
    status.textContent = '已过期，请重新发起下载';
  }, 30000);
  button.onclick = () => {
    if (button.disabled || parentElement.host.closest('[data-stale="true"]')) return;
    disable();
    clearTimeout(timer);
    const bytes = Uint8Array.from(atob(data.content), byte => byte.charCodeAt(0));
    const url = URL.createObjectURL(new Blob([bytes], {type: data.mime}));
    const link = document.createElement('a');
    link.href = url;
    link.download = data.filename;
    button.after(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    status.textContent = '已发起浏览器下载';
  };
  return () => { clearTimeout(timer); disable(); button.onclick = null; };
}
""",
    )
    delivery(data={
        'content': base64.b64encode(content).decode('ascii'),
        'filename': filename,
        'mime': mime,
    }, key=f'delivery_{uuid.uuid4().hex}')


def codes(text):
    return list(dict.fromkeys(re.findall(r'(?<!\d)\d{6}(?!\d)', text)))

# Independent stock-name lookup; no Streamlit UI inside cached functions.
FALLBACK_NAMES = {'600519':'贵州茅台','601398':'工商银行','300750':'宁德时代','002594':'比亚迪','688981':'中芯国际','601318':'中国平安','601899':'紫金矿业','600036':'招商银行','000333':'美的集团','600900':'长江电力'}

def parse_names(frame):
    for c,n in [('code','name'),('代码','名称'),('证券代码','证券简称'),('A股代码','A股简称')]:
        if c in frame.columns and n in frame.columns:
            result={}
            for code,name in frame[[c,n]].dropna().itertuples(index=False,name=None):
                code=str(code).strip().removesuffix('.0').zfill(6)
                name=str(name).strip()
                if re.fullmatch(r'\d{6}',code) and name: result[code]=name
            return result
    return {}

@st.cache_data(ttl=86400,show_spinner=False)
def stock_names():
    names={}
    for api,kwargs in [('stock_info_a_code_name',{}),('stock_info_sh_name_code',{'symbol':'主板A股'}),('stock_info_sh_name_code',{'symbol':'科创板'}),('stock_info_sz_name_code',{'symbol':'A股列表'}),('stock_info_bj_name_code',{})]:
        try:
            found=parse_names(getattr(ak,api)(**kwargs))
            names.update(found)
            if api=='stock_info_a_code_name' and len(found)>=5000: break
        except Exception:
            continue
    return {**FALLBACK_NAMES,**names},len(names)

def clean(raw, mapping):
    x=raw[list(mapping)].rename(columns=mapping).copy()
    x['date']=pd.to_datetime(x.date.astype(str),errors='coerce').dt.normalize()
    for c in x.columns.drop('date'): x[c]=pd.to_numeric(x[c],errors='coerce')
    today=pd.Timestamp.now(tz='Asia/Shanghai').tz_localize(None).normalize()
    if x.date.isna().any() or (x.date>today).any(): raise ValueError('原始日期无效或超前')
    duplicates=x[x.date.duplicated(keep=False)]
    if not duplicates.empty and duplicates.groupby('date').nunique(dropna=False).gt(1).any().any(): raise ValueError('同日原始数据冲突')
    for c in x.columns.drop('date'):
        x[c]=x[c].where(np.isfinite(x[c]))
    if 'close' in x and (x.close.dropna()<=0).any(): raise ValueError('收盘价非正数')
    if 'bond' in x and not x.bond.dropna().between(-5,20).all(): raise ValueError('国债收益率超出宽范围')
    return x.sort_values('date').drop_duplicates('date',keep='last')

def rank(s, minimum=252):
    # Exact inclusive 3652-day window; exclude current observation from rank.
    from bisect import bisect_left, bisect_right, insort
    values=s.to_numpy(dtype=float); dates=s.index.asi8
    span=pd.Timedelta(days=3652).value
    # pandas >=2 can store datetime indices in units other than ns.
    dates=s.index.to_numpy(dtype='datetime64[ns]').astype('int64')
    result=np.full(len(s),np.nan); window=[]; left=0
    for i,value in enumerate(values):
        while left<i and dates[left]<dates[i]-span:
            old=values[left]
            if np.isfinite(old): window.pop(bisect_left(window,old))
            left+=1
        if np.isfinite(value):
            if len(window)>=minimum: result[i]=100*bisect_right(window,value)/len(window)
            insort(window,value)
    return pd.Series(result,index=s.index,name=s.name)

def combine(price,pe,bond,pb=None):
    x=price.merge(pe,on='date',how='left').merge(bond,on='date',how='left').sort_values('date').set_index('date')
    if pb is not None: x=x.join(pb.set_index('date'),how='left')
    x.attrs['bond_source']=bond.attrs.get('bond_source','未知')
    x.attrs['bond_storage_status']=bond.attrs.get('storage_status','')
    x['pe_raw']=x.pe; x['pe']=x.pe.where(np.isfinite(x.pe)&(x.pe>0)); x['bond']=x.bond.where(x.bond.between(-5,20)); x['erp']=100/x.pe-x.bond
    for n in [20,60,120,250]: x[f'MA{n}']=x.close.rolling(n).mean()
    return x

def quality_status(x):
    if any('历史快照' in x.attrs.get(k,'') for k in ('storage_status','bond_storage_status')): return '历史快照'
    return '未独立核验'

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
    x['rank']=rank(x.erp,120)
    return x

st.set_page_config(page_title='股债性价比',layout='wide')
st.markdown("""<style>
html, body, [data-testid="stAppViewContainer"] {font-size:18px;}
.stMarkdown p, [data-testid="stWidgetLabel"] p, [data-testid="stCaptionContainer"] p, [data-testid="stMetricLabel"] p {font-size:18px !important; line-height:1.45;}
.stButton button, .stDownloadButton button, input, textarea, [data-baseweb="select"] {font-size:18px !important;}
[data-testid="stMetricValue"] {font-size:2rem !important;}
[data-testid="stRadio"] label {font-size:18px !important;}
.block-container {padding-top:2rem; padding-bottom:2rem;}
[data-testid="stVerticalBlock"] {gap:0.65rem;}


/* Nested navigation, native buttons without radio markers. */
.st-key-jelly_primary [data-testid="stHorizontalBlock"] {flex-wrap:wrap!important; gap:6px!important;}
.st-key-jelly_primary [data-testid="stColumn"] {flex:1 1 125px!important; min-width:0!important;}
.st-key-jelly_primary button {border:0!important; padding:6px 9px!important; min-height:40px; border-radius:12px!important; white-space:nowrap;}
.st-key-jelly_primary button[kind="primary"] {background:#E05260!important; color:white!important;}
.st-key-jelly_primary button[kind="primary"] p {color:white!important;}
.st-key-jelly_expanded {background:#FFF0F2; border:1px solid #F0B8C0; border-radius:16px; padding:10px;}
.st-key-jelly_expanded button[kind="secondary"] {background:white!important; color:#333!important;}
.st-key-jelly_expanded button[kind="secondary"] p {color:#333!important;}
.st-key-jelly_primary button:active {background:#E05260!important; color:white!important;}
[data-testid="stProgress"] [role="progressbar"] > div {background-color:#E05260!important;}
</style>""", unsafe_allow_html=True)
START='20130101'

# Direct public endpoints; server-side requests, no browser script injection.
import requests
from datetime import timedelta

@st.cache_resource
def api_health():
    return {}, Lock()

def direct_get(label,url,params=None,encoding=None):
    start=time.monotonic(); health,lock=api_health()
    try:
        r=requests.get(url,params=params,headers={'User-Agent':'Mozilla/5.0','Referer': 'https://www.csindex.com.cn/' if 'csindex.com.cn' in url else 'https://finance.qq.com/' if 'gtimg' in url or 'qq.com' in url else 'https://finance.sina.com.cn/' if 'sina' in url else 'https://data.eastmoney.com/'},timeout=(3,8))
        r.raise_for_status()
        result=r.content.decode(encoding,errors='replace') if encoding else r.json()
        with lock: health[label]=('HTTP响应成功',round(time.monotonic()-start,2),pd.Timestamp.now(tz='Asia/Shanghai').strftime('%Y/%m/%d %H:%M:%S'))
        return result
    except Exception:
        with lock: health[label]=('请求失败',round(time.monotonic()-start,2),pd.Timestamp.now(tz='Asia/Shanghai').strftime('%Y/%m/%d %H:%M:%S'))
        raise

def em_pages(report,columns,datecol,filter_value=None,since=None):
    rows=[]; seen=set()
    for page in range(1,41):
        params=dict(reportName=report,columns=columns,pageNumber=page,pageSize=500,sortColumns=datecol,sortTypes=-1)
        if filter_value: params['filter']=filter_value
        obj=direct_get(report,'https://datacenter-web.eastmoney.com/api/data/v1/get',params)
        result=obj.get('result') or {}; data=result.get('data') or []
        if not data:
            if page==1: raise ValueError('接口无数据')
            break
        signature=str(data[0])+str(data[-1])
        if signature in seen: raise ValueError('分页重复')
        seen.add(signature); rows.extend(data)
        if page>=int(result.get('pages') or 40) or len(data)<500: break
        if min(str(r.get(datecol,''))[:10] for r in data)<=(since or '2013-01-01'): break
    return pd.DataFrame(rows)

def direct_bond(since=None):
    x=clean(em_pages('RPTA_WEB_TREASURYYIELD','SOLAR_DATE,EMM00166466','SOLAR_DATE',since=since),{'SOLAR_DATE':'date','EMM00166466':'bond'})
    x=x[x.bond.between(-5,20)]; x.attrs['bond_source']='东方财富原始API'
    if x.empty: raise ValueError('无有效国债')
    return x

def direct_pe(code,since=None):
    raw=em_pages('RPT_VALUEANALYSIS_DET','SECURITY_CODE,SECURITY_NAME_ABBR,TRADE_DATE,PE_TTM,PB_MRQ,CLOSE_PRICE','TRADE_DATE',f'(SECURITY_CODE="{code}")',since=since)
    if not raw.SECURITY_CODE.astype(str).str.zfill(6).eq(code).all(): raise ValueError('股票身份不符')
    return clean(raw,{'TRADE_DATE':'date','PE_TTM':'pe'})

def direct_index(since=None):
    obj=direct_get('中证原始API','https://www.csindex.com.cn/csindex-home/perf/index-perf',dict(indexCode='000985',startDate=since.replace('-','') if since else START,endDate=pd.Timestamp.now(tz='Asia/Shanghai').strftime('%Y%m%d')))
    data=obj.get('data') if isinstance(obj,dict) else obj
    if isinstance(data,dict): data=data.get('data') or data.get('list')
    x=clean(pd.DataFrame(data),{'tradeDate':'date','peg':'pe'})
    if not x.pe.gt(0).any(): raise ValueError('无有效PE')
    return x

def direct_sina(symbol,count=4000):
    data=direct_get('新浪日线','https://money.finance.sina.com.cn/quotes_service/api/json_v2.php/CN_MarketData.getKLineData',dict(symbol=symbol,scale=240,ma='no',datalen=count))
    return clean(pd.DataFrame(data),{'day':'date','close':'close'}).dropna(subset=['close'])

def direct_qq_price(symbol,adjust):
    if adjust not in ('','qfq','hfq'): raise ValueError('复权参数不支持')
    end=pd.Timestamp.now(tz='Asia/Shanghai').date(); frames=[]
    while end>=pd.Timestamp('2013-01-01').date():
        begin=max(pd.Timestamp('2013-01-01').date(),end-timedelta(days=700))
        obj=direct_get('腾讯日线','https://proxy.finance.qq.com/ifzqgtimg/appstock/app/newfqkline/get',{'param':f'{symbol},day,{begin},{end},2000,{adjust}'})
        data=obj['data'][symbol]; rows=data.get(adjust+'day') if adjust else data.get('day')
        # Never silently substitute unadjusted prices for adjusted prices.
        if rows: frames.extend([r[:3] for r in rows])
        elif data.get('day') and adjust: raise ValueError('未返回指定复权口径')
        end=begin-timedelta(days=1)
    return clean(pd.DataFrame(frames,columns=['date','open','close']),{'date':'date','close':'close'}).dropna(subset=['close'])

def quote_symbol(c):
    return ('sh' if c.startswith('6') else 'sz' if c.startswith(('0','3')) else 'bj')+c

def parse_qq_quotes(text):
    rows=[]
    for symbol,body in re.findall(r'v_((?:sh|sz|bj)\d{6})="([^"\n]*)"',text):
        f=body.split('~')
        if len(f)>39 and f[2]==symbol[2:]: rows.append((f[2],f[1],f[39]))
    x=pd.DataFrame(rows,columns=['代码','名称','市盈率-动态']); x['市盈率-动态']=pd.to_numeric(x['市盈率-动态'],errors='coerce')
    return x.drop_duplicates('代码')

def direct_snapshot():
    names,count=stock_names()
    if count<4000: raise ValueError('股票名单覆盖不足')
    pool=list(names); frames=[]; failed=0
    for i in range(0,len(pool),80):
        try:
            raw=direct_get('腾讯批量行情','https://qt.gtimg.cn/q='+','.join(map(quote_symbol,pool[i:i+80])),encoding='gbk')
            frames.append(parse_qq_quotes(raw))
        except Exception:
            failed+=1
            if failed>=3 and not frames: raise
    if not frames: raise ValueError('腾讯行情无数据')
    x=pd.concat(frames).drop_duplicates('代码'); x=x[x['代码'].isin(pool)]
    if not x['市盈率-动态'].gt(0).any() or len(x)<.9*len(pool): raise ValueError('腾讯行情覆盖不足90%')
    return x,pd.Timestamp.now(tz='Asia/Shanghai').strftime('%Y/%m/%d %H:%M:%S'),f'腾讯原始API PE-TTM 盘中初筛（返回 {len(x)}/{len(pool)}）'

@st.cache_data(ttl=3600,show_spinner=False)
def suggest_names(query):
    raw=direct_get('新浪联想搜索','https://suggest3.sinajs.cn/suggest/type=11,12&key='+requests.utils.quote(query,safe=''),encoding='gbk')
    match=re.search(r'="([^"]*)"',raw); out={}
    if match:
        for row in match[1].split(';'):
            f=row.split(',')
            if len(f)>=4 and f[1]=='11' and re.fullmatch(r'\d{6}',f[2]): out[f[2]]=f[0]
    return out

def match_stock_names(query,names):
    q=''.join(query.split()).casefold()
    if not q: return []
    def norm(v): return ''.join(str(v).split()).casefold()
    hits=[c for c,n in names.items() if q in norm(n) or q in c]
    return sorted(hits,key=lambda c:(0 if q in (c,norm(names[c])) else 1 if c.startswith(q) or norm(names[c]).startswith(q) else 2,c))

def stock_search(query):
    names,count=stock_names()
    names=dict(names)
    if count<5000 or not match_stock_names(query,names):
        try: names.update(suggest_names(query))
        except Exception: pass
    return names,match_stock_names(query,names),count

@st.cache_data(ttl=3600,show_spinner=False)
def tushare_probe_cached(day):
    return backups.tushare_probe(day)


def data_health_page():
    st.subheader('数据源运行状态')
    st.caption('仅显示本进程最近一次原始API HTTP请求；响应成功不代表数据字段或覆盖率已通过核验。')
    health,lock=api_health()
    with lock: rows=[(k,*v) for k,v in health.items()]
    if rows: st.dataframe(pd.DataFrame(rows,columns=['接口','请求状态','耗时（秒）','北京时间']),hide_index=True)
    else: st.info('尚无请求记录，请先查询大盘或个股。')

    with st.expander('备用接口与国债核验'):
        credentials = {'Tushare': ('TUSHARE_TOKEN',), '理杏仁': ('LIXINGER_TOKEN',),
                       '米筐': ('RQDATA_USERNAME','RQDATA_PASSWORD'),
                       '聚宽': ('JQDATA_USERNAME','JQDATA_PASSWORD')}
        for provider, keys in credentials.items():
            configured = all(os.environ.get(key) for key in keys)
            st.caption(provider+'：'+('已配置，权限以实际查询为准' if configured else '未配置'))
        if os.environ.get('TUSHARE_TOKEN') and st.button('测试 Tushare 接口权限'):
            with st.spinner('正在测试五个只读接口'):
                day=pd.Timestamp.now(tz='Asia/Shanghai').strftime('%Y%m%d')
                st.dataframe(pd.DataFrame(tushare_probe_cached(day)),hide_index=True)
        st.caption('BaoStock：沪深股票不复权日线备用。')
        benchmark = st.selectbox('10年期国债对照曲线', ['中债','中国货币网'])
        if st.button('获取最近14天同日对照'):
            end=pd.Timestamp.now(tz='Asia/Shanghai').date()
            fetch=backups.chinabond_10y if benchmark=='中债' else backups.chinamoney_10y
            try:
                reference=fetch(end-timedelta(days=14),end)
            except requests.Timeout:
                st.warning(benchmark+'请求超时。')
                return
            except requests.HTTPError as exc:
                status=exc.response.status_code if exc.response is not None else '未知'
                st.warning(f'{benchmark}请求失败（HTTP {status}）。')
                return
            except requests.RequestException:
                st.warning(benchmark+'网络连接失败。')
                return
            except (ValueError, TypeError, KeyError):
                st.warning(benchmark+'返回的数据格式或字段未通过校验。')
                return
            if reference.empty:
                st.info(benchmark+'未返回最近14天的10年期记录。')
                return
            try:
                current=bond()[['date','bond']].rename(columns={'bond':'系统收益率（%）'})
                comparison=current.merge(reference,on='date',validate='one_to_one')
            except Exception:
                st.warning('已取得对照曲线，系统国债数据暂不可用于同日比较。')
                st.dataframe(reference,hide_index=True)
                return
            field=benchmark+'到期收益率（%）'
            comparison['差值（基点）']=(100*(comparison['系统收益率（%）']-comparison[field])).round(2)
            if comparison.empty: st.info('最近14天无可比的同日记录。')
            else: st.dataframe(comparison,hide_index=True)
            st.caption('对照结果仅用于核验。底层曲线口径可能不同。')

# V6.4: durable-on-disk snapshots, isolated by instrument and adjustment.
import sqlite3
from contextlib import closing
import os
import json
from io import StringIO
from pathlib import Path

DB_PATH=Path(os.environ.get('ERP_DB_PATH',str(Path(__file__).resolve().parent/'erp_history.sqlite3')))

def db_connect():
    DB_PATH.parent.mkdir(parents=True,exist_ok=True)
    con=sqlite3.connect(str(DB_PATH),timeout=15)
    con.execute('CREATE TABLE IF NOT EXISTS history_v1 (key TEXT PRIMARY KEY, payload TEXT NOT NULL, attrs TEXT NOT NULL, saved REAL NOT NULL, checked REAL NOT NULL, last_day TEXT NOT NULL, samples INTEGER NOT NULL)')
    return con

def db_read(key):
    try:
        with closing(db_connect()) as con, con:
            row=con.execute('SELECT payload,attrs,saved,checked,last_day,samples FROM history_v1 WHERE key=?',(key,)).fetchone()
        if row is None: return None
        x=pd.read_json(StringIO(row[0]),orient='table')
        x.attrs=json.loads(row[1]); return x,*row[2:]
    except Exception: return None

def db_write(key,x,last_day,samples):
    try:
        now=time.time()
        with closing(db_connect()) as con, con:
            con.execute('INSERT INTO history_v1 VALUES (?,?,?,?,?,?,?) ON CONFLICT(key) DO UPDATE SET payload=excluded.payload,attrs=excluded.attrs,saved=excluded.saved,checked=excluded.checked,last_day=excluded.last_day,samples=excluded.samples WHERE excluded.last_day>=history_v1.last_day AND excluded.samples>=history_v1.samples',(key,x.to_json(orient='table',date_format='iso',double_precision=15),json.dumps(x.attrs,ensure_ascii=False,default=str),now,now,last_day,samples))
        return True
    except Exception: return False

def db_expire():
    try:
        with closing(db_connect()) as con, con: con.execute('UPDATE history_v1 SET checked=0')
    except Exception: pass

def snapshot(key,fetch,ttl=900,column='erp'):
    old=db_read(key)
    def cached(reason):
        x=old[0].copy(); x.attrs.update(storage_status=reason,storage_saved_at=pd.Timestamp(old[1],unit='s',tz='UTC').tz_convert('Asia/Shanghai').strftime('%Y/%m/%d %H:%M:%S')); return x
    if old and time.time()-old[2]<ttl: return cached('数据库缓存')
    try:
        x=fetch(); valid=x[column].dropna()
        if '历史快照' in x.attrs.get('bond_storage_status',''):
            if old: return cached('国债在线请求失败，使用历史快照')
            x.attrs['storage_status']='国债使用历史快照'; return x
        if valid.empty: raise ValueError('无有效数据')
        last=pd.Timestamp(valid.index.max() if column=='erp' else x.loc[valid.index,'date'].max()).strftime('%Y-%m-%d')
        n=len(valid)
        if old and (last<old[3] or (last==old[3] and n<old[4])):
            return cached('在线数据覆盖退化，使用历史快照')
        x.attrs['storage_status']='在线更新'
        if not db_write(key,x,last,n): x.attrs['storage_status']='在线更新（数据库写入失败）'
        return x
    except Exception as e:
        if old: return cached('在线请求失败，使用历史快照：'+str(e)[:100])
        raise

def storage_note(x):
    status=x.attrs.get('storage_status','')
    if '历史快照' in status: st.warning(status+'；保存时间：'+x.attrs.get('storage_saved_at','未知')+'。非最新在线数据。')
    elif status: st.caption('数据读取方式：'+status)

def database_page():
    st.subheader('历史数据库')
    st.caption('SQLite 本地历史快照及原始数据缓存；原始接口默认回查30天，每7天完整复核。前后复权仍完整获取，避免复权基准变化。；云服务器重启或重新部署可能丢失。不是永久云数据库。')
    try:
        with closing(db_connect()) as con, con:
            rows=con.execute('SELECT key,last_day,samples,saved FROM history_v1 ORDER BY saved DESC').fetchall()
        table=pd.DataFrame(rows,columns=['数据项目','最近有效日期','有效样本','保存时间'])
        st.metric('已保存数据项目',len(table))
        if len(table):
            table['保存时间']=pd.to_datetime(table['保存时间'],unit='s',utc=True).dt.tz_convert('Asia/Shanghai').dt.strftime('%Y/%m/%d %H:%M:%S')
            st.dataframe(table,hide_index=True)
            key=st.selectbox('导出历史快照',table['数据项目'].tolist())
            record=db_read(key)
            if record: export_buttons(record[0],'history_'+key.replace(':','_'),True)
        else: st.info('首次查询大盘或个股后自动保存。')
    except Exception as e: st.warning('数据库不可用：'+str(e))

def incremental_raw(key, fetch, datecol='date', full_days=7):
    old=db_read('raw:'+key)
    now=time.time()
    if old and now-old[2]<900:
        return old[0].copy()
    full_at=float(old[0].attrs.get('full_at',0)) if old else 0
    since=None
    if old and now-full_at<full_days*86400:
        since=(pd.Timestamp(old[3])-pd.Timedelta(days=30)).strftime('%Y-%m-%d')
    fresh=fetch(since)
    if fresh.empty: raise ValueError('增量接口无数据')
    fresh=fresh.copy()
    if since:
        previous=old[0]
        overlap=previous[datecol].isin(fresh[datecol])
        if not overlap.any(): raise ValueError('增量数据无重叠，拒绝合并')
        # Preserve missing historical dates; new observations replace matching dates.
        attrs=dict(fresh.attrs)
        fresh=pd.concat([previous,fresh],ignore_index=True).drop_duplicates(datecol,keep='last').sort_values(datecol)
        fresh.attrs=attrs
    fresh.attrs['full_at']=full_at if since else now
    fresh.attrs['update_mode']='增量更新' if since else '完整更新'
    last=pd.Timestamp(fresh[datecol].max()).strftime('%Y-%m-%d')
    if old and (last<old[3] or len(fresh)<old[4]): raise ValueError('原始历史覆盖退化')
    db_write('raw:'+key,fresh,last,len(fresh))
    return fresh

def bond_online():
    errors=[]
    try: return incremental_raw("bond:em",direct_bond)
    except Exception as e: errors.append(str(e)[:100])
    for label,names,kwargs,mapping in [
        ('东方财富',['bond_zh_us_yield_em','bond_zh_us_rate'],{'start_date':START},{'日期':'date','中国国债收益率10年':'bond'}),
        ('新浪国债',['bond_gb_zh_sina'],{'symbol':'中国10年期国债'},{'date':'date','close':'bond'})]:
        try:
            x=clean(call_api(names,**kwargs),mapping); x=x[x.bond.between(-5,20)]
            if x.empty: raise ValueError('无有效收益率')
            x.attrs['bond_source']=label
            return x
        except Exception as e: errors.append(label+': '+str(e)[:100])
    raise RuntimeError('国债接口失败：'+'；'.join(errors))
@st.cache_data(ttl=900,show_spinner=False)
def index_data(code):
    end=pd.Timestamp.now(tz='Asia/Shanghai').strftime('%Y%m%d')
    if code=='950125':
        reply=direct_get('中证指数950125','https://www.csindex.com.cn/csindex-home/perf/index-perf',
                         {'indexCode':code,'startDate':START,'endDate':end})
        raw=pd.DataFrame(reply.get('data')).rename(columns={
            'indexCode':'指数代码','tradeDate':'日期','close':'收盘','peg':'滚动市盈率',
        })
    else:
        raw=ak.index_hist_csindex(symbol=code,start_date=START,end_date=end)
    if raw is None or raw.empty: raise ValueError('中证接口空响应：'+code)
    if '指数代码' not in raw: raise ValueError('中证接口缺少指数身份字段：'+code)
    if not raw['指数代码'].astype(str).str.strip().str.replace(r'\.0$','',regex=True).str.zfill(6).eq(code).all(): raise ValueError('中证回包指数身份不一致：'+code)
    if '日期' not in raw: raise ValueError('中证接口缺少交易日期：'+code)
    return raw
def market_online():
    report_stage(10, "获取大盘价格")

    try:
        price=incremental_raw('index:sina',lambda since:direct_sina('sh000001',max(60,(pd.Timestamp.now().normalize()-pd.Timestamp(since)).days+10) if since else 4000)); price_source='新浪原始API'
        if price.empty: raise ValueError('无日线')
    except Exception:
        try:
            price=direct_qq_price('sh000001',''); price_source='腾讯原始API'
            if price.empty: raise ValueError('无日线')
        except Exception:
            price=clean(ak.index_zh_daily_sina(symbol='sh000001'),{'date':'date','close':'close'}); price_source='AKShare新浪'

    report_stage(30, "获取指数估值")
    try: pe=incremental_raw("index:csindex",direct_index); valuation_source='中证原始API'
    except Exception: pe=clean(index_data('000985'),{'日期':'date','滚动市盈率':'pe'}); valuation_source='AKShare中证'

    report_stage(50, "获取国债收益率")
    b=bond()
    report_stage(75, "计算ERP及历史统计")
    x=finish(combine(price,pe,b)); x.attrs.update(price_source=price_source,valuation_source=valuation_source,dataset_identity='market:000985',adjust='指数点位'); return x
def finish(x,individual=False):
    today=pd.Timestamp.now(tz='Asia/Shanghai').tz_localize(None).normalize()
    cutoff=today+pd.Timedelta(days=1) if pd.Timestamp.now(tz='Asia/Shanghai').hour>=20 else today
    x=x.loc[(x.index<cutoff)&(x.index>=pd.Timestamp('2013-01-01'))]
    if not x.erp.notna().any(): raise ValueError('无有效同日估值数据')
    # Recompute ranks after the same date cutoff used by bands and quality checks.
    x=x.copy(); x['pe_rank']=rank(x.pe)
    if not individual: x['rank']=rank(x.erp)
    if 'pb' in x: x['pb_rank']=rank(x.pb.where(x.pb>0))
    x=stock_bands(x) if individual else bands(x)
    x.attrs['fetched_at']=pd.Timestamp.now(tz='Asia/Shanghai').strftime('%Y/%m/%d %H:%M:%S')
    return x
def call_api(names, **kwargs):
    errors=[]
    for name in names:
        try:
            fn=getattr(ak,name,None)
            if callable(fn): return fn(**kwargs)
        except Exception as e: errors.append(name+': '+str(e)[:100])
    raise RuntimeError('接口不可用：'+'；'.join(errors or names))

@st.cache_resource
def source_preferences():
    return {}, Lock()

@st.cache_data(ttl=900,show_spinner=False)
def stock_price(code,adjust=""):
    symbol=('sh' if code.startswith('6') else 'sz' if code.startswith(('0','3')) else 'bj')+code
    end=pd.Timestamp.now(tz='Asia/Shanghai').strftime('%Y%m%d')
    errors=[]
    try:
        p=direct_qq_price(symbol,adjust) if adjust else incremental_raw("price:sina:"+code,lambda since:direct_sina(symbol,max(60,(pd.Timestamp.now().normalize()-pd.Timestamp(since)).days+10) if since else 4000))
        if p.empty or not p.close.gt(0).all(): raise ValueError("无有效价格")
        return p,"腾讯原始API" if adjust else "新浪原始API"
    except Exception as e: errors.append(str(e)[:100])
    sources = [
        ('东方财富',['stock_zh_a_hist_em','stock_zh_a_hist'],dict(symbol=code,period='daily',start_date=START,end_date=end,adjust=adjust),{'日期':'date','收盘':'close'}),
        ('新浪',['stock_zh_a_hist_sina','stock_zh_a_daily_sina','stock_zh_a_daily'],dict(symbol=symbol,start_date=START,end_date=end,adjust=adjust),{'date':'date','close':'close'}),
        ('腾讯',['stock_zh_a_hist_tx'],dict(symbol=symbol,start_date=START,end_date=end,adjust=adjust),{'date':'date','close':'close'})]
    preferences, lock = source_preferences()
    with lock: preferred = preferences.get(code)
    sources.sort(key=lambda item: item[0] != preferred)
    for source,names,kwargs,mapping in sources:
        try:
            p=clean(call_api(names,**kwargs),mapping).dropna(subset=['close'])
            if adjust=='': p=p[p.close>0]
            if p.empty: raise ValueError('无行情')
            with lock: preferences[code]=source
            return p,source
        except Exception as e: errors.append(source+': '+str(e)[:120])
    if not adjust:
        try:
            p=clean(backups.baostock_daily(code,'2013-01-01',pd.Timestamp(end).date().isoformat()),{'date':'date','close':'close'}).dropna(subset=['close'])
            if not p.empty: return p,'BaoStock 不复权日线'
            raise ValueError('无有效收盘价')
        except Exception as e: errors.append('BaoStock：'+str(e)[:100])
    raise RuntimeError('行情接口均失败：'+'；'.join(errors))

@st.cache_data(ttl=3600,show_spinner=False)
def valuation(code,label,day):
    if label=='东方财富原始API': return incremental_raw('pe:em:'+code,lambda since:direct_pe(code,since))
    if label=='百度股市通':
        return clean(call_api(['stock_zh_valuation_baidu'],symbol=code,indicator='市盈率(TTM)',period='全部'),{'date':'date','value':'pe'})
    if label=='乐咕乐股':
        return clean(call_api(['stock_a_indicator_lg','stock_a_valuation_lg'],symbol=code),{'trade_date':'date','pe_ttm':'pe'})
    return clean(call_api(['stock_value_em'],symbol=code),{'数据日期':'date','PE(TTM)':'pe'})

def stock_online(code,adjust="",_shared_bond=None,deep=False):
    report_stage(10, "获取个股价格及国债")
    if _shared_bond is None:
        with ThreadPoolExecutor(max_workers=2) as executor:
            pf=executor.submit(stock_price,code,adjust); bf=executor.submit(bond)
            p,source=pf.result(); shared_bond=bf.result()
    else:
        p,source=stock_price(code,adjust); shared_bond=_shared_bond
    candidates=[]; errors=[]
    day=pd.Timestamp.now(tz='Asia/Shanghai').strftime('%Y-%m-%d')
    now=pd.Timestamp.now(tz='Asia/Shanghai'); cutoff=now.tz_localize(None).normalize()+pd.Timedelta(days=int(now.hour>=20))
    labels=['东方财富原始API','百度股市通','东方财富估值','乐咕乐股']
    preferences,lock=source_preferences()
    with lock: preferred=preferences.get('valuation:'+code)
    labels.sort(key=lambda label:label!=preferred)
    for i,label in enumerate(labels):
        report_stage(30+i*13,f'估值来源 {i+1}/4：{label}')
        try:
            pe=valuation(code,label,day)
            trial=combine(p,pe,shared_bond)
            trial=trial.loc[(trial.index<cutoff)&(trial.index>=pd.Timestamp('2013-01-01'))]
            valid=trial.erp.dropna()
            if valid.empty: raise ValueError('无有效同日估值数据')
            candidates.append((trial,label))
            # Fast path requires current aligned data and substantial historical coverage.
            if not deep and valid.index[-1]==trial.close.last_valid_index() and (cutoff-valid.index[-1]).days<=7 and len(valid)>=253 and len(valid)/len(trial)>=.9:
                break
        except Exception as e: errors.append(label+': '+str(e)[:100])
    if not candidates: raise RuntimeError('股价已获取，但估值失败：'+'；'.join(errors))
    report_stage(85,'计算历史ERP及分位')
    trial,label=max(candidates,key=lambda t:(t[0].erp.last_valid_index(),t[0].erp.count()))
    x=finish(trial,individual=True)
    with lock: preferences['valuation:'+code]=label
    x.attrs.update(valuation_source=label,valuation_attempts='；'.join(f'{name}: ERP截至 {date_label(t.erp.last_valid_index())}' for t,name in candidates)+('；失败：'+'；'.join(errors) if errors else ''),adjust=adjust or '不复权',price_source=source,stock_code=code)
    return x
def bond():
    return snapshot('bond:10Y',bond_online,3600,'bond')

def market():
    return snapshot('market:v715:000985',market_online)

def stock(code,adjust="",_shared_bond=None,deep=False):
    return snapshot('stock:v682:'+code+':'+(adjust or 'raw')+(':deep' if deep else ''),lambda:stock_online(code,adjust,_shared_bond,deep))

def date_label(value):
    d=pd.Timestamp(value)
    return f'{d.year}/{d.month}/{d.day}'
def time_axis(fig, bottom_axis=None):
    """Date ticks always include year; only the bottom shared axis has a slider."""
    fig.update_xaxes(type='date', fixedrange=False, hoverformat='%Y/%m/%d',
        tickformat='%Y/%m', tickformatstops=[
            dict(dtickrange=[None, 'M1'], value='%Y/%m/%d'),
            dict(dtickrange=['M1', 'M12'], value='%Y/%m'),
            dict(dtickrange=['M12', None], value='%Y年')],
        nticks=5, tickfont=dict(size=12), rangeslider=dict(visible=False))
    target=fig.layout[bottom_axis or 'xaxis']
    target.update(showticklabels=True, rangeslider=dict(visible=True, thickness=.12,
        bgcolor='#F5E9EB', bordercolor='#E05260', borderwidth=1))

def chart(x,title):
    st.markdown("""<div style="display:flex;flex-wrap:wrap;gap:8px 18px;font-size:14px;margin:8px 0">
    <span><span style="color:#A33D50">■</span> 红色背景：机会观察区</span>
    <span><span style="color:#739ACB">■</span> 蓝色背景：风险观察区</span>
    <span><span style="color:#A66B08">━</span> 金线：历史均值</span>
    <span><span style="color:#A33D50">━</span> 酒红线：股价 / ERP走势</span>
    </div>""", unsafe_allow_html=True)
    st.caption('红色虚线：均值上方1/2个标准差；蓝色虚线：均值下方1/2个标准差。上图背景达到±1个标准差才标记观察区；下图填色仅表示ERP高于或低于均值。颜色不是买卖信号。')
    x=x.copy()
    x.loc[x.erp.isna(),['mean','std','z']]=np.nan
    if x.erp.notna().sum()==0: st.warning('当前显示区间没有有效ERP，请扩大时间范围。')
    f=make_subplots(rows=2,cols=1,shared_xaxes=True,row_heights=[.59,.41],vertical_spacing=.06)
    red='#a33d50'; blue='#739acb'
    f.add_trace(go.Scatter(x=x.index,y=x.close,name=title,line=dict(color=red,width=1.5)),row=1,col=1)
    eligible=x['prior_count'].ge(252) if 'prior_count' in x else x.z.notna()
    zone=x.z.where(eligible).map(lambda v: 1 if v>=1 else -1 if v<=-1 else 0)
    groups=zone.ne(zone.shift()).cumsum()
    for _,g in zone.groupby(groups):
        if g.iloc[0]:
            end=g.index[-1]+pd.Timedelta(days=1)
            f.add_vrect(x0=g.index[0],x1=end,fillcolor=red if g.iloc[0]>0 else blue,opacity=.18,line_width=0,layer='below',row=1,col=1)
    for k, color in [(1,red),(-1,blue)]:
        f.add_trace(go.Scatter(x=x.index,y=x['mean'],line=dict(width=0),showlegend=False,hoverinfo='skip'),row=2,col=1)
        f.add_trace(go.Scatter(x=x.index,y=x.erp.where((x.erp-x['mean'])*k>=0,x['mean']).where(x.erp.notna()),fill='tonexty',fillcolor='rgba(163,61,80,.20)' if k==1 else 'rgba(115,154,203,.25)',line=dict(width=0),showlegend=False,hoverinfo='skip'),row=2,col=1)
    for k in [-2,-1,1,2]:
        f.add_trace(go.Scatter(x=x.index,y=x['mean']+k*x['std'],name=f'均值{k:+d}σ',line=dict(color=('#C94A56' if k>0 else '#356BA8'),dash='dash' if abs(k)==1 else 'dot',width=1.8),legendrank=30+k),row=2,col=1)
    f.add_trace(go.Scatter(x=x.index,y=x['mean'],name='历史均值',line=dict(color='#A66B08',width=3),legendrank=10,connectgaps=False),row=2,col=1)
    f.add_trace(go.Scatter(x=x.index,y=x.erp,name='ERP',line=dict(color=red,width=2),legendrank=20,connectgaps=False),row=2,col=1)
    f.update_yaxes(title_text='价格 / 点位',row=1,col=1); f.update_yaxes(title_text='ERP（百分点）',row=2,col=1)
    f.update_layout(template='plotly_white',height=650,hovermode='x unified',legend=dict(orientation='h',y=1.02,yanchor='bottom'),margin=dict(l=10,r=10,t=100,b=45))
    f.update_yaxes(fixedrange=True)
    time_axis(f, 'xaxis2')
    f.update_traces(xhoverformat='%Y/%-m/%-d'); f.update_layout(dragmode='pan',font=dict(size=16),legend=dict(font=dict(size=14)))
    st.plotly_chart(f,use_container_width=True,config={'scrollZoom':False,'displaylogo':False,'displayModeBar':True,'modeBarButtonsToRemove':['zoom2d','pan2d','select2d','lasso2d','autoScale2d','toImage','toggleSpikelines','hoverClosestCartesian','hoverCompareCartesian']})
def summary(x):
    if '历史快照' in x.attrs.get('storage_status',''): storage_note(x)
    if '历史快照' in x.attrs.get('bond_storage_status',''): st.warning('国债使用历史快照，请核对共同数据日。')
    latest=x.close.dropna(); a=x.dropna(subset=['erp']).iloc[-1]; c=st.columns(4)
    c[3].metric('最新可用收盘价',f'{latest.iloc[-1]:,.2f}')
    st.caption('数据日期：'+date_label(a.name) if latest.index[-1]==a.name else '股价：'+date_label(latest.index[-1])+'｜ERP：'+date_label(a.name))
    if latest.index[-1]>a.name:
        tail=x.loc[x.index>a.name]; raw=tail.get('pe_raw',tail.pe)
        st.warning(f'近期ERP缺失：{int(raw.isna().sum())}个价格日缺PE，{int(raw.le(0).sum())}日PE非正，{int(tail.bond.isna().sum())}日缺国债数据（可能重叠）。不能据此判断当前贵不贵。')
    c[0].metric('ERP对应日价格',f'{a.close:,.2f}'); c[1].metric('ERP',f'{a.erp:.2f}%'); c[2].metric('历史分位',f'{a["rank"]:.1f}%' if pd.notna(a['rank']) else '样本不足')
    age=(pd.Timestamp.now(tz='Asia/Shanghai').tz_localize(None).normalize()-a.name).days
    if '历史快照' in x.attrs.get('storage_status','') or '历史快照' in x.attrs.get('bond_storage_status',''): st.warning('备用历史数据，暂停当前估值信号')
    elif age>7: st.warning('数据可能过期，暂停信号')
    elif pd.isna(a.z): st.info('历史样本不足或波动为零，暂无信号')
    elif a.get('prior_count',252)<252: st.warning('短历史参考：不足252个此前样本，不提供正式机会或风险信号')
    else: st.info('机会观察区' if a.z>=1 else '风险观察区' if a.z<=-1 else '正常估值区')
def valuation_insight(x):
    """Deterministic interpretation; no new network calls or predictive score."""
    v=x.dropna(subset=['erp']); a=v.iloc[-1]
    state=quality_status(x)
    age=(pd.Timestamp.now(tz='Asia/Shanghai').tz_localize(None).normalize()-a.name).days
    prior=v.loc[(v.index>=a.name-pd.Timedelta(days=3652))&(v.index<a.name),'erp']
    n=len(prior)
    if n<60: return {'blocked':True,'reason':f'只有 {n} 个此前有效记录，至少需要60个。'}
    rank_value=float((prior<=a.erp).mean()*100)
    sd=prior.std() if n>=120 else np.nan
    z=float((a.erp-prior.mean())/sd) if np.isfinite(sd) and sd>0 else np.nan
    historical=age>15 or state=='历史快照' or x.close.last_valid_index()>a.name
    tier='完整分析' if n>=252 else '参考分析' if n>=120 else '初步分析'
    p=x.loc[:a.name]; close=p.close
    ret={n:float(close.iloc[-1]/close.iloc[-n-1]-1) for n in (20,60,250) if len(close)>n and np.isfinite(close.iloc[-n-1]) and close.iloc[-n-1]>0}
    trend='价格趋势样本不足' if 60 not in ret else ('近60个价格记录仍在下跌' if ret[60]<0 else '近60个价格记录上涨' if ret[60]>0 else '近60个价格记录持平')
    if z>=1 and rank_value>=80:
        view='相对估值吸引力较高'; advice='纳入观察名单，核对盈利可持续性及价格趋势；不要仅凭低估交易。'
    elif z<=-1 and rank_value<=20:
        view='相对估值吸引力较低'; advice='关注估值回撤风险，避免仅因近期上涨而追高。'
    else:
        view='中性观察 / 指标未形成一致极端信号'; advice='继续观察估值变化及盈利情况，不宜仅凭当前ERP作交易判断。'
    change=None
    if len(v)>1:
        b=v.iloc[-2]; change=(float(100/a.pe-100/b.pe),float(b.bond-a.bond),b.name)
    # Use only prior completed, non-overlapping events; fixed rank buckets avoid optimizing thresholds.
    p=p.copy(); p['bt_rank']=rank(p.erp,252)
    lo,hi=(80,100) if rank_value>=80 else (0,20) if rank_value<20 else (20,80)
    mask=p['bt_rank'].ge(lo)&(p['bt_rank'].le(hi) if hi==100 else p['bt_rank'].lt(hi))
    stats=[]
    for n in (20,60,120,250):
        r=event_samples(p,mask,n,cost=.001,independent=True)
        s=event_stats(r); stats.append({'持有期（价格记录）':n,**s})
    return dict(blocked=False,n=n,tier=tier,historical=historical,age=age,view=view,advice=advice,trend=trend,ret=ret,change=change,stats=stats,bucket=f'{lo}–{hi}%',state=state,date=a.name,rank=rank_value,z=z,erp=float(a.erp))

def insight_panel(x,title):
    st.markdown('#### 🧠 智能估值分析（大白话版）')
    d=valuation_insight(x)
    if d['blocked']:
        st.warning('现在还不能判断贵不贵：数据可能过期、不完整或历史记录太少。')
        st.caption(d['reason']); return
    a=x.dropna(subset=['erp']).iloc[-1]
    r=d['rank']; z=d['z']
    view='比过去大部分时候便宜' if r>=80 else '比过去大部分时候贵' if r<=20 else '处于历史中间水平'
    st.caption(f"{d['tier']} · {d['n']} 个此前有效记录")
    if d['historical']: st.warning('以下仅为历史分析，不能判断今天贵不贵。')
    elif d['age']>7: st.warning('数据已有滞后，请留意日期。')
    st.write(('**💰 当时贵不贵？** ' if d['historical'] else '**💰 最近有效日贵不贵？** ')+view+'（只和自身历史比较）。')
    st.write(f'**📊 和过去比怎么样？** ERP超过或等于过去约 {r:.1f}% 的有效记录。这个数字不是上涨概率。')
    st.write('**📈 ERP对应日前价格怎么走？** '+('近60个价格记录累计'+('上涨' if d['ret'][60]>0 else '下跌' if d['ret'][60]<0 else '持平')+f' {abs(d["ret"][60]):.1%}。' if 60 in d['ret'] else '记录不足，暂时无法判断。'))
    if d['change'] is not None:
        e,b,day=d['change']; delta=e+b
        st.write('**🔄 当时估值变化？** '+('相对国债更有吸引力' if delta>1e-8 else '相对国债吸引力下降' if delta< -1e-8 else '基本没变')+f'（相比 {date_label(day)}）。')
    st.write('**🎯 不同估值对应多少钱？**')
    if d['n']>=120 and 'prior_count' in x and x.attrs.get('adjust')=='不复权' and np.isfinite(a.close) and a.close>0 and np.isfinite(a.pe) and a.pe>0 and np.isfinite(a['mean']) and np.isfinite(a['std']) and a['std']>0:
        eps=a.close/a.pe
        rows=[]
        for label,k in [('明显偏便宜',2),('偏便宜',1),('历史平均水平',0),('偏贵',-1),('明显偏贵',-2)]:
            target=a['mean']+k*a['std']; denom=target+a.bond
            rows.append({'估值水平':label,'参考价格':f'{eps*100/denom:.2f} 元' if np.isfinite(denom) and denom>0 else '无法计算'})
        st.dataframe(pd.DataFrame(rows),hide_index=True,use_container_width=True)
        st.caption(('历史参考价格，非当前价格。' if d['historical'] else '')+'假设每股盈利和国债利率不变；按共同数据日的不复权价格与PE推算。不是目标价、支撑位或买卖点。')
    else: st.caption('仅在个股不复权价格及有效估值数据齐全时计算；大盘不反推点位。')
    st.write('**⚠️ 需要注意什么？** '+('ERP为负，股票盈利收益率低于国债收益率；即使比过去便宜，也不代表绝对便宜。' if d['erp']<0 else '比过去便宜也可能继续跌；比过去贵也可能继续涨。')+' 还要看公司盈利、现金流和负债，本软件暂未核实这些基本面。')
    st.caption('分析截至 '+date_label(d['date'])+'｜'+d['state'])
    if d['state']=='部分验证': st.caption('部分数据尚未由其他来源独立确认。')
    with st.expander('🔎 专业指标与计算细节'):
        st.write(f"ERP {d['erp']:.2f}% · 历史分位 {r:.1f}% · {z:+.2f}σ（不足120个样本时不计算）")
        if d['change'] is not None:
            st.write(f'ERP变化 {e+b:+.2f} 个百分点；盈利收益率贡献 {e:+.2f}，国债收益率贡献 {b:+.2f}。')
        st.caption('未验证财报披露时点、盈利质量及完整交易日历；价格收益不等于含股息总收益。大盘估值与价格采用不同指数口径。')
    with st.expander('📚 历史相似估值表现（研究参考）'):
        st.caption('历史分位区间 '+d['bucket']+'；仅此前已结束样本，次期收盘入场，不重叠，单边成本0.1%。周期按有效价格记录计。')
        rows=[]
        for s in d['stats']:
            count=s['样本数']; rows.append({'持有期':s['持有期（价格记录）'],'样本数':count,**{k:(f'{s[k]:+.2%}' if count>=10 and pd.notna(s[k]) else '样本不足') for k in ('平均收益率','中位收益率','最差持有期回撤')},'历史胜率':f"{s['胜率']:.1%}" if count>=10 else '样本不足'})
        st.dataframe(pd.DataFrame(rows),hide_index=True)
        st.caption('不足10个样本不展示统计值；历史胜率不是未来上涨概率。历史估值可能含事后修订，尚未做样本外验证。未复权价格可能受除权除息影响。')
    st.caption('规则生成的研究参考，不是个性化投资建议。')

def multi_period_stats(x):
    """As-of latest valid ERP; exclude that day, use available finite observations."""
    v=x.erp.replace([np.inf,-np.inf],np.nan).dropna().sort_index()
    if v.empty: return []
    day=v.index[-1]; current=float(v.iloc[-1]); prior=v.loc[v.index<day]
    rows=[]
    for years in (None,10,5,3):
        start=day-pd.DateOffset(years=years) if years else None
        h=prior.loc[prior.index>=start] if years else prior
        n=len(h); full=not years or (n>0 and prior.index.min()<=start+pd.Timedelta(days=7))
        mean=float(h.mean()) if n>=60 else np.nan
        sd=float(h.std(ddof=1)) if n>=120 else np.nan
        z=(current-mean)/sd if np.isfinite(sd) and sd>0 else np.nan
        rows.append(dict(period=f'近{years}年' if years else '全部可用历史',n=n,start=h.index.min() if n else None,end=h.index.max() if n else None,mean=mean,sd=sd,delta=current-mean,rank=float((h<=current).mean()*100) if n>=60 else np.nan,z=z,full=full))
    return rows

def multi_period_panel(x):
    st.markdown('#### 📏 多周期历史均值')
    rows=multi_period_stats(x)
    if not rows: return
    def fmt(v,suffix='',signed=False):
        return (f'{v:+.2f}' if signed else f'{v:.2f}')+suffix if np.isfinite(v) else '—'
    st.caption('以最新有效ERP日期为基准，不含当日；独立于上方图表显示范围。')
    st.dataframe(pd.DataFrame([{'周期':r['period'],'均值':fmt(r['mean'],'%'),'标准差':fmt(r['sd'],'个百分点'),'偏离均值':fmt(r['delta'],'个百分点',True),'历史分位':fmt(r['rank'],'%'),'标准差偏离':fmt(r['z'],'σ',True),'样本数':r['n'],'覆盖':('可用历史' if r['period']=='全部可用历史' else '起点已覆盖' if r['full'] else '不足整段'),'起始日':date_label(r['start']) if r['n'] else '—','截止日':date_label(r['end']) if r['n'] else '—'} for r in rows]),hide_index=True,use_container_width=True)
    with st.expander('📊 各周期均值与标准差参考线'):
        for r in rows:
            if not np.isfinite(r['sd']): continue
            st.write('**'+r['period']+'**：'+' ｜ '.join(f'{k} {r["mean"]+i*r["sd"]:.2f}%' for i,k in [(-2,'−2σ'),(-1,'−1σ'),(0,'均值'),(1,'+1σ'),(2,'+2σ')]))
    day=x.erp.replace([np.inf,-np.inf],np.nan).last_valid_index()
    age=(pd.Timestamp.now(tz='Asia/Shanghai').tz_localize(None).normalize()-day).days
    blocked=quality_status(x) in ('历史快照',) or age>7 or any('历史快照' in x.attrs.get(k,'') for k in ('storage_status','bond_storage_status'))
    eligible=[r for r in rows if r['full'] and np.isfinite(r['z'])]
    if blocked: st.warning('数据时效待确认，仅展示历史统计，暂停估值解读。')
    elif len(eligible)<2: st.info('完整且有效的周期不足，暂不作多周期判断。')
    else:
        above=sum(r['delta']>0 for r in eligible); below=sum(r['delta']<0 for r in eligible)
        st.write(f'🔍 **多周期解读：** {len(eligible)} 个可比较周期中，当前ERP高于 {above} 个均值、低于 {below} 个均值。'+('各周期均显示相对历史平均水平更高的估值吸引力。' if above==len(eligible) else '各周期均显示相对历史平均水平较低的估值吸引力。' if below==len(eligible) else '各周期估值中枢存在差异，需结合盈利和利率变化观察。'))
    with st.expander('多周期计算说明'):
        st.caption('60个样本起计算均值和分位，120个起计算标准差；不足252个仅供参考。覆盖仅检查历史起点，不保证交易日完整。周期重叠，不是独立信号；均值不保证回归。原走势图及回测仍采用原10年滚动口径。')

@st.cache_data(ttl=900,show_spinner=False)
def alternative_history(code):
    # Separate valuation series: never substitute for ERP or mix metric definitions.
    errors=[]; series={}; sources={}
    try:
        raw=em_pages('RPT_VALUEANALYSIS_DET','SECURITY_CODE,TRADE_DATE,PB_MRQ,PS_TTM','TRADE_DATE',f'(SECURITY_CODE="{code}")')
        if not raw.SECURITY_CODE.astype(str).str.zfill(6).eq(code).all(): raise ValueError('股票身份不符')
        for col,key in [('PB_MRQ','PB'),('PS_TTM','PS')]:
            if col in raw:
                v=clean(raw,{'TRADE_DATE':'date',col:'value'}).set_index('date').value
                if v.gt(0).any(): series[key]=v; sources[key]='东方财富原始API '+col
    except Exception as e: errors.append('东方财富：'+str(e)[:120])
    for key,indicator in [('PB','市净率'),('PS','市销率(TTM)')]:
        if key in series: continue
        try:
            raw=call_api(['stock_zh_valuation_baidu'],symbol=code,indicator=indicator,period='全部')
            v=clean(raw,{'date':'date','value':'value'}).set_index('date').value
            if not v.gt(0).any(): raise ValueError('无正数估值')
            series[key]=v; sources[key]='百度股市通 '+indicator
        except Exception as e: errors.append(key+'：'+str(e)[:120])
    return series,sources,errors

def alternative_stats(v):
    v=v.sort_index().where(lambda a:np.isfinite(a)&a.gt(0))
    today=pd.Timestamp.now(tz='Asia/Shanghai').tz_localize(None).normalize()
    v=v.loc[v.index<daily_cutoff()]
    if not v.notna().any(): return v,None
    r=v.rolling('3652D',min_periods=60,closed='left')
    frame=pd.DataFrame({'value':v,'mean':r.mean(),'std':v.rolling('3652D',min_periods=120,closed='left').std(),'rank':rank(v,60),'count':r.count()})
    frame.loc[v.isna(),['mean','std','rank']]=np.nan
    return frame,frame.loc[v.last_valid_index()]

def alternative_panel(code, x=None):
    st.markdown('#### 🌸 PB / PS 替代估值（大白话）')
    st.caption('PB看价格相对净资产，PS看价格相对营业收入。两者越低通常越便宜，但不代表公司质量好。')
    progress=st.progress(0,text='准备获取PB及PS历史数据')
    try:
        progress.progress(20,text='正在获取估值来源（阶段进度）')
        series,sources,errors=alternative_history(code)
        progress.progress(75,text='正在计算历史分位及参考线')
        results={k:alternative_stats(v) for k,v in series.items()}
        progress.progress(100,text='替代估值数据处理完成')
    except Exception as e:
        progress.empty(); st.warning('替代估值暂不可用：'+str(e)[:150]); return
    today=pd.Timestamp.now(tz='Asia/Shanghai').tz_localize(None).normalize()
    available=False
    for key in ('PB','PS'):
        if key not in results or results[key][1] is None:
            st.info(key+' 暂无有效数据'); continue
        frame,a=results[key]; available=True
        st.markdown('**'+key+(' 市净率**' if key=='PB' else ' 市销率（TTM）**'))
        c=st.columns(2); c[0].metric('最近有效估值',f'{a.value:.2f} 倍'); c[1].metric('历史分位',f'{a["rank"]:.1f}%' if pd.notna(a['rank']) else '样本不足')
        st.caption('数据截至 '+date_label(a.name)+'｜'+sources[key]+'｜分位越低，相对自身历史越便宜。')
        latest=frame.index[-1]
        historical=(today-a.name).days>15 or latest>a.name or (x is not None and x.close.last_valid_index()>a.name)
        if historical: st.warning('以下仅为历史估值，不能判断今天贵不贵。')
        elif (today-a.name).days>7: st.warning('数据已有滞后。')
        if pd.isna(a['rank']): st.info('此前有效记录不足60个，暂不判断贵不贵。')
        else: st.write(('历史分析：' if historical else '最近有效日分析：')+('初步参考；' if a['count']<120 else '参考分析；' if a['count']<252 else '完整分析；')+'和自己过去相比：'+('比较便宜' if a['rank']<=20 else '比较贵' if a['rank']>=80 else '处于中间水平')+'。这不是买卖信号。')
        f=go.Figure(); f.add_scatter(x=frame.index,y=frame.value,name=key,line=dict(color='#a33d50',width=2),connectgaps=False)
        f.add_scatter(x=frame.index,y=frame['mean'],name='历史均值',line=dict(color='#A66B08',width=3),connectgaps=False)
        for k in (-2,-1,1,2): f.add_scatter(x=frame.index,y=(frame['mean']+k*frame['std']).where(lambda z:z>0),name=f'均值{k:+d}σ',line=dict(color='#C94A56' if k<0 else '#356BA8',dash='dash'),connectgaps=False)
        f.update_layout(template='plotly_white',height=380,dragmode='pan',legend=dict(orientation='h',y=1.12)); time_axis(f); f.update_yaxes(fixedrange=True,title_text='倍')
        st.plotly_chart(f,use_container_width=True,config={'displaylogo':False,'scrollZoom':False},key='alt_'+code+'_'+key)
    if errors:
        with st.expander('替代估值来源获取情况'): st.write('；'.join(errors))
    if not available: st.warning('暂无可用替代估值，不使用模拟数据。')
    st.caption('PB不适合净资产为负的公司；PS不能反映利润率。尚未核实最新财报，非正PE不等于已确认亏损。')

def show(x,title,years):
    identity=x.attrs.get('stock_code') or x.attrs.get('index_code') or x.attrs.get('dataset_identity')
    if not identity:
        st.error('缺少数据集身份，拒绝展示'); return
    active=st.session_state.get('active_query_v715')
    request_id=active['id'] if active and active['status']=='ready' and active['identity'] in ('stock:'+identity, 'idx:'+identity, identity) else uuid.uuid4().hex
    st.caption(f'数据集：{identity}｜请求编号：{request_id}｜口径：{x.attrs.get("adjust","指数点位")}')
    st.subheader('当前结果：'+str(title)+(' · '+x.attrs['stock_code'] if x.attrs.get('stock_code') and str(title)!=x.attrs['stock_code'] else ''))
    summary(x)
    chart(x.loc[x.index>=x.index.max()-pd.DateOffset(years=years)] if years else x,title)
    with st.expander('数据详情与图表说明'):
        a=x.dropna(subset=['erp']).iloc[-1]
        st.caption(f'共同数据日：{date_label(a.name)}｜有效样本 {x.erp.count()}｜不含当日数据')
        st.caption('共同数据日是股价、PE和国债均可用于计算ERP的日期。')
        if 'prior_count' in x:
            st.caption(f'此前有效样本：{int(a.prior_count)} / 252；估值覆盖：{date_label(x.erp.first_valid_index())} 至 {date_label(a.name)}；价格口径：{x.attrs.get("adjust","未知")}')
        st.caption('本次数据获取时间（北京时间）：'+x.attrs.get('fetched_at','未知'))
        st.caption('数据读取方式：'+x.attrs.get('storage_status','未知'))
        st.caption('行情来源：'+x.attrs.get('price_source','新浪 / 中证指数')+'｜估值来源：'+x.attrs.get('valuation_source','未知')+'｜国债来源：'+x.attrs.get('bond_source','未知'))
        if x.attrs.get('valuation_attempts'):
            st.write('估值来源获取情况'); st.write(x.attrs['valuation_attempts'])
        st.caption('ERP空白表示缺少有效估值，参考线仅在有ERP的日期显示。拖动底部滑块调整时间范围；使用 + / − 缩放，重置恢复全部范围。')
    try: multi_period_panel(x)
    except Exception: st.warning('多周期统计暂不可用，原始图表仍可查看。')
    try: insight_panel(x,title)
    except Exception: st.warning('智能分析暂不可用，原始行情与图表仍可查看。')
    if 'prior_count' in x and x.attrs.get('stock_code'):
        code=x.attrs['stock_code']
        negative_pe_panel(x)
        score_panel(x,code)
        last=x.erp.last_valid_index()
        if last is None or last<x.close.last_valid_index(): st.caption('ERP日期较旧，可手动查看PB / PS替代估值。')
        if st.checkbox('查看PB / PS替代估值',key='alt_toggle_'+code): alternative_panel(code,x)
    with st.expander('导出数据'):
        export_buttons(x,'data_'+identity.replace(':','_'),True, identity=identity, request_id=request_id)
def market_dashboard(x):
    valid=x.dropna(subset=['erp'])
    a=valid.iloc[-1]
    prev=valid.iloc[-2] if len(valid)>1 else None
    age=(pd.Timestamp.now(tz='Asia/Shanghai').tz_localize(None).normalize()-a.name).days
    def fmt(v,suffix=''):
        return f'{v:.2f}{suffix}' if pd.notna(v) and np.isfinite(v) else '样本不足'
    def delta(key):
        if prev is None or not np.isfinite(a[key]) or not np.isfinite(prev[key]): return None
        return f'{a[key]-prev[key]:+.2f} 个百分点'
    st.markdown('#### 市场温度仪表盘')
    c=st.columns(2)
    c[0].metric('大盘ERP',fmt(a.erp,'%'),delta('erp'),delta_color='off')
    c[1].metric('历史分位',fmt(a['rank'],'%'),delta('rank'),delta_color='off')
    c=st.columns(2)
    c[0].metric('中证全指 PE-TTM',fmt(a.pe,' 倍'))
    c[1].metric('10年期国债收益率',fmt(a.bond,'%'))
    if '历史快照' in x.attrs.get('storage_status','') or '历史快照' in x.attrs.get('bond_storage_status',''): st.warning('备用历史数据，暂停当前估值信号。')
    elif age>7: st.warning('共同数据日距今超过7天，暂停估值信号。')
    elif not np.isfinite(a.z): st.info('历史样本不足或标准差为零，暂无正式信号。')
    else:
        state='机会观察区' if a.z>=1 else '风险观察区' if a.z<=-1 else '正常估值区'
        st.markdown('**当前状态：'+state+'**')
        z=float(a.z)
        f=go.Figure(go.Indicator(mode='gauge+number',value=max(-3,min(3,z)),number={'suffix':' σ','valueformat':'.2f'},gauge={'axis':{'range':[-3,3],'tickvals':[-3,-2,-1,0,1,2,3]},'bar':{'color':'#555555'},'steps':[{'range':[-3,-1],'color':'#739acb'},{'range':[-1,1],'color':'#dddddd'},{'range':[1,3],'color':'#dba3ad'}]}))
        f.update_layout(height=220,margin=dict(l=30,r=30,t=20,b=15),font=dict(size=16))
        st.plotly_chart(f,use_container_width=True,config={'displayModeBar':False})
        st.caption(f'实际标准差偏离：{z:+.2f}σ；仪表显示范围为 -3 至 +3σ。')
    c=st.columns(2)
    c[0].metric('此前10年ERP均值',fmt(a['mean'],'%'))
    c[1].metric('历史标准差',fmt(a['std'],' 个百分点'))
    st.caption('共同数据日：'+date_label(a.name)+'｜上一有效数据日：'+(date_label(prev.name) if prev is not None else '无'))
    st.caption('数据获取时间（北京时间）：'+x.attrs.get('fetched_at','未知')+'｜不含当日数据；分位变化并非收益率。')
    st.caption('仪表以此前10年ERP均值及标准差为依据，历史分位不是上涨概率。')

from contextvars import ContextVar
_progress_callback=ContextVar('erp_progress_callback',default=None)

def report_stage(value,text):
    callback=_progress_callback.get()
    if callback is not None: callback(value,text)

def with_progress(fetch, *, failure_message="查询失败，进度已停止。"):
    started=time.monotonic()
    bar=st.progress(0,text='准备查询：检查缓存（阶段进度）')
    def update(value,text):
        bar.progress(value,text=f'{value}% · {text} · 已耗时 {time.monotonic()-started:.1f}秒（阶段进度）')
    token=_progress_callback.set(update)
    try:
        result=fetch()
        status=result.attrs.get('storage_status','查询结束')
        update(100,status)
        return result
    except Exception:
        if failure_message:
            st.caption(failure_message)
        raise
    finally:
        _progress_callback.reset(token)
        bar.empty()

# Typed identifiers keep index codes separate from ordinary shares.
INDEX_NAMES={'000852':'中证1000','000300':'沪深300','399673':'创业板50','000001':'上证指数','000016':'上证50','000905':'中证500','399001':'深证成指','399006':'创业板指','000985':'中证全指','000688':'科创50'}
ETF_NAMES={'512880':'证券ETF国泰','588170':'科创半导体ETF','588080':'科创50ETF易方达'}
# 950125 是基金招募说明书披露的跟踪指数。
ETF_TRACK={'512880':'399975','588080':'000688','588170':'950125'}
ETF_TRACK_NAMES={'512880':'中证全指证券公司指数','588170':'上证科创板半导体材料设备主题指数','588080':'上证科创板50成份指数'}
INDEX_NAMES['950125']=ETF_TRACK_NAMES['588170']
INDEX_NAMES['399975']='中证全指证券公司指数'
def typed_names(names):
    return {**names,**{'idx:'+c:n for c,n in INDEX_NAMES.items()},**{'etf:'+c:n for c,n in ETF_NAMES.items()}}

def typed_candidates(raw,names):
    import unicodedata
    raw=unicodedata.normalize('NFKC',raw)
    found,unknown=external_candidates(raw,names)
    out=set(found); missing=set(unknown)
    for c in codes(raw):
        if c in INDEX_NAMES:
            out.discard(c); missing.discard(c)
            if INDEX_NAMES[c] in raw or c not in names: out.add('idx:'+c)
            else: missing.add(c)
        elif c in ETF_NAMES or re.fullmatch(r'(?:51|56|58|15|16)\d{4}',c):
            out.discard(c); missing.discard(c); out.add('etf:'+c)
    for c,n in INDEX_NAMES.items():
        if n in raw: out.add('idx:'+c)
    for c,n in ETF_NAMES.items():
        if n in raw: out.add('etf:'+c)
    return sorted(out),sorted(missing)

def daily_cutoff():
    now=pd.Timestamp.now(tz='Asia/Shanghai')
    return now.tz_localize(None).normalize()+pd.Timedelta(days=int(now.hour>=20))

def expected_weekday():
    day=daily_cutoff()-pd.Timedelta(days=1)
    while day.weekday()>=5: day-=pd.Timedelta(days=1)
    return day

def security_history(kind,code):
    if kind not in ('etf','idx') or not re.fullmatch(r'\d{6}',code): raise ValueError('证券类型或代码无效')
    symbol=('sz' if (code.startswith(('15','16')) if kind=='etf' else code.startswith('399')) else 'sh')+code
    end=pd.Timestamp.now(tz='Asia/Shanghai').strftime('%Y%m%d')
    today=pd.Timestamp.now(tz='Asia/Shanghai').tz_localize(None).normalize()
    mapping={'date':'date','close':'close'}
    if kind=='idx' and code=='950125':
        sources=[('中证指数官方日线',lambda:clean(index_data(code),{'日期':'date','收盘':'close'}))]
    elif kind=='etf':
        sources=[('新浪基金日线',lambda:clean(ak.fund_etf_hist_sina(symbol=symbol),mapping)),('新浪原始API',lambda:direct_sina(symbol)),('腾讯原始API',lambda:direct_qq_price(symbol,'')),('东方财富基金日线',lambda:clean(ak.fund_etf_hist_em(symbol=code,period='daily',start_date=START,end_date=end,adjust=''),{'日期':'date','收盘':'close'}))]
    else:
        sources=[('新浪原始API',lambda:direct_sina(symbol)),('新浪指数日线',lambda:clean(ak.index_zh_daily_sina(symbol=symbol),mapping)),('腾讯指数日线',lambda:clean(ak.index_zh_daily_tx(symbol=symbol,start_date=START,end_date=end),mapping)),('腾讯原始API',lambda:direct_qq_price(symbol,''))]
    if kind=='etf' and os.environ.get('TUSHARE_TOKEN'):
        sources.append(('Tushare ETF日线',lambda:clean(backups.etf_daily(code,START,end),{'trade_date':'date','close':'close'})))
    if kind=='etf' and code in {'512880','588170','588080'} and all(
            os.environ.get(key) for key in ('RQDATA_USERNAME','RQDATA_PASSWORD')):
        sources.append(('米筐 ETF 不复权日线',lambda:clean(backups.ricequant_etf_daily(code,START,end),mapping)))
    def fetch():
        errors=[]; stale=[]
        for i,(label,fn) in enumerate(sources):
            report_stage(10+i*70//len(sources),'尝试 '+label)
            try:
                p=fn().dropna(subset=['close']); p=p.loc[(p.date<daily_cutoff())&(p.date>=pd.Timestamp('2013-01-01'))].sort_values('date')
                if p.empty or not p.close.gt(0).all(): raise ValueError('无有效行情')
                p.attrs.update(price_source=label,source_attempts=errors.copy())
                if p.date.max()>=expected_weekday(): return p
                stale.append(p); errors.append(label+'：行情日期较旧')
            except Exception as e: errors.append(label+'：'+str(e)[:100])
        if stale:
            p=max(stale,key=lambda q:q.date.max()); p.attrs['source_attempts']=errors; return p
        raise RuntimeError('行情接口均失败：'+'；'.join(errors))
    report_stage(5,'检查证券历史缓存')
    p=snapshot('security:v712:'+kind+':'+code,fetch,column='close')
    attrs=dict(p.attrs); p=p.set_index('date').sort_index(); p.attrs=attrs
    p.attrs.update(dataset_identity=f'{kind}:{code}', adjust='不复权' if kind=='etf' else '指数点位')
    return p

@st.cache_data(ttl=900,show_spinner=False)
def semiconductor_index_series():
    code='950125'
    today=pd.Timestamp.now(tz='Asia/Shanghai').normalize()
    for start in (START,(today-pd.Timedelta(days=21)).strftime('%Y%m%d')):
        try:
            reply=direct_get('中证指数950125','https://www.csindex.com.cn/csindex-home/perf/index-perf',
                             {'indexCode':code,'startDate':start,'endDate':today.strftime('%Y%m%d')})
            raw=pd.DataFrame(reply.get('data'))
        except (ValueError, requests.RequestException, AttributeError):
            continue
        if raw.empty:
            continue
        if 'indexCode' not in raw or not raw.indexCode.astype(str).eq(code).all():
            raise ValueError('中证指数回包身份与950125不一致')
        if not {'tradeDate','close'}<=set(raw):
            continue
        if 'peg' not in raw:
            raw['peg']=np.nan
        series=clean(raw,{'tradeDate':'date','close':'close','peg':'pe'})
        if series.close.notna().any():
            series.attrs['short_history']=start!=START
            return series
    raise ValueError('中证指数暂未返回950125的历史点位')


@st.cache_data(ttl=900,show_spinner=False)
def chinext50_pe_reference():
    payload=direct_get('国证指数滚动PE','https://www.cnindex.com.cn/index/indexList',
                       {'channelCode':'-1','rows':'2000','pageNum':'1'})
    rows=[row for row in payload['data']['rows'] if str(row.get('indexcode'))=='399673']
    if len(rows)!=1 or rows[0].get('indexname')!='创业板50':
        raise ValueError('国证回包未唯一确认创业板50身份')
    reference={}
    for field,label in [('peDynamic','滚动市盈率'),('peStatic','静态市盈率'),('pb','市净率')]:
        try:
            value=float(rows[0].get(field))
        except (TypeError,ValueError):
            continue
        if np.isfinite(value) and value>0:
            reference[label]=value
    if not reference:
        raise ValueError('国证回包无有效估值参考')
    return reference


@st.cache_data(ttl=900, show_spinner=False)
def cni_daily_quote():
    base = 'https://www.cnindex.com.cn/index/'
    def read_day():
        result = direct_get('国证估值日期', base + 'queryDay')
        if result.get('code') != 200 or not isinstance(result.get('data'), int):
            raise ValueError('国证估值日期缺失')
        stamp = pd.Timestamp(result['data'], unit='ms', tz='UTC').tz_convert('Asia/Shanghai')
        return stamp.tz_localize(None).normalize()

    day = read_day()
    result = direct_get('国证深证指数估值', base + 'running', {'type': 0})
    if result.get('code') != 200 or read_day() != day:
        raise ValueError('国证估值更新中，请稍后重试')
    rows = [row for row in result['data'] if str(row.get('indexcode')) == '399673']
    if len(rows) != 1 or rows[0].get('indexname') != '创业板50':
        raise ValueError('国证创业板50身份校验失败')
    return day, rows[0]


def checked_cni_quote(prices, day, row):
    if prices.attrs.get('dataset_identity') != 'idx:399673':
        raise ValueError('行情身份不匹配')
    if day >= daily_cutoff() or day not in prices.index or day.weekday() >= 5:
        raise ValueError('估值日缺少已收盘行情')
    close = float(row['closeingPoint'])
    pe = float(row['peDynamic'])
    if not np.isfinite(pe) or pe <= 0:
        raise ValueError('滚动市盈率无效')
    if not np.isfinite(close) or close <= 0 or not np.isclose(
            prices.at[day, 'close'], close, rtol=0, atol=0.0051):
        raise ValueError('国证与行情源同日收盘点位不一致')
    return pd.DataFrame([dict(date=day, close=close, pe=pe,
                              static_pe=row.get('peStatic'), pb=row.get('pb'))])


@st.cache_data(ttl=900, show_spinner=False)
def archived_cni_rows():
    from cni_archive import ARCHIVE_URL, read_json, verify
    return verify(read_json(ARCHIVE_URL, timeout=6))


def show_cni_daily(prices):
    key = 'idx:399673:cni:ttm:v1'
    notices = []
    def fetch():
        frames = []
        old = db_read(key)
        if old is not None and old[0].attrs.get('dataset_identity') == 'idx:399673':
            frames.append(old[0])
        try:
            rows = archived_cni_rows()
            restored = []
            for record in rows:
                day = pd.Timestamp(record['date'])
                if day in prices.index and day < daily_cutoff():
                    restored.append(checked_cni_quote(prices, day, {
                        'closeingPoint':record['close'], 'peDynamic':record['pe'],
                        'peStatic':record.get('static_pe'), 'pb':record.get('pb')}))
            frames.extend(restored)
        except Exception as error:
            notices.append('云端归档读取或校验失败：' + str(error)[:100])
        try:
            frames.append(checked_cni_quote(prices, *cni_daily_quote()))
            origin = '国证在线核验'
        except Exception as error:
            if len(frames) <= int(old is not None and old[0].attrs.get('dataset_identity') == 'idx:399673'):
                raise
            origin = '历史归档，在线估值未通过核验'
            notices.append(origin + '：' + str(error)[:100])
        quote = pd.concat(frames, ignore_index=True)
        quote = quote.drop_duplicates('date', keep='last').sort_values('date')
        quote.attrs.update(dataset_identity='idx:399673', valuation_source='国证指数', origin=origin)
        return quote

    history = snapshot(key, fetch, ttl=0, column='pe')
    for notice in notices:
        st.warning(notice)
    if history.attrs.get('dataset_identity') != 'idx:399673':
        raise ValueError('国证缓存身份不匹配')
    item = history.iloc[-1]
    day = item.date
    checked_cni_quote(prices, day, dict(closeingPoint=item.close, peDynamic=item.pe))
    st.caption(f'[国证指数](https://www.cnindex.com.cn/index.html) · 创业板50 · 估值日期 {date_label(day)}')
    if '历史快照' in history.attrs.get('storage_status','') or '写入失败' in history.attrs.get('storage_status',''):
        storage_note(history)
    else:
        st.caption(history.attrs.get('origin','本地历史快照'))
    with st.expander('查看已保存的国证估值'):
        saved = history.sort_values('date', ascending=False).copy()
        days = prices.loc[saved.date.min():day].index
        missing = days.difference(saved.date)
        st.caption(f'已保存 {len(saved)} 天，期间另有 {len(missing)} 个行情日缺少估值。')
        saved['date'] = saved.date.map(date_label)
        st.dataframe(saved.rename(columns={'date':'日期','close':'收盘点位','pe':'滚动PE',
                                           'static_pe':'静态PE','pb':'市净率'}), hide_index=True)
    if day < prices.index.max() or day < expected_weekday():
        st.warning('以下为历史估值，仅供对应日期参考。')
    st.metric('滚动市盈率', f'{item.pe:.4f} 倍')
    for label, field in [('静态市盈率', 'static_pe'), ('市净率', 'pb')]:
        value = pd.to_numeric(item[field], errors='coerce')
        if pd.notna(value) and np.isfinite(value) and value > 0:
            st.metric(label, f'{value:.2f} 倍')
    try:
        rates = bond()
        same_day = rates.loc[rates.date == day, ['date', 'bond']]
        if len(same_day) != 1:
            raise ValueError('缺少唯一的同日国债数据')
        daily = combine(history[['date','close']].tail(1), history[['date','pe']].tail(1), same_day)
        if not np.isfinite(daily.erp.iloc[0]):
            raise ValueError('同日国债收益率无效')
    except Exception as exc:
        st.info('同日十年期国债收益率暂不可用，无法计算单日 ERP。')
        with st.expander('国债数据详情'):
            st.write(str(exc)[:160])
    else:
        st.metric('单日 ERP', f'{daily.erp.iloc[0]:.4f}%')
        st.caption(f"同日十年期国债收益率 {daily.bond.iloc[0]:.4f}% · {rates.attrs.get('bond_source','国债历史数据')}")
    st.caption('仅展示对应日期的估值，连续历史数据暂缺，暂不计算历史分位。')


def index_valuation(code):
    if code=='950125':
        report_stage(60,'查询中证官方指数点位及估值')
        official=semiconductor_index_series()
        if not official.pe.gt(0).any():
            raise ValueError('已取得指数点位，但中证暂未返回有效滚动市盈率')
        report_stage(85,'获取国债收益率并计算ERP')
        try:
            rates=bond()
        except Exception as exc:
            raise ValueError('已取得指数点位和估值，但国债收益率暂不可用') from exc
        prices=official[['date','close']].dropna(subset=['close'])
        x=finish(combine(prices,official[['date','pe']],rates))
        x.attrs.update(price_source='中证指数官方日线',valuation_source='中证指数',
                       adjust='指数点位',index_code=code,
                       short_history=official.attrs['short_history'])
        return x
    try:
        p=security_history('idx',code)
    except Exception as exc:
        raise ValueError(f'指数 {code} 的历史点位不可用') from exc
    report_stage(85,'获取指数估值及国债')
    end=pd.Timestamp.now(tz='Asia/Shanghai').strftime('%Y%m%d')
    def official_pe():
        raw=index_data(code)
        if '滚动市盈率' not in raw:
            raise ValueError('未返回滚动市盈率字段')
        return clean(raw,{'日期':'date','滚动市盈率':'pe'})

    providers=[('中证指数',official_pe)]
    if code in ('000001','399673'):
        for provider, key in [('Tushare','TUSHARE_TOKEN'),('理杏仁','LIXINGER_TOKEN')]:
            if os.environ.get(key):
                providers.append((provider,lambda provider=provider:clean(backups.index_series(provider,code,end),{'date':'date','pe':'pe'})))
    rates=None
    errors=[]; usable=[]
    for label,fetch_pe in providers:
        try:
            pe=fetch_pe()
            if not pe.pe.gt(0).any():
                raise ValueError('未返回有效滚动市盈率')
        except Exception as e:
            errors.append(label+' PE：'+str(e)[:100])
            continue
        if rates is None:
            try:
                rates=bond()
            except Exception as exc:
                raise ValueError('10年期国债收益率不可用，暂无法计算ERP') from exc
        try:
            x=finish(combine(p.reset_index(),pe,rates))
            usable.append((label,x))
            if x.erp.last_valid_index() == x.close.last_valid_index():
                break
        except Exception as e:
            errors.append(label+'：'+str(e)[:100])
    if not usable:
        raise ValueError('；'.join(errors)+('；可配置 Tushare 或理杏仁备用估值' if code in ('000001','399673') else ''))
    label,x=max(usable,key=lambda pair:pair[1].erp.last_valid_index())
    x.attrs.update(price_source=p.attrs.get('price_source','未知'),valuation_source=label,adjust='指数点位',index_code=code)
    if '历史快照' in p.attrs.get('storage_status',''): x.attrs['storage_status']=p.attrs['storage_status']
    return x

def security_panel(key,years,export_history=False,display_name=None):
    kind,code=key.split(':'); names=typed_names({}); title=display_name or names.get(key,code)
    st.subheader(title+' · '+code)
    favorite_button(key,'typed_favorite_'+key)
    fetch=lambda:security_history(kind,code)
    if export_history:
        p=query_result(key,'不复权' if kind=='etf' else '指数点位',False,fetch)
        if p is None: return
    else:
        p=with_progress(fetch)
    if p.empty: st.warning('暂无有效行情'); return
    st.metric('最新收盘价' if kind=='etf' else '最新指数点位',f'{p.close.iloc[-1]:.3f}')
    st.caption('行情日期：'+date_label(p.index[-1])+' · '+p.attrs.get('price_source','未知来源'))
    storage_note(p)
    if p.index[-1]<expected_weekday(): st.warning('行情早于最近工作日参考截止：'+date_label(expected_weekday())+'；可能为节假日或数据延迟，未核验交易日历。')
    if (pd.Timestamp.now(tz='Asia/Shanghai').tz_localize(None).normalize()-p.index[-1]).days>7: st.warning('行情日期较旧，仅供历史参考。')
    with st.expander('行情接口尝试记录'):
        for msg in p.attrs.get('source_attempts',[]): st.write(msg)
        st.caption('最终来源：'+p.attrs.get('price_source','未知'))
    view=p.loc[p.index>=p.index.max()-pd.DateOffset(years=years)] if years else p
    f=go.Figure(go.Scatter(x=view.index,y=view.close,name=title,line=dict(color='#E05260'))); time_axis(f); f.update_layout(height=360,template='plotly_white'); st.plotly_chart(f,use_container_width=True)
    if export_history:
        request_id=st.session_state['active_query_v715']['id']
        st.caption(f'数据集：{key}｜请求编号：{request_id}｜口径：{p.attrs["adjust"]}')
        with st.expander('导出行情数据'):
            export_buttons(p,'data_'+key.replace(':','_'),identity=key,request_id=request_id)
    target=code if kind=='idx' else ETF_TRACK.get(code)
    if target:
        st.caption('指数估值：'+target+'（ETF展示跟踪指数估值，不是基金自身PE）' if kind=='etf' else '指数自身估值')
        try:
            x=with_progress(lambda:index_valuation(target), failure_message=None)
            if x.attrs.get('short_history'):
                st.info('暂取得近期指数数据。历史分位和区间统计仅在满足各自样本要求时显示。')
            show(x,INDEX_NAMES.get(target,target),years)
        except Exception as e:
            if target=='399673':
                try:
                    show_cni_daily(p)
                except (ValueError, KeyError, TypeError, RuntimeError, requests.RequestException, AttributeError, OverflowError) as daily_error:
                    st.warning('单日估值未通过核验，行情可正常查看。')
                    try:
                        reference = chinext50_pe_reference()
                    except Exception:
                        st.caption('国证指数估值参考暂未取得。')
                    else:
                        for label, value in reference.items():
                            st.metric(f'{label}参考', f'{value:.2f} 倍')
                        st.caption('国证指数 · 399673 创业板50。日期未核验，仅供参考，不参与 ERP 或历史分位计算。')
                    with st.expander('单日估值核验详情'):
                        st.write(str(daily_error)[:160])
                with st.expander('历史估值接口详情'):
                    st.write(str(e)[:160])
            else:
                st.warning('指数估值暂不可用：'+str(e)[:160])
    else: st.info('跟踪指数：'+ETF_TRACK_NAMES.get(code,'未确认')+'；指数代码或估值接口待核验，暂只展示基金价格。')
    st.caption('ETF及指数独立评分、回测尚待接入。')

SCORE_RULES=[('公司基本面',30,[('收入增长',6),('利润增长',6),('ROE',6),('毛利率',4),('现金流',4),('盈利稳定性',4)]),('估值性价比',25,[('ERP',10),('PE',5),('PB',4),('PS',3),('同行估值',3)]),('行业发展',15,[('行业收入',4),('行业利润',4),('行业估值',3),('行业趋势',2),('行业ROE',2)]),('大盘环境',10,[('大盘ERP',4),('大盘趋势',3),('上涨广度',2),('国债变化',1)]),('技术趋势',10,[('均线',3),('MACD',2),('RSI',1),('量价',2),('相对强弱',2)]),('财务安全',10,[('负债率',3),('偿债',2),('商誉',2),('质押',1),('审计风险',2)])]
def score_percentile(value,metric):
    if not np.isfinite(value) or not 0<=value<=100: return None
    if metric=='ERP': return next(s for t,s in [(90,10),(80,9),(70,8),(50,6),(30,4),(10,2),(0,0)] if value>=t)
    return {'PE':[5,4,3,2,1,0],'PB':[4,3,2.5,1.5,.5,0],'PS':[3,2.5,2,1,.5,0]}[metric][next(i for i,t in enumerate([10,30,50,70,90,100]) if value<=t)]
FIN_FIELDS={'收入':['TOTALOPERATEREVE','营业总收入','营业收入'],'归母利润':['PARENTNETPROFIT','归属于母公司股东的净利润','归母净利润'],'扣非利润':['KCFJCXSYJLR','扣除非经常性损益后的净利润'],'收入同比':['TOTALOPERATEREVETZ','营业总收入同比增长率(%)','营业收入同比增长率(%)'],'利润同比':['PARENTNETPROFITTZ','归属净利润同比增长率(%)'],'ROE':['ROEJQ','加权净资产收益率(%)','加权净资产收益率'],'毛利率':['XSMLL','销售毛利率(%)','销售毛利率'],'负债率':['ZCFZL','资产负债率(%)','资产负债率'],'流动比率':['LD','流动比率'],'速动比率':['SD','速动比率'],'经营现金流':['NETCASH_OPERATE','经营活动产生的现金流量净额'],'合并净利润':['NETPROFIT','净利润'],'净资产':['TOTAL_EQUITY','所有者权益合计'],'商誉':['GOODWILL','商誉'],'披露日期':['NOTICE_DATE','公告日期','披露日期']}
FIN_FIELDS['收入']=['OPERATE_INCOME','营业收入','营业收入(元)','营业收入(万元)','营业收入(亿元)']
FIN_FIELDS['归母利润'] += ['PARENT_NETPROFIT','归属于母公司所有者的净利润','归属于上市公司股东的净利润','归母净利润(元)','归母净利润(万元)','归母净利润(亿元)']
FIN_FIELDS['经营现金流'] += ['NETCASH_OPERATE','经营活动现金流量净额','经营活动产生的现金流量净额(元)','经营活动产生的现金流量净额(万元)']
FIN_FIELDS['披露日期'] += ['公告时间','首次公告日期']
FIN_FIELDS['营业总收入']=['TOTALOPERATEREVE','TOTAL_OPERATE_INCOME','营业总收入']
FIN_FIELDS['收入同比']=['OPERATE_INCOME_YOY','营业收入同比增长率(%)','营业收入同比增长率']
FIN_FIELDS['归母利润'] += ['归属于母公司股东的净利润(元)','归属于母公司股东的净利润(万元)']
FIN_FIELDS['经营现金流'] += ['NET_CASH_OPERATE','经营活动产生的现金流量净额(亿元)']
FIN_FIELDS.update({'总资产':['TOTAL_ASSETS','资产总计'],'总负债':['TOTAL_LIABILITIES','负债合计'],'营业成本':['OPERATE_COST','营业成本']})
FIN_FIELDS.update({
    '投资现金流': ['NETCASH_INVEST','投资活动产生的现金流量净额'],
    '筹资现金流': ['NETCASH_FINANCE','筹资活动产生的现金流量净额'],
})
FIN_STATEMENTS = {
    '东方财富指标': ('ROE',),
    'Tushare利润表': ('收入','营业总收入','营业成本','归母利润','合并净利润','毛利率'),
    'Tushare资产负债表': ('总资产','总负债','负债率','净资产','商誉'),
    'Tushare现金流量表': ('经营现金流','投资现金流','筹资现金流'),
    '东方财富利润表': ('收入','营业总收入','营业成本','归母利润','扣非利润','合并净利润','毛利率'),
    '东方财富利润表（近期）': ('收入',),
    '东方财富资产负债表': ('总资产','总负债','负债率','净资产','流动比率','商誉'),
    '东方财富现金流量表': ('经营现金流','投资现金流','筹资现金流'),
    '东方财富现金流量表（近期）': ('经营现金流','投资现金流','筹资现金流'),
}


def finance_number(series, field, column):
    text = (series.astype(str).str.replace(',', '', regex=False).str.strip()
            .str.replace('−', '-', regex=False)
            .str.replace(r'^[(（](.+)[)）]$', r'-\1', regex=True))
    ratios = {'ROE','毛利率','负债率','收入同比','利润同比','流动比率','速动比率'}
    if field in ratios:
        return pd.to_numeric(text.str.replace(r'[%％]$', '', regex=True), errors='coerce')
    factor = pd.Series(1e8 if '亿元' in column else 1e4 if '万元' in column else 1,
                       index=series.index, dtype=float)
    units = text.str.extract(r'(亿元|万元|元)$', expand=False)
    factor = units.map({'亿元': 1e8, '万元': 1e4, '元': 1}).fillna(factor)
    return pd.to_numeric(text.str.replace(r'(亿元|万元|元)$', '', regex=True), errors='coerce') * factor


def finance_normalize(raw):
    date_column = next((c for c in ['REPORT_DATE','报告期','报告日期','日期','报告时间'] if c in raw), None)
    if date_column is None:
        raise ValueError('缺少报告期字段')
    field_columns = {}
    report_dates = pd.to_datetime(raw[date_column].astype(str), format='mixed', errors='coerce').dt.normalize()
    out = pd.DataFrame(index=report_dates.to_numpy())
    for field, aliases in FIN_FIELDS.items():
        for column in aliases:
            if column not in raw:
                continue
            values = (pd.to_datetime(raw[column].astype(str), format='mixed', errors='coerce').dt.normalize()
                      if field == '披露日期' else finance_number(raw[column], field, column))
            if values.notna().any():
                field_columns[field] = column
                out[field] = values.to_numpy()
                break
    today = pd.Timestamp.now(tz='Asia/Shanghai').tz_localize(None).normalize()
    out = out.loc[out.index.notna() & (out.index <= today)].copy()
    if '披露日期' in out:
        announced = out['披露日期']
        out = out.loc[announced.isna() | announced.le(today)].copy()
        out['披露日期'] = out['披露日期'].where(out['披露日期'] >= out.index)
        out = out.sort_values('披露日期', kind='stable', na_position='first')
    out = out.loc[~out.index.duplicated(keep='last')].sort_index()
    for field, positive, other, operation in (
        ('毛利率', '收入', '营业成本', '扣除'),
        ('负债率', '总资产', '总负债', '比率'),
    ):
        if not {positive, other} <= set(out):
            continue
        base = out[positive].where(out[positive] > 0)
        numerator = out[positive] - out[other] if operation == '扣除' else out[other]
        derived = 100 * numerator / base
        reported = out.get(field, pd.Series(np.nan, index=out.index))
        filled = reported.isna() & derived.notna()
        if filled.any():
            first, second = field_columns[positive], field_columns[other]
            expression = f'({first} − {second}) ÷ {first}' if operation == '扣除' else f'{second} ÷ {first}'
            formula = f'同表计算（{expression} × 100）'
            field_columns[field] = (field_columns[field] + '；缺项采用' + formula
                                    if reported.notna().any() else formula)
            out[field] = reported.combine_first(derived)
    if out.empty or not any(k != '披露日期' and out[k].notna().any() for k in out):
        raise ValueError('无可识别财务指标')
    out.attrs['field_columns'] = field_columns
    return out


def finance_statement_details(frames, code):
    details = []
    for source, frame in frames:
        fields = FIN_STATEMENTS.get(source)
        if fields is None:
            continue
        row = frame.iloc[-1]
        columns = frame.attrs.get('field_columns', {})
        for field in fields:
            value = row.get(field)
            if pd.notna(value):
                details.append({
                    '证券代码': code, '报表来源': source, '报告期': row.name,
                    '披露日期': row.get('披露日期', pd.NaT), '指标': field,
                    '数值': value, '单位': '%' if field in ('负债率','毛利率','ROE') else '倍' if field=='流动比率' else '元',
                    '来源字段': columns.get(field, ''),
                })
    return details


def finance_card_supplements(details, code, report_date, disclosed):
    if pd.isna(disclosed):
        return {}
    sources = {
        '收入': ('东方财富利润表', '东方财富利润表（近期）', 'Tushare利润表'),
        '经营现金流': ('东方财富现金流量表', '东方财富现金流量表（近期）', 'Tushare现金流量表'),
        '负债率': ('东方财富资产负债表','Tushare资产负债表'),
        'ROE': ('东方财富指标',),
    }
    matching = {}
    for item in details:
        sources_for_field = sources.get(item['指标'], ())
        if (item['报表来源'] in sources_for_field and item['证券代码'] == code
                and item['报告期'] == report_date and item['披露日期'] == disclosed):
            matching.setdefault(item['指标'], item)
    return matching


@st.cache_resource(show_spinner=False)
def finance_workers():
    # A timed-out provider may still be finishing. Bound running work across sessions.
    return ThreadPoolExecutor(max_workers=9), BoundedSemaphore(9)


def recent_financial_statement(symbol, statement):
    from bs4 import BeautifulSoup

    root = 'https://emweb.securities.eastmoney.com/PC_HSF10/NewFinanceAnalysis/'
    prefix, title = {'profit': ('lrb', '利润表'), 'cash': ('xjllb', '现金流量表')}[statement]
    label = '东方财富近期'+title
    page = direct_get(label, root+'Index', {'type': 'web', 'code': symbol.lower()}, encoding='utf-8')
    company = BeautifulSoup(page, 'html.parser').find(id='hidctype')
    if company is None or not company.get('value'):
        raise ValueError('未取得公司报表类型')
    params = {'companyType': company['value'], 'reportDateType': '0', 'code': symbol}
    response = direct_get(label, root+prefix+'DateAjaxNew', params)
    dates = sorted({
        str(row.get('REPORT_DATE', ''))[:10] for row in response.get('data', [])
    } - {''}, reverse=True)
    if not dates or not all(re.fullmatch(r'[0-9]{4}-[0-9]{2}-[0-9]{2}', day) for day in dates[:5]):
        raise ValueError('未取得有效报表报告期')
    response = direct_get(label, root+prefix+'AjaxNew', {
        **params, 'reportType': '1', 'dates': ','.join(dates[:5]),
    })
    frame = pd.DataFrame(response.get('data', []))
    if 'SECURITY_CODE' not in frame or 'REPORT_DATE' not in frame:
        raise ValueError('近期报表缺少证券身份或报告期')
    if not frame['REPORT_DATE'].astype(str).str[:10].isin(dates[:5]).all():
        raise ValueError('近期报表返回报告期与请求不一致')
    return frame


def finance_source(code, api, kwargs):
    if api == 'tushare_statement':
        return finance_normalize(backups.financial_statement(code, kwargs['statement']))
    fetch = recent_financial_statement if api == 'recent_financial_statement' else getattr(ak, api)
    raw = fetch(**kwargs)
    if 'SECURITY_CODE' in raw:
        actual = raw['SECURITY_CODE'].astype(str).str.strip().str.removesuffix('.0').str.zfill(6)
        if not actual.eq(code).all():
            raise ValueError('数据源返回证券代码与查询不一致')
    if api == 'stock_financial_analysis_indicator_em' and 'SECUCODE' in raw:
        if not raw['SECUCODE'].astype(str).str.upper().eq(kwargs['symbol']).all():
            raise ValueError('数据源返回证券市场与查询不一致')
    return finance_normalize(raw)


@st.cache_data(ttl=600,show_spinner=False)
def finance_fetch(code,full=False):
    import os

    symbol=('SH' if code.startswith('6') else 'BJ' if code.startswith(('4','8','92')) else 'SZ')+code
    attempts=[]; frames=[]
    indicator_symbol=f'{code}.{symbol[:2]}'
    sources=[('东方财富指标','stock_financial_analysis_indicator_em',dict(symbol=indicator_symbol,indicator='按报告期')),('新浪指标','stock_financial_analysis_indicator',dict(symbol=code,start_year=str(pd.Timestamp.now().year-11)))]
    sources += [('东方财富利润表','stock_profit_sheet_by_report_em',dict(symbol=symbol)),('东方财富资产负债表','stock_balance_sheet_by_report_em',dict(symbol=symbol))]
    if full:
        sources.append(('东方财富现金流量表','stock_cash_flow_sheet_by_report_em',dict(symbol=symbol)))
    else:
        sources.append(('东方财富现金流量表（近期）','recent_financial_statement',dict(symbol=symbol,statement='cash')))
    sources.append(('东方财富利润表（近期）','recent_financial_statement',dict(symbol=symbol,statement='profit')))
    if full:
        if hasattr(ak, 'stock_financial_abstract_ths'):
            sources.append(('同花顺摘要','stock_financial_abstract_ths',dict(symbol=code,indicator='按报告期')))
        else:
            attempts.append('同花顺摘要：当前 AKShare 未提供原摘要接口')
    if os.environ.get('TUSHARE_TOKEN'):
        sources.extend((label,'tushare_statement',{'statement':statement}) for label,statement in [
            ('Tushare利润表','income'),('Tushare资产负债表','balancesheet'),('Tushare现金流量表','cashflow')])
    executor, slots = finance_workers()
    futures = {}
    for name, api, kwargs in sources:
        if not slots.acquire(blocking=False):
            attempts.append(name+'：接口繁忙，本次未发起')
            continue
        try:
            future = executor.submit(finance_source, code, api, kwargs)
        except Exception:
            slots.release()
            raise
        future.add_done_callback(lambda _: slots.release())
        futures[name] = future

    _, pending = wait(futures.values(), timeout=25)
    for name, future in futures.items():
        if future in pending:
            future.cancel()
            attempts.append(name+'：超过本次等待时限')
            continue
        try:
            frames.append((name,future.result()))
            attempts.append(name+'：成功')
        except Exception as e:
            attempts.append(name+'：'+str(e)[:100])
    if not frames: raise ValueError('；'.join(attempts))
    # Keep each provider's report intact; do not mix different providers in ratios.
    # Do not merge different disclosure versions or unknown report scopes.
    # Prefer the latest coherent report with most core fields, not an incomplete EM frame.
    core=['收入','归母利润','ROE','毛利率','经营现金流','负债率','净资产','合并净利润']
    primary=[pair for pair in frames if not pair[0].startswith('Tushare') and pair[0] not in ('东方财富利润表（近期）','东方财富现金流量表（近期）')] or frames
    name,f=max(primary,key=lambda pair:(pair[1].index.max(),sum(pd.notna(pair[1].iloc[-1].get(k)) for k in core)))
    f=f.copy()
    f.attrs['field_sources']={k:name+' / '+v for k,v in f.attrs.get('field_columns',{}).items()}
    f.attrs.update(storage_status=name,attempts=attempts,stock_code=code,full=full,
                   statement_details=finance_statement_details(frames,code))
    return f

FINANCIAL_COMPANY_TYPES={'600036':'银行','601318':'保险及综合金融'}


def finance_scores(f,ordinary=False):
    ordinary=ordinary and f.attrs.get('stock_code') not in FINANCIAL_COMPANY_TYPES
    scores={}; values={}; risks=[]
    if f.empty: return scores,values,risks
    a=f.iloc[-1]; annual=f.loc[(f.index.month==12)&(f.index.day==31)]
    def num(row,k):
        v=row.get(k,np.nan); return float(v) if pd.notna(v) and np.isfinite(v) else np.nan
    def put(k,v,s,desc):
        if np.isfinite(v): scores[k]=s; values[k]=desc
    def tier(v,thresholds): return next((s for t,s in thresholds if v>=t),0)
    today=pd.Timestamp.now(tz='Asia/Shanghai').tz_localize(None).normalize()
    fresh=(today-a.name).days <= (550 if a.name.month==12 and a.name.day==31 else 190)
    if (today-a.name).days>190: risks.append('最新报告期较旧，请核对是否已有更新季报；年度分析单独保留')
    r=num(a,'收入同比'); p=num(a,'归母利润'); g=num(a,'利润同比')
    put('收入增长',r,tier(r,[(20,6),(10,5),(5,4),(0,3),(-9.999999,1)]),f'营收同比 {r:.2f}%')
    prev=f.loc[f.index==a.name-pd.DateOffset(years=1)]
    old=num(prev.iloc[-1],'归母利润') if not prev.empty else np.nan
    if p<0: risks.append('本期归母净利润为负')
    if np.isfinite(p) and np.isfinite(old):
        if old>0 and p>0:
            g=100*(p/old-1); points=tier(g,[(30,6),(15,5),(5,4),(0,3),(-19.999999,1)]); desc=f'归母利润同比 {g:.2f}%'
        elif old<0 and p>0: points,desc=5,'扭亏为盈'
        elif old<0 and p<=0:
            g=100*(p-old)/abs(old); points=tier(g,[(50,3),(20,2),(0.00000001,1)]); desc=f'亏损改善幅度 {g:+.2f}%（正值为收窄）'
        elif old>0 and p<0: points,desc=0,'由盈转亏'; risks.append(desc)
        elif old==0 and p>0: points,desc=3,'由盈亏平衡转为盈利'
        else: points,desc=0,'利润为零或转为亏损'
        put('利润增长',p,points,desc)
    elif p<0: risks.append('缺少同期利润，亏损改善未评分')
    if not annual.empty:
        b=annual.iloc[-1]; roe=num(b,'ROE'); equity=num(b,'净资产')
        if equity>0 and (today-b.name).days<=550: put('ROE',roe,tier(roe,[(20,6),(15,5),(10,4),(5,3),(0,1)]),f'{b.name.year}年度加权ROE {roe:.2f}%')
        last=annual.tail(3); ps=last.get('归母利润',pd.Series(dtype=float))
        if len(ps)==3 and ps.notna().all() and list(last.index.year)==list(range(last.index[-1].year-2,last.index[-1].year+1)):
            n=int((ps>0).sum());
            if n==0 and (ps<0).all(): risks.append('连续三个完整年度亏损')
            scores['盈利稳定性']=4 if n==3 and (ps.diff().dropna()>0).all() else n; values['盈利稳定性']='最近三个完整年度归母利润'
    cash=num(a,'经营现金流'); net=num(a,'合并净利润')
    if cash<0: risks.append('经营现金流为负')
    if ordinary and net>0 and np.isfinite(cash):
        ratio=cash/net; put('现金流',ratio,tier(ratio,[(1,4),(.8,3),(.5,2),(0,1)]),f'经营现金流/合并净利润 {ratio:.1%}')
    if ordinary and net<=0 and np.isfinite(cash):
        put('现金流',cash,1 if cash>0 else 0,'亏损或盈亏平衡期间：经营现金流为正1分，否则0分；不使用利润比率')
    if not prev.empty and cash>0 and num(prev.iloc[-1],'经营现金流')<0: risks.append('积极变化：经营现金流由负转正')
    if num(a,'毛利率')<0: risks.append('毛利率为负，关注主营业务成本')
    debt=num(a,'负债率'); current=num(a,'流动比率'); quick=num(a,'速动比率'); equity=num(a,'净资产'); goodwill=num(a,'商誉')
    if equity<0: risks.append('净资产为负')
    if ordinary:
        if 0<=debt: put('负债率',debt,3 if debt<=40 else 2 if debt<=60 else 1 if debt<=75 else 0,f'资产负债率 {debt:.2f}%')
        if current>=0 and quick>=0: put('偿债',current,2 if current>=1.5 and quick>=1 else 1 if current>=1 and quick>=.5 else 0,f'流动比率 {current:.2f} / 速动比率 {quick:.2f}')
        if equity>0 and goodwill>=0: put('商誉',goodwill/equity,2 if goodwill/equity<=.1 else 1 if goodwill/equity<=.3 else 0,f'商誉/净资产 {goodwill/equity:.1%}')
    if r<0: risks.append('营收同比下降')
    if num(a,'扣非利润')<0: risks.append('扣非净利润为负')
    if not fresh:
        for k in list(scores):
            if k not in ('ROE','盈利稳定性'): scores.pop(k); values.pop(k,None)
    return scores,values,risks

FINANCIAL_DISCLOSURES={
    '600036':{
        'columns':('计算口径','核心一级资本充足率','一级资本充足率','资本充足率'),
        'periods':{
            '2026-09-30':('2026-10-31','https://static.cninfo.com.cn/finalpage/2026-10-31/1225649239.PDF',[
                ('集团高级法','14.39%','16.89%','18.65%'),
                ('集团权重法','12.08%','14.18%','15.28%'),
            ]),
            '2026-06-30':('2026-08-28','https://static.cninfo.com.cn/finalpage/2026-08-28/1225531453.PDF',[
                ('集团高级法','14.07%','16.59%','18.33%'),
                ('集团权重法','11.84%','13.96%','15.06%'),
            ]),
        },
    },
    '601318':{
        'columns':('保险子公司','核心偿付能力充足率','综合偿付能力充足率'),
        'periods':{
            '2026-09-30':('2026-10-29','https://big5.sse.com.cn/site/cht/www.sse.com.cn/disclosure/listedinfo/announcement/c/new/2026-10-29/601318_20261029_0BZZ.pdf',[
                ('平安寿险','137.7%','187.6%'),
                ('平安产险','163.9%','216.9%'),
                ('平安养老险','294.2%','409.5%'),
                ('平安健康险','238.3%','280.2%'),
            ]),
            '2026-06-30':('2026-08-21','https://static.cninfo.com.cn/finalpage/2026-08-21/1225487480.PDF',[
                ('平安寿险','133.8%','185.5%'),
                ('平安产险','179.3%','228.5%'),
                ('平安养老险','318.9%','430.0%'),
                ('平安健康险','247.5%','289.0%'),
            ]),
        },
    },
}


def financial_disclosure_panel(code):
    disclosure=FINANCIAL_DISCLOSURES[code]
    periods=disclosure['periods']
    ordered=sorted(periods,reverse=True)
    with st.expander('金融行业指标｜正式披露'):
        for period,tab in zip(ordered,st.tabs(ordered)):
            with tab:
                published,source,rows=periods[period]
                st.caption(f'报告期：{period} · 披露日期：{published}。经人工核对的披露数据，后续报告需补录。')
                if code=='601318':
                    st.caption('各行分别对应保险子公司，集团层面指标需另行核对。')
                st.dataframe(pd.DataFrame(rows,columns=disclosure['columns']),hide_index=True)
                st.link_button('查看所选报告期原文',source)
        st.caption('仅展示披露数据，暂未纳入综合评分。')


def finance_panel(code):
    st.markdown('#### 💰 公司基本面分析 · '+code)
    if not st.checkbox('加载真实财报（按需查询）',key='fin_'+code): return {},{}
    full=st.checkbox('获取完整现金流历史及额外备用来源',key='finfull_'+code)
    company_type=FINANCIAL_COMPANY_TYPES.get(code)
    if company_type:
        ordinary=False
        st.caption(f'行业：{company_type}。通用现金流、偿债、负债率及商誉规则不适用，行业专用评分待接入。')
    else:
        ordinary=st.checkbox('确认属于普通非金融企业（启用通用偿债及现金流评分）',key='finordinary_'+code)
    active=st.session_state.get('active_query_v715')
    error=None
    try:
        with st.spinner('正在读取财报（缓存或数据接口），完成后显示来源及缺项'):
            f=finance_fetch(code,full)
    except Exception as exc:
        error=exc
    if active and (not request_matches(st.session_state.get('active_query_v715'),active) or active['identity']!='stock:'+code or active['status']!='ready'):
        st.error('财报请求已失效，拒绝展示'); return {},{}
    if error is not None:
        st.warning('财报暂不可用：'+str(error)[:400])
        if company_type:
            financial_disclosure_panel(code)
        return {},{}
    if f.attrs.get('stock_code')!=code or f.attrs.get('full')!=full:
        st.error('财报身份或查询模式不一致，已停止展示'); return {},{}
    if company_type:
        financial_disclosure_panel(code)
    a=f.iloc[-1]
    statement_details=f.attrs.get('statement_details', [])
    supplements=finance_card_supplements(statement_details,code,a.name,a.get('披露日期'))
    fields=['收入','归母利润','ROE','毛利率','经营现金流','负债率']
    available=sum(pd.notna(a.get(k)) or k in supplements for k in fields)
    st.caption(f'财报状态：已返回；可显示核心字段 {available}/6；补充展示不改变评分')
    st.caption('财报证券：'+code)
    st.caption('报告期：'+date_label(a.name)+'｜来源：'+f.attrs['storage_status'])
    st.caption('营业总收入：'+(f"{a['营业总收入']/1e8:.2f}亿元" if pd.notna(a.get('营业总收入')) else '暂无数据'))
    st.caption('披露日期：'+(date_label(a['披露日期']) if pd.notna(a.get('披露日期')) else '未取得；不可用于历史评分回测'))
    for k in fields:
        v=a.get(k,np.nan)
        supplemental=supplements.get(k) if pd.isna(v) else None
        if supplemental is not None:
            v=supplemental['数值']
        label=('年度ROE' if a.name.month==12 and a.name.day==31 else '报告期累计ROE') if k=='ROE' else '营业收入' if k=='收入' else k
        st.metric(label,'暂无数据' if pd.isna(v) else f'{v:.2f}%' if k in ('ROE','毛利率','负债率') else f'{v/1e8:.2f}亿元')
        if supplemental is not None:
            st.caption(f"补充来源：{supplemental['报表来源']}｜{supplemental['来源字段']}")
    if statement_details:
        with st.expander('分别查看利润表、资产负债表和现金流量表'):
            st.caption('各表按自己的报告期、披露日期和来源显示。补充字段不参与跨报表评分。')
            st.dataframe(pd.DataFrame(statement_details),hide_index=True)
    annual=f.loc[(f.index.month==12)&(f.index.day==31)]
    options=[k for k in ['收入','归母利润','ROE','毛利率','经营现金流','负债率'] if k in annual and annual[k].notna().any()]
    if options:
        k=st.selectbox('年度财务走势',options,key='finmetric_'+code); n=st.radio('历史范围',[3,5,10],horizontal=True,key='finyears_'+code)
        series=annual[k].tail(n); fig=go.Figure(go.Bar(x=series.index.year,y=series if k in ['ROE','毛利率','负债率'] else series/1e8,marker_color=['#5088B8' if v<0 else '#E05260' if v>0 else '#999999' for v in series])); fig.update_layout(height=300,yaxis_title='%' if k in ['ROE','毛利率','负债率'] else '亿元',template='plotly_white'); st.plotly_chart(fig,use_container_width=True)
    st.caption('图例：红色＝正值，蓝色＝负值，灰色＝零；颜色不代表所有指标的好坏。')
    scores,values,risks=finance_scores(f,ordinary)
    if '利润增长' in values: st.write('盈利变化：'+values['利润增长'])
    with st.expander('扭亏为盈情景测算（假设，不是预测）'):
        rev=st.number_input('假设年度营业收入（亿元）',min_value=0.0,value=10.0,key='scenario_rev_'+code)
        margin=st.number_input('假设归母净利率（%）',min_value=-100.0,max_value=100.0,value=5.0,key='scenario_margin_'+code)
        pe=st.number_input('假设盈利后PE（倍）',min_value=0.1,value=30.0,key='scenario_pe_'+code)
        cap=st.number_input('手动输入当前总市值（亿元）',min_value=0.0,value=0.0,key='scenario_cap_'+code)
        profit=rev*margin/100; st.metric('假设归母净利润（亿元）',f'{profit:.2f}')
        if profit>0:
            target=profit*pe; st.metric('假设理论市值（亿元）',f'{target:.2f}')
            if cap>0: st.metric('理论市值变化',f'{(target/cap-1)*100:+.2f}%')
        else: st.caption('未盈利，不适用正PE估值。')
        st.caption('手动假设参数，不代表预测收益；未考虑股本变化、分红和交易成本。')
    for risk in risks: st.warning(risk)
    st.caption('未发现上述风险不代表没有风险；毛利率行业对比、质押及审计风险尚未评分。')
    with st.expander('财报明细、来源与评分标准'):
        st.write(f.attrs.get('attempts',[])); st.write('字段来源（未核实披露版本，不跨报表拼接）',f.attrs.get('field_sources',{})); st.dataframe(f.sort_index(ascending=False)); st.caption('收入增长≥20/10/5/0%得6/5/4/3分，下降不足10%得1分，否则0。盈利增长≥30/15/5/0%得6/5/4/3分，下降不足20%得1分，否则0。扭亏5分；亏损收窄≥50/20/大于0%得3/2/1分；扩大或由盈转亏0分。亏损期间经营现金流为正1分，否则0分。年度ROE≥20/15/10/5/0%得6/5/4/3/1分。现金流/利润≥100/80/50/0%得4/3/2/1分。连续三年盈利且增长4分，否则按盈利年数。负债率≤40/60/75%得3/2/1分，否则0。流动/速动比率≥1.5/1得2分，≥1/0.5得1分，否则0。商誉/净资产≤10/30%得2/1分，否则0。规则未经回测。')
    return scores,values


def negative_pe_panel(x):
    if 'pe_raw' not in x or 'bond' not in x: return
    raw=x.pe_raw.where(np.isfinite(x.pe_raw)); neg=raw.where(raw<0)
    if not neg.notna().any(): return
    with st.expander('负PE与亏损收益率差（独立分析）',expanded=bool(pd.notna(raw.iloc[-1]) and raw.iloc[-1]<0)):
        st.caption('负PE不参与传统ERP、历史分位或估值评分；亏损收益率差＝100/负PE－国债收益率。')
        last=raw.last_valid_index(); v=raw.loc[last]
        st.metric('最近有效原始PE',f'{v:.2f}倍'); st.caption('PE日期：'+date_label(last))
        spread=(100/neg-x.bond).replace([np.inf,-np.inf],np.nan)
        if spread.notna().any():
            day=spread.last_valid_index(); st.metric('最近负PE共同日收益率差',f'{spread.loc[day]:.2f}%'); st.caption('共同日期：'+date_label(day)+'；不是当前ERP或预期收益。')
            fig=go.Figure(go.Scatter(x=spread.index,y=spread,name='亏损收益率差',line=dict(color='#5088B8'),connectgaps=False)); fig.update_layout(height=300,template='plotly_white',yaxis_title='百分点'); time_axis(fig); st.plotly_chart(fig,use_container_width=True)
        st.caption('蓝线：负PE收益率差；空白表示不适用或缺少数据。建议结合PB、PS和财报研究。')

def score_panel(x,code):
    financial_scores,financial_values=finance_panel(code)
    st.markdown('#### 🎯 综合研究评分 · V1.0试行')
    today=pd.Timestamp.now(tz='Asia/Shanghai').tz_localize(None).normalize()
    scores=dict(financial_scores); values=dict(financial_values)
    for metric,col in [('ERP','erp'),('PE','pe'),('PB','pb')]:
        if col not in x: continue
        v=x[col].where(np.isfinite(x[col])); v=v.where(v>0) if metric!='ERP' else v
        v=v.dropna(); v=v.loc[v.index<daily_cutoff()]
        if len(v)<253 or (today-v.index[-1]).days>7 or v.index[-1]!=x.close.last_valid_index(): continue
        prior=v.iloc[:-1]; prior=prior.loc[prior.index>=v.index[-1]-pd.Timedelta(days=3652)]
        r=100*(prior<=v.iloc[-1]).mean() if len(prior)>=252 else np.nan
        if pd.notna(r): scores[metric]=score_percentile(r,metric); values[metric]=f'历史分位 {r:.1f}% · {date_label(v.index[-1])}'
    p=x.close.dropna(); p=p.loc[p.index<daily_cutoff()]
    if len(p)>=120 and (today-p.index[-1]).days<=7:
        a,b,c=[p.tail(n).mean() for n in (20,60,120)]
        scores['均线']=3 if p.iloc[-1]>a>b>c else 0 if p.iloc[-1]<a<b<c else 1.5
        values['均线']='收盘及20/60/120日均线：多头3分，空头0分，其他1.5分'
    rows=[]
    for dim,maximum,items in SCORE_RULES:
        for n,m in items: rows.append({'维度':dim,'指标':n,'满分':m,'得分':scores.get(n),'依据':values.get(n,'待接入或有效数据不足')})
    coverage=sum(r['满分'] for r in rows if r['得分'] is not None); earned=sum(v for v in scores.values() if v is not None)
    st.metric('已评项目得分',f'{earned:g} / {coverage}分' if coverage else '暂无评分')
    st.markdown(f"**评分完成度：{coverage} / 100**")
    st.markdown(f'<div role="progressbar" aria-label="评分完成度" aria-valuemin="0" aria-valuemax="100" aria-valuenow="{coverage}" style="height:10px;background:#D9D9D9;border-radius:8px;overflow:hidden"><div style="height:100%;width:{coverage}%;background:#E05260;border-radius:8px"></div></div>',unsafe_allow_html=True)
    st.caption(f'珊瑚红：已评估 {coverage}% · 灰色：未评估 {100-coverage}%')
    if coverage<100:
        st.caption('目前只评估了部分指标，不能据此判断整体投资价值或上涨概率。' if coverage else '暂无满足条件的评分数据。')
    with st.expander('评分明细与标准'):
        st.dataframe(pd.DataFrame(rows),hide_index=True)
        st.caption('ERP分位≥90/80/70/50/30/10/0%分别得10/9/8/6/4/2/0分；PE、PB、PS分位≤10/30/50/70/90/100%分别得PE 5/4/3/2/1/0，PB 4/3/2.5/1.5/0.5/0，PS 3/2.5/2/1/0.5/0。估值至少252个此前样本，数据不超过7天。')
        st.caption('未评项目不计零分；规则尚未回测。部分财务风险已接入，未评估风险不代表不存在。')


def normalize_watch(value):
    if not isinstance(value,dict): return {}
    return {str(c):str(g).strip()[:40] or '默认分组' for c,g in list(value.items())[:100] if re.fullmatch(r'(?:idx:|etf:)?\d{6}',str(c)) and isinstance(g,str)}

# Supabase Auth and RLS-protected REST API; no privileged key required.
def cloud_config():
    try:
        cfg=st.secrets['supabase']; url=str(cfg['url']).rstrip('/'); key=str(cfg['key'])
        if not re.fullmatch(r'https://[a-z0-9-]+\.supabase\.co',url) or not key.startswith('sb_publishable_'): return None
        return url,key
    except Exception: return None

def cloud_request(path, method='GET', payload=None, token=None, params=None, prefer=None):
    url,key=cloud_config()
    headers={'apikey':key,'Content-Type':'application/json'}
    if token: headers['Authorization']='Bearer '+token
    if prefer: headers['Prefer']=prefer
    r=requests.request(method,url+path,headers=headers,json=payload,params=params,timeout=(5,15))
    if not r.ok: raise RuntimeError(f'云端请求失败（HTTP {r.status_code}）')
    return r.json() if r.content else None

# Remembered login: opaque browser key, server-side credentials, fixed 30-day lifetime.
import secrets
import hashlib
import streamlit.components.v1 as components

LOGIN_DB=DB_PATH.with_name('erp_login_sessions.sqlite3')
LOGIN_LOCK=Lock()
LOGIN_HTML=r"""<!doctype html><html><body><script>
const send=(type,extra={})=>parent.postMessage({isStreamlitMessage:true,type,...extra},'*');
let last='';
window.addEventListener('message',e=>{
 if(e.source!==parent||e.data.type!=='streamlit:render')return;
 const a=e.data.args||{}; let out;
 try {
  const k='erp_login_v656';
  if(a.op==='write')localStorage.setItem(k,a.token);
  if(a.op==='clear')localStorage.removeItem(k);
  out={op:a.op,nonce:a.nonce||'',token:localStorage.getItem(k)||'',ok:true};
 } catch(err){out={op:a.op,nonce:a.nonce||'',token:'',ok:false};}
 const v=JSON.stringify(out); if(v!==last){last=v;send('streamlit:setComponentValue',{value:out,dataType:'json'});}
 send('streamlit:setFrameHeight',{height:0});
});
send('streamlit:componentReady',{apiVersion:1});send('streamlit:setFrameHeight',{height:0});
</script></body></html>"""

def login_component():
    folder=Path(__file__).resolve().parent/'erp_login_component'
    folder.mkdir(exist_ok=True)
    f=folder/'index.html'
    if not f.exists() or f.read_text()!=LOGIN_HTML: f.write_text(LOGIN_HTML)
    return components.declare_component('erp_remember_login',path=str(folder))

def login_db():
    fd=os.open(str(LOGIN_DB),os.O_CREAT|os.O_RDWR,0o600); os.close(fd)
    con=sqlite3.connect(str(LOGIN_DB),timeout=15)
    con.execute('CREATE TABLE IF NOT EXISTS sessions (digest TEXT PRIMARY KEY, auth TEXT NOT NULL, expires REAL NOT NULL)')
    con.execute('DELETE FROM sessions WHERE expires<=?',(time.time(),)); con.commit()
    return con

def login_digest(token): return hashlib.sha256(token.encode()).hexdigest()

def remember_create(auth):
    token=secrets.token_urlsafe(32)
    with closing(login_db()) as con, con:
        con.execute('INSERT INTO sessions VALUES (?,?,?)',(login_digest(token),json.dumps(auth),time.time()+30*86400))
    return token

def remember_read(token):
    if not isinstance(token,str) or not re.fullmatch(r'[A-Za-z0-9_-]{43}',token): return None
    with closing(login_db()) as con:
        row=con.execute('SELECT auth FROM sessions WHERE digest=? AND expires>?',(login_digest(token),time.time())).fetchone()
    return json.loads(row[0]) if row else None

def remember_delete(token):
    if token:
        with closing(login_db()) as con, con: con.execute('DELETE FROM sessions WHERE digest=?',(login_digest(token),))

def refresh_auth(a):
    fresh=cloud_request('/auth/v1/token','POST',{'refresh_token':a['refresh_token']},params={'grant_type':'refresh_token'})
    a.update(access_token=fresh['access_token'],refresh_token=fresh['refresh_token'],expiry=time.time()+fresh.get('expires_in',3600))
    return a

def remember_bridge():
    ss=st.session_state
    pending=ss.get('remember_pending')
    op,token,nonce=pending if pending else ('read','','')
    try: result=login_component()(op=op,token=token,nonce=nonce,key='erp_login_bridge',default=None)
    except Exception:
        ss.pop('remember_pending',None); ss['remember_checked']=True
        st.caption('本机登录保存不可用，本次仍可登录。'); return
    if pending:
        if not isinstance(result,dict) or result.get('nonce')!=nonce: st.stop()
        ss.pop('remember_pending',None); ss['remember_checked']=True
        if not result.get('ok') or (op=='write' and result.get('token')!=token):
            if op=='write': remember_delete(token); ss.pop('remember_key',None)
            st.warning('浏览器未能保存登录状态。')
        return
    if ss.get('remember_checked'): return
    if result is None:
        if st.button('跳过自动恢复',key='skip_remember'): ss['remember_checked']=True; st.rerun()
        st.stop()
    ss['remember_checked']=True
    token=result.get('token','') if isinstance(result,dict) else ''
    if token and 'cloud_auth' not in ss:
        try:
            a=remember_read(token)
            if a:
                ss['remember_key']=token; ss['cloud_auth']=a
                cloud_token()
                cloud_request('/auth/v1/user',token=ss['cloud_auth']['access_token'])
        except Exception:
            ss.pop('cloud_auth',None); ss.pop('remember_key',None)
            st.warning('自动恢复未成功，请重新登录。')

def cloud_token():
    ss=st.session_state; a=ss['cloud_auth']
    token=ss.get('remember_key')
    if token:
        with LOGIN_LOCK:
            current=remember_read(token)
            if current is None: raise RuntimeError('登录已过期，请退出后重新登录')
            a.update(current)
            if time.time()>=a['expiry']-60:
                refresh_auth(a)
                with closing(login_db()) as con, con:
                    con.execute('UPDATE sessions SET auth=? WHERE digest=?',(json.dumps(a),login_digest(token)))
    elif time.time()>=a['expiry']-60: refresh_auth(a)
    return a['access_token']

def cloud_load():
    a=st.session_state['cloud_auth']
    rows=cloud_request('/rest/v1/user_settings',token=cloud_token(),params={'user_id':'eq.'+a['uid'],'select':'watchlist,watch_groups'})
    row=rows[0] if rows else {}
    groups=row.get('watch_groups',{})
    if not isinstance(groups,dict): groups={}
    return normalize_watch({c:groups.get(c,'默认分组') for c in row.get('watchlist',[]) if isinstance(c,str)})

def cloud_save(data):
    a=st.session_state['cloud_auth']
    cloud_request('/rest/v1/user_settings','POST',{'user_id':a['uid'],'watchlist':list(data),'watch_groups':data,'updated_at':pd.Timestamp.now(tz='UTC').isoformat()},token=cloud_token(),params={'on_conflict':'user_id'},prefer='resolution=merge-duplicates,return=minimal')

def account_panel():
    ss=st.session_state
    if not cloud_config():
        st.warning('云端连接未配置或格式不正确，游客收藏仅在当前会话有效。')
        return
    remember_bridge()
    if 'cloud_auth' in ss:
        if 'cloud_loaded' not in ss:
            try:
                ss['watch_data']=cloud_load(); ss['cloud_loaded']=True
            except Exception:
                st.error('云端收藏读取失败，未覆盖任何数据。请重试或退出后重新登录。')
                if st.button('重试云端读取'): st.rerun()
                st.stop()
        with st.expander('🐱 账号管理 · 已登录'):
            st.caption(ss['cloud_auth']['email'])
            if st.button('退出账号',key='cloud_logout'):
                try: cloud_request('/auth/v1/logout','POST',token=cloud_token())
                except Exception: pass
                token=ss.get('remember_key'); remember_delete(token)
                ss.clear(); st.query_params.clear()
                ss['remember_pending']=('clear','',secrets.token_hex(12)); st.rerun()
            if st.button('同步其他设备的收藏',key='cloud_reload'):
                try: ss['watch_data']=cloud_load(); ss.pop('watch_result',None); st.rerun()
                except Exception: st.error('同步失败，保留当前收藏。')
        return
    with st.expander('账号登录 / 注册',expanded=not ss.get('guest_mode',False)):
        action=st.radio('操作',['登录','注册'],horizontal=True,key='cloud_action')
        with st.form('cloud_login_form'):
            email=st.text_input('邮箱'); password=st.text_input('密码',type='password')
            remember=st.checkbox('保持登录状态（30天）',value=True)
            submit=st.form_submit_button(action)
        if submit:
            if not email.strip() or len(password)<8: st.warning('请输入邮箱和至少8位密码。')
            else:
                try:
                    if action=='注册':
                        cloud_request('/auth/v1/signup','POST',{'email':email.strip(),'password':password})
                        st.success('注册请求已提交。若收到验证邮件，请完成验证后登录。')
                    else:
                        a=cloud_request('/auth/v1/token','POST',{'email':email.strip(),'password':password},params={'grant_type':'password'})
                        ss.clear(); st.query_params.clear()
                        ss['cloud_auth']={'uid':a['user']['id'],'email':a['user'].get('email',email),'access_token':a['access_token'],'refresh_token':a['refresh_token'],'expiry':time.time()+a.get('expires_in',3600)}
                        ss['remember_checked']=True
                        if remember:
                            try:
                                token=remember_create(ss['cloud_auth']); ss['remember_key']=token
                                ss['remember_pending']=('write',token,secrets.token_hex(12))
                            except Exception: st.warning('本机登录保存失败，本次登录仍有效。')
                        st.rerun()
                except Exception: st.error('认证未成功，请检查邮箱、密码、邮箱验证状态或网络。')
        if st.button('游客访问',key='cloud_guest'): ss['guest_mode']=True; st.rerun()
    if not ss.get('guest_mode'): st.stop()


def save_watch(data):
    data=normalize_watch(data)
    if 'cloud_auth' in st.session_state:
        try: cloud_save(data)
        except Exception:
            st.error('云端保存失败，原收藏未修改，请重试。'); st.stop()
        st.session_state['watch_data']=data
        return
    st.session_state['watch_data']=data
    st.toast('游客收藏仅在当前会话有效')

def init_watch():
    st.session_state.setdefault('watch_data',{})

def favorites():
    return [c for c in st.session_state.get('watch_data',{}) if ':' not in c]

def change_favorites(add=(),remove=()):
    data=st.session_state.get('watch_data',{}).copy()
    for c in remove: data.pop(c,None)
    for c in add: data.setdefault(c,'默认分组')
    if len(data)>100: st.warning('自选最多100只'); return
    save_watch(data)
    st.session_state.pop('watch_result',None)

def favorite_button(code,key):
    exists=code in st.session_state.get("watch_data",{})
    if st.button('★ 取消收藏' if exists else '☆ 收藏当前股票',key=key):
        change_favorites(remove=[code] if exists else [],add=[] if exists else [code])
        st.rerun()

def monitor_data(pool, refresh=False, interval=3600):
    day=pd.Timestamp.now(tz='Asia/Shanghai').strftime('%Y/%m/%d')
    saved=st.session_state.get('watch_result')
    if refresh or saved is None or saved[0]!=pool or saved[1]!=day or len(saved)<5 or time.time()-saved[4]>=interval:
        progress=st.progress(0,text='准备更新自选股')
        shared=bond(); histories={}; rows=[]
        progress.progress(0,text=f"国债数据已获取，正在核验 0/{len(pool)} 只股票")
        def fetch(c):
            try:
                x=stock(c,_shared_bond=shared); a=x.dropna(subset=['erp']).iloc[-1]
                prev=x.dropna(subset=['erp']).iloc[:-1]
                b=prev.iloc[-1] if len(prev) else None
                return c,x,{'代码':c,'ERP':a.erp,'历史分位':a['rank'],'ERP日变化':a.erp-b.erp if b is not None else np.nan,'分位日变化':a['rank']-b['rank'] if b is not None else np.nan,'日期':date_label(a.name),'状态':quality_status(x)}
            except Exception as e:
                return c,None,{'代码':c,'状态':str(e)[:120]}
        with ThreadPoolExecutor(max_workers=min(5,len(pool))) as executor:
            for i,f in enumerate(as_completed([executor.submit(fetch,c) for c in pool]),1):
                c,x,row=f.result(); rows.append(row)
                if x is not None: histories[c]=x
                progress.progress(i/len(pool),text=f'已完成 {i}/{len(pool)}（{i/len(pool):.0%}）：{c}')
        saved=(pool,day,pd.DataFrame(rows),histories,time.time())
        st.session_state['watch_result']=saved
    return saved

def alert_rows(histories, threshold, today):
    rows=[]
    for code,x in histories.items():
        v=x.dropna(subset=['erp']); a=v.iloc[-1]; b=v.iloc[-2] if len(v)>1 else None
        age=(today-pd.Timestamp(a.name).normalize()).days
        r=a.get('rank',np.nan); n=a.get('prior_count',0)
        delta=a.erp-b.erp if b is not None else np.nan
        if '历史快照' in x.attrs.get('storage_status','') or '历史快照' in x.attrs.get('bond_storage_status',''): state='备用历史数据，暂停预警'
        elif age>7 or age<0: state='数据日期异常或过期'
        elif n<252 or not np.isfinite(r): state='历史样本不足'
        elif r>=threshold:
            level=95 if r>=95 else 90 if r>=90 else 80
            crossed=b is not None and b.get('prior_count',0)>=252 and np.isfinite(b.get('rank',np.nan)) and b['rank']<threshold
            state=f'{level}%观察区'+(' · 新达到门槛' if crossed else ' · 已达到门槛')
        else: state='未达到门槛'
        rows.append({'代码':code,'ERP':a.erp,'历史分位':r,'ERP变化':delta,'数据日期':date_label(a.name),'监控状态':state})
    return rows

def alert_page(years):
    st.subheader('自选股估值预警')
    st.caption('仅在本页面打开且连接正常时自动检查；不发送后台通知。分位不是上涨概率。')
    pool=favorites()
    if not pool: st.info('请先收藏股票。'); return
    threshold=st.radio('预警门槛',[80,90,95],index=1,horizontal=True,format_func=lambda n:f'{n}%',key='alert_threshold')
    auto=st.checkbox('自动检查（约每60分钟）',value=True,key='alert_auto')
    refresh=st.button('立即检查',key='alert_refresh')
    saved=monitor_data(pool,refresh,3600 if auto else float('inf')) if auto or refresh or not st.session_state.get('watch_result') or st.session_state['watch_result'][0]!=pool else st.session_state['watch_result']
    today=pd.Timestamp.now(tz='Asia/Shanghai').tz_localize(None).normalize()
    rows=alert_rows(saved[3],threshold,today)
    names,_=stock_names()
    for c in pool:
        if c not in saved[3]: rows.append({'代码':c,'监控状态':'查询失败'})
    table=pd.DataFrame(rows); table.insert(0,'名称',table['代码'].map(names).fillna(table['代码']))
    hits=table['监控状态'].str.contains('观察区')
    st.metric('达到门槛的股票',int(hits.sum()))
    st.caption('最近检查（北京时间）：'+pd.Timestamp(saved[4],unit='s',tz='UTC').tz_convert('Asia/Shanghai').strftime('%Y/%m/%d %H:%M:%S')+'；成功 '+str(len(saved[3]))+'/'+str(len(pool)))
    for _,row in table[hits].iterrows(): st.write(f"**{row['名称']}** · {row['历史分位']:.2f}% · {row['监控状态']}")
    st.dataframe(table,hide_index=True,column_config={k:st.column_config.NumberColumn(format='%.2f') for k in ['ERP','历史分位','ERP变化']})
    st.caption('ERP变化单位：百分点；相邻有效日期变化达到1.5个百分点时暂停估值提示。超过7天未更新或此前样本不足252个时不发估值提示。')
    code=st.selectbox('查看股票走势',pool,format_func=lambda c:f'{names.get(c,c)} ({c})',key='alert_detail')
    if code in saved[3]: show(saved[3][code],names.get(code,code),years)

def external_candidates(raw,names):
    import unicodedata
    raw=unicodedata.normalize('NFKC',raw)
    found={c for c in re.findall(r'(?<!\d)\d{6}(?!\d)',raw) if c in names}
    unknown=set(re.findall(r'(?<!\d)\d{6}(?!\d)',raw))-found
    reverse={}
    for c,n in names.items():
        n=str(n).strip()
        if len(n)>=2: reverse.setdefault(n,[]).append(c)
    for line in raw.splitlines():
        for token in re.split(r'[,，;；\t|\s]+',line.strip()):
            if token in reverse and len(reverse[token])==1: found.add(reverse[token][0])
    return sorted(found),sorted(unknown)

def external_file_text(file):
    from io import BytesIO
    raw=file.getvalue()
    if len(raw)>5_000_000: raise ValueError('单个文件不得超过5MB')
    if file.name.lower().endswith('.xlsx'):
        sheets=pd.read_excel(BytesIO(raw),sheet_name=None,header=None,dtype=str,nrows=5000)
        return '\n'.join('\n'.join('\t'.join(str(v) for v in row) for row in df.fillna('').itertuples(index=False,name=None)) for df in sheets.values())
    for enc in ('utf-8-sig','gb18030','utf-16'):
        try: return raw.decode(enc)
        except UnicodeError: pass
    raise ValueError('无法识别文件编码')

def external_ocr(file, update=lambda p,t:None):
    import shutil,subprocess
    from PIL import Image, ImageOps, ImageFilter
    from io import BytesIO
    if not shutil.which('tesseract'): raise ValueError('服务器未安装OCR组件，请使用文本导入。')
    raw=file.getvalue()
    if len(raw)>8_000_000: raise ValueError('截图不得超过8MB')
    update(5,'裁剪及增强截图')
    with Image.open(BytesIO(raw)) as im:
        if im.width*im.height>20_000_000: raise ValueError('截图尺寸过大')
        im=ImageOps.exif_transpose(im).convert('L')
        im=im.crop((0,0,int(im.width*.38),im.height))
        im=ImageOps.autocontrast(im,cutoff=1)
        if im.width<700: im=im.resize((im.width*2,im.height*2),Image.Resampling.LANCZOS)
        im=im.filter(ImageFilter.SHARPEN)
        buf=BytesIO(); im.save(buf,format='PNG')
    langs=subprocess.run(['tesseract','--list-langs'],capture_output=True,text=True,timeout=10).stdout.splitlines()
    lang='chi_sim+eng' if 'chi_sim' in langs else 'eng'
    def run(args):
        r=subprocess.run(['tesseract','stdin','stdout']+args,input=buf.getvalue(),capture_output=True,timeout=45)
        if r.returncode: raise ValueError('OCR执行失败，请尝试文本导入')
        return r.stdout.decode('utf-8')
    update(25,'识别左侧名称及代码')
    text=run(['-l',lang,'--psm','11'])
    update(65,'专门识别六位数字代码')
    digits=run(['-l','eng','--psm','11','-c','tessedit_char_whitelist=0123456789'])
    update(100,'截图识别完成')
    return text+'\n'+digits

# Index codes can collide with A-share codes; do not import them as stocks.
EXTERNAL_INDEX_CODES={'000852','000300','399673','000001','000016','000905','399001','399006','000985'}
def external_safe_candidates(raw,names):
    found,unknown=external_candidates(raw,names)
    blocked=set(found+unknown)&EXTERNAL_INDEX_CODES
    return [c for c in found if c not in blocked],sorted(set(unknown)|blocked)

def external_import_page():
    with st.expander('📥 外部自选导入'):
        source=st.selectbox('来源',['好人好股','同花顺','其他'],key='ext_source')
        method=st.radio('导入方式',['截图导入','文件导入','文本导入'],horizontal=True,key='ext_method')
        st.caption('仅导入名单，不查询行情；不连接第三方账号。原收藏及分组保留。')
        raw=''; uploads=[]
        if method=='截图导入':
            uploads=st.file_uploader('上传自选股截图（最多5张）',type=['png','jpg','jpeg'],accept_multiple_files=True,key='ext_images')
            st.caption('服务器需安装OCR组件；也可用iPhone实况文本复制股票代码到文本导入。')
        elif method=='文件导入':
            uploads=st.file_uploader('上传 CSV、TXT、XLSX（最多5个）',type=['csv','txt','xlsx'],accept_multiple_files=True,key='ext_files')
        else: raw=st.text_area('粘贴股票名称或六位代码（建议每行一只）',key='ext_text')
        if st.button('识别并预览',key='ext_preview'):
            st.session_state.pop('ext_result',None)
            try:
                if len(uploads)>5: raise ValueError('每次最多5个文件')
                progress=st.progress(0,text='准备识别名单（阶段进度）')
                if uploads:
                    parts=[]
                    for i,f in enumerate(uploads):
                        progress.progress(int(70*i/len(uploads)),text=f'正在读取 {i+1}/{len(uploads)}：{f.name}')
                        parts.append(external_ocr(f,lambda p,t:progress.progress(int(70*(i+p/100)/len(uploads)),text=f'第 {i+1}/{len(uploads)} 张：{t}')) if method=='截图导入' else external_file_text(f))
                        progress.progress(int(70*(i+1)/len(uploads)),text=f'已读取 {i+1}/{len(uploads)}')
                    raw='\n'.join(parts)
                progress.progress(75,text='加载股票名称库')
                names,_=stock_names()
                if not names: raise ValueError('股票名称库暂不可用，请稍后重试')
                progress.progress(90,text="匹配股票名称及代码、去重")
                found,unknown=typed_candidates(raw,names); names=typed_names(names)
                st.session_state['ext_result']=(source,method,raw,found,unknown,{c:names.get(c,c) for c in found})
                st.session_state.pop('ext_selected',None)
                progress.progress(100,text=f'识别完成：匹配 {len(found)} 只，等待确认')
            except Exception as e: st.warning('导入识别失败：'+str(e))
        result=st.session_state.get('ext_result')
        if result and result[:2]==(source,method):
            _,_,raw,found,unknown,names=result
            if method=='截图导入':
                edited=st.text_area('识别原文（可修改后重新匹配）',value=raw,key='ext_ocr_'+hashlib.sha256(raw.encode()).hexdigest()[:12])
                if st.button('重新匹配修改后的文字',key='ext_rematch'):
                    all_names,_=stock_names(); found,unknown=typed_candidates(edited,all_names); all_names=typed_names(all_names)
                    st.session_state['ext_result']=(source,method,edited,found,unknown,{c:all_names.get(c,c) for c in found})
                    st.session_state.pop('ext_selected',None); st.rerun()
                st.caption('指数与股票代码冲突时需确认名称；ETF及指数独立保存。')
            if unknown: st.warning('未匹配代码（未导入）：'+', '.join(unknown[:100]))
            if not found: st.info('未匹配股票，请检查原文或改用六位代码。'); return
            data=st.session_state['watch_data']
            st.dataframe(pd.DataFrame([{'代码':c,'名称':names[c],'状态':'已收藏' if c in data else '待导入'} for c in found]),hide_index=True)
            selected=st.multiselect('确认需要新增的股票',[c for c in found if c not in data],default=[c for c in found if c not in data],format_func=lambda c:f'{names[c]} ({c})',key='ext_selected')
            if st.button('💗 确认导入自选',key='ext_save',disabled=not selected):
                updated=data.copy()
                for c in selected: updated.setdefault(c,source)
                if len(updated)>100: st.warning('自选上限100只，请减少选择。'); return
                progress=st.progress(50,text='正在保存收藏（阶段进度）')
                save_watch(updated)
                progress.progress(100,text='收藏保存完成')
                st.session_state.pop('watch_result',None); st.session_state.pop('ext_result',None)
                st.session_state['ext_notice']=f'已新增 {len(updated)-len(data)} 只股票'; st.rerun()

def watch_quote_symbol(key):
    kind, _, code = key.rpartition(':')
    if not re.fullmatch(r'[0-9]{6}', code):
        return None
    if kind == 'idx':
        if code.startswith('399'):
            return 'sz'+code
        if code.startswith(('000','950')):
            return 'sh'+code
    elif kind == 'etf':
        if code.startswith('15'):
            return 'sz'+code
        if code.startswith(('51','56','58')):
            return 'sh'+code
    elif kind == '':
        return quote_symbol(code)
    return None


@st.cache_data(ttl=600,show_spinner=False)
def watch_security_names(keys):
    fallback=typed_names({**FALLBACK_NAMES,'601088':'中国神华','300085':'银之杰',
                          '300429':'强力新材','301489':'思泉新材','603773':'沃格光电'})
    names={key:fallback[key] for key in keys if key in fallback}
    by_symbol={}
    for key in keys:
        if key in names:
            continue
        symbol=watch_quote_symbol(key)
        if symbol:
            by_symbol.setdefault(symbol,[]).append(key)
    symbols=[symbol for symbol, matches in by_symbol.items() if len(matches)==1]
    for offset in range(0,len(symbols),80):
        batch=symbols[offset:offset+80]
        try:
            raw=direct_get('腾讯自选名称','https://qt.gtimg.cn/q='+','.join(batch),encoding='gbk')
        except Exception:
            continue
        candidates={}
        for symbol, body in re.findall(r'v_((?:sh|sz|bj)[0-9]{6})="([^"]*)"',raw):
            fields=body.split('~')
            if symbol not in batch or len(fields)<3 or fields[2]!=symbol[2:]:
                continue
            name=fields[1].strip()
            if name and not name.isdigit():
                candidates.setdefault(symbol,set()).add(name)
        for symbol, values in candidates.items():
            if len(values)==1:
                names[by_symbol[symbol][0]]=next(iter(values))
    return names


def watch_export(table, category, group, order, as_of):
    # A full Streamlit rerun rebuilds this frame from the currently visible view.
    # The widget key prevents a click intended for an old view from being reused.
    scope=(category,group,order,as_of)
    digest=hashlib.sha256(table.to_json(orient='split',date_format='iso',double_precision=15).encode()).hexdigest()
    fingerprint=(scope,digest)
    state=st.session_state.get('watch_export_view')
    if not state or state['fingerprint']!=fingerprint:
        state={'fingerprint':fingerprint,'id':uuid.uuid4().hex}
        st.session_state['watch_export_view']=state
    request_id=state['id']
    format_requested=export_format(request_id)
    if format_requested is None or st.session_state.get('watch_export_view')!=state:
        return
    data=table.copy()
    data.insert(0,'证券类型',category)
    data.insert(1,'请求编号',request_id)
    data.insert(2,'查询时间',as_of if as_of!='尚未查询' else None)
    if '日期' not in data:
        data['日期']=None
    export_file(data,'watchlist',request_id,format_requested,
                tuple(c for c in ('ERP','历史ERP','历史分位') if c in data))


def watch_page(years):
    if st.session_state.get("ext_notice"): st.success(st.session_state.pop("ext_notice"))
    external_import_page()
    data=st.session_state['watch_data']
    pools={'股票':favorites(),'ETF':[c for c in data if c.startswith('etf:')],'指数':[c for c in data if c.startswith('idx:')]}
    category=st.radio('收藏分类',list(pools),horizontal=True,key='watch_category',format_func=lambda c:f'{c} ({len(pools[c])})')
    if not pools[category]:
        st.session_state.pop('watch_export_view',None)
    if category!='股票':
        pool=pools[category]
        st.caption(f'已收藏 {len(pool)} 个{category} · '+('☁️ 云端账号保存' if 'cloud_auth' in st.session_state else '游客临时收藏'))
        if not pool:
            st.info(f'暂无{category}收藏，可通过上方导入添加。'); return
        names=watch_security_names(tuple(sorted(pool)))
        with st.expander('分组筛选'):
            group=st.selectbox('查看分组',['全部分组']+sorted(set(data[c] for c in pool)),key='typed_group_'+category)
        visible=[c for c in pool if group=='全部分组' or data[c]==group]
        if not visible:
            st.session_state.pop('watch_export_view',None)
            st.info('此分组暂无品种'); return
        listed=pd.DataFrame({'名称':[names.get(c,'名称暂未获取') for c in visible],
                             '分组':[data[c] for c in visible],
                             '代码':[c.split(':')[1] for c in visible]})
        st.dataframe(listed,hide_index=True)
        with st.expander('导出自选数据'): watch_export(listed,category,group,'收藏顺序','尚未查询')
        selected=st.selectbox('选择'+category,['']+visible,format_func=lambda c:f'{names.get(c,"名称暂未获取")} ({c.split(":")[1]})' if c else '请选择',key='typed_watch_'+category)
        if selected:
            with st.expander('管理收藏分组'):
                new_group=st.text_input('移动至分组',value=data[selected],max_chars=40,key='group_'+selected)
                if st.button('保存分组',key='save_group_'+selected):
                    updated=data.copy(); updated[selected]=new_group.strip() or '默认分组'; save_watch(updated); st.rerun()
            security_panel(selected,years,display_name=names.get(selected,"名称暂未获取"))
        return
    pool=favorites()
    if 'cloud_auth' in st.session_state: st.caption(f'已收藏 {len(pool)} 只股票 · ☁️ 云端账号保存')
    else: st.caption(f'已收藏 {len(pool)} 只股票 · 游客临时收藏，登录后使用云端收藏')
    data=st.session_state['watch_data']
    if not pool:
        st.info('暂无自选股，请从个股或批量查询添加。'); return
    refresh=st.button('更新全部自选行情',key='watch_fetch_all')
    saved=st.session_state.get('watch_result')
    if refresh: saved=monitor_data(pool,True)
    if saved is None or saved[0]!=pool:
        saved=(pool,'尚未查询',pd.DataFrame({'代码':pool,'状态':'待查询'}),{},0)
    names=watch_security_names(tuple(sorted(pool)))
    if st.checkbox('加载完整股票名称库',key='watch_load_names'):
        directory,_=stock_names()
        names={**names,**{code:name for code,name in directory.items() if name and not name.isdigit()}}
    table=saved[2].copy(); histories=saved[3]
    table.insert(0,'名称',table['代码'].map(names).fillna('名称暂未获取'))
    table['分组']=table['代码'].map(data)
    with st.expander('分组与排序'):
        group=st.selectbox('查看分组',['全部分组']+sorted(set(data[c] for c in pool)),key='watch_group')
        order=st.selectbox('自选排序',['收藏顺序','ERP','历史分位','ERP日变化','分位日变化'],key='watch_order')
    if order in table: table=table.sort_values(order,ascending=False,na_position='last')
    else: table=table.set_index('代码').reindex(pool).reset_index()
    if group!='全部分组': table=table[table['分组']==group]
    table=table.reset_index(drop=True)
    if table.empty:
        st.session_state.pop('watch_export_view',None)
        st.info('此分组暂无股票'); return
    display=table[[c for c in ['名称','ERP','历史分位','ERP日变化','分位日变化','分组','代码','日期','状态'] if c in table]].copy()
    for col in ['ERP','历史ERP','历史分位']:
        if col in display: display[col]=display[col].map(lambda v:f'{v:.2f}%' if pd.notna(v) else '—')
    for col in ['ERP日变化','分位日变化']:
        if col in display: display[col]=display[col].map(lambda v:f'{v:+.2f}' if pd.notna(v) else '—')
    st.caption('日变化单位：百分点；与上一有效ERP日期比较。')
    st.caption(f'本次查询日期：{saved[1]}｜成功 {len(histories)}/{len(pool)}')
    event=st.dataframe(display,hide_index=True,on_select='rerun',selection_mode='single-row',key='watch_table_'+order+'_'+group+'_'+','.join(pool))
    with st.expander('导出自选数据'): watch_export(table,category,group,order,saved[1])
    fallback=st.selectbox('选择自选股票',table['代码'].tolist(),format_func=lambda c:f'{names[c]} {c}' if c in names else c,key='watch_detail')
    selected=event.selection.rows
    code=table.iloc[selected[0]]['代码'] if selected and selected[0]<len(table) else fallback
    new_group=st.text_input('移动至分组（可输入新分组）',value=data.get(code,'默认分组'),max_chars=40,key='group_'+code)
    if st.button('保存分组',key='save_group_'+code):
        updated=data.copy(); updated[code]=new_group.strip() or '默认分组'; save_watch(updated); st.rerun()
    favorite_button(code,'watch_remove')
    if code in histories: show(histories[code],names.get(code,code),years)
    else:
        if st.button('查询当前股票',key='watch_fetch_'+code):
            try: st.session_state['watch_single_'+code]=with_progress(lambda:stock(code))
            except Exception as e: st.warning(str(e))
        single=st.session_state.get('watch_single_'+code)
        if single is not None: show(single,names.get(code,code),years)

def compare_page(years):
    st.subheader('多股票估值对比')
    chosen=st.multiselect('从自选股导入',favorites(),max_selections=10,key='compare_favorites')
    entered=st.text_area('或输入六位股票代码（合计最多10只）',key='compare_codes')
    pool=list(dict.fromkeys(chosen+codes(entered)))
    if len(pool)>10: st.warning('最多对比10只股票'); return
    if st.button('开始对比',key='compare_run') and pool:
        progress=st.progress(0,text="正在获取共享国债数据")
        shared=bond(); histories={}; errors={}
        progress.progress(0,text=f"正在核验 0/{len(pool)} 只股票")
        def fetch(c):
            try: return c,stock(c,'qfq',_shared_bond=shared),None
            except Exception as e: return c,None,str(e)[:150]
        with ThreadPoolExecutor(max_workers=min(5,len(pool))) as ex:
            for i,f in enumerate(as_completed([ex.submit(fetch,c) for c in pool]),1):
                c,x,e=f.result()
                if x is not None: histories[c]=x
                else: errors[c]=e
                progress.progress(i/len(pool),text=f'已完成 {i}/{len(pool)}（{i/len(pool):.0%}）：{c}')
        st.session_state['compare_result']=(pool,histories,errors)
    saved=st.session_state.get('compare_result')
    if not saved or saved[0]!=pool: return
    histories=saved[1]
    for c,e in saved[2].items(): st.warning(f'{c}：{e}')
    if not histories: return
    names,_=stock_names()
    labels={c:f'{names.get(c,c)} ({c})' for c in histories}
    common=pd.concat([x.erp.rename(c) for c,x in histories.items()],axis=1).dropna()
    rows=[]
    for c,x in histories.items():
        a=x.dropna(subset=['erp']).iloc[-1]
        rows.append({'股票':labels[c],'ERP日期':date_label(a.name),'ERP (%)':a.erp,'历史分位 (%)':a['rank'] if a.get('prior_count',0)>=252 else np.nan,'最新价格日期':date_label(x.close.last_valid_index())})
    st.caption('各股票最近有效ERP（日期可能不同，不作排名）')
    st.dataframe(pd.DataFrame(rows),hide_index=True)
    if common.empty: st.warning('没有共同有效ERP日期，仅展示独立结果和走势，不进行同日排名。')
    bounds=common.index if not common.empty else pd.concat([x.erp.dropna() for x in histories.values()]).index
    end=bounds.max()
    period=st.selectbox('对比周期',['近1年','近3年','近5年','近10年','全部','自定义'],index=1,key='compare_period')
    n={'近1年':1,'近3年':3,'近5年':5,'近10年':10}.get(period)
    start=max(bounds.min(),end-pd.DateOffset(years=n)) if n else bounds.min()
    if period=='自定义':
        dates=st.date_input('对比日期范围',value=(start.date(),end.date()),min_value=bounds.min().date(),max_value=end.date(),format='YYYY/MM/DD',key='compare_dates')
        if len(dates)!=2: return
        start,chart_end=map(pd.Timestamp,dates)
    else: chart_end=end
    if not common.empty:
        rows=[]
        for c,x in histories.items():
            a=x.loc[end]; rows.append({'股票':labels[c],'ERP (%)':a.erp,'历史分位 (%)':a['rank'] if a.get('prior_count',0)>=252 else np.nan,'此前样本':a.get('prior_count',0)})
        table=pd.DataFrame(rows)
        order=st.selectbox('排名依据',['ERP (%)','历史分位 (%)'],key='compare_order')
        st.caption('共同估值日期：'+date_label(end)+'；不足252个此前样本不参与正式分位排名。')
        st.dataframe(table.sort_values(order,ascending=False,na_position='last'),hide_index=True,column_config={'ERP (%)':st.column_config.NumberColumn(format='%.2f'),'历史分位 (%)':st.column_config.NumberColumn(format='%.2f')})
    metric=st.radio('对比指标',['ERP走势','历史分位走势','股价相对涨跌幅'],horizontal=True,key='compare_metric')
    f=go.Figure(); series={}
    if metric=='股价相对涨跌幅':
        prices=pd.concat([x.close.rename(c) for c,x in histories.items()],axis=1).loc[start:chart_end].dropna()
        if prices.empty: st.warning('所选区间没有共同股价日期'); return
        prices=prices.loc[(prices>0).all(axis=1)]
        if prices.empty: st.warning('没有有效共同价格'); return
        series={c:(prices[c]/prices[c].iloc[0]-1)*100 for c in prices}
        st.caption('前复权价格；共同起点 '+date_label(prices.index[0])+'（0%）；不代表含股息总回报。拖动或缩放不改变基准，请使用对比周期重新计算。')
        f.add_hline(y=0,line_dash='dash',line_color='#888888')
    else:
        for c,x in histories.items():
            s=x.erp if metric=='ERP走势' else x['rank'].where(x['prior_count']>=252)
            series[c]=s.loc[start:chart_end]
    import hashlib
    for c in pool:
        if c not in series: continue
        values=series[c]
        hue=int(hashlib.sha256(c.encode()).hexdigest()[:8],16)%360
        f.add_trace(go.Scatter(x=values.index,y=values,name=labels[c],connectgaps=False,line=dict(color=f'hsl({hue},65%,42%)',width=2),hovertemplate='%{y:.2f}%<extra></extra>'))
    if metric=='ERP走势':
        for c,values in series.items():
            jumps=values.dropna().diff().abs()
            hits=jumps[jumps>=1.5]
            if not hits.empty:
                st.warning(f'{labels[c]}：区间内 {len(hits)} 次相邻有效ERP变化达到1.5个百分点，最近一次 {date_label(hits.index[-1])}。可能为财报或数据变化，需核验。')
    st.caption('价格来源：'+'；'.join(f"{labels[c]}：{x.attrs.get('price_source','未知')}" for c,x in histories.items()))
    if metric=='历史分位走势':
        f.add_hrect(y0=80,y1=100,fillcolor='#a33d50',opacity=.10,line_width=0,layer='below')
        f.add_hrect(y0=0,y1=20,fillcolor='#739acb',opacity=.12,line_width=0,layer='below')
        f.update_yaxes(range=[0,100]); st.caption('80–100与0–20分位为辅助观察带，并非原有标准差信号。')
    f.update_layout(template='plotly_white',height=560,dragmode='pan',hovermode='x unified',font=dict(size=16),legend=dict(orientation='h',y=1.02,yanchor='bottom',x=0,font=dict(size=12)),margin=dict(l=10,r=10,t=90,b=35))
    f.update_yaxes(fixedrange=True,title_text=metric+' (%)')
    time_axis(f)
    f.update_xaxes(range=[start,chart_end] if start<chart_end else None)
    f.update_traces(xhoverformat='%Y/%-m/%-d')
    st.plotly_chart(f,use_container_width=True,key=f'compare_chart_{metric}_{start}_{chart_end}',config={'scrollZoom':False,'displaylogo':False,'displayModeBar':True,'modeBarButtonsToRemove':['zoom2d','pan2d','select2d','lasso2d','autoScale2d','toImage']})
    export=pd.concat([s.rename(labels[c]) for c,s in series.items()],axis=1)
    export.index=export.index.map(date_label)
    export_buttons(export,'comparison',True,percent_points=list(export.columns))
    if st.button('收藏全部成功股票',key='compare_save'):
        change_favorites(add=list(histories)); st.rerun()


def red_divider():
    st.markdown('<hr aria-hidden="true" style="border:0;height:3px;background:#E05260;margin:0.25rem 0;opacity:1;border-radius:2px;">', unsafe_allow_html=True)

account_panel()
init_watch()
red_divider()
st.markdown('### 股债性价比 ✨ V7.1.35')
# Match this fingerprint against app.py from the release commit independently.
source_fingerprint = hashlib.sha256(Path(__file__).read_bytes()).hexdigest()
st.caption(f'部署源码指纹（SHA-256）· {source_fingerprint}')

def event_samples(x, mask, horizon, cost=0., independent=True):
    """Signal at t close, enter t+1 close, exit t+1+horizon close."""
    rows=[]; last_exit=-1; close=x.close.to_numpy(dtype=float)
    for i in np.flatnonzero(mask.fillna(False).to_numpy(dtype=bool)):
        entry=i+1; end=entry+horizon
        if end>=len(x) or (independent and entry<=last_exit): continue
        path=close[entry:end+1]
        if not np.isfinite(path).all() or (path<=0).any(): continue
        nav=path/path[0]; net=nav[-1]*(1-cost)/(1+cost)-1
        dd=(nav/np.maximum.accumulate(nav)-1).min()
        rows.append({'信号日期':x.index[i],'入场日期':x.index[entry],'退出日期':x.index[end],'持有价格记录数':horizon,'ERP':x.erp.iloc[i],'历史分位':x['bt_rank'].iloc[i],'收益率':net,'持有期最大回撤':dd})
        last_exit=end
    return pd.DataFrame(rows,columns=['信号日期','入场日期','退出日期','持有价格记录数','ERP','历史分位','收益率','持有期最大回撤'])

def event_stats(r):
    a=r['收益率']; d=r['持有期最大回撤']
    return {'样本数':len(r),'平均收益率':a.mean(),'中位收益率':a.median(),'胜率':(a>0).mean() if len(a) else np.nan,'最差持有期回撤':d.min()}

def research_page(years):
    st.subheader('ERP历史回测')
    st.warning('研究性回测：尚无完整历史时点PE版本、披露修订、当时可用复权因子及交易日历；固定序列复算通过不代表已消除未来信息风险。')
    target=st.radio('回测对象',['大盘','个股'],horizontal=True,key='bt_target')
    code=''
    if target=='个股':
        source=st.radio('股票选择方式',['从我的自选选择','搜索股票'],horizontal=True,key='bt_source')
        names,count=stock_names()
        label=lambda c: f'{names.get(c,c)} ({c})' if c in names else c
        if source=='从我的自选选择':
            pool=favorites()
            if not pool:
                st.info('暂无自选股票，请切换到搜索股票，选择后即可收藏。')
                return
            code=st.selectbox('选择自选股票',pool,format_func=label,key='bt_watch_pick')
        else:
            query=st.text_input('搜索股票名称或六位代码',key='bt_search').strip()
            if not query: return
            try: names={**names,**suggest_names(query)}
            except Exception: pass
            q=''.join(query.split()).casefold()
            matches=[c for c,n in names.items() if q in c or q in ''.join(n.split()).casefold()]
            if re.fullmatch(r'\d{6}',query):
                matches=[query]+[c for c in matches if c!=query]
            if not matches:
                st.info('未找到股票，可尝试输入完整六位代码。')
                return
            if len(matches)>50: st.caption('仅显示前50项，请缩小搜索范围。')
            code=st.selectbox('搜索结果',matches[:50],format_func=label,key='bt_search_pick')
            if code not in names: st.caption('名称库未收录该代码，请确认代码有效。')
        st.caption('当前回测股票：'+label(code))
        favorite_button(code,'bt_favorite_'+code)

        with st.expander('聚宽历史财报核验'):
            st.caption('查指定日期收盘后可见的单季利润表。核验结果独立显示。')
            configured = all(os.environ.get(key) for key in ('JQDATA_USERNAME','JQDATA_PASSWORD'))
            if not configured:
                st.info('聚宽账号尚未配置。')
            else:
                today=pd.Timestamp.now(tz='Asia/Shanghai').date()
                as_of=st.date_input('核验日期',value=today-timedelta(days=1),max_value=today-timedelta(days=1))
                if st.button('查询该日可见财报',key='bt_jq_income'):
                    try:
                        st.dataframe(backups.joinquant_income_at(code,as_of),hide_index=True)
                    except Exception:
                        st.warning('聚宽历史财报未通过取数或日期核验。')

    preset=st.radio('回测模式',['常规观察','低估观察','极端低估观察'],horizontal=True,key='bt_simple_mode')
    default_threshold={'常规观察':70,'低估观察':80,'极端低估观察':95}[preset]
    st.caption(f'模拟过去股债性价比较高时买入后的表现（历史分位 ≥ {default_threshold}%）。')
    condition='历史分位达到上限'; threshold=default_threshold; cost=.001; independent=True
    with st.expander('高级设置（可选）'):
        custom=st.checkbox('启用自定义参数',key='bt_custom_enabled')
        if custom:
            condition=st.selectbox('信号条件',['历史分位达到上限','历史分位低于下限','ERP ≥ 均值+1σ','ERP ≥ 均值+2σ','ERP ≤ 均值-1σ','ERP ≤ 均值-2σ'],key='bt_custom_condition')
            threshold=st.slider('历史分位阈值（%）',0,100,default_threshold if condition=='历史分位达到上限' else 20,key='bt_custom_threshold_'+condition+'_'+preset) if condition.startswith('历史') else None
            cost=st.number_input('单边交易成本（%）',0.,2.,.1,key='bt_cost')/100
            independent=st.checkbox('排除持有期重叠信号（各周期独立）',value=True,key='bt_independent')
        else:
            st.caption('默认单边交易成本0.1%，排除重叠持有期信号。')
    st.caption('当前条件：'+condition+(f' {threshold}%' if threshold is not None else ''))
    key=(target,code)
    if st.button('开始回测',key='bt_run',type='primary',use_container_width=True):
        x=with_progress(market if target=='大盘' else lambda:stock(code,'qfq'))
        st.session_state['bt_data']=(key,x)
    saved=st.session_state.get('bt_data')
    if not saved or saved[0]!=key: return
    storage_note(saved[1])
    x=saved[1].copy().sort_index(); x=x[~x.index.duplicated(keep='last')]
    x['bt_rank']=rank(x.erp,252)
    x=bands(x,252)
    valid=x.bt_rank.notna() & x.erp.notna()
    if years: valid &= x.index>=x.index.max()-pd.DateOffset(years=years)
    if condition=='历史分位达到上限': mask=x.bt_rank>=threshold
    elif condition=='历史分位低于下限': mask=x.bt_rank<=threshold
    else:
        z=2 if '2σ' in condition else 1
        mask=x.z>=z if '≥' in condition else x.z<=-z
    mask &= valid
    coverage=x.erp.notna().mean()*100 if len(x) else 0
    st.warning('探索性回测：未核验点时PE、披露修订、复权因子及完整交易日历，不得视为无未来信息偏差的验证。')
    if target=='大盘': st.caption('估值对象：中证全指000985；收益衡量对象：上证综指000001，两者不同。')
    if coverage<90: st.warning('估值历史存在缺口，结果可能受影响。')
    with st.expander('数据质量与回测规则'):
        st.caption('估值来源：'+str(x.attrs.get('valuation_source','中证全指'))+'；价格来源：'+str(x.attrs.get('price_source','上证指数')))
        st.caption('信号日收盘后观察，下一有效价格记录收盘入场；持有20/60/120/250个价格记录后收盘退出（未核验完整交易日历）。收益扣除双边成本；回撤按价格路径计算，不含成本。')
        st.warning('历史PE数据未核验财报实际披露时点或历史修订；前复权及跨源一致性尚未独立核验。结果仅为探索性历史研究，不是无未来信息偏差的实盘验证。')
        coverage=x.erp.notna().mean()*100 if len(x) else 0
        st.caption(f'全历史ERP覆盖率：{coverage:.2f}%（按价格记录）；正式有效信号候选日：{int(mask.sum())}；有效分位日：{int(valid.sum())}。')
        if coverage<90: st.warning('估值历史存在缺口，可能影响样本代表性。')
    st.caption('有效ERP历史：'+date_label(x.erp.first_valid_index())+' 至 '+date_label(x.erp.last_valid_index()))
    if not valid.any(): st.info('历史样本不足，无法形成回测信号。'); return
    btbar=st.progress(0,text='开始历史回测'); results={}
    for i,h in enumerate((20,60,120,250),1):
        results[h]=event_samples(x,mask,h,cost,independent)
        btbar.progress(i/4,text=f'回测完成 {i}/4：{h}个价格记录')
    table=pd.DataFrame([{'持有价格记录数':h,**event_stats(r)} for h,r in results.items()])
    fmt={c:'{:.2%}' for c in ['平均收益率','中位收益率','胜率','最差持有期回撤']}
    st.subheader('过去买入后的表现')
    st.caption(f'全历史ERP数据覆盖率：{coverage:.2f}%（以现有价格记录为分母，不代表完整交易日历）。')
    labels={20:'约1个月',60:'约3个月',120:'约半年',250:'约1年'}
    def pct(v): return f'{v:+.2%}' if pd.notna(v) else '暂无'
    for row in table.to_dict('records'):
        h=row['持有价格记录数']; n=row['样本数']; win=row['胜率']
        quality='样本不足' if n<10 else ('覆盖不足' if coverage<90 else '可供探索')
        with st.container(border=True):
            st.markdown(f"**{labels[h]}（{h}个价格记录）**")
            c1,c2=st.columns(2)
            c1.metric('平均收益',pct(row['平均收益率']))
            c2.metric('历史盈利比例',f'{win:.2%}' if pd.notna(win) and n>=10 else '样本不足（见明细）')
            st.caption(f'完整样本：{n}次｜{quality}')
            if n:
                st.caption('最差持有期回撤：'+pct(row['最差持有期回撤']))
    st.subheader('一句话看懂结果')
    usable=table[table['样本数']>=10]
    if usable.empty:
        st.info('没有达到10个完整样本的周期，暂不比较历史表现。')
    else:
        best=usable.loc[usable['平均收益率'].idxmax()]; winbest=usable.loc[usable['胜率'].idxmax()]
        st.write(f"本次历史样本中，{labels[best['持有价格记录数']]}的平均收益最高（{pct(best['平均收益率'])}，{int(best['样本数'])}次）；{labels[winbest['持有价格记录数']]}的盈利比例最高（{winbest['胜率']:.2%}，{int(winbest['样本数'])}次）。不同周期样本可能不同，不能据此确定最佳持有时间。")
        if coverage<90 or (table['样本数']<10).any():
            st.warning('参考程度：较低。历史覆盖不足或部分周期样本过少，结果容易受个别交易影响。')
        else:
            st.info('参考程度：一般（仅按覆盖率和样本数量初筛）。数据来源尚未独立核验，不代表策略可靠。')
        for col,title in [('平均收益率','历史平均收益'),('胜率','历史盈利比例')]:
            vals=table[col]*100
            fig=go.Figure(go.Bar(x=[labels[h] for h in table['持有价格记录数']],y=vals,marker_color=['#6489b5' if v<0 else '#b94b50' for v in vals],text=[f'{v:.2f}%' if pd.notna(v) else '' for v in vals],textposition='auto',hovertemplate='%{x}：%{y:.2f}%<extra></extra>'))
            fig.update_layout(template='plotly_white',height=280,title=title,margin=dict(l=10,r=10,t=45,b=30),yaxis=dict(ticksuffix='%',range=[0,100] if col=='胜率' else None),showlegend=False)
            st.plotly_chart(fig,use_container_width=True,key='bt_summary_'+col,config={'displaylogo':False,'displayModeBar':False})
    with st.expander('完整收益与风险统计'):
        st.dataframe(table.style.format(fmt,na_rep='—'),hide_index=True)
    if (table['样本数']<10).any(): st.warning('部分周期不足10个完整样本，统计稳定性较弱。')
    with st.expander('详细分析、走势图及导出'):
        h=st.selectbox('图表及估值区间对比周期',[20,60,120,250],index=2)
        r=results[h]; view=x.loc[valid.index[valid][0]:] if valid.any() else x.iloc[:0]
        f=go.Figure(go.Scatter(x=view.index,y=view.close,name='价格'))
        if len(r): f.add_scatter(x=r['信号日期'],y=x.close.reindex(r['信号日期']).to_numpy(),mode='markers',name='有效信号',marker=dict(color='#b94b50',size=7))
        f.update_layout(template='plotly_white',height=460,dragmode='pan',legend=dict(orientation='h',y=1.12)); time_axis(f); f.update_yaxes(fixedrange=True)
        st.plotly_chart(f,use_container_width=True,config={'displaylogo':False,'scrollZoom':False})
        bins=[]
        for lo in range(0,100,20):
            m=valid & (x.bt_rank>=lo) & ((x.bt_rank<lo+20) if lo<80 else (x.bt_rank<=100))
            rr=event_samples(x,m,h,cost,independent); bins.append({'分位区间':f'{lo}–{lo+20}%',**event_stats(rr)})
        bt=pd.DataFrame(bins); st.subheader('不同估值区间的未来收益')
        st.dataframe(bt.style.format(fmt,na_rep='—'),hide_index=True)
        fig=go.Figure(go.Bar(x=bt['分位区间'],y=bt['平均收益率']*100,marker_color=['#6489b5' if v<0 else '#b94b50' for v in bt['平均收益率']]))
        fig.update_layout(template='plotly_white',height=320,yaxis_title='平均收益率（%）'); st.plotly_chart(fig,use_container_width=True,config={'displaylogo':False})
        st.caption('各分位区间独立抽样，跨区间持有期可能重叠；不是组合净值回测。')
        detail=pd.concat(results.values(),ignore_index=True)
        for c in ['信号日期','入场日期','退出日期']: detail[c]=detail[c].map(date_label)
        export_buttons(detail,'event_backtest',ratios=('收益率','持有期最大回撤'))
    with st.expander('原版大盘动态仓位回测'):
        if target=='大盘':
            old=band_backtest(x,cost)
            if years: old=old.loc[old.index>=x.index.max()-pd.DateOffset(years=years)]
            if len(old)>=30:
                st.dataframe(pd.DataFrame({'策略':metrics(old.strategy),'指数持有':metrics(old.benchmark)}).style.format('{:.2%}'))
                st.line_chart((1+old[['strategy','benchmark']]).cumprod().rename(columns={'strategy':'策略','benchmark':'指数持有'}))
                export_buttons(old,'backtest',True,percent_points=(),ratios=('strategy','benchmark','position','turnover'))
        else: st.caption('原版动态仓位回测仅适用于大盘。')

@st.cache_data(ttl=900,show_spinner=False)
def market_snapshot():
    errors=[]
    try: return direct_snapshot()
    except Exception as e: errors.append(str(e)[:100])
    for label,apis in [('东方财富',['stock_zh_a_spot_em']),('腾讯',['stock_zh_a_spot_tx']),('新浪',['stock_zh_a_spot_sina','stock_zh_a_spot'])]:
        try:
            raw=call_api(apis)
            c=next(k for k in ['代码','股票代码','code','symbol'] if k in raw)
            n=next(k for k in ['名称','股票名称','name'] if k in raw)
            pe=next(k for k in ['市盈率-动态','市盈率(TTM)','市盈率（TTM）','PE(TTM)','市盈率-TTM','市盈率TTM','市盈率'] if k in raw)
            x=raw[[c,n,pe]].copy(); x.columns=['代码','名称','市盈率-动态']
            x['代码']=x['代码'].astype(str).str.replace(r'^(sh|sz|bj)','',regex=True,case=False).str.zfill(6)
            x=x[x['代码'].str.fullmatch(r'\d{6}')].drop_duplicates('代码')
            x['市盈率-动态']=pd.to_numeric(x['市盈率-动态'],errors='coerce')
            if not x['市盈率-动态'].gt(0).any(): raise ValueError('无有效市盈率')
            return x,pd.Timestamp.now(tz='Asia/Shanghai').strftime('%Y/%m/%d %H:%M:%S'),label+' '+pe+' 初筛'
        except Exception as e: errors.append(label+': '+str(e)[:100])
    raise RuntimeError('；'.join(errors))

def screen_candidates(raw, rate, minimum, exclude_st, limit):
    x=raw.copy(); x=x[np.isfinite(x['市盈率-动态']) & (x['市盈率-动态']>0)].copy()
    if exclude_st: x=x[~x['名称'].astype(str).str.contains('ST|退',case=False,regex=True)]
    x['初筛ERP']=100/x['市盈率-动态']-rate
    return x[x['初筛ERP']>=minimum].sort_values('初筛ERP',ascending=False).head(limit)

def screen_page(years):
    st.subheader('全市场ERP选股器')
    st.caption('第一步使用行情源提供的市盈率快速初筛（口径见来源）；第二步查询候选股票真实历史PE-TTM及同日国债收益率。初筛可能遗漏符合正式条件的股票。')
    minimum=st.number_input('最低ERP（%）',value=3.,step=.5,key='screen_min')
    percentile=st.slider('最低历史分位（%）',0,100,80,5,key='screen_pct')
    with st.expander('高级设置'):
        limit=st.selectbox('最多核验候选数量',[10,20,30],index=1,key='screen_limit')
        exclude=st.checkbox('排除ST及退市标记股票',value=True,key='screen_st')
    fallback=st.checkbox('行情接口失败时，允许按股票名单抽样核验（非全市场筛选）',value=True,key='screen_fallback')
    if st.button('开始全市场筛选',key='screen_run'):
        st.session_state.pop('screen_result',None)
        with st.spinner('获取全市场行情及国债数据'):
            shared=bond(); st.caption('国债来源：'+shared.attrs.get('bond_source','未知')); valid=shared.dropna(subset=['bond']).sort_values('date'); valid=valid[valid.bond.between(-5,20)]
            if valid.empty: raise ValueError('无有效国债收益率')
            b=valid.iloc[-1]
            try:
                raw,stamp,source=market_snapshot()
                if raw.empty or not raw['市盈率-动态'].gt(0).any(): raise ValueError('无有效动态市盈率')
                candidates=screen_candidates(raw,float(b.bond),minimum,exclude,limit)
            except Exception as e:
                if not fallback:
                    st.error('全市场行情不可用，请稍后重试或开启抽样核验。'); return
                names,count=stock_names()
                raw=pd.DataFrame(list(names.items()),columns=['代码','名称'])
                if exclude: raw=raw[~raw['名称'].astype(str).str.contains('ST|退',case=False,regex=True)]
                raw=raw.sort_values('代码')
                if raw.empty: st.error('备用股票名单不可用'); return
                # Rotate the deterministic sample daily; no fabricated PE or ERP.
                offset=pd.Timestamp.now(tz='Asia/Shanghai').date().toordinal()*limit%len(raw)
                candidates=pd.concat([raw.iloc[offset:],raw.iloc[:offset]]).head(limit).copy()
                candidates['初筛ERP']=np.nan
                stamp=pd.Timestamp.now(tz='Asia/Shanghai').strftime('%Y/%m/%d %H:%M:%S')
                source='备用名单抽样（未进行全市场ERP初筛）'
                st.warning('全市场估值接口均不可用，改为名单抽样历史核验。结果不代表全市场。')
        histories={}; rows=[]; progress=st.progress(0)
        def fetch(c):
            try:
                x=stock(c,_shared_bond=shared); a=x.dropna(subset=['erp']).iloc[-1]
                return c,x,{'代码':c,'ERP':a.erp,'历史分位':a['rank'] if a.get('prior_count',0)>=252 else np.nan,'日期':date_label(a.name),'状态':quality_status(x),'估值来源':x.attrs.get('valuation_source','')}
            except Exception as e: return c,None,{'代码':c,'状态':str(e)[:150]}
        pool=candidates['代码'].tolist()
        with ThreadPoolExecutor(max_workers=3) as ex:
            for i,f in enumerate(as_completed([ex.submit(fetch,c) for c in pool]),1):
                c,x,row=f.result(); rows.append(row)
                if x is not None: histories[c]=x
                progress.progress(i/len(pool),text=f'历史核验 {i}/{len(pool)}（{i/len(pool):.0%}）：{c}')
        st.session_state['screen_result']=(raw.shape[0],stamp,date_label(b.date),float(b.bond),candidates,pd.DataFrame(rows),histories,minimum,limit,exclude,source)
    saved=st.session_state.get('screen_result')
    if not saved: return
    total,stamp,bd,rate,candidates,table,histories,oldmin,oldlimit,oldexclude,source=saved
    if (minimum,limit,exclude)!=(oldmin,oldlimit,oldexclude): st.info('初筛条件已修改，请重新筛选。'); return
    st.caption('筛选方式：'+source)
    st.caption('备用行情市盈率口径可能不同，仅用于初筛；正式核验使用历史PE-TTM。')
    if source.startswith('备用'): st.warning('仅为名单抽样结果，未覆盖全市场，也未按当前ERP预排序。')
    st.caption(f'名单或行情返回 {total} 只｜候选 {len(candidates)} 只｜历史核验成功 {len(histories)} 只｜获取时间 {stamp}｜初筛国债 {rate:.2f}%（{bd}）')
    if total<4000 and not source.startswith('备用'): st.warning('行情返回数量较少，不能视为完整全市场覆盖。')
    if table.empty: st.info('没有可核验的候选股票。'); return
    table=table.merge(candidates[['代码','名称','初筛ERP']],on='代码',how='left')
    with st.expander('初筛候选及核验状态'): st.dataframe(table,hide_index=True)
    if not histories: st.warning('历史核验全部失败，请稍后重试。'); return
    today=pd.Timestamp.now(tz='Asia/Shanghai').tz_localize(None).normalize()
    dates=pd.to_datetime(table['日期'],errors='coerce')
    result=table[(table['状态'].isin(['未独立核验'])) & (table['ERP']>=minimum) & (table['历史分位']>=percentile) & ((today-dates).dt.days.between(0,7))].copy()
    st.caption('正式结果排除历史样本不足252、估值日期超过7天及核验失败的股票；各股日期可能不同。')
    if result.empty: st.info('本批候选没有满足正式条件的股票。'); return
    order=st.selectbox('排序',['历史分位','ERP'],key='screen_order'); result=result.sort_values(order,ascending=False)
    st.dataframe(result[['名称','ERP','历史分位','代码','日期']],hide_index=True,column_config={k:st.column_config.NumberColumn(format='%.2f%%') for k in ['ERP','历史分位']})
    export_buttons(result,'screen')
    if st.button('收藏全部筛选结果',key='screen_all'): change_favorites(add=result['代码'].tolist()); st.rerun()
    names=dict(zip(result['代码'],result['名称']))
    code=st.selectbox('选择股票查看走势',result['代码'].tolist(),format_func=lambda c:f'{names[c]} ({c})',key='screen_detail')
    favorite_button(code,'screen_favorite'); show(histories[code],names[code],years)

NAV = {'股票选择':['个股','批量导入','ETF与指数'], '研究与筛选':['估值对比','历史回测','全市场选股','估值预警'], '系统工具':['数据源状态','历史数据库']}
# Render the active parent once, enclosing its own child buttons.
JELLY_FACES={'ETF与指数':'🧩','大盘':'🤗','股票选择':'😋','我的自选':'🥰','研究与筛选':'😙','系统工具':'🥳','个股':'🐱','批量导入':'🐰','估值对比':'🍓','历史回测':'🍑','全市场选股':'🍒','估值预警':'🍋','数据源状态':'🛡️','历史数据库':'📦'}
PRIMARY=['大盘','我的自选','股票选择','研究与筛选','系统工具']
primary_key='nav_primary_v654'
if st.session_state.get(primary_key) not in PRIMARY:
    st.session_state[primary_key]='我的自选'
primary=st.session_state[primary_key]
def choose_nav(key,value):
    invalidate_request()
    st.session_state[key]=value

def nav_button(option,key,state_key,active,arrow=''):
    st.button(f'{JELLY_FACES[option]} {option}{arrow}',key=key,type='primary' if active else 'secondary',on_click=choose_nav,args=(state_key,option),use_container_width=True)

def compact_row(options):
    if not options: return
    for col,option in zip(st.columns(len(options)),options):
        with col:
            nav_button(option,'nav_parent_'+str(PRIMARY.index(option)),primary_key,option==primary,' ▾' if option in NAV else '')

with st.container(key='jelly_primary'):
    if primary not in NAV:
        compact_row(PRIMARY[:3]); compact_row(PRIMARY[3:]); mode=primary
    else:
        pos=PRIMARY.index(primary)
        before=PRIMARY[:pos]; after=PRIMARY[pos+1:]
        for i in range(0,len(before),3): compact_row(before[i:i+3])
        child_key='nav_v654_'+{'股票选择':'stock','研究与筛选':'research','系统工具':'tools'}[primary]
        children=NAV[primary]
        if st.session_state.get(child_key) not in children: st.session_state[child_key]=children[0]
        mode=st.session_state[child_key]
        with st.container(key='jelly_expanded'):
            nav_button(primary,'nav_parent_'+str(pos),primary_key,True,' ▾')
            for i in range(0,len(children),2):
                for col,option in zip(st.columns(2),children[i:i+2]):
                    with col: nav_button(option,'nav_child_'+str(children.index(option)),child_key,option==mode)
        for i in range(0,len(after),3): compact_row(after[i:i+3])
red_divider()
with st.container(key='query_toolbar'):
    years=st.session_state.get('chart_years',3)
    if mode not in NAV['系统工具']:
        range_col, refresh_col=st.columns([3,2])
        with range_col:
            years=st.selectbox('时间范围',[0,1,3,5,10],index=2,format_func=lambda n:'全部历史' if n==0 else f'近{n}年',key='chart_years',label_visibility='collapsed')
        with refresh_col:
            refresh_all=st.button('🔄 立即刷新',use_container_width=True)
    else:
        refresh_all=st.button('🔄 立即刷新',use_container_width=True)
if refresh_all:
    invalidate_request()
    db_expire()
    st.cache_data.clear()
    st.session_state.pop('batch_result',None)
    st.session_state.pop('watch_result',None)
    for k in list(st.session_state):
        if k.startswith('watch_single_'): st.session_state.pop(k,None)
    st.session_state.pop('compare_result',None)
    st.session_state.pop('bt_data',None)
    st.session_state.pop('screen_result',None)
red_divider()
def query_result(identity, adjust, deep, fetch):
    active = st.session_state.get('active_query_v715')
    if not active or (active['identity'], active['adjust'], active['deep']) != (identity, adjust, deep):
        start_request(identity, adjust, deep)
    if active['status'] == 'loading':
        st.info('正在查询：' + identity + '｜请求：' + active['id'])
        try:
            frame = with_progress(fetch)
            current = st.session_state.get('active_query_v715')
            if not request_matches(current, active) or current['status'] != 'loading':
                return None
            st.session_state['active_query_v715'] = request_accept(current, active, frame)
        except Exception as exc:
            current = st.session_state.get('active_query_v715')
            if not request_matches(current, active) or current['status'] != 'loading':
                return None
            st.session_state['active_query_v715'] = dict(
                active, status='error', frame=None
            )
            logging.getLogger(__name__).warning(
                'Query failed: identity=%s request=%s error=%s',
                identity, active['id'], exc,
            )
        # Discard progress and any partially rendered page before showing the terminal state.
        clear_result_on_next_render()
        st.rerun()
    if active['status'] == 'error':
        if identity.startswith(('stock:', 'etf:', 'idx:')):
            message = '请核对证券代码。代码正确时，可稍后重试。'
        else:
            message = '暂时无法取得大盘数据，请稍后重试。'
        st.error(f'查询失败：{message} 请求编号：{active["id"]}')
        if st.button('重试当前查询', key='retry_v715'):
            start_request(identity, adjust, deep)
        return None
    if active['status'] == 'ready':
        return active['frame'].copy(deep=True)
    return None


def stock_query_controls():
    query=st.text_input('🔍 搜索股票名称或代码',placeholder='例如：银行、茅台、6005',key='single_name_query',on_change=invalidate_request).strip()
    code=''
    if re.fullmatch(r'\d{6}',query):
        code=query
    elif query:
        names,matches,count=stock_search(query)
        if count<5000: st.caption('名称库可能不完整，支持直接输入六位代码。')
        if matches:
            st.caption(f'找到 {len(matches)} 只匹配股票'+('，显示前100只' if len(matches)>100 else ''))
            code=st.selectbox('选择股票',matches[:100],index=None,placeholder='请选择要查询的股票',format_func=lambda c:f'{names[c]} ({c})',key='single_match_'+query,on_change=invalidate_request) or ''
        else: st.info('未找到匹配股票，请尝试其他名称或六位代码。')
    adjust=st.selectbox('价格口径',['','qfq','hfq'],format_func=lambda v:{'':'不复权','qfq':'前复权','hfq':'后复权'}[v],key='single_adjust',on_change=invalidate_request)
    deep=st.radio('查询模式',['极速','深度'],horizontal=True,key='single_query_mode',on_change=invalidate_request)=='深度'
    signature=(code,adjust or '不复权',deep)
    if st.session_state.get('submitted_stock_v715') is not None and st.session_state['submitted_stock_v715'] != signature:
        invalidate_request()
    if st.button('🔍 提交个股查询',key='submit_stock_v715',disabled=not bool(re.fullmatch(r'\d{6}',code))):
        st.session_state['submitted_stock_v715']=signature
        start_request('stock:'+code,signature[1],deep)
    return code, adjust, deep, signature


def invalidate_batch():
    st.session_state.pop('batch_result', None)
    clear_result_on_next_render()


def batch_metrics(x):
    day = x.close.last_valid_index()
    latest = x.loc[day]
    raw = latest.get('pe_raw', latest.pe)
    pe = float(raw) if pd.notna(raw) and np.isfinite(raw) else np.nan
    spread = np.nan
    status = quality_status(x)
    if pe < 0:
        status = '亏损（负PE，普通ERP不适用）'
        if pd.notna(latest.bond) and np.isfinite(latest.bond):
            spread = 100 / pe - latest.bond
    elif pd.isna(pe) or pe == 0:
        status = '过期ERP（当日PE缺失或无效）'
    elif pd.isna(latest.erp):
        status = '过期ERP（缺同日国债数据）'
    return {'当日PE': pe, '亏损收益率差': spread, '状态': status}


@st.fragment
def batch_export(table, pool, batch_id):
    format_requested = export_format(batch_id)
    if format_requested is None:
        return
    saved = st.session_state.get('batch_result')
    if (saved is None or saved[0] != pool or saved[5] != batch_id
            or sorted(table['代码']) != sorted(pool)):
        st.warning('批次已经切换，请重新查询后下载。')
        return
    data = table.copy()
    data.insert(0, '批次编号', batch_id)
    export_file(data, 'pool', batch_id, format_requested, ('ERP', '历史ERP', '历史分位', '亏损收益率差'))


def main(stock_controls):
    try:
        if mode=='大盘':
            st.caption('中证全指盈利收益率（100/PE-TTM）－中国10年期国债收益率；对照上证指数')
            x=query_result('market:000985','指数点位',False,market)
            if x is None: return
            market_dashboard(x)
            st.markdown('#### 上证指数与ERP历史走势')
            show(x,'上证指数',years)
        elif mode=='ETF与指数':
            kind=st.radio('品种',['ETF','指数'],horizontal=True,key='typed_kind',on_change=invalidate_request)
            catalog=ETF_NAMES if kind=='ETF' else INDEX_NAMES
            choice=st.selectbox('常用品种',['']+list(catalog),format_func=lambda c:catalog.get(c,'手动输入代码'),key=f'typed_choice_{kind}',on_change=invalidate_request)
            code=choice or st.text_input('六位证券代码',key=f'typed_query_{kind}',on_change=invalidate_request)
            if re.fullmatch(r'\d{6}',code): security_panel(('etf:' if kind=='ETF' else 'idx:')+code,years,export_history=True)
        elif mode=='个股':
            code, adjust, deep, signature = stock_controls
            if st.session_state.get('submitted_stock_v715') == signature:
                x = query_result('stock:'+code, signature[1], deep, lambda: stock(code, adjust, deep=deep))
                if x is not None:
                    favorite_button(code, 'single_favorite')
                    show(x, code, years)
            else:
                st.info('请确认代码、复权及查询模式后提交；旧结果已失效。')
        elif mode=='批量导入':
            keyword=st.text_input('🔍 按股票名称或代码筛选',placeholder='例如：银行、证券、6005',key='batch_name_query').strip()
            selected=[]
            search_names={}
            if keyword:
                search_names,matches,count=stock_search(keyword)
                names=search_names
                if count<5000: st.caption('名称库可能不完整，可直接粘贴股票代码。')
                if matches:
                    st.caption(f'找到 {len(matches)} 只匹配股票'+('，显示前100只' if len(matches)>100 else ''))
                    selected=st.multiselect('选择股票（可多选）',matches[:100],format_func=lambda c:f'{names[c]} ({c})',key='batch_match_'+keyword,max_selections=20)
                    if st.button('＋ 加入批量清单',key='batch_add_names',disabled=not selected):
                        merged=list(dict.fromkeys(codes(st.session_state.get('batch_code_text',''))+selected))
                        if len(merged)>20: st.warning('每批最多20只，请减少选择。')
                        else:
                            invalidate_batch()
                            st.session_state['batch_code_text']='\n'.join(merged)
                else: st.info('未找到匹配股票。')
            text=st.text_area('粘贴股票代码（每批最多20只）',key='batch_code_text',on_change=invalidate_batch); file=st.file_uploader('或上传 CSV、TXT、XLSX',type=['csv','txt','xlsx'],on_change=invalidate_batch)
            if file: text+='\n'+(pd.read_excel(file,dtype=str,header=None).fillna('').to_csv(index=False,header=False) if file.name.endswith('.xlsx') else file.getvalue().decode('utf-8-sig'))
            pool=codes(text)
            if len(pool)>20: st.warning('请分批导入'); return
            if st.button('🔍 开始查询',key='start_batch_query') and pool:
                st.session_state.pop('batch_result', None)
                batch_id=uuid.uuid4().hex
                started=time.monotonic()
                progress=st.progress(0,text='准备查询：获取共享国债数据')
                shared=bond()
                workers=min(5,len(pool)) if len(pool)>=8 else min(3,len(pool))
                progress.progress(0,text=f'正在查询 0/{len(pool)} 只股票（最多{workers}只并行）')
                rows=[]
                histories={}
                output=st.empty()
                def fetch_one(code):
                    tick=time.monotonic()
                    try:
                        x=stock(code,_shared_bond=shared)
                        if x.attrs.get('stock_code') != code or x.attrs.get('adjust') != '不复权':
                            raise ValueError('数据身份或价格口径不一致')
                        a=x.dropna(subset=['erp']).iloc[-1]
                        return {'代码':code,'日期':str(date_label(a.name)),'行情日':date_label(x.close.last_valid_index()),'ERP日':date_label(a.name),'间隔自然日':(x.close.last_valid_index()-a.name).days,'ERP':a.erp if a.name==x.close.last_valid_index() else np.nan,'历史ERP':a.erp,'历史分位':a['rank'] if a.name==x.close.last_valid_index() else np.nan,**batch_metrics(x),'耗时(秒)':round(time.monotonic()-tick,2),'行情来源':x.attrs.get('price_source',''),'估值来源':x.attrs.get('valuation_source',''),'国债来源':x.attrs.get('bond_source',''),'最新收盘价':x.close.dropna().iloc[-1]},x
                    except Exception as e:
                        return {'代码':code,'状态':str(e)[:150],'耗时(秒)':round(time.monotonic()-tick,2)},None
                with ThreadPoolExecutor(max_workers=workers) as executor:
                    futures={executor.submit(fetch_one,c):c for c in pool}
                    for future in as_completed(futures):
                        row,history=future.result()
                        rows.append(row)
                        if history is not None: histories[row['代码']]=history
                        progress.progress(len(rows)/len(pool),text=f'已完成 {len(rows)}/{len(pool)}（{len(rows)/len(pool):.0%}）：{futures[future]}')
                        output.dataframe(pd.DataFrame(rows))
                output.empty()
                progress.empty()
                st.session_state['batch_result']=(pool,pd.DataFrame(rows),histories,time.monotonic()-started,workers,batch_id)
            saved=st.session_state.get('batch_result')
            if saved is not None and len(saved)==6 and saved[0]==pool:
                table=saved[1]
                if '当日PE' not in table and saved[2]:
                    st.info('旧批次未记录当日PE，请重新开始查询。')
                    st.stop()
                st.caption(f'批次编号：{saved[5]}｜价格口径：不复权')
                st.caption(f'行情历史返回：{len(saved[2])}｜当前ERP：{int(table["ERP"].notna().sum()) if "ERP" in table else 0}｜负PE：{int(table["当日PE"].lt(0).sum()) if "当日PE" in table else 0}｜历史ERP过期：{int(table["状态"].astype(str).str.startswith("过期ERP").sum())}｜未返回历史：{len(pool)-len(saved[2])}')
                order=st.selectbox('排序',['原完成顺序','ERP','历史分位'])
                if order in table.columns: table=table.sort_values(order,ascending=False,na_position='last')
                names=st.session_state.get('batch_names',FALLBACK_NAMES)
                names={**names,**search_names}
                unresolved = tuple(code for code in pool if not names.get(code) or str(names[code]).isdigit())
                if unresolved:
                    names.update(watch_security_names(unresolved))
                if any(code not in names for code in pool):
                    if st.button('补全证券名称',key='load_batch_names'):
                        with st.spinner('正在加载股票名称库'):
                            names,_=stock_names()
                        st.session_state['batch_names']=names
                    if any(code not in names for code in pool):
                        st.caption('暂未匹配名称的证券显示代码。')
                table=table.reset_index(drop=True).copy()
                table.insert(0,'名称',table['代码'].map(names).fillna(table['代码']))
                histories=saved[2]
                st.caption(f"取得历史 {len(histories)}/{len(pool)} 只｜当日ERP {int(table['ERP'].notna().sum()) if 'ERP' in table else 0} 只｜耗时 {saved[3]:.1f} 秒｜最多 {saved[4] if len(saved)>4 else 3} 只并行｜点击表格行查看走势图")
                display=table[[c for c in ['名称','代码','当日PE','ERP','历史分位','状态','亏损收益率差','行情日','ERP日','间隔自然日','历史ERP','耗时(秒)','行情来源','估值来源'] if c in table]].copy()
                if '当日PE' in display:
                    display['当日PE'] = display['当日PE'].map(lambda v: f'{v:.2f}' if pd.notna(v) else '—')
                for col in ['ERP','历史ERP','历史分位','亏损收益率差']:
                    if col in display: display[col]=display[col].map(lambda v:f'{v:.2f}%' if pd.notna(v) else '—')
                event=st.dataframe(display,hide_index=True,on_select='rerun',selection_mode='single-row',key='batch_table_'+order+'_'+','.join(pool))
                batch_export(table,pool,saved[5])
                if histories:
                    if st.button('★ 收藏全部查询成功的股票',key='batch_favorite_all'):
                        change_favorites(add=list(histories)); st.rerun()
                    options=[c for c in table['代码'] if c in histories]
                    selected=event.selection.rows
                    chosen=table.iloc[selected[0]]['代码'] if selected and selected[0]<len(table) else None
                    if chosen not in histories: chosen=None
                    fallback=st.selectbox('或选择股票查看图表',options,format_func=lambda c:f'{names.get(c,c)} {c}' if c in names else c,key='batch_detail_'+','.join(pool))
                    code=chosen or fallback
                    st.markdown('#### '+names.get(code,code)+' · '+code if code in names else '#### '+code)
                    favorite_button(code,'batch_favorite')
                    show(histories[code],names.get(code,code),years)

        elif mode=='历史数据库':
            database_page()
        elif mode=='数据源状态':
            data_health_page()
        elif mode=='估值预警':
            alert_page(years)
        elif mode=='全市场选股':
            screen_page(years)
        elif mode=='估值对比':
            compare_page(years)
        elif mode=='我的自选':
            watch_page(years)
        else:
            research_page(years)
    except Exception as e: st.error('数据获取或计算失败，没有使用模拟行情。'); st.code(str(e))
# Stable page positions prevent stock controls or a changed toolbar from shifting
# the result Delta path. A single placeholder owns the whole result subtree.
with st.container(key='query_controls'):
    stock_controls = stock_query_controls() if mode == '个股' else None
# Streamlit can retain individual elements after the placeholder is replaced.
# Suppress only nodes the frontend has marked stale, within the result surface.
st.markdown(
    '<style>.st-key-result_surface [data-stale="true"] {display:none !important;}</style>',
    unsafe_allow_html=True,
)
with st.container(key='result_surface'):
    result_slot = st.empty()
    if st.session_state.pop('clear_result_v716', False):
        result_slot.empty()
    with result_slot.container():
        with st.container(key=f"result_v716_{st.session_state.get('result_generation_v716', 0)}"):
            main(stock_controls)
st.caption('ERP图上方有颜色图例。日频数据，不是买卖指令。')
with st.expander('数据来源与使用说明'):
    st.caption('来源：原始API直连及AKShare备用：中证指数、新浪、腾讯、东方财富、百度股市通、乐咕乐股及国债收益率。为防止旧组件残留，取消定时局部刷新；使用立即刷新。滚动参考线仅使用此前10年数据，大盘至少252个有效样本；个股120至251个此前样本仅供参考，252个起才显示正式观察区。')
