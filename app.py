import pandas as pd
import streamlit as st
import akshare as ak
import plotly.graph_objects as go
from plotly.subplots import make_subplots
from engine import clean,combine,codes,bands,band_backtest,metrics
st.set_page_config(page_title='股债性价比',layout='wide')
START='20130101'
@st.cache_data(ttl=900,show_spinner=False)
def bond():
    return clean(ak.bond_zh_us_rate(start_date=START),{'日期':'date','中国国债收益率10年':'bond'})
@st.cache_data(ttl=900,show_spinner=False)
def index_data(code):
    raw=ak.stock_zh_index_hist_csindex(symbol=code,start_date=START,end_date=pd.Timestamp.now(tz='Asia/Shanghai').strftime('%Y%m%d'))
    if raw.empty or not raw['指数代码'].astype(str).str.zfill(6).eq(code).all(): raise ValueError('指数身份无法核验')
    return raw
@st.cache_data(ttl=900,show_spinner=False)
def market():
    price=clean(ak.stock_zh_index_daily(symbol='sh000001'),{'date':'date','close':'close'})
    pe=clean(index_data('000985'),{'日期':'date','滚动市盈率':'pe'})
    return finish(combine(price,pe,bond()))
def finish(x):
    today=pd.Timestamp.now(tz='Asia/Shanghai').tz_localize(None).normalize()
    x=x.loc[(x.index<today)&(x.index>=pd.Timestamp('2013-01-01'))]
    if not x.erp.notna().any(): raise ValueError('无有效同日估值数据')
    return bands(x)
@st.cache_data(ttl=900,show_spinner=False)
def stock(code):
    p=clean(ak.stock_zh_a_hist(symbol=code,period='daily',start_date=START,end_date=pd.Timestamp.now(tz='Asia/Shanghai').strftime('%Y%m%d'),adjust='qfq'),{'日期':'date','收盘':'close'})
    pe=clean(ak.stock_zh_valuation_baidu(symbol=code,indicator='市盈率(TTM)',period='全部'),{'date':'date','value':'pe'})
    return finish(combine(p,pe,bond()))
def chart(x,title):
    f=make_subplots(rows=2,cols=1,shared_xaxes=True,row_heights=[.59,.41],vertical_spacing=.06)
    red='#a33d50'; blue='#739acb'
    f.add_trace(go.Scatter(x=x.index,y=x.close,name=title,line=dict(color=red,width=1.5)),row=1,col=1)
    zone=x.z.map(lambda v: 1 if v>=1 else -1 if v<=-1 else 0)
    groups=zone.ne(zone.shift()).cumsum()
    for _,g in zone.groupby(groups):
        if g.iloc[0]:
            end=g.index[-1]+pd.Timedelta(days=1)
            f.add_vrect(x0=g.index[0],x1=end,fillcolor=red if g.iloc[0]>0 else blue,opacity=.18,line_width=0,layer='below',row=1,col=1)
    f.add_trace(go.Scatter(x=x.index,y=x['mean'],name='历史均值',line=dict(color='#777777',width=1)),row=2,col=1)
    for k in [-2,-1,1,2]:
        f.add_trace(go.Scatter(x=x.index,y=x['mean']+k*x['std'],name=f'均值{k:+d}σ',line=dict(color='#888888',dash='dash',width=1)),row=2,col=1)
    f.add_trace(go.Scatter(x=x.index,y=x.erp,name='ERP',line=dict(color=red,width=1.5),connectgaps=False),row=2,col=1)
    for k, color in [(1,red),(-1,blue)]:
        f.add_trace(go.Scatter(x=x.index,y=x['mean'],line=dict(width=0),showlegend=False,hoverinfo='skip'),row=2,col=1)
        f.add_trace(go.Scatter(x=x.index,y=x.erp.where((x.erp-x['mean'])*k>=0,x['mean']).where(x.erp.notna()),fill='tonexty',fillcolor='rgba(163,61,80,.20)' if k==1 else 'rgba(115,154,203,.25)',line=dict(width=0),showlegend=False,hoverinfo='skip'),row=2,col=1)
    f.update_yaxes(title_text='价格 / 点位',row=1,col=1); f.update_yaxes(title_text='ERP（百分点）',row=2,col=1)
    f.update_layout(template='plotly_white',height=650,hovermode='x unified',legend=dict(orientation='h',y=-.12),margin=dict(l=10,r=10,t=10,b=40))
    st.plotly_chart(f,use_container_width=True)
def summary(x):
    a=x.dropna(subset=['erp']).iloc[-1]; c=st.columns(3)
    c[0].metric('共同数据日价格',f'{a.close:,.2f}'); c[1].metric('ERP',f'{a.erp:.2f}%'); c[2].metric('历史分位',f'{a["rank"]:.1f}%' if pd.notna(a['rank']) else '样本不足')
    st.caption(f'共同数据日：{a.name.date()}｜有效样本 {x.erp.count()}｜不含当日数据')
    age=(pd.Timestamp.now(tz='Asia/Shanghai').tz_localize(None).normalize()-a.name).days
    if age>7: st.warning('数据可能过期，暂停信号')
    elif pd.isna(a.z): st.info('历史样本不足，暂无信号')
    else: st.info('机会观察区' if a.z>=1 else '风险观察区' if a.z<=-1 else '正常估值区')
def show(x,title,years):
    summary(x); chart(x.loc[x.index>=x.index.max()-pd.DateOffset(years=years)] if years else x,title)
    st.download_button('导出数据',x.to_csv().encode('utf-8-sig'),'data.csv')
st.title('股债性价比（ERP）与上证指数走势对照')
st.caption('红色：机会观察区　蓝色：风险观察区｜日频数据，不是买卖指令')
mode=st.radio('功能',['大盘','个股','批量导入','历史回测'],horizontal=True,label_visibility='collapsed')
years=st.selectbox('时间范围',[0,1,3,5,10],format_func=lambda n:'全部' if n==0 else f'近{n}年')
if st.button('立即刷新'): st.cache_data.clear()
@st.fragment(run_every='15m')
def main():
    try:
        if mode=='大盘':
            st.caption('中证全指盈利收益率（100/PE-TTM）－中国10年期国债收益率；对照上证指数')
            show(market(),'上证指数',years)
        elif mode=='个股':
            code=st.text_input('输入六位股票代码',max_chars=6)
            if code and codes(code)==[code]: show(stock(code),code,years)
            elif code: st.warning('请输入六位数字')
        elif mode=='批量导入':
            text=st.text_area('粘贴股票代码（每批最多20只）'); file=st.file_uploader('或上传 CSV、TXT、XLSX',type=['csv','txt','xlsx'])
            if file: text+='\n'+(pd.read_excel(file,dtype=str,header=None).fillna('').to_csv(index=False,header=False) if file.name.endswith('.xlsx') else file.getvalue().decode('utf-8-sig'))
            pool=codes(text)
            if len(pool)>20: st.warning('请分批导入'); return
            if st.button('开始查询'): st.session_state['pool']=pool
            if pool and st.session_state.get('pool')==pool:
                rows=[]
                for code in pool:
                    try:
                        a=stock(code).dropna(subset=['erp']).iloc[-1]; rows.append({'代码':code,'日期':str(a.name.date()),'ERP':a.erp,'历史分位':a['rank'],'状态':'历史数据'})
                    except Exception as e: rows.append({'代码':code,'状态':str(e)[:150]})
                table=pd.DataFrame(rows); st.dataframe(table); st.download_button('导出结果',table.to_csv(index=False).encode('utf-8-sig'),'pool.csv')
        else:
            cost=st.number_input('单边成本（%）',0.,2.,.1)/100; x=market(); r=band_backtest(x,cost)
            if years: r=r.loc[r.index>=x.index.max()-pd.DateOffset(years=years)]
            if len(r)<30: st.warning('样本不足'); return
            st.caption('按标准差五档模拟权益权重20/35/50/65/80%；次日收盘调仓；现金零收益；指数不含股息。')
            st.line_chart((1+r[['strategy','benchmark']]).cumprod().rename(columns={'strategy':'策略','benchmark':'指数持有'})); st.dataframe(pd.DataFrame({'策略':metrics(r.strategy),'指数持有':metrics(r.benchmark)}).style.format('{:.2%}'))
            st.download_button('导出回测',r.to_csv().encode('utf-8-sig'),'backtest.csv')
    except Exception as e: st.error('数据获取或计算失败，没有使用模拟行情。'); st.code(str(e))
main()
st.caption('来源：AKShare 转接中证指数、新浪、东方财富、百度股市通及国债收益率。页面开启时每15分钟尝试刷新。滚动参考线仅使用此前10年数据，至少252个有效样本。')
