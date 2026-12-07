"""Optional structured data providers. Tokens are read from server environment only."""
import json
import os
import re
import subprocess
import sys

import pandas as pd
import requests


def stock_symbol(code):
    if not re.fullmatch(r"[0-9]{6}", code):
        raise ValueError("无效证券代码")
    market = "SH" if code.startswith("6") else "BJ" if code.startswith(("4", "8", "92")) else "SZ"
    return f"{code}.{market}"


def tushare_error(result):
    message = str(result.get("msg") or "").casefold()
    code = result.get("code")
    code_label = str(code) if type(code) is int else "未知"
    if any(word in message for word in ("token", "令牌", "认证失败")):
        reason = "凭证未获接受，请检查 Token 是否有效"
    elif any(word in message for word in ("频次", "频率", "每分钟", "每小时", "次/分钟", "上限", "限流", "quota", "rate limit")):
        reason = "调用频率或额度受限"
    elif any(word in message for word in ("权限", "积分", "permission")):
        reason = "当前账号无接口权限，请核对积分或接口授权"
    else:
        reason = "供应商拒绝请求，原因未分类"
    return f"Tushare 错误码 {code_label} · {reason}"


def tushare(api, symbol, fields, **params):
    token = os.environ.get("TUSHARE_TOKEN")
    if not token:
        raise ValueError("Tushare 未配置")
    response = requests.post(
        "https://api.tushare.pro",
        json={"api_name": api, "token": token, "params": {"ts_code": symbol, **params},
              "fields": ",".join(fields)},
        timeout=(3, 6),
    )
    response.raise_for_status()
    result = response.json()
    if result.get("code") != 0:
        raise ValueError(tushare_error(result))
    data = result.get("data") or {}
    frame = pd.DataFrame(data.get("items"), columns=data.get("fields"))
    if frame.empty or not set(fields).issubset(frame):
        raise ValueError("Tushare 无数据或缺少必要字段")
    if not frame.ts_code.eq(symbol).all():
        raise ValueError("Tushare 回包证券身份不一致")
    return frame


def tushare_probe(end):
    start = (pd.Timestamp(end) - pd.Timedelta(days=14)).strftime("%Y%m%d")
    jobs = (
        ("利润表", "income", "600519.SH", "end_date", "revenue",
         {"period": "20260930", "report_type": "1"}),
        ("资产负债表", "balancesheet", "600519.SH", "end_date", "total_assets",
         {"period": "20260930", "report_type": "1"}),
        ("现金流量表", "cashflow", "600519.SH", "end_date", "n_cashflow_act",
         {"period": "20260930", "report_type": "1"}),
        ("ETF 日线", "fund_daily", "588170.SH", "trade_date", "close",
         {"start_date": start, "end_date": end}),
        ("指数估值", "index_dailybasic", "399673.SZ", "trade_date", "pe_ttm",
         {"start_date": start, "end_date": end}),
    )
    results = []
    for label, api, symbol, day, metric, params in jobs:
        try:
            data = tushare(api, symbol, ["ts_code", day, metric], **params)
            valid = data.loc[pd.to_numeric(data[metric], errors="coerce").notna()]
            status = "返回有效字段" if not valid.empty else "字段无有效数值"
            latest = str(valid[day].max()) if not valid.empty else "—"
        except requests.Timeout:
            status, latest = "请求超时", "—"
        except requests.HTTPError as exc:
            status, latest = f"HTTP {exc.response.status_code}" if exc.response is not None else "HTTP 请求失败", "—"
        except requests.RequestException:
            status, latest = "网络连接失败或响应格式无效", "—"
        except ValueError as exc:
            status, latest = (str(exc) if str(exc).startswith("Tushare ") else "响应未通过数据校验"), "—"
        results.append({"接口": label, "证券代码": symbol, "结果": status, "数据日期或报告期": latest})
    return results


def index_series(provider, code, end):
    markets = {"000001": "SH", "399673": "SZ"}
    if code not in markets:
        raise ValueError("指数未配置备用估值映射")
    start = (pd.Timestamp(end) - pd.DateOffset(years=11)).strftime("%Y%m%d")
    if provider == "Tushare":
        return tushare(
            "index_dailybasic", f"{code}.{markets[code]}",
            ["ts_code", "trade_date", "pe_ttm"], start_date=start, end_date=end,
        ).rename(columns={"trade_date": "date", "pe_ttm": "pe"})
    token = os.environ.get("LIXINGER_TOKEN")
    if not token:
        raise ValueError("理杏仁未配置")
    rows = []
    for year in range(int(start[:4]), int(end[:4]) + 1):
        lower, upper = max(start, f"{year}0101"), min(end, f"{year}1231")
        response = requests.post(
            "https://open.lixinger.com/api/cn/index/fundamental",
            json={"token": token, "stockCodes": [code], "metricsList": ["pe_ttm.mcw"],
                  "startDate": pd.Timestamp(lower).date().isoformat(),
                  "endDate": pd.Timestamp(upper).date().isoformat()},
            timeout=(3, 6),
        )
        response.raise_for_status()
        result = response.json()
        if result.get("code") != 1:
            raise ValueError("理杏仁请求被拒绝，请检查权限与配额")
        for row in result.get("data") or []:
            if row.get("stockCode") != code:
                raise ValueError("理杏仁回包指数身份不一致")
            rows.append({"date": str(row.get("date", ""))[:10], "pe": row.get("pe_ttm.mcw")})
    return pd.DataFrame(rows, columns=["date", "pe"])


def etf_daily(code, start, end):
    markets = {"512880": "SH", "588170": "SH", "588080": "SH"}
    if code not in markets:
        raise ValueError("ETF 未配置备用行情映射")
    return tushare("fund_daily", f"{code}.{markets[code]}",
                   ["ts_code", "trade_date", "close"], start_date=start, end_date=end)


FIN_COLUMNS = {
    "income": {"revenue": "OPERATE_INCOME", "total_revenue": "TOTAL_OPERATE_INCOME",
               "oper_cost": "OPERATE_COST", "n_income_attr_p": "PARENT_NETPROFIT",
               "n_income": "NETPROFIT"},
    "balancesheet": {"total_assets": "TOTAL_ASSETS", "total_liab": "TOTAL_LIABILITIES",
                     "total_hldr_eqy_inc_min_int": "TOTAL_EQUITY", "goodwill": "GOODWILL"},
    "cashflow": {"n_cashflow_act": "NETCASH_OPERATE", "n_cashflow_inv_act": "NETCASH_INVEST",
                 "n_cash_flows_fnc_act": "NETCASH_FINANCE"},
}


def financial_statement(code, statement):
    columns = FIN_COLUMNS[statement]
    raw = tushare(statement, stock_symbol(code),
                  ["ts_code", "end_date", "f_ann_date", "report_type", "comp_type", *columns],
                  report_type="1", start_date=(pd.Timestamp.now(tz="Asia/Shanghai") - pd.DateOffset(years=2)).strftime("%Y%m%d"))
    raw = raw.loc[raw.report_type.astype(str).eq("1")].copy()
    if raw.empty:
        raise ValueError("Tushare 无合并报表")
    report = pd.to_datetime(raw.end_date, format="%Y%m%d", errors="coerce")
    disclosure = pd.to_datetime(raw.f_ann_date, format="%Y%m%d", errors="coerce")
    today = pd.Timestamp.now(tz="Asia/Shanghai").tz_localize(None).normalize()
    raw = raw.loc[disclosure.ge(report) & disclosure.le(today)].copy()
    if raw.empty:
        raise ValueError("Tushare 无可核验披露日期")
    # Providers can return revisions. Ambiguous same-day revisions must not be selected arbitrarily.
    raw = raw.drop_duplicates()
    raw = raw.loc[~raw.duplicated(["end_date", "f_ann_date"], keep=False)]
    if statement == "income":
        raw.loc[~raw.comp_type.astype(str).eq("1"), ["oper_cost", "total_revenue"]] = None
    return raw.rename(columns={**columns, "end_date": "REPORT_DATE", "f_ann_date": "NOTICE_DATE"})


def baostock_daily(code, start, end):
    symbol = stock_symbol(code)
    number, market = symbol.split(".")
    if market not in ("SH", "SZ"):
        raise ValueError("BaoStock 备用行情仅支持沪深股票")
    # The SDK uses a process-global socket and has no per-query timeout.
    script = """
import json, sys, baostock as bs
symbol, start, end = sys.argv[1:]
if bs.login().error_code != '0':
    raise RuntimeError('BaoStock 登录失败')
try:
    result = bs.query_history_k_data_plus(symbol, 'date,code,close,adjustflag',
                                          start_date=start, end_date=end,
                                          frequency='d', adjustflag='3')
    rows = []
    while result.error_code == '0' and result.next():
        rows.append(result.get_row_data())
    if result.error_code != '0':
        raise RuntimeError('BaoStock 查询失败')
    print('BAOSTOCK_DATA=' + json.dumps(rows))
finally:
    bs.logout()
"""
    try:
        proc = subprocess.run(
            [sys.executable, "-c", script, f"{market.lower()}.{number}", start, end],
            capture_output=True, text=True, timeout=10, check=True,
        )
    except (subprocess.TimeoutExpired, subprocess.CalledProcessError) as exc:
        raise ValueError("BaoStock 备用行情超时或不可用") from exc
    line = next((s for s in proc.stdout.splitlines() if s.startswith("BAOSTOCK_DATA=")), None)
    rows = json.loads(line.split("=", 1)[1]) if line else []
    frame = pd.DataFrame(rows, columns=["date", "code", "close", "adjustflag"])
    if frame.empty or not frame.code.eq(f"{market.lower()}.{number}").all() or not frame.adjustflag.eq("3").all():
        raise ValueError("BaoStock 无数据、证券身份或复权口径不符")
    return frame


def chinabond_10y(start, end):
    """Official benchmark for comparison, never inserted into the ERP series."""
    from io import StringIO

    response = requests.get(
        "https://yield.chinabond.com.cn/cbweb-pbc-web/pbc/historyQuery",
        params={"startDate": start.isoformat(), "endDate": end.isoformat(),
                "gjqx": "0", "qxId": "ycqx", "locale": "cn_ZH"},
        timeout=(3, 6),
    )
    response.raise_for_status()
    tables = pd.read_html(StringIO(response.text.replace("&nbsp", "")), header=0)
    candidates = [table for table in tables if {"日期", "10年"} <= set(table)]
    if len(candidates) != 1:
        raise ValueError("无法唯一识别中债国债到期收益率表")
    result = candidates[0][["日期", "10年"]].copy()
    result.columns = ["date", "中债到期收益率（%）"]
    result["date"] = pd.to_datetime(result["date"], errors="raise").dt.normalize()
    values = pd.to_numeric(result.iloc[:, 1], errors="raise")
    if not values.between(-5, 20).all() or result.date.duplicated().any():
        raise ValueError("中债日期或收益率异常")
    result["中债到期收益率（%）"] = values
    return result.loc[result.date.between(pd.Timestamp(start), pd.Timestamp(end))]


def sdk_query(script, *args):
    try:
        process = subprocess.run(
            [sys.executable, "-c", script, *args], capture_output=True,
            text=True, timeout=15, check=True,
        )
    except (subprocess.TimeoutExpired, subprocess.CalledProcessError) as exc:
        raise ValueError("供应商 SDK 不可用，请检查账号权限、依赖与网络") from exc
    record = next((line.removeprefix("ERP_DATA=") for line in process.stdout.splitlines()
                   if line.startswith("ERP_DATA=")), None)
    if record is None:
        raise ValueError("供应商未返回数据")
    return pd.DataFrame(json.loads(record))


def ricequant_etf_daily(code, start, end):
    if code not in {"512880", "588170", "588080"}:
        raise ValueError("未配置米筐 ETF 代码映射")
    symbol = f"{code}.XSHG"
    script = """
import os, sys, rqdatac as rq
symbol, start, end = sys.argv[1:]
rq.init(os.environ['RQDATA_USERNAME'], os.environ['RQDATA_PASSWORD'])
result = rq.get_price([symbol], start_date=start, end_date=end, frequency='1d',
                      fields=['close'], adjust_type='none', expect_df=True)
if result is not None and not result.empty:
    print('ERP_DATA=' + result.reset_index().to_json(orient='records', date_format='iso'))
"""
    frame = sdk_query(script, symbol, pd.Timestamp(start).date().isoformat(),
                      pd.Timestamp(end).date().isoformat())
    if not {"order_book_id", "close", "date"} <= set(frame) or not frame.order_book_id.eq(symbol).all():
        raise ValueError("米筐缺少 ETF 行情或证券身份不符")
    frame["date"] = pd.to_datetime(frame.date, format="ISO8601", errors="raise").dt.normalize()
    if not frame.date.between(pd.Timestamp(start), pd.Timestamp(end)).all():
        raise ValueError("米筐行情日期超出请求范围")
    return frame


def joinquant_income_at(code, as_of):
    number, market = stock_symbol(code).split(".")
    if market not in ("SH", "SZ"):
        raise ValueError("聚宽核验目前支持沪深股票")
    cutoff = pd.Timestamp(as_of).normalize()
    symbol = f"{number}.{'XSHG' if market == 'SH' else 'XSHE'}"
    script = """
import os, sys, jqdatasdk as jq
symbol, cutoff = sys.argv[1:]
jq.auth(os.environ['JQDATA_USERNAME'], os.environ['JQDATA_PASSWORD'])
income = jq.income
query = jq.query(income.code, income.pubDate, income.statDate,
                 income.operating_revenue, income.net_profit).filter(income.code == symbol)
result = jq.get_fundamentals(query, date=cutoff)
if result is not None and not result.empty:
    print('ERP_DATA=' + result.to_json(orient='records', date_format='iso'))
"""
    frame = sdk_query(script, symbol, cutoff.date().isoformat())
    required = {"code", "pubDate", "statDate", "operating_revenue", "net_profit"}
    if len(frame) != 1 or not required <= set(frame) or not frame.code.eq(symbol).all():
        raise ValueError("聚宽无唯一时点报表或证券身份不符")
    published = pd.to_datetime(frame.pubDate, errors="raise").dt.normalize()
    period = pd.to_datetime(frame.statDate, errors="raise").dt.normalize()
    if not (published.ge(period) & published.le(cutoff)).all():
        raise ValueError("聚宽报告期或披露日期与核验时点不符")
    return frame.rename(columns={"code": "证券代码", "pubDate": "披露日期",
                                 "statDate": "报告期", "operating_revenue": "单季营业收入（元）",
                                 "net_profit": "单季合并净利润（元）"})


def chinamoney_10y(start, end):
    # Public close-curve endpoint. A failed or incomplete response is not replaced.
    params = {"lang": "CN", "reference": "1", "bondType": "CYCC000",
              "startDate": start.isoformat(), "endDate": end.isoformat(),
              "termId": "1", "pageNum": "1", "pageSize": "500"}
    response = requests.get(
        "https://www.chinamoney.com.cn/ags/ms/cm-u-bk-currency/ClsYldCurvHis",
        params=params, timeout=(3, 6),
    )
    response.raise_for_status()
    payload = response.json()
    if int(payload.get("data", {}).get("pageTotal", 0)) != 1:
        raise ValueError("中国货币网收盘曲线未完整返回")
    frame = pd.DataFrame(payload.get("records"))
    required = {"newDateValueCN", "yearTermStr", "maturityYieldStr"}
    if not required <= set(frame):
        raise ValueError("中国货币网缺少曲线字段")
    ten_year = frame.loc[pd.to_numeric(frame.yearTermStr, errors="coerce").eq(10)]
    dates = pd.to_datetime(ten_year.newDateValueCN, errors="raise").dt.normalize()
    yields = pd.to_numeric(ten_year.maturityYieldStr, errors="raise")
    if (ten_year.empty or dates.duplicated().any()
            or not dates.between(pd.Timestamp(start), pd.Timestamp(end)).all()
            or not yields.between(-5, 20).all()):
        raise ValueError("中国货币网10年期国债曲线日期或数值异常")
    return pd.DataFrame({"date": dates, "中国货币网到期收益率（%）": yields})
