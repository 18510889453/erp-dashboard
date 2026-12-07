"""Run real Streamlit widgets against deterministic, offline market providers."""
import ast
from pathlib import Path
import uuid

import pandas as pd
import pytest
from streamlit.testing.v1 import AppTest


SOURCE = Path(__file__).with_name("app.py").read_text(encoding="utf-8")
# Only network providers are replaced. The assembled script uses the production
# account fallback, navigation, status flow, chart, metrics and finance renderer.
PROVIDERS = """
def stub_series(close):
    dates = pd.bdate_range(end=pd.Timestamp.today().normalize()-pd.Timedelta(days=1), periods=320)
    return pd.DataFrame({'close': close, 'pe': 10., 'pe_raw': 10., 'bond': 2.,
        'erp': 8., 'rank': 70., 'z': 0., 'mean': 8., 'std': 1.,
        'prior_count': range(320)}, index=dates)

def bond():
    return None

def stock_names():
    return {'600519':'贵州茅台', '600036':'招商银行', '603773':'沃格光电'}, 3

def stock(code, adjust='', deep=False, _shared_bond=None):
    if code in ('999999', '000000'):
        raise RuntimeError('该测试证券无可用数据')
    x = stub_series({'600519':1400., '600036':42., '603773':56.}[code])
    x.attrs.update(stock_code=code, adjust=adjust or '不复权')
    return x

def market():
    x = stub_series(3600.)
    x.attrs.update(dataset_identity='market:000985', adjust='指数点位')
    return x

def security_history(kind, code):
    prices = stub_series(1.25 if kind == 'etf' else 3700.)[['close']]
    prices.attrs.update(dataset_identity=f'{kind}:{code}', price_source='测试夹具',
                        adjust='不复权' if kind == 'etf' else '指数点位')
    return prices

def index_valuation(code):
    raise ValueError('该测试指数无可用估值')

def finance_fetch(code, full=False):
    x = pd.DataFrame({'收入':[100_000_000.]}, index=pd.DatetimeIndex(['2026-09-30']))
    x.attrs.update(stock_code=code, full=full, storage_status='测试夹具')
    return x
"""


@pytest.fixture
def app(tmp_path, monkeypatch):
    monkeypatch.setenv("ERP_DB_PATH", str(tmp_path / "test.sqlite3"))
    assert SOURCE.count("\nNAV =") == 1
    return AppTest.from_string(SOURCE.replace("\nNAV =", "\n" + PROVIDERS + "\nNAV ="))


def check(at):
    assert not at.exception
    assert not at.error, [e.value for e in at.error]


def stock_menu(at):
    at.button(key="nav_parent_2").click().run()
    check(at)


def edit(at, code):
    at.text_input(key="single_name_query").set_value(code).run()
    check(at)


def submit(at):
    at.button(key="submit_stock_v715").click().run()
    assert not at.exception


def active(at):
    return at.session_state["active_query_v715"]


def captions(at):
    return [c.value for c in at.caption]


def test_submit_and_navigation_clear_previous_result(app):
    app.run()
    stock_menu(app)
    edit(app, "600519")
    assert not any("数据集：" in c for c in captions(app))
    submit(app)
    check(app)
    first = active(app)["id"]
    assert any(f"数据集：600519｜请求编号：{first}" in c for c in captions(app))
    app.button(key="nav_parent_0").click().run()
    check(app)
    assert any("数据集：market:000985" in c for c in captions(app))
    assert all("600519" not in c for c in captions(app))
    assert active(app)["id"] != first


def test_finance_error_and_retry_are_scoped(app):
    app.run()
    stock_menu(app)
    edit(app, "603773")
    submit(app)
    check(app)
    app.checkbox(key="fin_603773").check().run()
    check(app)
    assert "财报证券：603773" in captions(app)
    edit(app, "600519")
    assert all("603773" not in c for c in captions(app))
    submit(app)
    check(app)
    assert active(app)["status"] == "ready"
    edit(app, "999999")
    submit(app)
    assert active(app)["status"] == "error"
    assert active(app)["frame"] is None
    assert all("数据集：" not in c for c in captions(app))
    failed = active(app)["id"]
    app.button(key="retry_v715").click().run()
    assert active(app)["id"] != failed
    assert active(app)["status"] == "error"
    edit(app, "600036")
    submit(app)
    check(app)
    assert active(app)["identity"] == "stock:600036"


def test_guest_sessions_keep_separate_requests(app):
    first = app.run()
    second = AppTest.from_string(SOURCE.replace("\nNAV =", "\n" + PROVIDERS + "\nNAV =")).run()
    for at, code in ((first, "600036"), (second, "600519")):
        stock_menu(at)
        edit(at, code)
        submit(at)
        check(at)
    assert active(first)["identity"] == "stock:600036"
    assert active(second)["identity"] == "stock:600519"
    assert active(first)["id"] != active(second)["id"]


def test_old_responses_cannot_replace_ready_or_new_requests():
    functions = {"request_new", "request_matches", "request_accept", "query_result"}
    nodes = [n for n in ast.parse(SOURCE).body if isinstance(n, ast.FunctionDef) and n.name in functions]

    class Stub:
        session_state = {}

        def info(self, _):
            pass

        def rerun(self):
            pytest.fail("An obsolete response must not rerun the active page")

    stub = Stub()
    def clear():
        pytest.fail("An obsolete response must not clear the active result")

    namespace = {"uuid": uuid, "st": stub, "with_progress": lambda fetch: fetch(),
                 "clear_result_on_next_render": clear}
    exec(compile(ast.Module(body=nodes, type_ignores=[]), "app.py", "exec"), namespace)
    new = namespace["request_new"]
    run = namespace["query_result"]
    old = new("stock:603773", "不复权")
    newer = new("stock:600519", "不复权")
    key = "active_query_v715"
    frame = pd.DataFrame({"close": [56.]})
    frame.attrs.update(stock_code="603773", adjust="不复权")
    fresh_frame = pd.DataFrame({"close": [1500.]})
    fresh_frame.attrs.update(stock_code="600519", adjust="不复权")
    ready = namespace["request_accept"](newer, newer, fresh_frame)
    failed = dict(newer, status="error")
    for replacement in (None, newer, ready, failed):
        for fail in (False, True):
            stub.session_state[key] = old

            def fetch():
                stub.session_state[key] = replacement
                if fail:
                    raise RuntimeError("late error")
                return frame

            assert run(old["identity"], old["adjust"], old["deep"], fetch) is None
            assert stub.session_state[key] is replacement
    assert ready["frame"].iloc[0]["close"] == 1500.


def test_finance_normalization_preserves_scope_units_and_latest_disclosure():
    start = SOURCE.index("FIN_FIELDS=")
    end = SOURCE.index("@st.cache_resource", start)
    import numpy as np
    namespace = {"pd": pd, "np": np}
    exec(compile(SOURCE[start:end], "finance_normalization", "exec"), namespace)
    normalize = namespace["finance_normalize"]
    frame = normalize(pd.DataFrame({
        "报告期": ["2024-09-30", "2024/09/30", "2023-09-30", "2024-09-30"],
        "公告日期": ["2024-11-02", "2024-10-28", "2023-08-20", "2099-01-01"],
        "OPERATE_INCOME": ["—", "—", "—", "—"],
        "营业收入(万元)": [100, 99, 80, 987],
        "营业总收入": ["2亿元", "2亿元", "1亿元", "2亿元"],
        "归母净利润": ["(12万元)", "-10万元", "−20万元", "3亿元"],
        "经营活动产生的现金流量净额": ["−5万元", "—", "0", "—"],
        "加权净资产收益率": ["−18.13％", "—", "—", "—"],
        "营业成本": ["120万元", "60万元", "—", "—"],
    }))
    current = frame.loc["2024-09-30"]
    previous = frame.loc["2023-09-30"]
    assert current["披露日期"] == pd.Timestamp("2024-11-02")
    assert pd.isna(previous["披露日期"])
    assert current["收入"] == 1_000_000
    assert current["营业总收入"] == 200_000_000
    assert current["归母利润"] == -120_000
    assert current["经营现金流"] == -50_000
    assert current["ROE"] == -18.13
    assert current["毛利率"] == -20.
    assert pd.isna(previous["毛利率"])
    assert previous["经营现金流"] == 0
    assert frame.attrs["field_columns"]["收入"] == "营业收入(万元)"
    assert "同表计算" in frame.attrs["field_columns"]["毛利率"]


def test_finance_statement_details_keep_period_and_source():
    import numpy as np

    start = SOURCE.index("FIN_FIELDS=")
    end = SOURCE.index("@st.cache_resource", start)
    namespace = {"pd": pd, "np": np}
    exec(compile(SOURCE[start:end], "finance_statement_details", "exec"), namespace)
    normalize = namespace["finance_normalize"]
    cash = normalize(pd.DataFrame({
        "REPORT_DATE": ["2026-09-30"],
        "NOTICE_DATE": ["2026-10-30"],
        "NETCASH_OPERATE": ["33,775,042.65"],
        "NETCASH_INVEST": ["−456,411,706.61"],
    }))
    balance = normalize(pd.DataFrame({
        "REPORT_DATE": ["2026-06-30"],
        "TOTAL_ASSETS": [100],
        "TOTAL_LIABILITIES": [74],
    }))
    roe = normalize(pd.DataFrame({
        "REPORT_DATE": ["2026-09-30"],
        "NOTICE_DATE": ["2026-10-30"],
        "ROEJQ": [-18.13],
    }))
    profit = normalize(pd.DataFrame({
        "REPORT_DATE": ["2026-09-30"],
        "NOTICE_DATE": ["2026-10-30"],
        "OPERATE_INCOME": [1_000_000.],
        "TOTAL_OPERATE_INCOME": [1_200_000.],
    }))
    details = namespace["finance_statement_details"]([
        ("东方财富资产负债表", balance), ("东方财富现金流量表", cash),
        ("东方财富指标", roe), ("东方财富利润表（近期）", profit),
    ], "603773")
    rows = {entry["指标"]: entry for entry in details}
    assert rows["经营现金流"]["证券代码"] == "603773"
    assert rows["经营现金流"]["报告期"] == pd.Timestamp("2026-09-30")
    assert rows["经营现金流"]["披露日期"] == pd.Timestamp("2026-10-30")
    assert rows["经营现金流"]["数值"] == 33_775_042.65
    assert rows["投资现金流"]["数值"] == -456_411_706.61
    assert rows["负债率"]["报告期"] == pd.Timestamp("2026-06-30")
    assert pd.isna(rows["负债率"]["披露日期"])
    assert rows["负债率"]["数值"] == 74
    assert rows["负债率"]["报表来源"] == "东方财富资产负债表"
    assert rows["ROE"]["数值"] == -18.13
    assert rows["ROE"]["单位"] == "%"
    supplements = namespace["finance_card_supplements"]
    report = pd.Timestamp("2026-09-30")
    notice = pd.Timestamp("2026-10-30")
    matched = supplements(details, "603773", report, notice)
    assert set(matched) == {"经营现金流", "ROE", "收入"}
    assert matched["收入"]["数值"] == 1_000_000.
    assert matched["收入"]["来源字段"] == "OPERATE_INCOME"
    assert "营业总收入" not in rows
    assert matched["经营现金流"]["数值"] == 33_775_042.65
    assert not supplements(details, "600519", report, notice)
    assert not supplements(details, "603773", report, pd.NaT)
    assert not supplements(details, "603773", report, pd.Timestamp("2026-10-31"))
    assert not supplements(details, "603773", pd.Timestamp("2026-06-30"), notice)


def test_finance_deadline_returns_completed_statements():
    from concurrent.futures import Future
    from threading import BoundedSemaphore
    from types import SimpleNamespace

    source=next(node for node in ast.parse(SOURCE).body
                if isinstance(node, ast.FunctionDef) and node.name == "finance_fetch")
    source.decorator_list=[]
    frame=pd.DataFrame({"经营现金流": [-5.]}, index=pd.to_datetime(["2026-09-30"]))
    in_flight=Future()
    assert in_flight.set_running_or_notify_cancel()

    class Executor:
        def submit(self, fetch, code, api, kwargs):
            if api == "stock_financial_analysis_indicator_em":
                assert kwargs == {"symbol": "603773.SH", "indicator": "按报告期"}
            if api == "recent_financial_statement" and kwargs.get("statement") == "cash":
                future=Future()
                future.set_result(frame)
                return future
            return in_flight

    slots=BoundedSemaphore(6)

    def deadline(futures, timeout):
        assert timeout == 25
        return {future for future in futures if future.done()}, {in_flight}

    namespace = {
        "pd": pd, "ak": SimpleNamespace(), "wait": deadline,
        "finance_workers": lambda: (Executor(), slots),
        "finance_source": lambda *args: None,
        "finance_statement_details": lambda *args: [],
    }
    exec(compile(ast.Module(body=[source], type_ignores=[]), "finance_fetch", "exec"), namespace)
    result=namespace["finance_fetch"]("603773")
    assert result.iloc[-1]["经营现金流"] == -5
    assert result.attrs["storage_status"] == "东方财富现金流量表（近期）"
    assert sum("超过本次等待时限" in item for item in result.attrs["attempts"]) == 5
    assert slots.acquire(blocking=False)
    assert not slots.acquire(blocking=False)
    in_flight.set_result(frame)
    assert slots.acquire(blocking=False)


@pytest.mark.parametrize(("statement", "prefix"), [("profit", "lrb"), ("cash", "xjllb")])
def test_recent_financial_statement_limits_dates_and_rejects_identity_mismatch(statement, prefix):
    import re

    nodes = [node for node in ast.parse(SOURCE).body
             if isinstance(node, ast.FunctionDef)
             and node.name in {"recent_financial_statement", "finance_source"}]
    requested = []
    report_days = ["2026-09-30", "2026-06-30", "2026-03-31",
                   "2025-12-31", "2025-09-30", "2025-06-30"]
    row = {"SECURITY_CODE": "600519", "REPORT_DATE": report_days[0]}

    def fake_get(label, url, params, encoding=None):
        if url.endswith("/Index"):
            assert params["code"] == "sh600519"
            return '<input id="hidctype" value="4">'
        if url.endswith(f"/{prefix}DateAjaxNew"):
            return {"data": [{"REPORT_DATE": day} for day in reversed(report_days)]}
        assert url.endswith(f"/{prefix}AjaxNew")
        requested.append(params)
        return {"data": [row.copy()]}

    namespace = {"pd": pd, "re": re, "direct_get": fake_get,
                 "finance_normalize": lambda frame: frame}
    exec(compile(ast.Module(body=nodes, type_ignores=[]), "finance_source", "exec"), namespace)
    fetch = namespace["finance_source"]
    assert not fetch("600519", "recent_financial_statement", {"symbol": "SH600519", "statement": statement}).empty
    assert requested[0]["dates"].split(",") == report_days[:5]
    assert requested[0]["reportType"] == "1"
    row["SECURITY_CODE"] = "603773"
    with pytest.raises(ValueError, match="证券代码"):
        fetch("600519", "recent_financial_statement", {"symbol": "SH600519", "statement": statement})
    row.update(SECURITY_CODE="600519", REPORT_DATE=report_days[-1])
    with pytest.raises(ValueError, match="报告期"):
        fetch("600519", "recent_financial_statement", {"symbol": "SH600519", "statement": statement})
