import pandas as pd
import pytest

import backup_sources as sources


def test_tushare_rejects_wrong_security(monkeypatch):
    class Response:
        def raise_for_status(self):
            pass

        def json(self):
            return {"code": 0, "data": {"fields": ["ts_code", "close"],
                                        "items": [["588080.SH", 1.2]]}}

    monkeypatch.setenv("TUSHARE_TOKEN", "fixture")
    monkeypatch.setattr(sources.requests, "post", lambda *args, **kwargs: Response())
    with pytest.raises(ValueError, match="身份不一致"):
        sources.tushare("fund_daily", "588170.SH", ["ts_code", "close"])


def test_financials_preserve_negative_cash_and_require_disclosure(monkeypatch):
    columns = list(sources.FIN_COLUMNS["cashflow"])
    fixture = pd.DataFrame(
        [["603773.SH", "20260930", "20261030", "1", "1", -123, 1, 2],
         ["603773.SH", "20260630", None, "1", "1", 900, 1, 2],
         ["603773.SH", "20260331", "20260430", "6", "1", 900, 1, 2]],
        columns=["ts_code", "end_date", "f_ann_date", "report_type", "comp_type", *columns],
    )
    monkeypatch.setattr(sources, "tushare", lambda *args, **kwargs: fixture)
    frame = sources.financial_statement("603773", "cashflow")
    assert frame.NOTICE_DATE.tolist() == ["20261030"]
    assert frame.NETCASH_OPERATE.tolist() == [-123]


def test_baostock_rejects_adjusted_data(monkeypatch):
    class Process:
        stdout = 'BAOSTOCK_DATA=[["2026-11-30","sh.600519","1490","2"]]'

    monkeypatch.setattr(sources.subprocess, "run", lambda *args, **kwargs: Process())
    with pytest.raises(ValueError, match="复权口径"):
        sources.baostock_daily("600519", "2026-11-01", "2026-11-30")


def test_ricequant_rejects_wrong_etf(monkeypatch):
    frame = pd.DataFrame({"order_book_id": ["588080.XSHG"],
                          "date": ["2026-12-03T00:00:00"], "close": [1.2]})
    monkeypatch.setattr(sources, "sdk_query", lambda *args: frame)
    with pytest.raises(ValueError, match="身份不符"):
        sources.ricequant_etf_daily("588170", "20261201", "20261204")


def test_joinquant_rejects_future_disclosure(monkeypatch):
    frame = pd.DataFrame({"code": ["600519.XSHG"], "pubDate": ["2026-10-31"],
                          "statDate": ["2026-09-30"], "operating_revenue": [12],
                          "net_profit": [-1]})
    monkeypatch.setattr(sources, "sdk_query", lambda *args: frame)
    with pytest.raises(ValueError, match="核验时点"):
        sources.joinquant_income_at("600519", "2026-10-30")
    report = sources.joinquant_income_at("600519", "2026-10-31")
    assert report["单季合并净利润（元）"].tolist() == [-1]


def test_chinamoney_keeps_ten_year_maturity_rate(monkeypatch):
    from datetime import date

    class Response:
        def raise_for_status(self):
            pass

        def json(self):
            return {"data": {"pageTotal": 1}, "records": [
                {"newDateValueCN": "2026-12-03", "yearTermStr": "10.00",
                 "maturityYieldStr": "1.56", "currentYieldStr": "1.60"},
                {"newDateValueCN": "2026-12-03", "yearTermStr": "7.00",
                 "maturityYieldStr": "1.40"},
            ]}

    monkeypatch.setattr(sources.requests, "get", lambda *args, **kwargs: Response())
    result = sources.chinamoney_10y(date(2026, 12, 1), date(2026, 12, 4))
    assert result["中国货币网到期收益率（%）"].tolist() == [1.56]
