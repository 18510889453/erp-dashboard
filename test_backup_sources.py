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
