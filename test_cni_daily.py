"""Exercise the production fallback without starting the Streamlit page."""
import ast
import json
import time
import sqlite3
from contextlib import closing
from io import StringIO
from pathlib import Path
from unittest.mock import MagicMock

import numpy as np
import pandas as pd
import pytest




@pytest.fixture
def daily(tmp_path):
    source = ast.parse(Path(__file__).with_name("app.py").read_text())
    names = {"combine", "batch_metrics", "quality_status", "cni_daily_quote", "checked_cni_quote", "show_cni_daily",
             "snapshot", "db_connect", "db_write", "db_read", "storage_note", "date_label"}
    functions = [node for node in source.body if isinstance(node, ast.FunctionDef) and node.name in names]
    for node in functions:
        if node.name == 'cni_daily_quote':
            node.decorator_list = []
    day = pd.Timestamp("2026-12-17")
    prices = pd.DataFrame({"close": [2336.208]}, index=[day])
    prices.attrs["dataset_identity"] = "idx:399673"
    row = dict(indexcode="399673", indexname="创业板50", closeingPoint=2336.2086, peDynamic=20.5185)
    def get(label, url, params=None):
        return {"code": 200, "data": 1797436800000 if url.endswith("queryDay") else [row]}
    env = dict(globals(), archived_cni_rows=lambda: [], st=MagicMock(), direct_get=get, DB_PATH=tmp_path/"test.db",
               daily_cutoff=lambda: day + pd.Timedelta(days=1), expected_weekday=lambda: day,
               bond=lambda: pd.DataFrame({"date":[day], "bond":[1.4908]}))
    exec(compile(ast.Module(body=functions, type_ignores=[]), "app.py", "exec"), env)
    return env, prices, row


def test_same_day_and_outage(daily):
    env, prices, row = daily
    env["show_cni_daily"](prices)
    env["st"].metric.assert_any_call("单日 ERP", f"{100/20.5185-1.4908:.4f}%")
    env["direct_get"] = MagicMock(side_effect=RuntimeError("offline"))
    env["show_cni_daily"](prices)
    assert "历史快照" in env["st"].warning.call_args.args[0]


@pytest.mark.parametrize("field,value", [("indexname","创业板指"), ("indexcode","399006"),
                                        ("closeingPoint",2200), ("peDynamic",0), ("peDynamic",np.inf)])
def test_reject_invalid_quote(daily, field, value):
    env, prices, row = daily
    row[field] = value
    with pytest.raises(ValueError):
        env["show_cni_daily"](prices)
    env["st"].metric.assert_not_called()


def test_no_prior_day_bond(daily):
    env, prices, _ = daily
    env["bond"] = lambda: pd.DataFrame({"date":[pd.Timestamp("2026-12-16")], "bond":[1.5018]})
    env["show_cni_daily"](prices)
    env["st"].metric.assert_called_once_with("滚动市盈率", "20.5185 倍")


def test_date_rollover(daily):
    env, prices, row = daily
    env["direct_get"] = MagicMock(side_effect=[dict(code=200, data=v) for v in
                                             (1797436800000, [row], 1797523200000)])
    with pytest.raises(ValueError, match="更新中"):
        env["show_cni_daily"](prices)


@pytest.mark.parametrize("pe,rate,status", [
    (-23.93758128,1.4908,"亏损"), (np.nan,1.4908,"过期ERP（当日PE"),
    (20,np.nan,"过期ERP（缺同日国债"), (20,1.4908,"未独立核验")])
def test_batch_metrics(daily, pe, rate, status):
    env, prices, _ = daily
    dates = prices.index
    values = env["combine"](prices.rename_axis("date").reset_index(),
                            pd.DataFrame({"date":dates,"pe":[pe]}),
                            pd.DataFrame({"date":dates,"bond":[rate]}))
    metrics = env["batch_metrics"](values)
    assert metrics["状态"].startswith(status)
    if pe < 0:
        assert metrics["当日PE"] == pe
        assert metrics["亏损收益率差"] == pytest.approx(100 / pe - rate)
        assert pd.isna(values.erp.iloc[0])
    else:
        assert pd.isna(metrics["亏损收益率差"])


def test_only_export_is_fragment():
    tree = ast.parse(Path(__file__).with_name("app.py").read_text())
    functions = {node.name: node for node in tree.body if isinstance(node, ast.FunctionDef)}
    assert not functions["batch_metrics"].decorator_list
    assert [ast.unparse(d) for d in functions["batch_export"].decorator_list] == ["st.fragment"]


def test_archive_restores_missing_day(daily):
    env, prices, row = daily
    prices.loc[pd.Timestamp("2026-12-04")] = 2331.877
    env["archived_cni_rows"] = lambda: [dict(date="2026-12-04", close=2331.8769, pe=20.2847)]
    env["show_cni_daily"](prices.sort_index())
    assert env["db_read"]("idx:399673:cni:ttm:v1")[0].pe.tolist() == [20.2847,20.5185]


def test_archive_rejects_repeated_days_and_wrong_identity():
    from cni_archive import verify
    row = dict(date="2026-12-04", close=2331.8769, pe=20.2847)
    doc = dict(identity="idx:399673", source="cnindex/running/peDynamic", rows=[row,row])
    with pytest.raises(ValueError):
        verify(doc)
    with pytest.raises(ValueError):
        verify(dict(doc, rows=[row], identity="idx:399006"))
