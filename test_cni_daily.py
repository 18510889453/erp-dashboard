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

from engine import combine


@pytest.fixture
def daily(tmp_path):
    source = ast.parse(Path(__file__).with_name("app.py").read_text())
    names = {"cni_daily_quote", "checked_cni_quote", "show_cni_daily",
             "snapshot", "db_connect", "db_write", "db_read", "storage_note", "date_label"}
    functions = [node for node in source.body if isinstance(node, ast.FunctionDef) and node.name in names]
    for node in functions:
        node.decorator_list = []
    day = pd.Timestamp("2026-12-17")
    prices = pd.DataFrame({"close": [2336.208]}, index=[day])
    prices.attrs["dataset_identity"] = "idx:399673"
    row = dict(indexcode="399673", indexname="创业板50", closeingPoint=2336.2086, peDynamic=20.5185)
    def get(label, url, params=None):
        return {"code": 200, "data": 1797436800000 if url.endswith("queryDay") else [row]}
    env = dict(globals(), st=MagicMock(), direct_get=get, DB_PATH=tmp_path/"test.db",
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
