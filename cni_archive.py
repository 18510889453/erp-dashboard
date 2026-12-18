"""Daily public CNI observations. Only the scheduled job writes the archive."""
from datetime import date, datetime
import json
import math
from pathlib import Path
import sys
from urllib.request import Request, urlopen
from zoneinfo import ZoneInfo

SHANGHAI = ZoneInfo("Asia/Shanghai")
CNI = "https://www.cnindex.com.cn/index/"
SINA = ("https://money.finance.sina.com.cn/quotes_service/api/json_v2.php/"
        "CN_MarketData.getKLineData?symbol=sz399673&scale=240&ma=no&datalen=20")
ARCHIVE_URL = "https://raw.githubusercontent.com/18510889453/erp-dashboard/refs/heads/data/cni-history/399673.json"


def read_json(url, timeout=18):
    with urlopen(Request(url, headers={"User-Agent": "Mozilla/5.0"}), timeout=timeout) as response:
        return json.loads(response.read(2_000_000))


def positive(value):
    return type(value) in (int, float) and math.isfinite(value) and value > 0


def verify(document):
    if document["identity"] != "idx:399673" or document["source"] != "cnindex/running/peDynamic":
        raise ValueError("国证归档身份或估值口径错误")
    rows = document["rows"]
    previous = date.min
    for row in rows:
        day = date.fromisoformat(row["date"])
        if day <= previous or day.weekday() >= 5 or day > datetime.now(SHANGHAI).date():
            raise ValueError("归档日期重复、乱序或无效")
        if not all(positive(row[key]) for key in ("close", "pe")):
            raise ValueError("收盘点位或滚动PE无效")
        for key in ("static_pe", "pb"):
            if row.get(key) is not None and not positive(row[key]):
                raise ValueError("辅助估值字段无效")
        previous = day
    return rows


def collect():
    before = read_json(CNI + "queryDay")
    data = read_json(CNI + "running?type=0")
    after = read_json(CNI + "queryDay")
    if any(reply["code"] != 200 for reply in (before, data, after)):
        raise ValueError("国证请求失败")
    if before["data"] != after["data"] or type(before["data"]) is not int:
        raise ValueError("跨日更新中")
    day = datetime.fromtimestamp(before["data"] / 1000, SHANGHAI).date()
    now = datetime.now(SHANGHAI)
    if day == now.date() and now.hour < 15:
        raise ValueError("交易尚未结束")
    matches = [r for r in data["data"] if str(r["indexcode"]) == "399673"]
    if len(matches) != 1 or matches[0]["indexname"] != "创业板50":
        raise ValueError("指数身份不符")
    row = matches[0]
    prices = [r for r in read_json(SINA) if r["day"] == day.isoformat()]
    if len(prices) != 1 or not math.isclose(float(prices[0]["close"]), row["closeingPoint"],
                                            rel_tol=0, abs_tol=.0051):
        raise ValueError("同日收盘点位不符")
    return dict(date=day.isoformat(), close=row["closeingPoint"], pe=row["peDynamic"],
                static_pe=row.get("peStatic"), pb=row.get("pb"))


def update(path):
    document = json.loads(path.read_text(encoding="utf-8"))
    rows = verify(document)
    item = collect()
    if rows and item["date"] == rows[-1]["date"]:
        if item != rows[-1]:
            raise ValueError("同日数据发生修订，保留原始值待复核")
        print("Already archived", item["date"])
        return
    rows.append(item)
    verify(document)
    temp = path.with_suffix(".tmp")
    temp.write_text(json.dumps(document, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    temp.replace(path)
    print("Archived", item["date"])


if __name__ == "__main__":
    update(Path(sys.argv[1]))
