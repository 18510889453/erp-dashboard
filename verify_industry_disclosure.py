"""Review-only extraction from official 招商银行 / 中国平安 A-share PDFs."""

import argparse
import re
import subprocess
from decimal import Decimal


ENTITIES = ("平安寿险", "平安产险", "平安养老险", "平安健康险")
RATIO = r"(\d+\.\d+)"
BANK_METRICS = ("核心一级资本充足率", "一级资本充足率", "资本充足率")


def bank_rows(text):
    compact = re.sub(r"\s+", "", text)
    rows = []
    for method in ("高级法", "权重法"):
        heading = f"本集团{method}下"
        values = r"分别为" + RATIO + r"%[、，]" + RATIO + r"%[、，和]" + RATIO + "%"
        inline = "%[、，]".join(metric + RATIO for metric in BANK_METRICS) + "%"
        combined = r"核心一级资本充足率[、，]一级资本充足率和资本充足率" + values
        matches = set(re.findall(heading + inline, compact) + re.findall(heading + combined, compact))
        if len(matches) != 1:
            raise ValueError(f"集团{method}资本充足率缺失或有冲突")
        rows.append((f"集团{method}", *next(iter(matches))))
    return rows


def insurance_rows(text, interim):
    core = r"(?m)^\s*核心偿付能力充足率[（(]%[）)]\s+([^\n]+)"
    combined = core + r"\n\s*综合偿付能力充足率[（(]%[）)]\s+([^\n]+)"

    def table_at(anchor, width):
        blocks = list(re.finditer(anchor, text, re.M))
        pairs = set()
        for block in blocks:
            pair = re.search(combined, text[block.end():block.end()+2200])
            if pair:
                values = tuple(tuple(re.findall(RATIO, s)) for s in pair.groups())
                if tuple(map(len, values)) == (width, width):
                    pairs.add(values)
        if len(pairs) != 1:
            raise ValueError("保险偿付能力表缺失、列数不符或有冲突")
        return next(iter(pairs))

    if interim:
        core_values, total_values = table_at(r"^\s*平安寿险 +平安养老险 +平安健康险\s*$", 6)
        property_core, property_total = table_at(
            r"截至\s*\d{4}\s*年\s*6\s*月\s*30\s*日，平安产险的核心偿付能力充足率", 2
        )
        return [
            (ENTITIES[0], core_values[0], total_values[0]),
            (ENTITIES[1], property_core[0], property_total[0]),
            (ENTITIES[2], core_values[2], total_values[2]),
            (ENTITIES[3], core_values[4], total_values[4]),
        ]
    core_values, total_values = table_at(
        r"^\s*\d{4}\s*年\s*9\s*月\s*30\s*日 +平安寿险 +平安产险 +平安养老险 +平安健康险\s*$", 4
    )
    return list(zip(ENTITIES, core_values, total_values))


def extract(pdf, code, period):
    text = subprocess.run(
        ["pdftotext", "-layout", str(pdf), "-"], check=True, capture_output=True,
        encoding="utf-8", timeout=30,
    ).stdout
    year, month, _ = period.split("-")
    interim = month == "06"
    name = {"600036": "招商银行股份有限公司", "601318": "中国平安保险（集团）股份有限公司"}[code]
    title = re.sub(r"\s+", "", text[:16000])
    report = "半年度报告" if interim else "第三季度报告"
    year_zh = year.translate(str.maketrans("0123456789", "零一二三四五六七八九"))
    titles = (year + "年" + report, year_zh + "年中报") if interim else (year + "年" + report,)
    if name not in title or not any(candidate in title for candidate in titles):
        raise ValueError("公司、报告年份或报告类型不符")
    return bank_rows(text) if code == "600036" else insurance_rows(text, interim)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("pdf")
    parser.add_argument("code", choices=("600036", "601318"))
    parser.add_argument("period", help="YYYY-06-30 或 YYYY-09-30")
    args = parser.parse_args()
    if not re.fullmatch(r"\d{4}-(?:06|09)-30", args.period):
        parser.error("仅支持中报和三季报")
    for entity, *values in extract(args.pdf, args.code, args.period):
        print(entity, *(f"{Decimal(value)}%" for value in values), sep="\t")
