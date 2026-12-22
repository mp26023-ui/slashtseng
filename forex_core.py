#!/usr/bin/env python3
"""FOREX 云端更新核心逻辑。

严格复刻本地的 update_forex.ps1 / export_csv.ps1 / chart_top2_48h.ps1：
- Yahoo Finance 1h K 线抓取（5 个货币对）
- 4H 聚合（UTC 4 小时桶）/ 1H 原始小时
- 表格结构 A..BR 完全一致（H/M/R/W/AB 平均价、AC..AV 20 个交叉汇率、AW..BP 20 个斜率、BQ/BR）
- CSV 导出（近 100 行）
- 1H 斜率前二名组合的双 Y 轴近 48 小时折线图 + 数据 xlsx
"""
from __future__ import annotations

import math
import time
from datetime import datetime, time as dt_time, timezone
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path
from urllib.parse import quote

import requests

BASE_DATE = datetime(1899, 12, 30)
START_ROW = 7

SYMBOLS = [
    ("EURGBP=X", "EUR/GBP", (4, 5, 6, 7, 8)),
    ("EURUSD=X", "EUR/USD", (9, 10, 11, 12, 13)),
    ("EURCHF=X", "EUR/CHF", (14, 15, 16, 17, 18)),
    ("EURJPY=X", "EUR/JPY", (19, 20, 21, 22, 23)),
    ("EURCAD=X", "EUR/CAD", (24, 25, 26, 27, 28)),
]

# 货币 -> 平均价列号（1 基）/ 列字母
CURRENCY_AVG_COL = {"GBP": 8, "USD": 13, "CHF": 18, "JPY": 23, "CAD": 28}

# 20 个交叉汇率：名称, 计算表达式（h=H, m=M, r=R, w=W, ab=AB）
CROSS_DEFS = [
    ("GBP/USD", lambda h, m, r, w, ab: h / m),
    ("GBP/CHF", lambda h, m, r, w, ab: h / r),
    ("GBP/JPY", lambda h, m, r, w, ab: h / w * 100),
    ("GBP/CAD", lambda h, m, r, w, ab: h / ab),
    ("USD/GBP", lambda h, m, r, w, ab: m / h),
    ("USD/CHF", lambda h, m, r, w, ab: m / r),
    ("USD/JPY", lambda h, m, r, w, ab: m / w * 100),
    ("USD/CAD", lambda h, m, r, w, ab: m / ab),
    ("CHF/GBP", lambda h, m, r, w, ab: r / h),
    ("CHF/USD", lambda h, m, r, w, ab: r / m),
    ("CHF/JPY", lambda h, m, r, w, ab: r / w * 100),
    ("CHF/CAD", lambda h, m, r, w, ab: r / ab),
    ("JPY/GBP", lambda h, m, r, w, ab: w / h / 100),
    ("JPY/USD", lambda h, m, r, w, ab: w / m / 100),
    ("JPY/CHF", lambda h, m, r, w, ab: w / r / 100),
    ("JPY/CAD", lambda h, m, r, w, ab: w / ab),
    ("CAD/GBP", lambda h, m, r, w, ab: ab / h),
    ("CAD/USD", lambda h, m, r, w, ab: ab / m),
    ("CAD/CHF", lambda h, m, r, w, ab: ab / r),
    ("CAD/JPY", lambda h, m, r, w, ab: ab / w * 100),
]
CROSS_NAMES = [n for n, _ in CROSS_DEFS]

# 交叉汇率 Excel 公式（行号占位 {r}）
CROSS_FORMULAS = [
    "=H{r}/M{r}",
    "=H{r}/R{r}",
    "=H{r}/W{r}*100",
    "=H{r}/AB{r}",
    "=M{r}/H{r}",
    "=M{r}/R{r}",
    "=M{r}/W{r}*100",
    "=M{r}/AB{r}",
    "=R{r}/H{r}",
    "=R{r}/M{r}",
    "=R{r}/W{r}*100",
    "=R{r}/AB{r}",
    "=W{r}/H{r}/100",
    "=W{r}/M{r}/100",
    "=W{r}/R{r}/100",
    "=W{r}/AB{r}",
    "=AB{r}/H{r}",
    "=AB{r}/M{r}",
    "=AB{r}/R{r}",
    "=AB{r}/W{r}*100",
]

# 斜率口径：4H 偏移 5（第 7 行起），1H 偏移 23（第 25 行起）
SLOPE_OFFSET = {"4h": 5, "1h": 23}
SLOPE_START_ROW = {"4h": 7, "1h": 25}

HEADERS = (
    ["序号", "DATE", "TIME"]
    + [
        f"{pair}-{suffix}"
        for _, pair, _ in SYMBOLS
        for suffix in ("O", "H", "L", "C", "平均")
    ]
    + CROSS_NAMES
    + [f"{name}-斜率" for name in CROSS_NAMES]
    + ["斜率最大商品", "斜率最小商品"]
)

YH_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/120.0 Safari/537.36"
    ),
    "Accept": "application/json",
}


# ---------------------------------------------------------------------------
# 抓取
# ---------------------------------------------------------------------------
def fetch_chart(symbol: str, timeout: int = 60, retries: int = 6, retry_sleep: int = 4) -> dict:
    enc = quote(symbol, safe="")
    last_err = None
    for attempt in range(retries):
        host = "query1" if attempt % 2 == 0 else "query2"
        url = f"https://{host}.finance.yahoo.com/v8/finance/chart/{enc}?interval=1h&range=3mo"
        try:
            resp = requests.get(url, headers=YH_HEADERS, timeout=timeout)
            resp.raise_for_status()
            data = resp.json()
            results = (data.get("chart") or {}).get("result")
            if results and results[0].get("timestamp"):
                return results[0]
            last_err = RuntimeError("empty chart result")
        except Exception as exc:  # noqa: BLE001
            last_err = exc
        time.sleep(retry_sleep)
    raise RuntimeError(f"Yahoo fetch failed: {symbol} ({last_err})")


def fetch_raw(sleep_seconds: float = 2.0) -> dict:
    """抓取 5 个货币对的原始 1h K 线，返回 {symbol: [(utc_dt, o, h, l, c), ...]}。"""
    raw = {}
    for symbol, _, _ in SYMBOLS:
        if sleep_seconds:
            time.sleep(sleep_seconds)
        res = fetch_chart(symbol)
        ts = res["timestamp"]
        quote0 = res["indicators"]["quote"][0]
        bars = []
        for i in range(len(ts)):
            o = quote0["open"][i]
            h = quote0["high"][i]
            l = quote0["low"][i]
            c = quote0["close"][i]
            if o is None or h is None or l is None or c is None:
                continue
            dto = datetime.fromtimestamp(int(ts[i]), tz=timezone.utc).replace(tzinfo=None)
            bars.append((dto, float(o), float(h), float(l), float(c)))
        raw[symbol] = bars
    return raw


def aggregate(raw: dict, granularity: str) -> tuple[dict, list[str]]:
    """按 granularity 聚合：1h 取原始小时，4h 聚合成 UTC 4 小时桶。"""
    series = {}
    for symbol, _, _ in SYMBOLS:
        g = {}
        for dto, o, h, l, c in raw[symbol]:
            hour_start = dto.replace(minute=0, second=0, microsecond=0)
            if granularity == "4h":
                bucket = hour_start.replace(hour=(hour_start.hour // 4) * 4)
            else:
                bucket = hour_start
            key = bucket.strftime("%Y-%m-%d %H:%M")
            if key not in g:
                g[key] = {"hour": bucket.hour, "o": o, "h": h, "l": l, "c": c}
            elif granularity == "4h":
                x = g[key]
                if h > x["h"]:
                    x["h"] = h
                if l < x["l"]:
                    x["l"] = l
                x["c"] = c
        series[symbol] = g

    keys = sorted(set.intersection(*(set(series[s].keys()) for s, _, _ in SYMBOLS)))
    return series, keys


# ---------------------------------------------------------------------------
# 计算
# ---------------------------------------------------------------------------
def _round_half_away(value: float, ndigits: int) -> float:
    """与 .NET Math.Round(Default=ToEven) 一致的银行家舍入，按 6 位小数的实际口径。"""
    return round(value, ndigits)


def build_table(granularity: str, series: dict, keys: list[str]) -> dict:
    n = len(keys)
    if n < 12:
        raise RuntimeError(f"not enough bars: {n}")
    last_row = n + 1
    offset = SLOPE_OFFSET[granularity]
    slope_start_row = SLOPE_START_ROW[granularity]

    rows = []
    for idx, key in enumerate(keys):
        dt = datetime.strptime(key, "%Y-%m-%d %H:%M")
        r = idx + 2
        ohlc = {}
        for symbol, _, cols in SYMBOLS:
            b = series[symbol][key]
            ohlc[symbol] = (
                _round_half_away(b["o"], 6),
                _round_half_away(b["h"], 6),
                _round_half_away(b["l"], 6),
                _round_half_away(b["c"], 6),
            )

        def avg_of(symbol: str) -> float:
            vals = ohlc[symbol]
            return (vals[0] + vals[1] + vals[2] + vals[3]) / 4.0

        h = avg_of("EURGBP=X")
        m = avg_of("EURUSD=X")
        r_avg = avg_of("EURCHF=X")
        w = avg_of("EURJPY=X")
        ab = avg_of("EURCAD=X")
        avgs = {"GBP": h, "USD": m, "CHF": r_avg, "JPY": w, "CAD": ab}

        cross = {}
        for name, fn in CROSS_DEFS:
            try:
                cross[name] = fn(h, m, r_avg, w, ab)
            except ZeroDivisionError:
                cross[name] = None

        rows.append(
            {
                "row": r,
                "serial": (dt - BASE_DATE).days,
                "dt": dt,
                "key": key,
                "ohlc": ohlc,
                "avgs": avgs,
                "cross": cross,
                "slopes": None,
                "bq": "",
                "br": "",
            }
        )

    # 斜率：第 r 行 = (第 r-offset 行 - 第 r 行) / 第 r 行
    for idx, row in enumerate(rows):
        r = row["row"]
        if r < slope_start_row:
            row["slopes"] = [None] * len(CROSS_DEFS)
            row["bq"] = ""
            row["br"] = ""
            continue
        prev_idx = idx - offset
        slopes = []
        for name in CROSS_NAMES:
            cur = row["cross"].get(name)
            prev = rows[prev_idx]["cross"].get(name) if prev_idx >= 0 else None
            if cur is None or prev is None or cur == 0:
                slopes.append(None)
            else:
                slopes.append((prev - cur) / cur)
        row["slopes"] = slopes
        valid = [(j, s) for j, s in enumerate(slopes) if s is not None]
        if valid:
            max_j, _ = max(valid, key=lambda t: t[1])
            min_j, _ = min(valid, key=lambda t: t[1])
            row["bq"] = CROSS_NAMES[max_j]
            row["br"] = CROSS_NAMES[min_j]
        else:
            row["bq"] = ""
            row["br"] = ""

    return {
        "granularity": granularity,
        "n": n,
        "rows": rows,
        "last_row": last_row,
        "first_key": keys[0],
        "last_key": keys[-1],
        "slope_offset": offset,
        "slope_start_row": slope_start_row,
    }


def make_report(table: dict, prev: dict | None) -> dict:
    """生成与 update_forex.ps1 相同字段的 report/state，并补充 Top/Bottom 明细。"""
    rows = table["rows"]
    last = rows[-1]
    last_row = table["last_row"]
    gran = table["granularity"]
    start_row = SLOPE_START_ROW[gran]

    if gran == "4h":
        rows4h = max(0, last_row - start_row + 1)
        rows1h = 0
    else:
        boundary_row = 2
        one_start = max(boundary_row, start_row + 18)
        rows4h = 0
        rows1h = max(0, last_row - one_start + 1)

    def r5(v: float) -> float:
        return round(v, 5)

    report = {
        "bars": table["n"],
        "firstKey": table["first_key"],
        "lastKey": table["last_key"],
        "lastTime": last["dt"].strftime("%Y.%m.%d %H:%M"),
        "EUR/GBP": r5(last["ohlc"]["EURGBP=X"][3]),
        "EUR/USD": r5(last["ohlc"]["EURUSD=X"][3]),
        "EUR/CHF": r5(last["ohlc"]["EURCHF=X"][3]),
        "EUR/JPY": r5(last["ohlc"]["EURJPY=X"][3]),
        "EUR/CAD": r5(last["ohlc"]["EURCAD=X"][3]),
        "BQ": last["bq"],
        "BR": last["br"],
        "rows4h": rows4h,
        "rows1h": rows1h,
    }

    slope_pairs = [(n, s) for n, s in zip(CROSS_NAMES, last["slopes"]) if s is not None]
    if slope_pairs:
        max_s = max(s for _, s in slope_pairs)
        min_s = min(s for _, s in slope_pairs)
    else:
        max_s = min_s = None
    report["maxSlope"] = round(max_s, 6) if max_s is not None else None
    report["minSlope"] = round(min_s, 6) if min_s is not None else None

    if prev is None or not isinstance(prev, dict) or not prev.get("lastTime"):
        report["COMBO_CHANGED"] = "FIRST_RUN"
    else:
        report["prevTime"] = str(prev.get("lastTime", ""))
        report["prevBQ"] = str(prev.get("BQ", ""))
        report["prevBR"] = str(prev.get("BR", ""))
        changed = (prev.get("BQ") != report["BQ"]) or (prev.get("BR") != report["BR"])
        report["COMBO_CHANGED"] = "YES" if changed else "NO"

    # 附加给汇报用的明细（不写入 state JSON）
    ranked = sorted(slope_pairs, key=lambda t: t[1], reverse=True)
    report["_top"] = [{"name": n, "slope": round(s, 6)} for n, s in ranked[:2]]
    report["_bottom"] = [{"name": n, "slope": round(s, 6)} for n, s in ranked[-2:][::-1]]
    report["_slope_pairs"] = [{"name": n, "slope": s} for n, s in slope_pairs]
    return report


def state_from_report(report: dict) -> dict:
    """只保留与原 PowerShell state 文件相同的字段。"""
    keys = [
        "bars",
        "firstKey",
        "lastKey",
        "lastTime",
        "EUR/GBP",
        "EUR/USD",
        "EUR/CHF",
        "EUR/JPY",
        "EUR/CAD",
        "BQ",
        "BR",
        "rows4h",
        "rows1h",
        "maxSlope",
        "minSlope",
        "prevTime",
        "prevBQ",
        "prevBR",
        "COMBO_CHANGED",
    ]
    return {k: report[k] for k in keys if k in report}


# ---------------------------------------------------------------------------
# xlsx 写出（openpyxl）
# ---------------------------------------------------------------------------
def write_xlsx(table: dict, out_path: str | Path) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "FOREX_4H"

    bold = Font(name="等线", size=11, bold=True)
    normal = Font(name="等线", size=11)

    for c, title in enumerate(HEADERS, start=1):
        cell = ws.cell(row=1, column=c, value=title)
        cell.font = bold

    gran = table["granularity"]
    offset = SLOPE_OFFSET[gran]
    start_row = SLOPE_START_ROW[gran]
    abs_max = f"$AW$1:$BP$1"
    for row in table["rows"]:
        r = row["row"]
        ws.cell(row=r, column=1, value=r - 1).font = normal
        b = ws.cell(row=r, column=2, value=row["dt"].replace(hour=0, minute=0, second=0))
        b.number_format = "yyyy.mm.dd"
        b.font = normal
        c = ws.cell(row=r, column=3, value=dt_time(row["dt"].hour, 0))
        c.number_format = "h:mm"
        c.font = normal

        for symbol, _, cols in SYMBOLS:
            c0 = cols[0]
            vals = row["ohlc"][symbol]
            for k in range(4):
                cell = ws.cell(row=r, column=c0 + k, value=vals[k])
                cell.number_format = "0.00000"
                cell.font = normal
            l1 = get_column_letter(c0)
            l2 = get_column_letter(c0 + 3)
            cell = ws.cell(row=r, column=c0 + 4, value=f"=AVERAGE({l1}{r}:{l2}{r})")
            cell.number_format = "0.00000"
            cell.font = normal

        for j, tmpl in enumerate(CROSS_FORMULAS):
            cell = ws.cell(row=r, column=29 + j, value=tmpl.format(r=r))
            cell.font = normal

        for j in range(20):
            s_col = 49 + j
            cell = ws.cell(row=r, column=s_col)
            if r >= start_row:
                cl = get_column_letter(29 + j)
                cell.value = f'=IFERROR(({cl}{r - offset}-{cl}{r})/{cl}{r},"")'
            cell.number_format = "0.000%"
            cell.font = normal

        bq_tpl = (
            '=IFERROR(SUBSTITUTE(INDEX({rng1},MATCH(MAX({l}%d:{m}%d),{l}%d:{m}%d,0)),"-斜率",""),"")'
            % (r, r, r, r)
        ).replace("{rng1}", abs_max).replace("{l}", "$AW").replace("{m}", "$BP")
        br_tpl = bq_tpl.replace("MAX(", "MIN(")
        ws.cell(row=r, column=69, value=bq_tpl).font = normal
        ws.cell(row=r, column=70, value=br_tpl).font = normal

    # 汇总行：数据末行 +2 最高斜率、+3 最低斜率
    last_row = table["last_row"]
    max_row = last_row + 2
    min_row = last_row + 3
    ws.cell(row=max_row, column=1, value="最高斜率").font = normal
    ws.cell(row=min_row, column=1, value="最低斜率").font = normal
    for j in range(20):
        col = get_column_letter(49 + j)
        c1 = ws.cell(row=max_row, column=49 + j, value=f"=MAX({col}${start_row}:{col}${last_row})")
        c1.number_format = "0.000%"
        c1.font = normal
        c2 = ws.cell(row=min_row, column=49 + j, value=f"=MIN({col}${start_row}:{col}${last_row})")
        c2.number_format = "0.000%"
        c2.font = normal

    widths = {
        "B": 11.0,
        "D": 9.25,
        "I": 9.25,
        "N": 9.25,
        "S": 9.83,
        "X": 11.58,
        "AC": 11.75,
        "AE": 11.75,
        "AN": 11.75,
        "AW": 9.33,
    }
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


# ---------------------------------------------------------------------------
# CSV 导出（近 100 行，复刻 export_csv.ps1）
# ---------------------------------------------------------------------------
def _fmt_ps(value: float, decimals: int) -> str:
    """复刻 .NET double.ToString("0.00000")：中点远离零的十进制半入。"""
    quant = Decimal(1).scaleb(-decimals)
    d = Decimal(repr(float(value))).quantize(quant, rounding=ROUND_HALF_UP)
    return f"{d:.{decimals}f}"


def write_csv(table: dict, out_path: str | Path, n: int = 100) -> int:
    rows = table["rows"]
    last_row = len(rows) + 1
    start_row_num = max(2, last_row - n + 1)
    start_idx = start_row_num - 2
    selected = rows[start_idx:]

    header = ["日期", "时间"]
    for _, pair, _ in SYMBOLS:
        header += [f"{pair}-开", f"{pair}-高", f"{pair}-低", f"{pair}-收"]
    for name in CROSS_NAMES:
        header.append(f"{name}斜率")
    header += ["斜率最大商品", "斜率最小商品"]

    lines = [",".join(header)]
    for row in selected:
        line = [row["dt"].strftime("%Y-%m-%d"), f"{row['dt'].hour:02d}:00"]
        for symbol, _, _ in SYMBOLS:
            for v in row["ohlc"][symbol]:
                line.append("" if v is None else _fmt_ps(v, 5))
        for s in row["slopes"]:
            line.append("" if s is None else _fmt_ps(s, 6))
        line.append(row["bq"] or "")
        line.append(row["br"] or "")
        lines.append(",".join(line))

    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with open(out_path, "w", encoding="utf-8-sig", newline="") as f:
        f.write("\r\n".join(lines) + "\r\n")
    return len(selected)


# ---------------------------------------------------------------------------
# Top1/Top2 折线图（复刻 chart_top2_48h.ps1）
# ---------------------------------------------------------------------------
def _pick_cjk_font() -> str | None:
    from matplotlib import font_manager

    candidates = [
        "Microsoft YaHei",
        "SimHei",
        "Noto Sans CJK SC",
        "Noto Sans SC",
        "WenQuanYi Zen Hei",
        "Source Han Sans SC",
        "PingFang SC",
        "Arial Unicode MS",
    ]
    available = {f.name for f in font_manager.fontManager.ttflist}
    for name in candidates:
        if name in available:
            return name
    return None


def _setup_matplotlib():
    import matplotlib

    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    cjk = _pick_cjk_font()
    if cjk:
        plt.rcParams["font.sans-serif"] = [cjk, "DejaVu Sans"]
    plt.rcParams["axes.unicode_minus"] = False
    return plt


def _chart_label(dt: datetime) -> str:
    return dt.strftime("%Y.%m.%d %H:%M")


def make_top_charts(table: dict, out_dir: str | Path, prefix: str = "FOREX_1H") -> list[dict]:
    """取 1H 最新一行斜率前二名组合，各画一张双 Y 轴近 48 点图，并写数据 xlsx。"""
    from openpyxl import Workbook
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.styles import Font

    plt = _setup_matplotlib()
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    rows = table["rows"]
    last = rows[-1]
    slope_pairs = [(n, s) for n, s in zip(CROSS_NAMES, last["slopes"]) if s is not None]
    tops = sorted(slope_pairs, key=lambda t: t[1], reverse=True)[:2]

    window = rows[-48:] if len(rows) >= 48 else rows
    results = []
    for rank, (name, slope) in enumerate(tops, start=1):
        c1, c2 = name.split("/")
        labels = [_chart_label(r["dt"]) for r in window]
        y1 = [r["avgs"][c1] for r in window]
        y2 = [r["avgs"][c2] for r in window]

        png_path = out_dir / f"{prefix}_Top{rank}_48h.png"
        xlsx_path = out_dir / f"{prefix}_Top{rank}_48h.xlsx"

        fig, ax1 = plt.subplots(figsize=(10.0, 5.4), dpi=100)
        x = list(range(len(labels)))
        line1 = ax1.plot(x, y1, color="#4472C4", marker="o", markersize=3, linewidth=2,
                         label=f"EUR/{c1}-平均")
        ax2 = ax1.twinx()
        line2 = ax2.plot(x, y2, color="#ED7D31", marker="o", markersize=3, linewidth=2,
                         label=f"EUR/{c2}-平均")
        ax1.set_title(
            f"1H 最强斜率组合 #{rank} {name} 的两币种 - 近48小时平均价",
            fontsize=12,
        )
        ax1.set_ylabel(f"EUR/{c1} 平均价")
        ax2.set_ylabel(f"EUR/{c2} 平均价")
        step = max(1, math.ceil(len(labels) / 12))
        tick_idx = list(range(0, len(labels), step))
        ax1.set_xticks(tick_idx)
        ax1.set_xticklabels([labels[i] for i in tick_idx], rotation=45, ha="right", fontsize=8)
        ax1.grid(True, linestyle=":", linewidth=0.5, alpha=0.5)
        lines = line1 + line2
        ax1.legend(lines, [l.get_label() for l in lines], loc="upper center",
                   bbox_to_anchor=(0.5, -0.18), ncol=2, frameon=False)
        fig.tight_layout()
        fig.savefig(png_path, bbox_inches="tight")
        plt.close(fig)

        # 数据 xlsx（含嵌入图）
        wb = Workbook()
        ws = wb.active
        ws.title = "48h"
        bold = Font(bold=True)
        ws.cell(row=1, column=1, value="时间").font = bold
        ws.cell(row=1, column=2, value=f"EUR/{c1}-平均").font = bold
        ws.cell(row=1, column=3, value=f"EUR/{c2}-平均").font = bold
        for i, r in enumerate(window):
            ws.cell(row=i + 2, column=1, value=_chart_label(r["dt"]))
            c_b = ws.cell(row=i + 2, column=2, value=r["avgs"][c1])
            c_b.number_format = "0.000000"
            c_c = ws.cell(row=i + 2, column=3, value=r["avgs"][c2])
            c_c.number_format = "0.000000"
        ws.column_dimensions["A"].width = 20
        ws.column_dimensions["B"].width = 16
        ws.column_dimensions["C"].width = 16
        try:
            img = XLImage(str(png_path))
            ws.add_image(img, "E2")
        except Exception:  # noqa: BLE001
            pass
        wb.save(xlsx_path)

        results.append(
            {
                "rank": rank,
                "name": name,
                "slope": round(slope, 6),
                "script": f"RANK{rank}: TOP={name} slope={round(slope * 100, 4)}%",
                "series": f"{c1}(col {CURRENCY_AVG_COL[c1]}) vs {c2}(col {CURRENCY_AVG_COL[c2]})",
                "lastTime": last["dt"].strftime("%Y.%m.%d %H:%M"),
                "range": f"{labels[0]} ~ {labels[-1]}",
                "png": str(png_path),
                "xlsx": str(xlsx_path),
            }
        )
    return results
