#!/usr/bin/env python3
"""FOREX 云端每小时更新入口。

一次抓取同时生成 4H 版与 1H 版：
- out/FOREX_4h.xlsx, out/FOREX_1H.xlsx
- out/FOREX_4H_Bitable.csv, out/FOREX_1H_Bitable.csv（同时复制到 latest/ 供仓库留存）
- out/FOREX_1H_Top1_48h.png/.xlsx, out/FOREX_1H_Top2_48h.png/.xlsx
- state/4h.json, state/1h.json（下一次运行对比 BQ/BR 组合变化）
- out/summary.json, out/summary.md
"""
from __future__ import annotations

import argparse
import json
import os
import shutil
import sys
import traceback
from datetime import datetime, timedelta, timezone
from pathlib import Path

from forex_core import (
    aggregate,
    build_table,
    fetch_raw,
    make_report,
    make_top_charts,
    state_from_report,
    write_csv,
    write_xlsx,
)

TZ_CN = timezone(timedelta(hours=8))
VERSION_LABEL = {"4h": "4H", "1h": "1H"}
XLSX_NAME = {"4h": "FOREX_4h.xlsx", "1h": "FOREX_1H.xlsx"}
CSV_NAME = {"4h": "FOREX_4H_Bitable.csv", "1h": "FOREX_1H_Bitable.csv"}


def load_prev(state_dir: Path, gran: str) -> dict | None:
    p = state_dir / f"{gran}.json"
    if not p.exists():
        return None
    try:
        return json.loads(p.read_text(encoding="utf-8-sig"))
    except Exception:  # noqa: BLE001
        return None


def fmt_pct(v: float | None) -> str:
    if v is None:
        return "-"
    return f"{v * 100:+.4f}%"


def data_status(report: dict) -> str:
    changed = report.get("COMBO_CHANGED")
    if changed == "FIRST_RUN":
        return "首次运行（无历史对比）"
    prev_time = report.get("prevTime", "")
    cur_time = report["lastTime"]
    if prev_time == cur_time:
        return f"⚠️ **没有新数据**（时间戳与上次相同：{cur_time}）"
    prev_key = None
    # prevTime 形如 2026.12.22 00:00，可直接字典序比较
    if prev_time and cur_time < prev_time:
        return f"⚠️ **数据源回退**：最新时间戳早于上次（上次 {prev_time} → 本次 {cur_time}）"
    return f"有新数据（上次 {prev_time} → 本次 {cur_time}）"


def combo_text(report: dict) -> str:
    changed = report.get("COMBO_CHANGED")
    if changed == "YES":
        return (
            f"⚠️ **已改变**：BQ {report.get('prevBQ', '')} → {report['BQ']}；"
            f"BR {report.get('prevBR', '')} → {report['BR']}"
        )
    if changed == "NO":
        return f"未变（BQ {report['BQ']} / BR {report['BR']}）"
    return "首次运行（无上次记录）"


def top_text(items: list[dict], rank: int) -> str:
    if len(items) < rank:
        return "-"
    it = items[rank - 1]
    return f"{it['name']} {fmt_pct(it['slope'])}"


def build_summary_md(summary: dict) -> str:
    lines = []
    run_time = summary["runTime"]
    lines.append(f"# FOREX 每小时更新汇报（{run_time} Asia/Shanghai）")
    lines.append("")
    for gran in ("4h", "1h"):
        item = summary["versions"].get(gran)
        label = VERSION_LABEL[gran]
        lines.append(f"## {label} 版（{XLSX_NAME[gran]}）")
        lines.append("")
        if not item or item.get("error"):
            lines.append(f"❌ 更新失败：{item.get('error') if item else '未知错误'}")
            lines.append("")
            continue
        rep = item["report"]
        lines.append("| 项目 | 内容 |")
        lines.append("| --- | --- |")
        lines.append(f"| 最新数据时间戳 | {rep['lastTime']} |")
        lines.append(f"| 数据状态 | {data_status(rep)} |")
        lines.append(f"| G 列 EUR/GBP 收盘 | {rep['EUR/GBP']:.5f} |")
        lines.append(f"| L 列 EUR/USD 收盘 | {rep['EUR/USD']:.5f} |")
        lines.append(f"| Q 列 EUR/CHF 收盘 | {rep['EUR/CHF']:.5f} |")
        lines.append(f"| V 列 EUR/JPY 收盘 | {rep['EUR/JPY']:.5f} |")
        lines.append(f"| AA 列 EUR/CAD 收盘 | {rep['EUR/CAD']:.5f} |")
        lines.append(f"| 斜率最大 Top1 | {top_text(rep.get('_top', []), 1)} |")
        lines.append(f"| 斜率最大 Top2 | {top_text(rep.get('_top', []), 2)} |")
        lines.append(f"| 斜率最小 Top1 | {top_text(rep.get('_bottom', []), 1)} |")
        lines.append(f"| 斜率最小 Top2 | {top_text(rep.get('_bottom', []), 2)} |")
        lines.append(f"| 斜率最大商品 BQ | {rep['BQ']} |")
        lines.append(f"| 斜率最小商品 BR | {rep['BR']} |")
        lines.append(f"| 组合是否变化 | {combo_text(rep)} |")
        lines.append("")
        if rep.get("COMBO_CHANGED") == "YES":
            lines.append(
                f"> ⚠️ **斜率组合改变**：BQ {rep.get('prevBQ', '')} → {rep['BQ']}；"
                f"BR {rep.get('prevBR', '')} → {rep['BR']}"
            )
            lines.append("")

    lines.append("## 1H Top1 / Top2 折线图")
    lines.append("")
    charts = summary.get("charts") or []
    if charts:
        for ch in charts:
            png_name = Path(ch["png"]).name
            xlsx_name = Path(ch["xlsx"]).name
            lines.append(
                f"- Top{ch['rank']} **{ch['name']}**（斜率 {fmt_pct(ch['slope'])}）："
                f"`{png_name}` / `{xlsx_name}`（{ch['range']}）"
            )
    else:
        lines.append("- 未生成")
    if summary.get("links"):
        lines.append("")
        for name, url in summary["links"].items():
            if url:
                lines.append(f"- {name}：{url}")
    lines.append("")
    return "\n".join(lines)


def append_step_summary(md: str) -> None:
    path = os.environ.get("GITHUB_STEP_SUMMARY")
    if path:
        with open(path, "a", encoding="utf-8") as f:
            f.write(md)
            if not md.endswith("\n"):
                f.write("\n")


def append_log(log_path: Path, run_time: str, gran: str, report: dict) -> None:
    line = (
        "{0} | last={1} | EUR/GBP={2} | EUR/USD={3} | EUR/CHF={4} | EUR/JPY={5} | EUR/CAD={6} | "
        "BQ={7} | BR={8} | max={9} | min={10} | combo={11}"
    ).format(
        run_time,
        report["lastTime"],
        report["EUR/GBP"],
        report["EUR/USD"],
        report["EUR/CHF"],
        report["EUR/JPY"],
        report["EUR/CAD"],
        report["BQ"],
        report["BR"],
        report["maxSlope"],
        report["minSlope"],
        report["COMBO_CHANGED"],
    )
    with open(log_path, "a", encoding="utf-8") as f:
        f.write(line + "\n")


def main() -> int:
    parser = argparse.ArgumentParser()
    base = Path(__file__).resolve().parent
    parser.add_argument("--out-dir", default=str(base / "out"))
    parser.add_argument("--state-dir", default=str(base / "state"))
    parser.add_argument("--latest-dir", default=str(base / "latest"))
    parser.add_argument("--sleep", type=float, default=2.0)
    args = parser.parse_args()

    out_dir = Path(args.out_dir)
    state_dir = Path(args.state_dir)
    latest_dir = Path(args.latest_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    state_dir.mkdir(parents=True, exist_ok=True)
    latest_dir.mkdir(parents=True, exist_ok=True)

    now = datetime.now(TZ_CN)
    run_time = now.strftime("%Y-%m-%d %H:%M:%S")
    summary = {
        "runTime": run_time,
        "generatedAtUtc": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "versions": {},
        "charts": [],
        "links": {},
        "errors": [],
    }

    # 链接：GitHub Actions 运行页 / 飞书云空间文件夹
    repo = os.environ.get("GITHUB_REPOSITORY")
    run_id = os.environ.get("GITHUB_RUN_ID")
    if repo and run_id:
        summary["links"]["本小时 Actions 运行"] = f"https://github.com/{repo}/actions/runs/{run_id}"
    feishu_folder_url = os.environ.get("FEISHU_FOLDER_URL")
    if feishu_folder_url:
        summary["links"]["飞书 FOREX 云空间文件夹"] = feishu_folder_url

    exit_code = 0
    try:
        raw = fetch_raw(sleep_seconds=args.sleep)
    except Exception as exc:  # noqa: BLE001
        msg = f"Yahoo 抓取失败：{exc}"
        summary["errors"].append(msg)
        for gran in ("4h", "1h"):
            summary["versions"][gran] = {"error": msg}
        raw = None
        exit_code = 1

    table_1h = None
    if raw is not None:
        for gran in ("4h", "1h"):
            label = VERSION_LABEL[gran]
            try:
                series, keys = aggregate(raw, gran)
                table = build_table(gran, series, keys)
                if gran == "1h":
                    table_1h = table
                prev = load_prev(state_dir, gran)
                report = make_report(table, prev)

                write_xlsx(table, out_dir / XLSX_NAME[gran])
                csv_path = out_dir / CSV_NAME[gran]
                write_csv(table, csv_path)
                shutil.copyfile(csv_path, latest_dir / CSV_NAME[gran])
                (state_dir / f"{gran}.json").write_text(
                    json.dumps(state_from_report(report), ensure_ascii=False, indent=2) + "\n",
                    encoding="utf-8",
                )
                append_log(out_dir / f"forex_update_{gran}.log", run_time, gran, report)

                summary["versions"][gran] = {
                    "label": label,
                    "xlsx": str(out_dir / XLSX_NAME[gran]),
                    "csv": str(csv_path),
                    "report": report,
                }
                print(
                    f"[{label}] last={report['lastTime']} BQ={report['BQ']} BR={report['BR']} "
                    f"combo={report['COMBO_CHANGED']} bars={report['bars']}"
                )
            except Exception as exc:  # noqa: BLE001
                traceback.print_exc()
                summary["versions"][gran] = {"error": f"{type(exc).__name__}: {exc}"}
                summary["errors"].append(f"{label}: {exc}")
                exit_code = 1

    if table_1h is not None:
        try:
            charts = make_top_charts(table_1h, out_dir, prefix="FOREX_1H")
            summary["charts"] = charts
        except Exception as exc:  # noqa: BLE001
            traceback.print_exc()
            summary["errors"].append(f"chart: {exc}")
            exit_code = 1

    md = build_summary_md(summary)
    (out_dir / "summary.json").write_text(
        json.dumps(summary, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    (out_dir / "summary.md").write_text(md + "\n", encoding="utf-8")
    append_step_summary(md)

    print(md)
    if exit_code:
        print("ERRORS:", "; ".join(summary["errors"]), file=sys.stderr)
    return exit_code


if __name__ == "__main__":
    sys.exit(main())
