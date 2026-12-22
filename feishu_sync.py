#!/usr/bin/env python3
"""飞书同步：群机器人 Webhook 推送 + 自建应用写云空间/多维表格。

环境变量（全部来自 GitHub Secrets，缺省则跳过对应动作）：
  FEISHU_WEBHOOK_URL      群自定义机器人 webhook（只推送汇报卡片）
  FEISHU_WEBHOOK_SECRET   群机器人签名密钥（可选）
  FEISHU_APP_ID / FEISHU_APP_SECRET   飞书自建应用凭据（写云空间 + 多维表格必需）
  FEISHU_FOLDER_TOKEN     云空间 FOREX 文件夹 token（默认已有 FOREX 文件夹）
  FEISHU_BITABLE_APP_TOKEN / FEISHU_BITABLE_TABLE_ID  多维表格（可留空，默认读 state/feishu_config.json）
  FEISHU_FOLDER_URL       文件夹链接（仅用于汇报展示）

用法：python feishu_sync.py [--out-dir out] [--state-dir state]
"""
from __future__ import annotations

import argparse
import base64
import hashlib
import hmac
import json
import os
import sys
import time
from pathlib import Path

import requests

FEISHU_BASE = "https://open.feishu.cn"
# 飞书自建应用（cli_aba3677c39f91d10）名下的「FOREX_云端更新」文件夹（2026-12-22 用户选定，后续更新都进这里）
DEFAULT_FOLDER_TOKEN = "EMkrfpIrXlDDnRdI6VBcNSPSnfg"

# 需要上传到云空间的文件（文件名 -> out 目录下相对文件名）
UPLOAD_FILES = [
    "FOREX_4h.xlsx",
    "FOREX_1H.xlsx",
    "FOREX_4H_Bitable.csv",
    "FOREX_1H_Bitable.csv",
    "FOREX_1H_Top1_48h.png",
    "FOREX_1H_Top1_48h.xlsx",
    "FOREX_1H_Top2_48h.png",
    "FOREX_1H_Top2_48h.xlsx",
]

# 多维表格「每小时汇报」字段定义：(字段名, 飞书字段类型)  1=多行文本 2=数字
BITABLE_FIELDS = [
    ("时间", 1),
    ("版本", 1),
    ("最新数据时间戳", 1),
    ("数据状态", 1),
    ("有新数据", 1),
    ("组合是否变化", 1),
    ("当前BQ", 1),
    ("当前BR", 1),
    ("上次BQ", 1),
    ("上次BR", 1),
    ("EUR/GBP", 2),
    ("EUR/USD", 2),
    ("EUR/CHF", 2),
    ("EUR/JPY", 2),
    ("EUR/CAD", 2),
    ("斜率最大Top1", 1),
    ("斜率最大Top2", 1),
    ("斜率最小Top1", 1),
    ("斜率最小Top2", 1),
    ("最大斜率", 2),
    ("最小斜率", 2),
    ("说明", 1),
]


# ---------------------------------------------------------------------------
# 通用
# ---------------------------------------------------------------------------
def tenant_token(app_id: str, app_secret: str) -> str:
    r = requests.post(
        f"{FEISHU_BASE}/open-apis/auth/v3/tenant_access_token/internal",
        json={"app_id": app_id, "app_secret": app_secret},
        timeout=30,
    )
    data = r.json()
    if data.get("code") != 0:
        raise RuntimeError(f"获取 tenant_access_token 失败：{data}")
    return data["tenant_access_token"]


def api_headers(token: str) -> dict:
    return {"Authorization": f"Bearer {token}"}


def pct(v) -> str:
    if v is None:
        return "-"
    return f"{v * 100:+.4f}%"


# ---------------------------------------------------------------------------
# 汇报卡片
# ---------------------------------------------------------------------------
def build_card(summary: dict, file_links: dict | None = None) -> dict:
    any_changed = False
    blocks = []
    for gran in ("4h", "1h"):
        item = summary.get("versions", {}).get(gran) or {}
        label = "4H" if gran == "4h" else "1H"
        if item.get("error"):
            blocks.append(f"**{label} 版更新失败**\n{item['error']}")
            continue
        rep = item["report"]
        changed = rep.get("COMBO_CHANGED") == "YES"
        if changed:
            any_changed = True
            status_line = (
                f"⚠️ 斜率组合改变：BQ {rep.get('prevBQ', '')} → {rep['BQ']}；"
                f"BR {rep.get('prevBR', '')} → {rep['BR']}"
            )
        elif rep.get("COMBO_CHANGED") == "NO":
            status_line = f"组合未变（BQ {rep['BQ']} / BR {rep['BR']}）"
        else:
            status_line = f"首次运行（BQ {rep['BQ']} / BR {rep['BR']}）"

        prev_time = rep.get("prevTime")
        if rep.get("COMBO_CHANGED") == "FIRST_RUN":
            data_note = "首次运行"
        elif prev_time == rep["lastTime"]:
            data_note = "⚠️ 没有新数据（时间戳与上次相同）"
        elif prev_time and rep["lastTime"] < prev_time:
            data_note = f"⚠️ 数据源回退（上次 {prev_time}）"
        else:
            data_note = f"有新数据（上次 {prev_time}）"

        top = rep.get("_top", [])
        bottom = rep.get("_bottom", [])

        def fmt_rank(items, i):
            if len(items) < i:
                return "-"
            return f"{items[i - 1]['name']} {pct(items[i - 1]['slope'])}"

        lines = [
            f"**{label} 版**  时间戳 {rep['lastTime']} ｜ {data_note}",
            f"G EUR/GBP {rep['EUR/GBP']:.5f} ｜ L EUR/USD {rep['EUR/USD']:.5f} ｜ "
            f"Q EUR/CHF {rep['EUR/CHF']:.5f} ｜ V EUR/JPY {rep['EUR/JPY']:.5f} ｜ "
            f"AA EUR/CAD {rep['EUR/CAD']:.5f}",
            f"斜率最大 Top1 {fmt_rank(top, 1)} ｜ Top2 {fmt_rank(top, 2)}",
            f"斜率最小 Top1 {fmt_rank(bottom, 1)} ｜ Top2 {fmt_rank(bottom, 2)}",
            status_line,
        ]
        blocks.append("\n".join(lines))

    elements = [{"tag": "div", "text": {"tag": "lark_md", "content": "\n\n".join(blocks)}}]

    charts = summary.get("charts") or []
    if charts:
        chart_lines = []
        for ch in charts:
            name = Path(ch["png"]).name
            url = (file_links or {}).get(name)
            if url:
                chart_lines.append(f"[Top{ch['rank']} {ch['name']} {pct(ch['slope'])}]({url})")
            else:
                chart_lines.append(f"Top{ch['rank']} {ch['name']} {pct(ch['slope'])}（{name}）")
        elements.append({"tag": "hr"})
        elements.append(
            {
                "tag": "div",
                "text": {"tag": "lark_md", "content": "**1H Top1 / Top2 折线图**\n" + "\n".join(chart_lines)},
            }
        )

    folder_url = os.environ.get("FEISHU_FOLDER_URL") or summary.get("links", {}).get("飞书 FOREX 云空间文件夹")
    run_url = summary.get("links", {}).get("本小时 Actions 运行")
    foot = []
    if folder_url:
        foot.append(f"[打开飞书 FOREX 云空间]({folder_url})")
    if run_url:
        foot.append(f"[查看本次 Actions 运行]({run_url})")
    if foot:
        elements.append({"tag": "note", "elements": [{"tag": "lark_md", "content": " ｜ ".join(foot)}]})

    return {
        "config": {"wide_screen_mode": True},
        "header": {
            "template": "red" if any_changed else "blue",
            "title": {
                "tag": "plain_text",
                "content": (
                    f"FOREX 每小时更新 {summary.get('runTime', '')}"
                    + ("（斜率组合改变）" if any_changed else "")
                ),
            },
        },
        "elements": elements,
    }


def send_webhook(summary: dict, file_links: dict | None = None) -> bool:
    url = (os.environ.get("FEISHU_WEBHOOK_URL") or "").strip()
    if not url:
        return False
    secret = (os.environ.get("FEISHU_WEBHOOK_SECRET") or "").strip()
    card = build_card(summary, file_links)
    payload = {"msg_type": "interactive", "card": card}
    if secret:
        ts = str(int(time.time()))
        string_to_sign = f"{ts}\n{secret}"
        digest = hmac.new(string_to_sign.encode("utf-8"), b"", hashlib.sha256).digest()
        payload["timestamp"] = ts
        payload["sign"] = base64.b64encode(digest).decode("utf-8")
    r = requests.post(url, json=payload, timeout=30)
    ok = r.status_code == 200 and (r.json().get("code", 0) == 0)
    print(f"[feishu webhook] status={r.status_code} resp={r.text[:200]}")
    return ok


# ---------------------------------------------------------------------------
# 自建应用：云空间上传
# ---------------------------------------------------------------------------
def upload_file(token: str, path: Path, parent_node: str, file_token: str | None) -> dict:
    url = f"{FEISHU_BASE}/open-apis/drive/v1/files/upload_all"
    size = path.stat().st_size
    data = {
        "file_name": path.name,
        "parent_type": "explorer",
        "parent_node": parent_node,
        "size": str(size),
    }
    if file_token:
        data["file_token"] = file_token
    with open(path, "rb") as fh:
        files = {"file": (path.name, fh, "application/octet-stream")}
        r = requests.post(url, headers=api_headers(token), data=data, files=files, timeout=180)
    try:
        return r.json()
    except Exception:  # noqa: BLE001
        return {"code": -1, "msg": r.text[:300]}


def sync_drive(token: str, out_dir: Path, state_dir: Path, summary: dict) -> dict:
    manifest_path = state_dir / "feishu_files.json"
    manifest = {}
    if manifest_path.exists():
        try:
            manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
        except Exception:  # noqa: BLE001
            manifest = {}
    folder_token = (os.environ.get("FEISHU_FOLDER_TOKEN") or DEFAULT_FOLDER_TOKEN).strip()
    links = {}
    changed = False
    for name in UPLOAD_FILES:
        path = out_dir / name
        if not path.exists():
            continue
        existing = manifest.get(name)
        resp = upload_file(token, path, folder_token, existing)
        if resp.get("code") not in (0, None) and existing:
            # 覆盖失败（多为无权限），退化为新建上传
            print(f"[feishu drive] overwrite {name} failed: {resp.get('code')} {resp.get('msg')}; retry as new file")
            resp = upload_file(token, path, folder_token, None)
        if resp.get("code") == 0:
            ftoken = (resp.get("data") or {}).get("file_token") or existing
            if ftoken:
                manifest[name] = ftoken
                links[name] = f"https://my.feishu.cn/file/{ftoken}"
                changed = True
            print(f"[feishu drive] uploaded {name} -> {ftoken}")
        else:
            print(f"[feishu drive] upload {name} FAILED: {resp}")
    if changed:
        manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return links


# ---------------------------------------------------------------------------
# 自建应用：多维表格
# ---------------------------------------------------------------------------
def ensure_bitable_fields(token: str, app_token: str, table_id: str) -> None:
    url = f"{FEISHU_BASE}/open-apis/bitable/v1/apps/{app_token}/tables/{table_id}/fields"
    r = requests.get(url, headers=api_headers(token), params={"page_size": 100}, timeout=30)
    data = r.json()
    if data.get("code") != 0:
        print(f"[feishu bitable] list fields failed: {data}")
        return
    existing = {f["field_name"] for f in data.get("data", {}).get("items", [])}
    for field_name, field_type in BITABLE_FIELDS:
        if field_name in existing:
            continue
        rr = requests.post(
            url,
            headers=api_headers(token),
            json={"field_name": field_name, "type": field_type},
            timeout=30,
        )
        print(f"[feishu bitable] create field {field_name}: {rr.json().get('code')} {rr.json().get('msg')}")


def build_bitable_records(summary: dict) -> list[dict]:
    records = []
    for gran in ("4h", "1h"):
        item = summary.get("versions", {}).get(gran) or {}
        if not item or item.get("error"):
            continue
        rep = item["report"]
        label = "4H" if gran == "4h" else "1H"
        prev_time = rep.get("prevTime")
        if rep.get("COMBO_CHANGED") == "FIRST_RUN":
            has_new = "首次运行"
        elif prev_time == rep["lastTime"]:
            has_new = "否"
        else:
            has_new = "是"
        top = rep.get("_top", [])
        bottom = rep.get("_bottom", [])

        def fmt_item(items, i):
            if len(items) < i:
                return "-"
            return f"{items[i - 1]['name']} {pct(items[i - 1]['slope'])}"

        fields = {
            "时间": summary.get("runTime", ""),
            "版本": label,
            "最新数据时间戳": rep["lastTime"],
            "数据状态": "有新数据" if has_new == "是" else ("没有新数据" if has_new == "否" else has_new),
            "有新数据": has_new,
            "组合是否变化": {"YES": "是", "NO": "否"}.get(rep.get("COMBO_CHANGED"), "首次运行"),
            "当前BQ": rep["BQ"],
            "当前BR": rep["BR"],
            "上次BQ": rep.get("prevBQ", ""),
            "上次BR": rep.get("prevBR", ""),
            "EUR/GBP": rep["EUR/GBP"],
            "EUR/USD": rep["EUR/USD"],
            "EUR/CHF": rep["EUR/CHF"],
            "EUR/JPY": rep["EUR/JPY"],
            "EUR/CAD": rep["EUR/CAD"],
            "斜率最大Top1": fmt_item(top, 1),
            "斜率最大Top2": fmt_item(top, 2),
            "斜率最小Top1": fmt_item(bottom, 1),
            "斜率最小Top2": fmt_item(bottom, 2),
            "最大斜率": rep.get("maxSlope"),
            "最小斜率": rep.get("minSlope"),
            "说明": "云空间已上传 FOREX xlsx / CSV / Top 折线图",
        }
        records.append({"fields": fields})
    return records


def sync_bitable(token: str, state_dir: Path, summary: dict) -> bool:
    cfg_path = state_dir / "feishu_config.json"
    cfg = {}
    if cfg_path.exists():
        try:
            cfg = json.loads(cfg_path.read_text(encoding="utf-8"))
        except Exception:  # noqa: BLE001
            cfg = {}
    app_token = (os.environ.get("FEISHU_BITABLE_APP_TOKEN") or cfg.get("app_token") or "").strip()
    table_id = (os.environ.get("FEISHU_BITABLE_TABLE_ID") or cfg.get("table_id") or "").strip()
    if not app_token or not table_id:
        print("[feishu bitable] 未配置多维表格 app_token/table_id，跳过")
        return False
    ensure_bitable_fields(token, app_token, table_id)
    records = build_bitable_records(summary)
    if not records:
        return False
    url = (
        f"{FEISHU_BASE}/open-apis/bitable/v1/apps/{app_token}/tables/{table_id}/records/batch_create"
    )
    r = requests.post(url, headers=api_headers(token), json={"records": records}, timeout=30)
    data = r.json()
    print(f"[feishu bitable] batch_create: code={data.get('code')} msg={data.get('msg')}")
    return data.get("code") == 0


# ---------------------------------------------------------------------------
# main
# ---------------------------------------------------------------------------
def main() -> int:
    parser = argparse.ArgumentParser()
    base = Path(__file__).resolve().parent
    parser.add_argument("--out-dir", default=str(base / "out"))
    parser.add_argument("--state-dir", default=str(base / "state"))
    args = parser.parse_args()
    out_dir = Path(args.out_dir)
    state_dir = Path(args.state_dir)

    summary_path = out_dir / "summary.json"
    if not summary_path.exists():
        print("[feishu] summary.json 不存在，跳过")
        return 0
    summary = json.loads(summary_path.read_text(encoding="utf-8"))

    errors = []
    file_links: dict = {}

    app_id = (os.environ.get("FEISHU_APP_ID") or "").strip()
    app_secret = (os.environ.get("FEISHU_APP_SECRET") or "").strip()
    token = None
    if app_id and app_secret:
        try:
            token = tenant_token(app_id, app_secret)
        except Exception as exc:  # noqa: BLE001
            errors.append(f"app auth: {exc}")
            print(f"[feishu] {exc}")
    else:
        print("[feishu] 未配置 FEISHU_APP_ID/SECRET，跳过云空间与多维表格")

    if token:
        try:
            file_links = sync_drive(token, out_dir, state_dir, summary)
            summary.setdefault("links", {}).update(
                {f"飞书文件 {k}": v for k, v in file_links.items() if k.endswith(".png")}
            )
        except Exception as exc:  # noqa: BLE001
            errors.append(f"drive: {exc}")
            print(f"[feishu] drive error: {exc}")
        try:
            sync_bitable(token, state_dir, summary)
        except Exception as exc:  # noqa: BLE001
            errors.append(f"bitable: {exc}")
            print(f"[feishu] bitable error: {exc}")

    try:
        send_webhook(summary, file_links)
    except Exception as exc:  # noqa: BLE001
        errors.append(f"webhook: {exc}")
        print(f"[feishu] webhook error: {exc}")

    step_summary = os.environ.get("GITHUB_STEP_SUMMARY")
    if step_summary:
        with open(step_summary, "a", encoding="utf-8") as f:
            f.write("\n## 飞书同步\n\n")
            if file_links:
                for name, url in file_links.items():
                    f.write(f"- {name}：{url}\n")
            if errors:
                f.write("- 异常：" + "；".join(errors) + "\n")
            if not file_links and not errors:
                f.write("- 未配置飞书写入凭据，仅保留 GitHub 侧结果\n")

    if errors:
        print("FEISHU ERRORS:", "; ".join(errors), file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
