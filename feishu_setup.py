#!/usr/bin/env python3
"""初始化飞书多维表格（用自建应用创建 Base + 「每小时汇报」表并写入 state/feishu_config.json）。

环境变量：
  FEISHU_APP_ID / FEISHU_APP_SECRET  必填
  FEISHU_FOLDER_TOKEN                可选，默认已有 FOREX 文件夹
  FEISHU_OWNER_OPEN_ID               可选，给了就把该用户加为 Base 可管理协作者
  FEISHU_BITABLE_APP_TOKEN/TABLE_ID  可选，若已有 Base 则只校验/补齐字段

用法：python feishu_setup.py
"""
from __future__ import annotations

import json
import os
import sys
from pathlib import Path

import requests

from feishu_sync import BITABLE_FIELDS, DEFAULT_FOLDER_TOKEN, FEISHU_BASE, api_headers, tenant_token


def main() -> int:
    app_id = (os.environ.get("FEISHU_APP_ID") or "").strip()
    app_secret = (os.environ.get("FEISHU_APP_SECRET") or "").strip()
    if not app_id or not app_secret:
        print("缺少 FEISHU_APP_ID / FEISHU_APP_SECRET")
        return 1
    token = tenant_token(app_id, app_secret)
    headers = api_headers(token)
    folder_token = (os.environ.get("FEISHU_FOLDER_TOKEN") or DEFAULT_FOLDER_TOKEN).strip()
    base_dir = Path(__file__).resolve().parent
    state_dir = base_dir / "state"
    state_dir.mkdir(exist_ok=True)
    cfg_path = state_dir / "feishu_config.json"
    cfg = {}
    if cfg_path.exists():
        try:
            cfg = json.loads(cfg_path.read_text(encoding="utf-8"))
        except Exception:  # noqa: BLE001
            cfg = {}

    app_token = (os.environ.get("FEISHU_BITABLE_APP_TOKEN") or cfg.get("app_token") or "").strip()
    table_id = (os.environ.get("FEISHU_BITABLE_TABLE_ID") or cfg.get("table_id") or "").strip()

    if not app_token:
        r = requests.post(
            f"{FEISHU_BASE}/open-apis/bitable/v1/apps",
            headers=headers,
            json={"name": "FOREX 每小时监控", "folder_token": folder_token},
            timeout=30,
        )
        data = r.json()
        print("[create base]", data.get("code"), data.get("msg"))
        if data.get("code") != 0:
            return 1
        app_token = data["data"]["app"]["app_token"]
        url = data["data"]["app"].get("url", "")
        print("app_token:", app_token, "url:", url)
        # 新 Base 自带默认表，建新表后删除默认表
        r = requests.get(
            f"{FEISHU_BASE}/open-apis/bitable/v1/apps/{app_token}/tables",
            headers=headers,
            params={"page_size": 100},
            timeout=30,
        )
        default_tables = [t["table_id"] for t in r.json().get("data", {}).get("items", [])]

        fields = [{"field_name": n, "type": t} for n, t in BITABLE_FIELDS]
        r = requests.post(
            f"{FEISHU_BASE}/open-apis/bitable/v1/apps/{app_token}/tables",
            headers=headers,
            json={"table": {"name": "每小时汇报", "fields": fields}},
            timeout=30,
        )
        data = r.json()
        print("[create table]", data.get("code"), data.get("msg"))
        if data.get("code") != 0:
            return 1
        table_id = data["data"]["table_id"]
        for tid in default_tables:
            rr = requests.delete(
                f"{FEISHU_BASE}/open-apis/bitable/v1/apps/{app_token}/tables/{tid}",
                headers=headers,
                timeout=30,
            )
            print(f"[delete default table {tid}]", rr.json().get("code"), rr.json().get("msg"))
        cfg = {"app_token": app_token, "table_id": table_id, "url": url}
        cfg_path.write_text(json.dumps(cfg, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    else:
        print("使用已有 Base:", app_token, "table:", table_id)
        from feishu_sync import ensure_bitable_fields

        ensure_bitable_fields(token, app_token, table_id)

    owner = (os.environ.get("FEISHU_OWNER_OPEN_ID") or "").strip()
    if owner:
        r = requests.post(
            f"{FEISHU_BASE}/open-apis/drive/v1/permissions/{app_token}/members",
            headers=headers,
            params={"type": "bitable", "need_notification": "false"},
            json={"member_type": "openid", "member_id": owner, "perm": "full_access"},
            timeout=30,
        )
        print("[grant owner]", r.json().get("code"), r.json().get("msg"))
    else:
        print("未设置 FEISHU_OWNER_OPEN_ID：请创建后在飞书里把该 Base 分享给自己，或把 open_id 加入 Secrets 重跑")

    print(json.dumps(cfg, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
