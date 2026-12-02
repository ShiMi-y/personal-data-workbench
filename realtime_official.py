# -*- coding: utf-8 -*-
"""官方趋势（平台按小时口径）。

「更新实时数据」时随账户一起取到每小时增量，落盘到
``<data>/realtime_official/<日期>.json``；走势图的「官方趋势」数据源**只读本地文件**，
不发起任何平台请求，因此程序不运行也能看到已经抓过的当天数据。

文件结构::

    {"updated_at": "2026-12-01 18:05:00",
     "accounts": {"<登录账号ID>|<投放账户ID>": {
         "name": "账户名", "owner": "登录账号备注",
         "hours": {"0": {"cost": 1.23, "gmv": 4.56, "order_cnt": 1}, ...}}}}

本模块不依赖浏览器内核，可独立单测。
"""
from __future__ import annotations

import json
import os
import re
import threading
from datetime import date, datetime, timedelta
from pathlib import Path

import kx_core as kx
import realtime_history as rt_history  # 复用桶划分 / 范围文案，保证两种数据源口径一致

SUBDIR = "realtime_official"
DIMS = ("day", "week", "month")
SCOPES = ("recent", "period")
METRICS = ("cost", "gmv")

_WRITE_LOCK = threading.Lock()


# ---------------------------------------------------------------- 路径
def cache_dir(root=None) -> Path:
    return Path(root or kx.DATA_DIR) / SUBDIR


def cache_path(root, day: str) -> Path:
    return cache_dir(root) / f"{day}.json"


def _atomic_write_json(path: Path, data: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(path.suffix + ".tmp")
    tmp.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    os.replace(tmp, path)


# ---------------------------------------------------------------- 写入
def load_day(root, day: str) -> dict:
    """读某天的官方小时数据；不存在或损坏时返回空结构"""
    p = cache_path(root, day)
    if not p.exists():
        return {}
    try:
        data = json.loads(p.read_text(encoding="utf-8"))
    except Exception:  # noqa: BLE001
        return {}
    if not isinstance(data, dict):
        return {}
    if not isinstance(data.get("accounts"), dict):
        data["accounts"] = {}
    return data


def day_complete(root, day: str) -> bool:
    """某天的官方小时数据是否已完整（以最后一次写入是否发生在当天之后判断）

    昨天晚上的文件通常只写到当时的整点，尾段（末尾几小时）是缺的；
    只要最后一次写入日期晚于该天，就认为这一天已完整。
    """
    data = load_day(root, day)
    ts = str(data.get("updated_at") or "")
    return bool(ts) and ts[:10] > day


def save_day(root, day: str, accounts: dict) -> None:
    """合并写入当天文件：同一天重复更新时按小时覆盖，保留已有时段"""
    with _WRITE_LOCK:
        cur = load_day(root, day)
        merged: dict[str, dict] = dict(cur.get("accounts") or {})
        for key, item in (accounts or {}).items():
            if not isinstance(item, dict):
                continue
            old = merged.get(key) or {}
            hours = dict(old.get("hours") or {})
            for h, v in (item.get("hours") or {}).items():
                if not isinstance(v, dict):
                    continue
                hours[str(h)] = {
                    "cost": round(float(v.get("cost") or 0), 2),
                    "gmv": round(float(v.get("gmv") or 0), 2),
                    "order_cnt": int(v.get("order_cnt") or 0),
                }
            merged[key] = {
                "name": item.get("name") or old.get("name") or "",
                "owner": item.get("owner") or old.get("owner") or "",
                "hours": hours,
            }
        _atomic_write_json(cache_path(root, day), {
            "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "accounts": merged,
        })


# ---------------------------------------------------------------- 可选区间
def _day_files(root) -> list[str]:
    """有官方数据的日期清单（升序 YYYY-MM-DD）"""
    d = cache_dir(root)
    if not d.is_dir():
        return []
    out = []
    for p in d.glob("*.json"):
        if re.fullmatch(r"\d{4}-\d{2}-\d{2}\.json", p.name):
            out.append(p.stem)
    return sorted(out)


def periods(root) -> dict:
    """有官方数据的日 / 周(周一起) / 月清单，供页面「指定区间」下拉使用"""
    days = _day_files(root)
    week_keys, month_keys = set(), set()
    for d in days:
        dt = date.fromisoformat(d)
        week_keys.add(rt_history._week_start(dt).isoformat())
        month_keys.add(dt.strftime("%Y-%m"))
    return {
        "days": [{"key": d, "label": d} for d in reversed(days)],
        "weeks": [
            {"key": k, "label": f"{k} ~ {(date.fromisoformat(k) + timedelta(days=6)).strftime('%m-%d')}"}
            for k in sorted(week_keys, reverse=True)
        ],
        "months": [
            {"key": k, "label": f"{k[:4]}年{int(k[5:7])}月"} for k in sorted(month_keys, reverse=True)
        ],
    }


# ---------------------------------------------------------------- 聚合
def _hour_value(item: dict, hour: int) -> dict | None:
    hours = item.get("hours") or {}
    v = hours.get(str(hour))
    return v if isinstance(v, dict) else None


def _day_total(item: dict) -> dict:
    """一天的小时增量相加 = 当天累计"""
    total = {"cost": 0.0, "gmv": 0.0, "order_cnt": 0}
    for v in (item.get("hours") or {}).values():
        if not isinstance(v, dict):
            continue
        total["cost"] += float(v.get("cost") or 0)
        total["gmv"] += float(v.get("gmv") or 0)
        total["order_cnt"] += int(v.get("order_cnt") or 0)
    return total


def fetch_trend(dim: str = "day", metric: str = "cost", scope: str = "recent",
                anchor: str | None = None, delta: bool = False,
                root=None, now: datetime | None = None) -> dict:
    """官方趋势的折线数据（只读本地文件），结构对齐 realtime_history.series()。

    dim=day 按小时（最近24小时 / 本日 / 指定某天）；官方小时数据是增量，
    delta=false 时在每个自然日内累加成当日累计（0 点从 0 重新起算），
    delta=true 时直接给小时增量。dim=week/month 按天汇总，两者口径一致。
    """
    root = Path(root) if root else kx.DATA_DIR
    dim = (dim or "day").lower()
    metric = (metric or "cost").lower()
    scope = (scope or "recent").lower()
    if dim not in DIMS:
        raise ValueError(f"dim 只能是 {'/'.join(DIMS)}")
    if scope not in SCOPES:
        raise ValueError(f"scope 只能是 {'/'.join(SCOPES)}")
    if metric not in METRICS:
        raise ValueError(f"metric 只能是 {'/'.join(METRICS)}")

    now = now or datetime.now()
    anchor_day: date | None = None
    anchor_month: str | None = None
    if anchor:
        anchor = str(anchor).strip()
        if dim == "month" and re.fullmatch(r"\d{4}-\d{2}", anchor):
            anchor_month = anchor
        else:
            try:
                anchor_day = date.fromisoformat(anchor[:10])
            except ValueError:
                raise ValueError("anchor 格式应为 YYYY-MM-DD 或 YYYY-MM") from None

    loaded: dict[str, dict] = {}

    def day_accounts(day_iso: str) -> dict:
        if day_iso not in loaded:
            loaded[day_iso] = load_day(root, day_iso)
        return loaded[day_iso].get("accounts") or {}

    names: dict[str, dict] = {}
    bucket_meta: list[dict] = []
    bucket_values: list[dict[str, float]] = []

    def note_name(key: str, item: dict) -> None:
        if key not in names:
            names[key] = {"name": item.get("name") or key.split("|")[-1],
                          "owner": item.get("owner") or ""}

    if dim == "day":
        hours = rt_history._day_buckets(now, scope, anchor_day)
        running: dict[tuple, dict] = {}  # (账户, 日期) -> 当日累计
        for dt in hours:
            d = dt.date().isoformat()
            vals: dict[str, float] = {}
            for key, item in day_accounts(d).items():
                note_name(key, item)
                hv = _hour_value(item, dt.hour)
                if delta:
                    if hv is None:
                        continue
                    vals[key] = round(float(hv.get(metric) or 0), 2)
                else:
                    run = running.setdefault((key, d), {"cost": 0.0, "gmv": 0.0, "order_cnt": 0.0})
                    if hv is not None:
                        run["cost"] += float(hv.get("cost") or 0)
                        run["gmv"] += float(hv.get("gmv") or 0)
                        run["order_cnt"] += float(hv.get("order_cnt") or 0)
                    vals[key] = round(float(run[metric]), 2)
            bucket_meta.append({"key": dt.strftime("%Y-%m-%d %H"), "label": dt.strftime("%H:%M")})
            bucket_values.append(vals)
    else:
        days = rt_history._date_buckets(now, dim, scope, anchor_day, anchor_month)
        for d in days:
            vals = {}
            for key, item in day_accounts(d.isoformat()).items():
                note_name(key, item)
                vals[key] = round(float(_day_total(item)[metric]), 2)
            bucket_meta.append({"key": d.isoformat(), "label": d.strftime("%m-%d")})
            bucket_values.append(vals)

    updated_at = ""
    for data in loaded.values():
        ts = str(data.get("updated_at") or "")
        if ts > updated_at:
            updated_at = ts

    days_all = _day_files(root)
    note = ""
    if not any(bucket_values):
        # 没有任何官方数据：给出空桶 + 提示，前端据此引导用户先更新实时数据
        bucket_meta, bucket_values = [], []
        note = ("还没有官方趋势数据，先点一次「更新实时数据」。"
                if not days_all else "所选区间没有官方趋势数据（官方数据只保留有更新的日期）。")

    all_keys: set[str] = set()
    for vals in bucket_values:
        all_keys.update(vals.keys())

    # 颜色索引按账号固定分配（按账号名排序，与当前指标 / 数据源无关），切换指标时线色不变
    color_order = sorted(set(names.keys()) | all_keys,
                         key=lambda k: ((names.get(k) or {}).get("name") or k, k))
    color_index = {k: i for i, k in enumerate(color_order)}

    out_series = []
    for acc_key in all_keys:
        values = [round(vals[acc_key], 2) if acc_key in vals else None for vals in bucket_values]
        meta = names.get(acc_key) or {}
        out_series.append({
            "key": acc_key,
            "name": meta.get("name") or acc_key.split("|")[-1],
            "owner": meta.get("owner") or "",
            "values": values,
            "total": round(sum(v for v in values if v), 2),
            "color_index": color_index.get(acc_key, 0),
        })
    out_series.sort(key=lambda s: (-s["total"], s["name"]))

    span = bucket_meta[0]["key"] + " ~ " + bucket_meta[-1]["key"] if bucket_meta else ""
    if scope == "recent":
        range_label = rt_history.SCOPE_LABELS[(dim, "recent")]
    elif anchor and dim == "day":
        range_label = f"{anchor_day.isoformat()} 全天"
    elif anchor and dim == "week":
        start = rt_history._week_start(anchor_day)
        range_label = f"{start.isoformat()} ~ {(start + timedelta(days=6)).isoformat()}"
    elif anchor and dim == "month":
        range_label = f"{anchor_month} 全月"
    else:
        range_label = rt_history.SCOPE_LABELS[(dim, "period")]

    return {
        "ok": True,
        "source": "official",
        "dim": dim,
        "scope": scope,
        "metric": metric,
        "delta": bool(delta),
        "scope_label": range_label,
        "available": periods(root),
        "buckets": bucket_meta,
        "series": out_series,
        "span": span,
        "days": len(days_all),
        "records": sum(len((data.get("accounts") or {})) for data in loaded.values()),
        "last_date": days_all[-1] if days_all else "",
        "updated_at": updated_at,
        "note": note,
    }
