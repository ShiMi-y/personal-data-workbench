# -*- coding: utf-8 -*-
"""本地数据工作台：选择日期/账户 -> 拉取全量 -> 预览 -> 合并进月度表

启动:
  py web_server.py            # 默认 http://127.0.0.1:8765
  py web_server.py --port 9000 --no-browser
"""
from __future__ import annotations

import argparse
import csv
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import threading
import time
import traceback
import urllib.error
import urllib.request
import uuid
import webbrowser
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from datetime import datetime, timedelta
from pathlib import Path
from urllib.parse import parse_qs, urlparse

import app_runtime
import app_secret

# 必须在导入其他本地模块前接管 stdout/stderr：打包为无控制台窗口时 print 无处可去
app_runtime.install()

import export_full  # noqa: E402
import export_syt  # noqa: E402
import kx_core as kx  # noqa: E402
import merge_excel  # noqa: E402
import merge_roi  # noqa: E402
import realtime_history as rt_history  # noqa: E402
import realtime_official as rt_official  # noqa: E402
import update_delta as ud  # noqa: E402
import week_data  # noqa: E402

WEB_DIR = kx.BUNDLE_DIR / "web"  # 打包后页面资源在解包目录

CFG = kx.load_config()
CFG_LOCK = threading.Lock()
JOBS: dict[str, dict] = {}
JOBS_LOCK = threading.Lock()
_SINGLE_INSTANCE_MUTEX = None

# ---------------------------------------------------------------------------
# 任务互斥：日数据 / 实时数据 / 周数据 / 账户列表刷新 同一时间只允许一个。
# 原因：它们共用同一个 Chrome 持久化目录，并发启动会出现
# TargetClosedError: Target page, context or browser has been closed。
# ---------------------------------------------------------------------------
TASK_LOCK = threading.Lock()
TASK_IDLE = threading.Condition(TASK_LOCK)
ACTIVE_TASK: dict | None = None
TASK_LABELS = {
    "export": "日数据",
    "realtime": "实时数据",
    "week": "周数据",
    "accounts": "账户列表刷新",
}


class TaskBusy(RuntimeError):
    """已有其它取数任务在运行"""

    def __init__(self, busy: dict):
        self.busy = busy
        super().__init__(busy_message(busy))


def busy_message(busy: dict) -> str:
    return f"{busy.get('label') or '任务'}在获取中，请等待获取完成后操作"


def _public_task(task: dict) -> dict:
    """去掉不可序列化的回调，供 API 返回"""
    return {k: v for k, v in task.items() if k not in ("cancel", "interrupt")}


def _task_current() -> dict | None:
    with TASK_LOCK:
        return _public_task(ACTIVE_TASK) if ACTIVE_TASK else None


def _task_raw() -> dict | None:
    with TASK_LOCK:
        return dict(ACTIVE_TASK) if ACTIVE_TASK else None


def _task_begin(kind: str, task_id: str, cancel=None, interrupt=None) -> tuple[bool, dict | None]:
    """登记任务占用；成功返回 (True, None)，失败返回 (False, 当前占用者)

    cancel: 查询是否已收到停止指令（取数循环里轮询）
    interrupt: 真正发起中断（供其它任务抢占时调用）
    """
    global ACTIVE_TASK
    with TASK_LOCK:
        if ACTIVE_TASK:
            return False, _public_task(ACTIVE_TASK)
        ACTIVE_TASK = {
            "kind": kind,
            "label": TASK_LABELS.get(kind, kind),
            "task_id": task_id,
            "started": round(time.time(), 2),
            "cancel": cancel,
            "interrupt": interrupt,
        }
        return True, None


def _task_end(task_id: str):
    global ACTIVE_TASK
    with TASK_LOCK:
        if ACTIVE_TASK and ACTIVE_TASK.get("task_id") == task_id:
            ACTIVE_TASK = None
        TASK_IDLE.notify_all()


def _task_wait_release(task_id: str, timeout: float = 150.0) -> bool:
    """等待指定任务释放占用（中断实时任务后，等浏览器真正关闭）"""
    deadline = time.time() + timeout
    with TASK_LOCK:
        while ACTIVE_TASK and ACTIVE_TASK.get("task_id") == task_id:
            left = deadline - time.time()
            if left <= 0:
                return False
            TASK_IDLE.wait(min(left, 1.0))
    return True


def _task_begin_or_interrupt(kind: str, task_id: str, cancel=None,
                             allow_interrupt_realtime: bool = False) -> dict | None:
    """尝试占用；返回 None 表示成功，否则返回占用者信息。

    allow_interrupt_realtime=True 时，若占用的正是实时数据任务，
    先真正发起中断，再等它释放，然后占用。
    """
    ok, busy = _task_begin(kind, task_id, cancel)
    if ok:
        return None
    if allow_interrupt_realtime and busy and busy.get("kind") == "realtime":
        raw = _task_raw() or {}
        cb = raw.get("interrupt")
        if cb:
            cb()
        if _task_wait_release(busy.get("task_id"), timeout=150):
            ok2, busy2 = _task_begin(kind, task_id, cancel)
            return None if ok2 else busy2
    return busy



def _job_new(kind: str) -> str:
    jid = uuid.uuid4().hex[:12]
    with JOBS_LOCK:
        JOBS[jid] = {"id": jid, "kind": kind, "status": "running", "logs": [],
                     "progress": None, "result": None, "error": None, "cancel": False}
    return jid


def _job_cancel(jid: str) -> bool:
    with JOBS_LOCK:
        job = JOBS.get(jid)
        if job is None or job.get("status") != "running":
            return False
        job["cancel"] = True
    return True


def _job_cancelled(jid: str) -> bool:
    with JOBS_LOCK:
        job = JOBS.get(jid)
        return bool(job and job.get("cancel"))


def _job_log(jid: str, msg: str):
    with JOBS_LOCK:
        job = JOBS.get(jid)
        kind = job["kind"] if job else "job"
        if job is not None:
            job["logs"].append(msg)
            if len(job["logs"]) > 800:
                del job["logs"][:200]
    # 同时落到 logs/ 日志文件；消息自带 [标签] 时不重复加
    print(msg if msg.startswith("[") else f"[{kind}] {msg}")


def _job_done(jid: str, result=None, error: str | None = None):
    with JOBS_LOCK:
        job = JOBS.get(jid)
        if job is not None:
            job["status"] = "error" if error else "done"
            job["result"] = result
            job["error"] = error


def _job_progress(jid: str, **fields):
    """任务进度（更新下载/解压时供网页轮询展示）"""
    with JOBS_LOCK:
        job = JOBS.get(jid)
        if job is None:
            return
        prog = dict(job.get("progress") or {})
        prog.update(fields)
        prog["updated_at"] = round(time.time(), 2)
        job["progress"] = prog


def _export_dir(start: str, end: str) -> Path:
    return kx.DATA_DIR / "exports" / f"{start}_{end}"


def _read_csv(path: Path) -> list[dict]:
    if not path.exists():
        return []
    with path.open(encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


def _excel_accounts(path: Path) -> list[str]:
    """读月度表第 3 行账户ID（按动态商品组列扫描，兼容后加列）"""
    try:
        from openpyxl import load_workbook
        wb = load_workbook(path, read_only=True)
        try:
            ws = wb["消耗成交"] if "消耗成交" in wb.sheetnames else wb[wb.sheetnames[0]]
            _total_start, cost_cols, _total_row = merge_excel._layout(ws)
            ids = []
            for col in cost_cols:
                v = ws.cell(row=3, column=col).value
                if v is not None and str(v).strip():
                    ids.append(str(v).strip())
            return ids
        finally:
            wb.close()
    except Exception as e:  # noqa: BLE001
        print(f"[web] 读取月度表账户列失败: {type(e).__name__}: {e}")
        return []


def _excel_products(path: Path) -> list[dict]:
    """读月度表第 1~3 行：商品名 / 商品ID / 所属账户ID"""
    try:
        return merge_excel.read_product_groups(path)
    except Exception as e:  # noqa: BLE001
        print(f"[web] 读取月度表商品列失败: {type(e).__name__}: {e}")
        return []


def _tag_legacy_realtime(data: dict | None, cfg: dict) -> dict | None:
    """旧版实时缓存没有 owner 字段，归到第一个（迁移）账号"""
    if not data:
        return data
    accounts = kx.login_accounts(cfg)
    if not accounts:
        return data
    owner = next((a for a in accounts if a.get("legacy_profile")), accounts[0])
    oid, olabel = str(owner.get("id")), str(owner.get("label") or owner.get("id"))
    for key in ("accounts", "products", "failures", "alerts"):
        for x in data.get(key) or []:
            if isinstance(x, dict) and not x.get("owner_id"):
                x["owner_id"] = oid
                x["owner_label"] = olabel
    return data


def api_state() -> dict:
    with CFG_LOCK:
        cfg = dict(CFG)
    login_accounts = _login_accounts_public(cfg)
    excel_accounts, excel_products, excel_ready = _excel_by_owner(cfg)
    private = app_secret.private_status()
    thresholds = {}
    for a in login_accounts:
        thresholds.update(a.get("alert_thresholds") or {})
    return {
        "login_accounts": login_accounts,
        "accounts": _cached_accounts(cfg),
        "excel_accounts": excel_accounts,
        "excel_products": excel_products,
        "excel_ready": excel_ready,
        "excel_total": len(login_accounts),
        "default_date": kx.default_date(cfg),
        "today": kx.today_str(),
        "version": str(cfg.get("version") or "1.0.0"),
        "update_source": str(cfg.get("update_source") or "github"),
        "webdav_configured": bool(app_secret.load_webdav()),
        "webdav_private_ready": private["ready"],
        "webdav_private_legacy": private["legacy"],
        "webdav_private_unlocked": private["unlocked"],
        "alert_thresholds": thresholds,
        "has_github_token": bool(_github_token()),
        "realtime": _tag_legacy_realtime(kx.load_realtime_cache(), cfg),
        "headless": bool(cfg.get("headless", True)),
        "has_credentials": any(a.get("has_password") for a in login_accounts),
        "active_task": _task_current(),
        "update_check": public_update_status(cfg),
        "exports": sorted([p.name for p in (kx.DATA_DIR / "exports").glob("*") if p.is_dir()], reverse=True)[:20]
        if (kx.DATA_DIR / "exports").exists() else [],
    }


EXCEL_SUFFIXES = (".xlsx", ".xlsm")


def _config_snapshot() -> dict:
    with CFG_LOCK:
        return dict(CFG)


def _persist_config(cfg: dict):
    kx.CONFIG_PATH.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")
    with CFG_LOCK:
        CFG.clear()
        CFG.update(cfg)


UPDATE_SOURCE_FLAG = kx.BASE / "switch_update_source.flag"


def _apply_update_source_flag():
    """一次性切换标志：程序目录存在 switch_update_source.flag 时把更新源改为网站

    标志文件内容为站点根地址（空则沿用已配置的 update_site_url）。
    切换成功后删除标志，避免每次启动重复处理。
    """
    p = UPDATE_SOURCE_FLAG
    if not p.exists():
        return
    try:
        url = p.read_text(encoding="utf-8").strip()
    except OSError as e:
        print(f"[update] 读取更新源切换标志失败: {e}")
        return
    cfg = dict(CFG)
    if url:
        if not re.match(r"^https?://", url, re.I):
            print(f"[update] 切换标志里的地址不是 http(s)，忽略: {url}")
            return
        cfg["update_source"] = "site"
        cfg["update_site_url"] = url.rstrip("/")
    elif cfg.get("update_site_url"):
        cfg["update_source"] = "site"
    else:
        print("[update] 切换标志为空且未配置网站地址，忽略")
        return
    try:
        _persist_config(cfg)
        p.unlink()
        print(f"[update] 已按切换标志把更新源改为网站: {cfg.get('update_site_url')}")
    except OSError as e:
        print(f"[update] 保存配置或删除标志失败: {e}")


def _login_accounts_public(cfg: dict) -> list[dict]:
    """账号列表（密码不返回，只标记是否已设置）"""
    out = []
    for a in kx.login_accounts(cfg):
        p = str(a.get("excel_path") or "").strip()
        roi = str(a.get("roi_book_path") or "").strip()
        book = kx.month_book_path(a)
        out.append({
            "id": str(a.get("id")),
            "label": str(a.get("label") or a.get("login_account") or a.get("id")),
            "login_account": str(a.get("login_account") or ""),
            "login_role": str(a.get("login_role") or "auto"),
            "excel_dir": str(a.get("excel_dir") or ""),
            "excel_path": p,
            "excel_book": str(book),
            "excel_exists": book.exists() or (bool(p) and kx.resolve_path(p).exists()),
            "roi_book_path": roi,
            "roi_book_exists": bool(roi) and kx.resolve_path(roi).exists(),
            "enabled": a.get("enabled", True) is not False,
            "has_password": bool(a.get("password")),
            "include_accounts": list(a.get("include_accounts") or []),
            "exclude_accounts": list(a.get("exclude_accounts") or []),
            "alert_thresholds": dict(a.get("alert_thresholds") or {}),
            "alert_cooldown_minutes": int(a.get("alert_cooldown_minutes", 30)),
            "legacy_profile": bool(a.get("legacy_profile")),
        })
    return out


def _enabled_login_accounts(cfg: dict, ids: list[str] | None = None) -> list[dict]:
    pool = [a for a in kx.login_accounts(cfg) if a.get("enabled", True) is not False]
    if ids:
        wanted = {str(x) for x in ids}
        pool = [a for a in pool if str(a.get("id")) in wanted]
    if not pool:
        raise RuntimeError("没有可用的登录账号，请先在「账号管理」添加并启用")
    return pool


def _owner_label(cfg: dict, owner_id: str) -> str:
    a = kx.find_login_account(cfg, owner_id)
    if not a:
        return str(owner_id)
    return str(a.get("label") or a.get("login_account") or a.get("id"))


def _tag_accounts(accounts: list[dict], owner: dict) -> list[dict]:
    out = []
    for x in accounts or []:
        row = dict(x)
        row["owner_id"] = str(owner.get("id"))
        row["owner_label"] = str(owner.get("label") or owner.get("login_account") or owner.get("id"))
        out.append(row)
    return out


def _cached_accounts(cfg: dict) -> list[dict]:
    """汇总各登录账号缓存的投放账户，并挂上账号标签"""
    out = []
    for a in kx.login_accounts(cfg):
        if a.get("enabled", True) is False:
            continue
        accs, _ = kx.load_accounts_cache(None if a.get("legacy_profile") else str(a.get("id")))
        out.extend(_tag_accounts(accs, a))
    return out


def _excel_by_owner(cfg: dict) -> tuple[list[str], list[dict], int]:
    """月度表里的账户ID / 商品映射（按登录账号分别读取）"""
    account_ids: list[str] = []
    products: list[dict] = []
    ready = 0
    for a in kx.login_accounts(cfg):
        book = kx.month_book_path(a)
        if not book.exists():
            legacy = kx.legacy_excel_path(a)
            if legacy:
                book = legacy
        if not book.exists():
            continue
        ready += 1
        for aid in _excel_accounts(book):
            if aid not in account_ids:
                account_ids.append(aid)
        products.extend(_tag_accounts(_excel_products(book), a))
    return account_ids, products, ready


def _export_owner_dir(start: str, end: str, owner_id: str) -> Path:
    return _export_dir(start, end) / str(owner_id)


def _owner_export_dir(start: str, end: str, account: dict) -> Path:
    """优先用按账号拆分的目录；兼容单账号时期的旧目录"""
    d = _export_owner_dir(start, end, str(account.get("id")))
    if d.exists():
        return d
    legacy = _export_dir(start, end)
    if account.get("legacy_profile") and (legacy / "accounts.csv").exists():
        return legacy
    return d


def _selected_owner_map(body: dict) -> tuple[list[dict], dict[str, list[str] | None]]:
    """请求里的登录账号 + 每个账号下要处理的投放账户"""
    cfg = _config_snapshot()
    owners = _enabled_login_accounts(cfg, body.get("owners") or None)
    raw = body.get("accounts_by_owner") or {}
    mapping: dict[str, list[str] | None] = {}
    for a in owners:
        ids = raw.get(str(a.get("id")))
        mapping[str(a.get("id"))] = [str(x) for x in ids] if ids else None
    return owners, mapping



def pick_excel_file(current: str = "") -> str:
    """弹出 Windows 原生文件选择框（只筛 Excel 工作簿），取消返回空串"""
    import ctypes
    from ctypes import wintypes

    class OPENFILENAMEW(ctypes.Structure):
        _fields_ = [
            ("lStructSize", wintypes.DWORD),
            ("hwndOwner", wintypes.HWND),
            ("hInstance", wintypes.HINSTANCE),
            ("lpstrFilter", wintypes.LPCWSTR),
            ("lpstrCustomFilter", wintypes.LPWSTR),
            ("nMaxCustFilter", wintypes.DWORD),
            ("nFilterIndex", wintypes.DWORD),
            ("lpstrFile", wintypes.LPWSTR),
            ("nMaxFile", wintypes.DWORD),
            ("lpstrFileTitle", wintypes.LPWSTR),
            ("nMaxFileTitle", wintypes.DWORD),
            ("lpstrInitialDir", wintypes.LPCWSTR),
            ("lpstrTitle", wintypes.LPCWSTR),
            ("Flags", wintypes.DWORD),
            ("nFileOffset", wintypes.WORD),
            ("nFileExtension", wintypes.WORD),
            ("lpstrDefExt", wintypes.LPCWSTR),
            ("lCustData", wintypes.LPARAM),
            ("lpfnHook", wintypes.LPVOID),
            ("lpTemplateName", wintypes.LPCWSTR),
            ("pvReserved", wintypes.LPVOID),
            ("dwReserved", wintypes.DWORD),
            ("FlagsEx", wintypes.DWORD),
        ]

    buf = ctypes.create_unicode_buffer(4096)
    if current:
        buf.value = current

    ofn = OPENFILENAMEW()
    ofn.lStructSize = ctypes.sizeof(OPENFILENAMEW)
    ofn.lpstrFilter = ("Excel 工作簿 (*.xlsx;*.xlsm)\0*.xlsx;*.xlsm\0所有文件 (*.*)\0*.*\0\0")
    ofn.lpstrFile = ctypes.cast(buf, wintypes.LPWSTR)
    ofn.nMaxFile = 4096
    ofn.lpstrTitle = "选择月度 Excel 文档"
    ofn.lpstrDefExt = "xlsx"
    ofn.nFilterIndex = 1
    # EXPLORER | FILEMUSTEXIST | PATHMUSTEXIST | NOCHANGEDIR
    ofn.Flags = 0x00080000 | 0x00001000 | 0x00000800 | 0x00000008
    if current:
        parent = Path(current).parent
        if parent.exists():
            ofn.lpstrInitialDir = str(parent)

    if not ctypes.windll.comdlg32.GetOpenFileNameW(ctypes.byref(ofn)):
        return ""
    return buf.value


def pick_directory(current: str = "") -> str:
    """弹出 Windows 原生目录选择框，取消返回空串"""
    import ctypes
    from ctypes import wintypes

    class BROWSEINFOW(ctypes.Structure):
        _fields_ = [
            ("hwndOwner", wintypes.HWND),
            ("pidlRoot", ctypes.c_void_p),
            ("pszDisplayName", wintypes.LPWSTR),
            ("lpszTitle", wintypes.LPCWSTR),
            ("ulFlags", wintypes.UINT),
            ("lpfn", ctypes.c_void_p),
            ("lParam", wintypes.LPARAM),
            ("iImage", ctypes.c_int),
        ]

    shell32 = ctypes.windll.shell32
    ole32 = ctypes.windll.ole32
    try:
        ole32.CoInitialize(None)
    except Exception:  # noqa: BLE001
        pass
    display = ctypes.create_unicode_buffer(260)
    bi = BROWSEINFOW()
    bi.hwndOwner = None
    bi.pszDisplayName = ctypes.cast(display, wintypes.LPWSTR)
    bi.lpszTitle = "选择月度表所在目录"
    # BIF_RETURNONLYFSDIRS | BIF_NEWDIALOGSTYLE
    bi.ulFlags = 0x00000001 | 0x00000040
    pidl = shell32.SHBrowseForFolderW(ctypes.byref(bi))
    if not pidl:
        return ""
    path_buf = ctypes.create_unicode_buffer(1024)
    shell32.SHGetPathFromIDListW(pidl, path_buf)
    ole32.CoTaskMemFree(pidl)
    return path_buf.value


CONFIG_KEYS = ("headless", "date_offset_days", "page_size",
               "manual_login_timeout", "filter_by_excel",
               "auto_backup", "backup_limit", "version", "update_repo",
               "update_source", "update_webdav_path", "update_site_url",
               "update_github_mirror_enabled", "update_github_mirror", "update_proxy",
               "update_delta_prefer", "update_auto_check", "update_check_interval_hours",
               "realtime_auto_refresh", "realtime_interval_minutes",
               "realtime_window_start", "realtime_window_end",
               "realtime_retry_enabled", "realtime_retry_max")


def api_config() -> dict:
    """读取配置（密码不回显，只返回是否已设置）"""
    with CFG_LOCK:
        cfg = dict(CFG)
    out = {k: cfg.get(k) for k in CONFIG_KEYS}
    web = cfg.get("web") or {}
    out["web"] = {"host": web.get("host", "127.0.0.1"), "port": int(web.get("port", 8765))}
    dav = app_secret.load_webdav()
    out["webdav_configured"] = bool(dav)
    private = app_secret.private_status()
    out["webdav_private_ready"] = private["ready"]
    out["webdav_private_legacy"] = private["legacy"]
    out["webdav_private_unlocked"] = private["unlocked"]
    out["webdav_url"] = (dav or {}).get("url") or ""
    out["webdav_username"] = (dav or {}).get("username") or ""
    return {"path": str(kx.CONFIG_PATH), "config": out}


def _as_int(v, name: str, lo: int, hi: int) -> int:
    try:
        n = int(str(v).strip())
    except Exception:  # noqa: BLE001
        raise ValueError(f"{name} 必须是整数")
    if not (lo <= n <= hi):
        raise ValueError(f"{name} 需在 {lo}~{hi} 之间")
    return n


def _as_time(v, name: str) -> str:
    """校验 HH:MM，返回补零后的字符串"""
    s = str(v or "").strip()
    try:
        hh, mm = s.split(":")
        hi, mi = int(hh), int(mm)
    except Exception:  # noqa: BLE001
        raise ValueError(f"{name} 格式应为 HH:MM")
    if not (0 <= hi <= 23 and 0 <= mi <= 59):
        raise ValueError(f"{name} 不合法: {s}")
    return f"{hi:02d}:{mi:02d}"


def _as_ids(v) -> list[str]:
    items = v if isinstance(v, list) else str(v or "").replace("，", ",").split(",")
    return [str(x).strip() for x in items if str(x).strip()]


ALERT_COOLDOWN = 1800  # 默认冷却（秒）；可在「账号管理」按登录账号覆盖
_ALERT_STATE: dict[str, tuple[bool, float]] = {}


def _alert_cooldowns(cfg: dict) -> dict[str, int]:
    """每个登录账号的预警冷却秒数（alert_cooldown_minutes，0 表示每次抓取都提醒）"""
    out = {}
    for a in cfg.get("accounts") or []:
        try:
            minutes = int(a.get("alert_cooldown_minutes", 30))
        except (TypeError, ValueError):
            minutes = 30
        out[str(a.get("id"))] = max(0, min(minutes, 1440)) * 60
    return out


def _eval_alerts(cfg: dict, data: dict) -> list[dict]:
    """实时的账户消耗与配置预警线比较（严格大于才告警）"""
    th = cfg.get("alert_thresholds") or {}
    out = []
    for a in data.get("accounts") or []:
        aid = str(a.get("account_id"))
        try:
            limit = float(th.get(aid) or 0)
        except (TypeError, ValueError):
            continue
        if limit <= 0:
            continue
        cost = float(a.get("cost") or 0)
        if cost > limit + 1e-9:
            out.append({
                "account_id": aid,
                "account_name": a.get("account_name") or "",
                "product_name": a.get("product_name") or "",
                "cost": round(cost, 2),
                "limit": round(limit, 2),
                "over": round(cost - limit, 2),
            })
    return out


def _notify_alerts(alerts: list[dict], cfg: dict, logger=None):
    """超线时发 Windows 气泡；冷却时间按登录账号配置，同一账户冷却期内不重复弹"""
    now = time.time()
    cooldowns = _alert_cooldowns(cfg)
    over_keys = {f"{a.get('owner_id', '')}|{a['account_id']}" for a in alerts}
    for key in list(_ALERT_STATE):
        if key not in over_keys:
            _ALERT_STATE[key] = (False, 0.0)

    fresh = []
    for a in alerts:
        key = f"{a.get('owner_id', '')}|{a['account_id']}"
        wait = cooldowns.get(str(a.get("owner_id")), ALERT_COOLDOWN)
        was, last = _ALERT_STATE.get(key, (False, 0.0))
        if wait <= 0 or (not was) or now - last >= wait:
            fresh.append(a)
            _ALERT_STATE[key] = (True, now)
        else:
            _ALERT_STATE[key] = (True, last)

    if not fresh:
        if logger and alerts:
            logger(f"[alert] {len(alerts)} 个账户超预警线（冷却中，不重复弹窗）")
        return
    lines = [f"{a['account_name'] or a['product_name']} 消耗 {a['cost']:.2f} / 预警线 {a['limit']:.2f}"
             for a in fresh[:4]]
    if len(fresh) > 4:
        lines.append(f"…另有 {len(fresh) - 4} 个账户")
    text = "\n".join(lines)
    if logger:
        logger(f"[alert] {len(fresh)} 个账户超预警线：" + "；".join(lines))
    app_runtime.notify(f"消耗预警（{len(fresh)} 个账户）", text)


def collect_realtime(cfg: dict, owners: list[dict] | None = None, logger=print,
                     blocking: bool = True, cancel=None, task_id: str | None = None,
                     pre_acquired: bool = False) -> dict | None:
    """抓取一次实时数据并保存缓存/触发预警；供页面任务与后台调度共用"""
    tid = task_id or f"auto-{uuid.uuid4().hex[:8]}"
    if not pre_acquired:
        ok, busy = _task_begin("realtime", tid, cancel=cancel)
        if not ok:
            if blocking:
                raise TaskBusy(busy or {})
            return None
    try:
        if owners is None:
            owners = _enabled_login_accounts(cfg)
        started = time.time()
        acc_rows, prod_rows, alerts, failures, owners_done = [], [], [], [], []
        official_accounts: dict[str, dict] = {}
        official_prev: dict[str, dict] = {}
        prev_day = (datetime.now(kx.CST) - timedelta(days=1)).strftime("%Y-%m-%d")
        need_prev = not rt_official.day_complete(kx.DATA_DIR, prev_day)
        if need_prev:
            logger(f"[实时] 昨天（{prev_day}）的官方小时数据不完整，本次一并补拉")
        total_cost = total_gmv = total_orders = 0.0
        for acct in owners:
            if cancel and cancel():
                raise kx.CancelledError("实时数据取数已中断")
            label = acct.get("label") or acct.get("id")
            logger(f"[实时] 账号「{label}」开始…")
            try:
                ecfg = kx.account_cfg(cfg, acct)
                res = kx.fetch_today(ecfg, None, logger=logger, cancel=cancel,
                                     include_yesterday=need_prev)
                acc_rows.extend(_tag_accounts(res.get("accounts"), acct))
                prod_rows.extend(_tag_accounts(res.get("products"), acct))
                for aid, item in (res.get("hourly") or {}).items():
                    official_accounts[f"{acct.get('id')}|{aid}"] = {
                        "name": item.get("name") or str(aid),
                        "owner": label,
                        "hours": item.get("hours") or {},
                    }
                for aid, item in (res.get("hourly_yesterday") or {}).items():
                    official_prev[f"{acct.get('id')}|{aid}"] = {
                        "name": item.get("name") or str(aid),
                        "owner": label,
                        "hours": item.get("hours") or {},
                    }
                for f in res.get("failures") or []:
                    failures.append(dict(f, owner_id=str(acct.get("id")), owner_label=label))
                owner_alerts = _eval_alerts(ecfg, res)
                for x in owner_alerts:
                    x["owner_id"] = str(acct.get("id"))
                    x["owner_label"] = label
                alerts.extend(owner_alerts)
                t = res.get("totals") or {}
                total_cost += float(t.get("cost") or 0)
                total_gmv += float(t.get("gmv") or 0)
                total_orders += float(t.get("order_cnt") or 0)
                owners_done.append({"id": str(acct.get("id")), "label": label, "ok": True})
            except kx.CancelledError:
                logger(f"[实时] 已中断，账号「{label}」未完成")
                raise
            except Exception as e:  # noqa: BLE001
                logger(f"[实时] 账号「{label}」失败: {type(e).__name__}: {e}")
                failures.append({"owner_id": str(acct.get("id")), "owner_label": label,
                                 "account_id": "", "account_name": "", "error": str(e)[:300]})
                owners_done.append({"id": str(acct.get("id")), "label": label, "ok": False,
                                    "error": str(e)[:300]})

        if not any(o["ok"] for o in owners_done):
            raise RuntimeError("全部登录账号实时抓取失败")
        combined = {
            "date": kx.today_str(),
            "fetched_at": time.strftime("%Y-%m-%d %H:%M:%S"),
            "elapsed": round(time.time() - started, 1),
            "accounts": acc_rows,
            "products": prod_rows,
            "totals": {
                "cost": round(total_cost, 2),
                "gmv": round(total_gmv, 2),
                "roi": round(total_gmv / total_cost, 2) if total_cost else 0,
                "order_cnt": int(total_orders),
                "account_rows": len(acc_rows),
                "product_rows": len(prod_rows),
            },
            "failures": failures,
            "owners": owners_done,
            "alerts": alerts,
        }
        kx.save_realtime_cache(combined)
        try:
            rt_history.record(kx.DATA_DIR, combined)
        except Exception as e:  # noqa: BLE001
            logger(f"[实时] 历史留痕写入失败（不影响本次结果）: {type(e).__name__}: {e}")
        if official_accounts:
            try:
                rt_official.save_day(kx.DATA_DIR, kx.today_str(), official_accounts)
            except Exception as e:  # noqa: BLE001
                logger(f"[实时] 官方小时趋势落盘失败（不影响本次结果）: {type(e).__name__}: {e}")
        if official_prev:
            try:
                rt_official.save_day(kx.DATA_DIR, prev_day, official_prev)
                logger(f"[实时] 已补拉并合并昨天（{prev_day}）官方小时数据 {len(official_prev)} 个账户")
            except Exception as e:  # noqa: BLE001
                logger(f"[实时] 昨天官方小时数据落盘失败（不影响本次结果）: {type(e).__name__}: {e}")
        _notify_alerts(alerts, cfg, logger=logger)
        return combined
    finally:
        _task_end(tid)


def _hm_minutes(value, default: str) -> int:
    try:
        hh, mm = str(value or default).split(":")
        return int(hh) * 60 + int(mm)
    except Exception:  # noqa: BLE001
        hh, mm = default.split(":")
        return int(hh) * 60 + int(mm)


def _in_realtime_window(cfg: dict) -> bool:
    tm = time.localtime()
    cur = tm.tm_hour * 60 + tm.tm_min
    a = _hm_minutes(cfg.get("realtime_window_start"), "08:50")
    b = _hm_minutes(cfg.get("realtime_window_end"), "18:05")
    return a <= cur <= b if a <= b else (cur >= a or cur <= b)


def realtime_scheduler_loop():
    """后台自动刷新：网页关闭、只留托盘时也能按间隔抓取并预警"""
    last_attempt = 0.0
    while True:
        time.sleep(20)
        cfg = _config_snapshot()
        if not cfg.get("realtime_auto_refresh"):
            continue
        try:
            interval = max(1, int(cfg.get("realtime_interval_minutes") or 5)) * 60
        except (TypeError, ValueError):
            interval = 300
        now = time.time()
        if now - last_attempt < interval:
            continue
        if not _in_realtime_window(cfg):
            continue
        try:
            cache_age = now - kx.REALTIME_CACHE.stat().st_mtime
        except OSError:
            cache_age = interval + 1
        if cache_age < interval:
            last_attempt = now
            continue
        try:
            owners = _enabled_login_accounts(cfg)
        except RuntimeError as e:
            last_attempt = now
            print(f"[auto] 跳过自动刷新: {e}")
            continue
        last_attempt = now
        print(f"[auto] 开始自动刷新（{len(owners)} 个账号，间隔 {interval // 60} 分钟）")
        try:
            res = collect_realtime(cfg, owners, logger=lambda m: print(f"[auto] {m}"),
                                   blocking=False)
            if res is None:
                print("[auto] 已有任务在获取中，本轮自动刷新跳过")
        except Exception as e:  # noqa: BLE001
            print(f"[auto] 自动刷新失败: {type(e).__name__}: {e}")


def update_scheduler_loop() -> None:
    """后台定时检查更新：只检查并提示，不自动下载、不自动升级"""
    while True:
        time.sleep(30)
        try:
            cfg = _config_snapshot()
            if not cfg.get("update_auto_check", True):
                continue
            hours = _update_check_hours(cfg)
            status = _load_update_status()
            try:
                last = float(status.get("checked_ts") or 0)
            except (TypeError, ValueError):
                last = 0.0
            if time.time() - last < hours * 3600:
                continue
            print(f"[update] 后台定时检查更新（每 {hours} 小时，只提示不升级）")
            try:
                info = api_update_check()
            except Exception as e:  # noqa: BLE001
                print(f"[update] 后台检查失败: {type(e).__name__}: {e}")
                _save_update_status({
                    "checked_ts": time.time(),
                    "checked_at": time.strftime("%Y-%m-%d %H:%M:%S"),
                    "ok": False,
                    "error": f"{type(e).__name__}: {e}"[:300],
                    "current": str(cfg.get("version") or ""),
                    "latest": str(status.get("latest") or ""),
                    "has_update": bool(status.get("has_update")),
                })
                continue
            _save_update_status({
                "checked_ts": time.time(),
                "checked_at": time.strftime("%Y-%m-%d %H:%M:%S"),
                "ok": True,
                "source": info.get("source") or "",
                "current": info.get("current") or "",
                "latest": info.get("latest") or "",
                "has_update": bool(info.get("has_update")),
                "has_asset": bool(info.get("asset")),
            })
            if info.get("has_update"):
                print(f"[update] 后台发现新版本 v{info.get('latest')}"
                      f"（当前 v{info.get('current')}），未自动升级，请在侧栏点「检查更新」处理")
            else:
                print(f"[update] 后台检查完成：已是最新 v{info.get('current')}")
        except Exception as e:  # noqa: BLE001
            print(f"[update] 后台检查线程异常: {type(e).__name__}: {e}")



def api_save_config(body: dict) -> dict:
    """在网页上修改全局配置并写回 config.json（登录账号相关在「账号管理」里保存）"""
    with CFG_LOCK:
        cfg = dict(CFG)
    if "date_offset_days" in body:
        cfg["date_offset_days"] = _as_int(body["date_offset_days"], "日期偏移", 0, 30)
    if "page_size" in body:
        cfg["page_size"] = _as_int(body["page_size"], "页面条数", 10, 100)
    if "manual_login_timeout" in body:
        cfg["manual_login_timeout"] = _as_int(body["manual_login_timeout"], "扫码登录等待", 60, 3600)
    if "headless" in body:
        cfg["headless"] = bool(body["headless"])
    if "filter_by_excel" in body:
        cfg["filter_by_excel"] = bool(body["filter_by_excel"])
    if "auto_backup" in body:
        cfg["auto_backup"] = bool(body["auto_backup"])
    if "backup_limit" in body:
        n = _as_int(body["backup_limit"], "备份数量上限", -1, 999)
        if n == 0:
            raise ValueError("备份数量上限填 -1（不限制）或 1~999")
        cfg["backup_limit"] = n
    if "version" in body:
        v = str(body.get("version") or "").strip()
        if not v:
            raise ValueError("版本号不能为空")
        if len(v) > 32 or not re.fullmatch(r"[A-Za-z0-9._+\-]+", v):
            raise ValueError("版本号只能含字母、数字、点、下划线、加号、减号，长度 ≤ 32")
        cfg["version"] = v
    if "update_repo" in body:
        repo = str(body.get("update_repo") or "").strip().strip("/")
        if repo and not re.fullmatch(r"[\w.-]+/[\w.-]+", repo):
            raise ValueError("update_repo 格式应为 owner/repo")
        cfg["update_repo"] = repo
    if "update_source" in body:
        src = str(body.get("update_source") or "github").strip().lower()
        if src not in ("github", "webdav", "webdav_private", "site"):
            raise ValueError("更新源只能是 github / webdav / webdav_private / site")
        cfg["update_source"] = src
    if "update_site_url" in body:
        site = str(body.get("update_site_url") or "").strip()
        if site and not re.match(r"^https?://", site, re.I):
            raise ValueError("网站更新源地址需以 http:// 或 https:// 开头")
        cfg["update_site_url"] = site.rstrip("/")
    if "update_webdav_path" in body:
        dav_path = str(body.get("update_webdav_path") or kx.DEFAULT_DAV_PATH).strip() or kx.DEFAULT_DAV_PATH
        if not (dav_path.startswith("/") or re.match(r"^https?://", dav_path, re.I)):
            raise ValueError("版本文件路径需以 / 开头（如 /kuaishou/version.json），或填完整 http(s) 地址")
        cfg["update_webdav_path"] = dav_path
    if "update_github_mirror_enabled" in body:
        cfg["update_github_mirror_enabled"] = bool(body["update_github_mirror_enabled"])
    if "update_github_mirror" in body:
        mirror = str(body.get("update_github_mirror") or "").strip()
        if mirror and not re.match(r"^https?://", mirror, re.I):
            raise ValueError("GitHub 镜像地址需以 http:// 或 https:// 开头")
        cfg["update_github_mirror"] = mirror
    if "update_delta_prefer" in body:
        cfg["update_delta_prefer"] = bool(body["update_delta_prefer"])
    if "update_auto_check" in body:
        cfg["update_auto_check"] = bool(body["update_auto_check"])
    if "update_check_interval_hours" in body:
        cfg["update_check_interval_hours"] = _as_int(
            body["update_check_interval_hours"], "后台检查更新间隔（小时）", 1, 168)
    if "update_proxy" in body:
        proxy = str(body.get("update_proxy") or "").strip()
        if proxy and not re.match(r"^https?://", proxy, re.I):
            raise ValueError("代理地址需以 http:// 或 https:// 开头（如 http://127.0.0.1:7897）")
        cfg["update_proxy"] = proxy
    if "realtime_auto_refresh" in body:
        cfg["realtime_auto_refresh"] = bool(body["realtime_auto_refresh"])
    if "realtime_interval_minutes" in body:
        cfg["realtime_interval_minutes"] = _as_int(
            body["realtime_interval_minutes"], "自动刷新间隔（分钟）", 1, 720)
    if "realtime_window_start" in body:
        cfg["realtime_window_start"] = _as_time(body["realtime_window_start"], "自动刷新开始时间")
    if "realtime_window_end" in body:
        cfg["realtime_window_end"] = _as_time(body["realtime_window_end"], "自动刷新结束时间")
    if "realtime_retry_enabled" in body:
        cfg["realtime_retry_enabled"] = bool(body["realtime_retry_enabled"])
    if "realtime_retry_max" in body:
        cfg["realtime_retry_max"] = _as_int(body["realtime_retry_max"], "失败重试次数", 1, 10)
    if isinstance(body.get("web"), dict):
        web = dict(cfg.get("web") or {})
        if body["web"].get("host"):
            host = str(body["web"]["host"]).strip().lower()
            if host not in ("127.0.0.1", "localhost", "::1"):
                raise ValueError("网页监听地址仅支持本机回环地址（127.0.0.1 / localhost / ::1）")
            web["host"] = host
        if body["web"].get("port"):
            web["port"] = _as_int(body["web"]["port"], "端口", 1024, 65535)
        cfg["web"] = web

    _persist_config(cfg)
    print(f"[web] 配置已保存: version={cfg.get('version')} update_source={cfg.get('update_source')} "
          f"auto_backup={cfg.get('auto_backup')} backup_limit={cfg.get('backup_limit')} "
          f"accounts={len(kx.login_accounts(cfg))}")
    return {"ok": True, **api_config()}


def _alert_thresholds(v, with_zero: bool = False) -> dict:
    """校验预警线；with_zero=True 时保留 0（表示取消该账户的预警线）"""
    if not isinstance(v, dict):
        raise ValueError("alert_thresholds 必须是 {账户ID: 预警线} 的对象")
    th = {}
    for k, val in v.items():
        key = str(k).strip()
        if not key.isdigit():
            raise ValueError(f"账户ID 不合法: {key}")
        if val in (None, ""):
            if with_zero:
                th[key] = 0.0
            continue
        try:
            num = round(float(val), 2)
        except (TypeError, ValueError):
            raise ValueError(f"账户 {key} 的预警线必须是数字")
        if num > 10_000_000:
            raise ValueError(f"账户 {key} 的预警线过大")
        if num <= 0:
            if with_zero:
                th[key] = 0.0
            continue
        th[key] = num
    return th


def api_save_login_account(body: dict) -> dict:
    """新增 / 修改一个快手小店登录账号（账号与其月度表一对一）"""
    with CFG_LOCK:
        cfg = dict(CFG)
    accounts = [dict(a) for a in kx.login_accounts(cfg)]
    aid = str(body.get("id") or "").strip()
    cur = next((a for a in accounts if str(a.get("id")) == aid), None)

    if cur is None:
        cur = {
            "id": uuid.uuid4().hex[:8],
            "label": "",
            "login_account": "",
            "password": "",
            "login_role": "auto",
            "excel_dir": "",
            "excel_path": "",
            "roi_book_path": "",
            "enabled": True,
            "include_accounts": [],
            "exclude_accounts": [],
            "alert_thresholds": {},
            "alert_cooldown_minutes": 30,
            "legacy_profile": False,
        }
        accounts.append(cur)

    if "label" in body or not cur.get("label"):
        label = str(body.get("label") or "").strip()
        cur["label"] = label or cur.get("login_account") or f"账号 {len(accounts)}"
    if "login_account" in body:
        login = str(body.get("login_account") or "").strip()
        for other in accounts:
            if other is cur:
                continue
            if str(other.get("login_account") or "") == login and login:
                raise ValueError(f"手机号 {login} 已被账号「{other.get('label')}」使用")
        cur["login_account"] = login
    if body.get("password"):
        cur["password"] = app_secret.protect_text(str(body["password"]))
    if "login_role" in body:
        role = str(body.get("login_role") or "auto").strip().lower()
        if role not in ("auto", "owner", "staff"):
            raise ValueError("登录身份只能是 auto / owner / staff")
        cur["login_role"] = role
    if "excel_dir" in body:
        d = str(body.get("excel_dir") or "").strip()
        if d:
            try:
                Path(d).mkdir(parents=True, exist_ok=True)
            except Exception as e:  # noqa: BLE001
                raise ValueError(f"月度表目录不可用: {e}")
        cur["excel_dir"] = d
    if "excel_path" in body:
        p = str(body.get("excel_path") or "").strip()
        if p and Path(p).suffix.lower() not in EXCEL_SUFFIXES:
            raise ValueError("月度表仅支持 .xlsx / .xlsm 格式")
        cur["excel_path"] = p
    if "roi_book_path" in body:
        p = str(body.get("roi_book_path") or "").strip()
        if p and Path(p).suffix.lower() not in EXCEL_SUFFIXES:
            raise ValueError("核算表仅支持 .xlsx / .xlsm 格式")
        cur["roi_book_path"] = p
    if "enabled" in body:
        cur["enabled"] = bool(body["enabled"])
    if "include_accounts" in body:
        cur["include_accounts"] = _as_ids(body["include_accounts"])
    if "exclude_accounts" in body:
        cur["exclude_accounts"] = _as_ids(body["exclude_accounts"])
    if "alert_thresholds" in body:
        # 增量合并：本次提交的账户覆盖或删除（0 = 删除），未提交的账户保持原配置
        patch = _alert_thresholds(body.get("alert_thresholds") or {}, with_zero=True)
        merged = dict(cur.get("alert_thresholds") or {})
        for aid, val in patch.items():
            if val > 0:
                merged[aid] = val
            else:
                merged.pop(aid, None)
        cur["alert_thresholds"] = merged
    if "alert_cooldown_minutes" in body:
        cur["alert_cooldown_minutes"] = _as_int(
            body["alert_cooldown_minutes"], "预警冷却时间（分钟）", 0, 1440)

    if (not str(cur.get("login_account") or "").strip()
            and not str(cur.get("excel_dir") or "").strip()
            and not str(cur.get("excel_path") or "").strip()):
        raise ValueError("请至少填写登录手机号或月度表目录")

    cfg["accounts"] = accounts
    _persist_config(cfg)
    login_log = (str(cur.get("login_account") or "")[:3] + "****") if cur.get("login_account") else "（用登录态）"
    print(f"[account] 已保存登录账号: id={cur['id']} label={cur.get('label')} "
          f"login={login_log} excel={cur.get('excel_path')} enabled={cur.get('enabled')}")
    return {"ok": True, "login_accounts": _login_accounts_public(cfg)}


def api_delete_login_account(body: dict) -> dict:
    aid = str(body.get("id") or "").strip()
    if not aid:
        raise ValueError("缺少账号 id")
    with CFG_LOCK:
        cfg = dict(CFG)
    before = kx.login_accounts(cfg)
    target = next((a for a in before if str(a.get("id")) == aid), None)
    if target is None:
        raise ValueError("账号不存在")
    cfg["accounts"] = [a for a in before if str(a.get("id")) != aid]
    _persist_config(cfg)
    print(f"[account] 已删除登录账号: id={aid} label={target.get('label')}，"
          f"剩余 {len(cfg['accounts'])} 个（浏览器登录态目录保留）")
    return {"ok": True, "login_accounts": _login_accounts_public(cfg)}


def _pick_owner(cfg: dict, owner_id: str | None) -> dict:
    acct = kx.find_login_account(cfg, owner_id) if owner_id else None
    if acct is None:
        acct = _enabled_login_accounts(cfg)[0]
    return acct


def api_syt_export(owner_id: str | None = None, logger=print) -> dict:
    """下载生意通：上一周 + 近30日"""
    cfg = _config_snapshot()
    acct = _pick_owner(cfg, owner_id)
    ecfg = kx.account_cfg(cfg, acct)
    logger(f"[syt] 使用账号「{acct.get('label') or acct.get('id')}」")
    return export_syt.run_export(ecfg, logger=logger)


def api_week_cache(body: dict) -> dict:
    start = str(body.get("start") or "").strip()
    end = str(body.get("end") or "").strip()
    rs = str(body.get("range_start") or "").strip()
    re_ = str(body.get("range_end") or "").strip()
    if not all((start, end, rs, re_)):
        raise ValueError("缺少日期参数（start/end/range_start/range_end）")
    return week_data.check_cache(start, end, rs, re_)


def api_roi_check(body: dict) -> dict:
    from openpyxl import load_workbook
    start = str(body.get("start") or "").strip()
    end = str(body.get("end") or "").strip()
    rs = str(body.get("range_start") or "").strip()
    re_ = str(body.get("range_end") or "").strip()
    if not all((start, end, rs, re_)):
        raise ValueError("缺少日期参数（start/end/range_start/range_end）")
    cfg = _config_snapshot()
    acct = _pick_owner(cfg, str(body.get("owner") or "").strip() or None)
    ecfg = kx.account_cfg(cfg, acct)
    raw = str(ecfg.get("roi_book_path") or "").strip()
    if not raw:
        return {"exists": False, "reason": "未配置核算表"}
    book = kx.resolve_path(raw)
    if not book.exists():
        return {"exists": False, "reason": "核算表不存在"}
    label7 = merge_roi.date_label(merge_roi._parse(start), merge_roi._parse(end))
    wb = load_workbook(book)
    try:
        blocks = merge_roi.detect_periods(wb[merge_roi.SHEET_PROFIT])
    finally:
        wb.close()
    dup = [b for b in blocks if b["label"] == label7]
    return {"exists": bool(dup), "label": label7,
            "first": dup[-1]["first"] if dup else None,
            "total": dup[-1]["total"] if dup else None}


def api_week_collect(body: dict, logger=print) -> dict:
    """拉取周数据：磁力金牛花费/成交 + 生意通退款率，只生成预览不写表"""
    start = str(body.get("start") or "").strip()
    end = str(body.get("end") or "").strip()
    rs = str(body.get("range_start") or "").strip()
    re_ = str(body.get("range_end") or "").strip()
    if not all((start, end, rs, re_)):
        raise ValueError("缺少日期参数（start/end/range_start/range_end）")
    cfg = _config_snapshot()
    acct = _pick_owner(cfg, str(body.get("owner") or "").strip() or None)
    ecfg = kx.account_cfg(cfg, acct)
    if not ecfg.get("roi_book_path"):
        raise ValueError("该账号未配置核算表路径，请到「账号管理」填写")
    logger(f"[week] 使用账号「{acct.get('label') or acct.get('id')}」")
    return week_data.collect(ecfg, start, end, rs, re_,
                             reuse=bool(body.get("reuse", True)), logger=logger)


def api_week_retry(body: dict, logger=print) -> dict:
    """手动重试某个区间里失败的账户，然后重新生成预览（复用已导出数据）"""
    start = str(body.get("start") or "").strip()
    end = str(body.get("end") or "").strip()
    rs = str(body.get("range_start") or "").strip()
    re_ = str(body.get("range_end") or "").strip()
    if not all((start, end, rs, re_)):
        raise ValueError("缺少日期参数（start/end/range_start/range_end）")
    range_key = str(body.get("range") or "").strip()
    if range_key not in ("7", "30"):
        raise ValueError("range 只能是 7 或 30")
    cfg = _config_snapshot()
    acct = _pick_owner(cfg, str(body.get("owner") or "").strip() or None)
    ecfg = kx.account_cfg(cfg, acct)
    ids = [str(x).strip() for x in (body.get("account_ids") or []) if str(x).strip()]
    if not ids:
        pv = week_data.load_preview(start, end) or {}
        ids = sorted({str(f.get("account_id")) for f in (pv.get("failures") or [])
                      if str(f.get("range")) == range_key and f.get("account_id")})
    if not ids:
        raise ValueError(f"{range_key} 日没有失败账户需要重试")
    logger(f"[week] 重试 {range_key} 日失败账户：{','.join(ids)}")
    week_data.retry(ecfg, start, end, rs, re_, range_key, ids, logger=logger)
    return week_data.collect(ecfg, start, end, rs, re_, reuse=True, logger=logger)


def api_roi_merge(body: dict, logger=print) -> dict:
    """写退款率 / 盈利两张表"""
    start = str(body.get("start") or "").strip()
    end = str(body.get("end") or "").strip()
    rs = str(body.get("range_start") or "").strip()
    re_ = str(body.get("range_end") or "").strip()
    if not all((start, end, rs, re_)):
        raise ValueError("缺少日期参数（start/end/range_start/range_end）")
    cfg = _config_snapshot()
    acct = _pick_owner(cfg, str(body.get("owner") or "").strip() or None)
    ecfg = kx.account_cfg(cfg, acct)
    if not ecfg.get("roi_book_path"):
        raise ValueError("该账号未配置核算表路径，请到「账号管理」填写")

    items = None
    if body.get("use_preview"):
        pv = week_data.load_preview(start, end)
        if not pv:
            raise ValueError("没有找到该周期的预览数据，请先点「拉取周数据」")
        if pv.get("range_start") != rs or pv.get("range_end") != re_:
            raise ValueError("预览数据的 30 日区间与当前选择不一致，请重新拉取")
        items = pv.get("items")
        if not items:
            raise ValueError("预览数据为空，请重新拉取")

    logger(f"[roi] 使用账号「{acct.get('label') or acct.get('id')}」"
           + ("（使用预览数据）" if items else ""))
    return merge_roi.run_merge(ecfg, start, end, rs, re_, items=items,
                               backup=bool(cfg.get("auto_backup", True)),
                               save=not bool(body.get("dry_run")),
                               overwrite=bool(body.get("overwrite")), logger=logger)


def api_preview(start: str, end: str, only_accounts: list[str] | None = None,
                only_owners: list[str] | None = None) -> dict:
    cfg = _config_snapshot()
    owners = [a for a in kx.login_accounts(cfg) if a.get("enabled", True) is not False]
    if only_owners:
        wanted_owners = {str(x) for x in only_owners}
        owners = [a for a in owners if str(a.get("id")) in wanted_owners]

    sources: list[tuple[dict | None, Path]] = []
    for a in owners:
        d = _owner_export_dir(start, end, a)
        if (d / "accounts.csv").exists():
            sources.append((a, d))
    if not sources:
        legacy = _export_dir(start, end)
        if (legacy / "accounts.csv").exists():
            sources.append((owners[0] if owners else None, legacy))

    accs, prods = [], []
    for owner, d in sources:
        a_rows = _read_csv(d / "accounts.csv")
        p_rows = _read_csv(d / "products.csv")
        if owner is not None:
            a_rows = _tag_accounts(a_rows, owner)
            p_rows = _tag_accounts(p_rows, owner)
        accs.extend(a_rows)
        prods.extend(p_rows)

    if only_accounts:
        accs = [a for a in accs if a["account_id"] in only_accounts]
        prods = [p for p in prods if p["account_id"] in only_accounts]

    # 勾选账户即使没进 CSV（未在月度表 / 拉取失败）也要在预览里出现
    failed: dict[tuple, str] = {}
    for owner, d in sources:
        sp = d / "summary.json"
        if not sp.exists():
            continue
        try:
            sj = json.loads(sp.read_text(encoding="utf-8"))
        except Exception:
            continue
        oid = str(owner.get("id")) if owner else ""
        for f in sj.get("failures") or []:
            failed[(oid, str(f.get("account_id") or ""))] = str(f.get("error") or "拉取失败")

    have = {(str(a.get("owner_id") or ""), str(a["account_id"])) for a in accs}
    if sources:
        cached = _cached_accounts(_config_snapshot())
        want_owners = {str(x) for x in (only_owners or [])}
        want_ids = {str(x) for x in (only_accounts or [])}
        # 只把本次导出实际请求过的账户补成失败行，未勾选的账户不展示
        requested: set[tuple] = set()
        for owner, d in sources:
            sp = d / "summary.json"
            if not sp.exists():
                continue
            try:
                sj = json.loads(sp.read_text(encoding="utf-8"))
            except Exception:
                continue
            oid = str(owner.get("id")) if owner else ""
            for item in sj.get("accounts_requested") or []:
                aid = str(item.get("account_id") or "")
                if aid:
                    requested.add((oid, aid))
        for t in cached:
            oid, aid = str(t.get("owner_id") or ""), str(t.get("id"))
            if want_owners and oid not in want_owners:
                continue
            if want_ids and aid not in want_ids:
                continue
            if (oid, aid) in have:
                continue
            if requested and (oid, aid) not in requested:
                continue
            have.add((oid, aid))
            accs.append({
                "date": start if start == end else f"{start}~{end}",
                "owner_id": oid,
                "owner_label": t.get("owner_label") or "",
                "account_id": aid,
                "account_name": t.get("name") or "",
                "cost": 0, "gmv": 0, "order_cnt": 0, "product_count": 0, "roi": 0,
                "failed": True,
                "error": failed.get((oid, aid), "拉取失败"),
            })

    # 每个账户挂上主商品（消耗最大的那个）
    primary: dict[tuple, tuple] = {}
    for pr in prods:
        try:
            score = (float(pr.get("cost") or 0), float(pr.get("gmv") or 0))
        except (TypeError, ValueError):
            score = (0.0, 0.0)
        key = (pr.get("owner_id"), pr["account_id"])
        cur = primary.get(key)
        if cur is None or score > cur[0]:
            primary[key] = (score, pr.get("product_id") or "", pr.get("product_name") or "")
    for a in accs:
        item = primary.get((a.get("owner_id"), a["account_id"]))
        if item:
            a["product_id"], a["product_name"] = item[1], item[2]

    total_cost = round(sum(float(a["cost"]) for a in accs), 2)
    total_gmv = round(sum(float(a["gmv"]) for a in accs), 2)
    return {
        "start": start, "end": end,
        "exists": bool(sources),
        "owners": [{"id": str(a.get("id")), "label": a.get("label") or a.get("id")} for a, _ in sources if a],
        "accounts": accs,
        "products": prods,
        "totals": {
            "cost": total_cost,
            "gmv": total_gmv,
            "roi": round(total_gmv / total_cost, 2) if total_cost else 0,
            "account_rows": len(accs),
            "product_rows": len(prods),
        },
        "files": {
            "dir": str(sources[0][1]) if sources else str(_export_dir(start, end)),
            "accounts_csv": str(sources[0][1] / "accounts.csv") if sources else "",
            "products_csv": str(sources[0][1] / "products.csv") if sources else "",
            "xlsx": str(sources[0][1] / f"明细_{start}_{end}.xlsx") if sources else "",
        },
        "owner_files": [{
            "owner_id": str(a.get("id")),
            "owner_label": str(a.get("label") or a.get("id")),
            "dir": str(d),
            "accounts_csv": str(d / "accounts.csv"),
            "products_csv": str(d / "products.csv"),
            "products_raw_csv": str(d / "products_raw.csv"),
            "products_raw_exists": (d / "products_raw.csv").exists(),
            "xlsx": str(d / f"明细_{start}_{end}.xlsx"),
        } for a, d in sources if a is not None],
    }


APP_EXE = "快手数据工作台.exe"
UPDATE_DIR = kx.BASE / "updates"
UPDATE_PROGRESS = UPDATE_DIR / "update_progress.json"
UPDATER_PS1 = UPDATE_DIR / "apply_update.ps1"
UPDATER_ALIVE = UPDATE_DIR / "updater_alive.txt"


def _ver_tuple(v) -> tuple:
    nums = re.findall(r"\d+", str(v))
    return tuple(int(n) for n in nums[:6]) or (0,)


# ---------------------------------------------------------------------------
# 更新检查：统一错误上下文与日志
# 目标：失败时日志里能直接看到「哪个地址、什么状态码、服务端返回了什么」，
# 便于事后排查（尤其是私有 WebDAV 路径写错、跨设备网络不通、GitHub 私有仓库缺 token）。
# ---------------------------------------------------------------------------
class UpdateError(RuntimeError):
    """带上下文的更新检查失败（source/url/status/detail/hint）"""

    def __init__(self, message: str, *, source: str = "", url: str = "", status: int = 0,
                 detail: str = "", hint: str = ""):
        super().__init__(message)
        self.update_context = {
            "source": source,
            "url": url,
            "status": status,
            "detail": detail,
            "hint": hint,
        }


def _mask_url(url: str) -> str:
    """日志里隐藏 URL 中的账号密码与查询串里的敏感值"""
    try:
        from urllib.parse import urlsplit, urlunsplit
        sp = urlsplit(str(url))
        netloc = sp.netloc
        if "@" in netloc:
            netloc = "***@" + netloc.split("@", 1)[1]
        return urlunsplit((sp.scheme, netloc, sp.path, sp.query, ""))
    except Exception:  # noqa: BLE001
        return str(url)


def _error_body(e: Exception, limit: int = 400) -> str:
    """读取 HTTPError 响应体（WebDAV 多为 XML，GitHub 为 JSON），压成一行"""
    try:
        raw = e.read()  # type: ignore[attr-defined]
    except Exception:  # noqa: BLE001
        return ""
    try:
        text = raw[:limit].decode("utf-8", "replace")
    except Exception:  # noqa: BLE001
        return ""
    return " ".join(text.split())


def _status_hint(code: int, source: str, body: str = "") -> str:
    dav = source in ("webdav", "webdav_private")
    low = (body or "").lower()
    if not dav and (code in (403, 429) and "rate limit" in low):
        return ("GitHub 接口被限流：未登录时按出口 IP 共享每小时 60 次（同一网络/代理下所有机器一起算）。"
                "可稍等一小时再试、配置环境变量 GITHUB_TOKEN，或把更新源换成 WebDAV")
    if code in (401, 403):
        return ("认证失败：检查 WebDAV 用户名/密码；私有 WebDAV 还要确认口令与生成时一致"
                if dav else "认证失败：私有仓库需配置 GITHUB_TOKEN，或 token 没有 repo 权限")
    if code == 404:
        if dav:
            return ("404 = 该地址下没有这个文件。版本文件路径保存在各设备自己的 config.json 里，"
                    "换设备后可能不同；请核对「版本文件路径」与 WebDAV 上的实际文件名/目录，"
                    "并确认这台设备访问的是同一个 WebDAV 站点")
        return "404 = 仓库或 Release 不存在；私有仓库未配置 token 时 GitHub 同样返回 404"
    if code == 405:
        return "405 = 服务端不接受该请求方法，可能填的是普通网页地址而不是 WebDAV 地址"
    if code == 429:
        return "429 = 请求太频繁（GitHub 限流），稍后再试"
    if 500 <= code < 600:
        return "服务端错误，稍后重试或联系 WebDAV 提供方"
    return ""


def _log_http_failure(where: str, url: str, code: int, reason: str, body: str, hint: str,
                      elapsed: float, source: str) -> None:
    print(f"[update] {where}失败: HTTP {code} {reason} | source={source} url={_mask_url(url)} "
          f"| 用时 {elapsed:.1f}s" + (f" | 提示: {hint}" if hint else ""))
    if body:
        print(f"[update] {where}响应体: {body}")


def _log_network_failure(where: str, url: str, reason, elapsed: float, source: str) -> str:
    print(f"[update] {where}网络错误: {reason} | source={source} url={_mask_url(url)} | 用时 {elapsed:.1f}s")
    return (f"无法连接 {_mask_url(url)}：{reason}"
            "（检查网络/DNS/代理，跨设备使用时确认该设备能访问同一地址）")


def _github_token() -> str:
    """GitHub 访问令牌：优先 GITHUB_TOKEN，兼容 GH_TOKEN"""
    return (os.environ.get("GITHUB_TOKEN") or os.environ.get("GH_TOKEN") or "").strip()


def _update_cache_path() -> Path:
    return kx.DATA_DIR / "update_cache.json"


def _load_update_cache() -> dict:
    """上次成功的 Release 结果（含 ETag），用于条件请求，避免反复消耗 GitHub 配额"""
    try:
        raw = _update_cache_path().read_text(encoding="utf-8")
        data = json.loads(raw)
        return data if isinstance(data, dict) else {}
    except Exception:  # noqa: BLE001
        return {}


def _save_update_cache(payload: dict) -> None:
    try:
        path = _update_cache_path()
        path.parent.mkdir(parents=True, exist_ok=True)
        tmp = path.with_suffix(".tmp")
        tmp.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
        os.replace(tmp, path)
    except Exception as e:  # noqa: BLE001
        print(f"[update] 写缓存失败（不影响本次结果）: {type(e).__name__}: {e}")


def _update_status_path() -> Path:
    return kx.DATA_DIR / "update_status.json"


def _load_update_status() -> dict:
    """后台定时检查的结果：落盘保存，重启后仍能看到上次检查时间和结论"""
    try:
        data = json.loads(_update_status_path().read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except Exception:  # noqa: BLE001
        return {}


def _save_update_status(payload: dict) -> None:
    try:
        path = _update_status_path()
        path.parent.mkdir(parents=True, exist_ok=True)
        tmp = path.with_suffix(".tmp")
        tmp.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
        os.replace(tmp, path)
    except Exception as e:  # noqa: BLE001
        print(f"[update] 写检查状态失败: {type(e).__name__}: {e}")


def _update_check_hours(cfg: dict) -> int:
    try:
        hours = int(cfg.get("update_check_interval_hours") or 2)
    except (TypeError, ValueError):
        hours = 2
    return max(1, min(hours, 168))


def public_update_status(cfg: dict) -> dict:
    """给页面用的后台检查结果（不含资产信息，只用来提示）"""
    st = _load_update_status()
    return {
        "enabled": bool(cfg.get("update_auto_check", True)),
        "interval_hours": _update_check_hours(cfg),
        "checked_at": st.get("checked_at") or "",
        "ok": bool(st.get("ok")),
        "current": st.get("current") or "",
        "latest": st.get("latest") or "",
        "has_update": bool(st.get("has_update")),
        "error": str(st.get("error") or "")[:300],
    }


GITHUB_API_BASE = (os.environ.get("PDW_GITHUB_API_BASE") or "https://api.github.com").rstrip("/")


def _github_release(cfg: dict) -> dict:
    """取 GitHub 最新 Release（私有仓库可用环境变量 GITHUB_TOKEN）"""
    repo = str(cfg.get("update_repo") or "").strip().strip("/")
    if not repo:
        raise UpdateError("未配置 update_repo（格式：owner/repo）", source="github",
                          hint="在设置里填写 owner/repo，例如 ShiMi-y/personal-data-workbench")
    url = f"{GITHUB_API_BASE}/repos/{repo}/releases/latest"
    token = _github_token()
    cache = _load_update_cache()
    cached_ok = bool(cache.get("body")) and cache.get("url") == url
    if cached_ok and time.time() - float(cache.get("saved_at") or 0) < 300:
        print("[update] GitHub 命中本地缓存（5 分钟内已查过），不消耗接口配额")
        return cache["body"]
    headers = {"Accept": "application/vnd.github+json", "User-Agent": "kuaishou-roi-workbench"}
    if token:
        headers["Authorization"] = f"Bearer {token}"
    if cached_ok and cache.get("etag"):
        headers["If-None-Match"] = cache["etag"]
    req = urllib.request.Request(url, headers=headers)
    print(f"[update] GitHub 请求: {url} | token={'有' if token else '无'} "
          f"| 代理={'有' if str(cfg.get('update_proxy') or '').strip() else '无'}"
          + (f" | 条件请求 etag={cache['etag'][:18]}…" if headers.get("If-None-Match") else ""))
    started = time.time()
    try:
        with _update_opener(cfg).open(req, timeout=20) as r:
            raw = r.read().decode("utf-8", "replace")
            etag = r.headers.get("ETag") or ""
            remain = r.headers.get("X-RateLimit-Remaining")
            reset = r.headers.get("X-RateLimit-Reset")
            if remain is not None:
                print(f"[update] GitHub 配额: 剩余 {remain}" +
                      (f"，重置时间 {time.strftime('%H:%M:%S', time.localtime(int(reset)))}" if reset else ""))
    except urllib.error.HTTPError as e:
        if e.code == 304 and cached_ok:
            print("[update] GitHub 返回 304（内容未变，条件请求不计配额），使用本地缓存")
            _save_update_cache({"url": url, "etag": cache.get("etag") or "",
                                "body": cache["body"], "saved_at": time.time()})
            return cache["body"]
        body = _error_body(e)
        hint = _status_hint(e.code, "github", body)
        remain = e.headers.get("X-RateLimit-Remaining") if getattr(e, "headers", None) else None
        reset = e.headers.get("X-RateLimit-Reset") if getattr(e, "headers", None) else None
        if remain is not None:
            print(f"[update] GitHub 配额: 剩余 {remain}" +
                  (f"，重置时间 {time.strftime('%H:%M:%S', time.localtime(int(reset)))}" if reset else ""))
        _log_http_failure("GitHub ", url, e.code, str(e.reason), body, hint, time.time() - started, "github")
        raise UpdateError(f"GitHub 返回 HTTP {e.code} {e.reason}" + (f"：{hint}" if hint else ""),
                          source="github", url=_mask_url(url), status=e.code,
                          detail=body, hint=hint) from e
    except urllib.error.URLError as e:
        msg = _log_network_failure("GitHub ", url, e.reason, time.time() - started, "github")
        raise UpdateError(msg, source="github", url=_mask_url(url), detail=str(e.reason),
                          hint="GitHub 直连不稳定时可改用镜像或配置代理") from e
    try:
        data = json.loads(raw)
    except Exception as e:  # noqa: BLE001
        print(f"[update] GitHub 返回不是 JSON: {raw[:200]!r}")
        raise UpdateError("GitHub 返回内容不是合法 JSON（可能被代理/镜像拦截）",
                          source="github", url=_mask_url(url), detail=raw[:400]) from e
    print(f"[update] GitHub 成功: tag={data.get('tag_name')} 资产数={len(data.get('assets') or [])} "
          f"用时 {time.time() - started:.1f}s")
    _save_update_cache({"url": url, "etag": etag, "body": data, "saved_at": time.time()})
    return data


def _dav_conf(source: str = "webdav") -> dict:
    if source == "webdav_private":
        conf = app_secret.load_private()
        if not conf:
            raise RuntimeError("缺少私有 WebDAV 文件 webdav_private.dat（放到程序目录后重试）")
        return conf
    conf = app_secret.load_webdav()
    if not conf:
        raise RuntimeError("未配置 WebDAV（请在设置里填写地址、用户名、密码并保存）")
    return conf


def _dav_opener(conf: dict):
    from urllib.request import (HTTPDigestAuthHandler, HTTPPasswordMgrWithDefaultRealm,
                                build_opener)
    pm = HTTPPasswordMgrWithDefaultRealm()
    pm.add_password(None, conf["url"], conf.get("username", ""), conf.get("password", ""))
    return build_opener(HTTPDigestAuthHandler(pm))


def _dav_url(conf: dict, path: str) -> str:
    if path.startswith("http://") or path.startswith("https://"):
        return path
    base = conf["url"].rstrip("/")
    return base + (path if path.startswith("/") else "/" + path)


def _dav_list_dir(conf: dict, url: str, limit: int = 15) -> list[str]:
    """列 WebDAV 同目录文件名，帮助判断「版本文件路径/文件名写错」"""
    parent = url.rstrip("/").rsplit("/", 1)[0] + "/"
    try:
        req = urllib.request.Request(parent, method="PROPFIND",
                                     headers={"Depth": "1", "User-Agent": "kuaishou-roi-workbench"})
        with _dav_opener(conf).open(req, timeout=10) as r:
            xml = r.read(400_000).decode("utf-8", "replace")
    except Exception as e:  # noqa: BLE001
        return [f"(列目录失败: {type(e).__name__}: {e})"]
    self_name = url.rstrip("/").rsplit("/", 2)[-2] if url.rstrip("/").count("/") >= 3 else ""
    names: list[str] = []
    for m in re.finditer(r"<[^>]*:?href[^>]*>([^<]+)</[^>]*:?href>", xml):
        name = m.group(1).strip().rstrip("/").rsplit("/", 1)[-1]
        if not name or name == self_name:
            continue
        if name not in names:
            names.append(name)
    return names[:limit] or ["(目录为空或无权限列出)"]


def _dav_probe_version(conf: dict, base: str, names: list[str], limit: int = 3) -> list[str]:
    """在列出的子目录里并发找 version*.json，帮助定位「版本文件放错目录」"""
    import concurrent.futures as _cf
    dirs = [n for n in names if "." not in n and not n.startswith("(")][:limit]
    if not dirs:
        return []

    def probe(name: str) -> list[str]:
        url = base.rstrip("/") + "/" + name + "/"
        try:
            req = urllib.request.Request(url, method="PROPFIND",
                                         headers={"Depth": "1", "User-Agent": "kuaishou-roi-workbench"})
            with _dav_opener(conf).open(req, timeout=6) as r:
                xml = r.read(300_000).decode("utf-8", "replace")
        except Exception:  # noqa: BLE001
            return []
        hits = []
        for m in re.finditer(r"<[^>]*:?href[^>]*>([^<]+)</[^>]*:?href>", xml):
            fn = m.group(1).strip().rstrip("/").rsplit("/", 1)[-1]
            low = fn.lower()
            if low.endswith(".json") and "version" in low:
                hits.append(url + fn)
        return hits

    found: list[str] = []
    with _cf.ThreadPoolExecutor(max_workers=3) as ex:
        for hits in ex.map(probe, dirs):
            for h in hits:
                if h not in found:
                    found.append(h)
    return found[:5]


def _dav_release(cfg: dict) -> dict:
    """从 WebDAV 读取 version.json（Digest 认证）"""
    source = str(cfg.get("update_source") or "webdav").lower()
    conf = _dav_conf(source)
    path = str(cfg.get("update_webdav_path") or kx.DEFAULT_DAV_PATH).strip() or kx.DEFAULT_DAV_PATH
    bundled = str(conf.get("update_webdav_path") or "").strip()
    if (source == "webdav_private" and bundled and bundled not in kx.LEGACY_DAV_PATHS
            and path == kx.DEFAULT_DAV_PATH and bundled != path):
        print(f"[update] 私有文件内含版本路径 {bundled}，本机为默认值，按私有文件为准")
        path = bundled
    url = _dav_url(conf, path)
    opener = _dav_opener(conf)
    req = urllib.request.Request(url, headers={"User-Agent": "kuaishou-roi-workbench"})
    print(f"[update] WebDAV 请求: {_mask_url(url)} | source={source} "
          f"| 用户名={conf.get('username') or '(空)'} | 口令已解锁={'是' if app_secret.private_status().get('unlocked') else '否/不适用'}")
    started = time.time()
    try:
        with opener.open(req, timeout=20) as r:
            raw = r.read()
            ctype = str(r.headers.get("Content-Type") or "")
    except urllib.error.HTTPError as e:
        body = _error_body(e)
        hint = _status_hint(e.code, source)
        _log_http_failure("WebDAV ", url, e.code, str(e.reason), body, hint, time.time() - started, source)
        if e.code == 404:
            listing = _dav_list_dir(conf, url)
            ok_list = bool(listing) and not listing[0].startswith("(")
            if ok_list:
                base = url.rsplit('/', 1)[0] + '/'
                print(f"[update] WebDAV 同目录可见内容（{_mask_url(base)}）: " + ", ".join(listing))
                hint += "；同目录可见：" + ", ".join(listing)
                found = _dav_probe_version(conf, base, listing)
                if found:
                    print("[update] 在子目录找到疑似版本文件: " + ", ".join(_mask_url(x) for x in found))
                    hint += "；在子目录里找到：" + ", ".join(_mask_url(x) for x in found) \
                            + "（把「版本文件路径」改成对应路径即可）"
            else:
                print(f"[update] WebDAV 同目录无法列出: {listing[0] if listing else '空'}")
        raise UpdateError(f"WebDAV 返回 HTTP {e.code} {e.reason}" + (f"：{hint}" if hint else ""),
                          source=source, url=_mask_url(url), status=e.code,
                          detail=body, hint=hint) from e
    except urllib.error.URLError as e:
        msg = _log_network_failure("WebDAV ", url, e.reason, time.time() - started, source)
        raise UpdateError(msg, source=source, url=_mask_url(url), detail=str(e.reason),
                          hint="确认这台设备能访问该 WebDAV 地址（同一网络/VPN），以及地址端口是否正确") from e
    try:
        info = json.loads(raw.decode("utf-8", "replace"))
    except Exception as e:  # noqa: BLE001
        preview = " ".join(raw[:300].decode("utf-8", "replace").split())
        print(f"[update] WebDAV 返回内容不是 JSON: Content-Type={ctype} 内容={preview!r}")
        raise UpdateError(f"版本文件不是合法 JSON（{_mask_url(url)}，Content-Type={ctype or '未知'}）",
                          source=source, url=_mask_url(url), detail=preview,
                          hint="确认该地址指向 version.json 本身，而不是目录页面/登录页面") from e
    print(f"[update] WebDAV 成功: version={info.get('version')} download={info.get('download') or info.get('url')} "
          f"用时 {time.time() - started:.1f}s")
    dl = str(info.get("download") or info.get("url") or "").strip()
    if dl and not dl.startswith("http"):
        dl = f"{path.rsplit('/', 1)[0]}/{dl}"
    delta = info.get("delta") if isinstance(info.get("delta"), dict) else None
    if delta:
        d_dl = str(delta.get("download") or delta.get("url") or "").strip()
        if d_dl and not d_dl.startswith("http"):
            d_dl = f"{path.rsplit('/', 1)[0]}/{d_dl}"
        raw_from = delta.get("from")
        if isinstance(raw_from, list):
            from_spec = [str(x).strip().lstrip("vV") for x in raw_from if str(x).strip()]
        else:
            from_spec = str(raw_from or "").strip().lstrip("vV")
        delta = {"from": from_spec,
                 "download": d_dl,
                 "size": delta.get("size"),
                 "sha256": str(delta.get("sha256") or "").strip()}
    return {
        "version": str(info.get("version") or "").strip().lstrip("vV"),
        "notes": str(info.get("notes") or "")[:2000],
        "download": dl,
        "size": info.get("size"),
        "sha256": str(info.get("sha256") or "").strip(),
        "delta": delta,
    }


def api_webdav_status() -> dict:
    conf = app_secret.load_webdav()
    private = app_secret.private_status()
    return {
        "configured": bool(conf),
        "url": (conf or {}).get("url", ""),
        "username": (conf or {}).get("username", ""),
        "has_password": bool((conf or {}).get("password")),
        "private_ready": private["ready"],
        "private_legacy": private["legacy"],
        "private_unlocked": private["unlocked"],
    }


def api_webdav_save(body: dict) -> dict:
    if body.get("clear"):
        app_secret.clear_webdav()
        print("[webdav] 已清除本机保存的连接信息")
        return {"ok": True, **api_webdav_status()}
    old = app_secret.load_webdav() or {}
    url = str(body.get("url") or "").strip().rstrip("/")
    user = str(body.get("username") or "").strip()
    pwd = str(body.get("password") or "")
    if not re.match(r"^https?://", url):
        raise ValueError("WebDAV 地址必须以 http:// 或 https:// 开头")
    if not user:
        raise ValueError("WebDAV 用户名不能为空")
    if not pwd:
        pwd = str(old.get("password") or "")
    if not pwd:
        raise ValueError("WebDAV 密码不能为空")
    app_secret.save_webdav(url, user, pwd)
    print("[webdav] 连接信息已加密保存到本机")
    return {"ok": True, **api_webdav_status()}


def api_webdav_test(source: str | None = None) -> dict:
    if not source:
        with CFG_LOCK:
            source = str(CFG.get("update_source") or "webdav")
    conf = _dav_conf(source)
    opener = _dav_opener(conf)
    req = urllib.request.Request(conf["url"].rstrip("/") + "/", method="PROPFIND",
                                 headers={"Depth": "0", "User-Agent": "kuaishou-roi-workbench"})
    with opener.open(req, timeout=15) as r:
        print(f"[webdav] 连接测试成功（{source or 'webdav'}）HTTP {r.status}")
        return {"ok": True, "status": r.status}


def _site_release(cfg: dict) -> dict:
    """从更新站读取 version.json（普通 HTTP，无需认证）"""
    base = str(cfg.get("update_site_url") or "").strip().rstrip("/")
    if not base:
        raise UpdateError("未配置网站更新源地址", source="site", url="",
                          hint="在设置页「网站更新源地址」填写站点根地址，例如 https://xxx.traesite.cn/")
    if not re.match(r"^https?://", base, re.I):
        raise UpdateError("网站更新源地址需以 http:// 或 https:// 开头",
                          source="site", url=base)
    url = base + "/version.json"
    print(f"[update] 网站请求: {url}")
    started = time.time()
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "kuaishou-roi-workbench",
                                                   "Cache-Control": "no-cache"})
        with _update_opener(cfg).open(req, timeout=30) as r:
            raw = r.read()
            ctype = str(r.headers.get("Content-Type") or "")
    except urllib.error.HTTPError as e:
        body = _error_body(e)
        hint = "确认站点已部署、地址正确，且 version.json 可访问"
        _log_http_failure("网站 ", url, e.code, str(e.reason), body, hint,
                          time.time() - started, "site")
        raise UpdateError(f"更新站返回 HTTP {e.code} {e.reason}", source="site",
                          url=url, status=e.code, detail=body, hint=hint) from e
    except urllib.error.URLError as e:
        msg = _log_network_failure("网站 ", url, e.reason, time.time() - started, "site")
        raise UpdateError(msg, source="site", url=url, detail=str(e.reason),
                          hint="确认这台设备能访问该站点地址") from e
    try:
        info = json.loads(raw.decode("utf-8", "replace"))
    except Exception as e:  # noqa: BLE001
        preview = " ".join(raw[:300].decode("utf-8", "replace").split())
        raise UpdateError(f"版本文件不是合法 JSON（{url}，Content-Type={ctype or '未知'}）",
                          source="site", url=url, detail=preview,
                          hint="确认站点 /version.json 正常返回 JSON") from e
    print(f"[update] 网站成功: version={info.get('version')} 用时 {time.time() - started:.1f}s")
    dl = str(info.get("download") or info.get("url") or "").strip()
    if dl and not re.match(r"^https?://", dl, re.I):
        dl = base + "/" + dl.lstrip("/")
    delta = info.get("delta") if isinstance(info.get("delta"), dict) else None
    if delta:
        d_dl = str(delta.get("download") or delta.get("url") or "").strip()
        if d_dl and not re.match(r"^https?://", d_dl, re.I):
            d_dl = base + "/" + d_dl.lstrip("/")
        raw_from = delta.get("from")
        if isinstance(raw_from, list):
            from_spec = [str(x).strip().lstrip("vV") for x in raw_from if str(x).strip()]
        else:
            from_spec = str(raw_from or "").strip().lstrip("vV")
        delta = {"from": from_spec,
                 "download": d_dl,
                 "size": delta.get("size"),
                 "sha256": str(delta.get("sha256") or "").strip()}
    return {
        "version": str(info.get("version") or "").strip().lstrip("vV"),
        "notes": str(info.get("notes") or "")[:2000],
        "download": dl,
        "size": info.get("size"),
        "sha256": str(info.get("sha256") or "").strip(),
        "delta": delta,
    }


def _update_info(cfg: dict) -> dict:
    cur = str(cfg.get("version") or "1.0.0")
    src = str(cfg.get("update_source") or "github").strip().lower()
    if src not in ("github", "webdav", "webdav_private", "site"):
        src = "github"
    if src in ("webdav", "webdav_private", "site"):
        rel = _dav_release(cfg) if src != "site" else _site_release(cfg)
        latest = rel["version"]
        dl = rel["download"]
        asset = ({"name": dl.rsplit("/", 1)[-1] or "update.zip", "size": rel.get("size"),
                  "url": dl, "sha256": rel.get("sha256") or ""} if dl else None)
        d = rel.get("delta") or {}
        delta_asset = None
        if d.get("download"):
            delta_asset = {"name": d["download"].rsplit("/", 1)[-1] or "delta.zip",
                           "size": d.get("size"), "url": d["download"],
                           "sha256": d.get("sha256") or "",
                           "from_version": d.get("from") or "",
                           "from_versions": d.get("from_versions") or ""}
        notes = rel["notes"]
        page = ""
        repo = ""
    else:
        rel = _github_release(cfg)
        latest = str(rel.get("tag_name") or "").strip().lstrip("vV")
        assets = rel.get("assets") or []
        zips = [a for a in assets if str(a.get("name", "")).lower().endswith(".zip")]
        # 增量包不能当全量包用，先排除
        full_zips = [a for a in zips if "-delta" not in str(a.get("name", "")).lower()]
        # 多个 zip 时优先 Windows 包（常见命名含 win / 快手）
        win_zips = [a for a in full_zips
                    if any(k in str(a.get("name", "")) for k in ("win", "Win", "快手"))]
        pick = (win_zips or full_zips)[0] if (win_zips or full_zips) else None
        asset = None if not pick else {
            "name": pick.get("name"),
            "size": pick.get("size"),
            "url": pick.get("browser_download_url"),
            # GitHub Release 资产自带 digest（形如 sha256:...）
            "sha256": pick.get("digest") or "",
        }
        delta_asset = None
        cands = []
        for a in zips:
            name = str(a.get("name") or "")
            if "-delta" not in name.lower():
                continue
            m = re.search(r"from-v([0-9A-Za-z._-]+?)-", name)
            cands.append({"name": name, "size": a.get("size"),
                          "url": a.get("browser_download_url"),
                          "sha256": a.get("digest") or "",
                          "from_version": (m.group(1) if m else "")})
        # 优先挑「能匹配当前版本」的增量包（精确版本或 1.5.x 这类版本线通配）
        delta_asset = next((c for c in cands if ud.delta_from_match(cur, c["from_version"])),
                           cands[0] if cands else None)
        notes = (rel.get("body") or "")[:2000]
        page = rel.get("html_url") or ""
        repo = str(cfg.get("update_repo") or "")

    return {
        "source": src,
        "repo": repo,
        "current": cur,
        "latest": latest,
        "has_update": _ver_tuple(latest) > _ver_tuple(cur),
        "notes": notes,
        "page_url": page,
        "asset": asset,
        "delta": delta_asset,
    }


def api_update_check() -> dict:
    with CFG_LOCK:
        cfg = dict(CFG)
    src = str(cfg.get("update_source") or "github").strip().lower()
    if src in ("webdav", "webdav_private"):
        target = f"path={cfg.get('update_webdav_path') or kx.DEFAULT_DAV_PATH}"
    elif src == "site":
        target = f"url={cfg.get('update_site_url') or '(未配置)'}"
    else:
        target = f"repo={cfg.get('update_repo') or '(未配置)'}"
    print(f"[update] 开始检查更新: source={src} {target} current={cfg.get('version')} "
          f"proxy={'有' if str(cfg.get('update_proxy') or '').strip() else '无'}")
    started = time.time()
    try:
        info = _update_info(cfg)
    except UpdateError as e:
        ctx = e.update_context
        print(f"[update] 检查失败: source={ctx.get('source')} status={ctx.get('status')} "
              f"url={ctx.get('url')} 用时 {time.time() - started:.1f}s")
        raise
    print(f"[update] 检查完成: source={info['source']} current={info['current']} "
          f"latest={info['latest']} has_update={info['has_update']} "
          f"asset={((info.get('asset') or {}).get('name')) or '无'} 用时 {time.time() - started:.1f}s")
    return info


def _sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def _mirror_url(cfg: dict, url: str) -> str:
    """GitHub 升级包下载地址拼接镜像前缀（仅勾选镜像且地址非空时生效）"""
    if not cfg.get("update_github_mirror_enabled"):
        return url
    base = str(cfg.get("update_github_mirror") or "").strip()
    if not base:
        return url
    if not re.match(r"^https?://", base, re.I):
        raise ValueError("GitHub 镜像地址需以 http:// 或 https:// 开头")
    return base.rstrip("/") + "/" + url


SPEEDTEST_SECONDS = 8.0
SPEEDTEST_BYTES = 12 * 1024 * 1024


def _update_opener(cfg: dict):
    """升级相关请求的 opener：配置了代理就走代理，留空则沿用系统环境变量"""
    proxy = str(cfg.get("update_proxy") or "").strip()
    if not proxy:
        return urllib.request.build_opener()
    if not re.match(r"^https?://", proxy, re.I):
        raise ValueError("代理地址需以 http:// 或 https:// 开头")
    return urllib.request.build_opener(
        urllib.request.ProxyHandler({"http": proxy, "https": proxy}))


def _speed_probe(url: str, label: str, proxy: str = "") -> dict:
    """限时/限量取样测速（Range 不保证生效，读够即断开）"""
    headers = {"User-Agent": "kuaishou-roi-workbench",
               "Range": f"bytes=0-{SPEEDTEST_BYTES - 1}"}
    token = _github_token()
    if token:
        headers["Authorization"] = f"Bearer {token}"
        headers["Accept"] = "application/octet-stream"
    started = time.time()
    with _update_opener({"update_proxy": proxy}).open(
            urllib.request.Request(url, headers=headers), timeout=20) as resp:
        ttfb = time.time() - started
        ctype = str(resp.headers.get("Content-Type") or "").lower()
        if "text/html" in ctype:
            raise RuntimeError("返回的是网页而不是安装包（镜像地址可能失效）")
        done = 0
        while done < SPEEDTEST_BYTES and time.time() - started < SPEEDTEST_SECONDS:
            chunk = resp.read(64 * 1024)
            if not chunk:
                break
            done += len(chunk)
    if done <= 0:
        raise RuntimeError("连接建立但未收到数据（可能被网络阻断，请重试或改用镜像）")
    elapsed = max(0.001, time.time() - started)
    return {
        "ok": True,
        "label": label,
        "url": url,
        "bytes": done,
        "seconds": round(elapsed, 2),
        "ttfb": round(ttfb, 2),
        "speed_mbps": round(done / elapsed / 1024 / 1024, 2),
        "sampled": done < SPEEDTEST_BYTES,
    }


def api_update_speedtest() -> dict:
    """分别测 GitHub 直连与镜像的下载速度（取最新 Release 安装包取样）"""
    with CFG_LOCK:
        cfg = dict(CFG)
    if str(cfg.get("update_source") or "github").strip().lower() != "github":
        raise RuntimeError("测速仅支持 GitHub 更新源")
    mirror = str(cfg.get("update_github_mirror") or "").strip()
    if not mirror:
        raise RuntimeError("未配置 GitHub 镜像地址，请先在设置中填写")
    info = _update_info(cfg)
    asset = info.get("asset") or {}
    url = str(asset.get("url") or "")
    if not url:
        raise RuntimeError("没有找到可测速的 Release 安装包")
    targets = [("direct", url), ("mirror", _mirror_url({**cfg, "update_github_mirror_enabled": True}, url))]
    results = {}
    for label, target in targets:
        attempts = 2 if label == "direct" else 1  # 直连偶发超时，多试一次
        last_err = None
        for attempt in range(attempts):
            print(f"[update] 测速 {label}（{attempt + 1}/{attempts}）: {target}")
            try:
                results[label] = _speed_probe(target, label, str(cfg.get("update_proxy") or ""))
                print(f"[update] 测速 {label} 完成: {results[label]['speed_mbps']} MB/s"
                      f"（{results[label]['seconds']}s，首字节 {results[label]['ttfb']}s）")
                last_err = None
                break
            except Exception as e:  # noqa: BLE001
                last_err = e
                print(f"[update] 测速 {label} 失败（{attempt + 1}/{attempts}）: {type(e).__name__}: {e}")
                if attempt + 1 < attempts:
                    time.sleep(1.0)
        if last_err is not None:
            results[label] = {"ok": False, "label": label, "url": target,
                              "error": f"{type(last_err).__name__}: {last_err}"}
    return {"asset": asset.get("name"), "size": asset.get("size"), "results": results}


def _open_update_url(cfg: dict, req: urllib.request.Request, logger=print,
                     timeout: int = 120):
    """打开升级包下载请求：显式代理优先，未配置时直连优先、系统代理兜底

    国内网络下直连与系统代理的可用性经常互换：只走系统代理时，代理握手被断会整次升级失败；
    只走直连时，GitHub 又可能连不上。两条通道都试一遍再报错。
    """
    proxy = str(cfg.get("update_proxy") or "").strip()
    if proxy:
        return _update_opener(cfg).open(req, timeout=timeout)
    try:
        logger("[update] 下载尝试：直连")
        return urllib.request.build_opener(
            urllib.request.ProxyHandler({})).open(req, timeout=min(timeout, 30))
    except Exception as e:  # noqa: BLE001
        logger(f"[update] 直连失败（{type(e).__name__}: {str(e)[:120]}），改用系统代理重试")
    try:
        logger("[update] 下载尝试：系统代理")
        return urllib.request.build_opener().open(req, timeout=timeout)
    except Exception as e:  # noqa: BLE001
        raise RuntimeError(
            f"下载升级包失败：直连与系统代理均不可用（{type(e).__name__}: {e}）；"
            "可在设置里填写「更新代理」，或改用镜像 / WebDAV 更新源"
        ) from e


def _download(cfg: dict, url: str, dst: Path, logger, on_progress=None, total_hint=None) -> dict:
    """下载升级包；on_progress 回调带 downloaded/total/speed/percent（用于网页进度条）"""
    logger("[update] 开始下载升级包…")
    src = str(cfg.get("update_source") or "github").strip().lower()
    if src in ("webdav", "webdav_private"):
        conf = _dav_conf(src)
        opener = _dav_opener(conf)
        req = urllib.request.Request(_dav_url(conf, url),
                                     headers={"User-Agent": "kuaishou-roi-workbench"})
        resp = opener.open(req, timeout=120)
    elif src == "site":
        req = urllib.request.Request(url, headers={"User-Agent": "kuaishou-roi-workbench"})
        resp = _update_opener(cfg).open(req, timeout=120)
    else:
        direct_url = url
        url = _mirror_url(cfg, url)
        if url != direct_url:
            logger(f"[update] 使用 GitHub 镜像下载：{url}")
        token = _github_token()
        req = urllib.request.Request(url, headers={"User-Agent": "kuaishou-roi-workbench"})
        if token:
            req.add_header("Authorization", f"Bearer {token}")
            req.add_header("Accept", "application/octet-stream")
        resp = _open_update_url(cfg, req, logger)

    def emit(**kw):
        if on_progress:
            on_progress(**kw)

    part = dst.with_name(dst.name + ".part")
    with resp, part.open("wb") as f:
        try:
            server_total = int(resp.headers.get("Content-Length") or 0)
        except (TypeError, ValueError):
            server_total = 0
        try:
            expected_bytes = int(total_hint or 0)
        except (TypeError, ValueError):
            expected_bytes = 0
        total = server_total or expected_bytes
        done = 0
        speed = 0.0
        started = time.time()
        last_t, last_done = started, 0
        emit(downloaded=0, total=total, speed=0, percent=0 if total else None, elapsed=0)
        while True:
            chunk = resp.read(64 * 1024)
            if not chunk:
                break
            f.write(chunk)
            done += len(chunk)
            now = time.time()
            if now - last_t >= 0.4:
                inst = (done - last_done) / (now - last_t)
                speed = inst if speed <= 0 else speed * 0.7 + inst * 0.3
                last_t, last_done = now, done
                emit(downloaded=done, total=total, speed=round(speed, 1),
                     percent=round(done * 100 / total, 1) if total else None,
                     elapsed=round(now - started, 1))
    elapsed = max(0.001, time.time() - started)
    avg = done / elapsed
    if server_total > 0 and done != server_total:
        raise RuntimeError(f"升级包下载不完整（{done}/{server_total} 字节）")
    if expected_bytes > 0 and done != expected_bytes:
        raise RuntimeError(f"升级包大小不符（{done}/{expected_bytes} 字节）")
    os.replace(part, dst)
    emit(downloaded=done, total=total or done, speed=round(speed or avg, 1),
         percent=100 if total else None, elapsed=round(elapsed, 1), done=True)
    logger(f"[update] 下载完成 {dst.stat().st_size / 1024 / 1024:.1f} MB"
           f"（{avg / 1024 / 1024:.1f} MB/s，用时 {elapsed:.1f}s）")
    return {"downloaded": done, "total": total, "speed": round(speed or avg, 1),
            "avg_speed": round(avg, 1), "elapsed": round(elapsed, 1)}


def _write_update_progress(**fields):
    """把升级进度写入 updates/update_progress.json，供独立升级窗口实时读取"""
    try:
        UPDATE_DIR.mkdir(parents=True, exist_ok=True)
        data = {k: v for k, v in fields.items() if v is not None}
        data["ts"] = round(time.time(), 2)
        tmp = UPDATE_PROGRESS.with_suffix(".tmp")
        tmp.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
        os.replace(tmp, UPDATE_PROGRESS)
    except Exception as e:  # noqa: BLE001
        print(f"[update] 写进度文件失败: {type(e).__name__}: {e}")


def _clean_update_dir(keep: set[str] | None = None):
    """清空 updates/ 下的旧包与解压目录，保留升级窗口正在使用的文件"""
    if not UPDATE_DIR.exists():
        return
    keep = keep or set()
    for p in UPDATE_DIR.iterdir():
        if p.name in keep:
            continue
        try:
            if p.is_dir():
                shutil.rmtree(p, ignore_errors=True)
            else:
                p.unlink(missing_ok=True)
        except Exception:
            pass


UPDATER_PS1_TEXT = r"""param(
  [string]$App,
  [string]$New,
  [int]$AppPid,
  [string]$ProgressFile,
  [string]$LogPath,
  [string]$Exe = '快手数据工作台.exe',
  [string]$AliveFile,
  [string]$Manifest,
  [string]$RetryMarker,
  [switch]$NoGui
)

$ErrorActionPreference = 'Continue'
$form = $null
$lblTitle = $null
$lblStage = $null
$lblDetail = $null
$lblStatus = $null
$bar = $null

function Write-Log([string]$msg) {
  try {
    $line = '[{0}] {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $msg
    Add-Content -LiteralPath $LogPath -Value $line -Encoding UTF8
  } catch { }
}

function Read-Progress {
  if (-not (Test-Path -LiteralPath $ProgressFile)) { return $null }
  try {
    $raw = Get-Content -LiteralPath $ProgressFile -Raw -Encoding UTF8 -ErrorAction Stop
    if (-not $raw) { return $null }
    return ($raw | ConvertFrom-Json)
  } catch { return $null }
}

function Format-Size([double]$n) {
  if ($n -ge 1073741824) { return ('{0:N2} GB' -f ($n / 1073741824.0)) }
  if ($n -ge 1048576) { return ('{0:N1} MB' -f ($n / 1048576.0)) }
  if ($n -ge 1024) { return ('{0:N0} KB' -f ($n / 1024.0)) }
  return ('{0:N0} B' -f $n)
}

function Set-Stage([string]$stage, [string]$detail, [int]$permille) {
  if ($null -eq $form) { return }
  try {
    if ($stage) { $lblStage.Text = $stage }
    if ($null -ne $detail) { $lblDetail.Text = $detail }
    if ($permille -ge 0) {
      if ($permille -gt 1000) { $permille = 1000 }
      $bar.Value = $permille
    }
    $form.Refresh()
  } catch { }
}

function Update-Ui($p) {
  if ($null -eq $form -or $null -eq $p) { return }
  $phase = [string]$p.phase
  $text = [string]$p.text
  if ($phase -eq 'starting') {
    Set-Stage '1/4 准备升级' '正在准备升级…' 20
  } elseif ($phase -eq 'checking') {
    if ($text) { Set-Stage '1/4 检查更新' $text 60 } else { Set-Stage '1/4 检查更新' '正在检查最新版本…' 60 }
  } elseif ($phase -eq 'downloading') {
    $pct = -1.0
    if ($null -ne $p.percent) { $pct = [double]$p.percent }
    $dl = [double]$p.downloaded
    $tot = [double]$p.total
    $sp = [double]$p.speed
    $d = '已下载 ' + (Format-Size $dl)
    if ($tot -gt 0) { $d = $d + ' / ' + (Format-Size $tot) }
    if ($sp -gt 0) { $d = $d + ' · ' + (Format-Size $sp) + '/s' }
    $perm = 0
    if ($pct -ge 0) {
      $rp = [int][Math]::Round($pct)
      $d = $d + ' · ' + [string]$rp + '%'
      $perm = [int][Math]::Round($pct * 7.5)
    }
    Set-Stage '2/4 下载升级包' $d $perm
  } elseif ($phase -eq 'extracting') {
    $pct = 0.0
    if ($null -ne $p.percent) { $pct = [double]$p.percent }
    $ex = [int]$p.extracted
    $tf = [int]$p.total_files
    $rp = [int][Math]::Round($pct)
    $d = '已解压 ' + [string]$ex + ' / ' + [string]$tf + ' 个文件 · ' + [string]$rp + '%'
    Set-Stage '3/4 解压升级包' $d ([int](750 + $pct * 2.5))
  } elseif ($phase -eq 'ready') {
    if ($text) { Set-Stage '4/4 准备替换' $text 1000 } else { Set-Stage '4/4 准备替换' '升级包已就绪…' 1000 }
  } elseif ($phase -eq 'restarting') {
    if ($text) { Set-Stage '4/4 重启替换' $text 1000 } else { Set-Stage '4/4 重启替换' '程序即将退出并重启…' 1000 }
  } elseif ($phase -eq 'failed') {
    Set-Stage '升级失败' ([string]$p.error) -1
  }
}

function Show-Failure([string]$msg) {
  Write-Log ('失败: ' + $msg)
  if ($null -ne $form) {
    try {
      Set-Stage '升级失败' $msg -1
      $lblStatus.Text = '日志: ' + $LogPath
      $form.Refresh()
    } catch { }
    $until = (Get-Date).AddSeconds(25)
    while ((Get-Date) -lt $until) {
      [System.Windows.Forms.Application]::DoEvents()
      Start-Sleep -Milliseconds 200
    }
  }
  exit 1
}

function Remove-WithRetry([string]$path) {
  for ($i = 0; $i -lt 20; $i++) {
    try {
      if (-not (Test-Path -LiteralPath $path)) { return $true }
      Remove-Item -LiteralPath $path -Recurse -Force -ErrorAction Stop
      return $true
    } catch {
      Start-Sleep -Milliseconds 600
    }
  }
  return (-not (Test-Path -LiteralPath $path))
}

function Move-WithRetry([string]$src, [string]$dst) {
  for ($i = 0; $i -lt 20; $i++) {
    try {
      Move-Item -LiteralPath $src -Destination $dst -ErrorAction Stop
      return $true
    } catch {
      Start-Sleep -Milliseconds 600
    }
  }
  return $false
}

function Copy-WithRetry([string]$src, [string]$dst) {
  for ($i = 0; $i -lt 20; $i++) {
    try {
      Copy-Item -LiteralPath $src -Destination $dst -Force -ErrorAction Stop
      return $true
    } catch {
      Start-Sleep -Milliseconds 600
    }
  }
  return $false
}

function Resolve-AppRoot([string]$root) {
  if (Test-Path -LiteralPath (Join-Path $root $Exe)) { return $root }
  $dirs = @(Get-ChildItem -LiteralPath $root -Directory -ErrorAction SilentlyContinue)
  foreach ($d in $dirs) {
    if (Test-Path -LiteralPath (Join-Path $d.FullName $Exe)) { return $d.FullName }
  }
  return $root
}

Write-Log ('升级器启动 pid=' + [string]$AppPid + ' 安装目录=' + $App)
if ($AliveFile) {
  try { Set-Content -LiteralPath $AliveFile -Value ('pid=' + [string]$PID) -Encoding UTF8 } catch { }
}

if (-not $NoGui) {
  try {
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    $form = New-Object System.Windows.Forms.Form
    $form.Text = '快手数据工作台 · 升级程序'
    $form.ClientSize = New-Object System.Drawing.Size(440, 170)
    $form.StartPosition = 'CenterScreen'
    $form.FormBorderStyle = 'FixedSingle'
    $form.MaximizeBox = $false
    $form.MinimizeBox = $true
    $form.ControlBox = $true
    $form.ShowInTaskbar = $true
    $form.TopMost = $true
    $form.BackColor = [System.Drawing.Color]::FromArgb(245, 246, 248)
    $form.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 9)

    # 允许最小化，但不允许中途关闭（关闭会中断替换）
    $script:allowClose = $false
    $form.add_FormClosing({
      param($sender, $e)
      if (-not $script:allowClose) {
        $e.Cancel = $true
        [void][System.Windows.Forms.MessageBox]::Show(
          '升级正在进行，请等待完成。如需暂时收起窗口，请点右上角最小化按钮。',
          '升级中', 'OK', 'Information')
      }
    })

    $lblTitle = New-Object System.Windows.Forms.Label
    $lblTitle.Text = '正在升级快手数据工作台'
    $lblTitle.Location = New-Object System.Drawing.Point(18, 14)
    $lblTitle.Size = New-Object System.Drawing.Size(404, 26)
    $lblTitle.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 12, [System.Drawing.FontStyle]::Bold)
    $form.Controls.Add($lblTitle)

    $lblStage = New-Object System.Windows.Forms.Label
    $lblStage.Text = '准备中…'
    $lblStage.Location = New-Object System.Drawing.Point(18, 50)
    $lblStage.Size = New-Object System.Drawing.Size(404, 22)
    $form.Controls.Add($lblStage)

    $bar = New-Object System.Windows.Forms.ProgressBar
    $bar.Location = New-Object System.Drawing.Point(18, 78)
    $bar.Size = New-Object System.Drawing.Size(404, 14)
    $bar.Minimum = 0
    $bar.Maximum = 1000
    $bar.Value = 0
    $form.Controls.Add($bar)

    $lblDetail = New-Object System.Windows.Forms.Label
    $lblDetail.Text = '等待主程序下载升级包…'
    $lblDetail.Location = New-Object System.Drawing.Point(18, 100)
    $lblDetail.Size = New-Object System.Drawing.Size(404, 22)
    $form.Controls.Add($lblDetail)

    $lblStatus = New-Object System.Windows.Forms.Label
    $lblStatus.Text = '升级期间请勿关闭此窗口'
    $lblStatus.Location = New-Object System.Drawing.Point(18, 126)
    $lblStatus.Size = New-Object System.Drawing.Size(404, 22)
    $lblStatus.ForeColor = [System.Drawing.Color]::FromArgb(107, 114, 128)
    $form.Controls.Add($lblStatus)

    $form.Show()
    $form.Activate()
    [System.Windows.Forms.Application]::DoEvents()
    Write-Log '升级窗口已显示'
  } catch {
    Write-Log ('升级窗口创建失败: ' + $_.Exception.Message)
    $form = $null
  }
}

$deadline = (Get-Date).AddMinutes(60)
$p = $null
while ((Get-Date) -lt $deadline) {
  $p = Read-Progress
  if ($null -ne $p) { Update-Ui $p }
  if ($null -ne $p -and ([string]$p.phase -eq 'ready' -or [string]$p.phase -eq 'restarting')) { break }
  if ($null -ne $p -and [string]$p.phase -eq 'failed') { Show-Failure ([string]$p.error) }
  Start-Sleep -Milliseconds 250
  if ($null -ne $form) { [System.Windows.Forms.Application]::DoEvents() }
}

if ($null -eq $p -or -not ([string]$p.phase -eq 'ready' -or [string]$p.phase -eq 'restarting')) {
  Show-Failure '等待升级包超时（60 分钟）'
}

Write-Log ('升级包就绪，版本=' + [string]$p.latest)
Set-Stage '4/4 等待主程序退出' '等待旧进程结束后替换文件…' 1000

$alive = $true
$waitUntil = (Get-Date).AddSeconds(120)
while ((Get-Date) -lt $waitUntil) {
  $alive = $false
  try { $alive = [bool](Get-Process -Id $AppPid -ErrorAction SilentlyContinue) } catch { $alive = $false }
  if (-not $alive) { break }
  Start-Sleep -Milliseconds 500
  if ($null -ne $form) { [System.Windows.Forms.Application]::DoEvents() }
}
if ($alive) {
  Write-Log '等待超时：主程序仍在运行，放弃替换'
  Show-Failure '主程序没有退出，替换已中止（升级包已下载，可稍后重试）'
}
Write-Log '主程序已退出'

$New = Resolve-AppRoot $New
$internal = Join-Path $App '_internal'
$oldInternal = Join-Path $App '_internal.old'
$newInternal = Join-Path $New '_internal'
$appExe = Join-Path $App $Exe
$newExe = Join-Path $New $Exe
$oldExe = Join-Path $App ($Exe + '.old')

if (-not (Test-Path -LiteralPath $newInternal) -or -not (Test-Path -LiteralPath $newExe)) {
  Show-Failure '升级包不完整（缺少新的 _internal 或 exe）'
}

Write-Log '暂存目录自检'
$srcOk = $true
try { $srcOk = Test-Install $New } catch { Write-Log ('暂存目录自检异常（忽略）: ' + $_.Exception.Message) }
if (-not $srcOk) {
  Write-RetryMarker '暂存目录自检未通过'
  Show-Failure '升级包不完整（暂存目录自检未通过），本次未做任何替换；程序将自动改用全量包重试。'
}

function Test-Install([string]$root) {
  if (-not $Manifest -or -not (Test-Path -LiteralPath $Manifest)) {
    Write-Log '没有清单文件，跳过安装自检'
    return $true
  }
  try {
    $m = Get-Content -LiteralPath $Manifest -Raw -Encoding UTF8 | ConvertFrom-Json
  } catch {
    Write-Log ('清单读取失败，跳过自检: ' + $_.Exception.Message)
    return $true
  }
  $missing = New-Object System.Collections.ArrayList
  $sizeBad = New-Object System.Collections.ArrayList
  $hashBad = New-Object System.Collections.ArrayList
  $critical = @($Exe, '_internal/python310.dll', '_internal/base_library.zip', '_internal/python3.dll')
  foreach ($f in $m.files) {
    $p = Join-Path $root $f.path
    if (-not (Test-Path -LiteralPath $p)) { [void]$missing.Add($f.path); continue }
    $len = (Get-Item -LiteralPath $p).Length
    if ($len -ne [int64]$f.size) { [void]$sizeBad.Add($f.path); continue }
    if ($critical -contains $f.path) {
      $h = (Get-FileHash -LiteralPath $p -Algorithm SHA256).Hash.ToLower()
      if ($h -ne ([string]$f.sha256).ToLower()) { [void]$hashBad.Add($f.path) }
    }
  }
  if ($missing.Count -or $sizeBad.Count -or $hashBad.Count) {
    Write-Log ('安装自检失败: 缺失 ' + $missing.Count + ' / 大小不符 ' + $sizeBad.Count + ' / 哈希不符 ' + $hashBad.Count)
    if ($missing.Count) { Write-Log ('缺失: ' + (($missing | Select-Object -First 8) -join ', ')) }
    if ($sizeBad.Count) { Write-Log ('大小不符: ' + (($sizeBad | Select-Object -First 8) -join ', ')) }
    if ($hashBad.Count) { Write-Log ('哈希不符: ' + (($hashBad | Select-Object -First 8) -join ', ')) }
    return $false
  }
  Write-Log ('安装自检通过（' + $m.files.Count + ' 个文件）')
  return $true
}

function Write-RetryMarker([string]$reason) {
  $mode = 'full'
  try {
    $p = Read-Progress
    if ($p -and $p.mode) { $mode = [string]$p.mode }
  } catch { }
  if ($mode -ne 'delta') {
    Write-Log ('上次使用 ' + $mode + ' 包，无需全量重试')
    return
  }
  if (-not $RetryMarker) { return }
  try {
    $n = 0
    if (Test-Path -LiteralPath $RetryMarker) {
      $old = Get-Content -LiteralPath $RetryMarker -Raw -Encoding UTF8 | ConvertFrom-Json
      if ($old -and $old.attempt) { $n = [int]$old.attempt }
    }
    $obj = [ordered]@{ attempt = ($n + 1); last_mode = $mode; reason = $reason; at = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') }
    ($obj | ConvertTo-Json -Compress) | Set-Content -LiteralPath $RetryMarker -Encoding UTF8
    Write-Log ('已写入全量重试标记: ' + ($obj | ConvertTo-Json -Compress))
  } catch {
    Write-Log ('写全量重试标记失败: ' + $_.Exception.Message)
  }
}

function Restore-Old {
  Write-Log '开始回滚到旧版本'
  if (Test-Path -LiteralPath $internal) { Remove-WithRetry $internal | Out-Null }
  if (Test-Path -LiteralPath $oldInternal) { Move-WithRetry $oldInternal $internal | Out-Null }
  if (Test-Path -LiteralPath $oldExe) { Copy-WithRetry $oldExe $appExe | Out-Null }
  Write-Log '回滚完成'
}

Set-Stage '4/4 替换程序文件' '正在替换程序文件…' 1000

if (Test-Path -LiteralPath $oldInternal) {
  Write-Log '清理残留 _internal.old'
  if (-not (Remove-WithRetry $oldInternal)) { Show-Failure '无法删除 _internal.old（可能仍有进程占用）' }
}

if (Test-Path -LiteralPath $appExe) {
  if (Test-Path -LiteralPath $oldExe) { Remove-WithRetry $oldExe | Out-Null }
  if (Copy-WithRetry $appExe $oldExe) { Write-Log '已备份旧 exe' } else { Write-Log '警告: 旧 exe 备份失败，回滚将不完整' }
}

if (Test-Path -LiteralPath $internal) {
  Write-Log '重命名 _internal -> _internal.old'
  if (-not (Move-WithRetry $internal $oldInternal)) { Show-Failure '无法重命名 _internal（可能仍有进程占用）' }
} else {
  Write-Log '未发现旧 _internal（按全新安装处理）'
}

Write-Log '写入新的 _internal'
if (-not (Move-WithRetry $newInternal $internal)) {
  if ((Test-Path -LiteralPath $oldInternal) -and -not (Test-Path -LiteralPath $internal)) {
    Move-WithRetry $oldInternal $internal | Out-Null
  }
  Show-Failure '无法写入新 _internal，已回滚旧版本'
}

Write-Log '替换主程序 exe'
if (-not (Copy-WithRetry $newExe $appExe)) {
  Write-Log 'exe 替换失败，回滚 _internal'
  Remove-WithRetry $internal | Out-Null
  if (Test-Path -LiteralPath $oldInternal) { Move-WithRetry $oldInternal $internal | Out-Null }
  Show-Failure '无法替换主程序 exe（可能仍被占用），已回滚旧版本'
}

Write-Log '替换完成，开始安装自检'
Set-Stage '校验文件' '正在校验安装完整性…' 1500
$installOk = $true
try { $installOk = Test-Install $App } catch { Write-Log ('安装自检异常（忽略）: ' + $_.Exception.Message) }
if (-not $installOk) {
  Write-RetryMarker '安装后自检未通过'
  Restore-Old
  Set-Stage '已回滚' '安装不完整，正在还原旧版本…' 800
  try { Start-Process -FilePath $appExe -WorkingDirectory $App } catch { }
  Start-Sleep -Seconds 2
  Show-Failure '升级包不完整或文件被杀毒软件拦截，已回滚到旧版本。请重新下载全量包后再试。'
}

Set-Stage '升级完成' '正在启动新版本…' 1000
$proc = $null
try {
  $proc = Start-Process -FilePath $appExe -WorkingDirectory $App -PassThru
  Write-Log ('已启动新版本 pid=' + [string]$proc.Id)
} catch {
  Write-Log ('启动新版本失败: ' + $_.Exception.Message)
}

$alive = $false
if ($null -ne $proc) {
  $deadline = (Get-Date).AddSeconds(10)
  while ((Get-Date) -lt $deadline) {
    Start-Sleep -Milliseconds 500
    try { $proc.Refresh() } catch { }
    if ($proc.HasExited) { break }
  }
  try { $alive = -not $proc.HasExited } catch { $alive = $false }
}

if (-not $alive) {
  Write-Log '新版本启动后未存活，自动回滚'
  Write-RetryMarker '新版本启动失败'
  Restore-Old
  Set-Stage '已回滚' '新版本启动失败，已还原旧版本…' 800
  try { Start-Process -FilePath $appExe -WorkingDirectory $App } catch { }
  Start-Sleep -Seconds 2
  Show-Failure '新版本启动失败，已自动回滚到旧版本（详见 logs\update-*.log）'
} else {
  Write-Log '新版本运行正常，升级完成'
  if (Test-Path -LiteralPath $oldExe) { Remove-WithRetry $oldExe | Out-Null }
}

Start-Sleep -Seconds 2
if ($null -ne $form) { try { $script:allowClose = $true; $form.Close() } catch { } }
exit 0
"""


def _write_updater() -> Path:
    """生成独立升级窗口脚本（PowerShell + WinForms）：显示阶段与进度，并完成替换"""
    UPDATE_DIR.mkdir(parents=True, exist_ok=True)
    try:
        UPDATER_PS1.write_text(UPDATER_PS1_TEXT, encoding="utf-8-sig")
    except Exception:
        UPDATER_PS1.write_text(UPDATER_PS1_TEXT, encoding="utf-8")
    return UPDATER_PS1


def run_updater(ps1: Path, new_root: Path):
    """启动独立升级窗口（与主程序脱离，主程序退出后继续替换并重启）"""
    log_path = app_runtime.LOG_DIR / f"update-{time.strftime('%Y%m%d')}.log"
    try:
        UPDATER_ALIVE.unlink(missing_ok=True)
    except Exception:
        pass
    args = [
        "powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
        "-WindowStyle", "Hidden", "-File", str(ps1),
        "-App", str(kx.BASE), "-New", str(new_root),
        "-AppPid", str(os.getpid()), "-ProgressFile", str(UPDATE_PROGRESS),
        "-LogPath", str(log_path), "-Exe", APP_EXE, "-AliveFile", str(UPDATER_ALIVE),
        "-Manifest", str(UPDATE_DIR / "manifest.json"),
        "-RetryMarker", str(UPDATE_DIR / "retry_full.json"),
    ]
    flags = 0x08000000  # CREATE_NO_WINDOW：DETACHED_PROCESS 会让 powershell 直接退出不执行脚本
    subprocess.Popen(args, creationflags=flags, close_fds=True)


RETRY_MARKER = UPDATE_DIR / "retry_full.json"


def _auto_full_upgrade():
    """增量升级自检失败后的自动重试：强制走全量包，再交给升级器替换 + 自检"""
    try:
        print("[update] 自动改用全量包重试升级…")
        try:
            app_runtime.notify("正在重试升级", "上次增量升级未通过自检，正在下载全量包…")
        except Exception:  # noqa: BLE001
            pass
        info = stage_update(logger=lambda m: print(m), force_full=True)
        run_updater(_write_updater(), UPDATE_DIR / "new")
        if not _wait_updater_alive(20):
            print("[update] 升级窗口未就绪，取消本次自动重试")
            return
        print(f"[update] 全量升级已就绪（v{info.get('latest')}），程序即将退出并重启")
        app_runtime.quit_app(3.0)
    except Exception as e:  # noqa: BLE001
        print(f"[update] 自动全量重试失败: {type(e).__name__}: {e}")
        traceback.print_exc()
        try:
            RETRY_MARKER.unlink(missing_ok=True)
        except Exception:  # noqa: BLE001
            pass


def maybe_retry_full_update():
    """启动时检查升级器留下的标记：增量自检没过 → 自动重试全量包"""
    if not RETRY_MARKER.exists():
        return
    try:
        info = json.loads(RETRY_MARKER.read_text(encoding="utf-8"))
    except Exception:  # noqa: BLE001
        info = {}
    try:
        RETRY_MARKER.unlink(missing_ok=True)
    except Exception:  # noqa: BLE001
        pass
    attempt = int(info.get("attempt") or 1)
    last = str(info.get("last_mode") or "")
    print(f"[update] 检测到上次升级未通过（mode={last}, attempt={attempt}, "
          f"reason={info.get('reason')}）")
    if last != "delta" or attempt > 2:
        print("[update] 全量包也未能通过自检，停止自动重试，请手动下载全量包")
        try:
            app_runtime.notify("升级失败", "上次升级未通过自检，请手动下载全量包安装")
        except Exception:  # noqa: BLE001
            pass
        return
    threading.Thread(target=_auto_full_upgrade, daemon=True, name="update-retry-full").start()


def _wait_updater_alive(timeout: float = 10.0) -> bool:
    """等待升级窗口写下启动标记，确认辅助进程真的起来了（否则不退出主程序）"""
    end = time.time() + timeout
    while time.time() < end:
        try:
            if UPDATER_ALIVE.exists():
                return True
        except OSError:
            pass
        time.sleep(0.5)
    return False


def _fetch_update_file(cfg: dict, asset: dict, path: Path, logger, emit, label: str = "升级包") -> int:
    """下载并校验单个升级文件（支持复用已下载且哈希一致的文件）"""
    expected_sha = str(asset.get("sha256") or "").strip()
    if expected_sha:
        expected_sha = expected_sha.split(":")[-1].strip().lower()
    try:
        expected = int(asset.get("size") or 0)
    except (TypeError, ValueError):
        expected = 0

    path.parent.mkdir(parents=True, exist_ok=True)
    if path.exists() and expected_sha:
        size_ok = not expected or path.stat().st_size == expected
        if size_ok and _sha256_file(path) == expected_sha:
            size = path.stat().st_size
            logger(f"[update] 复用已下载的{label} {path.name}（{size} 字节）")
            emit(phase="downloading", downloaded=size, total=size, speed=0,
                 percent=100, elapsed=0, done=True, reused=True)
            return size

    path.unlink(missing_ok=True)
    emit(phase="downloading", downloaded=0, total=expected, speed=0,
         percent=0 if expected else None, elapsed=0, text=f"正在下载{label}…")
    _download(cfg, asset["url"], path, logger,
              on_progress=lambda **kw: emit(phase="downloading", **kw),
              total_hint=expected)
    size = path.stat().st_size

    if expected_sha:
        actual = _sha256_file(path)
        if actual != expected_sha:
            path.unlink(missing_ok=True)
            raise RuntimeError(
                f"{label} SHA256 校验失败（期望 {expected_sha[:12]}…，实际 {actual[:12]}…）")
        logger(f"[update] {label} SHA256 校验通过")
    else:
        logger(f"[update] 警告: {label}未提供 sha256，跳过完整性校验")
    return size


def _extract_full_zip(zip_path: Path, new_dir: Path, size: int, emit, logger) -> None:
    with zipfile.ZipFile(zip_path) as z:
        members = z.infolist()
        total_files = len(members) or 1
        emit(phase="extracting", extracted=0, total_files=total_files, percent=0,
             downloaded=size, total=size, text="正在解压升级包…")
        for i, m in enumerate(members, 1):
            z.extract(m, new_dir)
            if i % 40 == 0 or i == total_files:
                emit(phase="extracting", extracted=i, total_files=total_files,
                     percent=round(i * 100 / total_files, 1),
                     downloaded=size, total=size)


def stage_update(logger=print, progress=None, force_full: bool = False) -> dict:
    """检查 + 下载 + （增量叠加 / 全量解压）准备新版本目录

    force_full=True 时忽略增量包，直接走全量（增量自检失败后的自动重试走这里）。
    """
    def emit(**kw):
        if progress:
            progress(kw)

    with CFG_LOCK:
        cfg = dict(CFG)
    if not (kx.BASE / "_internal").exists():
        raise RuntimeError("当前不是打包运行（缺少 _internal），无法自动升级")
    emit(phase="checking", text="正在检查最新版本…")
    info = _update_info(cfg)
    if not info["has_update"]:
        raise RuntimeError(f"已是最新版本（v{info['current']}）")
    asset = info.get("asset")
    if not asset:
        raise RuntimeError("该 Release 未上传 zip 升级包")

    delta = info.get("delta") or {}
    prefer_delta = bool(cfg.get("update_delta_prefer", True)) and not force_full
    if force_full:
        logger("[update] 指定使用全量包（增量自检未通过后的自动重试）")
    current = str(info.get("current") or "")
    use_delta = bool(prefer_delta and delta.get("url")
                     and ud.delta_from_match(current, delta.get("from_version") or delta.get("from_versions")))
    if delta.get("url") and not use_delta:
        spec = delta.get("from_version") or delta.get("from_versions")
        show = ", ".join(spec) if isinstance(spec, (list, tuple)) else (spec or "?")
        why = "设置里关闭了「优先增量升级」" if not prefer_delta else \
            f"增量包只适用于 v{show}"
        logger(f"[update] {why}（当前 v{info['current']}），本次使用全量包")
    elif not delta.get("url"):
        logger("[update] 该版本未提供增量包，使用全量包")

    new_dir = UPDATE_DIR / "new"
    delta_path = UPDATE_DIR / Path(str(delta.get("name") or "delta.zip")).name
    zip_name = Path(str(asset.get("name") or "update.zip")).name
    zip_path = UPDATE_DIR / zip_name
    _clean_update_dir({UPDATER_PS1.name, UPDATE_PROGRESS.name,
                       UPDATER_ALIVE.name, zip_name, delta_path.name, "manifest.json"})
    UPDATE_DIR.mkdir(parents=True, exist_ok=True)
    shutil.rmtree(new_dir, ignore_errors=True)

    used_delta = False
    if use_delta:
        try:
            d_size = _fetch_update_file(cfg, delta, delta_path, logger, emit, label="增量包")
            emit(phase="extracting", extracted=0, total_files=0, percent=0,
                 downloaded=d_size, total=d_size, text="正在应用增量更新…")
            res = ud.apply_delta(kx.BASE, delta_path, new_dir, logger=logger)
            problems = ud.verify_tree(new_dir, res["manifest"])
            if problems:
                raise ud.DeltaNotApplicable("逐文件校验未通过：" + "；".join(problems))
            logger(f"[update] 增量更新完成：{len(res['manifest'].get('files') or [])} 个文件，"
                   f"覆盖 {res['overlay']} 个，删除 {res['removed']} 个")
            (UPDATE_DIR / "manifest.json").write_text(
                json.dumps(res["manifest"], ensure_ascii=False), encoding="utf-8")
            used_delta = True
        except Exception as e:  # noqa: BLE001
            logger(f"[update] 增量更新不可用（{type(e).__name__}: {e}），自动改用全量包")
            shutil.rmtree(new_dir, ignore_errors=True)
            _write_update_progress(phase="downloading", text="增量不可用，正在改用全量包…")

    if not used_delta:
        size = _fetch_update_file(cfg, asset, zip_path, logger, emit, label="升级包")
        _extract_full_zip(zip_path, new_dir, size, emit, logger)
        packed = new_dir / "manifest.json"
        if packed.is_file():
            try:
                shutil.move(str(packed), str(UPDATE_DIR / "manifest.json"))
                logger("[update] 已取到包内 manifest.json，替换后将做安装自检")
            except Exception as e:  # noqa: BLE001
                logger(f"[update] 包内 manifest.json 处理失败（不影响升级）: {e}")
        else:
            logger("[update] 升级包里没有 manifest.json，跳过安装自检")

    root = new_dir
    if not (root / APP_EXE).exists():
        subs = [p for p in new_dir.iterdir() if p.is_dir()]
        if len(subs) == 1 and (subs[0] / APP_EXE).exists():
            root = subs[0]
    if not (root / APP_EXE).exists() or not (root / "_internal").exists():
        raise RuntimeError("升级包里缺少 exe 或 _internal，已中止")

    emit(phase="ready", percent=100, text="升级包已就绪，准备重启…",
         mode="delta" if used_delta else "full")
    logger(f"[update] {'增量' if used_delta else '全量'}升级已就绪（v{info['latest']}），即将重启替换")
    return {
        "current": info["current"],
        "latest": info["latest"],
        "mode": "delta" if used_delta else "full",
        "install_dir": str(kx.BASE),
    }


class Handler(BaseHTTPRequestHandler):
    server_version = "KuaishouRoi/1.0"

    def log_message(self, fmt, *args):  # 安静一点
        pass

    # -- helpers -------------------------------------------------
    def _send(self, code: int, body: bytes, ctype="application/json; charset=utf-8"):
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def _json(self, obj, code=200):
        self._send(code, json.dumps(obj, ensure_ascii=False).encode("utf-8"))

    def _body(self) -> dict:
        n = int(self.headers.get("Content-Length") or 0)
        if not n:
            return {}
        if n > 2_000_000:
            raise ValueError("请求体过大")
        try:
            return json.loads(self.rfile.read(n).decode("utf-8") or "{}")
        except Exception:
            return {}

    @staticmethod
    def _local_host(value: str | None) -> str:
        if not value:
            return ""
        try:
            v = str(value).strip()
            if "://" in v:
                return (urlparse(v).hostname or "").lower()
            return (urlparse("//" + v).hostname or "").lower()
        except Exception:  # noqa: BLE001
            return ""

    def _request_allowed(self) -> bool:
        """只接受本机回环地址发起的请求，阻断 DNS rebinding / 跨站请求。"""
        allowed = {"127.0.0.1", "localhost", "::1"}
        host = self._local_host(self.headers.get("Host"))
        if host not in allowed:
            return False
        origin = self.headers.get("Origin")
        if origin and self._local_host(origin) not in allowed:
            return False
        referer = self.headers.get("Referer")
        if referer and self._local_host(referer) not in allowed:
            return False
        return True

    # -- routes --------------------------------------------------
    def do_GET(self):
        if not self._request_allowed():
            return self._json({"error": "forbidden"}, 403)
        u = urlparse(self.path)
        q = {k: v[0] for k, v in parse_qs(u.query).items()}
        try:
            if u.path in ("/", "/index.html", "/new"):
                html = (WEB_DIR / "index.html").read_bytes()
                return self._send(200, html, "text/html; charset=utf-8")
            # 旧版界面：新旧两套页面同时可用，页面内互相跳转
            if u.path in ("/legacy", "/legacy.html", "/old"):
                html = (WEB_DIR / "legacy.html").read_bytes()
                return self._send(200, html, "text/html; charset=utf-8")
            if u.path == "/api/state":
                return self._json(api_state())
            if u.path == "/api/realtime/history":
                source = (q.get("source") or "local").lower()
                params = dict(
                    dim=(q.get("dim") or "day").lower(),
                    metric=(q.get("metric") or "cost").lower(),
                    scope=(q.get("scope") or "recent").lower(),
                    anchor=(q.get("anchor") or None),
                    delta=(q.get("delta") or "").lower() in ("1", "true", "yes"),
                )
                try:
                    if source == "official":
                        # 官方趋势只读本地落盘文件（更新实时数据时写入），不发平台请求
                        data = rt_official.fetch_trend(root=kx.DATA_DIR, **params)
                    else:
                        data = rt_history.series(kx.DATA_DIR, **params)
                except ValueError as e:
                    return self._json({"error": str(e)}, 400)
                except Exception as e:  # noqa: BLE001
                    traceback.print_exc()
                    return self._json({"error": f"读取历史失败: {type(e).__name__}: {e}"}, 500)
                return self._json(data)
            if u.path == "/api/config":
                return self._json(api_config())
            if u.path == "/api/preview":
                start, end = q.get("start"), q.get("end")
                if not start or not end:
                    return self._json({"error": "缺少 start/end"}, 400)
                ids = [x for x in (q.get("accounts") or "").split(",") if x]
                owners = [x for x in (q.get("owners") or "").split(",") if x]
                return self._json(api_preview(start, end, ids or None, owners or None))
            if u.path == "/api/open-file":
                p = Path(q.get("path", "")).resolve()
                data_root = kx.DATA_DIR.resolve()
                excel_paths = set()
                for a in kx.login_accounts(_config_snapshot()):
                    if a.get("excel_path"):
                        excel_paths.add(kx.resolve_path(str(a["excel_path"])).resolve())
                    excel_paths.add(kx.month_book_path(a).resolve())
                try:
                    under_data = p.is_relative_to(data_root)
                except AttributeError:  # Python < 3.9
                    under_data = str(p).startswith(str(data_root) + os.sep)
                allowed = under_data or p in excel_paths
                if not allowed or not p.is_file():
                    return self._json({"error": "路径不允许或文件不存在"}, 403)
                os.startfile(str(p))  # noqa: S606
                return self._json({"ok": True})
            if u.path == "/api/webdav":
                return self._json(api_webdav_status())
            if u.path == "/api/update/check":
                try:
                    return self._json(api_update_check())
                except app_secret.PrivatePassphraseRequired as e:
                    print("[update] 私有 WebDAV 文件尚未解锁，等待页面输入口令")
                    return self._json({"error": str(e), "need_passphrase": True}, 401)
                except Exception as e:  # noqa: BLE001
                    ctx = getattr(e, "update_context", None) or {}
                    print(f"[web] 检查更新失败: {type(e).__name__}: {e}")
                    if ctx:
                        print(f"[web] 检查更新失败详情: {json.dumps(ctx, ensure_ascii=False)}")
                    payload = {"error": str(e)}
                    if ctx:
                        payload["update_error"] = ctx
                    return self._json(payload, 502)
            if u.path == "/api/update/speedtest":
                try:
                    return self._json(api_update_speedtest())
                except Exception as e:  # noqa: BLE001
                    print(f"[web] 测速失败: {type(e).__name__}: {e}")
                    return self._json({"error": str(e)}, 502)
            if u.path == "/api/job":
                jid = q.get("id", "")
                with JOBS_LOCK:
                    job = JOBS.get(jid)
                    if not job:
                        return self._json({"error": "job 不存在"}, 404)
                    return self._json(dict(job))

            if u.path == "/api/job/cancel":
                jid = q.get("id", "")
                ok = _job_cancel(jid)
                return self._json({"ok": ok, "id": jid})
            return self._json({"error": "not found"}, 404)
        except Exception as e:  # noqa: BLE001
            print(f"[web] {self.command} {self.path} 失败: {type(e).__name__}: {e}")
            traceback.print_exc()
            return self._json({"error": f"{type(e).__name__}: {e}"}, 500)

    def do_POST(self):
        if not self._request_allowed():
            return self._json({"error": "forbidden"}, 403)
        u = urlparse(self.path)
        try:
            if u.path == "/api/export":
                body = self._body()
                start, end = body.get("start"), body.get("end")
                if not start or not end:
                    return self._json({"error": "缺少 start/end"}, 400)
                try:
                    owners, mapping = _selected_owner_map(body)
                except RuntimeError as e:
                    return self._json({"error": str(e)}, 400)
                jid = _job_new("export")
                busy = _task_begin_or_interrupt(
                    "export", jid, cancel=lambda: _job_cancelled(jid),
                    allow_interrupt_realtime=bool(body.get("interrupt")))
                if busy:
                    with JOBS_LOCK:
                        JOBS.pop(jid, None)
                    return self._json({"error": busy_message(busy), "busy": busy}, 409)

                def work():
                    results, failures = [], []
                    stopped = False
                    try:
                        for acct in owners:
                            if _job_cancelled(jid):
                                stopped = True
                                _job_log(jid, "[export] 收到停止指令，已中止")
                                break
                            label = acct.get("label") or acct.get("id")
                            _job_log(jid, f"[export] 账号「{label}」开始…")
                            try:
                                ecfg = kx.account_cfg(_config_snapshot(), acct)
                                outdir = _export_owner_dir(start, end, str(acct.get("id")))
                                s = export_full.run_export(ecfg, start, end, mapping.get(str(acct.get("id"))),
                                                           outdir=outdir,
                                                           logger=lambda m: _job_log(jid, m),
                                                           cancel=lambda: _job_cancelled(jid))
                                results.append({"owner_id": str(acct.get("id")), "owner_label": label, "summary": s})
                            except Exception as e:  # noqa: BLE001
                                if _job_cancelled(jid):
                                    stopped = True
                                    _job_log(jid, "[export] 收到停止指令，已中止")
                                    break
                                _job_log(jid, f"[export] 账号「{label}」失败: {type(e).__name__}: {e}")
                                failures.append({"owner_id": str(acct.get("id")), "owner_label": label,
                                                 "error": str(e)[:300]})
                        if stopped:
                            _job_done(jid, {"owners": results, "failures": failures, "cancelled": True})
                        elif not results:
                            _job_done(jid, error=f"全部账号导出失败（{len(failures)} 个）")
                        else:
                            _job_done(jid, {"owners": results, "failures": failures})
                    finally:
                        _task_end(jid)

                threading.Thread(target=work, daemon=True).start()
                return self._json({"job_id": jid})

            if u.path == "/api/login-accounts/save":
                try:
                    return self._json(api_save_login_account(self._body()))
                except ValueError as e:
                    return self._json({"error": str(e)}, 400)

            if u.path == "/api/login-accounts/delete":
                try:
                    return self._json(api_delete_login_account(self._body()))
                except ValueError as e:
                    return self._json({"error": str(e)}, 400)

            if u.path == "/api/accounts":
                body = self._body()
                jid = _job_new("accounts")
                busy = _task_begin("accounts", jid, cancel=lambda: _job_cancelled(jid))
                if not busy[0]:
                    with JOBS_LOCK:
                        JOBS.pop(jid, None)
                    return self._json({"error": busy_message(busy[1]), "busy": busy[1]}, 409)

                def work_accounts():
                    try:
                        cfg = _config_snapshot()
                        try:
                            owners = _enabled_login_accounts(cfg, body.get("owners") or None)
                        except RuntimeError as e:
                            _job_done(jid, error=str(e))
                            return
                        merged, failures = [], []
                        for acct in owners:
                            label = acct.get("label") or acct.get("id")
                            _job_log(jid, f"[accounts] 账号「{label}」获取账户列表…")
                            try:
                                ecfg = kx.account_cfg(cfg, acct)
                                accs = kx.fetch_accounts(ecfg, logger=lambda m: _job_log(jid, m))
                                merged.extend(_tag_accounts(accs, acct))
                            except Exception as e:  # noqa: BLE001
                                _job_log(jid, f"[accounts] 账号「{label}」失败: {type(e).__name__}: {e}")
                                failures.append({"owner_id": str(acct.get("id")), "owner_label": label,
                                                 "error": str(e)[:300]})
                        if merged:
                            _job_done(jid, {"accounts": merged, "failures": failures})
                        else:
                            _job_done(jid, error="全部账号获取账户列表失败")
                    finally:
                        _task_end(jid)

                threading.Thread(target=work_accounts, daemon=True).start()
                return self._json({"job_id": jid})

            if u.path == "/api/config":
                try:
                    return self._json(api_save_config(self._body()))
                except ValueError as e:
                    return self._json({"error": str(e)}, 400)

            if u.path == "/api/pick-excel":
                body = self._body() or {}
                try:
                    path = pick_excel_file(str(body.get("current") or ""))
                except Exception as e:  # noqa: BLE001
                    return self._json({"error": f"打开文件选择框失败: {type(e).__name__}: {e}"}, 500)
                return self._json({"path": path})

            if u.path == "/api/pick-dir":
                body = self._body() or {}
                try:
                    path = pick_directory(str(body.get("current") or ""))
                except Exception as e:  # noqa: BLE001
                    return self._json({"error": f"打开目录选择框失败: {type(e).__name__}: {e}"}, 500)
                return self._json({"path": path})

            if u.path == "/api/realtime":
                body = self._body()
                cfg = _config_snapshot()
                try:
                    owners = _enabled_login_accounts(cfg, body.get("owners") or None)
                except RuntimeError as e:
                    return self._json({"error": str(e)}, 400)
                jid = _job_new("realtime")
                busy = _task_begin("realtime", jid, cancel=lambda: _job_cancelled(jid),
                                   interrupt=lambda: _job_cancel(jid))
                if not busy[0]:
                    with JOBS_LOCK:
                        JOBS.pop(jid, None)
                    return self._json({"error": busy_message(busy[1]), "busy": busy[1]}, 409)

                def work_realtime():
                    try:
                        combined = collect_realtime(cfg, owners, logger=lambda m: _job_log(jid, m),
                                                    cancel=lambda: _job_cancelled(jid),
                                                    task_id=jid, pre_acquired=True)
                        _job_done(jid, combined)
                    except kx.CancelledError:
                        _job_log(jid, "[实时] 已中断，本次结果丢弃")
                        _job_done(jid, {"cancelled": True})
                    except Exception as e:  # noqa: BLE001
                        _job_log(jid, f"异常: {type(e).__name__}: {e}")
                        _job_done(jid, error=f"{type(e).__name__}: {e}")
                        traceback.print_exc()

                threading.Thread(target=work_realtime, daemon=True).start()
                return self._json({"job_id": jid})

            if u.path == "/api/webdav":
                try:
                    return self._json(api_webdav_save(self._body()))
                except ValueError as e:
                    return self._json({"error": str(e)}, 400)
            if u.path == "/api/webdav/test":
                try:
                    try:
                        src = (self._body() or {}).get("source") or None
                    except Exception:  # noqa: BLE001
                        src = None
                    return self._json(api_webdav_test(src))
                except app_secret.PrivatePassphraseRequired as e:
                    return self._json({"error": str(e), "need_passphrase": True}, 401)
                except Exception as e:  # noqa: BLE001
                    print(f"[web] WebDAV 连接测试失败: {type(e).__name__}: {e}")
                    return self._json({"error": str(e)}, 502)
            if u.path == "/api/webdav/private":
                try:
                    body = self._body() or {}
                    action = str(body.get("action") or "generate")
                    passphrase = str(body.get("passphrase") or "")
                    if action == "clear":
                        app_secret.clear_private()
                        print("[webdav] 已删除私有文件 webdav_private.dat")
                    elif action == "unlock":
                        app_secret.unlock_private(passphrase)
                        print("[webdav] 私有 WebDAV 已用口令解锁（仅保存在内存）")
                    elif action == "lock":
                        app_secret.lock_private()
                        print("[webdav] 私有 WebDAV 已锁定，内存口令已清除")
                    else:
                        if not passphrase:
                            raise ValueError("生成私有文件需要设置口令")
                        with CFG_LOCK:
                            dav_path = str(CFG.get("update_webdav_path") or kx.DEFAULT_DAV_PATH)
                        app_secret.export_private(passphrase, {"update_webdav_path": dav_path})
                        print("[webdav] 已生成/更新私有文件 webdav_private.dat（口令加密，可跨设备；"
                              f"内含版本文件路径 {dav_path}）")
                    return self._json(api_webdav_status())
                except ValueError as e:
                    return self._json({"error": str(e)}, 400)
                except Exception as e:  # noqa: BLE001
                    return self._json({"error": str(e)}, 400)
            if u.path == "/api/update/apply":
                jid = _job_new("update")
                print("[update] 收到升级请求")

                def work_update():
                    def on_prog(p):
                        _job_progress(jid, **p)
                        _write_update_progress(**p)

                    try:
                        _write_update_progress(phase="starting", percent=0, text="正在准备升级…")
                        run_updater(_write_updater(), UPDATE_DIR / "new")
                        if not _wait_updater_alive():
                            raise RuntimeError("升级窗口没有启动成功（可能被安全软件拦截），已取消本次升级")
                        _job_log(jid, "[update] 升级窗口已启动，开始下载升级包…")
                        res = stage_update(logger=lambda m: _job_log(jid, m), progress=on_prog)
                        _write_update_progress(phase="restarting", percent=100, latest=res["latest"],
                                               text="升级包已就绪，程序即将退出并重启…")
                        _job_log(jid, "[update] 替换程序已就绪，程序将在约 3 秒后退出并重启")
                        _job_done(jid, dict(res))
                        app_runtime.quit_app(3.0)
                    except Exception as e:  # noqa: BLE001
                        _write_update_progress(phase="failed", text="升级失败",
                                               error=f"{type(e).__name__}: {e}")
                        _job_log(jid, f"升级失败: {type(e).__name__}: {e}")
                        _job_done(jid, error=f"{type(e).__name__}: {e}")
                        traceback.print_exc()

                threading.Thread(target=work_update, daemon=True).start()
                return self._json({"job_id": jid})

            if u.path == "/api/merge":
                body = self._body()
                start, end = body.get("start"), body.get("end")
                if not start or not end:
                    return self._json({"error": "缺少 start/end"}, 400)
                try:
                    owners, mapping = _selected_owner_map(body)
                except RuntimeError as e:
                    return self._json({"error": str(e)}, 400)
                cfg = _config_snapshot()
                started_ts = time.time()
                started_at = time.strftime("%Y-%m-%d %H:%M:%S")
                results = []
                for acct in owners:
                    label = acct.get("label") or acct.get("id")
                    ecfg = kx.account_cfg(cfg, acct)
                    try:
                        res = merge_excel.run_merge(
                            ecfg, start, end, mapping.get(str(acct.get("id"))),
                            export_dir=_owner_export_dir(start, end, acct),
                            backup=bool(cfg.get("auto_backup", True)))
                        print(f"[merge] 账号「{label}」完成: written={res.get('written')} "
                              f"saved={res.get('saved')} locked={res.get('locked')}")
                        results.append(dict(res, owner_id=str(acct.get("id")), owner_label=label))
                    except Exception as e:  # noqa: BLE001
                        print(f"[merge] 账号「{label}」失败: {type(e).__name__}: {e}")
                        traceback.print_exc()
                        results.append({"owner_id": str(acct.get("id")), "owner_label": label,
                                        "error": f"{type(e).__name__}: {e}", "saved": False,
                                        "locked": False, "written": 0, "checks": []})
                return self._json({
                    "results": results,
                    "saved": all(r.get("saved") for r in results) if results else False,
                    "locked": any(r.get("locked") for r in results),
                    "started_at": started_at,
                    "finished_at": time.strftime("%Y-%m-%d %H:%M:%S"),
                    "elapsed": round(time.time() - started_ts, 1),
                })

            if u.path == "/api/syt/export":
                body = self._body()
                owner = str(body.get("owner") or "").strip() or None
                jid = _job_new("syt")
                busy = _task_begin("week", jid, cancel=lambda: _job_cancelled(jid))
                if not busy[0]:
                    with JOBS_LOCK:
                        JOBS.pop(jid, None)
                    return self._json({"error": busy_message(busy[1]), "busy": busy[1]}, 409)

                def work_syt():
                    try:
                        res = api_syt_export(owner, logger=lambda m: _job_log(jid, m))
                        _job_done(jid, res)
                    except Exception as e:  # noqa: BLE001
                        _job_log(jid, f"[syt] 失败: {type(e).__name__}: {e}")
                        _job_done(jid, error=f"{type(e).__name__}: {e}")
                    finally:
                        _task_end(jid)

                threading.Thread(target=work_syt, daemon=True).start()
                return self._json({"job_id": jid})

            if u.path == "/api/week/cache":
                try:
                    return self._json(api_week_cache(self._body()))
                except ValueError as e:
                    return self._json({"error": str(e)}, 400)

            if u.path == "/api/roi/check":
                try:
                    return self._json(api_roi_check(self._body()))
                except ValueError as e:
                    return self._json({"error": str(e)}, 400)

            if u.path == "/api/week/collect":
                body = self._body()
                jid = _job_new("week")
                busy = _task_begin_or_interrupt(
                    "week", jid, cancel=lambda: _job_cancelled(jid),
                    allow_interrupt_realtime=bool(body.get("interrupt")))
                if busy:
                    with JOBS_LOCK:
                        JOBS.pop(jid, None)
                    return self._json({"error": busy_message(busy), "busy": busy}, 409)

                def work_week():
                    try:
                        res = api_week_collect(body, logger=lambda m: _job_log(jid, m))
                        _job_done(jid, res)
                    except Exception as e:  # noqa: BLE001
                        _job_log(jid, f"[week] 失败: {type(e).__name__}: {e}")
                        _job_done(jid, error=f"{type(e).__name__}: {e}")
                    finally:
                        _task_end(jid)

                threading.Thread(target=work_week, daemon=True).start()
                return self._json({"job_id": jid})

            if u.path == "/api/week/retry":
                body = self._body()
                jid = _job_new("week")
                busy = _task_begin_or_interrupt(
                    "week", jid, cancel=lambda: _job_cancelled(jid),
                    allow_interrupt_realtime=bool(body.get("interrupt")))
                if busy:
                    with JOBS_LOCK:
                        JOBS.pop(jid, None)
                    return self._json({"error": busy_message(busy), "busy": busy}, 409)

                def work_week_retry():
                    try:
                        res = api_week_retry(body, logger=lambda m: _job_log(jid, m))
                        _job_done(jid, res)
                    except Exception as e:  # noqa: BLE001
                        _job_log(jid, f"[week] 重试失败: {type(e).__name__}: {e}")
                        _job_done(jid, error=f"{type(e).__name__}: {e}")
                    finally:
                        _task_end(jid)

                threading.Thread(target=work_week_retry, daemon=True).start()
                return self._json({"job_id": jid})

            if u.path == "/api/roi/merge":
                try:
                    return self._json(api_roi_merge(self._body()))
                except ValueError as e:
                    return self._json({"error": str(e)}, 400)
                except Exception as e:  # noqa: BLE001
                    print(f"[roi] 失败: {type(e).__name__}: {e}")
                    traceback.print_exc()
                    return self._json({"error": f"{type(e).__name__}: {e}"}, 500)

            return self._json({"error": "not found"}, 404)
        except Exception as e:  # noqa: BLE001
            print(f"[web] {self.command} {self.path} 失败: {type(e).__name__}: {e}")
            traceback.print_exc()
            return self._json({"error": f"{type(e).__name__}: {e}"}, 500)


def _already_running(url: str) -> bool:
    """单实例检查：Windows 用命名互斥量，其他平台退回接口探测"""
    global _SINGLE_INSTANCE_MUTEX
    if sys.platform == "win32":
        try:
            import ctypes
            kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
            kernel32.CreateMutexW.restype = ctypes.c_void_p
            kernel32.CreateMutexW.argtypes = (ctypes.c_void_p, ctypes.c_bool, ctypes.c_wchar_p)
            handle = kernel32.CreateMutexW(None, False, "Local\\KuaishouDataWorkbench")
            if not handle:
                return False
            _SINGLE_INSTANCE_MUTEX = handle  # 进程存活期间保持句柄，退出自动释放
            return ctypes.get_last_error() == 183  # ERROR_ALREADY_EXISTS
        except Exception:
            return False
    try:
        with urllib.request.urlopen(url + "api/state", timeout=1.5) as r:
            return 200 <= r.status < 300
    except Exception:
        return False


def _ensure_month_books():
    """启动时为每个账号准备月度表：缺失则用内置模板创建，或从旧单文件自动迁移"""
    import month_table
    for a in kx.login_accounts(CFG):
        try:
            book = kx.month_book_path(a)
            legacy = kx.legacy_excel_path(a)
            if month_table.ensure_book(book, legacy=legacy):
                print(f"[template] 月度表已就绪: {book}")
        except Exception as e:  # noqa: BLE001
            print(f"[template] 月度表准备失败（账号 {a.get('label') or a.get('id')}）: "
                  f"{type(e).__name__}: {e}")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--host")
    ap.add_argument("--port", type=int)
    ap.add_argument("--no-browser", action="store_true")
    ap.add_argument("--no-tray", action="store_true", help="不显示托盘图标（前台调试用）")
    args = ap.parse_args()
    _apply_update_source_flag()

    web = CFG.get("web") or {}
    host = args.host or web.get("host", "127.0.0.1")
    port = args.port or int(web.get("port", 8765))
    url = f"http://{host}:{port}/"

    if _already_running(url):
        print("[web] 已有实例在运行，改为打开浏览器")
        if not args.no_browser:
            webbrowser.open(url)
        return

    try:
        srv = ThreadingHTTPServer((host, port), Handler)
    except OSError as e:
        app_runtime.show_error("快手数据工作台", f"端口 {port} 无法监听（可能已经有一份在运行）\n\n{e}")
        return

    print(f"[web] 数据工作台已启动: {url}")
    print(f"[web] 日志目录: {app_runtime.LOG_DIR}")
    print(f"[web] 登录账号 {len(kx.login_accounts(CFG))} 个"
          + ("" if kx.login_accounts(CFG) else "（请先在「账号管理」添加）"))
    app_runtime.cleanup_old_version()
    maybe_retry_full_update()
    _ensure_month_books()
    threading.Thread(target=realtime_scheduler_loop, daemon=True, name="realtime-auto").start()
    print("[auto] 后台自动刷新调度已启动（按配置开关/间隔/时段）")
    threading.Thread(target=update_scheduler_loop, daemon=True, name="update-check").start()
    print("[update] 后台定时检查更新已启动（只提示不自动升级）")
    if not args.no_browser:
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()

    if args.no_tray:
        try:
            print("[web] Ctrl+C 停止")
            srv.serve_forever()
        except KeyboardInterrupt:
            print("\n[web] 已停止")
        finally:
            srv.server_close()
        return

    # 托盘常驻：HTTP 服务放后台线程，主线程跑托盘消息循环
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    try:
        if not app_runtime.run_tray(url, srv.shutdown):
            print("[web] 托盘不可用，改为前台常驻")
            srv.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        srv.server_close()
        print("[web] 已退出")



if __name__ == "__main__":
    main()
