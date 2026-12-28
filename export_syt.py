# -*- coding: utf-8 -*-
"""快手小店「生意通」商品列表取数

流程（已在真实环境验证）：
  1. 打开 syt.kwaixiaodian.com/zones/goodsManagement/goods_list
  2. 关掉新手引导浮层
  3. 选日期：自然周（上一周）或「近30日」平台预设
  4. 点「下载数据」：
     · 新版平台同步导出，点击即直接下载（商品列表YYYYMMDD_YYYYMMDD.xls）
     · 旧版平台异步生成任务，则回退到「下载中心轮询」
  5. 新版的 .xls 统一转成 .xlsx，openpyxl 校验表头与行数，写同名 .meta.json

用法：
  python export_syt.py --mode both
  python export_syt.py --mode week --account 30124ac4
  python export_syt.py --mode range --profile "D:\\path\\profile" --out "D:\\out"

说明：
  · 登录态来自账号的 Chrome 持久化 profile（与磁力金牛共用同一套小店登录态）
  · 日期输入框不能直接输入，必须点日历单元格
  · 平台会把日期截断到有数据的最后一天，所以不硬编码文件名
  · 平台记录 id 不保证递增，必须用提交时间判断新任务
"""
from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
import time
from datetime import date, datetime, timedelta
from pathlib import Path

from playwright.sync_api import Page, sync_playwright

import kx_core as kx

GOODS_LIST = "https://syt.kwaixiaodian.com/zones/goodsManagement/goods_list"
DOWNLOAD_CENTER = "https://syt.kwaixiaodian.com/zones/syt-download-center/syt-download-record"
EXPECT_HEADER = ["商品ID", "商品名称", "成交金额", "成交件数", "成交退款率(订单)"]


def _header_ok(header: list[str]) -> bool:
    """只校验列名是否齐全，不要求列顺序（平台调整过列顺序）"""
    got = {str(h).strip() for h in (header or []) if str(h or "").strip()}
    return set(EXPECT_HEADER) <= got
RECORD_RE = re.compile(r"商品列表(\d{8}_\d{8})(?:_(\d+))?\.(?:xlsx|xls)")
TIME_RE = re.compile(r"(\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2})")


def last_week(today: date | None = None) -> tuple[date, date]:
    """上一自然周（周一 ~ 周日）"""
    d = today or date.today()
    monday_this = d - timedelta(days=d.weekday())
    start = monday_this - timedelta(days=7)
    return start, start + timedelta(days=6)


def date_label(start: date, end: date) -> str:
    """周期标签：11.2-11.8"""
    return f"{start.month}.{start.day}-{end.month}.{end.day}"


def close_guide(page: Page, logger=print) -> None:
    for label in ("关闭", "我知道了"):
        try:
            loc = page.get_by_text(label, exact=True)
            if loc.count() and loc.first.is_visible():
                loc.first.click(timeout=4000)
                page.wait_for_timeout(800)
                logger(f"[syt] 已关闭引导浮层（{label}）")
        except Exception:  # noqa: BLE001
            pass


def _sale_type_active(page: Page, label: str) -> bool:
    """「售卖方式」按钮是否为选中态"""
    return bool(page.evaluate(
        """(target) => {
             const norm = s => (s || '').replace(/\\s+/g, '');
             const hit = Array.from(document.querySelectorAll('div[class*="ButtonCustom"]'))
               .find(e => norm(e.innerText) === target);
             return !!hit && /ButtonActive/.test(String(hit.className || ''));
           }""", label))


def pick_self(page: Page, logger=print) -> None:
    """售卖方式切到「自营」

    平台默认是「全部」，会混入合作商品；退款率只按自营口径核对，导出前必须先选自营。
    """
    if _sale_type_active(page, "自营"):
        return
    ok = page.evaluate(
        """(target) => {
             const norm = s => (s || '').replace(/\\s+/g, '');
             const hit = Array.from(document.querySelectorAll('div[class*="ButtonCustom"]'))
               .find(e => norm(e.innerText) === target);
             if (!hit) return false;
             hit.click();
             return true;
           }""", "自营")
    if not ok:
        raise RuntimeError("商品列表「售卖方式」里找不到「自营」")
    page.wait_for_timeout(2500)
    close_guide(page, logger)
    for _ in range(3):
        if _sale_type_active(page, "自营"):
            logger("[syt] 售卖方式已切到「自营」")
            return
        page.wait_for_timeout(1500)
    raise RuntimeError("售卖方式无法切到「自营」")


def click_cell(page: Page, iso: str) -> bool:
    return bool(page.evaluate(
        """(t) => { const td = document.querySelector('.ant-picker-dropdown td[title="' + t + '"]');
                   if (!td) return false; td.click(); return true; }""", iso))


def _date_labels(page: Page) -> tuple[str, str]:
    """筛选栏当前显示的起止日期（两个 timeLabel span）"""
    vals = page.evaluate("""() => Array.from(document.querySelectorAll('span[class*="timeLabel"]'))
        .map(e => (e.innerText || '').trim()).filter(Boolean)""") or []
    if len(vals) >= 2:
        return str(vals[0]), str(vals[1])
    if len(vals) == 1:
        return str(vals[0]), str(vals[0])
    return "", ""


def _check_window(shown: tuple[str, str], start: date, end: date, mode: str) -> None:
    """导出前校验筛选日期，避免平台重置日期后导错周期"""
    if not shown[0] or not shown[1]:
        raise RuntimeError("读不到日期筛选值，已中止导出")
    try:
        s = datetime.strptime(shown[0], "%Y-%m-%d").date()
        e = datetime.strptime(shown[1], "%Y-%m-%d").date()
    except ValueError:
        raise RuntimeError(f"日期筛选值异常: {shown}") from None
    if mode == "week":
        if (s, e) != (start, end):
            raise RuntimeError(f"日期筛选为 {s}~{e}，与预期的上一周 {start}~{end} 不一致，已中止")
        return
    span = (e - s).days + 1
    if span < 20 or abs((e - end).days) > 5:
        raise RuntimeError(f"日期筛选为 {s}~{e}（{span} 天），与预期的 30 日区间 {start}~{end} 不符，已中止")


def pick_week(page: Page, monday: date, logger=print) -> None:
    iso = monday.isoformat()
    want_end = (monday + timedelta(days=6)).isoformat()
    for attempt in range(1, 4):
        try:
            page.get_by_text("自然周", exact=True).first.click(timeout=8000)
        except Exception:  # noqa: BLE001
            page.evaluate("""() => { const el = Array.from(document.querySelectorAll('*'))
                .find(e => e.children.length === 0 && (e.innerText || '').trim() === '自然周');
                if (el) el.click(); }""")
        page.wait_for_timeout(2500)
        close_guide(page, logger)
        clicked = False
        for _ in range(6):
            if click_cell(page, iso):
                clicked = True
                break
            page.evaluate("""() => { const b = document.querySelector(
                '.ant-picker-dropdown .ant-picker-header-prev-btn'); if (b) b.click(); }""")
            page.wait_for_timeout(1000)
        if clicked:
            page.wait_for_timeout(2500)
            got = _date_labels(page)
            if got == (iso, want_end):
                logger(f"[syt] 已选自然周 {iso}")
                return
            logger(f"[syt] 第 {attempt} 次点选后日期为 {got[0]}~{got[1]}，未生效，重试")
        else:
            logger(f"[syt] 第 {attempt} 次没找到 {iso}，重开日期面板重试")
        try:
            page.keyboard.press("Escape")
        except Exception:  # noqa: BLE001
            pass
        page.wait_for_timeout(1200)
    raise RuntimeError(f"周选择器里找不到 {iso} 或日期未生效")


def pick_preset(page: Page, label: str, logger=print) -> None:
    page.get_by_text(label, exact=True).first.click(timeout=8000)
    page.wait_for_timeout(2500)
    logger(f"[syt] 已选预设 {label}")


CN_MONTH_RE = re.compile(r"(\d{4})年(\d{1,2})月")


def _panel_months(page: Page) -> list[tuple[int, int]]:
    """当前展开的日期面板显示的月份（左、右两个面板）"""
    txt = page.evaluate("""() => Array.from(document.querySelectorAll(
        '.ant-picker-dropdown:not(.ant-picker-dropdown-hidden) .ant-picker-panel .ant-picker-header-view'))
        .map(e => (e.innerText || '').replace(/\\s+/g, ''))""")
    out = []
    for t in txt or []:
        m = CN_MONTH_RE.search(str(t))
        if m:
            out.append((int(m.group(1)), int(m.group(2))))
    return out


def _ensure_month(page: Page, target: tuple[int, int]) -> bool:
    """把日历翻到包含目标月份的位置"""
    for _ in range(36):
        months = _panel_months(page)
        if not months:
            return False
        if target in months:
            return True
        btn = "prev" if target < months[0] else "next"
        page.evaluate(
            """(dir) => { const b = document.querySelector(
                '.ant-picker-dropdown:not(.ant-picker-dropdown-hidden) .ant-picker-panel '
                + '.ant-picker-header-' + dir + '-btn'); if (b) b.click(); }""", btn)
        page.wait_for_timeout(350)
    return False


def pick_range(page: Page, start: date, end: date, logger=print) -> None:
    """在「自定义」里点选区间，使平台按 UI 填写的日期导出"""
    s_iso, e_iso = start.isoformat(), end.isoformat()
    for attempt in range(1, 4):
        try:
            page.get_by_text("自定义", exact=True).first.click(timeout=8000)
        except Exception:  # noqa: BLE001
            page.evaluate("""() => { const el = Array.from(document.querySelectorAll('*'))
                .find(e => e.children.length === 0 && (e.innerText || '').trim() === '自定义');
                if (el) el.click(); }""")
        page.wait_for_timeout(2200)
        close_guide(page, logger)

        ok = False
        if _ensure_month(page, (start.year, start.month)) and click_cell(page, s_iso):
            page.wait_for_timeout(900)
            if _ensure_month(page, (end.year, end.month)) and click_cell(page, e_iso):
                page.wait_for_timeout(2200)
                # 选完后下拉会关闭，改为读筛选栏的两个日期标签
                if _date_labels(page) == (s_iso, e_iso):
                    logger(f"[syt] 已选自定义区间 {s_iso}~{e_iso}")
                    ok = True
        if ok:
            return
        logger(f"[syt] 第 {attempt} 次自定义区间未生效，重试")
        try:
            page.keyboard.press("Escape")
        except Exception:  # noqa: BLE001
            pass
        page.wait_for_timeout(1200)
    raise RuntimeError(f"日期选择器里选不到 {s_iso}~{e_iso}")


def export_direct(page: Page, out_dir: Path, start: date, end: date,
                  logger=print, expect: tuple[str, str] | None = None) -> Path | None:
    """点「下载数据」并接住平台直接下发的文件

    新版平台是同步导出：点击后接口直接返回下载直链，浏览器立即开始下载；
    旧版平台是异步任务（下载中心轮询），此处返回 None 交给调用方回退处理。

    平台会按当前筛选日期命名文件，先校验日期再落盘，避免日期被重置后静默导错周期。
    """
    try:
        with page.expect_download(timeout=45000) as dl:
            page.get_by_text("下载数据", exact=True).first.click(timeout=10000)
        d = dl.value
    except Exception as exc:  # noqa: BLE001
        logger(f"[syt] 点击后未直接产生下载（{type(exc).__name__}），回退下载中心轮询")
        return None
    fname = d.suggested_filename or ""
    m = re.search(r"(\d{4})(\d{2})(\d{2})_(\d{4})(\d{2})(\d{2})", fname)
    want = expect or (start.isoformat(), end.isoformat())
    if m:
        got = (f"{m.group(1)}-{m.group(2)}-{m.group(3)}", f"{m.group(4)}-{m.group(5)}-{m.group(6)}")
        if got != tuple(want):
            try:
                d.cancel()
            except Exception:  # noqa: BLE001
                pass
            raise RuntimeError(
                f"平台导出日期为 {got[0]}~{got[1]}，与筛选日期 {want[0]}~{want[1]} 不一致，已中止")
    suffix = Path(fname).suffix.lower() or ".xls"
    out_dir.mkdir(parents=True, exist_ok=True)
    path = out_dir / f"商品列表{start:%Y%m%d}_{end:%Y%m%d}{suffix}"
    d.save_as(str(path))
    logger(f"[syt] 已点「下载数据」并直接下载：{fname}（{path.stat().st_size} B）")
    return path


def normalize_file(path: Path) -> Path:
    """统一成 openpyxl 可读的 .xlsx（新版导出的是 BIFF8 .xls）"""
    with path.open("rb") as f:
        head = f.read(8)
    if head.startswith(b"\xd0\xcf\x11\xe0"):
        import openpyxl
        import xlrd

        book = xlrd.open_workbook(str(path))
        sh = book.sheet_by_index(0)
        dst = path.with_suffix(".xlsx")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = (sh.name or "Sheet0")[:31]
        for r in range(sh.nrows):
            ws.append([sh.cell_value(r, c) for c in range(sh.ncols)])
        wb.save(dst)
        wb.close()
        path.unlink(missing_ok=True)
        print(f"[syt] 已转为 xlsx：{dst.name}（{dst.stat().st_size} B）")
        return dst
    if path.suffix.lower() != ".xlsx":
        dst = path.with_suffix(".xlsx")
        path.replace(dst)
        return dst
    return path


def scan_records(dc: Page) -> list[dict]:
    """读取下载中心当前页记录：[{id, file, time}]"""
    try:
        rows = dc.evaluate(
            "() => Array.from(document.querySelectorAll('tbody tr')).map(tr => tr.innerText)")
    except Exception:  # noqa: BLE001
        rows = []
    out = []
    for t in rows or []:
        m = RECORD_RE.search(str(t))
        if not m:
            continue
        tm = TIME_RE.search(str(t))
        out.append({
            "id": m.group(2) or "",
            "file": m.group(0),
            "time": tm.group(1) if tm else "",
        })
    return out


def fetch_new_record(ctx, dc: Page, since: str, out_dir: Path,
                     timeout_s: int = 180, logger=print) -> Path:
    """等待提交时间 >= since 的新记录完成并下载"""
    deadline = time.time() + timeout_s
    while time.time() < deadline:
        dc.goto(DOWNLOAD_CENTER, wait_until="domcontentloaded", timeout=60000)
        dc.wait_for_timeout(4500)
        recs = scan_records(dc)
        new = [r for r in recs if r["time"] and r["time"] >= since]
        if new:
            new.sort(key=lambda r: (r["time"], int(r["id"] or 0)))
            rec = new[-1]
            fname = rec["file"]
            row = dc.locator("tr", has_text=fname).first
            try:
                row_txt = row.inner_text(timeout=8000)
            except Exception:  # noqa: BLE001
                row_txt = ""
            if "下载完成" in row_txt:
                logger(f"[syt] 新记录已完成：{fname}")
                with dc.expect_download(timeout=60000) as dl:
                    row.get_by_text("下载", exact=True).first.click(timeout=15000)
                d = dl.value
                out_dir.mkdir(parents=True, exist_ok=True)
                path = out_dir / d.suggested_filename
                d.save_as(str(path))
                logger(f"[syt] 已下载 {path.name}（{path.stat().st_size} B）")
                return path
            if "失败" in row_txt:
                raise RuntimeError(f"平台任务失败：{fname}")
            logger(f"[syt] 新记录生成中：{fname}")
        time.sleep(3)
    raise TimeoutError(f"{timeout_s}s 内未等到新任务完成")


def verify(path: Path) -> dict:
    import openpyxl

    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(max_row=3, values_only=True))
    header = [str(c) if c is not None else "" for c in rows[0]]
    body = [[str(c)[:20] if c is not None else "" for c in r][:6] for r in rows[1:3]]
    info = {
        "file": path.name,
        "sheet": ws.title,
        "rows": ws.max_row,
        "cols": ws.max_column,
        "header": header,
        "sample": body,
        "header_ok": _header_ok(header),
        "sha256": hashlib.sha256(path.read_bytes()).hexdigest(),
        "size": path.stat().st_size,
        "fetched_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    wb.close()
    return info


def run_one(ctx, dc: Page, mode: str, start: date, end: date, out_dir: Path,
            timeout_s: int, logger=print) -> dict:
    # 旧版异步任务按「提交时间 >= since」判断新记录；提前取基线，兼容两种平台形态
    since = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    page = ctx.new_page()
    page.goto(GOODS_LIST, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_timeout(9000)
    close_guide(page, logger)
    pick_self(page, logger)
    if mode == "week":
        try:
            pick_week(page, start, logger)
        except Exception as exc:  # noqa: BLE001
            # 平台「自然周」面板偶尔只能选到周一~周六，改用自定义区间选满整周
            logger(f"[syt] 自然周选择失败（{exc}），回退「自定义」区间 "
                   f"{start.isoformat()}~{end.isoformat()}")
            pick_range(page, start, end, logger)
    else:
        try:
            pick_range(page, start, end, logger)
        except Exception as exc:  # noqa: BLE001
            logger(f"[syt] 自定义区间失败（{exc}），回退「近30日」预设")
            pick_preset(page, "近30日", logger)
    pick_self(page, logger)  # 选日期会触发重渲染，导出前再确认一次
    shown = _date_labels(page)
    _check_window(shown, start, end, mode)
    path = export_direct(page, out_dir, start, end, logger, expect=shown)
    if path is None:
        logger(f"[syt] 任务基线时间={since}")
        path = fetch_new_record(ctx, dc, since, out_dir, timeout_s, logger)
        m2 = re.search(r"(\d{4})(\d{2})(\d{2})_(\d{4})(\d{2})(\d{2})", path.name)
        if m2:
            got = (f"{m2.group(1)}-{m2.group(2)}-{m2.group(3)}",
                   f"{m2.group(4)}-{m2.group(5)}-{m2.group(6)}")
            if got != tuple(shown):
                raise RuntimeError(
                    f"平台导出日期为 {got[0]}~{got[1]}，与筛选日期 {shown[0]}~{shown[1]} 不一致，已中止")
    page.close()

    path = normalize_file(path)
    info = verify(path)
    info.update({"mode": mode,
                 "start": f"{start:%Y%m%d}",
                 "end": f"{end:%Y%m%d}",
                 "record_id": ""})
    (path.with_suffix(".meta.json")).write_text(
        json.dumps(info, ensure_ascii=False, indent=2), encoding="utf-8")
    return info


def run_export(cfg: dict, out_dir: Path | None = None, modes=("week", "range"),
               timeout_s: int = 300, logger=print,
               week_start: date | None = None, week_end: date | None = None,
               range_start: date | None = None, range_end: date | None = None) -> dict:
    """供工作台调用：下载生意通商品列表（区间按传入日期走「自定义」）"""
    profile = Path(cfg.get("_profile_dir") or (kx.PROFILES_DIR / "syt"))
    out_dir = Path(out_dir) if out_dir else (kx.DATA_DIR / "syt")
    profile.mkdir(parents=True, exist_ok=True)
    out_dir.mkdir(parents=True, exist_ok=True)

    w_start, w_end = last_week()
    if week_start:
        w_start = week_start
    if week_end:
        w_end = week_end
    yesterday = date.today() - timedelta(days=1)
    r_start = range_start or (yesterday - timedelta(days=29))
    r_end = range_end or yesterday
    jobs = []
    if "week" in modes:
        jobs.append(("week", w_start, w_end))
    if "range" in modes:
        jobs.append(("range", r_start, r_end))

    results, errors = [], []
    with sync_playwright() as p:
        ctx = p.chromium.launch_persistent_context(
            user_data_dir=str(profile), channel="chrome", headless=True,
            args=["--no-sandbox", "--disable-gpu"],
            viewport={"width": 1680, "height": 1050}, accept_downloads=True)
        dc = ctx.new_page()
        try:
            for mode, s, e in jobs:
                label = (f"上一周({date_label(s, e)})" if mode == "week"
                         else f"自定义({date_label(s, e)})")
                logger(f"[syt] 开始：{label}")
                try:
                    results.append(run_one(ctx, dc, mode, s, e, out_dir, timeout_s, logger))
                except Exception as exc:  # noqa: BLE001
                    logger(f"[syt] 失败：{label} -> {type(exc).__name__}: {str(exc)[:200]}")
                    errors.append({"mode": mode, "error": str(exc)[:300]})
        finally:
            try:
                ctx.close()
            except Exception:  # noqa: BLE001
                pass

    logger("[syt] 汇总：")
    for r in results:
        logger(f"  ok {r['file']}  {r['rows']}x{r['cols']}  "
               f"{r['start']}~{r['end']}  表头{'匹配' if r['header_ok'] else '不匹配'}")
    for e in errors:
        logger(f"  x {e['mode']}  {e['error'][:120]}")
    return {"files": results, "errors": errors, "out_dir": str(out_dir),
            "week": date_label(w_start, w_end), "range": date_label(r_start, r_end)}


def main() -> int:
    ap = argparse.ArgumentParser(description="快手生意通商品列表取数")
    ap.add_argument("--mode", choices=["week", "range", "both"], default="both")
    ap.add_argument("--account", help="登录账号 id，默认取配置里第一个")
    ap.add_argument("--profile", help="覆盖 profile 目录")
    ap.add_argument("--out", help="输出目录，默认 data/syt")
    ap.add_argument("--timeout", type=int, default=300, help="单任务等待秒数")
    args = ap.parse_args()

    cfg = kx.load_config()
    if args.account:
        acct = kx.find_login_account(cfg, args.account)
        if not acct:
            print(f"[syt] 未找到登录账号: {args.account}", flush=True)
            return 2
        cfg = kx.account_cfg(cfg, acct)
    else:
        cfg = kx.default_account_cfg(cfg)
    if args.profile:
        cfg["_profile_dir"] = args.profile

    modes = ("week", "range") if args.mode == "both" else (args.mode,)
    res = run_export(cfg, Path(args.out) if args.out else None, modes, args.timeout)
    return 0 if not res["errors"] and all(f.get("header_ok") for f in res["files"]) else 1


if __name__ == "__main__":
    sys.exit(main())
