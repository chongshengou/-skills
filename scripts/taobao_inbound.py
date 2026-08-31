#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
淘宝订单 → 自动入库 工作流脚本（导出阶段）
========================================
把你在淘宝购买的商品，自动整理成一张「订单导出表」，供后续写入金山文档订单表格：

  1) 调用 taobao_orders_browser.py 抓取你「已买到的宝贝」订单
        （时间范围严格为 今年7月1日 00:00:00 ~ 当前日期 23:59:59）
  2) 仅保留必要字段：订单号 / 商品名称 / 规格型号 / 数量 / 购买时间 / 金额 / 订单状态
  3) 新增「入库状态」列，但【默认留空】——因尚未实际入库，
     待真正写入金山文档入库表后再补全（如「入库成功」）。不提前填写。
  4) 导出为本地 Excel，供后续更新至金山文档订单表格。

设计要点 / 默认行为（如不合用，看下方参数）：
  * 日期范围严格 今年7.1 ~ 今天，动态计算，不写死。
  * 默认剔除「交易失败 / 交易关闭 / 已取消 / 订单关闭 / 已关闭」的订单
    —— 这些不是真实购买，不应入库存。加 --keep-failed 可保留。
  * 入库状态列一律留空，符合「不提前填写入库状态」约束。
  * 浏览器抓取依赖 Playwright（taobao_orders_browser.py 负责）。
  * 无头模式 --headless 需要本地 taobao_cookies.json 仍有效；
    失效时脚本会报错，请在本人电脑上正常跑一次重新扫码登录。

用法：
  python taobao_inbound.py                 # 真实抓取（弹浏览器，扫码登录）
  python taobao_inbound.py --headless      # 用已保存 cookie 无头抓取（适合定时自动化）
  python taobao_inbound.py --demo          # 演示：不碰浏览器，验证入库链路
  python taobao_inbound.py --output 别的路径.xlsx
  python taobao_inbound.py --keep-failed   # 保留失败/关闭订单
"""

import os
import sys
import subprocess
import argparse
from datetime import datetime, date

# ============================================================
# 0. 依赖自检（本脚本只需要 openpyxl）
# ============================================================
def ensure_deps():
    try:
        __import__("openpyxl")
    except ImportError:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "openpyxl", "-q"])


# ============================================================
# 配置
# ============================================================
HERE = os.path.dirname(os.path.abspath(__file__))
BROWSER_SCRIPT = os.path.join(HERE, "taobao_orders_browser.py")
# ---- 目录锚点：脚本位于 src/，产出统一写到项目根的 output/ ----
PROJECT_ROOT = os.path.dirname(HERE)
OUTPUT_DIR = os.path.join(PROJECT_ROOT, "output")
os.makedirs(OUTPUT_DIR, exist_ok=True)
RAW_XLSX = os.path.join(OUTPUT_DIR, "_raw_orders.xlsx")
DEFAULT_OUTPUT = os.path.join(OUTPUT_DIR, "淘宝入库表.xlsx")

# 最终导出表字段（顺序即列顺序）
FINAL_HEADERS = ["订单号", "商品名称", "规格型号", "数量", "购买时间", "金额", "订单状态", "支付方式", "入库状态"]

# 入库状态默认留空：导出阶段尚未实际入库，不提前填写。
# 真正写入金山文档入库表后，由后续步骤补全（如「入库成功」）。
INBOUND_STATUS = ""

# 与浏览器脚本保持一致的剔除集合
EXCLUDED_STATUSES = {"交易失败", "交易关闭", "已取消", "订单关闭", "已关闭"}


# ============================================================
# 1. 日期范围（严格 今年7.1 ~ 今天）
# ============================================================
def start_of_july():
    return datetime(date.today().year, 7, 1, 0, 0, 0)


def end_of_today():
    t = date.today()
    return datetime(t.year, t.month, t.day, 23, 59, 59)


# ============================================================
# 2. 调用浏览器脚本抓取 → 产出临时 raw xlsx
# ============================================================
def run_extraction(headless, include_closed, raw_path, edge=False, fetch_sku=False):
    start = start_of_july().strftime("%Y-%m-%d")
    end = end_of_today().strftime("%Y-%m-%d")
    cmd = [sys.executable, BROWSER_SCRIPT,
           "--start-date", start, "--end-date", end,
           "--output", raw_path]
    if headless:
        cmd.append("--headless")
    if edge:
        cmd.append("--edge")
    if include_closed:
        cmd.append("--include-closed")
    if fetch_sku:
        cmd.append("--fetch-sku")
    print(f"[抓取] 调用 {os.path.basename(BROWSER_SCRIPT)}（{start} ~ {end}）...")
    subprocess.check_call(cmd)


# ============================================================
# 3. 读取 raw xlsx
# ============================================================
def read_raw(path):
    from openpyxl import load_workbook
    wb = load_workbook(path)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []
    header = rows[0]
    return [dict(zip(header, r)) for r in rows[1:]]


# ============================================================
# 4. 整理为入库表（选字段 + 加入库状态列）
# ============================================================
def build_inbound_table(raw_rows, include_failed):
    out = []
    dropped = 0
    for r in raw_rows:
        status = (r.get("订单状态") or "").strip()
        if not include_failed and status in EXCLUDED_STATUSES:
            dropped += 1
            continue
        out.append({
            "订单号": r.get("订单号", ""),
            "商品名称": r.get("商品名称", ""),
            "规格型号": r.get("规格型号", ""),
            "数量": r.get("数量", ""),
            "购买时间": r.get("下单时间", "") or r.get("购买时间", ""),
            "金额": r.get("金额", ""),
            "订单状态": status,
            "支付方式": r.get("支付方式", ""),
            "入库状态": INBOUND_STATUS,
        })
    if dropped:
        print(f"[整理] 已剔除失败/关闭/取消订单 {dropped} 条（非真实购买，不入库存）。")
    return out


# ============================================================
# 5. 导出入库表
# ============================================================
def export_inbound(rows, output_path):
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "淘宝入库"
    header_fill = PatternFill("solid", fgColor="4472C4")
    header_font = Font(bold=True, color="FFFFFF")
    thin = Side(style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    widths = {"订单号": 22, "商品名称": 48, "规格型号": 30, "数量": 8, "购买时间": 22,
              "金额": 14, "订单状态": 16, "支付方式": 16, "入库状态": 14}

    for c, h in enumerate(FINAL_HEADERS, 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    for ri, row in enumerate(rows, start=2):
        for c, h in enumerate(FINAL_HEADERS, 1):
            cell = ws.cell(row=ri, column=c, value=row.get(h, ""))
            cell.border = border
            cell.alignment = Alignment(vertical="center", wrap_text=(h == "商品名称"))

    for c, h in enumerate(FINAL_HEADERS, 1):
        ws.column_dimensions[get_column_letter(c)].width = widths.get(h, 16)

    ws.freeze_panes = "A2"
    wb.save(output_path)


# ============================================================
# 6. 演示数据（不碰浏览器，验证入库链路）
# ============================================================
def demo_raw():
    return [
        {"订单号": "5127694237786012022", "商品名称": "Apple iPhone 16 Pro 256G 沙漠色",
         "规格型号": "颜色分类:沙漠色; 存储容量:256GB", "数量": "1",
         "下单时间": "2026-07-03", "金额": "7999.00", "订单状态": "交易成功"},
        {"订单号": "5127694237786012023", "商品名称": "小米空气净化器4 Pro",
         "规格型号": "套装:标准版", "数量": "2",
         "下单时间": "2026-07-19", "金额": "1299.00", "订单状态": "交易成功"},
        {"订单号": "5127694237786012024", "商品名称": "罗技 MX Master 3S 无线鼠标",
         "规格型号": "颜色:石墨黑", "数量": "1",
         "下单时间": "2026-08-10", "金额": "1398.00", "订单状态": "待收货"},
        {"订单号": "5127694237786012025", "商品名称": "戴森 V12 无线吸尘器",
         "规格型号": "颜色:镍铜色", "数量": "1",
         "下单时间": "2026-08-18", "金额": "3990.00", "订单状态": "交易失败"},   # 会被剔除
        {"订单号": "5127694237786012027", "商品名称": "某商品（已取消）",
         "规格型号": "", "数量": "1",
         "下单时间": "2026-08-25", "金额": "200.00", "订单状态": "交易关闭"},   # 会被剔除
    ]


# ============================================================
# 7. 主流程
# ============================================================
def main():
    ap = argparse.ArgumentParser(description="淘宝订单自动入库工作流")
    ap.add_argument("--headless", action="store_true", help="无头抓取（需有效 taobao_cookies.json）")
    ap.add_argument("--edge", action="store_true", help="用本机 Microsoft Edge 浏览器（免下载 Chromium）")
    ap.add_argument("--keep-failed", action="store_true", help="保留交易失败/关闭/取消订单")
    ap.add_argument("--fetch-sku", action="store_true", help="开订单详情页补抓 规格型号/数量（需本机真人浏览器跑；无头被拦则留空）")
    ap.add_argument("--output", default=DEFAULT_OUTPUT, help="最终入库表路径")
    ap.add_argument("--demo", action="store_true", help="演示模式：不碰浏览器，验证入库链路")
    args = ap.parse_args()

    ensure_deps()

    if args.demo:
        print("[演示] 用内置示例验证入库链路（含剔除失败/关闭订单）...")
        raw = demo_raw()
        rows = build_inbound_table(raw, args.keep_failed)
        export_inbound(rows, args.output)
        print(f"[完成] 演示入库表已导出 {len(rows)} 条到: {os.path.abspath(args.output)}")
        return

    run_extraction(args.headless, args.keep_failed, RAW_XLSX, edge=args.edge, fetch_sku=args.fetch_sku)
    raw = read_raw(RAW_XLSX)
    rows = build_inbound_table(raw, args.keep_failed)
    export_inbound(rows, args.output)
    print(f"[完成] 订单导出表已生成：{os.path.abspath(args.output)}")
    print(f"        共 {len(rows)} 条，入库状态列【留空】，待实际入库后补全。")


if __name__ == "__main__":
    main()
