#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
淘宝订单 → 5 列清洗导出（在已有导出文件基础上迭代）
==================================================
读取先前「浏览器自动化」已解析并落盘的订单文件（默认 _raw_orders.xlsx），
重新整理为最终交付格式：

    购买时间, 金额, 商品名称, 规格型号, 数量

字段口径：
  * 购买时间：统一 YYYY-MM-DD（来自原「下单时间」）。存储为文本，保证格式不被 Excel 改写。
  * 金额：纯数字、保留两位小数、不带任何货币符号/千分位。取「订单实付款」
          （已扣优惠、含运费后的实际支付净额）；本数据集已剔除失败/关闭/取消订单，
          故不含退款单。存储为数值并设单元格格式 0.00（可求和、显示两位小数）。
  * 商品名称：完整标题，不做截断。
  * 规格型号：颜色/尺码/套餐等 SKU 信息，多个属性用空格分隔。
             脚本自动提取「维度:值」中的"值"并以空格连接
             （例：'颜色分类:沙漠色; 存储容量:256GB' -> '沙漠色 256GB'）。
             原解析在「列表页」未抓到 SKU（需进入订单详情页），当前数据该列留空；
             补全需在你电脑重跑抓取并加 --fetch-sku。
  * 数量：整数。
  * 一个订单含多个商品时，每个商品单独占一行，并重复该订单的购买时间
     —— 上游浏览器脚本的 to_rows 已按商品拆行，本脚本继承该结构。

输出：
  * <output>.xlsx   —— 5 列表头固定，UTF-8 内部编码（Excel 直接打开中文不乱码，
                        xlsx 为 zip 容器、本不需要 BOM；BOM 仅对文本/CSV 有意义）。
  * <output>.csv    —— 同名 UTF-8 带 BOM 文本文件，便于直接在 Excel 中“数据→从文本”导入
                       或规避某些旧环境乱码，列与顺序与 xlsx 完全一致。

用法：
  python export_orders_clean.py                       # 用默认 _raw_orders.xlsx
  python export_orders_clean.py --input 别的文件.xlsx --output 结果
  python export_orders_clean.py --demo                # 不读文件，用内置样例验证
"""

import os
import sys
import csv
import re
import argparse
from datetime import datetime

# 依赖自检
try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    import subprocess
    subprocess.check_call([sys.executable, "-m", "pip", "install", "openpyxl", "-q"])
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
# ---- 目录锚点：脚本位于 src/，产出统一写到项目根的 output/ ----
PROJECT_ROOT = os.path.dirname(HERE)
OUTPUT_DIR = os.path.join(PROJECT_ROOT, "output")
os.makedirs(OUTPUT_DIR, exist_ok=True)
DEFAULT_INPUT = os.path.join(OUTPUT_DIR, "_raw_orders.xlsx")
DEFAULT_OUTPUT = os.path.join(OUTPUT_DIR, "淘宝订单_2026-07_08")

# 最终交付表头（固定顺序）
HEADERS = ["购买时间", "金额", "商品名称", "规格型号", "数量"]

# 原文件列名 -> 最终列名 的映射（兼容多种来源文件）
COL_MAP = {
    "下单时间": "购买时间",
    "购买时间": "购买时间",
    "金额": "金额",
    "商品名称": "商品名称",
    "规格型号": "规格型号",
    "数量": "数量",
}

DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
AMT_RE = re.compile(r"^\d+(\.\d{1,2})?$")

# 规格型号里偶见的装饰性符号（页面自带，非真实规格），归一化时从整段剔除。
# 注：保留 · • 等可能作为分隔符的字符，避免误删真实规格（如 "UART·IIC"）。
DECOR_RE = re.compile(r"[⭐★☆◆●▶◀✔✓◾▪]+")


def norm_amount(v):
    """金额：纯数字、2 位小数。无法解析返回空串（缺失留空）。"""
    if v is None:
        return ""
    s = str(v).strip()
    s = s.replace("¥", "").replace("￥", "").replace(",", "").replace("，", "").replace("RMB", "").replace("rmb", "")
    s = s.strip()
    if not s:
        return ""
    m = re.search(r"(\d+(?:\.\d{1,2})?)", s)
    if not m:
        return ""
    try:
        return float(m.group(1))
    except ValueError:
        return ""


def norm_qty(v):
    """数量：整数。无法解析返回空（缺失留空）。"""
    if v is None:
        return ""
    s = str(v).strip()
    m = re.search(r"\d+", s)
    if not m:
        return ""
    try:
        return int(m.group(0))
    except ValueError:
        return ""


def norm_sku(v):
    """规格型号：提取各属性「值」、用空格分隔（去掉"维度: "前缀），并剔除首尾装饰符。
    例：'颜色分类:沙漠色; 存储容量:256GB' -> '沙漠色 256GB'；
        '⭐经典消毒液⭐750ml*1瓶' -> '经典消毒液750ml*1瓶'。缺失返回空串。"""
    if v is None:
        return ""
    s = str(v).strip()
    if not s:
        return ""

    def _clean(seg):
        seg = seg.strip()
        # 去掉首尾装饰性符号
        seg = DECOR_RE.sub("", seg).strip()
        return seg

    # 优先提取 "维度:值" 里的"值"（中英文冒号均可）
    pairs = re.findall(r'(?:^|[;；,，、\n])\s*[^:：\n]+[:：]\s*([^;；,，、\n]+)', s)
    if pairs:
        vals = [_clean(p) for p in pairs if _clean(p)]
        if vals:
            return " ".join(vals)
    # 退化处理：按分隔符拆分后的各段（保留原样空格）
    parts = re.split(r'[;；,，、\n]+', s)
    vals = [_clean(p) for p in parts if _clean(p)]
    return " ".join(vals)


def norm_time(v):
    """购买时间：统一 YYYY-MM-DD。原值若带时分秒则截断到日；非法返回空。"""
    if v is None:
        return ""
    s = str(v).strip()
    m = re.match(r"(\d{4}-\d{2}-\d{2})", s)
    if m:
        return m.group(1)
    return ""


def read_source(path):
    wb = load_workbook(path, read_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []
    header = [str(c).strip() if c is not None else "" for c in rows[0]]
    # 建立 原列名->索引
    idx = {}
    for i, h in enumerate(header):
        if h in COL_MAP:
            idx[COL_MAP[h]] = i
    out = []
    for r in rows[1:]:
        rec = {}
        for final_name, ci in idx.items():
            rec[final_name] = r[ci] if ci < len(r) else None
        out.append(rec)
    return out


def build_records(raw):
    """把源记录映射为最终 5 列，并做归一化。"""
    recs = []
    for r in raw:
        recs.append({
            "购买时间": norm_time(r.get("购买时间")),
            "金额": norm_amount(r.get("金额")),
            "商品名称": (str(r.get("商品名称")).strip() if r.get("商品名称") is not None else ""),
            "规格型号": norm_sku(r.get("规格型号")),
            "数量": norm_qty(r.get("数量")),
        })
    return recs


def export_xlsx(records, path):
    wb = Workbook()
    ws = wb.active
    ws.title = "淘宝订单"
    header_fill = PatternFill("solid", fgColor="4472C4")
    header_font = Font(bold=True, color="FFFFFF")
    thin = Side(style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    widths = {"购买时间": 14, "金额": 14, "商品名称": 60, "规格型号": 30, "数量": 8}

    for c, h in enumerate(HEADERS, 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    for ri, rec in enumerate(records, start=2):
        for c, h in enumerate(HEADERS, 1):
            v = rec.get(h, "")
            cell = ws.cell(row=ri, column=c)
            if h == "金额" and v != "":
                cell.value = v
                cell.number_format = "0.00"   # 纯数字 + 两位小数，无千分位
            elif h == "数量" and v != "":
                cell.value = v                # 整数
            else:
                cell.value = v                # 文本（购买时间/商品名称/规格型号），缺失即留空
            cell.border = border
            cell.alignment = Alignment(vertical="center", wrap_text=(h == "商品名称"))

    for c, h in enumerate(HEADERS, 1):
        ws.column_dimensions[get_column_letter(c)].width = widths.get(h, 16)
    ws.freeze_panes = "A2"
    wb.save(path)


def export_csv(records, path):
    # utf-8-sig = UTF-8 带 BOM，Excel 直接打开中文不乱码
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(HEADERS)
        for rec in records:
            amt = rec.get("金额", "")
            amt_s = "" if amt == "" else f"{amt:.2f}"
            qty = rec.get("数量", "")
            qty_s = "" if qty == "" else str(qty)
            w.writerow([
                rec.get("购买时间", ""),
                amt_s,
                rec.get("商品名称", ""),
                rec.get("规格型号", ""),
                qty_s,
            ])


def demo_raw():
    return [
        {"购买时间": "2026-07-03", "金额": "7999.00", "商品名称": "Apple iPhone 16 Pro 256G 沙漠色",
         "规格型号": "颜色分类:沙漠色; 存储容量:256GB", "数量": "1"},
        {"购买时间": "2026-08-10", "金额": "1398.00", "商品名称": "罗技 MX Master 3S 无线鼠标；鼠标垫",
         "规格型号": "", "数量": "2"},
        {"购买时间": "2026-08-25", "金额": "200", "商品名称": "某商品（无规格）",
         "规格型号": None, "数量": "1"},
    ]


def main():
    ap = argparse.ArgumentParser(description="淘宝订单 5 列清洗导出")
    ap.add_argument("--input", default=DEFAULT_INPUT, help="源订单文件（默认 _raw_orders.xlsx）")
    ap.add_argument("--output", default=DEFAULT_OUTPUT, help="输出基名（自动加 .xlsx / .csv）")
    ap.add_argument("--demo", action="store_true", help="演示：用内置样例验证，不读文件")
    args = ap.parse_args()

    if args.demo:
        raw = demo_raw()
        print("[演示] 用内置样例验证清洗逻辑...")
    else:
        if not os.path.exists(args.input):
            print(f"[错误] 源文件不存在: {args.input}")
            sys.exit(1)
        raw = read_source(args.input)
        print(f"[读取] 源文件: {args.input}，共 {len(raw)} 条记录")

    recs = build_records(raw)

    # 统计
    n_sku = sum(1 for r in recs if r["规格型号"] != "")
    n_amt = sum(1 for r in recs if r["金额"] != "")
    n_qty = sum(1 for r in recs if r["数量"] != "")
    n_time = sum(1 for r in recs if r["购买时间"] != "")
    print(f"[统计] 总记录 {len(recs)} | 购买时间有值 {n_time} | 金额有值 {n_amt} | "
          f"商品名称有值 {sum(1 for r in recs if r['商品名称'])} | 规格型号有值 {n_sku} | 数量有值 {n_qty}")

    xlsx_path = args.output + ".xlsx"
    csv_path = args.output + ".csv"
    export_xlsx(recs, xlsx_path)
    export_csv(recs, csv_path)
    print(f"[完成] 已导出:\n   {os.path.abspath(xlsx_path)}\n   {os.path.abspath(csv_path)}")
    if n_sku == 0:
        print("[提示] 规格型号列当前全部为空：原解析在「列表页」未抓到 SKU（SKU 需进入订单详情页）。"
              "如需补全，请在你的电脑上重跑抓取并加 --fetch-sku（详见对话说明）。")


if __name__ == "__main__":
    main()
