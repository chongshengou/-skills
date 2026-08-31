#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
淘宝订单导出脚本 (TOP API)
==========================
通过淘宝开放平台(TOP) API 获取指定时间段内的订单（购买订单 / 卖出订单），
整理为表格并导出为 Excel(.xlsx)。

功能:
  * 自定义起止时间:  --start / --end  (格式 "2026-08-01 00:00:00")
  * 自动整理字段:    订单号、商品名称、单价、数量、金额、下单时间、
                     订单状态、买家、收货人、手机号、收货地址
  * 依赖自检自动安装: openpyxl / requests / tzdata（缺失时自动 pip 安装）
  * 演示模式:        --demo 无需任何凭证即可生成示例 Excel，验证导出流程
  * 分页拉取:        自动翻页直到取完全部订单，并做简单频控

使用 TOP API 需具备:
  * app_key    淘宝开放平台应用的 AppKey
  * app_secret 淘宝开放平台应用的 AppSecret
  * session    用户/卖家授权码（通过 OAuth 授权获取）
将以上信息通过命令行参数或环境变量传入即可。

淘宝开放平台: https://open.taobao.com
网关地址:     https://gw.api.taobao.com/router/rest
"""

import os
import sys
import time
import hashlib
import argparse
import subprocess
from datetime import datetime

# ============================================================
# 0. 依赖自检与自动安装（缺失则自动 pip 安装，无需手动操作）
# ============================================================
def ensure_deps():
    required = {"openpyxl": "openpyxl", "requests": "requests", "tzdata": "tzdata"}
    missing = []
    for mod, pkg in required.items():
        try:
            __import__(mod)
        except ImportError:
            missing.append(pkg)
    if missing:
        print(f"[依赖] 检测到缺失: {missing}，正在自动安装...")
        try:
            subprocess.check_call([sys.executable, "-m", "pip", "install", *missing, "-q"])
            print("[依赖] 安装完成。")
        except Exception as e:  # noqa
            print(f"[依赖] 自动安装失败: {e}")
            print("请手动执行: pip install " + " ".join(missing))
            sys.exit(1)


ensure_deps()

import requests  # noqa: E402
from openpyxl import Workbook  # noqa: E402
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side  # noqa: E402
from openpyxl.utils import get_column_letter  # noqa: E402


# ============================================================
# 1. TOP API 调用封装
# ============================================================
TOP_GATEWAY = "https://gw.api.taobao.com/router/rest"
TOP_GATEWAY_ALT = "https://eco.taobao.com/router/rest"

DEFAULT_METHOD_BOUGHT = "taobao.trades.bought.get"   # 买家购买订单
DEFAULT_METHOD_SOLD = "taobao.trades.sold.get"       # 卖家卖出订单

# 需要返回的字段（交易级 + 子订单级）
FIELDS = (
    "tid,status,created,payment,receiver_name,receiver_address,"
    "receiver_mobile,receiver_phone,buyer_nick,orders"
)


def _now_cst_str():
    """TOP 要求时间戳为 GMT+8，格式 yyyy-MM-dd HH:mm:ss。"""
    try:
        from zoneinfo import ZoneInfo
        return datetime.now(ZoneInfo("Asia/Shanghai")).strftime("%Y-%m-%d %H:%M:%S")
    except Exception:
        # 回退：假设本地机器已处于中国时区
        return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def sign_md5(params: dict, secret: str) -> str:
    """
    TOP MD5 签名: MD5(secret + 按 key 升序拼接的(key+value) + secret).upper()
    注意: sign 参数本身不参与签名计算。
    """
    items = sorted(params.items(), key=lambda kv: kv[0])
    raw = secret
    for k, v in items:
        if v is None:
            continue
        raw += f"{k}{v}"
    raw += secret
    return hashlib.md5(raw.encode("utf-8")).hexdigest().upper()


def call_top(method, app_key, app_secret, session, biz_params, gateway=TOP_GATEWAY):
    """调用 TOP API，返回解析后的 JSON dict（自动尝试主/备网关）。"""
    params = {
        "method": method,
        "app_key": app_key,
        "sign_method": "md5",
        "timestamp": _now_cst_str(),
        "format": "json",
        "v": "2.0",
    }
    if session:
        params["session"] = session
    params.update(biz_params)
    params["sign"] = sign_md5(params, app_secret)

    last_err = None
    for gw in (gateway, TOP_GATEWAY_ALT):
        try:
            resp = requests.post(gw, data=params, timeout=30)
            return resp.json()
        except Exception as e:  # noqa
            last_err = e
    raise RuntimeError(f"TOP API 调用失败: {last_err}")


# ============================================================
# 2. 订单获取与字段整理
# ============================================================
def fetch_orders(app_key, app_secret, session, start, end,
                 method=DEFAULT_METHOD_BOUGHT, page_size=40, gateway=TOP_GATEWAY):
    """分页获取订单，返回交易(trade)列表。"""
    all_trades = []
    page_no = 1
    while True:
        biz = {
            "fields": FIELDS,
            "start_created": start,
            "end_created": end,
            "page_no": page_no,
            "page_size": page_size,
        }
        data = call_top(method, app_key, app_secret, session, biz, gateway)

        resp_key = method.replace(".", "_") + "_response"
        if "error_response" in data:
            err = data["error_response"]
            raise RuntimeError(
                f"TOP 错误 {err.get('code')}: {err.get('sub_msg') or err.get('msg')}"
            )
        if resp_key not in data:
            raise RuntimeError(f"未知响应结构: {data}")

        resp = data[resp_key]
        trades = resp.get("trades", {}).get("trade", [])
        if not isinstance(trades, list):
            trades = [trades] if trades else []
        if not trades:
            break

        all_trades.extend(trades)

        total = int(resp.get("total_results", 0))
        has_next = str(resp.get("has_next", "false")).lower()
        if has_next == "false" or (total and len(all_trades) >= total):
            break
        page_no += 1
        time.sleep(0.3)  # 简单频控，避免触发 TOP 限流
    return all_trades


def flatten_orders(trades):
    """将交易（可能含多个子商品）展开为订单行，每行对应一个商品。"""
    rows = []
    for t in trades:
        tid = t.get("tid")
        created = t.get("created")
        receiver_name = t.get("receiver_name", "")
        receiver_address = t.get("receiver_address", "")
        receiver_mobile = t.get("receiver_mobile", "")
        receiver_phone = t.get("receiver_phone", "")
        buyer_nick = t.get("buyer_nick", "")
        payment = t.get("payment", "")
        status = t.get("status", "")

        orders = t.get("orders", {}).get("order", [])
        if not isinstance(orders, list):
            orders = [orders] if orders else []

        if not orders:
            # 无子订单明细时，退化为整单一行
            rows.append({
                "订单号": tid, "商品名称": t.get("title", "(整单)"),
                "单价": "", "数量": "", "金额": payment,
                "下单时间": created, "订单状态": status, "买家": buyer_nick,
                "收货人": receiver_name, "手机号": receiver_mobile or receiver_phone,
                "收货地址": receiver_address,
            })
            continue

        for o in orders:
            rows.append({
                "订单号": tid,
                "商品名称": o.get("title", ""),
                "单价": o.get("price", ""),
                "数量": o.get("num", ""),
                "金额": o.get("total_fee", "") or o.get("payment", ""),
                "下单时间": created,
                "订单状态": status,
                "买家": buyer_nick,
                "收货人": receiver_name,
                "手机号": receiver_mobile or receiver_phone,
                "收货地址": receiver_address,
            })
    return rows


# ============================================================
# 3. 导出 Excel
# ============================================================
HEADERS = ["订单号", "商品名称", "单价", "数量", "金额", "下单时间",
           "订单状态", "买家", "收货人", "手机号", "收货地址"]
COL_WIDTHS = {"订单号": 20, "商品名称": 42, "单价": 12, "数量": 8, "金额": 14,
              "下单时间": 22, "订单状态": 18, "买家": 20, "收货人": 14,
              "手机号": 16, "收货地址": 42}


def export_excel(rows, output_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "淘宝订单"

    header_fill = PatternFill("solid", fgColor="4472C4")
    header_font = Font(bold=True, color="FFFFFF")
    thin = Side(style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for c, h in enumerate(HEADERS, 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    for r, row in enumerate(rows, start=2):
        for c, h in enumerate(HEADERS, 1):
            cell = ws.cell(row=r, column=c, value=row.get(h, ""))
            cell.border = border
            cell.alignment = Alignment(
                vertical="center",
                wrap_text=(h in ("商品名称", "收货地址")),
            )

    for c, h in enumerate(HEADERS, 1):
        ws.column_dimensions[get_column_letter(c)].width = COL_WIDTHS.get(h, 16)

    ws.freeze_panes = "A2"
    wb.save(output_path)


# ============================================================
# 4. 演示数据（无需凭证即可验证导出流程）
# ============================================================
def demo_rows():
    sample = [
        ("2384910283918273", "Apple iPhone 16 Pro 256G 沙漠色", "7999.00", 1, "7999.00",
         "2026-08-01 10:12:33", "TRADE_FINISHED", "tb_buyer_01", "张三", "13800001111", "北京市朝阳区建国路1号"),
        ("2384910283918274", "小米空气净化器4 Pro", "1299.00", 1, "1299.00",
         "2026-08-03 21:45:10", "TRADE_FINISHED", "tb_buyer_02", "李四", "13900002222", "上海市浦东新区世纪大道2号"),
        ("2384910283918275", "罗技 MX Master 3S 无线鼠标", "699.00", 2, "1398.00",
         "2026-08-10 09:03:55", "WAIT_SELLER_SEND_GOODS", "tb_buyer_03", "王五", "13700003333", "广东省深圳市南山区科技园3号"),
        ("2384910283918276", "戴森 V12 无线吸尘器", "3990.00", 1, "3990.00",
         "2026-08-18 15:20:41", "TRADE_FINISHED", "tb_buyer_04", "赵六", "13600004444", "浙江省杭州市西湖区文三路4号"),
        ("2384910283918277", "网易云音乐黑胶VIP年卡", "158.00", 1, "158.00",
         "2026-08-22 12:00:09", "TRADE_FINISHED", "tb_buyer_05", "钱七", "13500005555", "江苏省南京市鼓楼区中山路5号"),
    ]
    rows = []
    for tid, title, price, num, total, created, status, buyer, name, phone, addr in sample:
        rows.append({
            "订单号": tid, "商品名称": title, "单价": price, "数量": num,
            "金额": total, "下单时间": created, "订单状态": status, "买家": buyer,
            "收货人": name, "手机号": phone, "收货地址": addr,
        })
    return rows


# ============================================================
# 5. 主流程 / 命令行入口
# ============================================================
# ---- 目录锚点：脚本位于 src/，产出统一写到项目根的 output/ ----
_SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
_PROJECT_ROOT = os.path.dirname(_SCRIPT_DIR)
OUTPUT_DIR = os.path.join(_PROJECT_ROOT, "output")
os.makedirs(OUTPUT_DIR, exist_ok=True)


def main():
    parser = argparse.ArgumentParser(description="淘宝订单导出工具 (TOP API)")
    parser.add_argument("--app-key", default=os.getenv("TAOBAO_APP_KEY", ""), help="TOP AppKey")
    parser.add_argument("--app-secret", default=os.getenv("TAOBAO_APP_SECRET", ""), help="TOP AppSecret")
    parser.add_argument("--session", default=os.getenv("TAOBAO_SESSION", ""), help="用户/卖家授权码 session")
    parser.add_argument("--method", default=os.getenv("TAOBAO_METHOD", DEFAULT_METHOD_BOUGHT),
                        help=f"API 方法，默认购买订单 {DEFAULT_METHOD_BOUGHT}；卖家用 {DEFAULT_METHOD_SOLD}")
    parser.add_argument("--start", help='起始时间, 格式 "2026-08-01 00:00:00"')
    parser.add_argument("--end", help='结束时间, 格式 "2026-08-25 23:59:59"')
    parser.add_argument("--output", default=os.path.join(OUTPUT_DIR, "taobao_orders.xlsx"), help="导出 Excel 路径")
    parser.add_argument("--page-size", type=int, default=40, help="每页条数(最大100)")
    parser.add_argument("--gateway", default=TOP_GATEWAY, help="TOP 网关地址")
    parser.add_argument("--demo", action="store_true", help="演示模式：使用内置示例数据生成 Excel（无需凭证）")
    args = parser.parse_args()

    if args.demo:
        print("[演示] 生成示例订单并导出 Excel ...")
        rows = demo_rows()
        export_excel(rows, args.output)
        print(f"[完成] 已导出 {len(rows)} 条订单到: {os.path.abspath(args.output)}")
        return

    if not (args.app_key and args.app_secret and args.session):
        print("缺少必要凭证 (app_key / app_secret / session)。")
        print("请通过命令行参数或环境变量传入：")
        print("  TAOBAO_APP_KEY / TAOBAO_APP_SECRET / TAOBAO_SESSION")
        print("或加上 --demo 体验示例导出。")
        sys.exit(1)

    if not (args.start and args.end):
        print('请指定 --start 与 --end 时间，格式如: "2026-08-01 00:00:00"')
        sys.exit(1)

    print(f"[获取] 调用 {args.method} ({args.start} ~ {args.end}) ...")
    trades = fetch_orders(args.app_key, args.app_secret, args.session,
                          args.start, args.end, args.method, args.page_size, args.gateway)
    print(f"[获取] 共 {len(trades)} 笔交易，展开订单行 ...")
    rows = flatten_orders(trades)
    export_excel(rows, args.output)
    print(f"[完成] 已导出 {len(rows)} 条订单行到: {os.path.abspath(args.output)}")


if __name__ == "__main__":
    main()
