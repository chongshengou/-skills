#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
淘宝「已买到的宝贝」订单导出脚本 (浏览器自动化)
=================================================
用真实 Chromium 打开你的淘宝账号「已买到的宝贝」页面，
手动扫码登录后自动翻页抓取订单，按时间范围过滤并剔除
交易失败/关闭/取消的订单，导出为 Excel(.xlsx)。

为什么用浏览器自动化而不是 TOP API？
  淘宝开放平台不向「个人买家」开放"查询自己购买订单"的接口权限
  （订单类接口需企业资质，且 taobao.trades.bought.get 不开放给第三方应用）。
  本脚本只操作你【自己的账号、自己的登录态、自己的数据】，无需任何
  企业资质或 API 权限，是最现实的个人订单导出方案。

适用场景：导出你自己买的订单（个人消费记录）。
红线：仅用于本人账号数据导出，请勿用于抓取他人店铺/他人数据。

依赖：playwright、openpyxl、tzdata（缺失时自动安装，并自动下载 Chromium）。
浏览器：默认使用 Playwright 自带的 Chromium；也可加 --edge 改用本机已安装的
      Microsoft Edge（--edge 时不下载 Chromium，使用系统 Edge）。
运行环境：需在【有显示器的电脑】上运行，以便扫码登录（无头服务器无法扫码）。
"""

import os
import sys
import json
import re
import time
import subprocess
import argparse
from datetime import datetime

# ============================================================
# 0. 依赖自检与自动安装
# ============================================================
def ensure_deps():
    required = {"playwright": "playwright", "openpyxl": "openpyxl", "tzdata": "tzdata"}
    missing = []
    for mod, pkg in required.items():
        try:
            __import__(mod)
        except ImportError:
            missing.append(pkg)
    if missing:
        print(f"[依赖] 检测到缺失: {missing}，正在自动安装...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", *missing, "-q"])
        print("[依赖] 安装完成。")


ensure_deps()

from playwright.sync_api import sync_playwright  # noqa: E402
from openpyxl import Workbook  # noqa: E402
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side  # noqa: E402
from openpyxl.utils import get_column_letter  # noqa: E402


def ensure_browser(channel=None):
    """仅在真正启动浏览器前调用：确认目标浏览器已就绪。
    channel=None  -> 下载/校验 Playwright 自带 Chromium
    channel='msedge' -> 使用本机已安装的 Microsoft Edge（不下载）
    """
    if channel == "msedge":
        # Edge 为系统已安装浏览器，无需 Playwright 下载；仅探测是否可用
        try:
            with sync_playwright() as p:
                p.chromium.launch(channel="msedge", headless=True)
            print("[依赖] 已检测到 Microsoft Edge。")
        except Exception as e:  # noqa
            print("[依赖] 未检测到 Microsoft Edge，请先安装：https://www.microsoft.com/edge")
            print(f"        错误详情: {e}")
            sys.exit(1)
        return
    # 默认 Chromium
    try:
        with sync_playwright() as p:
            p.chromium.launch(headless=True)
    except Exception:
        print("[依赖] 未检测到 Chromium，正在下载（约 100~150MB，请稍候）...")
        try:
            subprocess.check_call([sys.executable, "-m", "playwright", "install", "chromium"])
            print("[依赖] Chromium 下载完成。")
        except subprocess.CalledProcessError as e:  # noqa
            print("[依赖] Chromium 下载失败。常见原因：")
            print("  1) 上一次安装被中断，残留锁文件。可手动删除后重试：")
            print("     rm -R \"%LOCALAPPDATA%\\ms-playwright\\__dirlock\"")
            print("  2) 网络问题导致下载中断，请检查网络后重跑本脚本。")
            print(f"  原始错误码: {e.returncode}")
            sys.exit(1)


# ============================================================
# 配置
# ============================================================
BUYER_ORDER_URL = "https://buyertrade.taobao.com/trade/itemlist/list_bought_items.htm"
COOKIE_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "taobao_cookies.json")

# ---- 目录锚点：脚本位于 src/，所有产出统一写到项目根的 output/ ----
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
PROJECT_ROOT = os.path.dirname(SCRIPT_DIR)
OUTPUT_DIR = os.path.join(PROJECT_ROOT, "output")
CACHE_DIR = os.path.join(OUTPUT_DIR, "cache")
os.makedirs(CACHE_DIR, exist_ok=True)

# 默认导出区间：2026-07-01 ~ 2026-08-31
DEFAULT_START = "2026-07-01"
DEFAULT_END = "2026-08-31"

# 需要剔除的订单状态（交易失败类）。可按需修改。
EXCLUDED_STATUSES = {"交易失败", "交易关闭", "已取消", "订单关闭", "已关闭"}

# 常见状态关键词（用于在订单文本中识别状态）
KNOWN_STATUSES = [
    "交易成功", "交易失败", "交易关闭", "已取消", "订单关闭", "已关闭",
    "等待买家付款", "待付款", "买家已付款", "待发货", "卖家已发货",
    "待收货", "已签收", "确认收货", "退款中", "售后中", "退货退款中",
]


# ============================================================
# 1. 页面内抽取订单（在浏览器上下文里用 JS 解析，最稳）
# ============================================================
def _num(s):
    """从文本里抠第一个整数。"""
    import re
    m = re.search(r"\d+", s or "")
    return m.group(0) if m else ""


EXTRACT_JS = r"""
() => {
  function txt(el){ return el ? (el.textContent || '').replace(/\s+/g,' ').trim() : ''; }
  function num(s){ const m = (s||'').match(/\d+/); return m ? m[0] : ''; }
  // 订单卡片容器：id 形如 shopOrderContainer_{19位订单号}
  const cards = document.querySelectorAll('[id^="shopOrderContainer_"]');
  const out = [];
  for (const card of cards){
    const orderNo = (card.id || '').replace('shopOrderContainer_','').trim();
    // 下单时间（淘宝只展示日期，没有时分秒）
    const timeEl = card.querySelector('[class*="shopInfoOrderTime"]');
    const orderTime = txt(timeEl);
    // 订单状态
    const statusEl = card.querySelector('[class*="shopInfoStatus"]');
    const status = txt(statusEl);
    // 订单详情页链接（用于补抓 规格型号 / 数量，列表页不展示规格）
    const detailEl = card.querySelector('a[class*="shopInfoOrderDetail"], a[href*="orderDetail"]');
    const detailUrl = detailEl ? (detailEl.getAttribute("href") || "") : "";
    // 商品子单：每个 [class*="orderDetailCol"] 对应一个子单
    const itemCols = card.querySelectorAll('[class*="orderDetailCol"]');
    const items = [];
    itemCols.forEach(col => {
      const titleEl = col.querySelector('[class*="titleText"]');
      let t = txt(titleEl);
      if (!t) {
        const a = col.querySelector('a[href*="item.taobao.com"], a[href*="item.tmall.com"]');
        t = txt(a);
      }
      t = t.replace(/\[交易快照\]/g,'').trim();
      if (!t) return;
      // 规格型号（SKU）：优先按 class 命中，再兜底从列文本里抓 "key:value" 形式的规格串
      let sku = '';
      const skuEl = col.querySelector(
        '[class*="sku"], [class*="SKU"], [class*="spec"], [class*="Spec"], ' +
        '[class*="itemProps"], [class*="props"], [class*="orderDetailSku"], [class*="skuInfo"]'
      );
      if (skuEl) sku = txt(skuEl);
      if (!sku){
        // 兜底：仅匹配真实规格关键词（避免误抓"签收代收点"等收货地址）
        const SPEC_KEYS = ["颜色分类","颜色","分类","套餐","内存","版本","容量","尺码",
                           "材质","规格","型号","功率","电压","重量","尺寸","风格","图案",
                           "类型","等级","适用","克重","千克","毫升","升","支","盒","瓶","包","个"];
        const m = (col.textContent || "").match(
          new RegExp("(?:" + SPEC_KEYS.join("|") + ")[：:][^\\n;；]{1,24}", "g"));
        if (m) sku = m.join("; ").replace(/\s+/g, " ").trim();
      }
      // 数量：优先按 class 命中（quantity/count/num 等），再兜底抓 "x数字 / ×数字"
      let qty = '';
      const qtyEl = col.querySelector(
        '[class*="quantity"], [class*="Quantity"], [class*="count"], [class*="Count"], ' +
        '[class*="itemCount"], [class*="itemNum"], [class*="number"], [class*="amountNum"]'
      );
      if (qtyEl) qty = num(qtyEl.textContent);
      if (!qty){
        const m = (col.textContent || '').match(/[x×X]\s*(\d+)/);
        if (m) qty = m[1];
      }
      if (!items.some(it => it.title === t)) items.push({ title: t, sku, qty });
    });
    // 实付款（订单级）：取带"实付款"标签的价格容器
    let amount = '';
    const priceReal = card.querySelector('[class*="priceReal"]');
    if (priceReal){
      const m = (priceReal.textContent || '').match(/[¥￥]\s*(\d+(?:\.\d{1,2})?)/);
      if (m) amount = m[1];
    }
    if (!amount){
      // 兜底：在 payment 区域里找含"实付款"文本的容器
      const payWrap = Array.from(card.querySelectorAll('[class*="payment"]'))
        .find(el => /实付款|实付/.test(el.textContent || ''));
      if (payWrap){
        const m = payWrap.textContent.match(/[¥￥]\s*(\d+(?:\.\d{1,2})?)/);
        if (m) amount = m[1];
      }
    }
    out.push({ order_no: orderNo, order_time: orderTime, status, amount, items, detail_url: detailUrl });
  }
  return out;
}
"""

# 订单详情页：列表页不展示规格型号，这里补抓 SKU 与数量。
# 实测详情页为 React/CSS-Modules 结构，关键 class（带哈希后缀）如下，已用真实落盘 HTML 验证：
#   商品行容器 : div.content--hmlJy9tW
#   商品标题   : a.title--pLEC2yiw
#   规格型号   : 行内第一个 .infoContent--bykGfoHq（值为“绿色;12GB+512GB;官方标配”这类，
#               其余 .infoContent 是服务标签行(退货宝/假一赔…)与店铺行(由…提供)，需剔除）
#   购买数量   : div.quantity--YK5QLtR2（文本形如“x1”）
# 注意：本选择器只命中订单自身商品行，不会误抓“猜你喜欢”推荐区（推荐区用的是另一套 class）。
DETAIL_EXTRACT_JS = r"""
() => {
  function txt(el){ return el ? (el.textContent || '').replace(/\s+/g,' ').trim() : ''; }
  // 服务标签/店铺行关键词（这些 infoContent 不是规格，需排除）
  const NON_SKU = /退货宝|假一赔|7天无理由|极速退款|质保|运费险|由.*(提供|店)|赠|服务|保障|保险/;
  const items = [];
  // 只取订单商品行容器（精确 class，避免抓到推荐区）
  const rows = document.querySelectorAll('div.content--hmlJy9tW');
  for (const row of rows){
    const titleEl = row.querySelector('a.title--pLEC2yiw');
    const title = txt(titleEl);
    if (!title) continue;
    // 规格型号：行内所有 .infoContent--bykGfoHq 中，取第一个“非服务标签/非店铺”的行
    let sku = '';
    const ics = row.querySelectorAll('.infoContent--bykGfoHq');
    for (const ic of ics){
      const t = txt(ic);
      if (t && !NON_SKU.test(t)){ sku = t; break; }
    }
    // 数量：div.quantity--YK5QLtR2，文本形如 “x1” / “x2”
    let qty = '';
    const qEl = row.querySelector('.quantity--YK5QLtR2');
    if (qEl){
      const m = (qEl.textContent || '').match(/x?\s*(\d+)/i);
      if (m) qty = m[1];
    }
    items.push({ title, sku, qty });
  }
  return items;
}
"""

# 订单级「支付方式」提取（如 支付宝支付 / 找人代付 / 花呗 等）。
# 该字段不在列表页，仅在订单详情页的「订单信息」区；与 SKU 一致：抽不到则留空，不报错、不丢单。
# 关键坑：详情页【页脚】有一组「付款方式」支付宝帮助中心链接（快捷支付/余额宝/蚂蚁花呗），
#         它不是本单的支付方式，且整页 bodyText 正则会先命中它，导致所有订单误写为“快捷支付”。
#         因此必须按订单信息区的【结构化 DOM】定位：
#           标签 = div[class*="detailInfoTitle--"] 文本为「支付方式」(或「付款方式」)
#           值   = 其所在的 detailInfoContent-- 容器内，最近的 detailInfoItemRightPrint-- 元素(多为 <a target=_blank>)
#         页脚的「付款方式」<strong> 不在 detailInfoTitle-- 结构内，故不会被命中。
DETAIL_PAYMENT_JS = r"""
() => {
  const titles = document.querySelectorAll('[class*="detailInfoTitle--"]');
  for (const t of titles){
    const label = (t.textContent || '').replace(/\s+/g, '').trim();
    if (label === '支付方式' || label === '付款方式'){
      // 向上找到订单信息行容器（detailInfoContent--），取同容器内的值元素
      let container = t.closest('[class*="detailInfoContent--"]') || t.parentElement;
      if (!container) continue;
      const valEl = container.querySelector('[class*="detailInfoItemRightPrint--"], a[target="_blank"]');
      if (valEl){
        let v = (valEl.textContent || '').replace(/\s+/g, '').trim();
        // 排除帮助说明 / 支付宝交易号 等非支付方式文本
        if (v && !/(交易号|流水号|单号|编号|订单号|作为判断依据|争议|详情)/.test(v)) return v;
      }
    }
  }
  return '';
}
"""


def build_detail_urls(du):
    """构造详情候选地址，优先级：① PC 详情页(主域) → ② PC 详情页(备用域 tmall↔taobao 互换)
    → ③ 交易快照 H5 页(兜底，其静态 HTML 不含 SKU，主要靠 JS 异步渲染，成功率低)。
    实测 PC 详情页（已加反自动化特征屏蔽后）可正常加载并含规格型号，故作为主数据源。"""
    if not du:
        return []
    if du.startswith("//"):
        du = "https:" + du
    m = re.search(r'bizOrderId[=:](\d+)', du)
    oid = m.group(1) if m else ""
    urls = []
    # PC 详情页：主域
    urls.append(du)
    # PC 详情页：备用域（tmall<->taobao 互换，两套 class 哈希一致，提取器通用）
    if "trade.tmall.com" in du:
        urls.append(du.replace("trade.tmall.com", "trade.taobao.com"))
    elif "trade.taobao.com" in du:
        urls.append(du.replace("trade.taobao.com", "trade.tmall.com"))
    # 交易快照 H5（兜底，仅当 PC 页均失败时尝试）
    if oid:
        urls.append(
            f"https://market.m.taobao.com/app/tp/snapshot-m/pages/entry/index.html?bizOrderId={oid}"
        )
    return urls


def fetch_detail_items(page, du):
    """打开详情页并抽商品规格/数量/支付方式。自动尝试备用域名；检测错误页。
    返回 (items, used_url, payment)。payment 为订单级字段，抽不到则为空串。"""
    for url in build_detail_urls(du):
        try:
            page.goto(url, wait_until="domcontentloaded", timeout=30000)
            # 等待商品行容器渲染（React 异步拉取）；超时也不报错，下面抽取为空会自然跳到下一候选
            try:
                page.wait_for_selector("div[class*='content--']", timeout=10000)
            except Exception:  # noqa
                pass
            page.wait_for_timeout(1500)
            err = page.evaluate(
                "() => document.body && /浏览器版本过低|页面出错了|Oops|亲，貌似遇到了/.test(document.body.innerText)"
            )
            if err:
                print(f"    [详情] 错误页，跳过: {url}")
                continue
            items = page.evaluate(DETAIL_EXTRACT_JS)
            payment = page.evaluate(DETAIL_PAYMENT_JS)
            if items:
                return items, url, payment
            if payment:
                # 商品行没解析到但支付方式有，也返回（支付方式是订单级，与商品无关）
                return [], url, payment
        except Exception as e:  # noqa
            print(f"    [详情] 打开失败 {url}: {e}")
            continue
    return [], None, ""


# ============================================================
# 2. 翻页抓取
# ============================================================
def wait_logged_in(page):
    """判断当前是否已登录（未登录则等待用户手动扫码）。"""
    # 简单判断：登录页通常含"扫码登录"或密码登录表单
    try:
        login_marker = page.locator("text=扫码登录").count() + \
                       page.locator("text=密码登录").count() + \
                       page.locator("#login").count()
        return login_marker == 0
    except Exception:
        return True


def scrape(page):
    orders = []
    page_num = 0
    max_pages = 100
    while page_num < max_pages:
        page_num += 1
        # 首屏多等一会，后续翻页少等；并滚动到底触发懒加载
        page.wait_for_timeout(3500 if page_num == 1 else 1500)
        try:
            page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
            page.wait_for_timeout(800)
        except Exception:  # noqa
            pass
        batch = page.evaluate(EXTRACT_JS)
        # 过滤掉空容器
        batch = [b for b in batch if b.get("order_no") or b.get("titles")]
        print(f"[抓取] 第 {page_num} 页，本页解析到 {len(batch)} 笔订单")
        orders.extend(batch)
        if not batch:
            # 本页没有订单，可能已到末尾或页面结构异常，停止
            break

        # 翻页：Ant Design 分页 + header 备用
        next_btn = page.locator('li.ant-pagination-next').first
        if next_btn.count() == 0:
            next_btn = page.locator('[class*="headerPageRight"]').first
        if next_btn.count() == 0:
            print("[抓取] 未找到下一页，结束翻页。")
            break
        # 判定是否已禁用
        disabled = next_btn.evaluate(
            "el => el.classList.contains('ant-pagination-disabled')"
            " || (el.getAttribute && el.getAttribute('aria-disabled') === 'true')"
            " || (el.className && /trade-button-disabled/.test(el.className))"
        )
        if disabled:
            print("[抓取] 已是最后一页。")
            break
        try:
            # ant-pagination 是 <li>，点内部 button 才触发；headerPageRight 是 div 自身可点
            if 'ant-pagination' in (next_btn.get_attribute('class') or ''):
                next_btn.locator('button').first.click()
            else:
                next_btn.click()
        except Exception as e:  # noqa
            print(f"[抓取] 点击下一页失败: {e}，结束。")
            break
    return orders


# ============================================================
# 3. 过滤：时间区间 + 剔除失败/关闭/取消
# ============================================================
def in_range(order_time, start_dt, end_dt):
    if not order_time:
        return False
    s = order_time.strip()
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d"):
        try:
            dt = datetime.strptime(s, fmt)
            return start_dt <= dt <= end_dt
        except ValueError:
            continue
    return False


def filter_orders(orders, start_dt, end_dt, include_closed):
    kept = []
    skipped_status = 0
    skipped_range = 0
    for o in orders:
        if not include_closed and o.get("status") in EXCLUDED_STATUSES:
            skipped_status += 1
            continue
        if not in_range(o.get("order_time", ""), start_dt, end_dt):
            skipped_range += 1
            continue
        kept.append(o)
    print(f"[过滤] 区间命中 {len(kept)} 笔；剔除状态 {skipped_status} 笔；区间外 {skipped_range} 笔。")
    return kept


def fetch_sku_for_orders(orders, page):
    """对每笔订单打开详情页（复用已登录主页面，自动尝试备用域名），补抓 规格型号/数量。
    详情页商品行为权威来源（标题完整、含规格/数量），成功则返回的商品直接替换列表页结果；
    详情页被拦截或无内容时保留列表页结果（不报错、不丢单）。"""
    total = len(orders)
    done = 0
    for idx, o in enumerate(orders, 1):
        du = o.get("detail_url", "")
        if not du:
            continue
        try:
            items, used, payment = fetch_detail_items(page, du)
            if items:
                # 详情页商品为权威来源：直接替换（避免与列表页标题不完全一致造成的重复行）
                o["items"] = items
                done += 1
            # 支付方式（订单级）：详情页抽到则写入；抽不到保持空（不影响商品行）
            if payment:
                o["payment"] = payment
            # 逐单打印进度，避免长流程“看起来像卡死”
            print(f"[SKU] 进度 {idx}/{total} 订单 {o.get('order_no')} "
                  f"→ 商品 {len(items)} 行，支付方式 {payment or '—'}")
            # 极小间隔，降低 89 单连发被风控的概率
            try:
                page.wait_for_timeout(400)
            except Exception:  # noqa
                pass
        except Exception as e:  # noqa
            print(f"[SKU] 订单 {o.get('order_no')} 详情抓取失败: {e}")
    print(f"[SKU] 已尝试 {total} 单，成功补抓 {done} 单的规格/数量。")


# ============================================================
# 4. 整理为行（每商品一行）+ 导出 Excel
# ============================================================
HEADERS = ["订单号", "商品名称", "规格型号", "数量", "金额", "下单时间", "订单状态", "支付方式", "收货信息"]
COL_WIDTHS = {"订单号": 22, "商品名称": 48, "规格型号": 30, "数量": 8, "金额": 14,
              "下单时间": 22, "订单状态": 16, "支付方式": 16, "收货信息": 40}


def to_rows(orders):
    rows = []
    for o in orders:
        items = o.get("items") or [{"title": "(未知商品)", "sku": "", "qty": ""}]
        amount = o.get("amount", "")
        for it in items:
            rows.append({
                "订单号": o.get("order_no", ""),
                "商品名称": it.get("title", ""),
                "规格型号": it.get("sku", ""),
                "数量": it.get("qty", ""),
                "金额": amount,
                "下单时间": o.get("order_time", ""),
                "订单状态": o.get("status", ""),
                "支付方式": o.get("payment", ""),
                "收货信息": "",  # 列表页通常不展示完整收货地址，详情页才有
            })
    return rows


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
            cell.alignment = Alignment(vertical="center", wrap_text=(h in ("商品名称", "收货信息")))
    for c, h in enumerate(HEADERS, 1):
        ws.column_dimensions[get_column_letter(c)].width = COL_WIDTHS.get(h, 16)
    ws.freeze_panes = "A2"
    wb.save(output_path)


# ============================================================
# 5. 演示数据（验证导出链路，不碰浏览器）
# ============================================================
def demo_rows_raw():
    return [
        {"order_no": "5127694237786012022", "order_time": "2026-07-03",
         "status": "交易成功", "amount": "7999.00",
         "items": [{"title": "Apple iPhone 16 Pro 256G 沙漠色", "sku": "颜色分类:沙漠色; 存储容量:256GB", "qty": "1"}]},
        {"order_no": "5127694237786012023", "order_time": "2026-07-19",
         "status": "交易成功", "amount": "1299.00",
         "items": [{"title": "小米空气净化器4 Pro", "sku": "套装:标准版", "qty": "2"}]},
        {"order_no": "5127694237786012024", "order_time": "2026-08-10",
         "status": "待收货", "amount": "1398.00",
         "items": [{"title": "罗技 MX Master 3S 无线鼠标", "sku": "颜色:石墨黑", "qty": "1"},
                   {"title": "罗技 鼠标垫", "sku": "", "qty": "1"}]},
        {"order_no": "5127694237786012025", "order_time": "2026-08-18",
         "status": "交易失败", "amount": "3990.00",
         "items": [{"title": "戴森 V12 无线吸尘器", "sku": "颜色:镍铜色", "qty": "1"}]},
        {"order_no": "5127694237786012026", "order_time": "2026-06-22",
         "status": "交易成功", "amount": "158.00",
         "items": [{"title": "网易云音乐黑胶VIP年卡", "sku": "", "qty": "1"}]},
        {"order_no": "5127694237786012027", "order_time": "2026-08-25",
         "status": "交易关闭", "amount": "200.00",
         "items": [{"title": "某商品（已取消）", "sku": "", "qty": "1"}]},
    ]


# ============================================================
# 6. 主流程
# ============================================================
def load_cookies(context):
    if os.path.exists(COOKIE_FILE):
        try:
            with open(COOKIE_FILE, "r", encoding="utf-8") as f:
                cookies = json.load(f)
            context.add_cookies(cookies)
            print("[登录] 已加载本地 Cookie，尝试免登录。")
            return True
        except Exception:
            return False
    return False


def save_cookies(context):
    try:
        cookies = context.cookies()
        with open(COOKIE_FILE, "w", encoding="utf-8") as f:
            json.dump(cookies, f, ensure_ascii=False)
        print("[登录] 已保存 Cookie，下次运行可免登录。")
    except Exception as e:  # noqa
        print(f"[登录] 保存 Cookie 失败: {e}")


def main():
    parser = argparse.ArgumentParser(description="淘宝已买订单导出 (浏览器自动化)")
    parser.add_argument("--start-date", default=DEFAULT_START, help="起始日期 2026-07-01")
    parser.add_argument("--end-date", default=DEFAULT_END, help="结束日期 2026-08-31")
    parser.add_argument("--output", default=os.path.join(OUTPUT_DIR, "taobao_orders_2026_7_8.xlsx"), help="导出 Excel 路径")
    parser.add_argument("--headless", action="store_true", help="无头模式（无法扫码登录，仅用于已保存 Cookie 的情况）")
    parser.add_argument("--edge", action="store_true", help="使用本机 Microsoft Edge 浏览器（需已安装，不再下载 Chromium）")
    parser.add_argument("--browser", default="chromium", choices=["chromium", "edge"], help="指定浏览器：chromium(默认) 或 edge")
    parser.add_argument("--include-closed", action="store_true", help="包含交易失败/关闭/取消订单")
    parser.add_argument("--debug", action="store_true", help="抓取时把页面 HTML 存为 taobao_debug.html 便于排查")
    parser.add_argument("--dump-dom", action="store_true",
                        help="登录后只 dump 首张订单卡片的真实 outerHTML 到 taobao_card.html 并退出（用于校准 数量/规格型号 选择器）")
    parser.add_argument("--dump-detail", action="store_true",
                        help="登录后打开首笔订单详情页，dump 到 taobao_detail.html 并试抽 数量/规格型号，用于校准详情页选择器")
    parser.add_argument("--fetch-sku", action="store_true",
                        help="列表抓完后逐单打开订单详情页补抓 规格型号/数量（列表页不展示，需详情页；无头被拦截则留空）")
    parser.add_argument("--demo", action="store_true", help="演示模式：不打开浏览器，用内置示例验证导出")
    args = parser.parse_args()

    if args.demo:
        print("[演示] 用内置示例验证导出（含区间过滤与剔除失败/关闭订单）...")
        raw = demo_rows_raw()
        start_dt = datetime.strptime(args.start_date, "%Y-%m-%d")
        end_dt = datetime.strptime(args.end_date, "%Y-%m-%d")
        end_dt = end_dt.replace(hour=23, minute=59, second=59)
        kept = filter_orders(raw, start_dt, end_dt, args.include_closed)
        rows = to_rows(kept)
        export_excel(rows, args.output)
        print(f"[完成] 已导出 {len(rows)} 条订单行到: {os.path.abspath(args.output)}")
        return

    start_dt = datetime.strptime(args.start_date, "%Y-%m-%d")
    end_dt = datetime.strptime(args.end_date, "%Y-%m-%d").replace(hour=23, minute=59, second=59)

    # 解析浏览器选择：--edge 等价于 --browser edge
    use_edge = args.edge or args.browser == "edge"
    channel = "msedge" if use_edge else None
    browser_label = "Microsoft Edge" if use_edge else "Chromium"
    print(f"[配置] 使用浏览器：{browser_label}")

    ensure_browser(channel=channel)
    with sync_playwright() as p:
        launch_kwargs = {"headless": args.headless}
        if channel:
            launch_kwargs["channel"] = channel
        # 额外屏蔽自动化特征，降低被淘宝风控/老版页面“版本过低”拦截的概率
        launch_kwargs["args"] = ["--disable-blink-features=AutomationControlled"]
        browser = p.chromium.launch(**launch_kwargs)
        context = browser.new_context(viewport={"width": 1366, "height": 900})
        context.add_init_script(
            "Object.defineProperty(navigator, 'webdriver', {get: () => undefined});"
        )
        page = context.new_page()

        # 加载 Cookie 后访问
        loaded = load_cookies(context)
        page.goto(BUYER_ORDER_URL, wait_until="domcontentloaded")
        page.wait_for_timeout(2000)

        if loaded and wait_logged_in(page):
            print("[登录] Cookie 有效，已登录。")
        else:
            print("=" * 50)
            print("请在浏览器窗口中【扫码登录】你的淘宝账号。")
            print("登录完成后，回到此处按 Enter 继续...")
            print("=" * 50)
            input()
            save_cookies(context)

        if args.debug:
            try:
                # 等页面真正渲染（React 异步拉取订单，给足时间）
                page.wait_for_timeout(8000)
                try:
                    page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
                    page.wait_for_timeout(2000)
                except Exception:  # noqa
                    pass
                with open(os.path.join(CACHE_DIR, "taobao_debug.html"), "w", encoding="utf-8") as f:
                    f.write(page.content())
                print("[调试] 已保存 taobao_debug.html")
                print("[调试] 页面标题:", page.title())
                print("[调试] 当前 URL:", page.url)
                print("[调试] iframe 数量:", len(page.frames))
                # 把【每一个】frame 的 HTML 与可见文本都 dump，便于定位订单 DOM
                for i, fr in enumerate(page.frames):
                    try:
                        html = fr.content()
                        with open(os.path.join(CACHE_DIR, f"taobao_debug_frame{i}.html"), "w", encoding="utf-8") as ff:
                            ff.write(html or "")
                        txt = fr.evaluate("() => document.body ? document.body.innerText : ''")
                        with open(os.path.join(CACHE_DIR, f"taobao_debug_frame{i}.txt"), "w", encoding="utf-8") as ft:
                            ft.write(txt or "")
                        print(f"[调试] 已保存 frame[{i}]：HTML={len(html or '')}字节，文本={len(txt or '')}字符")
                    except Exception as e:  # noqa
                        print(f"[调试] frame[{i}] 读取失败: {e}")
                try:
                    page.screenshot(path=os.path.join(CACHE_DIR, "taobao_debug.png"), full_page=True)
                    print("[调试] 已保存 taobao_debug.png（整页截图）")
                except Exception as e:  # noqa
                    print(f"[调试] 截图失败: {e}")
            except Exception as e:  # noqa
                print(f"[调试] 保存失败: {e}")

        if args.dump_dom:
            try:
                page.wait_for_timeout(4000)
                try:
                    page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
                    page.wait_for_timeout(1500)
                except Exception:  # noqa
                    pass
                html = page.evaluate(
                    "() => { const c = document.querySelector('[id^=\"shopOrderContainer_\"]'); "
                    "return c ? c.outerHTML : 'NO_CARD_FOUND'; }"
                )
                with open(os.path.join(CACHE_DIR, "taobao_card.html"), "w", encoding="utf-8") as f:
                    f.write(html or "")
                print(f"[dump-dom] 首张订单卡片 HTML 已保存 taobao_card.html（{len(html or '')} 字节）")
                # 同时用当前选择器试抽一次，看 数量/规格型号 能否命中
                probe = page.evaluate(EXTRACT_JS)
                n_qty = sum(1 for o in probe for it in o.get("items", [])
                            if str(it.get("qty", "")).strip())
                n_sku = sum(1 for o in probe for it in o.get("items", [])
                            if str(it.get("sku", "")).strip())
                tot_items = sum(len(o.get("items", [])) for o in probe)
                print(f"[dump-dom] 本页 {len(probe)} 笔 / {tot_items} 商品行；"
                      f"数量非空 {n_qty}，规格非空 {n_sku}")
                for o in probe[:5]:
                    it = (o.get("items") or [{}])[0]
                    print(f"    {o.get('order_no')}: qty={it.get('qty')!r} sku={it.get('sku')!r}")
            except Exception as e:  # noqa
                print(f"[dump-dom] 失败: {e}")
            browser.close()
            return

        if args.dump_detail:
            try:
                page.wait_for_timeout(4000)
                try:
                    page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
                    page.wait_for_timeout(1200)
                except Exception:  # noqa
                    pass
                du = page.evaluate(
                    "() => { const a = document.querySelector('a[class*=\"shopInfoOrderDetail\"], a[href*=\"orderDetail\"]'); "
                    "return a ? a.getAttribute('href') : ''; }"
                )
                diag = page.evaluate(
                    "() => { const els = document.querySelectorAll('[class*=\"shopInfoOrderDetail\"]'); "
                    "return { cnt: els.length, first: els[0] ? els[0].outerHTML.slice(0,200) : 'NONE' }; }"
                )
                print(f"[dump-detail] 诊断: {json.dumps(diag, ensure_ascii=False)}")
                print(f"[dump-detail] 首笔订单详情链接: {du}")
                if du:
                    for i, url in enumerate(build_detail_urls(du)):
                        tag = f"src{i}"
                        try:
                            page.goto(url, wait_until="domcontentloaded", timeout=30000)
                            page.wait_for_timeout(6000)
                            html = page.content()
                            fn = os.path.join(CACHE_DIR, f"taobao_detail_{tag}.html")
                            with open(fn, "w", encoding="utf-8") as f:
                                f.write(html or "")
                            err = page.evaluate(
                                "() => document.body && /浏览器版本过低|页面出错了|Oops|亲，貌似遇到了/.test(document.body.innerText)"
                            )
                            items = page.evaluate(DETAIL_EXTRACT_JS)
                            payment = page.evaluate(DETAIL_PAYMENT_JS)
                            print(f"[dump-detail] {tag} {url}")
                            print(f"           错误页={err} 长度={len(html or '')} items={json.dumps(items, ensure_ascii=False)}")
                            print(f"           支付方式={payment!r}")
                            print(f"           已存 {fn}")
                        except Exception as e:  # noqa
                            print(f"[dump-detail] {tag} {url} 失败: {e}")
                else:
                    print("[dump-detail] 未找到详情链接。")
            except Exception as e:  # noqa
                print(f"[dump-detail] 失败: {e}")
            browser.close()
            return

        raw_orders = scrape(page)
        kept = filter_orders(raw_orders, start_dt, end_dt, args.include_closed)
        # 检查点：先落盘已抓到的列表数据，fetch-sku 阶段被中断也不丢基础成果
        export_excel(to_rows(kept), args.output)
        print(f"[检查点] 已先保存列表数据 {len(kept)} 单到: {os.path.abspath(args.output)}")
        if args.fetch_sku:
            fetch_sku_for_orders(kept, page)
        browser.close()

    rows = to_rows(kept)
    export_excel(rows, args.output)
    print(f"[完成] 共抓取 {len(raw_orders)} 笔，导出 {len(rows)} 条订单行到: {os.path.abspath(args.output)}")


if __name__ == "__main__":
    main()
