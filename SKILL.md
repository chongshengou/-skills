---
name: 淘宝个人订单抓取
id: taobao-order-scraper
version: 1.1.0
description: 当用户要从淘宝「已买到的宝贝」抓取本人购买的订单并导出 Excel（含规格型号 SKU 补全、5 列清洗交付、入库表）时使用。基于 Playwright + Edge 无头浏览器自动化，绕开个人买家无 TOP API 订单权限的限制。
agent_created: true
platforms: ["web","desktop"]
category: 电商数据
slug: taobao-order-scraper
displayName: 淘宝个人订单抓取
summary: 用 Edge 无头浏览器从「已买到的宝贝」抓个人订单，详情页补 SKU，导出 5 列 Excel 与入库表。
license: MIT
---

# 淘宝个人订单抓取

## 一、适用场景
- 导出**个人购买**的淘宝/天猫订单到 Excel（非卖家，没有 `taobao.trades.sold.get` 等订单 API 权限）。
- 需要：规格型号(SKU)、数量、实付金额、购买时间，且一单多商品每行一条。
- 生成仓库/实验室物料登记用的入库表。

## 二、能力边界（红线）
- 仅抓取**本人已登录账号**的「已买到的宝贝」，不碰他人数据。
- 个人买家无订单类 TOP API 权限 → 走**浏览器自动化**而非 TOP API（TOP API 仅卖家可用，见 `淘宝店铺运营助手` skill）。
- `taobao_cookies.json` 含登录态：本地保存、**绝不回传、绝不入库**（已写进 .gitignore）。

## 三、前置条件
1. Python 3.11+；`pip install playwright openpyxl`；首次 `playwright install chromium`（用 `--edge` 则不必）。
2. 本机安装 Microsoft Edge（推荐 `--edge`）；或保留 Playwright Chromium。
3. `taobao_cookies.json`：先用 Edge 手动登录 `buyertrade.taobao.com`（已买到的宝贝），导出 Cookie 存为工作区根 `taobao_cookies.json`，脚本自动加载免登录；无 Cookie 时脚本会尝试交互登录。

## 四、标准工作流
```bash
# 1) 全量抓取：翻页拉列表 → 逐单打开详情页补 SKU/数量/支付方式 → 写 _raw_orders.xlsx + 淘宝入库表.xlsx
python taobao_inbound.py --edge --headless --fetch-sku

# 2) 清洗导出 5 列交付（读 _raw_orders.xlsx → 淘宝订单_YYYY-MM_DD.xlsx + .csv(UTF-8 BOM)）
python export_orders_clean.py
```
- 所有产物统一写入 **`output/` 子目录**（脚本按自身位置自动定位，无需手动建目录）：`_raw_orders.xlsx`、`淘宝入库表.xlsx`、`淘宝订单_YYYY-MM_DD.xlsx/.csv`、`output/cache/`（调试转储）。工作区根目录保持整洁。
- 仅重抓列表（不补 SKU）：`python taobao_orders_browser.py --edge --headless`
- 诊断详情页结构：`python taobao_orders_browser.py --edge --headless --dump-detail`（存 src0/src1/src2 三份 HTML 供分析）

## 五、核心实现要点（踩坑记录，复用价值最高）
- **列表页 DOM**：React + CSS Modules，class 带哈希后缀 → 一律用 `[class*="..."]` 部分匹配。
  - 订单容器 `div[id^="shopOrderContainer_"]`（id 末段 = 19 位订单号）
  - 商品标题 `div[class*="orderDetailCol"] a[class*="titleText"]`
  - 实付款 `div[class*="priceReal"]`；下单时间 `div[class*="shopInfoOrderTime"]`（**仅日期，无时分秒**）
  - 翻页 `li.ant-pagination-next`（点内部 button；禁用态含 `ant-pagination-disabled`）
- **SKU 在详情页（不在列表页）**：必须进 `trade.tmall.com/detail/orderDetail.htm?bizOrderId=...`（或 `trade.taobao.com` 同构，class 哈希一致）。
  - 商品行 `div.content--hmlJy9tW`；标题 `a.title--pLEC2yiw`
  - 规格：**第一个** `.infoContent--bykGfoHq`（其余是退货宝/由…提供 等服务行，需正则剔除非规格文本）
  - 数量 `div.quantity--YK5QLtR2`（文本形如 `x1`）
  - 推荐区「猜你喜欢」是另一套 class，**不会**混入（旧版用 `section/tr/li`+`a[href*="item.taobao"]` 会误抓 ~60 条推荐商品，已弃用）
- **反爬必加**：启动参数 `--disable-blink-features=AutomationControlled` + 屏蔽 `navigator.webdriver`，否则 PC 详情页落到「浏览器版本过低 / Oops 页面出错」错误页，订单数据根本回不来。
- **交易快照 H5**（`market.m.taobao.com/app/tp/snapshot-m/...`）是 SPA，静态 HTML 无 SKU → 仅作降级兜底，不要当主源。
- 逐单抓取建议 1~2s 间隔降低风控；89 单约 5 分钟。

## 六、输出字段口径（用户硬性要求）
- 5 列：`购买时间(YYYY-MM-DD) | 金额(纯数字2位、无符号无千分位=实付净额，含运费、扣优惠) | 商品名称(完整不截断) | 规格型号(各属性值空格分隔，缺失留空不填"无"/"-") | 数量(整数)`
- 一单多商品每行一个，重复购买时间。
- 入库表 8 列，入库状态列留空待实际入库后补全。
- 规格归一：分隔符 `;；,，、` → 空格；剔除首尾及中间的装饰符 `⭐★☆◆●▶◀✔✓◾▪`。

## 七、数据校验清单（每次重抓后做）
- 区间命中订单数 / 剔除失败关闭 / 区间外笔数。
- SKU 成功补抓单数；规格填充行数；金额合计。
- 重抓前后逐行(订单号+商品名)对比应为 0 差异（数据稳定印证抓取可靠）。

## 八、文件清单（随 skill 附带于 scripts/）
- `taobao_orders_browser.py`：主抓取脚本（列表 + 详情页 SKU）
- `taobao_inbound.py`：入库标准链路封装
- `export_orders_clean.py`：5 列清洗导出
- `taobao_orders_export.py`：TOP API 变体（备用；个人买家通常无订单接口权限，默认走浏览器自动化）
- 中间文件 `_raw_orders.xlsx`（订单号/商品名称/规格型号/数量/金额/下单时间/订单状态/收货信息/支付方式）是权威数据源，清洗与入库都读它。
