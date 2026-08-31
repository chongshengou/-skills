# 淘宝个人订单抓取 Skill（taobao-order-scraper）

> 用 Edge 无头浏览器，从淘宝「已买到的宝贝」抓取**本人**购买订单，自动进入订单详情页补全规格型号（SKU），导出 5 列 Excel（购买时间 / 金额 / 商品名称 / 规格型号 / 数量）与入库表。

## 适用场景
- 你是个人买家，想把自己在淘宝 / 天猫买的东西导出来，做库存管理、报销、实验室物料登记等。
- 只导**个人订单**，不碰任何他人数据、不做任何店铺 / 卖家操作。

## 红线（务必遵守）
- 仅用于抓取**本人账号**的订单。不要用于爬取他人、商家或平台商业数据。
- 不走淘宝开放平台 TOP API（个人买家无订单接口权限），纯浏览器自动化。
- Cookie 是登录态凭证，**绝不**提交进 git、上传或分享。

## 环境要求
- Windows（脚本默认用 Edge channel；其他系统可改 Chromium）。
- Python 3.11+，安装依赖：`pip install playwright openpyxl`，并 `playwright install edge`。
- 本机已安装 Microsoft Edge。

## 快速开始
1. 准备 Cookie：用 Edge 手动登录淘宝「已买到的宝贝」，把登录态导出为 `taobao_cookies.json`（字段形如 `[{name, value, domain, path, ...}]`）。
2. 抓列表 + 补 SKU + 写中间文件 + 生成入库表：
   ```bash
   python taobao_inbound.py --edge --headless --fetch-sku
   ```
3. 导出 5 列清洗文件（读取 `_raw_orders.xlsx`）：
   ```bash
   python export_orders_clean.py
   ```
   产出 `淘宝订单_YYYY-MM_MM.xlsx` + `.csv`（UTF-8 BOM）与 `淘宝入库表.xlsx`。

## 字段口径（重要）
- **购买时间**：`YYYY-MM-DD`（列表页只到日，无时分秒）。
- **金额**：实付净额，含运费、扣优惠、不含退款单；纯数字两位小数、无符号无千分位。
- **商品名称**：完整不截断。
- **规格型号**：详情页 `content--hmlJy9tW` 行内第一个 `infoContent--bykGfoHq`（剔除「退货宝 / 由…提供」等服务标签）；多个属性值用空格分隔；无规格留空。
- **数量**：整数；一单多商品每行一个并重复购买时间。

## 关键实现细节 / 踩坑记录
- 列表页是 React + CSS Modules，class 带哈希后缀，用 `[class*="..."]` 部分匹配：订单容器 `shopOrderContainer_` + 19 位订单号；翻页用 Ant Design `li.ant-pagination-next`。
- 详情页旧版 TBPC 会被「浏览器版本过低」拦截：启动参数加 `--disable-blink-features=AutomationControlled` 并屏蔽 `navigator.webdriver`，无头也能正常加载。
- 交易快照 H5（`market.m.taobao.com/app/tp/snapshot-m`）是 SPA，静态页里没有 SKU，已降级为兜底；**PC 详情页（tmall / taobao）才是稳定来源**，且两套 class 哈希一致。
- 推荐区「猜你喜欢」会混进提取结果，必须用 `div.content--hmlJy9tW` 精确限定本单商品行。

## 文件结构
```
SKILL.md                        # skill 定义（触发场景 / 红线 / 选择器 / 字段口径）
scripts/taobao_orders_browser.py  # 主抓取：列表 + 详情页补 SKU/支付方式
scripts/taobao_inbound.py         # 入库标准链路（翻页 → 补 SKU → 写 _raw_orders.xlsx + 入库表）
scripts/export_orders_clean.py    # 5 列清洗导出
scripts/taobao_orders_export.py   # TOP API 变体（备用）
README.md
LICENSE
.gitignore
```

## 免责声明
仅供个人订单备份 / 登记使用。请遵守淘宝用户协议，勿高频请求、勿商用、勿用于任何违反法律法规的场景。
