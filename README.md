# TikTok Shop 利润基础数据表 Skill

一个面向 Codex 的可复用 Skill，用于将订单管理、Onhold-unsettled、creator_order 和 affiliate_orders Excel 文件整理为可审计、公式驱动的 TikTok Shop 利润基础数据表。

## 核心能力

- 同时生成订单管理中全部店铺的跨店铺按产品汇总和“产品 + 店铺”汇总。
- 订单管理缺少 `ASIN/商品Id` 时，按原始 `品名` 精确定位映射；两个或以上品名仅颜色不同时自动归并。
- 同一平台订单号出现多个不同品名时，按多个产品分别统计，不按订单号合并产品。
- 以订单管理的北京时间为订单范围基准，转换为 `America/New_York` 美东日期并自动处理夏令时。
- 将 Onhold-unsettled 的 `UTC-4` 时间及渠道表的 `UTC-7` 时间仅用于来源核对，不用于筛选最终订单。
- 识别并排除取消、样品、补发、测评和赠品等特殊订单；赠品状态只排除“未付款”和“不发货”。
- 区分达人、店铺账号、直播、非直播和自然单。
- 统计订单数、销售额、回款、达人平均佣金率及各渠道平均回款。
- 统计每个产品的非直播渠道总订单平均回款，合并达人非直播与店铺账号非直播数据。
- 保留两种可切换的平均回款算法：按 `Quantity` 平均，或按去重平台订单号平均。
- 输出产品映射、订单明细、渠道明细、检查结果和源文件日志，便于追溯。

## 输入文件

每次运行必须显式提供本次报表使用的全部源文件：

- 恰好一份文件名包含“订单管理”的发货系统导出表。
- 每个纳入统计店铺的一份 Onhold-unsettled 工作簿。
- 零份或多份 `creator_order` / `affiliate_orders` 工作簿；只有报表确实无数据时才允许缺失。

统计范围动态采用订单管理中出现的全部店铺，每个店铺必须提供一份 Onhold。当前确认的回款字段规则：SHOP1、SHOP2、SHOP4 使用 `Total Revenue`，SHOP3、SHOP5 使用 `Net sales`。

## 安装

克隆仓库并将 Skill 文件复制到 Codex 的个人 Skill 目录：

```bash
git clone https://github.com/Axiu0823/calculate-profit-report-skill.git
mkdir -p ~/.codex/skills/calculate-profit-report
cp -R calculate-profit-report-skill/SKILL.md \
  calculate-profit-report-skill/agents \
  calculate-profit-report-skill/references \
  calculate-profit-report-skill/scripts \
  ~/.codex/skills/calculate-profit-report/
```

重新启动 Codex 或刷新 Skill 后即可使用。

## 使用

在 Codex 请求中明确指定 Skill，并提供本次计算的全部 Excel 文件：

```text
使用 $calculate-profit-report 处理这批订单管理、Onhold、creator_order 和 affiliate_orders 文件，生成利润基础数据表。
```

Skill 不会复用上一次运行的源文件路径。若源表字段、渠道类型或业务标签与已确认规则不一致，会停止生成并要求确认，不会自行推测或放宽检查。

## 输出内容

最终 `.xlsx` 保留以下工作表：

- `按产品汇总`
- `产品店铺汇总`
- `参数与说明`
- `产品映射`
- `订单明细`
- `渠道明细`
- `Checks`
- `Sources`

`参数与说明!B4` 可切换平均回款算法。切换后，达人非直播、达人直播、店铺账号非直播、店铺账号直播和非直播渠道总订单平均回款会同步更新，其他业务规则保持不变。

## 必须通过的检查

- 非取消订单的订单管理记录均能匹配 Onhold 订单；明确标记的取消订单允许不存在 Onhold。
- 非取消渠道记录均能按订单号和 SKU 匹配 Onhold；取消订单对应渠道记录从该检查中排除。
- 标签为取消订单的记录状态必须为“不发货”。
- 渠道 SKU 均能映射到订单管理产品。
- 所有 `Content Type` 均已识别。
- 一次运行仅对应一个美东报表日期。
- 产品汇总、产品店铺汇总和明细数据相互对账。
- 两种平均回款算法均与独立归一化结果一致。
- 工作簿不存在公式错误。

任何必需检查失败时，Skill 会在生成最终报表前停止。

## 仓库结构

```text
calculate-profit-report-skill/
├── README.md
├── SKILL.md
├── agents/
│   └── openai.yaml
├── references/
│   ├── calculation-rules.md
│   └── product-aliases.json
└── scripts/
    ├── extract_profit_data.py
    └── build_profit_report.mjs
```

完整业务口径以 [`references/calculation-rules.md`](references/calculation-rules.md) 为准。产品名称默认按常见中英文颜色词自动归并；[`references/product-aliases.json`](references/product-aliases.json) 中的精确映射优先，用于指定最终名称或记录例外。
