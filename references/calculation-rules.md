# TikTok Shop Profit-Basis Calculation Rules

## Output Grain

- Produce one cross-shop row per consolidated product across SHOP1, SHOP3, and SHOP4.
- Produce one additional row per product and shop combination.
- Match `SKU ID` / `Sku Id` from channel and Onhold data to `ASIN/商品Id` in order management.
- Use the order-management `品名` as the raw product name.
- Consolidate only exact aliases confirmed in `product-aliases.json`.

## Date Scope

- Treat order management as the only source for inclusion date and shop. The final reporting scope is determined exclusively from its date/time fields.
- Interpret order-management `订购时间` as `Asia/Shanghai` (Beijing time), then convert to `America/New_York` with daylight-saving rules for the report date.
- Onhold-unsettled timestamps are `UTC-4`; `creator_order` and `affiliate_orders` timestamps are `UTC-7`. These source timestamps are reconciliation metadata only and must never include or exclude an order from the report.
- Require all order-management rows in one run to resolve to one Eastern date.

## Total Orders and Sales

- Count orders by the order-management `数量` field after excluding every special order.
- Calculate sales per order-management row as `单价 + 商品客付税费`.
- Do not multiply sales by `数量`.
- Exclude every special order from both total orders and sales.

## Special Orders

- Cancel: tag contains `取消订单`.
- Sample: tag contains `样品订单`.
- Reship: tag contains `补发`.
- Review: tag contains `测评订单`.
- Gift: status is `仓库已出库` and the total Onhold repayment for that shop and platform order is zero.
- Count each matching special category by order-management `数量`.
- Exclude special orders from channel counts, commission averages, repayment averages, and natural orders.
- If multiple special tags occur, keep every matching category count but exclude the row only once.

## Repayment

- Lookup Onhold by shop, platform order ID, and SKU ID.
- Sum multiple Onhold rows for the same lookup key.
- SHOP1 and SHOP4 repayment field: `Total Revenue`.
- SHOP3 repayment field: `Net sales`.
- Use Onhold only for repayment lookup; do not use its date to determine inclusion.

## Channel Classification

- Merge `creator_order` and `affiliate_orders` rows without double-counting identical source keys.
- When both `Standard commission rate` and `Shop Ads commission rate` are zero or blank, classify as `店铺账号`.
- When either rate is nonzero, classify as `达人`.
- `Livestream` is `直播`.
- `Video`, `Showcase`, and `External Traffic Program` are `非直播`.
- Count channel orders by channel-report `Quantity`.
- Stop on an unknown content type instead of treating it as natural traffic.

## Commission Average

- Include only effective creator rows after special-order exclusion.
- Treat both commission-rate columns as the same rate population.
- Include each nonzero cell once; do not weight rates by Quantity.
- Calculate `nonzero rate sum / nonzero rate cell count`.

## Repayment Averages

- Default: `repayment sum / Quantity sum`.
- Alternative: `repayment sum / distinct platform-order count` within the same product, shop, channel, and live/non-live group.
- Also calculate each product's combined non-live channel average repayment by combining creator and shop-account non-live rows. Its alternative denominator is the distinct platform-order count across both non-live channel types, so an order is counted once even if both channel types appear.
- Retain both options and expose the selector in `参数与说明!B4`; the selector updates the four channel-specific averages and the combined non-live average.

## Natural Orders

- Calculate natural Quantity as effective total-order Quantity minus effective creator and shop-account channel Quantity.
- Require the result to be nonnegative for every product row.

## Required Checks

- Every order-management order matches an Onhold order.
- Every channel row matches Onhold by order and SKU.
- Every channel SKU maps to a product.
- Every content type is recognized.
- Product summary ties to order detail.
- Product-by-shop summary ties to product summary.
- Sales ties across both views and detail.
- The selected repayment method is valid.
- No formula errors exist.
