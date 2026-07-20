# TikTok Shop Profit-Basis Calculation Rules

## Output Grain

- Produce one cross-shop row per consolidated product across every shop present in order management.
- Produce one additional row per product and shop combination.
- If one platform order ID has multiple distinct order-management product names, treat them as separate products and retain each product row.
- Match `SKU ID` / `Sku Id` from channel and Onhold data to `ASIN/商品Id` in order management.
- Use the order-management `品名` as the raw product name.
- When an order-management row has no `ASIN/商品Id`, locate its product mapping by exact raw `品名`.
- Automatically consolidate two or more distinct product names when removing common Chinese or English color terms leaves the same name. A lone color-bearing name is not renamed automatically.
- Apply exact overrides in `product-aliases.json` before automatic color consolidation. Do not fuzzy-match non-color differences unless separately confirmed.

## Date Scope

- Treat order management as the only source for inclusion date and shop. The final reporting scope is determined exclusively from its date/time fields.
- Include every shop present in order management. Ignore channel rows whose shop and platform order ID are not present in that order-management scope.
- Interpret order-management `订购时间` as `Asia/Shanghai` (Beijing time), then convert to `America/New_York` with daylight-saving rules for the report date.
- Onhold-unsettled timestamps are `UTC-4`; `creator_order` and `affiliate_orders` timestamps are `UTC-7`. These source timestamps are reconciliation metadata only and must never include or exclude an order from the report.
- Require all order-management rows in one run to resolve to one Eastern date.

## Total Orders and Sales

- Count orders by the order-management `数量` field after excluding every special order.
- Calculate sales per order-management row as `单价 + 商品客付税费`.
- Do not multiply sales by `数量`.
- Exclude every special order from both total orders and sales.

## Special Orders

- Cancel: tag contains `取消订单`; its status must be `不发货`.
- A cancel order and its corresponding channel row may be absent from Onhold; exclude both from Onhold completeness checks.
- Sample: tag contains `样品订单`.
- Reship: tag contains `补发`.
- Review: tag contains `测评订单`.
- Gift: status is neither `未付款` nor `不发货`, and the total Onhold repayment for that shop and platform order is zero.
- Count each matching special category by order-management `数量`.
- Exclude special orders from channel counts, commission averages, repayment averages, and natural orders.
- If multiple special tags occur, keep every matching category count but exclude the row only once.

## Repayment

- Lookup Onhold by shop, platform order ID, and SKU ID.
- Sum multiple Onhold rows for the same lookup key.
- Use each shop's available Onhold repayment field. Current confirmed mapping: SHOP1, SHOP2, and SHOP4 use `Total Revenue`; SHOP3 and SHOP5 use `Net sales`.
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

- Every non-cancel order-management order matches an Onhold order.
- Every non-cancel included channel row matches Onhold by order and SKU.
- Every cancel order has status `不发货`.
- Every included channel SKU maps to a product.
- Every content type is recognized.
- Product summary ties to order detail.
- Product-by-shop summary ties to product summary.
- Sales ties across both views and detail.
- The selected repayment method is valid.
- No formula errors exist.
