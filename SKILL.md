---
name: calculate-profit-report
description: Generate an auditable TikTok Shop profit-basis workbook from one Chinese order-management export plus each included shop's Onhold, creator_order, and affiliate_orders Excel files. Use for daily or historical profit-table calculations, product and product-by-shop summaries, creator/shop-account/live/non-live attribution, commission-rate averages, repayment averages, special-order exclusions, natural-order counts, or changes to the retained repayment-average method.
---

# Calculate Profit Report

Create one formula-driven `.xlsx` with cross-shop product totals, product-by-shop detail, editable parameters, product mappings, normalized source detail, checks, and source logs.

## Required Rules

Read [references/calculation-rules.md](references/calculation-rules.md) completely before processing files. Treat it as the business source of truth. Do not infer a new business rule when a source schema or label differs; report the mismatch and request confirmation.

Also load and follow the available `Spreadsheets` skill because the deliverable is an authored Excel workbook.

## Inputs

Require:

- Exactly one filename containing `订单管理` from the shipping system.
- Exactly one Onhold workbook per shop present in order management, with `Related order ID`, `SKU ID`, `Quantity`, and either `Total Revenue` or `Net sales`.
- Zero or more `creator_order` / `affiliate_orders` workbooks. Absence is allowed only when that report legitimately has no rows.

When a source filename has no `SHOP` number, pass an explicit `--shop-file SHOP=PATH` assignment. The mapped path must also appear in the positional input list.

Pass every workbook explicitly to the extractor. Never reuse a path from a prior run or select the first order-management workbook from a directory containing multiple dates.

## Workflow

1. Call `load_workspace_dependencies` and use only its Node.js, Python, and `node_modules` paths.
2. Create a disposable working directory outside the skill folder.
3. Run the extractor with bundled Python:

```bash
<python> <skill>/scripts/extract_profit_data.py \
  --output <work>/normalized_profit_data.json \
  [--shop-file SHOP2=<onhold.xlsx> ...] \
  <order-management.xlsx> <onhold-and-channel-files...>
```

4. Review the extractor diagnostics. Stop before authoring when any of these are nonzero or nonempty:

- `missing_order_onhold`
- `missing_channel_onhold`
- `missing_channel_product`
- `duplicate_channel_keys`
- `unknown_content_types`
- `invalid_cancel_status`
- `missing_onhold_shops`
- `duplicate_onhold_shops`

Also require exactly one value in `report_dates`.

The two missing-Onhold diagnostics exclude only orders explicitly tagged `取消订单` and their corresponding channel rows. Other special-order types do not receive this exception.

5. Copy `scripts/build_profit_report.mjs` into the working directory, then create a sibling `node_modules` symlink to the loader-provided dependency directory. Node resolves the package relative to the script file, so do not execute the project copy in place.
6. Run the copied builder with bundled Node.js:

```bash
<node> <work>/build_profit_report.mjs \
  <work>/normalized_profit_data.json \
  <output>/利润基础数据表_<美东日期>.xlsx \
  <work>/previews
```

7. Inspect `qa_inspection.json`. Require:

- `MODEL STATUS` is `PASS`.
- Formula error scan has zero matches.
- Default `按Quantity平均` values match the independent normalized totals.
- Temporary `按平台订单号平均` switch also matches, and the workbook is restored to `按Quantity平均`.

8. View every generated preview. Fix clipped headers, overlapping text, blank sheets, or unreadable key outputs. Long identifiers may render in scientific notation in the preview engine; verify their inspected cell values remain exact text.
9. Test the final workbook as a valid ZIP/XLSX archive and deliver only the final `.xlsx` unless the user requests scripts or diagnostics.

## Retained Average Methods

Keep both methods in `参数与说明!B4`:

- `按Quantity平均`: repayment sum / Quantity sum. This is the default.
- `按平台订单号平均`: repayment sum / distinct platform-order count.

Changing the selector must update all five repayment-average metrics, including the combined non-live channel metric, without changing any other business rule.

## Product Consolidation

Automatically consolidate two or more distinct raw product names when removing common Chinese or English color terms leaves the same product name. Do not rename a color-bearing product that appears without another matching color/name variant.

Use [references/product-aliases.json](references/product-aliases.json) as the higher-priority exact override for a required canonical display name or an explicit exception. Do not fuzzy-match differences other than color unless the user provides a separate rule.

## Output Contract

Keep these worksheets:

- `按产品汇总`
- `产品店铺汇总`
- `参数与说明`
- `产品映射`
- `订单明细`
- `渠道明细`
- `Checks`
- `Sources`

Keep calculations formula-driven and source ranges bounded. Preserve exact order IDs and SKU IDs as text.
