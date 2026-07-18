#!/usr/bin/env python3
import argparse
import json
import re
from collections import defaultdict
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

from openpyxl import load_workbook


def clean(value):
    return "" if value is None else str(value).strip()


def number(value):
    if value in (None, ""):
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    text = clean(value).replace(",", "").replace("$", "")
    return float(text) if text else 0.0


def quantity(value):
    value = number(value)
    return int(value) if value.is_integer() else value


def parse_rate(value):
    text = clean(value)
    if not text:
        return 0.0
    return number(text[:-1] if text.endswith("%") else text) / 100.0


def shop_code(value):
    match = re.search(r"SHOP\s*(\d+)", clean(value), re.IGNORECASE)
    return f"SHOP{match.group(1)}" if match else ""


def rows_from_sheet(path):
    workbook = load_workbook(path, read_only=False, data_only=True)
    sheet = workbook[workbook.sheetnames[0]]
    rows = [list(row) for row in sheet.iter_rows(values_only=True)]
    title = sheet.title
    workbook.close()
    return title, rows


def find_header(rows, required):
    for index, row in enumerate(rows):
        values = {clean(value) for value in row}
        if all(field in values for field in required):
            return index
    raise ValueError(f"Header not found: {required}")


def header_map(row):
    result = {}
    for index, value in enumerate(row):
        name = clean(value)
        if name and name not in result:
            result[name] = index
    return result


def cell(row, columns, name):
    index = columns.get(name)
    return row[index] if index is not None and index < len(row) else None


def canonical_product(raw_name, aliases):
    name = clean(raw_name)
    return aliases.get(name, name)


def parse_bjt(value):
    parsed = value if isinstance(value, datetime) else datetime.strptime(clean(value), "%Y-%m-%d %H:%M:%S")
    return parsed.replace(tzinfo=ZoneInfo("Asia/Shanghai"))


def metric_template():
    return {
        "total_orders": 0.0, "sales": 0.0, "gift": 0.0, "sample": 0.0, "reship": 0.0, "cancel": 0.0, "review": 0.0,
        "creator_nonlive_qty": 0.0, "creator_live_qty": 0.0, "creator_rate_sum": 0.0, "creator_rate_count": 0.0,
        "creator_nonlive_repayment": 0.0, "creator_nonlive_order_count": 0.0,
        "creator_live_repayment": 0.0, "creator_live_order_count": 0.0,
        "shop_nonlive_qty": 0.0, "shop_live_qty": 0.0,
        "shop_nonlive_repayment": 0.0, "shop_nonlive_order_count": 0.0,
        "shop_live_repayment": 0.0, "shop_live_order_count": 0.0,
        "nonlive_qty": 0.0, "nonlive_repayment": 0.0, "nonlive_order_count": 0.0, "natural": 0.0,
    }


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--output", default="normalized_profit_data.json")
    parser.add_argument(
        "--aliases",
        default=str(Path(__file__).resolve().parent.parent / "references" / "product-aliases.json"),
        help="JSON object mapping order-management product names to canonical product names",
    )
    parser.add_argument("files", nargs="+")
    args = parser.parse_args()
    files = [str(Path(item).expanduser().resolve()) for item in args.files]

    missing_files = [item for item in files if not Path(item).is_file()]
    if missing_files:
        parser.error(f"Files not found: {missing_files}")

    aliases = {}
    alias_path = Path(args.aliases).expanduser()
    if alias_path.is_file():
        aliases = json.loads(alias_path.read_text(encoding="utf-8"))
        if not isinstance(aliases, dict):
            parser.error("--aliases must contain a JSON object")

    order_paths = [item for item in files if "订单管理" in Path(item).name]
    if len(order_paths) != 1:
        parser.error(f"Expected exactly one 订单管理 workbook, found {len(order_paths)}")
    order_path = order_paths[0]
    onhold_paths = [item for item in files if "Onhold" in Path(item).name]
    channel_paths = [item for item in files if "creator_order" in Path(item).name or "affiliate_orders" in Path(item).name]

    sources = []
    onhold_lines = defaultdict(lambda: {"quantity": 0.0, "repayment": 0.0})
    onhold_orders = defaultdict(float)
    onhold_order_exists = set()
    onhold_non_order_rows = 0

    for source_path in onhold_paths:
        sheet_name, rows = rows_from_sheet(source_path)
        header_index = find_header(rows, ["Type", "Related order ID", "Quantity", "SKU ID"])
        columns = header_map(rows[header_index])
        revenue_field = "Total Revenue" if "Total Revenue" in columns else "Net sales"
        shop = shop_code(Path(source_path).name)
        row_count = 0
        for row in rows[header_index + 1:]:
            if clean(cell(row, columns, "Type")) != "Order":
                if any(value not in (None, "") for value in row):
                    onhold_non_order_rows += 1
                continue
            order_id = clean(cell(row, columns, "Related order ID"))
            sku_id = clean(cell(row, columns, "SKU ID"))
            if not order_id:
                continue
            repayment = number(cell(row, columns, revenue_field))
            qty = quantity(cell(row, columns, "Quantity"))
            onhold_lines[(shop, order_id, sku_id)]["quantity"] += qty
            onhold_lines[(shop, order_id, sku_id)]["repayment"] += repayment
            onhold_orders[(shop, order_id)] += repayment
            onhold_order_exists.add((shop, order_id))
            row_count += 1
        sources.append({"file": source_path, "name": Path(source_path).name, "shop": shop, "type": "Onhold", "sheet": sheet_name, "rows": row_count, "revenue_field": revenue_field})

    order_sheet, raw_rows = rows_from_sheet(order_path)
    header_index = find_header(raw_rows, ["平台单号", "ASIN/商品Id", "订购时间", "数量"])
    columns = header_map(raw_rows[header_index])
    source_rows = [row for row in raw_rows[header_index + 1:] if clean(cell(row, columns, "平台单号"))]

    preferred_names = {}
    variants = defaultdict(set)
    mapping_stores = defaultdict(set)
    for row in source_rows:
        asin = clean(cell(row, columns, "ASIN/商品Id"))
        name = clean(cell(row, columns, "品名"))
        if asin and name:
            preferred_names.setdefault(asin, name)
        if asin:
            variants[asin].add(clean(cell(row, columns, "变体属性")))
            mapping_stores[asin].add(shop_code(cell(row, columns, "店铺")))
    product_mapping = {asin: canonical_product(name, aliases) for asin, name in preferred_names.items()}

    order_rows = []
    report_dates = set()
    exact_keys_seen = set()
    for row_number, row in enumerate(source_rows, start=header_index + 2):
        shop = shop_code(cell(row, columns, "店铺"))
        order_id = clean(cell(row, columns, "平台单号"))
        asin = clean(cell(row, columns, "ASIN/商品Id"))
        exact_key = (shop, order_id, asin)
        first_key = exact_key not in exact_keys_seen
        exact_keys_seen.add(exact_key)
        et = parse_bjt(cell(row, columns, "订购时间")).astimezone(ZoneInfo("America/New_York"))
        report_dates.add(et.date().isoformat())
        order_rows.append({
            "report_date": et.date().isoformat(), "order_time_et": et.strftime("%Y-%m-%d %H:%M:%S"),
            "shop": shop, "order_id": order_id, "asin": asin,
            "raw_product": clean(cell(row, columns, "品名")) or preferred_names.get(asin, ""),
            "canonical_product": product_mapping.get(asin, ""), "variant": clean(cell(row, columns, "变体属性")),
            "quantity": quantity(cell(row, columns, "数量")), "unit_price": number(cell(row, columns, "单价")),
            "customer_tax": number(cell(row, columns, "商品客付税费")), "status": clean(cell(row, columns, "状态")),
            "tag": clean(cell(row, columns, "标签")),
            "onhold_sku_repayment": onhold_lines[exact_key]["repayment"] if first_key and exact_key in onhold_lines else 0.0,
            "onhold_order_repayment": onhold_orders.get((shop, order_id), 0.0),
            "onhold_sku_match": int(exact_key in onhold_lines), "onhold_order_match": int((shop, order_id) in onhold_order_exists),
            "source_row": row_number,
        })
    sources.append({"file": order_path, "name": Path(order_path).name, "shop": "ALL", "type": "订单管理", "sheet": order_sheet, "rows": len(order_rows), "revenue_field": "单价 + 商品客付税费"})

    special_orders = {}
    for row in order_rows:
        key = (row["shop"], row["order_id"])
        flags = special_orders.setdefault(key, {"cancel": False, "sample": False, "reship": False, "review": False, "gift": False})
        flags["cancel"] |= "取消订单" in row["tag"]
        flags["sample"] |= "样品订单" in row["tag"]
        flags["reship"] |= "补发" in row["tag"]
        flags["review"] |= "测评订单" in row["tag"]
        flags["gift"] |= row["status"] == "仓库已出库" and row["onhold_order_match"] == 1 and abs(row["onhold_order_repayment"]) < 1e-9

    channel_rows = []
    channel_key_counts = defaultdict(int)
    for source_path in channel_paths:
        sheet_name, rows = rows_from_sheet(source_path)
        header_index = find_header(rows, ["Order ID", "Quantity", "Content Type", "Standard commission rate"])
        columns = header_map(rows[header_index])
        sku_field = "SKU ID" if "SKU ID" in columns else "Sku Id"
        shop = shop_code(Path(source_path).name)
        row_count = 0
        for row_number, row in enumerate(rows[header_index + 1:], start=header_index + 2):
            order_id = clean(cell(row, columns, "Order ID"))
            if not order_id:
                continue
            sku_id = clean(cell(row, columns, sku_field))
            exact_key = (shop, order_id, sku_id)
            channel_key_counts[(shop, order_id, sku_id, Path(source_path).name)] += 1
            channel_rows.append({
                "shop": shop, "order_id": order_id, "sku_id": sku_id, "raw_product": preferred_names.get(sku_id, ""),
                "canonical_product": product_mapping.get(sku_id, ""), "quantity": quantity(cell(row, columns, "Quantity")),
                "standard_rate": parse_rate(cell(row, columns, "Standard commission rate")),
                "ads_rate": parse_rate(cell(row, columns, "Shop Ads commission rate")),
                "content_type": clean(cell(row, columns, "Content Type")),
                "onhold_repayment": onhold_lines[exact_key]["repayment"] if exact_key in onhold_lines else 0.0,
                "onhold_match": int(exact_key in onhold_lines), "product_match": int(sku_id in product_mapping),
                "source_file": Path(source_path).name, "source_row": row_number,
            })
            row_count += 1
        sources.append({"file": source_path, "name": Path(source_path).name, "shop": shop, "type": "creator_order" if "creator_order" in Path(source_path).name else "affiliate_orders", "sheet": sheet_name, "rows": row_count, "revenue_field": ""})

    products = sorted({item for item in product_mapping.values() if item})
    product_shop_pairs = sorted({(row["shop"], product_mapping.get(row["asin"], "")) for row in order_rows if product_mapping.get(row["asin"], "")})
    mapping_rows = [{
        "asin": asin, "raw_product": preferred_names.get(asin, ""), "canonical_product": product_mapping.get(asin, ""),
        "variants": ", ".join(sorted(item for item in variants[asin] if item)),
        "shops": ", ".join(sorted(item for item in mapping_stores[asin] if item)),
    } for asin in sorted({row["asin"] for row in order_rows if row["asin"]})]

    def aggregate(key_func):
        metrics = defaultdict(metric_template)
        order_first_flags = set()
        nonlive_order_flags = set()
        for row in order_rows:
            product = product_mapping.get(row["asin"], "")
            key = key_func(row["shop"], product)
            metric = metrics[key]
            flags = special_orders[(row["shop"], row["order_id"])]
            metric["cancel"] += row["quantity"] if "取消订单" in row["tag"] else 0
            metric["sample"] += row["quantity"] if "样品订单" in row["tag"] else 0
            metric["reship"] += row["quantity"] if "补发" in row["tag"] else 0
            metric["review"] += row["quantity"] if "测评订单" in row["tag"] else 0
            metric["gift"] += row["quantity"] if flags["gift"] else 0
            if any(flags.values()):
                continue
            metric["total_orders"] += row["quantity"]
            metric["sales"] += row["unit_price"] + row["customer_tax"]
        for row in channel_rows:
            product = product_mapping.get(row["sku_id"], "")
            key = key_func(row["shop"], product)
            if any(special_orders.get((row["shop"], row["order_id"]), {}).values()):
                continue
            metric = metrics[key]
            channel = "creator" if row["standard_rate"] or row["ads_rate"] else "shop"
            if row["content_type"] == "Livestream":
                live = "live"
            elif row["content_type"] in {"Video", "Showcase", "External Traffic Program"}:
                live = "nonlive"
            else:
                continue
            prefix = f"{channel}_{live}"
            metric[f"{prefix}_qty"] += row["quantity"]
            metric[f"{prefix}_repayment"] += row["onhold_repayment"]
            if live == "nonlive":
                metric["nonlive_qty"] += row["quantity"]
                metric["nonlive_repayment"] += row["onhold_repayment"]
                nonlive_key = (key, row["order_id"])
                if nonlive_key not in nonlive_order_flags:
                    metric["nonlive_order_count"] += 1
                    nonlive_order_flags.add(nonlive_key)
            distinct_key = (key, channel, live, row["order_id"])
            if distinct_key not in order_first_flags:
                metric[f"{prefix}_order_count"] += 1
                order_first_flags.add(distinct_key)
            if channel == "creator":
                metric["creator_rate_sum"] += row["standard_rate"] + row["ads_rate"]
                metric["creator_rate_count"] += int(row["standard_rate"] != 0) + int(row["ads_rate"] != 0)
        for metric in metrics.values():
            metric["natural"] = metric["total_orders"] - metric["creator_nonlive_qty"] - metric["creator_live_qty"] - metric["shop_nonlive_qty"] - metric["shop_live_qty"]
        return metrics

    output = {
        "report_dates": sorted(report_dates), "products": products,
        "product_shop_pairs": [{"shop": shop, "product": product} for shop, product in product_shop_pairs],
        "product_mapping": mapping_rows, "order_rows": order_rows, "channel_rows": channel_rows,
        "sources": sorted(sources, key=lambda row: (row["type"], row["shop"], row["name"])),
        "expected_by_product": aggregate(lambda shop, product: product),
        "expected_by_product_shop": aggregate(lambda shop, product: f"{shop}|{product}"),
        "diagnostics": {
            "onhold_non_order_rows": onhold_non_order_rows, "duplicate_channel_keys": sum(1 for count in channel_key_counts.values() if count > 1),
            "order_rows": len(order_rows), "channel_rows": len(channel_rows),
            "missing_order_onhold": sum(1 for row in order_rows if not row["onhold_order_match"]),
            "missing_channel_onhold": sum(1 for row in channel_rows if not row["onhold_match"]),
            "missing_channel_product": sum(1 for row in channel_rows if not row["product_match"]),
            "unknown_content_types": sorted({row["content_type"] for row in channel_rows if row["content_type"] not in {"Video", "Showcase", "External Traffic Program", "Livestream"}}),
        },
    }
    Path(args.output).write_text(json.dumps(output, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({"report_dates": output["report_dates"], "products": products, "order_rows": len(order_rows), "channel_rows": len(channel_rows), "diagnostics": output["diagnostics"]}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
