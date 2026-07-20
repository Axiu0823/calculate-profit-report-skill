import fs from "node:fs/promises";
import path from "node:path";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const inputPath = process.argv[2] || "normalized_profit_data.json";
const data = JSON.parse(await fs.readFile(inputPath, "utf8"));
const reportLabel = data.report_dates.join("_") || "report";
const includedShops = data.shops || [...new Set(data.order_rows.map((row) => row.shop))].sort();
const onholdFieldSummary = data.sources
  .filter((row) => row.type === "Onhold")
  .map((row) => `${row.shop}：${row.revenue_field}`)
  .join("；");
const outputPath = process.argv[3] || `利润基础数据表_${reportLabel}.xlsx`;
const previewDir = process.argv[4] || "previews";

const workbook = Workbook.create();
const productSummary = workbook.worksheets.add("按产品汇总");
const shopProductSummary = workbook.worksheets.add("产品店铺汇总");
const params = workbook.worksheets.add("参数与说明");
const productMap = workbook.worksheets.add("产品映射");
const orderDetail = workbook.worksheets.add("订单明细");
const channelDetail = workbook.worksheets.add("渠道明细");
const checks = workbook.worksheets.add("Checks");
const sources = workbook.worksheets.add("Sources");

const C = {
  ink: "#172026", dark: "#24333A", teal: "#247B74", tealLight: "#DDEDEA",
  green: "#DCEFE2", red: "#FBE1E1", amber: "#F8E8B8", gray: "#EFF2F3",
  line: "#CBD3D6", white: "#FFFFFF", inputBlue: "#0000FF",
};
const countFmt = "#,##0;[Red](#,##0);-";
const moneyFmt = '"$"#,##0.00;[Red]("$"#,##0.00);-';
const rateFmt = "0.00%;[Red](0.00%);-";
const orderEnd = data.order_rows.length + 1;
const channelEnd = data.channel_rows.length + 1;
const mappingEnd = data.product_mapping.length + 1;

function dateValue(value) {
  const [ymd, hms = "00:00:00"] = value.split(" ");
  const [y, m, d] = ymd.split("-").map(Number);
  const [hh, mm, ss] = hms.split(":").map(Number);
  return new Date(Date.UTC(y, m - 1, d, hh, mm, ss));
}

function width(sheet, column, value) {
  sheet.getRange(`${column}:${column}`).format.columnWidth = value;
}

function title(sheet, range, text) {
  sheet.mergeCells(range);
  sheet.getRange(range.split(":")[0]).values = [[text]];
  sheet.getRange(range).format = {
    fill: C.ink, font: { bold: true, color: C.white, size: 16 }, verticalAlignment: "center",
  };
  sheet.getRange(range).format.rowHeight = 30;
}

function header(range) {
  range.format = {
    fill: C.dark, font: { bold: true, color: C.white }, horizontalAlignment: "center",
    verticalAlignment: "center", wrapText: true,
    borders: { preset: "inside", style: "thin", color: C.line },
  };
  range.format.rowHeight = 42;
}

function total(range) {
  range.format = {
    fill: C.tealLight, font: { bold: true, color: C.ink },
    borders: { top: { style: "double", color: C.teal } },
  };
}

function q(value) {
  return `"${String(value).replaceAll('"', '""')}"`;
}

function channelCriteria({ productCell, shopCell, channel, live }) {
  const parts = [];
  if (productCell) parts.push(`'渠道明细'!$E$2:$E$${channelEnd}`, productCell);
  if (shopCell) parts.push(`'渠道明细'!$A$2:$A$${channelEnd}`, shopCell);
  if (channel) parts.push(`'渠道明细'!$I$2:$I$${channelEnd}`, q(channel));
  if (live) parts.push(`'渠道明细'!$K$2:$K$${channelEnd}`, q(live));
  return parts.join(",");
}

function channelSum(column, filters) {
  const criteria = channelCriteria(filters);
  return `SUMIFS('渠道明细'!$${column}$2:$${column}$${channelEnd}${criteria ? `,${criteria}` : ""})`;
}

function averageRepayment(filters, distinctCountColumn = "S") {
  return `=IFERROR(${channelSum("O", filters)}/IF('参数与说明'!$B$4="按Quantity平均",${channelSum("N", filters)},${channelSum(distinctCountColumn, filters)}),0)`;
}

function commissionAverage(filters) {
  return `=IFERROR(${channelSum("P", filters)}/${channelSum("Q", filters)},0)`;
}

// Parameters and two retained repayment methods.
params.showGridLines = false;
title(params, "A1:D1", "利润基础数据表 - 参数与口径");
params.getRange("A3:C3").values = [["参数", "当前值", "影响范围"]];
header(params.getRange("A3:C3"));
params.getRange("A4:C4").values = [["平均回款算法", "按Quantity平均", "5 个渠道平均回款指标"]];
params.getRange("B4").dataValidation = { rule: { type: "list", values: ["按Quantity平均", "按平台订单号平均"] } };
params.getRange("B4").format = { fill: C.amber, font: { bold: true, color: C.inputBlue } };
params.getRange("A6:D6").values = [["可选算法", "分子", "分母", "说明"]];
header(params.getRange("A6:D6"));
params.getRange("A7:D8").values = [
  ["按Quantity平均", "Onhold 回款合计", "Quantity 合计", "当前默认，计算每件平均回款"],
  ["按平台订单号平均", "Onhold 回款合计", "去重平台订单号个数", "切换后计算每个平台订单平均回款"],
];
params.getRange("A10:B10").values = [["指标", "固定口径"]];
header(params.getRange("A10:B10"));
params.getRange("A11:B23").values = [
  ["订单范围", "最终统计日期和店铺只以订单管理为准；北京时间转换为 America/New_York 美东时间"],
  ["来源时区", "订单管理：Asia/Shanghai；Onhold-unsettled：UTC-4；creator_order/affiliate_orders：UTC-7。后两者时间不参与日期筛选"],
  ["产品归属", "优先按 ASIN/商品Id 映射；ASIN 缺失时按原始品名精确匹配；同订单不同品名分别统计"],
  ["产品归并", "移除常见中英文颜色词后主体一致的多个品名自动合并；产品别名可指定名称或例外"],
  ["总订单数", "排除全部特殊订单后，汇总订单管理 Quantity"],
  ["总销售额", "排除全部特殊订单后，逐行计算 单价 + 商品客付税费；不乘 Quantity"],
  ["赠品订单", "状态不是未付款或不发货，且该平台订单在 Onhold 的回款合计为 0"],
  ["特殊订单", "取消、赠品、样品、补发、测评不计入总订单、销售额及渠道指标"],
  ["达人/店铺账号", "两项佣金率均为 0 或空时是店铺账号，否则为达人"],
  ["直播归属", "Livestream 为直播；Video、Showcase、External Traffic Program 为非直播"],
  ["平均佣金率", "达人有效非零佣金率合计 ÷ 有效非零佣金率个数"],
  ["回款", `订单号 + SKU ID 查询 Onhold；${onholdFieldSummary}`],
  ["自然单", "有效总订单 Quantity 减达人及店铺账号渠道 Quantity"],
];
params.getRange("A11:B23").format.wrapText = true;
params.getRange("A3:D23").format.wrapText = true;
width(params, "A", 22); width(params, "B", 64); width(params, "C", 30); width(params, "D", 42);
params.getRange("A11:B23").format.rowHeight = 24;
params.getRange("A11:B12").format.rowHeight = 42;
params.getRange("A22:B22").format.rowHeight = 38;
params.freezePanes.freezeRows(3);

// Editable product map.
productMap.getRange("A1:E1").values = [["ASIN/商品Id", "订单管理品名", "归并产品", "颜色/变体", "出现店铺"]];
header(productMap.getRange("A1:E1"));
productMap.getRange(`A2:E${mappingEnd}`).values = data.product_mapping.map((row) => [null, row.raw_product, row.canonical_product, row.variants, row.shops]);
productMap.getRange(`A2:A${mappingEnd}`).formulas = data.product_mapping.map((row) => [`="${row.asin}"`]);
productMap.getRange(`A2:A${mappingEnd}`).format.numberFormat = "@";
productMap.getRange(`C2:C${mappingEnd}`).format.font = { color: C.inputBlue };
productMap.getRange(`A1:E${mappingEnd}`).format.wrapText = true;
width(productMap, "A", 23); width(productMap, "B", 34); width(productMap, "C", 34); width(productMap, "D", 24); width(productMap, "E", 18);
productMap.freezePanes.freezeRows(1);

// Order-management detail.
const orderHeaders = [
  "美东日期", "美东订购时间", "店铺", "平台单号", "ASIN/商品Id", "原始品名", "归并产品", "变体属性", "数量", "单价", "商品客付税费", "销售额",
  "状态", "标签", "Onhold SKU回款", "Onhold订单回款", "取消数量", "样品数量", "补发数量", "测评数量", "赠品数量", "特殊订单标记",
  "有效订单数", "有效销售额", "Onhold SKU匹配", "Onhold订单匹配", "来源行号",
];
orderDetail.getRange("A1:AA1").values = [orderHeaders];
header(orderDetail.getRange("A1:AA1"));
orderDetail.getRange(`A2:AA${orderEnd}`).values = data.order_rows.map((row) => [
  dateValue(row.report_date), dateValue(row.order_time_et), row.shop, null, null, row.raw_product, null, row.variant, row.quantity,
  row.unit_price, row.customer_tax, null, row.status, row.tag, row.onhold_sku_repayment, row.onhold_order_repayment,
  null, null, null, null, null, null, null, null, row.onhold_sku_match, row.onhold_order_match, row.source_row,
]);
const orderRows = data.order_rows.map((_, index) => index + 2);
orderDetail.getRange(`D2:D${orderEnd}`).formulas = data.order_rows.map((row) => [`="${row.order_id}"`]);
orderDetail.getRange(`E2:E${orderEnd}`).formulas = data.order_rows.map((row) => [`="${row.asin}"`]);
orderDetail.getRange(`G2:G${orderEnd}`).formulas = orderRows.map((row) => [`=IF(E${row}="",IFERROR(INDEX('产品映射'!$C$2:$C$${mappingEnd},MATCH(F${row},'产品映射'!$B$2:$B$${mappingEnd},0)),"未映射产品"),IFERROR(INDEX('产品映射'!$C$2:$C$${mappingEnd},MATCH(E${row},'产品映射'!$A$2:$A$${mappingEnd},0)),"未映射产品"))`]);
orderDetail.getRange(`L2:L${orderEnd}`).formulas = orderRows.map((row) => [`=J${row}+K${row}`]);
orderDetail.getRange(`Q2:Q${orderEnd}`).formulas = orderRows.map((row) => [`=IF(ISNUMBER(SEARCH("取消订单",N${row}&"")),I${row},0)`]);
orderDetail.getRange(`R2:R${orderEnd}`).formulas = orderRows.map((row) => [`=IF(ISNUMBER(SEARCH("样品订单",N${row}&"")),I${row},0)`]);
orderDetail.getRange(`S2:S${orderEnd}`).formulas = orderRows.map((row) => [`=IF(ISNUMBER(SEARCH("补发",N${row}&"")),I${row},0)`]);
orderDetail.getRange(`T2:T${orderEnd}`).formulas = orderRows.map((row) => [`=IF(ISNUMBER(SEARCH("测评订单",N${row}&"")),I${row},0)`]);
orderDetail.getRange(`U2:U${orderEnd}`).formulas = orderRows.map((row) => [`=IF(AND(M${row}<>"未付款",M${row}<>"不发货",Z${row}=1,P${row}=0),I${row},0)`]);
orderDetail.getRange(`V2:V${orderEnd}`).formulas = orderRows.map((row) => [`=--(SUM(Q${row}:U${row})>0)`]);
orderDetail.getRange(`W2:W${orderEnd}`).formulas = orderRows.map((row) => [`=IF(V${row}=1,0,I${row})`]);
orderDetail.getRange(`X2:X${orderEnd}`).formulas = orderRows.map((row) => [`=IF(V${row}=1,0,L${row})`]);
orderDetail.getRange(`A2:A${orderEnd}`).format.numberFormat = "yyyy-mm-dd";
orderDetail.getRange(`B2:B${orderEnd}`).format.numberFormat = "yyyy-mm-dd hh:mm:ss";
orderDetail.getRange(`D2:E${orderEnd}`).format.numberFormat = "@";
orderDetail.getRange(`I2:I${orderEnd}`).format.numberFormat = countFmt;
orderDetail.getRange(`J2:P${orderEnd}`).format.numberFormat = moneyFmt;
orderDetail.getRange(`Q2:W${orderEnd}`).format.numberFormat = countFmt;
orderDetail.getRange(`X2:X${orderEnd}`).format.numberFormat = moneyFmt;
width(orderDetail, "A", 13); width(orderDetail, "B", 21); width(orderDetail, "C", 12); width(orderDetail, "D", 20); width(orderDetail, "E", 21);
width(orderDetail, "F", 32); width(orderDetail, "G", 32); width(orderDetail, "H", 18); width(orderDetail, "M", 16); width(orderDetail, "N", 18);
for (const col of ["I", "J", "K", "L", "O", "P", "Q", "R", "S", "T", "U", "V", "W", "X", "Y", "Z", "AA"]) width(orderDetail, col, 14);
orderDetail.freezePanes.freezeRows(1); orderDetail.freezePanes.freezeColumns(4);

// Creator/shop-account detail.
const channelHeaders = [
  "店铺", "平台单号", "SKU ID", "原始品名", "归并产品", "Quantity", "Standard commission rate", "Shop Ads commission rate", "渠道归属",
  "Content Type", "直播归属", "Onhold回款", "特殊订单标记", "有效Quantity", "有效回款", "有效佣金率合计", "有效佣金率个数",
  "平台订单计数键", "有效平台订单数", "Onhold匹配", "产品匹配", "来源文件", "来源行号", "非直播平台订单计数键", "有效非直播平台订单数", "取消订单标记",
];
channelDetail.getRange("A1:Z1").values = [channelHeaders];
header(channelDetail.getRange("A1:Z1"));
channelDetail.getRange(`A2:Z${channelEnd}`).values = data.channel_rows.map((row) => [
  row.shop, null, null, row.raw_product, null, row.quantity, row.standard_rate, row.ads_rate, null,
  row.content_type, null, row.onhold_repayment, null, null, null, null, null, null, null, row.onhold_match, row.product_match, row.source_file, row.source_row, null, null, null,
]);
const channelRows = data.channel_rows.map((_, index) => index + 2);
channelDetail.getRange(`B2:B${channelEnd}`).formulas = data.channel_rows.map((row) => [`="${row.order_id}"`]);
channelDetail.getRange(`C2:C${channelEnd}`).formulas = data.channel_rows.map((row) => [`="${row.sku_id}"`]);
channelDetail.getRange(`E2:E${channelEnd}`).formulas = channelRows.map((row) => [`=IFERROR(INDEX('产品映射'!$C$2:$C$${mappingEnd},MATCH(C${row},'产品映射'!$A$2:$A$${mappingEnd},0)),"未映射产品")`]);
channelDetail.getRange(`I2:I${channelEnd}`).formulas = channelRows.map((row) => [`=IF(AND(G${row}=0,H${row}=0),"店铺账号","达人")`]);
channelDetail.getRange(`K2:K${channelEnd}`).formulas = channelRows.map((row) => [`=IF(J${row}="Livestream","直播",IF(OR(J${row}="Video",J${row}="Showcase",J${row}="External Traffic Program"),"非直播","未识别"))`]);
channelDetail.getRange(`M2:M${channelEnd}`).formulas = channelRows.map((row) => [`=--(SUMIFS('订单明细'!$V$2:$V$${orderEnd},'订单明细'!$C$2:$C$${orderEnd},A${row},'订单明细'!$D$2:$D$${orderEnd},B${row})>0)`]);
channelDetail.getRange(`N2:N${channelEnd}`).formulas = channelRows.map((row) => [`=IF(M${row}=1,0,F${row})`]);
channelDetail.getRange(`O2:O${channelEnd}`).formulas = channelRows.map((row) => [`=IF(M${row}=1,0,L${row})`]);
channelDetail.getRange(`P2:P${channelEnd}`).formulas = channelRows.map((row) => [`=IF(OR(M${row}=1,I${row}<>"达人"),0,G${row}+H${row})`]);
channelDetail.getRange(`Q2:Q${channelEnd}`).formulas = channelRows.map((row) => [`=IF(OR(M${row}=1,I${row}<>"达人"),0,--(G${row}<>0)+--(H${row}<>0))`]);
channelDetail.getRange(`R2:R${channelEnd}`).formulas = channelRows.map((row) => [`=A${row}&"|"&B${row}&"|"&E${row}&"|"&I${row}&"|"&K${row}`]);
channelDetail.getRange(`S2:S${channelEnd}`).formulas = channelRows.map((row) => [`=IF(OR(M${row}=1,K${row}="未识别"),0,--(COUNTIF($R$2:R${row},R${row})=1))`]);
channelDetail.getRange(`X2:X${channelEnd}`).formulas = channelRows.map((row) => [`=IF(OR(M${row}=1,K${row}<>"非直播"),"",A${row}&"|"&B${row}&"|"&E${row}&"|"&K${row})`]);
channelDetail.getRange(`Y2:Y${channelEnd}`).formulas = channelRows.map((row) => [`=IF(X${row}="",0,--(COUNTIF($X$2:X${row},X${row})=1))`]);
channelDetail.getRange(`Z2:Z${channelEnd}`).formulas = channelRows.map((row) => [`=--(SUMIFS('订单明细'!$Q$2:$Q$${orderEnd},'订单明细'!$C$2:$C$${orderEnd},A${row},'订单明细'!$D$2:$D$${orderEnd},B${row})>0)`]);
channelDetail.getRange(`B2:C${channelEnd}`).format.numberFormat = "@";
channelDetail.getRange(`F2:F${channelEnd}`).format.numberFormat = countFmt;
channelDetail.getRange(`G2:H${channelEnd}`).format.numberFormat = rateFmt;
channelDetail.getRange(`L2:L${channelEnd}`).format.numberFormat = moneyFmt;
channelDetail.getRange(`M2:N${channelEnd}`).format.numberFormat = countFmt;
channelDetail.getRange(`O2:O${channelEnd}`).format.numberFormat = moneyFmt;
channelDetail.getRange(`P2:P${channelEnd}`).format.numberFormat = rateFmt;
channelDetail.getRange(`Q2:U${channelEnd}`).format.numberFormat = countFmt;
channelDetail.getRange(`Y2:Y${channelEnd}`).format.numberFormat = countFmt;
channelDetail.getRange(`Z2:Z${channelEnd}`).format.numberFormat = countFmt;
width(channelDetail, "A", 12); width(channelDetail, "B", 20); width(channelDetail, "C", 21); width(channelDetail, "D", 32); width(channelDetail, "E", 32);
for (const col of ["F", "G", "H", "I", "J", "K", "L", "M", "N", "O", "P", "Q", "S", "T", "U", "W", "Y", "Z"]) width(channelDetail, col, 16);
width(channelDetail, "R", 54); width(channelDetail, "V", 54);
width(channelDetail, "X", 54);
channelDetail.freezePanes.freezeRows(1); channelDetail.freezePanes.freezeColumns(3);

const summaryHeaders = [
  "产品", "总订单数", "总销售额", "赠品订单", "样品订单", "补发订单", "取消订单", "测评订单", "达人非直播订单数", "达人直播订单数",
  "达人平均佣金率", "达人非直播订单平均回款", "达人直播订单平均回款", "店铺账号非直播订单数", "店铺账号非直播订单平均回款",
  "店铺账号直播订单数", "店铺账号直播订单平均回款", "自然单订单数", "非直播渠道总订单平均回款",
];

function summaryFormulas(row, productCell, shopCell = null, outputOffset = 0) {
  const orderCriteria = `'订单明细'!$G$2:$G$${orderEnd},${productCell}${shopCell ? `,'订单明细'!$C$2:$C$${orderEnd},${shopCell}` : ""}`;
  const filters = { productCell, shopCell };
  const creatorNonlive = { ...filters, channel: "达人", live: "非直播" };
  const creatorLive = { ...filters, channel: "达人", live: "直播" };
  const shopNonlive = { ...filters, channel: "店铺账号", live: "非直播" };
  const shopLive = { ...filters, channel: "店铺账号", live: "直播" };
  const totalCol = outputOffset ? "C" : "B";
  const creatorNonliveCol = outputOffset ? "J" : "I";
  const creatorLiveCol = outputOffset ? "K" : "J";
  const shopNonliveCol = outputOffset ? "O" : "N";
  const shopLiveCol = outputOffset ? "Q" : "P";
  return [
    `=SUMIFS('订单明细'!$W$2:$W$${orderEnd},${orderCriteria})`,
    `=SUMIFS('订单明细'!$X$2:$X$${orderEnd},${orderCriteria})`,
    `=SUMIFS('订单明细'!$U$2:$U$${orderEnd},${orderCriteria})`,
    `=SUMIFS('订单明细'!$R$2:$R$${orderEnd},${orderCriteria})`,
    `=SUMIFS('订单明细'!$S$2:$S$${orderEnd},${orderCriteria})`,
    `=SUMIFS('订单明细'!$Q$2:$Q$${orderEnd},${orderCriteria})`,
    `=SUMIFS('订单明细'!$T$2:$T$${orderEnd},${orderCriteria})`,
    `=${channelSum("N", creatorNonlive)}`,
    `=${channelSum("N", creatorLive)}`,
    commissionAverage({ ...filters, channel: "达人" }),
    averageRepayment(creatorNonlive),
    averageRepayment(creatorLive),
    `=${channelSum("N", shopNonlive)}`,
    averageRepayment(shopNonlive),
    `=${channelSum("N", shopLive)}`,
    averageRepayment(shopLive),
    `=${totalCol}${row}-${creatorNonliveCol}${row}-${creatorLiveCol}${row}-${shopNonliveCol}${row}-${shopLiveCol}${row}`,
    averageRepayment({ ...filters, live: "非直播" }, "Y"),
  ];
}

function summaryStyle(sheet, totalRow, startColumn = "B") {
  sheet.showGridLines = false;
  const countColumns = startColumn === "B" ? ["B", "D", "E", "F", "G", "H", "I", "J", "N", "P", "R"] : ["C", "E", "F", "G", "H", "I", "J", "K", "O", "Q", "S"];
  const moneyColumns = startColumn === "B" ? ["C", "L", "M", "O", "Q", "S"] : ["D", "M", "N", "P", "R", "T"];
  const rateColumn = startColumn === "B" ? "K" : "L";
  for (const col of countColumns) sheet.getRange(`${col}5:${col}${totalRow}`).format.numberFormat = countFmt;
  for (const col of moneyColumns) sheet.getRange(`${col}5:${col}${totalRow}`).format.numberFormat = moneyFmt;
  sheet.getRange(`${rateColumn}5:${rateColumn}${totalRow}`).format.numberFormat = rateFmt;
  sheet.freezePanes.freezeRows(4);
}

// Cross-shop product summary.
const productStart = 5;
const productTotalRow = productStart + data.products.length;
title(productSummary, "A1:S1", "利润基础数据表 - 按产品汇总");
productSummary.mergeCells("A2:B2"); productSummary.mergeCells("C2:F2"); productSummary.mergeCells("G2:S2");
productSummary.getRange("A2").values = [[`美东日期：${data.report_dates.join(", ")}`]];
productSummary.getRange("C2").values = [["平均回款算法见 参数与说明!B4"]];
productSummary.getRange("G2").values = [[`范围：${includedShops.join(" + ")}`]];
productSummary.getRange("A2:S2").format = { fill: C.gray, font: { bold: true, color: C.dark } };
productSummary.getRange("A4:S4").values = [summaryHeaders];
header(productSummary.getRange("A4:S4"));
productSummary.getRange(`A${productStart}:A${productTotalRow - 1}`).values = data.products.map((item) => [item]);
for (let row = productStart; row < productTotalRow; row += 1) {
  productSummary.getRange(`B${row}:S${row}`).formulas = [summaryFormulas(row, `$A${row}`)];
}
productSummary.getRange(`A${productTotalRow}`).values = [["总计"]];
for (const col of ["B", "C", "D", "E", "F", "G", "H", "I", "J", "N", "P", "R"]) {
  productSummary.getRange(`${col}${productTotalRow}`).formulas = [[`=SUM(${col}${productStart}:${col}${productTotalRow - 1})`]];
}
productSummary.getRange(`K${productTotalRow}`).formulas = [[commissionAverage({ channel: "达人" })]];
productSummary.getRange(`L${productTotalRow}`).formulas = [[averageRepayment({ channel: "达人", live: "非直播" })]];
productSummary.getRange(`M${productTotalRow}`).formulas = [[averageRepayment({ channel: "达人", live: "直播" })]];
productSummary.getRange(`O${productTotalRow}`).formulas = [[averageRepayment({ channel: "店铺账号", live: "非直播" })]];
productSummary.getRange(`Q${productTotalRow}`).formulas = [[averageRepayment({ channel: "店铺账号", live: "直播" })]];
productSummary.getRange(`S${productTotalRow}`).formulas = [[averageRepayment({ live: "非直播" }, "Y")]];
summaryStyle(productSummary, productTotalRow, "B");
total(productSummary.getRange(`A${productTotalRow}:S${productTotalRow}`));
width(productSummary, "A", 34); width(productSummary, "C", 16); width(productSummary, "K", 17);
for (const col of ["B", "D", "E", "F", "G", "H", "I", "J", "N", "P", "R"]) width(productSummary, col, 14);
for (const col of ["L", "M", "O", "Q", "S"]) width(productSummary, col, 21);
productSummary.freezePanes.freezeColumns(1);

// Product + shop summary.
const shopStart = 5;
const shopTotalRow = shopStart + data.product_shop_pairs.length;
title(shopProductSummary, "A1:T1", "利润基础数据表 - 产品 + 店铺");
shopProductSummary.mergeCells("A2:B2"); shopProductSummary.mergeCells("C2:F2"); shopProductSummary.mergeCells("G2:T2");
shopProductSummary.getRange("A2").values = [[`美东日期：${data.report_dates.join(", ")}`]];
shopProductSummary.getRange("C2").values = [["平均回款算法见 参数与说明!B4"]];
shopProductSummary.getRange("G2").values = [["按店铺和归并产品统计"]];
shopProductSummary.getRange("A2:T2").format = { fill: C.gray, font: { bold: true, color: C.dark } };
shopProductSummary.getRange("A4:T4").values = [["店铺", ...summaryHeaders]];
header(shopProductSummary.getRange("A4:T4"));
shopProductSummary.getRange(`A${shopStart}:B${shopTotalRow - 1}`).values = data.product_shop_pairs.map((item) => [item.shop, item.product]);
for (let row = shopStart; row < shopTotalRow; row += 1) {
  shopProductSummary.getRange(`C${row}:T${row}`).formulas = [summaryFormulas(row, `$B${row}`, `$A${row}`, 1)];
}
shopProductSummary.mergeCells(`A${shopTotalRow}:B${shopTotalRow}`);
shopProductSummary.getRange(`A${shopTotalRow}`).values = [["总计"]];
for (const col of ["C", "D", "E", "F", "G", "H", "I", "J", "K", "O", "Q", "S"]) {
  shopProductSummary.getRange(`${col}${shopTotalRow}`).formulas = [[`=SUM(${col}${shopStart}:${col}${shopTotalRow - 1})`]];
}
shopProductSummary.getRange(`L${shopTotalRow}`).formulas = [[commissionAverage({ channel: "达人" })]];
shopProductSummary.getRange(`M${shopTotalRow}`).formulas = [[averageRepayment({ channel: "达人", live: "非直播" })]];
shopProductSummary.getRange(`N${shopTotalRow}`).formulas = [[averageRepayment({ channel: "达人", live: "直播" })]];
shopProductSummary.getRange(`P${shopTotalRow}`).formulas = [[averageRepayment({ channel: "店铺账号", live: "非直播" })]];
shopProductSummary.getRange(`R${shopTotalRow}`).formulas = [[averageRepayment({ channel: "店铺账号", live: "直播" })]];
shopProductSummary.getRange(`T${shopTotalRow}`).formulas = [[averageRepayment({ live: "非直播" }, "Y")]];
summaryStyle(shopProductSummary, shopTotalRow, "C");
total(shopProductSummary.getRange(`A${shopTotalRow}:T${shopTotalRow}`));
width(shopProductSummary, "A", 12); width(shopProductSummary, "B", 34); width(shopProductSummary, "D", 16); width(shopProductSummary, "L", 17);
for (const col of ["C", "E", "F", "G", "H", "I", "J", "K", "O", "Q", "S"]) width(shopProductSummary, col, 14);
for (const col of ["M", "N", "P", "R", "T"]) width(shopProductSummary, col, 21);
shopProductSummary.freezePanes.freezeColumns(2);

// Source log.
sources.getRange("A1:G1").values = [["类型", "店铺", "文件", "工作表", "数据行数", "回款字段/口径", "完整路径"]];
header(sources.getRange("A1:G1"));
sources.getRange(`A2:G${data.sources.length + 1}`).values = data.sources.map((row) => [row.type, row.shop, row.name, row.sheet, row.rows, row.revenue_field, row.file]);
width(sources, "A", 18); width(sources, "B", 12); width(sources, "C", 58); width(sources, "D", 28); width(sources, "E", 12); width(sources, "F", 28); width(sources, "G", 76);
sources.getRange(`A1:G${data.sources.length + 1}`).format.wrapText = true;
sources.getRange(`A2:G${data.sources.length + 1}`).format.rowHeight = 34;
sources.freezePanes.freezeRows(1);

// Visible checks.
checks.showGridLines = false;
title(checks, "A1:G1", "数据与计算检查");
checks.getRange("A3:B3").values = [["MODEL STATUS", null]];
checks.getRange("A3:B3").format = { fill: C.dark, font: { bold: true, color: C.white } };
checks.getRange("B3").formulas = [["=IF(COUNTIF(F6:F19,\"FAIL\")=0,\"PASS\",\"FAIL\")"]];
checks.getRange("A5:G5").values = [["Check", "Actual", "Expected", "Difference", "Tolerance", "Status", "Notes"]];
header(checks.getRange("A5:G5"));
const checkData = [
  ["非取消订单均有 Onhold 订单匹配", `=SUMIFS('订单明细'!$Z$2:$Z$${orderEnd},'订单明细'!$Q$2:$Q$${orderEnd},0)`, `=COUNTIF('订单明细'!$Q$2:$Q$${orderEnd},0)`, "=B6-C6", 0, "=IF(ABS(D6)<=E6,\"PASS\",\"FAIL\")", "取消订单允许无 Onhold"],
  ["非取消渠道均有 Onhold SKU 匹配", `=SUMIFS('渠道明细'!$T$2:$T$${channelEnd},'渠道明细'!$Z$2:$Z$${channelEnd},0)`, `=COUNTIF('渠道明细'!$Z$2:$Z$${channelEnd},0)`, "=B7-C7", 0, "=IF(ABS(D7)<=E7,\"PASS\",\"FAIL\")", "取消订单对应渠道允许无 Onhold"],
  ["渠道明细均有产品映射", `=SUM('渠道明细'!$U$2:$U$${channelEnd})`, data.channel_rows.length, "=B8-C8", 0, "=IF(ABS(D8)<=E8,\"PASS\",\"FAIL\")", "SKU ID 匹配 ASIN/商品Id"],
  ["Content Type 均已识别", `=COUNTIF('渠道明细'!$K$2:$K$${channelEnd},"未识别")`, 0, "=B9-C9", 0, "=IF(ABS(D9)<=E9,\"PASS\",\"FAIL\")", "直播 / 非直播映射"],
  ["产品汇总订单数与明细一致", `='按产品汇总'!$B$${productTotalRow}`, `=SUM('订单明细'!$W$2:$W$${orderEnd})`, "=B10-C10", 0, "=IF(ABS(D10)<=E10,\"PASS\",\"FAIL\")", "排除特殊订单"],
  ["产品+店铺订单数与产品汇总一致", `='产品店铺汇总'!$C$${shopTotalRow}`, `='按产品汇总'!$B$${productTotalRow}`, "=B11-C11", 0, "=IF(ABS(D11)<=E11,\"PASS\",\"FAIL\")", "两种视图对账"],
  ["产品汇总销售额与明细一致", `='按产品汇总'!$C$${productTotalRow}`, `=SUM('订单明细'!$X$2:$X$${orderEnd})`, "=B12-C12", 0.001, "=IF(ABS(D12)<=E12,\"PASS\",\"FAIL\")", "单价 + 商品客付税费"],
  ["产品+店铺销售额与产品汇总一致", `='产品店铺汇总'!$D$${shopTotalRow}`, `='按产品汇总'!$C$${productTotalRow}`, "=B13-C13", 0.001, "=IF(ABS(D13)<=E13,\"PASS\",\"FAIL\")", "两种视图对账"],
  ["自然单不存在负数", `=MIN('按产品汇总'!$R$${productStart}:$R$${productTotalRow - 1})`, 0, "=MIN(0,B14)", 0, "=IF(B14>=C14,\"PASS\",\"FAIL\")", "有效总订单减渠道订单"],
  ["订单管理只对应一个美东日期", data.report_dates.length, 1, "=B15-C15", 0, "=IF(ABS(D15)<=E15,\"PASS\",\"FAIL\")", data.report_dates.join(", ")],
  ["平均回款算法参数有效", `=--OR('参数与说明'!$B$4="按Quantity平均",'参数与说明'!$B$4="按平台订单号平均")`, 1, "=B16-C16", 0, "=IF(ABS(D16)<=E16,\"PASS\",\"FAIL\")", "允许随时切换"],
  ["渠道订单数不超过有效总订单", `='按产品汇总'!$I$${productTotalRow}+'按产品汇总'!$J$${productTotalRow}+'按产品汇总'!$N$${productTotalRow}+'按产品汇总'!$P$${productTotalRow}`, `='按产品汇总'!$B$${productTotalRow}`, "=MAX(0,B17-C17)", 0, "=IF(B17<=C17,\"PASS\",\"FAIL\")", "差额为自然单"],
  ["源表不存在未映射产品", `=COUNTIF('订单明细'!$G$2:$G$${orderEnd},"未映射产品")`, 0, "=B18-C18", 0, "=IF(ABS(D18)<=E18,\"PASS\",\"FAIL\")", "新增商品需维护产品映射"],
  ["取消订单状态均为不发货", `=COUNTIFS('订单明细'!$Q$2:$Q$${orderEnd},">0",'订单明细'!$M$2:$M$${orderEnd},"<>不发货")`, 0, "=B19-C19", 0, "=IF(ABS(D19)<=E19,\"PASS\",\"FAIL\")", "取消订单必须标记为不发货"],
];
checks.getRange("A6:G19").values = checkData.map((row) => [row[0], null, typeof row[2] === "number" ? row[2] : null, null, row[4], null, row[6]]);
for (let i = 0; i < checkData.length; i += 1) {
  const row = i + 6;
  for (const [col, index] of [["B", 1], ["C", 2], ["D", 3], ["F", 5]]) {
    const value = checkData[i][index];
    if (typeof value === "string" && value.startsWith("=")) checks.getRange(`${col}${row}`).formulas = [[value]];
    else if (typeof value === "number") checks.getRange(`${col}${row}`).values = [[value]];
  }
}
checks.getRange("B6:E19").format.numberFormat = "0.000";
checks.getRange("F6:F19").conditionalFormats.add("containsText", { text: "PASS", format: { fill: C.green, font: { bold: true, color: "#176B3A" } } });
checks.getRange("F6:F19").conditionalFormats.add("containsText", { text: "FAIL", format: { fill: C.red, font: { bold: true, color: "#A32121" } } });
checks.getRange("B3").conditionalFormats.add("containsText", { text: "PASS", format: { fill: C.green, font: { bold: true, color: "#176B3A" } } });
checks.getRange("B3").conditionalFormats.add("containsText", { text: "FAIL", format: { fill: C.red, font: { bold: true, color: "#A32121" } } });
width(checks, "A", 36); width(checks, "G", 36);
for (const col of ["B", "C", "D", "E", "F"]) width(checks, col, 14);
checks.getRange("A5:G19").format.wrapText = true;
checks.freezePanes.freezeRows(5);

// Finance-model color conventions.
orderDetail.getRange(`G2:G${orderEnd}`).format.font = { color: "#008000" };
channelDetail.getRange(`E2:E${channelEnd}`).format.font = { color: "#008000" };
productSummary.getRange(`B5:S${productTotalRow}`).format.font = { color: C.ink };
shopProductSummary.getRange(`C5:T${shopTotalRow}`).format.font = { color: C.ink };

await fs.mkdir(path.dirname(outputPath), { recursive: true });
await fs.mkdir(previewDir, { recursive: true });

const productInspection = await workbook.inspect({ kind: "table", range: `按产品汇总!A1:S${productTotalRow}`, include: "values,formulas", tableMaxRows: productTotalRow, tableMaxCols: 19, maxChars: 19000 });
const shopInspection = await workbook.inspect({ kind: "table", range: `产品店铺汇总!A1:T${shopTotalRow}`, include: "values,formulas", tableMaxRows: shopTotalRow, tableMaxCols: 20, maxChars: 23000 });
const checkInspection = await workbook.inspect({ kind: "table", range: "Checks!A1:G19", include: "values,formulas", tableMaxRows: 19, tableMaxCols: 7, maxChars: 13000 });
const errors = await workbook.inspect({ kind: "match", searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A", options: { useRegex: true, maxResults: 300 }, summary: "final formula error scan" });

function inspectionRecord(result) {
  const line = result.ndjson.split("\n").find((item) => item.trim().startsWith("{"));
  return JSON.parse(line);
}

function expectedRow(metric, method) {
  const divide = (numerator, denominator) => denominator ? numerator / denominator : 0;
  const suffix = method === "quantity" ? "qty" : "order_count";
  return [
    metric.total_orders, metric.sales, metric.gift, metric.sample, metric.reship, metric.cancel, metric.review,
    metric.creator_nonlive_qty, metric.creator_live_qty, divide(metric.creator_rate_sum, metric.creator_rate_count),
    divide(metric.creator_nonlive_repayment, metric[`creator_nonlive_${suffix}`]),
    divide(metric.creator_live_repayment, metric[`creator_live_${suffix}`]),
    metric.shop_nonlive_qty, divide(metric.shop_nonlive_repayment, metric[`shop_nonlive_${suffix}`]),
    metric.shop_live_qty, divide(metric.shop_live_repayment, metric[`shop_live_${suffix}`]), metric.natural,
    divide(metric.nonlive_repayment, metric[`nonlive_${suffix}`]),
  ];
}

function verifyProductInspection(result, method) {
  const rows = inspectionRecord(result).values.slice(productStart - 1, productTotalRow - 1);
  for (const row of rows) {
    const expected = expectedRow(data.expected_by_product[row[0]], method);
    for (let index = 0; index < expected.length; index += 1) {
      if (Math.abs(Number(row[index + 1] || 0) - Number(expected[index] || 0)) > 1e-7) {
        throw new Error(`QA mismatch (${method}) ${row[0]} column ${index + 2}: ${row[index + 1]} vs ${expected[index]}`);
      }
    }
  }
}

verifyProductInspection(productInspection, "quantity");
params.getRange("B4").values = [["按平台订单号平均"]];
const alternateInspection = await workbook.inspect({ kind: "table", range: `按产品汇总!A1:S${productTotalRow}`, include: "values,formulas", tableMaxRows: productTotalRow, tableMaxCols: 19, maxChars: 19000 });
verifyProductInspection(alternateInspection, "order_count");
params.getRange("B4").values = [["按Quantity平均"]];
const restoredInspection = await workbook.inspect({ kind: "table", range: `按产品汇总!A1:S${productTotalRow}`, include: "values,formulas", tableMaxRows: productTotalRow, tableMaxCols: 19, maxChars: 19000 });
verifyProductInspection(restoredInspection, "quantity");

const renderSpecs = [
  ["按产品汇总", `A1:S${productTotalRow}`], ["产品店铺汇总", `A1:T${shopTotalRow}`], ["参数与说明", "A1:D23"],
  ["产品映射", `A1:E${mappingEnd}`], ["订单明细", "A1:AA24"], ["渠道明细", "A1:Z24"],
  ["Checks", "A1:G19"], ["Sources", `A1:G${data.sources.length + 1}`],
];
for (const [sheetName, range] of renderSpecs) {
  const preview = await workbook.render({ sheetName, range, scale: 1, format: "png" });
  await fs.writeFile(path.join(previewDir, `${sheetName}.png`), new Uint8Array(await preview.arrayBuffer()));
}

const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(outputPath);
await fs.writeFile("qa_inspection.json", JSON.stringify({ product: restoredInspection.ndjson, alternateProduct: alternateInspection.ndjson, shopProduct: shopInspection.ndjson, checks: checkInspection.ndjson, errors: errors.ndjson }, null, 2));
console.log(JSON.stringify({ outputPath, productTotalRow, shopTotalRow, errorScan: errors.ndjson }, null, 2));
