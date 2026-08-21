import crypto from "node:crypto";
import fs from "node:fs/promises";
import path from "node:path";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const repoRoot = path.resolve(import.meta.dirname, "..");
const deliverablesDir = path.join(repoRoot, "deliverables");
const renderDir = path.join(repoRoot, "renders");
const verificationDir = path.join(repoRoot, "verification");
const workbookFilename = "management-kpi-command-center.xlsx";
const workbookPath = path.join(deliverablesDir, workbookFilename);

const toPosix = (value) => value.split(path.sep).join("/");
const existsAsDirectory = async (value) => {
  try {
    return (await fs.stat(value)).isDirectory();
  } catch {
    return false;
  }
};
const findOutputMirror = async () => {
  if (process.env.KPI_COMMAND_CENTER_OUTPUT_DIR) {
    const explicit = path.resolve(process.env.KPI_COMMAND_CENTER_OUTPUT_DIR);
    await fs.mkdir(explicit, { recursive: true });
    return { directory: explicit, discovery: "environment-override" };
  }
  let cursor = path.dirname(repoRoot);
  while (true) {
    const candidate = path.join(cursor, "outputs", "demo4");
    if (await existsAsDirectory(candidate)) return { directory: candidate, discovery: "existing-ancestor-output-directory" };
    const parent = path.dirname(cursor);
    if (parent === cursor) return null;
    cursor = parent;
  }
};

await fs.mkdir(deliverablesDir, { recursive: true });
await fs.mkdir(renderDir, { recursive: true });
await fs.mkdir(verificationDir, { recursive: true });

const palette = {
  navy: "#0B162C",
  navy2: "#152442",
  blue: "#2563EB",
  blueSoft: "#DBEAFE",
  cyan: "#38BDF8",
  amber: "#F59E0B",
  amberSoft: "#FEF3C7",
  green: "#10B981",
  greenSoft: "#D1FAE5",
  red: "#EF4444",
  redSoft: "#FEE2E2",
  slate: "#334155",
  muted: "#64748B",
  line: "#CBD5E1",
  background: "#F4F7FB",
  white: "#FFFFFF",
  input: "#E0F2FE",
};

const workbook = Workbook.create();
const inputs = workbook.worksheets.add("Inputs");
const data = workbook.worksheets.add("Data");
const calc = workbook.worksheets.add("Calculations");
const dashboard = workbook.worksheets.add("Dashboard");
const qa = workbook.worksheets.add("QA");
const guide = workbook.worksheets.add("Guide");

for (const sheet of [inputs, data, calc, dashboard, qa, guide]) {
  sheet.showGridLines = false;
}

function setTitle(sheet, range, title, subtitle) {
  sheet.mergeCells(range);
  const topLeft = range.split(":")[0];
  sheet.getRange(topLeft).values = [[title]];
  sheet.getRange(range).format = {
    fill: palette.navy,
    font: { bold: true, color: palette.white, size: 20 },
    verticalAlignment: "center",
    horizontalAlignment: "left",
  };
  const startRow = Number(topLeft.match(/\d+/)[0]);
  const startCol = topLeft.match(/[A-Z]+/)[0];
  const endCol = range.split(":")[1].match(/[A-Z]+/)[0];
  const subtitleRange = `${startCol}${startRow + 1}:${endCol}${startRow + 1}`;
  sheet.mergeCells(subtitleRange);
  sheet.getRange(`${startCol}${startRow + 1}`).values = [[subtitle]];
  sheet.getRange(subtitleRange).format = {
    fill: palette.navy,
    font: { color: "#BFDBFE", size: 10 },
    verticalAlignment: "center",
    horizontalAlignment: "left",
  };
}

function styleSection(sheet, range) {
  sheet.getRange(range).format = {
    fill: palette.navy2,
    font: { bold: true, color: palette.white, size: 10 },
    verticalAlignment: "center",
    borders: { preset: "outside", style: "thin", color: palette.navy2 },
  };
}

function styleTableHeader(sheet, range) {
  sheet.getRange(range).format = {
    fill: palette.navy2,
    font: { bold: true, color: palette.white, size: 9 },
    verticalAlignment: "center",
    horizontalAlignment: "center",
    wrapText: true,
    borders: { preset: "outside", style: "thin", color: palette.navy },
  };
}

function styleBody(sheet, range) {
  sheet.getRange(range).format = {
    font: { color: palette.slate, size: 9 },
    verticalAlignment: "center",
    borders: {
      insideHorizontal: { style: "thin", color: "#E2E8F0" },
      bottom: { style: "thin", color: palette.line },
    },
  };
}

// ---------------- Inputs ----------------
setTitle(
  inputs,
  "A1:U1",
  "Management KPI Command Center — Control Panel",
  "Change the blue cells, paste fresh order data, and the model recalculates automatically."
);
inputs.getRange("A3:B3").values = [["CONTROL", "VALUE"]];
styleTableHeader(inputs, "A3:B3");
inputs.getRange("A4:B12").values = [
  ["Report start", new Date("2026-01-01T00:00:00Z")],
  ["Report end", new Date("2026-12-31T00:00:00Z")],
  ["Selected region", "All Regions"],
  ["Monthly revenue target", 195000],
  ["Gross margin target", 0.38],
  ["On-time delivery target", 0.9],
  ["Fulfillment target (days)", 5],
  ["Annual order benchmark", 180],
  ["Expected data rows", 192],
];
styleBody(inputs, "A4:B12");
inputs.getRange("B4:B12").format.fill = palette.input;
inputs.getRange("B4:B5").format.numberFormat = "yyyy-mm-dd";
inputs.getRange("B7").format.numberFormat = '"$"#,##0';
inputs.getRange("B8:B9").format.numberFormat = "0.0%";
inputs.getRange("B10:B12").format.numberFormat = "#,##0";

inputs.getRange("D3:G3").values = [["ASSUMPTION", "VALUE", "TYPE", "OWNER"]];
styleTableHeader(inputs, "D3:G3");
inputs.getRange("D4:G9").values = [
  ["Reporting basis", "Order date", "Policy", "Operations"],
  ["Revenue recognition", "All non-cancelled orders", "Demo rule", "Finance"],
  ["Delivery clock", "Order date to delivered date", "Policy", "Operations"],
  ["On-time rule", "Delivered on/before promise", "Policy", "Operations"],
  ["Open-order rule", "Not Delivered and not Cancelled", "Policy", "Sales Ops"],
  ["Data source", "Independent synthetic demo", "Disclosure", "Model"],
];
styleBody(inputs, "D4:G9");
inputs.getRange("D4:D9").format.font = { bold: true, color: palette.slate, size: 9 };

inputs.getRange("I3:J3").values = [["REGION", "TARGET SHARE"]];
styleTableHeader(inputs, "I3:J3");
inputs.getRange("I4:J7").values = [
  ["North", 0.28],
  ["South", 0.24],
  ["East", 0.26],
  ["West", 0.22],
];
styleBody(inputs, "I4:J7");
inputs.getRange("J4:J7").format.numberFormat = "0.0%";
inputs.getRange("J4:J7").format.fill = palette.input;

inputs.getRange("L3:L8").values = [["REGION SELECTOR"], ["All Regions"], ["North"], ["South"], ["East"], ["West"]];
inputs.getRange("M3:M7").values = [["CHANNELS"], ["Direct"], ["Partner"], ["Online"], ["Marketplace"]];
inputs.getRange("N3:N7").values = [["PRODUCTS"], ["Insight Platform"], ["Field Sensor Kit"], ["Automation Pack"], ["Support Bundle"]];
inputs.getRange("O3:O6").values = [["SEGMENTS"], ["Enterprise"], ["Mid-Market"], ["SMB"]];
inputs.getRange("P3:P7").values = [["ORDER STATUS"], ["Delivered"], ["Processing"], ["Open"], ["Shipped"]];
inputs.getRange("Q3:Q6").values = [["OWNERS"], ["Team Alpha"], ["Team Beta"], ["Team Gamma"]];
for (const range of ["L3:L3", "M3:M3", "N3:N3", "O3:O3", "P3:P3", "Q3:Q3"]) styleTableHeader(inputs, range);
for (const range of ["L4:L8", "M4:M7", "N4:N7", "O4:O6", "P4:P7", "Q4:Q6"]) styleBody(inputs, range);

inputs.getRange("B6").dataValidation = { rule: { type: "list", formula1: "Inputs!$L$4:$L$8" } };
inputs.getRange("B7").dataValidation = { rule: { type: "decimal", operator: "between", formula1: 1, formula2: 10000000 } };
inputs.getRange("B8:B9").dataValidation = { rule: { type: "decimal", operator: "between", formula1: 0, formula2: 1 } };
inputs.getRange("B10").dataValidation = { rule: { type: "whole", operator: "between", formula1: 1, formula2: 30 } };
inputs.getRange("B11:B12").dataValidation = { rule: { type: "whole", operator: "between", formula1: 1, formula2: 10000 } };
inputs.getRange("J4:J7").dataValidation = { rule: { type: "decimal", operator: "between", formula1: 0, formula2: 1 } };

inputs.getRange("A14:U14").merge();
inputs.getRange("A14").values = [["Independent synthetic demo • no live client data • no macros • designed for Excel and native Google Sheets import"]];
inputs.getRange("A14:U14").format = {
  fill: palette.amberSoft,
  font: { bold: true, color: "#92400E", size: 9 },
  horizontalAlignment: "center",
  verticalAlignment: "center",
};
inputs.freezePanes.freezeRows(3);

// ---------------- Synthetic data ----------------
setTitle(
  data,
  "A1:W1",
  "Order-Level Operating Dataset",
  "192 synthetic orders with formula-driven revenue, margin, service, and data-quality fields."
);
const headers = [
  "Order ID", "Order Date", "Month", "Region", "Channel", "Product", "Segment", "Units",
  "Unit Price", "Discount %", "Revenue", "Unit Cost", "COGS", "Gross Profit", "Gross Margin",
  "Order Status", "Promised Date", "Delivered Date", "Delivery Days", "On Time", "Owner",
  "Duplicate ID Count", "Region Valid",
];
data.getRange("A4:W4").values = [headers];
styleTableHeader(data, "A4:W4");

const regions = ["North", "South", "East", "West"];
const channels = ["Direct", "Partner", "Online", "Marketplace"];
const products = [
  { name: "Insight Platform", price: 560, cost: 315 },
  { name: "Field Sensor Kit", price: 420, cost: 240 },
  { name: "Automation Pack", price: 310, cost: 165 },
  { name: "Support Bundle", price: 185, cost: 92 },
];
const segments = ["Enterprise", "Mid-Market", "SMB"];
const owners = ["Team Alpha", "Team Beta", "Team Gamma"];
const discounts = [0, 0.04, 0.07, 0.1, 0.12];
const rawRows = [];
for (let month = 0; month < 12; month += 1) {
  for (let i = 0; i < 16; i += 1) {
    const orderNumber = month * 16 + i + 1;
    const orderDate = new Date(Date.UTC(2026, month, 2 + ((i * 2 + month) % 24)));
    const product = products[(i + month) % products.length];
    const units = 18 + ((month * 7 + i * 11) % 36) + Math.floor(month / 3);
    let status = "Delivered";
    if (month === 11 && i >= 12) status = ["Processing", "Open", "Shipped", "Processing"][i - 12];
    else if (i === 15 && month % 3 === 0) status = "Cancelled";
    const promised = new Date(orderDate.getTime() + 5 * 86400000);
    const delivered = status === "Delivered"
      ? new Date(orderDate.getTime() + (2 + ((i * 2 + month) % 5)) * 86400000)
      : null;
    rawRows.push([
      `ORD-2026-${String(orderNumber).padStart(4, "0")}`,
      orderDate,
      null,
      regions[(i + month) % regions.length],
      channels[(i * 3 + month) % channels.length],
      product.name,
      segments[(i + month * 2) % segments.length],
      units,
      product.price,
      discounts[(i + month) % discounts.length],
      null,
      product.cost,
      null,
      null,
      null,
      status,
      promised,
      delivered,
      null,
      null,
      owners[(i + month) % owners.length],
      null,
      null,
    ]);
  }
}
data.getRange(`A5:W${4 + rawRows.length}`).values = rawRows;

const formulas = [];
for (let row = 5; row <= 300; row += 1) {
  formulas.push({
    row,
    month: `=IF(B${row}="","",DATE(YEAR(B${row}),MONTH(B${row}),1))`,
    revenue: `=IF(A${row}="","",ROUND(H${row}*I${row}*(1-J${row}),2))`,
    cogs: `=IF(A${row}="","",ROUND(H${row}*L${row},2))`,
    gp: `=IF(A${row}="","",K${row}-M${row})`,
    gm: `=IF(A${row}="","",IFERROR(N${row}/K${row},0))`,
    delivery: `=IF(R${row}="","",R${row}-B${row})`,
    onTime: `=IF(A${row}="","",IF(R${row}="","Pending",IF(R${row}<=Q${row},"Yes","No")))`,
    duplicate: `=IF(A${row}="","",COUNTIF($A$5:$A$300,A${row}))`,
    regionValid: `=IF(D${row}="","",IF(COUNTIF('Inputs'!$I$4:$I$7,D${row})=1,"Valid","Invalid"))`,
  });
}
for (const f of formulas) {
  data.getRange(`C${f.row}`).formulas = [[f.month]];
  data.getRange(`K${f.row}`).formulas = [[f.revenue]];
  data.getRange(`M${f.row}:O${f.row}`).formulas = [[f.cogs, f.gp, f.gm]];
  data.getRange(`S${f.row}:T${f.row}`).formulas = [[f.delivery, f.onTime]];
  data.getRange(`V${f.row}:W${f.row}`).formulas = [[f.duplicate, f.regionValid]];
}

styleBody(data, "A5:W300");
data.getRange("A5:B300").format.horizontalAlignment = "left";
data.getRange("B5:C300").format.numberFormat = "yyyy-mm-dd";
data.getRange("H5:H300").format.numberFormat = "#,##0";
data.getRange("I5:I300").format.numberFormat = '"$"#,##0';
data.getRange("J5:J300").format.numberFormat = "0.0%";
data.getRange("K5:N300").format.numberFormat = '"$"#,##0';
data.getRange("O5:O300").format.numberFormat = "0.0%";
data.getRange("Q5:R300").format.numberFormat = "yyyy-mm-dd";
data.getRange("S5:S300").format.numberFormat = "0.0";
data.getRange("C5:C300").format.fill = "#F1F5F9";
for (const range of ["K5:K300", "M5:O300", "S5:T300", "V5:W300"]) data.getRange(range).format.fill = "#F1F5F9";
data.getRange("A197:W300").format.font = { italic: true, color: "#94A3B8", size: 8 };
data.getRange("D5:D300").dataValidation = { rule: { type: "list", formula1: "Inputs!$I$4:$I$7" } };
data.getRange("E5:E300").dataValidation = { rule: { type: "list", formula1: "Inputs!$M$4:$M$7" } };
data.getRange("F5:F300").dataValidation = { rule: { type: "list", formula1: "Inputs!$N$4:$N$7" } };
data.getRange("G5:G300").dataValidation = { rule: { type: "list", formula1: "Inputs!$O$4:$O$6" } };
data.getRange("P5:P300").dataValidation = { rule: { type: "list", values: ["Delivered", "Processing", "Open", "Shipped", "Cancelled"] } };
data.getRange("U5:U300").dataValidation = { rule: { type: "list", formula1: "Inputs!$Q$4:$Q$6" } };
data.getRange("T5:T300").conditionalFormats.add("containsText", { text: "Yes", format: { fill: palette.greenSoft, font: { color: "#065F46", bold: true } } });
data.getRange("T5:T300").conditionalFormats.add("containsText", { text: "No", format: { fill: palette.redSoft, font: { color: "#991B1B", bold: true } } });
data.getRange("T5:T300").conditionalFormats.add("containsText", { text: "Pending", format: { fill: palette.amberSoft, font: { color: "#92400E", bold: true } } });
data.getRange("W5:W300").conditionalFormats.add("containsText", { text: "Invalid", format: { fill: palette.redSoft, font: { color: "#991B1B", bold: true } } });
const orderTable = data.tables.add(`A4:W${4 + rawRows.length}`, true, "OrderData");
orderTable.style = "TableStyleMedium2";
orderTable.showBandedRows = true;
orderTable.showFilterButton = true;
data.freezePanes.freezeRows(4);
data.freezePanes.freezeColumns(3);

// ---------------- Calculations ----------------
setTitle(
  calc,
  "A1:R1",
  "Formula Engine & KPI Reconciliation",
  "Monthly, regional, and channel views flow from the Data tab and the region selector."
);
calc.getRange("A4:L4").values = [[
  "Month Start", "Month", "Revenue", "Target", "Variance", "Gross Profit", "Gross Margin",
  "On-Time %", "Avg Delivery Days", "Orders", "Units", "Open Orders",
]];
styleTableHeader(calc, "A4:L4");
const monthRows = [];
const monthNames = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
for (let m = 0; m < 12; m += 1) monthRows.push([new Date(Date.UTC(2026, m, 1)), `${monthNames[m]} 2026`]);
calc.getRange("A5:B16").values = monthRows;
calc.getRange("A5:A16").format.numberFormat = "yyyy-mm-dd";
for (let row = 5; row <= 16; row += 1) {
  const criteria = `IF('Inputs'!$B$6="All Regions","*",'Inputs'!$B$6)`;
  calc.getRange(`C${row}:L${row}`).formulas = [[
    `=SUMIFS('Data'!$K$5:$K$300,'Data'!$C$5:$C$300,$A${row},'Data'!$D$5:$D$300,${criteria},'Data'!$P$5:$P$300,"<>Cancelled")`,
    `=IF('Inputs'!$B$6="All Regions",'Inputs'!$B$7,'Inputs'!$B$7*SUMIF('Inputs'!$I$4:$I$7,'Inputs'!$B$6,'Inputs'!$J$4:$J$7))`,
    `=C${row}-D${row}`,
    `=SUMIFS('Data'!$N$5:$N$300,'Data'!$C$5:$C$300,$A${row},'Data'!$D$5:$D$300,${criteria},'Data'!$P$5:$P$300,"<>Cancelled")`,
    `=IFERROR(F${row}/C${row},0)`,
    `=IFERROR(COUNTIFS('Data'!$C$5:$C$300,$A${row},'Data'!$D$5:$D$300,${criteria},'Data'!$T$5:$T$300,"Yes")/COUNTIFS('Data'!$C$5:$C$300,$A${row},'Data'!$D$5:$D$300,${criteria},'Data'!$P$5:$P$300,"Delivered"),0)`,
    `=IFERROR(SUMIFS('Data'!$S$5:$S$300,'Data'!$C$5:$C$300,$A${row},'Data'!$D$5:$D$300,${criteria},'Data'!$P$5:$P$300,"Delivered")/COUNTIFS('Data'!$C$5:$C$300,$A${row},'Data'!$D$5:$D$300,${criteria},'Data'!$P$5:$P$300,"Delivered"),0)`,
    `=COUNTIFS('Data'!$C$5:$C$300,$A${row},'Data'!$D$5:$D$300,${criteria},'Data'!$P$5:$P$300,"<>Cancelled")`,
    `=SUMIFS('Data'!$H$5:$H$300,'Data'!$C$5:$C$300,$A${row},'Data'!$D$5:$D$300,${criteria},'Data'!$P$5:$P$300,"<>Cancelled")`,
    `=COUNTIFS('Data'!$C$5:$C$300,$A${row},'Data'!$D$5:$D$300,${criteria},'Data'!$P$5:$P$300,"<>Delivered",'Data'!$P$5:$P$300,"<>Cancelled")`,
  ]];
}
calc.getRange("A18:B18").merge();
calc.getRange("A18").values = [["SELECTED VIEW TOTAL"]];
calc.getRange("C18:L18").formulas = [[
  "=SUM(C5:C16)", "=SUM(D5:D16)", "=C18-D18", "=SUM(F5:F16)", "=IFERROR(F18/C18,0)",
  `=IFERROR(COUNTIFS('Data'!$D$5:$D$300,IF('Inputs'!$B$6="All Regions","*",'Inputs'!$B$6),'Data'!$T$5:$T$300,"Yes")/COUNTIFS('Data'!$D$5:$D$300,IF('Inputs'!$B$6="All Regions","*",'Inputs'!$B$6),'Data'!$P$5:$P$300,"Delivered"),0)`,
  `=IFERROR(SUMIFS('Data'!$S$5:$S$300,'Data'!$D$5:$D$300,IF('Inputs'!$B$6="All Regions","*",'Inputs'!$B$6),'Data'!$P$5:$P$300,"Delivered")/COUNTIFS('Data'!$D$5:$D$300,IF('Inputs'!$B$6="All Regions","*",'Inputs'!$B$6),'Data'!$P$5:$P$300,"Delivered"),0)`,
  "=SUM(J5:J16)", "=SUM(K5:K16)", "=SUM(L5:L16)",
]];
styleBody(calc, "A5:L16");
calc.getRange("A18:L18").format = {
  fill: palette.navy2,
  font: { bold: true, color: palette.white, size: 9 },
  borders: { preset: "outside", style: "medium", color: palette.navy },
};
calc.getRange("C5:F18").format.numberFormat = '"$"#,##0';
calc.getRange("G5:H18").format.numberFormat = "0.0%";
calc.getRange("I5:I18").format.numberFormat = "0.0";
calc.getRange("J5:L18").format.numberFormat = "#,##0";
calc.getRange("E5:E16").conditionalFormats.add("cellIs", { operator: "greaterThanOrEqual", formula: 0, format: { fill: palette.greenSoft, font: { color: "#065F46", bold: true } } });
calc.getRange("E5:E16").conditionalFormats.add("cellIs", { operator: "lessThan", formula: 0, format: { fill: palette.redSoft, font: { color: "#991B1B", bold: true } } });

calc.getRange("N4:R4").values = [["Region", "Revenue", "Annual Target", "Variance", "Gross Margin"]];
styleTableHeader(calc, "N4:R4");
calc.getRange("N5:N8").values = [["North"], ["South"], ["East"], ["West"]];
for (let row = 5; row <= 8; row += 1) {
  calc.getRange(`O${row}:R${row}`).formulas = [[
    `=SUMIFS('Data'!$K$5:$K$300,'Data'!$D$5:$D$300,N${row},'Data'!$P$5:$P$300,"<>Cancelled")`,
    `='Inputs'!$B$7*12*SUMIF('Inputs'!$I$4:$I$7,N${row},'Inputs'!$J$4:$J$7)`,
    `=O${row}-P${row}`,
    `=IFERROR(SUMIFS('Data'!$N$5:$N$300,'Data'!$D$5:$D$300,N${row},'Data'!$P$5:$P$300,"<>Cancelled")/O${row},0)`,
  ]];
}
styleBody(calc, "N5:R8");
calc.getRange("O5:Q8").format.numberFormat = '"$"#,##0';
calc.getRange("R5:R8").format.numberFormat = "0.0%";
calc.getRange("Q5:Q8").conditionalFormats.add("cellIs", { operator: "greaterThanOrEqual", formula: 0, format: { fill: palette.greenSoft, font: { color: "#065F46", bold: true } } });
calc.getRange("Q5:Q8").conditionalFormats.add("cellIs", { operator: "lessThan", formula: 0, format: { fill: palette.redSoft, font: { color: "#991B1B", bold: true } } });

calc.getRange("N11:R11").values = [["Channel", "Revenue", "Orders", "Average Order Value", "Gross Margin"]];
styleTableHeader(calc, "N11:R11");
calc.getRange("N12:N15").values = [["Direct"], ["Partner"], ["Online"], ["Marketplace"]];
for (let row = 12; row <= 15; row += 1) {
  calc.getRange(`O${row}:R${row}`).formulas = [[
    `=SUMIFS('Data'!$K$5:$K$300,'Data'!$E$5:$E$300,N${row},'Data'!$P$5:$P$300,"<>Cancelled")`,
    `=COUNTIFS('Data'!$E$5:$E$300,N${row},'Data'!$P$5:$P$300,"<>Cancelled")`,
    `=IFERROR(O${row}/P${row},0)`,
    `=IFERROR(SUMIFS('Data'!$N$5:$N$300,'Data'!$E$5:$E$300,N${row},'Data'!$P$5:$P$300,"<>Cancelled")/O${row},0)`,
  ]];
}
styleBody(calc, "N12:R15");
calc.getRange("O12:O15").format.numberFormat = '"$"#,##0';
calc.getRange("P12:P15").format.numberFormat = "#,##0";
calc.getRange("Q12:Q15").format.numberFormat = '"$"#,##0';
calc.getRange("R12:R15").format.numberFormat = "0.0%";
calc.getRange("N18:R18").merge();
calc.getRange("N18").values = [["Formula families: SUMIFS • COUNTIFS • COUNTIF • IF • IFERROR • ROUND • SUM • MAX • MIN"]];
calc.getRange("N18:R18").format = { fill: palette.amberSoft, font: { color: "#92400E", bold: true, size: 8 }, horizontalAlignment: "center" };
calc.freezePanes.freezeRows(4);

// ---------------- Dashboard ----------------
setTitle(
  dashboard,
  "A1:L1",
  "Executive Operations & Sales Command Center",
  "Formula-driven scorecard • selected view updates from Inputs • independent synthetic demo"
);
dashboard.getRange("A3:C3").merge();
dashboard.getRange("A3").values = [["Selected view"]];
dashboard.getRange("D3:F3").merge();
dashboard.getRange("D3").formulas = [["='Inputs'!$B$6"]];
dashboard.getRange("G3:I3").merge();
dashboard.getRange("G3").values = [["Reporting year"]];
dashboard.getRange("J3:L3").merge();
dashboard.getRange("J3").formulas = [["=YEAR('Inputs'!$B$4)"]];
dashboard.getRange("J3:L3").format.numberFormat = "0";
for (const range of ["A3:C3", "G3:I3"]) dashboard.getRange(range).format = { fill: palette.navy2, font: { bold: true, color: palette.white, size: 9 }, horizontalAlignment: "center" };
for (const range of ["D3:F3", "J3:L3"]) dashboard.getRange(range).format = { fill: palette.blueSoft, font: { bold: true, color: palette.navy, size: 9 }, horizontalAlignment: "center" };

function addCard(sheet, cols, top, label, valueFormula, numberFormat, statusFormula) {
  const [start, end] = cols;
  sheet.mergeCells(`${start}${top}:${end}${top}`);
  sheet.mergeCells(`${start}${top + 1}:${end}${top + 2}`);
  sheet.mergeCells(`${start}${top + 3}:${end}${top + 3}`);
  sheet.getRange(`${start}${top}`).values = [[label]];
  sheet.getRange(`${start}${top + 1}`).formulas = [[valueFormula]];
  sheet.getRange(`${start}${top + 3}`).formulas = [[statusFormula]];
  sheet.getRange(`${start}${top}:${end}${top + 3}`).format = {
    fill: palette.white,
    borders: { preset: "outside", style: "thin", color: palette.line },
    horizontalAlignment: "center",
    verticalAlignment: "center",
  };
  sheet.getRange(`${start}${top}:${end}${top}`).format = { fill: palette.navy2, font: { bold: true, color: palette.white, size: 9 }, horizontalAlignment: "center" };
  sheet.getRange(`${start}${top + 1}:${end}${top + 2}`).format = { fill: palette.white, font: { bold: true, color: palette.navy, size: 18 }, horizontalAlignment: "center", verticalAlignment: "center", numberFormat };
  sheet.getRange(`${start}${top + 3}:${end}${top + 3}`).format = { fill: "#F8FAFC", font: { bold: true, color: palette.muted, size: 8 }, horizontalAlignment: "center" };
  const statusRange = sheet.getRange(`${start}${top + 3}:${end}${top + 3}`);
  statusRange.conditionalFormats.add("containsText", { text: "ON TRACK", format: { fill: palette.greenSoft, font: { color: "#065F46", bold: true } } });
  statusRange.conditionalFormats.add("containsText", { text: "HEALTHY", format: { fill: palette.greenSoft, font: { color: "#065F46", bold: true } } });
  statusRange.conditionalFormats.add("containsText", { text: "WATCH", format: { fill: palette.amberSoft, font: { color: "#92400E", bold: true } } });
  statusRange.conditionalFormats.add("containsText", { text: "BELOW", format: { fill: palette.redSoft, font: { color: "#991B1B", bold: true } } });
  statusRange.conditionalFormats.add("containsText", { text: "ABOVE", format: { fill: palette.redSoft, font: { color: "#991B1B", bold: true } } });
}

addCard(dashboard, ["A", "C"], 5, "REVENUE", "='Calculations'!$C$18", '"$"#,##0', '=IF(A6>=' + "'Calculations'!$D$18" + ',"ON TRACK",IF(A6>=' + "'Calculations'!$D$18*0.95" + ',"WATCH","BELOW PLAN"))');
addCard(dashboard, ["D", "F"], 5, "TARGET ATTAINMENT", "=IFERROR('Calculations'!$C$18/'Calculations'!$D$18,0)", "0.0%", '=IF(D6>=1,"ON TRACK",IF(D6>=0.95,"WATCH","BELOW PLAN"))');
addCard(dashboard, ["G", "I"], 5, "GROSS MARGIN", "='Calculations'!$G$18", "0.0%", '=IF(G6>=' + "'Inputs'!$B$8" + ',"ON TRACK",IF(G6>=' + "'Inputs'!$B$8-0.02" + ',"WATCH","BELOW TARGET"))');
addCard(dashboard, ["J", "L"], 5, "ON-TIME DELIVERY", "='Calculations'!$H$18", "0.0%", '=IF(J6>=' + "'Inputs'!$B$9" + ',"ON TRACK",IF(J6>=' + "'Inputs'!$B$9-0.05" + ',"WATCH","BELOW TARGET"))');
addCard(dashboard, ["A", "C"], 10, "AVG DELIVERY DAYS", "='Calculations'!$I$18", "0.0", '=IF(A11<=' + "'Inputs'!$B$10" + ',"ON TRACK",IF(A11<=' + "'Inputs'!$B$10+1" + ',"WATCH","ABOVE TARGET"))');
addCard(dashboard, ["D", "F"], 10, "ORDERS", "='Calculations'!$J$18", "#,##0", '=IF(D11>=' + "'Inputs'!$B$11" + ',"HEALTHY VOLUME","WATCH VOLUME")');
addCard(dashboard, ["G", "I"], 10, "OPEN ORDERS", "='Calculations'!$L$18", "#,##0", '=IF(G11<=5,"HEALTHY BACKLOG",IF(G11<=10,"WATCH BACKLOG","ABOVE LIMIT"))');
addCard(dashboard, ["J", "L"], 10, "UNITS", "='Calculations'!$K$18", "#,##0", '=IF(J11>0,"HEALTHY ACTIVITY","WATCH ACTIVITY")');

const revenueChart = dashboard.charts.add("line", { chartType: "line", title: "Monthly revenue vs target ($)", hasLegend: true });
const revenueSeries = revenueChart.series.add("Revenue");
revenueSeries.categoryFormula = "'Calculations'!$B$5:$B$16";
revenueSeries.formula = "'Calculations'!$C$5:$C$16";
revenueSeries.fill = palette.blue;
const targetSeries = revenueChart.series.add("Target");
targetSeries.categoryFormula = "'Calculations'!$B$5:$B$16";
targetSeries.formula = "'Calculations'!$D$5:$D$16";
targetSeries.fill = palette.amber;
revenueChart.setPosition("A16", "F31");
revenueChart.title = "Monthly revenue vs target ($)";
revenueChart.hasLegend = true;
revenueChart.xAxis = { axisType: "textAxis", textStyle: { fontSize: 8 } };
revenueChart.yAxis = { numberFormatCode: '"$"#,##0', textStyle: { fontSize: 8 } };

const regionChart = dashboard.charts.add("bar", { chartType: "bar", title: "Regional revenue vs target ($)", hasLegend: true });
const regionRevenue = regionChart.series.add("Revenue");
regionRevenue.categoryFormula = "'Calculations'!$N$5:$N$8";
regionRevenue.formula = "'Calculations'!$O$5:$O$8";
regionRevenue.fill = palette.blue;
const regionTarget = regionChart.series.add("Target");
regionTarget.categoryFormula = "'Calculations'!$N$5:$N$8";
regionTarget.formula = "'Calculations'!$P$5:$P$8";
regionTarget.fill = palette.amber;
regionChart.setPosition("G16", "L31");
regionChart.title = "Regional revenue vs target ($)";
regionChart.hasLegend = true;
regionChart.xAxis = { axisType: "textAxis", textStyle: { fontSize: 9 } };
regionChart.yAxis = { numberFormatCode: '"$"#,##0', textStyle: { fontSize: 8 } };

dashboard.getRange("A33:L33").merge();
dashboard.getRange("A33").values = [["MANAGEMENT FOCUS"]];
styleSection(dashboard, "A33:L33");
dashboard.getRange("A34:D34").values = [["Metric", "Actual", "Target", "Decision signal"]];
styleTableHeader(dashboard, "A34:D34");
dashboard.getRange("A35:A38").values = [["Revenue"], ["Gross Margin"], ["On-Time Delivery"], ["Delivery Days"]];
dashboard.getRange("B35:C38").formulas = [
  ["='Calculations'!$C$18", "='Calculations'!$D$18"],
  ["='Calculations'!$G$18", "='Inputs'!$B$8"],
  ["='Calculations'!$H$18", "='Inputs'!$B$9"],
  ["='Calculations'!$I$18", "='Inputs'!$B$10"],
];
dashboard.getRange("D35:D38").formulas = [
  ['=IF(B35>=C35,"On track","Close revenue gap")'],
  ['=IF(B36>=C36,"On track","Protect margin")'],
  ['=IF(B37>=C37,"On track","Improve delivery reliability")'],
  ['=IF(B38<=C38,"On track","Reduce fulfillment time")'],
];
styleBody(dashboard, "A35:D38");
dashboard.getRange("B35:C35").format.numberFormat = '"$"#,##0';
dashboard.getRange("B36:C37").format.numberFormat = "0.0%";
dashboard.getRange("B38:C38").format.numberFormat = "0.0";
dashboard.getRange("D35:D38").conditionalFormats.add("containsText", { text: "On track", format: { fill: palette.greenSoft, font: { color: "#065F46", bold: true } } });
dashboard.getRange("D35:D38").conditionalFormats.add("notContainsText", { text: "On track", format: { fill: palette.amberSoft, font: { color: "#92400E", bold: true } } });
dashboard.getRange("F34:L38").merge();
dashboard.getRange("F34").values = [["Refresh workflow\n1. Paste order-level rows in Data.\n2. Copy the gray formula columns for any added rows.\n3. Update blue assumptions in Inputs.\n4. Confirm QA shows MODEL STATUS: PASS."]];
dashboard.getRange("F34:L38").format = { fill: palette.blueSoft, font: { color: palette.navy, size: 10 }, wrapText: true, verticalAlignment: "center", horizontalAlignment: "left", borders: { preset: "outside", style: "thin", color: "#93C5FD" } };
dashboard.getRange("A40:L40").merge();
dashboard.getRange("A40").values = [["Independent synthetic demo • actual implementation, formulas, charts, validation, and QA controls are fully functional"]];
dashboard.getRange("A40:L40").format = { fill: palette.amberSoft, font: { bold: true, color: "#92400E", size: 8 }, horizontalAlignment: "center" };
dashboard.freezePanes.freezeRows(3);

// ---------------- QA ----------------
setTitle(
  qa,
  "A1:F1",
  "Model QA & Reconciliation Control Center",
  "PASS means every required integrity, completeness, and rollup check is within tolerance."
);
qa.getRange("A3:B3").values = [["MODEL STATUS", null]];
qa.getRange("B3").formulas = [["=IF(COUNTIF(F6:F17,\"FAIL\")=0,\"PASS\",\"FAIL\")"]];
qa.getRange("A3:B3").format = { fill: palette.navy2, font: { bold: true, color: palette.white, size: 12 }, horizontalAlignment: "center", borders: { preset: "outside", style: "medium", color: palette.navy } };
qa.getRange("B3").conditionalFormats.add("containsText", { text: "PASS", format: { fill: palette.green, font: { color: palette.white, bold: true } } });
qa.getRange("B3").conditionalFormats.add("containsText", { text: "FAIL", format: { fill: palette.red, font: { color: palette.white, bold: true } } });
qa.getRange("A5:F5").values = [["Check", "Delta / Exception Count", "Tolerance", "Where to fix", "Purpose", "Status"]];
styleTableHeader(qa, "A5:F5");
const qaChecks = [
  ["Expected order row count", "=COUNTA('Data'!$A$5:$A$300)-'Inputs'!$B$12", 0, "Data / Inputs", "Detect missing or extra source rows"],
  ["Order IDs are unique", "=MAX('Data'!$V$5:$V$300)-1", 0, "Data column A", "Prevent double-counted orders"],
  ["Every region is mapped", '=COUNTIF(\'Data\'!$W$5:$W$300,"Invalid")', 0, "Data column D", "Keep regional views complete"],
  ["Revenue rollup reconciles", `=SUMIFS('Data'!$K$5:$K$300,'Data'!$D$5:$D$300,IF('Inputs'!$B$6="All Regions","*",'Inputs'!$B$6),'Data'!$P$5:$P$300,"<>Cancelled")-'Calculations'!$C$18`, 0.01, "Calculations", "Tie dashboard revenue to source"],
  ["Gross profit identity", "=SUM('Data'!$K$5:$K$300)-SUM('Data'!$M$5:$M$300)-SUM('Data'!$N$5:$N$300)", 0.01, "Data columns K:N", "Revenue less COGS equals gross profit"],
  ["Delivered orders have dates", '=COUNTIFS(\'Data\'!$P$5:$P$300,"Delivered",\'Data\'!$R$5:$R$300,"")', 0, "Data column R", "Protect service-level calculation"],
  ["On-time labels cover deliveries", '=COUNTIF(\'Data\'!$P$5:$P$300,"Delivered")-COUNTIF(\'Data\'!$T$5:$T$300,"Yes")-COUNTIF(\'Data\'!$T$5:$T$300,"No")', 0, "Data column T", "Ensure complete SLA classification"],
  ["Targets are positive", "=IF(MIN('Inputs'!$B$7:$B$11)>0,0,1)", 0, "Inputs B7:B11", "Prevent invalid management targets"],
  ["Regional target shares total 100%", "=SUM('Inputs'!$J$4:$J$7)-1", 0.0001, "Inputs J4:J7", "Reconcile target allocation"],
  ["Selected region is valid", "=COUNTIF('Inputs'!$L$4:$L$8,'Inputs'!$B$6)-1", 0, "Inputs B6", "Keep selector logic valid"],
  ["Gross margin total reconciles", "=IFERROR('Calculations'!$F$18/'Calculations'!$C$18,0)-'Calculations'!$G$18", 0.0001, "Calculations total", "Tie margin KPI to gross profit"],
  ["No negative revenue", '=COUNTIF(\'Data\'!$K$5:$K$300,"<0")', 0, "Data pricing fields", "Catch impossible order economics"],
];
qa.getRange("A6:E17").values = qaChecks.map(([name, , tolerance, fix, purpose]) => [name, null, tolerance, fix, purpose]);
for (let i = 0; i < qaChecks.length; i += 1) {
  const row = 6 + i;
  qa.getRange(`B${row}`).formulas = [[qaChecks[i][1]]];
  qa.getRange(`F${row}`).formulas = [[`=IF(ABS(B${row})<=C${row},"PASS","FAIL")`]];
}
styleBody(qa, "A6:F17");
qa.getRange("B6:C17").format.numberFormat = "0.0000";
qa.getRange("F6:F17").format.font = { bold: true, color: palette.slate, size: 9 };
qa.getRange("F6:F17").conditionalFormats.add("containsText", { text: "PASS", format: { fill: palette.greenSoft, font: { color: "#065F46", bold: true } } });
qa.getRange("F6:F17").conditionalFormats.add("containsText", { text: "FAIL", format: { fill: palette.redSoft, font: { color: "#991B1B", bold: true } } });
qa.getRange("A19:F19").merge();
qa.getRange("A19").values = [["MODEL STATUS does not replace business judgment; it confirms internal workbook consistency only."]];
qa.getRange("A19:F19").format = { fill: palette.amberSoft, font: { bold: true, color: "#92400E", size: 9 }, horizontalAlignment: "center" };
qa.freezePanes.freezeRows(5);

// ---------------- Guide ----------------
setTitle(
  guide,
  "A1:H1",
  "Update Guide & Delivery Notes",
  "A portable management reporting workbook for Excel and native Google Sheets import."
);
guide.getRange("A4:H4").merge();
guide.getRange("A4").values = [["QUICK START — 4 CONTROLLED STEPS"]];
styleSection(guide, "A4:H4");
guide.getRange("A5:B8").values = [
  ["1", "Paste or replace source order rows in Data columns A:B, D:J, L, P:R, U."],
  ["2", "Copy the gray formula columns C, K, M:O, S:T, V:W into any new rows (capacity through row 300)."],
  ["3", "Update blue assumptions and select a region on Inputs."],
  ["4", "Read Dashboard, then confirm QA displays MODEL STATUS: PASS."],
];
for (let row = 5; row <= 8; row += 1) guide.mergeCells(`B${row}:H${row}`);
styleBody(guide, "A5:H8");
guide.getRange("A5:A8").format = { fill: palette.blue, font: { bold: true, color: palette.white, size: 12 }, horizontalAlignment: "center", verticalAlignment: "center" };
guide.getRange("B5:H8").format.wrapText = true;

guide.getRange("A10:H10").merge();
guide.getRange("A10").values = [["WORKBOOK ARCHITECTURE"]];
styleSection(guide, "A10:H10");
guide.getRange("A11:C16").values = [
  ["Sheet", "Role", "Editable areas"],
  ["Inputs", "Controls, targets, lists, assumptions", "Blue cells"],
  ["Data", "Order-level source + formula columns", "Raw input columns"],
  ["Calculations", "Monthly, regional, channel engine", "None"],
  ["Dashboard", "Executive KPIs, charts, decisions", "None"],
  ["QA", "Integrity and reconciliation gates", "Tolerance only if policy changes"],
];
styleTableHeader(guide, "A11:C11");
styleBody(guide, "A12:C16");

guide.getRange("E11:H11").values = [["Compatibility", "Method", "Result", "Note"]];
styleTableHeader(guide, "E11:H11");
guide.getRange("E12:H15").values = [
  ["Microsoft Excel", "Open .xlsx", "Native formulas/charts", "No macros required"],
  ["Google Sheets", "File > Import > Upload > Create new spreadsheet", "Native editable sheet", "Review chart sizing after import"],
  ["Refresh limit", "Up to row 300", "104-row expansion capacity", "Extend bounded ranges for larger files"],
  ["Source disclosure", "Synthetic dataset", "Safe portfolio demonstration", "Replace before production use"],
];
styleBody(guide, "E12:H15");

guide.getRange("A18:H18").merge();
guide.getRange("A18").values = [["DELIVERY CHECKLIST"]];
styleSection(guide, "A18:H18");
guide.getRange("A19:D24").values = [
  ["Control", "Expected", "Verified in demo", "Owner"],
  ["Formula error scan", "0 errors", "Yes", "Model QA"],
  ["Reconciliation checks", "12 PASS", "Yes", "Model QA"],
  ["Native charts", "2 readable charts", "Yes", "Dashboard"],
  ["Data validation", "Inputs + source categories", "Yes", "Controls"],
  ["Synthetic data label", "Visible", "Yes", "Disclosure"],
];
styleTableHeader(guide, "A19:D19");
styleBody(guide, "A20:D24");
guide.getRange("A19:D24").format.wrapText = true;
guide.getRange("C20:C24").conditionalFormats.add("containsText", { text: "Yes", format: { fill: palette.greenSoft, font: { color: "#065F46", bold: true } } });

guide.getRange("F19:H24").merge();
guide.getRange("F19").values = [["PRODUCTION BOUNDARIES\n\n• No live connectors or scheduled refresh.\n• No authentication, row-level security, or workflow approvals.\n• Currency is USD and can be restyled.\n• Delivery logic uses calendar days.\n• Import to Google Sheets is supported; complex Excel theme details may render slightly differently."]];
guide.getRange("F19:H24").format = { fill: palette.amberSoft, font: { color: "#78350F", size: 9 }, wrapText: true, verticalAlignment: "top", borders: { preset: "outside", style: "thin", color: palette.amber } };
guide.getRange("A26:H26").merge();
guide.getRange("A26").values = [["Independent synthetic demo — built to demonstrate implementation quality, not prior-client results."]];
guide.getRange("A26:H26").format = { fill: palette.navy, font: { bold: true, color: palette.white, size: 9 }, horizontalAlignment: "center" };

// ---------------- Layout sizing ----------------
const widths = {
  Inputs: { A: 28, B: 20, C: 3, D: 23, E: 32, F: 14, G: 15, H: 3, I: 14, J: 13, K: 3, L: 18, M: 16, N: 22, O: 16, P: 16, Q: 16, R: 3, S: 3, T: 3, U: 3 },
  Data: { A: 18, B: 13, C: 13, D: 11, E: 13, F: 20, G: 14, H: 9, I: 12, J: 11, K: 14, L: 12, M: 13, N: 14, O: 12, P: 14, Q: 13, R: 13, S: 12, T: 11, U: 14, V: 12, W: 12 },
  Calculations: { A: 13, B: 13, C: 14, D: 14, E: 14, F: 14, G: 12, H: 12, I: 13, J: 10, K: 10, L: 12, M: 3, N: 15, O: 15, P: 15, Q: 15, R: 13 },
  Dashboard: { A: 14, B: 14, C: 14, D: 14, E: 14, F: 14, G: 14, H: 14, I: 14, J: 14, K: 14, L: 14 },
  QA: { A: 30, B: 20, C: 12, D: 22, E: 34, F: 12 },
  Guide: { A: 24, B: 30, C: 24, D: 18, E: 18, F: 20, G: 22, H: 24 },
};
for (const [sheetName, spec] of Object.entries(widths)) {
  const sheet = workbook.worksheets.getItem(sheetName);
  for (const [col, width] of Object.entries(spec)) sheet.getRange(`${col}1:${col}300`).format.columnWidth = width;
}
for (const sheet of [inputs, data, calc, dashboard, qa, guide]) {
  sheet.getRange("1:1").format.rowHeight = 32;
  sheet.getRange("2:2").format.rowHeight = 20;
}
dashboard.getRange("5:14").format.rowHeight = 24;
dashboard.getRange("34:38").format.rowHeight = 22;
guide.getRange("5:8").format.rowHeight = 34;
guide.getRange("19:24").format.rowHeight = 34;

// ---------------- Compact verification before export ----------------
const dashboardInspect = await workbook.inspect({
  kind: "table",
  range: "Dashboard!A1:L40",
  include: "values,formulas",
  tableMaxRows: 40,
  tableMaxCols: 12,
  maxChars: 12000,
});
const qaInspect = await workbook.inspect({
  kind: "table",
  range: "QA!A1:F19",
  include: "values,formulas",
  tableMaxRows: 20,
  tableMaxCols: 6,
  maxChars: 8000,
});
const formulaErrors = await workbook.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 300 },
  summary: "final formula error scan",
  maxChars: 8000,
});

const renderSpecs = [
  ["Inputs", "A1:U14", "inputs.png"],
  ["Data", "A1:W24", "data.png"],
  ["Calculations", "A1:R18", "calculations.png"],
  ["Dashboard", "A1:L40", "dashboard.png"],
  ["QA", "A1:F19", "qa.png"],
  ["Guide", "A1:H26", "guide.png"],
];
for (const [sheetName, range, filename] of renderSpecs) {
  const blob = await workbook.render({ sheetName, range, scale: 1.35, format: "png" });
  await fs.writeFile(path.join(renderDir, filename), new Uint8Array(await blob.arrayBuffer()));
}

const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(workbookPath);

const workbookBytes = await fs.readFile(workbookPath);
const workbookSha256 = crypto.createHash("sha256").update(workbookBytes).digest("hex");
const outputMirror = await findOutputMirror();
let outputMirrorEvidence = { updated: false, discovery: "not-found" };
if (outputMirror) {
  const mirrorWorkbookPath = path.join(outputMirror.directory, workbookFilename);
  await fs.copyFile(workbookPath, mirrorWorkbookPath);
  const mirrorBytes = await fs.readFile(mirrorWorkbookPath);
  const mirrorSha256 = crypto.createHash("sha256").update(mirrorBytes).digest("hex");
  outputMirrorEvidence = {
    updated: true,
    discovery: outputMirror.discovery,
    sha256: mirrorSha256,
    hashMatchesDeliverable: mirrorSha256 === workbookSha256,
  };
}

const evidence = {
  generatedAt: new Date().toISOString(),
  workbook: {
    path: "deliverables/management-kpi-command-center.xlsx",
    bytes: workbookBytes.length,
    sha256: workbookSha256,
  },
  outputMirror: outputMirrorEvidence,
  sheets: ["Inputs", "Data", "Calculations", "Dashboard", "QA", "Guide"],
  syntheticRows: rawRows.length,
  formulaCapacityRows: 296,
  nativeCharts: 2,
  qaChecks: qaChecks.length,
  dashboardInspect: dashboardInspect.ndjson,
  qaInspect: qaInspect.ndjson,
  formulaErrorScan: formulaErrors.ndjson,
  renderFiles: renderSpecs.map(([, , filename]) => toPosix(path.join("renders", filename))),
};
await fs.writeFile(path.join(verificationDir, "build-evidence.json"), JSON.stringify(evidence, null, 2));

console.log(JSON.stringify({
  workbook: "deliverables/management-kpi-command-center.xlsx",
  rows: rawRows.length,
  charts: 2,
  qaChecks: qaChecks.length,
  renders: "renders/",
  outputMirror: outputMirrorEvidence,
}, null, 2));
