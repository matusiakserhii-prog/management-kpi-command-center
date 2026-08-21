import crypto from "node:crypto";
import fs from "node:fs/promises";
import path from "node:path";
import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";

const repoRoot = path.resolve(import.meta.dirname, "..");
const workbookFilename = "management-kpi-command-center.xlsx";
const workbookPath = process.env.KPI_COMMAND_CENTER_WORKBOOK
  ? path.resolve(process.env.KPI_COMMAND_CENTER_WORKBOOK)
  : path.join(repoRoot, "deliverables", workbookFilename);
const evidencePath = path.join(repoRoot, "verification", "verification-summary.json");

const toPosix = (value) => value.split(path.sep).join("/");
const displayPath = (value) => {
  const relative = path.relative(repoRoot, value);
  return relative && !relative.startsWith("..") && !path.isAbsolute(relative)
    ? toPosix(relative)
    : "external-workbook-override";
};
const existsAsDirectory = async (value) => {
  try {
    return (await fs.stat(value)).isDirectory();
  } catch {
    return false;
  }
};
const findOutputMirror = async () => {
  if (process.env.KPI_COMMAND_CENTER_OUTPUT_DIR) {
    return { directory: path.resolve(process.env.KPI_COMMAND_CENTER_OUTPUT_DIR), discovery: "environment-override" };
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

const blob = await FileBlob.load(workbookPath);
const workbook = await SpreadsheetFile.importXlsx(blob);

const expectedSheets = ["Inputs", "Data", "Calculations", "Dashboard", "QA", "Guide"];
const actualSheets = workbook.worksheets.items.map((sheet) => sheet.name);
const missingSheets = expectedSheets.filter((name) => !actualSheets.includes(name));

const dashboard = workbook.worksheets.getItem("Dashboard");
const qa = workbook.worksheets.getItem("QA");
const data = workbook.worksheets.getItem("Data");
const calc = workbook.worksheets.getItem("Calculations");

const modelStatus = qa.getRange("B3").values[0][0];
const qaStatuses = qa.getRange("F6:F17").values.flat();
const qaPassCount = qaStatuses.filter((value) => value === "PASS").length;
const metrics = {
  sourceRows: data.getRange("A5:A300").values.flat().filter((value) => value !== null && value !== "").length,
  revenue: dashboard.getRange("A6").values[0][0],
  targetAttainment: dashboard.getRange("D6").values[0][0],
  grossMargin: dashboard.getRange("G6").values[0][0],
  onTimeDelivery: dashboard.getRange("J6").values[0][0],
  averageDeliveryDays: dashboard.getRange("A11").values[0][0],
  orders: dashboard.getRange("D11").values[0][0],
  openOrders: dashboard.getRange("G11").values[0][0],
  units: dashboard.getRange("J11").values[0][0],
};

const formulaCells = ["C5", "K5", "M5", "N5", "O5", "S5", "T5", "V5", "W5"];
const formulaEvidence = Object.fromEntries(formulaCells.map((cell) => [cell, data.getRange(cell).formulas[0][0]]));
const calcFormulas = Object.fromEntries(["C5", "D5", "G18", "H18", "I18"].map((cell) => [cell, calc.getRange(cell).formulas[0][0]]));

const errorScan = await workbook.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 300 },
  summary: "post-export formula error scan",
  maxChars: 5000,
});

const stat = await fs.stat(workbookPath);
const bytes = await fs.readFile(workbookPath);
const sha256 = crypto.createHash("sha256").update(bytes).digest("hex");
const outputMirror = await findOutputMirror();
let outputMirrorEvidence = { present: false, discovery: "not-found", hashMatchesDeliverable: true };
if (outputMirror) {
  const mirrorWorkbookPath = path.join(outputMirror.directory, workbookFilename);
  try {
    const mirrorBytes = await fs.readFile(mirrorWorkbookPath);
    const mirrorSha256 = crypto.createHash("sha256").update(mirrorBytes).digest("hex");
    outputMirrorEvidence = {
      present: true,
      discovery: outputMirror.discovery,
      sha256: mirrorSha256,
      hashMatchesDeliverable: mirrorSha256 === sha256,
    };
  } catch {
    outputMirrorEvidence = { present: false, discovery: outputMirror.discovery, hashMatchesDeliverable: false };
  }
}
const checks = {
  expectedSheetsPresent: missingSheets.length === 0,
  modelStatusPass: modelStatus === "PASS",
  allQaChecksPass: qaPassCount === 12,
  nativeChartsPresent: dashboard.charts.items.length === 2,
  syntheticSourceRows: metrics.sourceRows === 192,
  nonCancelledOrderCount: metrics.orders === 188,
  formulaColumnsPresent: Object.values(formulaEvidence).every((formula) => typeof formula === "string" && formula.startsWith("=")),
  calculationFormulasPresent: Object.values(calcFormulas).every((formula) => typeof formula === "string" && formula.startsWith("=")),
  noFormulaErrors: /matched 0 entries/i.test(errorScan.ndjson),
  outputMirrorHashMatches: outputMirrorEvidence.hashMatchesDeliverable,
};

const result = {
  verifiedAt: new Date().toISOString(),
  workbookPath: displayPath(workbookPath),
  fileSizeBytes: stat.size,
  sha256,
  outputMirror: outputMirrorEvidence,
  sheets: actualSheets,
  metrics,
  modelStatus,
  qaPassCount,
  nativeChartCount: dashboard.charts.items.length,
  formulaEvidence,
  calculationFormulaEvidence: calcFormulas,
  errorScan: errorScan.ndjson,
  checks,
  allChecksPass: Object.values(checks).every(Boolean),
};

await fs.mkdir(path.dirname(evidencePath), { recursive: true });
await fs.writeFile(evidencePath, JSON.stringify(result, null, 2));
console.log(JSON.stringify(result, null, 2));

if (!result.allChecksPass) process.exitCode = 1;
