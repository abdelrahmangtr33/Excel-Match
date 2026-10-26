import { createRequire } from "module";
import fs from "fs";
import path from "path";
import { fileURLToPath } from "url";

const require = createRequire(import.meta.url);
const ExcelJS = require("../vendor/exceljs.min.js");
const ExcelFill = require("../engine.js");

const here = path.dirname(fileURLToPath(import.meta.url));
const runDir = path.join(here, "..", "..", "tests", "synthetic", "run");
const targetPath = path.join(runDir, "target.xlsx");
const index = JSON.parse(fs.readFileSync(path.join(runDir, "index.json"), "utf8"));

const EXPECTED = {
  "T-001": ["HIGH", "AMA-SP-PS-Hange-Unistrut-Support: Hanger"],
  "T-002": ["HIGH", "ABT_WF_PA_BallValve_PRAHER.0001: ME-PA-BallValve63mm"],
  "T-003": ["HIGH", "AMA-PD-PC-Reducer - PVC - Sch 40 - DWV: Standard"],
  "T-004": ["HIGH", "Floor Finish - Granite: Standard"],
  "T-005": ["NO_MATCH", null],
  "T-006": ["NO_MATCH", null],
  "T-007": ["AMBIGUOUS", null],
  "T-008": ["MEDIUM", "Air Diffuser - Square: Standard"],
  "T-009": ["HIGH", "ABT_WF_CA_Casework 32: Casework 32"],
};
const TGT_HEADERS = ["Element ID", "Family and Type", "Extra Notes", "Category",
  "AMA_AirSupplyValue", "AMA_BIM_Tag", "AMA_ElementID",
  "AMA_AssetCode", "AMA_Activity_ID", "AMA_ContractCode", "AMA_Planning_Zone"];
const col = name => TGT_HEADERS.indexOf(name) + 1;

const failures = [];
function check(name, cond, detail = "") {
  console.log((cond ? "PASS " : "FAIL ") + name + (!cond && detail ? " — " + detail : ""));
  if (!cond) failures.push(name);
}

const buf = fs.readFileSync(targetPath);
const { report, buffer } = await ExcelFill.fillWorkbook(ExcelJS, buf, index, {});

const outWb = new ExcelJS.Workbook();
await outWb.xlsx.load(buffer);
const ws = outWb.getWorksheet("Target Sheet");
const text = (row, name) => ExcelFill.cellText(ws.getCell(row, col(name)).value);

const byId = {};
for (const res of report.results) byId[text(res.row, "Element ID")] = res;

for (const [tid, [tier, fam]] of Object.entries(EXPECTED)) {
  const res = byId[tid];
  let ok = res && res.tier === tier;
  if (fam && res) {
    const rec = index.families[res.record_id || ""];
    ok = ok && rec && rec.family_and_type_raw === fam;
  }
  check(`${tid} tier=${tier}`, ok,
    res ? `got ${res.tier} -> ${(index.families[res.record_id] || {}).family_and_type_raw}` : "missing");
}

const r1 = byId["T-001"];
check("constants on all rows",
  report.results.every(r => text(r.row, "AMA_AirSupplyValue") === "N/A"));
check("tag generated", text(r1.row, "AMA_BIM_Tag") === "SPW-HS-T-001", text(r1.row, "AMA_BIM_Tag"));
check("AMA_ElementID blank", text(r1.row, "AMA_ElementID") === "");
check("activity id NOT copied", text(r1.row, "AMA_Activity_ID") === "");
check("asset code N/A", text(r1.row, "AMA_AssetCode") === "N/A");
check("zone blank", text(r1.row, "AMA_Planning_Zone") === "");
check("contract code blank", text(r1.row, "AMA_ContractCode") === "");
check("NO_MATCH row no tag", text(byId["T-005"].row, "AMA_BIM_Tag") === "");
check("AMBIGUOUS row no tag", text(byId["T-007"].row, "AMA_BIM_Tag") === "");
check("MEDIUM filled + flagged",
  text(byId["T-008"].row, "AMA_AssetCode") === "N/A" && report.medium === 1);
check("identifier unchanged", text(r1.row, "Family and Type") === "AMA-SP-PS-C-CLAMP: Hanger");
check("validation clean", report.validation_errors.length === 0,
  JSON.stringify(report.validation_errors.slice(0, 5)));

fs.writeFileSync(path.join(runDir, "web_filled.xlsx"), Buffer.from(buffer));
console.log("");
if (failures.length) {
  console.log(`فشل ${failures.length} اختبار في نسخة الويب`);
  process.exit(1);
}
console.log("محرك الويب نجح في كل الاختبارات");
