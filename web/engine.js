/* ExcelFill web engine — JS port of scripts/matchers.py + fill_engine.py + validate.py
 * Works in the browser (window.ExcelFill) and in Node (module.exports) for tests.
 * Reads ONLY the precomputed index JSON; never invents values.
 */
(function (root, factory) {
  if (typeof module !== "undefined" && module.exports) module.exports = factory();
  else root.ExcelFill = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  const COMPONENT_LEXICON = new Set([
    "hanger", "support", "ballvalve", "valve", "gatevalve", "globevalve",
    "checkvalve", "butterflyvalve", "damper", "diffuser", "grille",
    "louvre", "louver", "cap", "bend", "elbow", "reducer", "tee",
    "coupling", "union", "flange", "strainer", "pump", "fan", "coil",
    "filter", "silencer", "trap", "outlet", "inlet", "flex", "connector",
    "sleeve", "anchor", "clamp", "bracket", "pipe", "duct", "fitting", "tray",
    "uv", "puddleflange", "flangeadaptor", "flangeadapter", "solenoidvalve",
    "solenoidalvalve", "returnvalve",
  ]);
  const MATERIAL_LEXICON = new Set([
    "granite", "marble", "porcelain", "gunite", "plaster", "ceramic",
    "copper", "brass", "bronze", "aluminium", "aluminum", "hdpe", "upvc",
    "pvc", "gi", "galvanized", "stainless", "steel", "iron", "concrete",
    "wood", "glass", "fiberglass", "rubber", "epdm",
  ]);
  const GENERIC_TYPE_WORDS = new Set(["standard", "default", "typical", "normal",
    "type", "generic", "none", "non", "essential", "radius", "model"]);

  const HIGH_THRESHOLD = 92.0, MEDIUM_THRESHOLD = 78.0, AMBIGUOUS_GAP = 3.0;

  const SIZE_RE = /\d+(\.\d+)?\s*(mm|cm|m|in|inch|"|dn)\b/g;
  const SIZE_PREFIX_RE = /\b(mm|cm|in|inch|dn)\d+(\.\d+)?\b/g;
  const DOTTED_CODE_RE = /\b[a-z0-9]+\.\d+\b/g;
  const BARE_NUMBER_RE = /^\d+(\.\d+)?$/;
  const CAMEL_RE = /(?<=[a-z0-9])(?=[A-Z])/g;

  function normalize(text) {
    if (text === null || text === undefined) return "";
    let s = String(text).normalize("NFKC");
    s = s.replace(CAMEL_RE, " ");
    s = s.toLowerCase().replace(/[–—]/g, "-").replace(/_/g, "-");
    return s.replace(/\s+/g, " ").trim();
  }

  function splitFamilyType(value) {
    const s = normalize(value);
    const i = s.lastIndexOf(":");
    if (i >= 0) return [s.slice(0, i).trim(), s.slice(i + 1).trim()];
    return [s, ""];
  }

  function canonical(text) {
    return normalize(text).replace(/[^a-z0-9]/g, "");
  }

  function cleanTokens(text) {
    let s = normalize(text);
    s = s.replace(SIZE_RE, " ").replace(SIZE_PREFIX_RE, " ").replace(DOTTED_CODE_RE, " ");
    s = s.replace(/\./g, " ");
    let tokens = s.split(/[-\s]+/).filter(Boolean);
    tokens = tokens.filter(t => !BARE_NUMBER_RE.test(t) && !GENERIC_TYPE_WORDS.has(t));
    while (tokens.length > 1 && tokens[0].length <= 3 && !COMPONENT_LEXICON.has(canonical(tokens[0]))) {
      tokens.shift();
    }
    return tokens;
  }

  function materialKey(text) {
    const mats = new Set();
    for (const tok of normalize(text).split(/[^a-z0-9]+/)) {
      if (MATERIAL_LEXICON.has(tok)) mats.add(tok);
    }
    return mats;
  }

  function pickComponent(tokens) {
    const words = tokens.map(token => canonical(token).replace(/\d+$/, ""));
    for (let width = Math.min(3, words.length); width > 0; width--) {
      for (let start = words.length - width; start >= 0; start--) {
        const phrase = words.slice(start, start + width).join("");
        if (COMPONENT_LEXICON.has(phrase)) return phrase;
      }
    }
    let longest = "";
    for (const tok of tokens) {
      const c = canonical(tok);
      if (c.length >= 4 && c.length > longest.length) longest = c;
    }
    return longest;
  }

  function extractCore(familyAndType) {
    const [fam, typ] = splitFamilyType(familyAndType);
    const typCore = pickComponent(cleanTokens(typ));
    const famCore = pickComponent(cleanTokens(fam));
    const cores = [];
    for (const c of [typCore, famCore]) if (c && !cores.includes(c)) cores.push(c);
    const genericNouns = ["valve", "flange"];
    const preferFamily = COMPONENT_LEXICON.has(famCore) && COMPONENT_LEXICON.has(typCore)
      && famCore !== typCore && !genericNouns.includes(famCore)
      && genericNouns.some(noun => famCore.includes(noun) && typCore.includes(noun));
    const specificCores = preferFamily ? [famCore] : cores.filter(core =>
      !genericNouns.includes(core) || !cores.some(other =>
        other !== core && other.includes(core) && COMPONENT_LEXICON.has(other)));
    return { core: specificCores[0] || "", cores: specificCores, materials: [...materialKey(familyAndType)].sort() };
  }

  // rapidfuzz fuzz.ratio == 2*LCS/(len1+len2)*100
  function lcsLength(a, b) {
    const prev = new Uint16Array(b.length + 1);
    const curr = new Uint16Array(b.length + 1);
    for (let i = 1; i <= a.length; i++) {
      for (let j = 1; j <= b.length; j++) {
        curr[j] = a[i - 1] === b[j - 1] ? prev[j - 1] + 1 : Math.max(prev[j], curr[j - 1]);
      }
      prev.set(curr);
    }
    return prev[b.length];
  }

  function fuzzRatio(a, b) {
    if (!a.length && !b.length) return 100;
    if (!a.length || !b.length) return 0;
    return 2 * lcsLength(a, b) / (a.length + b.length) * 100;
  }

  function tokenSortRatio(a, b) {
    const sort = s => s.split(/\s+/).filter(Boolean).sort().join(" ");
    return fuzzRatio(sort(a), sort(b));
  }

  function scorePair(targetValue, record) {
    const tNorm = normalize(targetValue);
    const rNorm = record.family_and_type_norm || "";
    if (tNorm && tNorm === rNorm) return 100.0;
    const tInfo = extractCore(targetValue);
    const tMats = new Set(tInfo.materials);
    const rMats = new Set(record.materials || []);
    if (tMats.size && rMats.size && [...tMats].every(m => !rMats.has(m))) return 0.0;
    const [tFamily] = splitFamilyType(targetValue);
    const [rFamily] = splitFamilyType(record.family_and_type_raw || rNorm);
    if (tFamily && rFamily && normalize(tFamily) === normalize(rFamily)) return 98.0;

    const tCores = tInfo.cores;
    const rCores = record.cores && record.cores.length ? record.cores : (record.core ? [record.core] : []);
    if (tCores.length && rCores.length && tCores.some(c => rCores.includes(c))) return 97.0;
    let coreFuzz = 0;
    for (const tc of tCores) for (const rc of rCores) coreFuzz = Math.max(coreFuzz, fuzzRatio(tc, rc));
    const tClean = cleanTokens(targetValue).join(" ");
    const rClean = cleanTokens(record.family_and_type_raw || rNorm).join(" ");
    const fullFuzz = tClean && rClean ? tokenSortRatio(tClean, rClean) : 0;
    return Math.round((0.65 * coreFuzz + 0.35 * fullFuzz) * 100) / 100;
  }

  function classify(targetValue, families) {
    return Object.entries(families)
      .map(([rid, rec]) => [rid, scorePair(targetValue, rec)])
      .sort((x, y) => y[1] - x[1]);
  }

  function decide(scored) {
    if (!scored.length || scored[0][1] < MEDIUM_THRESHOLD) return ["NO_MATCH", null];
    // An exact normalized match is unique, so it wins before the ambiguity check.
    if (scored[0][1] >= 99.999) return ["HIGH", scored[0][0]];
    if (scored.length > 1 && scored[0][1] - scored[1][1] <= AMBIGUOUS_GAP
        && scored[1][1] >= MEDIUM_THRESHOLD) return ["AMBIGUOUS", null];
    if (scored[0][1] >= HIGH_THRESHOLD) return ["HIGH", scored[0][0]];
    return ["MEDIUM", scored[0][0]];
  }

  const ROLE_ALIASES = {
    guid: "guid", elementid: "element_id", category: "category",
    familyandtype: "family_and_type", family: "family_and_type", familytype: "family_and_type",
    amabuildingcode: "building_code", amaplanningzone: "zone",
    amaoperationroomnumber: "room", amaelementid: "ama_element_id",
    amabimtag: "ama_bim_tag", amaassetcode: "ama_asset_code",
    amaactivityid: "ama_activity_id", amacontractcode: "ama_contract_code",
    amamodelnumber: "ama_model_number", material: "material",
  };
  const NEVER_FILL = { ama_element_id: "رقم خاص بكل عنصر في ملفه الأصلي",
                       ama_activity_id: "كود مرتبط بالمشروع الأصلي" };
  const TAG_VALUE_RE = /^[A-Za-z]{2,4}(?:-[A-Za-z0-9]+)+-.+$/;
  const MAX_HEADER_SCAN = 15;

  function canonicalHeader(name) {
    return String(name || "").toLowerCase().replace(/[^a-z0-9]/g, "");
  }
  function columnRole(header) { return ROLE_ALIASES[canonicalHeader(header)]; }
  function isMetadata(value) { return String(value).trimStart().startsWith("{"); }

  function cellText(value) {
    if (value === null || value === undefined) return "";
    if (value instanceof Date) return value.toISOString();
    if (typeof value === "object") {
      if (value.richText) return value.richText.map(t => t.text).join("");
      if (value.text !== undefined) return String(value.text);
      if (value.result !== undefined) return cellText(value.result);
      if (value.formula !== undefined) return "";
    }
    return String(value);
  }

  function detectHeaderRow(ws) {
    const maxRow = Math.min(ws.rowCount, MAX_HEADER_SCAN);
    const skipCells = mergedNonAnchorCells(ws);
    let bestRow = 1, bestCount = 0;
    const counts = new Map();
    for (let r = 1; r <= maxRow; r++) {
      let count = 0;
      ws.getRow(r).eachCell({ includeEmpty: false }, (cell) => {
        if (skipCells.has(r + "," + cell.col)) return;
        const v = cellText(cell.value);
        if (v !== "" && !isMetadata(v)) count++;
      });
      counts.set(r, count);
      if (count > bestCount) { bestRow = r; bestCount = count; }
    }
    if (bestCount === 0) return null;
    for (let r = 1; r <= maxRow; r++) {
      if (counts.get(r) >= Math.max(2, bestCount * 0.5)) return r;
    }
    return bestRow;
  }

  function readHeaders(ws, headerRow) {
    const headers = {};
    const skipCells = mergedNonAnchorCells(ws);
    ws.getRow(headerRow).eachCell({ includeEmpty: false }, (cell, colNumber) => {
      if (skipCells.has(headerRow + "," + colNumber)) return;
      const v = cellText(cell.value);
      if (v !== "" && !isMetadata(v)) {
        headers[colNumber] = v.split("\n")[0].trim();
      }
    });
    return headers;
  }

  function mapColumns(targetHeaders, libraryHeaders) {
    const libByExact = {}, libByCanon = {};
    for (const h of libraryHeaders) {
      if (!(h in libByExact)) libByExact[h] = h;
      if (!(canonicalHeader(h) in libByCanon)) libByCanon[canonicalHeader(h)] = h;
    }
    const mapping = {}, unmapped = [];
    for (const [col, tHead] of Object.entries(targetHeaders)) {
      if (tHead in libByExact) { mapping[col] = libByExact[tHead]; continue; }
      const canon = canonicalHeader(tHead);
      if (canon in libByCanon) { mapping[col] = libByCanon[canon]; continue; }
      const role = ROLE_ALIASES[canon];
      const hit = role ? libraryHeaders.find(lh => ROLE_ALIASES[canonicalHeader(lh)] === role) : null;
      if (hit) mapping[col] = hit;
      else unmapped.push(tHead);
    }
    return { mapping, unmapped };
  }

  function mergedNonAnchorCells(ws) {
    const skip = new Set();
    const merges = (ws.model && ws.model.merges) || [];
    for (const range of merges) {
      const m = range.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/);
      if (!m) continue;
      const colToNum = s => s.split("").reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
      const c1 = colToNum(m[1]), r1 = Number(m[2]), c2 = colToNum(m[3]), r2 = Number(m[4]);
      for (let r = r1; r <= r2; r++) {
        for (let c = c1; c <= c2; c++) {
          if (r !== r1 || c !== c1) skip.add(r + "," + c);
        }
      }
    }
    return skip;
  }

  function writeCell(ws, row, col, value, skipCells) {
    if (skipCells.has(row + "," + col)) return false;
    const cell = ws.getCell(row, Number(col));
    const v = cell.value;
    if (v && typeof v === "object" && v.formula !== undefined) return false;
    cell.value = value;
    return true;
  }

  function fillSheet(ws, index, opts, report) {
    const headerRow = detectHeaderRow(ws);
    if (headerRow === null) {
      report.sheets_skipped.push({ sheet: ws.name, reason: "no header row found" });
      return [];
    }
    const headers = readHeaders(ws, headerRow);
    const libHeaders = Object.keys(index.columns);
    const { mapping, unmapped } = mapColumns(headers, libHeaders);
    for (const h of unmapped) report.unmapped_columns.push({ sheet: ws.name, column: h });

    const famCol = Object.keys(headers).find(c => columnRole(headers[c]) === "family_and_type");
    if (!famCol) {
      report.sheets_skipped.push({ sheet: ws.name, reason: "no Family and Type column" });
      return [];
    }
    const elemCol = Object.keys(headers).find(c => columnRole(headers[c]) === "element_id");
    const tagCol = Object.keys(headers).find(c => columnRole(headers[c]) === "ama_bim_tag");

    const constCols = {}, projectConstCols = {}, buildingCols = {};
    for (const c of Object.keys(headers)) {
      if (c in mapping) {
        if (mapping[c] in index.constants) constCols[c] = mapping[c];
        if (mapping[c] in (index.project_constants || {})) projectConstCols[c] = mapping[c];
      }
      const role = columnRole(headers[c]);
      if (["building_code", "zone", "room"].includes(role)) buildingCols[c] = role;
    }
    const skipCells = mergedNonAnchorCells(ws);
    const results = [];

    for (let row = headerRow + 1; row <= ws.rowCount; row++) {
      const famVal = cellText(ws.getCell(row, Number(famCol)).value).trim();
      if (!famVal) continue;
      const res = { sheet: ws.name, row, family: famVal,
                    element_id: elemCol ? cellText(ws.getCell(row, Number(elemCol)).value).trim() : "",
                    tier: null, record_id: null, score: null,
                    candidates: [], filled: {}, generated: {}, notes: [] };

      for (const [c, libHeader] of Object.entries(constCols)) {
        writeCell(ws, row, c, index.constants[libHeader], skipCells);
      }
      const inputs = { building_code: opts.building, zone: opts.zone, room: opts.room };
      for (const [c, role] of Object.entries(buildingCols)) {
        if (inputs[role]) writeCell(ws, row, c, inputs[role], skipCells);
        else res.notes.push(`blank: ${headers[c]} (not provided)`);
      }
      for (const [c, libHeader] of Object.entries(projectConstCols)) {
        if (!(c in buildingCols)) res.notes.push(`blank: ${libHeader} (project-specific value)`);
      }

      const scored = classify(famVal, index.families);
      const [tier, chosen] = decide(scored);
      res.tier = tier;
      res.score = scored.length ? scored[0][1] : 0;
      res.candidates = scored.slice(0, 3).map(([rid, s]) => ({
        family: index.families[rid].family_and_type_raw, score: s }));

      if (tier === "HIGH" || tier === "MEDIUM") {
        const rec = index.families[chosen];
        res.record_id = chosen;
        for (const c of Object.keys(headers)) {
          if (!(c in mapping)) continue;
          const libHeader = mapping[c];
          const role = columnRole(headers[c]);
          if (["guid", "element_id", "category", "family_and_type",
               "building_code", "zone", "room"].includes(role)) continue;
          if (libHeader in index.constants || libHeader in (index.project_constants || {})) continue;
          if (role in NEVER_FILL) { res.notes.push(`blank: ${headers[c]} (${NEVER_FILL[role]})`); continue; }
          if (role === "ama_bim_tag") continue;
          if (role === "ama_asset_code") {
            if (String(rec.values[libHeader] || "").trim().toUpperCase() === "N/A") {
              if (writeCell(ws, row, c, "N/A", skipCells)) res.filled[headers[c]] = "N/A";
            } else {
              res.notes.push(`blank: ${headers[c]} (instance-specific, no verified pattern)`);
            }
            continue;
          }
          if (libHeader in rec.values) {
            if (writeCell(ws, row, c, rec.values[libHeader], skipCells)) {
              res.filled[headers[c]] = rec.values[libHeader];
            }
          }
        }
        if (tagCol) {
          const targetElem = elemCol ? cellText(ws.getCell(row, Number(elemCol)).value).trim() : "";
          if (rec.tag_head && targetElem) {
            const generated = `${rec.tag_head}-${targetElem}`;
            if (writeCell(ws, row, tagCol, generated, skipCells)) res.generated.AMA_BIM_Tag = generated;
          } else {
            res.notes.push("blank: AMA_BIM_Tag (no verified pattern or no Element ID)");
          }
        }
      }
      results.push(res);
    }
    return results;
  }

  function validate(originalWb, outputWb, index, fillResults) {
    const errors = [];
    const origSheets = originalWb.worksheets.filter(w => w.state === "visible");
    const outSheets = outputWb.worksheets.filter(w => w.state === "visible");
    if (origSheets.map(w => w.name).join("|") !== outSheets.map(w => w.name).join("|")) {
      errors.push("sheet names changed");
    }
    const results = new Map(fillResults.map(r => [r.sheet + "|" + r.row, r]));

    for (let i = 0; i < Math.min(origSheets.length, outSheets.length); i++) {
      const ows = origSheets[i], nws = outSheets[i];
      const nHeader = detectHeaderRow(nws), oHeader = detectHeaderRow(ows);
      if (nHeader === null) continue;
      const nHeaders = readHeaders(nws, nHeader);
      const oHeaders = oHeader === null ? {} : readHeaders(ows, oHeader);
      const idCols = Object.keys(nHeaders).filter(c =>
        ["guid", "element_id", "category", "family_and_type"].includes(columnRole(nHeaders[c])));
      const constCols = Object.keys(nHeaders).filter(c => nHeaders[c] in index.constants);
      const assetCol = Object.keys(nHeaders).find(c => columnRole(nHeaders[c]) === "ama_asset_code");

      for (let row = nHeader + 1; row <= nws.rowCount; row++) {
        const res = results.get(nws.name + "|" + row);
        if (!res) continue;
        for (const c of idCols) {
          const before = c in oHeaders ? cellText(ows.getCell(row, Number(c)).value) : "";
          const after = cellText(nws.getCell(row, Number(c)).value);
          if (before !== after) errors.push(`${nws.name} row ${row}: identifier ${nHeaders[c]} changed`);
        }
        for (const c of constCols) {
          const val = cellText(nws.getCell(row, Number(c)).value).trim();
          if (val !== index.constants[nHeaders[c]]) {
            errors.push(`${nws.name} row ${row}: constant ${nHeaders[c]} missing or wrong`);
          }
        }
        const rec = index.families[res.record_id || ""];
        if ((res.tier === "HIGH" || res.tier === "MEDIUM") && rec) {
          for (const [h, written] of Object.entries(res.filled)) {
            if (h in index.constants || h in (res.generated || {})) continue;
            if (["building_code", "zone", "room"].includes(columnRole(h))) continue;
            if (String(rec.values[h] || "") !== String(written)) {
              errors.push(`${nws.name} row ${row}: ${h} not from library`);
            }
          }
        }
        if ((res.tier === "AMBIGUOUS" || res.tier === "NO_MATCH") && Object.keys(res.filled).length) {
          errors.push(`${nws.name} row ${row}: ${res.tier} row has filled values`);
        }
        for (const [h, val] of Object.entries(res.generated || {})) {
          if (!TAG_VALUE_RE.test(String(val))) errors.push(`${nws.name} row ${row}: bad generated ${h} ${val}`);
        }
        if (assetCol) {
          const val = cellText(nws.getCell(row, Number(assetCol)).value);
          if (val) {
            const segs = val.match(/[A-Za-z0-9]+\.\d+/g) || [];
            if (segs.length !== new Set(segs).size) {
              errors.push(`${nws.name} row ${row}: duplicated asset-code segment ${val}`);
            }
          }
        }
      }
    }
    return errors;
  }

  async function fillWorkbook(ExcelJS, arrayBuffer, index, opts) {
    opts = opts || {};
    const originalWb = new ExcelJS.Workbook();
    await originalWb.xlsx.load(arrayBuffer);
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(arrayBuffer);

    const report = { rows: 0, high: 0, medium: 0, ambiguous: 0, no_match: 0,
                     constants: index.constants, unmapped_columns: [], sheets_skipped: [],
                     results: [], validation_errors: [] };
    for (const ws of wb.worksheets) {
      if (ws.state !== "visible") continue;
      report.results.push(...fillSheet(ws, index, opts, report));
    }
    for (const res of report.results) {
      report.rows++;
      report[{ HIGH: "high", MEDIUM: "medium", AMBIGUOUS: "ambiguous", NO_MATCH: "no_match" }[res.tier]]++;
    }
    const buffer = await wb.xlsx.writeBuffer();

    const outCheck = new ExcelJS.Workbook();
    await outCheck.xlsx.load(buffer);
    report.validation_errors = validate(originalWb, outCheck, index, report.results);
    return { report, buffer };
  }

  function renderReport(report) {
    const lines = ["تقرير التعبئة", "=".repeat(50)];
    lines.push(`إجمالي الصفوف: ${report.rows}`);
    lines.push(`اتملت بثقة عالية: ${report.high}`);
    lines.push(`اتملت بثقة متوسطة: ${report.medium}`);
    lines.push(`غامض (اتساب فاضي): ${report.ambiguous}`);
    lines.push(`غير موجود (اتساب فاضي): ${report.no_match}`);
    const pushRows = (title, rows, fn) => {
      if (rows.length) { lines.push("", title); for (const r of rows) fn(r); }
    };
    pushRows("صفوف اتملت بثقة متوسطة — راجعها:",
      report.results.filter(r => r.tier === "MEDIUM"),
      r => lines.push(`  ${r.sheet} صف ${r.row}: ${r.family} (درجة ${r.score})`));
    pushRows("صفوف غامضة — محتاجة قرارك:",
      report.results.filter(r => r.tier === "AMBIGUOUS"), r => {
        lines.push(`  ${r.sheet} صف ${r.row}: ${r.family}`);
        for (const c of r.candidates) lines.push(`      مرشح: ${c.family} (درجة ${c.score})`);
      });
    pushRows("صفوف غير موجودة في المكتبة:",
      report.results.filter(r => r.tier === "NO_MATCH"),
      r => lines.push(`  ${r.sheet} صف ${r.row}: ${r.family}`));
    const noted = [...new Set(report.results.flatMap(r => r.notes))].sort();
    pushRows("حقول اتسابت فاضية:", noted, n => lines.push(`  ${n}`));
    pushRows("أعمدة ملهاش مصدر موثوق:", report.unmapped_columns,
      u => lines.push(`  ${u.sheet}: ${u.column}`));
    lines.push("");
    if (report.validation_errors.length) {
      lines.push(`التحقق فشل — ${report.validation_errors.length} خطأ:`);
      for (const e of report.validation_errors.slice(0, 30)) lines.push(`  ${e}`);
    } else {
      lines.push("التحقق: ناجح، كل الصفوف اتفحصت.");
    }
    return lines.join("\n");
  }

  return { normalize, cleanTokens, extractCore, scorePair, classify, decide,
           detectHeaderRow, readHeaders, mapColumns, fillSheet, validate,
           fillWorkbook, renderReport, cellText };
});
