let libraryIndex = null;
let outputBlobUrl = null;
let outputFileName = "";
let reportText = "";

const $ = id => document.getElementById(id);

const TIER_LABEL = { HIGH: "مؤكدة", MEDIUM: "متوسطة", AMBIGUOUS: "غامضة", NO_MATCH: "غير موجودة" };

function setStatus(text, cls) {
  $("status").textContent = text;
  $("status").className = cls || "";
}

function showName(name) {
  $("fileName").textContent = name || "أو اسحب الملف هنا";
}

$("file").addEventListener("change", () => showName($("file").files[0] && $("file").files[0].name));

const drop = $("drop");
["dragenter", "dragover"].forEach(evt => drop.addEventListener(evt, e => {
  e.preventDefault();
  drop.classList.add("over");
}));
["dragleave", "drop"].forEach(evt => drop.addEventListener(evt, () => drop.classList.remove("over")));
drop.addEventListener("drop", e => {
  e.preventDefault();
  const file = [...((e.dataTransfer && e.dataTransfer.files) || [])]
    .find(f => /\.(xlsx|xlsm)$/i.test(f.name));
  if (!file) { setStatus("الملف المسحوب لازم يكون xlsx أو xlsm.", "bad"); return; }
  const dt = new DataTransfer();
  dt.items.add(file);
  $("file").files = dt.files;
  showName(file.name);
});

function renderRows(results) {
  const rows = $("rows");
  rows.replaceChildren();
  for (const res of results) {
    const tr = document.createElement("tr");
    const cells = [
      { text: String(res.row), cls: "num" },
      { text: res.element_id || "" },
      { text: res.family },
      { text: TIER_LABEL[res.tier], cls: "tier-" + res.tier, tier: true },
      { text: res.score.toFixed(0), cls: "num" },
    ];
    for (const cell of cells) {
      const td = document.createElement("td");
      if (cell.cls) td.className = cell.cls;
      if (cell.tier) {
        const badge = document.createElement("span");
        badge.className = "tier tier-" + res.tier;
        badge.textContent = cell.text;
        td.appendChild(badge);
      } else {
        td.textContent = cell.text;
      }
      tr.appendChild(td);
    }
    rows.appendChild(tr);
  }
}

$("fillBtn").addEventListener("click", async () => {
  const file = $("file").files[0];
  if (!file) { setStatus("اختار ملف الإكسل الأول — بالزر أو بالسحب.", "bad"); return; }
  if (!libraryIndex) { setStatus("المكتبة لسه بتتحمل، استنى ثانية وحاول تاني.", "bad"); return; }

  $("fillBtn").disabled = true;
  setStatus("المحرك بيشتغل... الملفات الكبيرة ممكن تاخد دقيقة.");
  try {
    const buffer = await file.arrayBuffer();
    const { report, buffer: outBuffer } = await ExcelFill.fillWorkbook(
      ExcelJS, buffer, libraryIndex,
      { building: $("building").value.trim() || null,
        zone: $("zone").value.trim() || null,
        room: $("room").value.trim() || null });

    reportText = ExcelFill.renderReport(report);
    $("report").textContent = reportText;
    $("report").classList.add("hidden");
    renderRows(report.results);
    $("resultSection").classList.remove("hidden");

    if (outputBlobUrl) URL.revokeObjectURL(outputBlobUrl);
    outputBlobUrl = URL.createObjectURL(new Blob([outBuffer], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
    outputFileName = file.name.replace(/\.(xlsx|xlsm)$/i, "") + "_filled.xlsx";

    for (const id of ["downloadBtn", "detailsBtn", "reportBtn"]) $(id).classList.remove("hidden");

    const bad = report.validation_errors.length;
    setStatus(`${report.rows} صف — مؤكدة ${report.high} · متوسطة ${report.medium} · `
      + `غامضة ${report.ambiguous} · غير موجودة ${report.no_match} · `
      + (bad ? `التحقق فشل: ${bad} خطأ.` : "التحقق ناجح."), bad ? "bad" : "ok");
  } catch (err) {
    setStatus("المحرك توقف: " + err.message, "bad");
  } finally {
    $("fillBtn").disabled = false;
  }
});

$("detailsBtn").addEventListener("click", () => {
  $("report").classList.toggle("hidden");
  $("detailsBtn").textContent = $("report").classList.contains("hidden")
    ? "التقرير الكامل" : "إخفاء التقرير";
});

function save(link, filename) {
  const a = document.createElement("a");
  a.href = link;
  a.download = filename;
  a.click();
}

$("downloadBtn").addEventListener("click", () => save(outputBlobUrl, outputFileName));

$("reportBtn").addEventListener("click", () => {
  save(URL.createObjectURL(new Blob([reportText], { type: "text/plain;charset=utf-8" })),
       outputFileName.replace(/\.xlsx$/i, "") + ".report.txt");
});

fetch("assets/library_index.json")
  .then(r => { if (!r.ok) throw new Error("index not found"); return r.json(); })
  .then(index => {
    libraryIndex = index;
    const heads = new Set(Object.values(index.families)
      .map(rec => rec.tag_head).filter(Boolean));
    $("chipFamilies").textContent = Object.keys(index.families).length;
    $("chipConstants").textContent = Object.keys(index.constants).length;
    $("chipTags").textContent = heads.size;
    $("libraryTag").textContent = "المكتبة: " + index.generated_from.join(", ");
  })
  .catch(() => setStatus("ملف المكتبة مش موجود على الموقع.", "bad"));
