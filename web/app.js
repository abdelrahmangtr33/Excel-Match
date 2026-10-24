let libraryIndex = null;
let outputBlobUrl = null;
let outputFileName = "";
let reportText = "";

const $ = id => document.getElementById(id);

function setStatus(text, cls) {
  $("status").textContent = text;
  $("status").className = cls || "";
}

$("file").addEventListener("change", () => {
  $("fileName").textContent = $("file").files[0] ? $("file").files[0].name : "";
});

$("fillBtn").addEventListener("click", async () => {
  const file = $("file").files[0];
  if (!file) { setStatus("اختار ملف الإكسل الأول.", "error"); return; }
  if (!libraryIndex) { setStatus("المكتبة لسه بتتحمل، استنى ثانية وحاول تاني.", "error"); return; }

  $("fillBtn").disabled = true;
  $("resultCard").classList.add("hidden");
  setStatus("بيشتغل... الملفات الكبيرة ممكن تاخد دقيقة.");
  try {
    const buffer = await file.arrayBuffer();
    const { report, buffer: outBuffer } = await ExcelFill.fillWorkbook(
      ExcelJS, buffer, libraryIndex,
      { building: $("building").value.trim() || null,
        zone: $("zone").value.trim() || null,
        room: $("room").value.trim() || null });

    reportText = ExcelFill.renderReport(report);
    $("report").textContent = reportText;

    if (outputBlobUrl) URL.revokeObjectURL(outputBlobUrl);
    outputBlobUrl = URL.createObjectURL(new Blob([outBuffer], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
    outputFileName = file.name.replace(/\.(xlsx|xlsm)$/i, "") + "_filled.xlsx";

    $("resultCard").classList.remove("hidden");
    setStatus(report.validation_errors.length
      ? "تم لكن التحقق فشل — راجع التقرير."
      : "تم بنجاح. نزّل الملف من تحت.",
      report.validation_errors.length ? "error" : "ok");
  } catch (err) {
    setStatus("حصل خطأ: " + err.message, "error");
  } finally {
    $("fillBtn").disabled = false;
  }
});

$("downloadBtn").addEventListener("click", () => {
  const a = document.createElement("a");
  a.href = outputBlobUrl;
  a.download = outputFileName;
  a.click();
});

$("reportBtn").addEventListener("click", () => {
  const a = document.createElement("a");
  a.href = URL.createObjectURL(new Blob([reportText], { type: "text/plain;charset=utf-8" }));
  a.download = outputFileName.replace(/\.xlsx$/i, "") + ".report.txt";
  a.click();
});

fetch("assets/library_index.json")
  .then(r => { if (!r.ok) throw new Error("index not found"); return r.json(); })
  .then(data => { libraryIndex = data; })
  .catch(() => setStatus("ملف المكتبة مش موجود على الموقع.", "error"));
