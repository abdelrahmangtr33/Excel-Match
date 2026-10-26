"""GUI smoke test: build the window offscreen, feed it a real engine report,
render a PNG for visual review, and assert the widgets reflect the report.

Run:  python tests/gui_smoke.py   (needs scripts/selftest.py fixtures)
"""

import os
import sys
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "scripts"))

from PyQt6.QtCore import Qt                       # noqa: E402
from PyQt6.QtWidgets import QApplication         # noqa: E402

import app as app_mod                            # noqa: E402
import fill_engine                               # noqa: E402

TARGET = ROOT / "tests" / "synthetic" / "run" / "target.xlsx"
PREVIEW = ROOT / "tests" / "synthetic" / "run" / "gui_preview.png"

failures = []


def check(name, cond, detail=""):
    print(("PASS " if cond else "FAIL ") + name + (f" — {detail}" if detail and not cond else ""))
    if not cond:
        failures.append(name)


if not TARGET.exists():
    raise SystemExit("شغّل scripts/selftest.py الأول عشان ملفات الاختبار تتعمل.")

qapp = QApplication.instance() or QApplication(sys.argv)
qapp.setStyle("Fusion")
qapp.setStyleSheet(app_mod.STYLE)
qapp.setLayoutDirection(Qt.LayoutDirection.RightToLeft)

window = app_mod.App()
window.resize(960, 680)
window.show()

report = fill_engine.run(TARGET, building="N9", zone="Zone-07", room="1201",
                         skill_dir=ROOT)
window.on_done(report)

index = fill_engine.load_index(ROOT / "index" / "library_index.json")
check("library chips filled", window.chips["عائلات"].text() == str(len(index["families"])),
      window.chips["عائلات"].text())
check("table rows match report", window.table.rowCount() == report["rows"],
      f"{window.table.rowCount()} vs {report['rows']}")
check("buttons enabled after run", window.open_btn.isEnabled() and window.details_btn.isEnabled())
check("details text present", "تقرير التعبئة" in window.details.toPlainText())
check("status mentions validation",
      "التحقق" in window.status.text(), window.status.text())
if report["results"]:
    first = report["results"][0]
    tier_captions = {caption for caption, _, _ in app_mod.TIER_STYLE.values()}
    check("tier cell rendered", window.table.item(0, 3).text() in tier_captions,
          window.table.item(0, 3).text())
    check("element id column rendered",
          window.table.item(0, 1).text() == first.get("element_id", ""),
          f"{window.table.item(0, 1).text()!r} vs {first.get('element_id')!r}")

PREVIEW.parent.mkdir(parents=True, exist_ok=True)
window.grab().save(str(PREVIEW))
print("preview saved:", PREVIEW)

print()
if failures:
    print(f"فشل {len(failures)} اختبار في واجهة كيو تي")
    sys.exit(1)
print("واجهة كيو تي نجحت في الاختبارات")
