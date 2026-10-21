"""Excel Fill — نافذة التطبيق.

يشغّل محرك التعبئة الحتمي على ملف فاضي ويعرض التقرير.
الملف الناتج يتحفظ جنب الملف الأصلي باسم <original>_filled.xlsx
"""

import os
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, scrolledtext, ttk

SKILL_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SKILL_DIR / "scripts"))
import fill_engine


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Excel Fill — excel-match-v1")
        self.geometry("760x620")
        self.output_path = None

        top = ttk.Frame(self, padding=10)
        top.pack(fill="x")

        ttk.Label(top, text="ملف الإكسل الفاضي:").grid(row=0, column=0, sticky="w")
        self.file_var = tk.StringVar()
        ttk.Entry(top, textvariable=self.file_var, width=60).grid(row=0, column=1, padx=5)
        ttk.Button(top, text="اختار الملف", command=self.pick_file).grid(row=0, column=2)

        ttk.Label(top, text="كود المبنى:").grid(row=1, column=0, sticky="w", pady=(8, 0))
        self.building_var = tk.StringVar()
        ttk.Entry(top, textvariable=self.building_var, width=20).grid(row=1, column=1, sticky="w", padx=5, pady=(8, 0))
        ttk.Label(top, text="الزون:").grid(row=1, column=1, sticky="e", padx=(0, 220), pady=(8, 0))
        self.zone_var = tk.StringVar()
        ttk.Entry(top, textvariable=self.zone_var, width=20).grid(row=1, column=1, sticky="e", padx=(0, 0), pady=(8, 0))

        ttk.Label(top, text="الروم:").grid(row=2, column=0, sticky="w", pady=(8, 0))
        self.room_var = tk.StringVar()
        ttk.Entry(top, textvariable=self.room_var, width=20).grid(row=2, column=1, sticky="w", padx=5, pady=(8, 0))

        btns = ttk.Frame(self, padding=(10, 0))
        btns.pack(fill="x")
        self.fill_btn = ttk.Button(btns, text="عبّي الملف", command=self.start_fill)
        self.fill_btn.pack(side="left")
        self.open_btn = ttk.Button(btns, text="افتح الملف الناتج",
                                   command=self.open_output, state="disabled")
        self.open_btn.pack(side="left", padx=8)
        self.status_var = tk.StringVar(value="جاهز")
        ttk.Label(btns, textvariable=self.status_var).pack(side="left", padx=10)

        self.report_area = scrolledtext.ScrolledText(self, wrap="word", font=("Consolas", 10))
        self.report_area.pack(fill="both", expand=True, padx=10, pady=10)

        index_path = SKILL_DIR / "index" / "library_index.json"
        if not index_path.exists():
            self._log("تنبيه: الفهرس مش موجود لسه. حط ملفات المكتبة في مجلد library "
                      "وشغّل:\n  python scripts/onboard_library.py\n\n")

    def pick_file(self):
        path = filedialog.askopenfilename(
            title="اختار ملف الإكسل الفاضي",
            filetypes=[("Excel", "*.xlsx *.xlsm")])
        if path:
            self.file_var.set(path)

    def start_fill(self):
        target = self.file_var.get().strip()
        if not target:
            self._log("اختار الملف الأول.\n")
            return
        self.fill_btn.config(state="disabled")
        self.status_var.set("بيشتغل...")
        threading.Thread(target=self._fill, args=(target,), daemon=True).start()

    def _fill(self, target):
        try:
            report = fill_engine.run(
                target,
                building=self.building_var.get().strip() or None,
                zone=self.zone_var.get().strip() or None,
                room=self.room_var.get().strip() or None,
                skill_dir=SKILL_DIR)
            text = fill_engine.render_report(report)
            self.output_path = report["output"]
            ok = not report["validation_errors"]
            self.after(0, self._done, text, ok)
        except Exception as exc:
            self.after(0, self._failed, str(exc))

    def _done(self, text, ok):
        self._log(text + "\n")
        self.status_var.set("تم بنجاح" if ok else "تم لكن التحقق فشل — راجع التقرير")
        self.fill_btn.config(state="normal")
        self.open_btn.config(state="normal")

    def _failed(self, message):
        self._log("حصل خطأ:\n" + message + "\n")
        self.status_var.set("فشل")
        self.fill_btn.config(state="normal")

    def open_output(self):
        if self.output_path and os.path.exists(self.output_path):
            os.startfile(self.output_path)

    def _log(self, text):
        self.report_area.insert("end", text)
        self.report_area.see("end")


if __name__ == "__main__":
    App().mainloop()
