# تطوير Excel Match

## المتطلبات

- Windows لتشغيل تطبيق PyQt6 واختبار واجهته وبناء المُثبّت.
- Python 3.14 وNode.js 22 للاختبارات الحالية.
- مكتبات التشغيل محددة في `requirements.txt` و`requirements-core.txt`.

من جذر المشروع:

```powershell
python -m pip install -r requirements.txt
python app.py
```

التشغيل من المصدر يحتاج `index/library_index.json` محليًا؛ هذا الملف مستثنى من Git. لبناء فهرس جديد من ملفات مكتبة معتمدة توضع في `library/`، شغّل `python scripts/onboard_library.py` وراجع تقرير التعارضات قبل اعتماده. لا تستبدل الفهرس الفعلي ببيانات الاختبار.

## الاختبارات

```powershell
python scripts/selftest.py
python tests/gui_smoke.py
```

الاختبار الذاتي ينشئ بيانات اصطناعية، ويشغّل اختبارات السلامة. اختبار الواجهة يعمل على ويندوز بواجهة Qt خارج الشاشة ويستخدم المحرك الفعلي. [بناء المُثبّت على GitHub](../.github/workflows/installer.yml) يشغّل الفحصين، ثم يثبت الحزمة في مجلد اختبار ويتحقق من بيئة Python والفهرس.

نسخة الويب مستقلة وتُفحص بالأمر `node web/test/node_test.mjs` بعد الاختبار الذاتي الذي ينشئ بياناتها الاصطناعية. توجد اختلافات مع سياسة تطبيق ويندوز الحالية؛ لا تُحدّث منطقها ضمن تغييرات تثبيت ويندوز فقط.

## بناء ملف التثبيت

اتبع [تعليمات المُثبّت](../installer/README.md). يجمع PyInstaller التطبيق في ملف `ExcelFill.exe` ويغلفه Inno Setup في `dist/ExcelFill-Setup-v1.8.1.exe`. جرّب الملف الناتج من مجلد تثبيت مستقل قبل رفعه كإصدار.

عند تجهيز إصدار لاحق، حدّث رقم الإصدار في `installer/exe/ExcelFill.iss` وروابط التنزيل في `README.md`. يُرفع المثبّت إلى GitHub Releases. ملفات `build/` و`dist/` محلية.

ملف `scripts/sync_to_qoder.py` مرتبط بمسار محطة عمل قديم، وليس جزءًا من البناء أو التثبيت.
