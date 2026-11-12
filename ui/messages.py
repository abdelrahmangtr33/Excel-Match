"""Turn raw engine failure text into an actionable Arabic explanation."""

_RULES = (
    (("FileNotFoundError", "No such file"), "الملف مش موجود",
     "راجع مسار الملف أو اسمه، واختار الملف الصحيح وجرّب تاني."),
    (("PermissionError", "Permission denied"), "الملف مفتوح في برنامج تاني",
     "اقفل الملف في إكسيل أو أي برنامج تاني، وجرّب التعبئة تاني."),
    (("BadZipFile", "not a zip", "KeyError"), "مش ملف إكسل سليم",
     "اتأكد إن الملف بصيغة إكسل ومش تالف، وجرّب نسخة تاني منه."),
    (("لا توجد ملفات مكتبة", "SystemExit"), "المكتبة مش متجهزة",
     "لازم فهرس المكتبة يبقى موجود جنب التطبيق؛ راجع إعداد المكتبة الأول."),
    (("TimeoutError",), "العملية أخدت وقت أطول من المتوقع",
     "جرّب تاني على ملف أصغر أو اقفل البرامج التقيلة وجرّب."),
)


def friendly_error(message):
    text = str(message)
    for keys, headline, hint in _RULES:
        if any(key in text for key in keys):
            return headline, hint
    return "خطأ غير متوقع أوقف التعبئة", "جرّب تاني؛ ولو استمر الخطأ احتفظ برسالة التفاصيل واعرضها على الدعم."