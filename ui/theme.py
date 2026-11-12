"""Design tokens: one accent color, restrained supporting palette."""

COLORS = {
    "canvas": "#F3F6F7", "paper": "#FFFFFF", "ink": "#20373D",
    "muted": "#647980", "line": "#DAE5E4", "green": "#147D64",
    "green_dark": "#10644F", "mint": "#EAF5F0", "slate": "#F5F8F9",
}

SEMANTIC = {
    "success": ("#14735B", "#E7F4ED"),
    "warning": ("#8A590A", "#FCF1DB"),
    "error": ("#A33E39", "#FBECE9"),
    "disabled": ("#8D9D9F", "#F5F8F9"),
}

TIER_STYLE = {
    "HIGH": ("مؤكدة", "#14735B", "#E7F4ED"),
    "MEDIUM": ("متوسطة", "#8A590A", "#FCF1DB"),
    "AMBIGUOUS": ("غامضة", "#A33E39", "#FBECE9"),
    "NO_MATCH": ("غير موجودة", "#566B77", "#EDF1F5"),
}

SPACE = {"xxs": 2, "xs": 4, "sm": 8, "md": 12, "lg": 16, "xl": 24}
TYPE = {"hint": 11, "caption": 12, "body_small": 13, "body": 14,
        "section": 17, "title": 25}
RADIUS = {"control": 8, "inner": 11, "card": 16}
FONT = '"Segoe UI", Tahoma'
MONO = '"Cascadia Mono", Consolas'