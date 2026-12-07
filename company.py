"""Company profiles: the fields, how they group on a profile, and investment stages.

Pure Python (no Streamlit), shared by the directory (app.py), programs (programs.py) and 한글 files (docgen.py).
"""
from __future__ import annotations

import re
from collections import Counter

# Investment stages, earliest first. Values are stored in English (the usual words in Korean startup work too);
# only "Bootstrapped" gets a Korean label.
STAGES = ["Bootstrapped", "Pre-seed", "Seed", "Pre-A", "Series A", "Series B", "Series C+", "Pre-IPO", "IPO"]
STAGE_LABEL = {"ko": {"Bootstrapped": "미투자"}, "en": {"Bootstrapped": "Not raised"}}

# (canonical stage, words that mean it), checked in order: specific words first ("pre ipo" before "ipo").
_STAGE_WORDS = [
    ("Pre-IPO", ("preipo", "프리ipo", "상장전")),
    ("IPO", ("ipo", "상장", "코스닥", "kosdaq", "kospi", "코스피", "listed")),
    ("Pre-A", ("prea", "preseriesa", "프리a", "프리시리즈a", "프리에이", "preaseries")),
    ("Series C+", ("seriesc", "seriesd", "seriese", "seriesf", "시리즈c", "시리즈d", "시리즈e", "c+", "cround", "c라운드",
                   "d라운드", "e라운드", "c", "d")),
    ("Series B", ("seriesb", "시리즈b", "bround", "b라운드", "b")),
    ("Series A", ("seriesa", "시리즈a", "around", "a라운드", "a")),
    ("Pre-seed", ("preseed", "프리시드", "프리씨드", "엔젤", "angel")),
    ("Seed", ("seed", "시드", "씨드")),
    ("Bootstrapped", ("bootstrap", "미투자", "투자전", "투자없음", "투자이력없음", "투자이력무", "이력없음", "없음", "none", "na",
                      "해당없음", "notraised",
                      "notyet", "self", "자체자금")),
]


def normalize_stage(v) -> str:
    """'프리시드', 'pre seed', 'Seed 투자' -> the standard stage; anything else is kept as written."""
    raw = str(v or "").strip()
    if raw.lower() == "nan":
        return ""
    s = re.sub(r"[\s\-_.·/()]", "", raw).lower()
    if not s:            # only dashes or dots: nothing filled in
        return ""
    for code, words in _STAGE_WORDS:
        for w in words:
            short = w.isascii() and len(w) <= 3     # 'a', 'b', 'na' must be the whole value
            if s == w or (not short and s.startswith(w)):
                return code
    return raw


def stage_label(code: str, lang: str = "ko") -> str:
    return STAGE_LABEL.get(lang, {}).get(code, code)


def stage_order(code: str) -> int:
    return STAGES.index(code) if code in STAGES else (len(STAGES) if code else len(STAGES) + 1)


def stage_counts(values) -> list[tuple[str, int]]:
    """How many companies at each stage, earliest first, then other written values, then '' (not filled in)."""
    c = Counter(str(v or "").strip() for v in values)
    return sorted(c.items(), key=lambda kv: (stage_order(kv[0]), kv[0]))


# Column order (tables, Excel, saved rows): the fields you scan first come first.
ORDER = {
    "startup": ["Company (EN)", "Company (KR)", "Stage", "Tags", "One-liner", "One-liner (KR)", "CEO", "CEO (EN)", "Founded", "Employees",
                "Location", "Website", "Biz No.", "Description", "Description (KR)", "Product", "Revenue", "Raised", "Last round", "Investors",
                "Raising", "Global", "IP", "Contact", "Email", "Phone", "Presenter", "Booth", "Deck", "Logo", "Notes"],
    "partner": ["Organisation", "Type", "Outreach", "Contact", "Title", "Email", "Phone", "Country", "Prefers", "Only meets",
                "Excludes", "Website", "Logo", "Notes"],
}

# How a profile groups them, one tab each. Fields the team added go to the notes tab.
GROUPS = {
    "startup": [
        ("basic", ["Company (EN)", "Company (KR)", "CEO", "CEO (EN)", "Founded", "Employees", "Location", "Biz No.",
                   "Website", "Logo"]),
        ("business", ["One-liner", "One-liner (KR)", "Tags", "Description", "Description (KR)", "Product", "Global",
                      "IP"]),
        ("invest", ["Stage", "Raised", "Last round", "Revenue", "Investors", "Raising"]),
        ("contact", ["Contact", "Email", "Phone", "Presenter", "Booth", "Deck"]),
        ("notes", ["Notes"]),
    ],
    "partner": [
        ("basic", ["Organisation", "Type", "Country", "Website", "Logo"]),
        ("people", ["Outreach", "Contact", "Title", "Email", "Phone"]),
        ("match", ["Prefers", "Only meets", "Excludes"]),
        ("notes", ["Notes"]),
    ],
}
LONG = {"Description", "Description (KR)", "Product", "Global", "IP", "Investors", "Raising", "Notes"}   # several lines
WIDE = {"One-liner", "One-liner (KR)", "Tags", "Prefers", "Only meets", "Excludes", "Logo"}                     # one line, full width


def fields(kind: str) -> list[str]:
    return list(ORDER[kind])


def _hangul(t: str) -> bool:
    return any("\uac00" <= ch <= "\ud7a3" for ch in t)


def tags_of(v) -> list[str]:
    """'AI, B2B' or 'AI/B2B' -> two tags. A bilingual pair ('AI / 인공지능') is one tag, written the first way."""
    out = []
    for piece in re.split(r"[,;\n]", str(v or "")):
        parts = [p.strip() for p in piece.split("/") if p.strip()]
        if len(parts) == 2 and _hangul(parts[0]) != _hangul(parts[1]):
            parts = parts[:1]
        out += [p for p in parts if p not in out]
    return out


_LEGAL = re.compile(r"주식회사|유한회사|\(주\)|㈜|\(유\)|co\.?,?\s*ltd\.?|corp(oration)?\.?|inc\.?|ltd\.?|llc|gmbh|pte\.?|\bco\b\.?",
                    re.I)


def name_key(v) -> str:
    """'(주)블루디바이스\n*혁신상 수상' and '블루디바이스', 'BLUEDEVICE Co.,Ltd.' and 'Bluedevice' match."""
    first = str(v or "").strip().split("\n")[0]
    first = re.sub(r"\*.*$", "", first)
    return re.sub(r"[\W_]+", "", _LEGAL.sub("", first)).lower()


_NOISE = re.compile(r"\((?:[^()]*?(?:optional|max|up to|words|선택|이내|최대|any language)[^()]*)\)", re.I)


def clean_header(h: str) -> str:
    """A form question as a field name: 'Top deal types you want at CES (up to 3) | CES에서 원하는 협력 유형' ->
    'Top deal types you want at CES'; '... at CES | ... [Q&A | 질의응답]' -> '... at CES (Q&A)'."""
    h = " ".join(str(h).split())
    suffix = ""
    m = re.search(r"\[([^\]|]+?)\s*(?:\|[^\]]*)?\]\s*$", h)
    if m:
        suffix, h = m.group(1).strip(), h[:m.start()].strip()
    if "|" in h:
        h = h.split("|")[0].strip()
    elif " / " in h:
        left, right = h.split(" / ", 1)
        if _hangul(right) and not _hangul(left):
            h = left.strip()
    h = " ".join(_NOISE.sub("", h).split()).strip(" ,.:;/?")
    if len(h) > 60:
        h = h[:60].rsplit(" ", 1)[0] + "…"
    return f"{h} ({suffix})" if suffix else h
