"""Reading an official letter (공문): its text from a PDF, 한글 (.hwp / .hwpx), Word or text file, and the facts a
quote or a new program needs from it.

No AI: Korean official letters follow one layout (행정업무의 운영 및 혁신에 관한 규정), so the facts sit in
predictable places. 수신 and 제목 open the letter, the body lists 가. 나. 다. items such as 사업명, 사업기간,
소요예산 and 과업내용, and the sender's title (…원장, …센터장) closes it above the 시행 line. What is not found
is left empty for a person to fill in; nothing is guessed beyond the text.
"""
from __future__ import annotations

import io
import re
import zipfile
from datetime import date

SUFFIXES = ("hwp", "hwpx", "pdf", "docx", "txt")


# ---------------------------------------------------------------------------------------------- text out of files
def read_text(name: str, data: bytes) -> str:
    """The plain text of an uploaded letter. Raises ValueError with a short reason when it cannot be read."""
    ext = (name.rsplit(".", 1)[-1] if "." in name else "").lower()
    if ext in ("hwp", "hwpx"):
        from hwpx import HwpxDocument
        try:
            doc = HwpxDocument.open(io.BytesIO(data))
        except Exception as e:  # noqa: BLE001
            raise ValueError(f"hwp: {e}") from e
        return doc.text.plain()
    if ext == "pdf":
        from pypdf import PdfReader
        reader = PdfReader(io.BytesIO(data))
        text = "\n".join((p.extract_text() or "") for p in reader.pages[:20])
        if not text.strip():
            raise ValueError("scanned")   # a picture of a letter: no text to read
        return text
    if ext == "docx":
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            xml = z.read("word/document.xml").decode("utf-8", "ignore")
        xml = re.sub(r"</w:p>", "\n", xml)
        xml = re.sub(r"<w:tab/>", "\t", xml)
        return re.sub(r"<[^>]+>", "", xml)
    if ext in ("txt", ""):
        for enc in ("utf-8", "cp949", "euc-kr"):
            try:
                return data.decode(enc)
            except UnicodeDecodeError:
                continue
    raise ValueError("type")


# ---------------------------------------------------------------------------------------------- small readers
def _spaced(word: str) -> str:
    """'사업명' also matches '사 업 명' (letters spread out to line up, as letters often are)."""
    return r"\s*".join(map(re.escape, word))


MARK = r"(?:[가-하]\.|[가-하]\)|\(?[0-9]{1,2}[.)]|\([가-하]\)|[①-⑳]|[-·•○◦□■▪※*])?\s*"


def _field(lines: list[str], labels: tuple[str, ...], loose: bool = False) -> tuple[str, int]:
    """The text after 'label :' on the first line that has one of the labels, and that line's index. A label alone
    on its line (a list follows) gives ''. loose: the label may be followed by spaces instead of a colon, as 수신
    and 제목 usually are."""
    lab = r"(?:" + "|".join(_spaced(x) for x in labels) + r")"
    sep = r"(?:\s*[:：]\s*|\s+)" if loose else r"\s*[:：]\s*"
    pat = re.compile(r"^" + MARK + lab + r"(?:" + sep + r"(.*)|\s*)$")
    for i, ln in enumerate(lines):
        m = pat.match(ln)
        if m:
            return (m.group(1) or "").strip(), i
    return "", -1


DATE_PATS = [
    re.compile(r"(?P<y>20\d{2})\s*[.\-/년]\s*(?P<m>\d{1,2})\s*[.\-/월]\s*(?P<d>\d{1,2})\s*일?\.?"),
    re.compile(r"[’'‘](?P<y>\d{2})\s*\.\s*(?P<m>\d{1,2})\s*\.\s*(?P<d>\d{1,2})\.?"),
]


def dates_in(s: str) -> list[date]:
    out = []
    for pat in DATE_PATS:
        for m in pat.finditer(s or ""):
            y = int(m.group("y"))
            y = y + 2000 if y < 100 else y
            try:
                out.append((m.start(), date(y, int(m.group("m")), int(m.group("d")))))
            except ValueError:
                continue
    return [d for _, d in sorted(out)]


def month_end(s: str) -> date | None:
    """'2027. 1.' (a month with no day) as the month's last day, for a period's end."""
    m = re.search(r"(20\d{2})\s*[.년]\s*(\d{1,2})\s*[.월]?\s*$", (s or "").strip())
    if not m:
        return None
    y, mo = int(m.group(1)), int(m.group(2))
    if not 1 <= mo <= 12:
        return None
    nxt = date(y + (mo == 12), mo % 12 + 1, 1)
    return date.fromordinal(nxt.toordinal() - 1)


UNITS = {"원": 1, "천원": 1_000, "만원": 10_000, "백만원": 1_000_000, "천만원": 10_000_000, "억원": 100_000_000,
         "억": 100_000_000}


def amount_in(s: str) -> int | None:
    """The first sum of money: '금55,000,000원', '55,000천원', '5.5억원', '5,500만원'."""
    m = re.search(r"([0-9][0-9,]*(?:\.[0-9]+)?)\s*(백만원|천만원|천원|만원|억원|억|원)", s or "")
    if not m:
        return None
    try:
        v = float(m.group(1).replace(",", ""))
    except ValueError:
        return None
    return int(round(v * UNITS[m.group(2)]))


def vat_in(s: str) -> bool | None:
    m = re.search(r"부가\s*(?:가치)?\s*세\s*(포함|별도|제외)|VAT\s*(포함|별도|included|excluded)", s or "", re.I)
    if not m:
        return None
    w = (m.group(1) or m.group(2) or "").lower()
    return w in ("포함", "included")


HEAD = re.compile(r"^[가-힣A-Za-z0-9·()\s]{2,40}?(?:원장|센터장|이사장|본부장|사업단장|단장|청장|총장|시장|도지사|군수|구청장|"
                  r"장관|위원장|회장|대표이사|대표|원|장)$")
ORG_END = ("원", "센터", "청", "부", "처", "시", "도", "군", "구", "공사", "공단", "재단", "협회", "학교", "대학교", "위원회",
           "기관", "본부", "사업단", "진흥원", "연구원", "회사", "그룹")


def _clean_title(s: str) -> str:
    s = re.sub(r"\s+", " ", s or "").strip(" .")
    s = re.sub(r"\s*(?:관련\s*)?(?:견적서?|견적\s*서)\s*(?:제출|송부)?\s*(?:요청|의뢰|안내)(?:의\s*건)?$", "", s)
    s = re.sub(r"\s*(?:제출|협조|참가|신청)\s*(?:요청|안내)(?:의\s*건)?$", "", s)
    return s.strip(" .")


def _items_after(lines: list[str], start: int, first: str) -> list[str]:
    """The list under a '라. 과업내용' line: its own text when there is any, then the deeper items under it, up to
    the next item of the same level (마., 3.) or the 붙임 line."""
    out = []
    if first:
        out += [x.strip() for x in re.split(r"[,，;]|\s·\s", first) if len(x.strip()) > 1]
    for ln in lines[start + 1:start + 40]:
        if not ln:
            continue
        if re.match(r"^(?:[가-하]\.|\d+\.\s|붙\s*임|끝\.|※\s*붙임)", ln) or re.match(r"^" + MARK + r"[가-힣 ]{2,8}\s*[:：]", ln):
            break
        m = re.match(r"^(?:\(?\d{1,2}\)|[①-⑳]|[가-하]\)|\([가-하]\)|[-·•○◦▪])\s*(.+)$", ln)
        if not m:
            if out:
                break
            continue
        txt = m.group(1).strip()
        if txt and len(txt) > 1:
            out.append(txt)
    return out[:15]


# ---------------------------------------------------------------------------------------------- the facts
def parse(text: str) -> dict:
    """What a quote or a new program needs, from the letter's text. Empty values where the letter says nothing."""
    t = (text or "").replace("\r", "\n").replace("：", ":").replace(" ", " ")
    t = re.sub(r"[ \t]+", " ", t)
    lines = [ln.strip() for ln in t.split("\n")]
    joined = "\n".join(lines)
    out: dict = {"sender": "", "head": "", "to": "", "subject": "", "project": "", "period": "", "start": None,
                 "end": None, "budget": None, "budget_text": "", "vat": None, "due": None, "tasks": [],
                 "startups": None, "contact": "", "phone": "", "email": "", "doc_no": "", "issued": None,
                 "asks_quote": "견적" in joined}

    nonempty = [ln for ln in lines if ln]
    # the sender: the organisation named at the top (before 수신)
    for ln in nonempty[:6]:
        if re.match(r"^(수\s*신|제\s*목|\(경유\))", ln):
            break
        if 2 <= len(ln) <= 40 and ln.endswith(ORG_END) and not re.search(r"\d{2,}", ln):
            out["sender"] = ln
            break

    to, _ = _field(lines, ("수신자", "수신"), loose=True)
    out["to"] = re.sub(r"\(경유\).*$", "", to).strip()
    subject, _ = _field(lines, ("제목", "건명"), loose=True)
    if not subject:
        m = re.search(r"제\s*목\s+(.+)", joined)
        subject = m.group(1).strip() if m else ""
    out["subject"] = re.sub(r"\s+", " ", subject).strip()

    project, _ = _field(lines, ("사업명", "과업명", "용역명", "행사명", "사업명칭", "과제명", "건명"))
    if not project:
        m = re.search(r"[「『](.+?)[」』]", out["subject"] or joined)
        project = m.group(1) if m else _clean_title(out["subject"])
    out["project"] = _clean_title(project.strip("「」『』 "))

    period, _ = _field(lines, ("사업기간", "과업기간", "용역기간", "계약기간", "수행기간", "행사기간", "추진기간", "기간", "일시"))
    out["period"] = period
    ds = dates_in(period)
    if period:
        a, _, b = period.partition("~")
        da, db = dates_in(a), dates_in(b)
        out["start"] = da[0] if da else None
        out["end"] = db[-1] if db else (month_end(b) if b else (ds[-1] if len(ds) > 1 else None))
        if not out["start"] and not b and ds:
            out["start"] = ds[0]

    money, _ = _field(lines, ("소요예산", "사업예산", "사업비", "총사업비", "예산", "추정가격", "추정금액", "기초금액",
                              "계약금액", "예정금액", "용역비", "지원금액", "금액"))
    if not money:
        m = re.search(r"(?:소요\s*예산|사업비|예산|추정\s*가격|기초\s*금액|용역비)[^\n]{0,20}?(금\s*[0-9][0-9,]*\s*원[^\n]*)", joined)
        money = m.group(1) if m else ""
    out["budget"] = amount_in(money)
    out["budget_text"] = money.strip()
    out["vat"] = vat_in(money) if money else vat_in(joined)

    # the deadline: a date followed by 까지 near 제출, or a 제출기한 line
    due, _ = _field(lines, ("제출기한", "제출기일", "제출일시", "마감일", "접수기한", "제출마감"))
    dd = dates_in(due)
    if not dd:
        for m in re.finditer(r"((?:20\d{2}|[’'‘]\d{2})\s*[.\-/년][^\n]{0,20}?)(?:\([^)]{1,4}\))?\s*(?:\d{1,2}:\d{2})?\s*까지", joined):
            dd = dates_in(m.group(1))
            if dd:
                break
    out["due"] = dd[0] if dd else None

    first, i = _field(lines, ("과업내용", "사업내용", "주요내용", "과업범위", "용역내용", "세부내용", "추진내용", "주요과업",
                              "과업", "지원내용", "운영내용"))
    if i >= 0:
        out["tasks"] = _items_after(lines, i, first)

    m = re.search(r"(\d{1,4})\s*개\s*(?:사|기업|社|팀)", joined)
    out["startups"] = int(m.group(1)) if m else None

    # the closing: the sender's title above 시행 / 담당 lines
    stop = len(nonempty)
    for j, ln in enumerate(nonempty):
        if re.match(r"^(시\s*행|기\s*안|담\s*당|협\s*조|검\s*토|접\s*수|우\s*\d)", ln) and j > len(nonempty) // 2:
            stop = j
            break
    for ln in reversed(nonempty[max(0, stop - 6):stop]):
        cand = re.sub(r"\s*\(?직인(?:생략)?\)?$", "", ln).strip()
        if HEAD.match(cand) and not re.search(r"\d", cand) and len(cand) <= 40 and not cand.startswith(("붙", "끝")):
            out["head"] = re.sub(r"\s+", "", cand) if len(cand) <= 20 else cand
            break
    if not out["sender"] and out["head"]:
        out["sender"] = re.sub(r"(원장|센터장|이사장|본부장|사업단장|단장|청장|총장|시장|도지사|군수|구청장|장관|위원장|회장|대표이사|장)$",
                               lambda mm: "원" if mm.group(1) == "원장" else "", out["head"]).strip()

    m = re.search(r"시\s*행\s+([^\s(]+)\s*\(\s*((?:20\d{2})[^)]*)\)", joined)
    if m:
        out["doc_no"] = m.group(1)
        di = dates_in(m.group(2))
        out["issued"] = di[0] if di else None
    m = re.search(r"(?:전화(?:번호)?|Tel|TEL)\s*[:.]?\s*(0\d{1,2}[-)\s]?\d{3,4}[-\s]?\d{4})", joined)
    out["phone"] = m.group(1) if m else ""
    m = re.search(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}", joined)
    out["email"] = m.group(0) if m else ""
    m = re.search(r"담\s*당(?:자)?\s*[:]?\s*([가-힣]{2,4})(?=\s|$)", joined)
    out["contact"] = m.group(1) if m else ""
    return out


def recipient(f: dict) -> str:
    """Whom a quote is addressed to: the sender's title (…원장) when the letter closes with it, else the sender."""
    return f.get("head") or f.get("sender") or ""


def found_count(f: dict) -> int:
    keys = ("sender", "head", "subject", "project", "period", "budget", "due", "tasks", "startups")
    return sum(1 for k in keys if f.get(k))
