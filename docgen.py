"""Report and intake documents: Markdown built from program data, exported as 한글 (.hwpx).

The .hwpx file is made with python-hwpx-automation's government report look (title band, numbered section
boxes, □ / - / · bullets, ruled tables, page numbers), then checked with python-hwpx's open-safety check.
"""
from __future__ import annotations

import io
from collections import Counter
from datetime import date

import company

L = {  # (ko, en)
    "name": ("사업명", "Program"), "client": ("발주처", "Client"), "period": ("사업기간", "Period"),
    "startups": ("참가기업", "Startups"), "lead": ("수행", "Run by"), "goal": ("사업 목적", "Objective"),
    "fields": ("분야", "Sectors"), "stage": ("단계", "Stage"), "when": ("기간", "Dates"), "status": ("상태", "Status"),
    "note": ("비고", "Notes"), "kpi": ("지표", "Indicator"), "target": ("목표", "Target"), "actual": ("실적", "Actual"),
    "rate": ("달성률", "Achieved"), "company": ("기업명", "Company"), "meet": ("미팅", "Meetings"),
    "done": ("완료", "Done"), "noshow": ("노쇼", "No-show"), "up": ("예정", "Upcoming"), "intake": ("Intake", "Intake"),
    "outcome": ("주요 성과", "Key outcomes"), "partner": ("파트너", "Partner"), "type": ("유형", "Type"),
    "date": ("일자", "Date"), "count_co": ("{n}개사", "{n} companies"), "count_case": ("{n}건", "{n}"),
    "of_stages": ("총 {n}단계 중 {d}단계 완료 (기준일 {a})", "{d} of {n} stages done (as of {a})"),
    "total_meet": ("총 미팅 {n}건 (완료 {d}, 노쇼 {x}, 진행·예정 {u})",
                   "{n} meetings in total ({d} done, {x} no-shows, {u} upcoming or ongoing)"),
    "partners_n": ("참여 파트너 {n}곳", "{n} partners took part"),
    "no_match": ("연결된 비즈매칭 일정이 없음", "No business matching event is linked"),
    "no_kpi": ("설정된 성과 지표 없음", "No indicators set"),
    "pending": ("{s} ({d}) 예정", "{s} ({d})"),
    "no_pending": ("남은 단계 없음", "No remaining stages"),
    "write_here": ("※ 성과 분석과 제언을 작성해 주세요 (AI 초안 사용 가능)",
                   "※ Write the analysis and recommendations here (AI draft available)"),
    "done_intake": ("완료", "Done"), "todo_intake": ("미완료", "Not yet"),
    "info": ("기업 기본 정보", "Company profile"), "overview_i": ("인터뷰 개요", "Interview"),
    "qa": ("질의응답", "Questions and answers"), "summary": ("요약", "Summary"), "memo": ("메모", "Notes"),
    "i_date": ("일시", "Date"), "i_by": ("면담자", "Interviewer"), "i_with": ("참석자", "Attendees"),
    "ceo": ("대표자", "CEO"), "kr": ("국문명", "Korean name"), "web": ("웹사이트", "Website"),
    "no_answer": ("(답변 없음)", "(no answer)"),
    "bg_write": ("※ 추진 배경과 필요성, 사업 목적을 작성해 주세요 (AI 초안 사용 가능)",
                 "※ Write the background and objectives here (AI draft available)"),
    "expect_write": ("※ 기대 효과를 작성해 주세요 (AI 초안 사용 가능)", "※ Write the expected impact here (AI draft available)"),
    "q_cat": ("구분", "Category"), "q_item": ("내역", "Item"), "q_price": ("단가", "Unit price"), "q_qty": ("수량", "Qty"),
    "q_amount": ("금액", "Amount"), "subtotal": ("소계", "Subtotal"), "vat": ("부가세 (10%)", "VAT (10%)"),
    "total": ("합계", "Total"), "budget_text": ("총 사업비", "Total budget"), "no_quote": ("견적 항목 없음", "No quote items yet"),
    "pm": ("PM", "PM"), "team": ("팀원", "Team"), "owner": ("담당", "Owner"), "by_stage": ("단계별 담당", "Owners by stage"),
    "invest": ("투자 단계", "Funding stage"), "content": ("내용", "Details"), "no": ("No", "No"),
    "co_status": ("참가기업 현황", "Companies at a glance"), "co_each": ("기업별 소개", "Company profiles"),
    "co_total": ("총 {n}개사 ({a} 기준)", "{n} companies (as of {a})"),
    "co_overview": ("기업 개요", "Company overview"), "co_business": ("사업 소개", "Business"),
    "co_invest": ("투자 현황", "Funding"), "co_programs": ("프로그램 참여", "Programs"),
    "co_contact": ("담당자 연락처", "Contact"), "meet_n": ("비즈매칭 미팅 {n}건 (완료 {d}건)", "{n} business meetings ({d} done)"),
    "intake_done": ("Intake 인터뷰 완료", "Intake interview done"), "outcome_list": ("성과", "Outcomes"),
    "booklet": ("참가기업 소개 자료", "Company booklet"),
    "g_purpose": ("사업 목적", "Objectives"), "g_facts": ("사업 개요", "Program at a glance"),
    "g_system": ("추진 체계", "Who ran it"), "g_sched": ("추진 일정", "Schedule"),
    "g_detail": ("세부 추진 내용", "What was done"), "g_kpi": ("성과 지표 달성 현황", "Indicators achieved"),
    "g_match": ("비즈매칭 성과", "Business matching"), "g_cases": ("주요 성과 사례", "Key outcomes"),
    "g_quali": ("정성적 성과", "Other results"), "g_problems": ("추진상 문제점", "Issues"),
    "g_improve": ("개선방안", "Improvements"), "g_org": ("수행기관", "Run by"), "g_cost": ("사업비", "Budget"),
    "g_item": ("구분", "Item"), "g_main": ("주요 내용", "What happened"), "g_result": ("추진 결과", "Result"),
    "g_kpi_sum": ("총 {n}개 지표 중 {m}개 목표 달성", "{m} of {n} indicators met"),
    "g_match_sum": ("1:1 비즈매칭 총 {n}건 진행 (완료 {d}건, 노쇼 {x}건, 진행·예정 {u}건)",
                    "{n} one-to-one meetings ({d} done, {x} no-shows, {u} upcoming)"),
    "g_partners": ("참여 파트너 {n}개사", "{n} partners took part"),
    "g_top_partner": ("주요 상담 파트너", "Main partners"), "g_counsel": ("상담", "Meetings"),
    "g_no_cases": ("※ 성과·KPI 탭에 성과(MOU, PoC, 투자 등)를 기록하면 여기에 정리됩니다",
                   "※ Outcomes recorded in Results & KPIs (MOUs, PoCs, investment) are listed here"),
    "g_quali_write": ("※ 참가기업 만족도, 언론 보도, 후속 협력 등 정성적 성과를 작성해 주세요",
                      "※ Write other results here: satisfaction, press, follow-up partnerships"),
    "g_unit": ("(단위: 원)", "(in KRW)"), "g_budget_col": ("예산", "Budget"), "g_spent": ("집행액", "Spent"),
    "g_left": ("잔액", "Left"), "g_rate": ("집행률", "Spent %"), "g_sum": ("합계", "Total"),
    "g_budget_sum": ("총 사업비 {b}원 중 {s}원 집행 (집행률 {r})", "{s} of {b} spent ({r})"),
    "g_evidence": ("※ 집행 증빙 서류는 별도 첨부", "※ Receipts are attached separately"),
    "g_no_budget": ("※ 견적서 탭에 항목을 넣으면 예산 표가 만들어집니다", "※ Add items in the Quote tab to build this table"),
    "g_noshow": ("비즈매칭 노쇼 {x}건 발생 (전체의 {r}%)", "{x} meetings were no-shows ({r}%)"),
    "g_delay": ("{s} 일정 지연 (예정 {d})", "{s} ran late (due {d})"),
    "g_problem_write": ("※ 사업 추진 중 어려웠던 점을 작성해 주세요", "※ Write what was hard while running the program"),
    "g_improve_write": ("※ 다음 사업에서 보완할 점을 작성해 주세요", "※ Write what to do better next time"),
    "g_follow_write": ("※ 참가기업 후속 지원 계획(후속 미팅, 투자 연계, 현지 진출 지원 등)을 작성해 주세요",
                       "※ Write the follow-up support planned (follow-up meetings, investor links, market entry)"),
    "g_annex1": ("[붙임 1] 참가기업 현황", "[Attachment 1] Participating companies"),
    "g_annex2": ("[붙임 2] 비즈매칭 상담 실적", "[Attachment 2] Business matching by company"),
    "g_annex3": ("[붙임 3] 사진 자료", "[Attachment 3] Photos"),
    "g_photos": ("※ 행사 사진을 붙여 주세요", "※ Add event photos here"),
    "g_loc": ("소재지", "Location"), "g_vat_in": ("부가세 포함", "VAT included"), "g_vat_out": ("부가세 별도", "VAT excluded"),
    "g_purpose_write": ("※ 사업 목적을 작성해 주세요", "※ Write the program's objectives here"),
}

CURRENCY = {"KRW": ("원", "KRW"), "USD": ("USD", "USD"), "SGD": ("SGD", "SGD")}


def money(v, cur: str = "KRW") -> str:
    try:
        f = float(v or 0)
    except (TypeError, ValueError):
        return str(v)
    return f"{f:,.0f}" if cur == "KRW" or f == int(f) else f"{f:,.2f}"


DIGITS = "영일이삼사오육칠팔구"


def kor_amount(n) -> str:
    """55000000 -> '오천오백만' (as in 일금 오천오백만원정). 일 is written before 십, 백 and 천, as money is."""
    try:
        n = int(round(float(n or 0)))
    except (TypeError, ValueError):
        return ""
    if n <= 0:
        return "영"
    out, g = [], 0
    while n > 0:
        part = n % 10000
        if part:
            w = ""
            for i, u in enumerate(("천", "백", "십", "")):
                d = (part // 10 ** (3 - i)) % 10
                if d:
                    w += DIGITS[d] + u
            out.append(w + ("", "만", "억", "조", "경")[g])
        n //= 10000
        g += 1
    return "".join(reversed(out))


def pct(a, b) -> str:
    try:
        return f"{float(a) / float(b) * 100:.1f}%" if float(b) else "-"
    except (TypeError, ValueError):
        return "-"


def quote_lines(q: dict) -> list[dict]:
    """The quote's items with their amounts (unit price x quantity)."""
    out = []
    for it in (q or {}).get("items") or []:
        if not (it.get("item") or it.get("cat")):
            continue
        try:
            amt = float(it.get("price") or 0) * float(it.get("qty") or 0)
        except (TypeError, ValueError):
            amt = 0.0
        out.append({**it, "amount": amt})
    return out


def quote_totals(q: dict) -> tuple[float, float, float]:
    sub = 0.0
    for it in (q or {}).get("items") or []:
        try:
            sub += float(it.get("price") or 0) * float(it.get("qty") or 0)
        except (TypeError, ValueError):
            pass
    vat = round(sub * 0.1, 2) if (q or {}).get("vat", True) else 0.0
    return sub, vat, sub + vat


def tr(key: str, lang: str, **kw) -> str:
    ko, en = L[key]
    s = ko if lang == "ko" else en
    return s.format(**kw) if kw else s


def esc(v) -> str:
    """Text that goes inside Markdown: no line breaks, no table pipes, no accidental markup."""
    s = "" if v is None else str(v)
    s = s.replace("\r", " ").replace("\n", " ").replace("|", "/").strip()
    for ch in ("*", "_", "`"):
        s = s.replace(ch, "\\" + ch)
    return s


def md_table(headers: list[str], rows: list[list], blank: str = "-") -> str:
    if not rows:
        return ""
    out = ["| " + " | ".join(esc(h) for h in headers) + " |", "|" + "---|" * len(headers)]
    out += ["| " + " | ".join(esc(c) if esc(c) else blank for c in r) + " |" for r in rows]
    return "\n".join(out)


def kdate(d) -> str:
    """2026-11-28 -> 2026. 11. 28. (Korean report style)"""
    if not d:
        return ""
    if isinstance(d, str):
        try:
            d = date.fromisoformat(d[:10])
        except ValueError:
            return d
    return f"{d.year}. {d.month}. {d.day}."


def short(d) -> str:
    if not d:
        return ""
    if isinstance(d, str):
        try:
            d = date.fromisoformat(d[:10])
        except ValueError:
            return d
    return f"{d.month}. {d.day}."


# ---------------------------------------------------------------- report sections (data drafts)
SECTIONS = {
    "proposal": [("background", "추진 배경 및 목적", "Background and objectives"), ("overview", "사업 개요", "Program overview"),
                 ("plan", "세부 추진 내용", "What we will do"), ("schedule", "추진 일정", "Schedule"),
                 ("team", "수행 체계", "Team"), ("budget", "소요 예산", "Budget"), ("outcomes", "기대 성과", "Expected results")],
    "interim": [("overview", "사업 개요", "Program overview"), ("progress", "추진 경과", "Progress"),
                ("kpi", "주요 성과 지표", "Key indicators"), ("matching", "비즈매칭 결과", "Business matching"),
                ("startups", "참가기업별 현황", "Startups"), ("next", "향후 계획", "Next steps")],
    "final": [("g_overview", "사업 개요", "Program overview"), ("g_progress", "추진 경과", "Progress"),
              ("g_results", "사업 성과", "Results"), ("g_startups", "참가기업별 성과", "Results by startup"),
              ("g_budget", "예산 집행 현황", "Budget spent"), ("g_issues", "문제점 및 개선방안", "Issues and improvements"),
              ("g_next", "향후 계획", "Next steps"), ("g_annex", "붙임", "Attachments")],
}

AI_HINTS = {  # what the AI should write in each section
    "g_overview": ("사업 목적을 2~4개 글머리표로 쓰고, 사업명·기간·발주기관·수행기관·참가기업·사업비 표와 추진 체계를 정리",
                   "Objectives in 2 to 4 bullets, a table of program facts, and who ran it"),
    "g_progress": ("단계별 일정 표와 단계마다 한 일을 개조식으로 정리. 지연은 (확인 필요)", "Schedule table and what each stage did"),
    "g_results": ("성과 지표 목표 대비 실적 표, 비즈매칭 실적, 주요 성과 사례를 개조식으로. 숫자는 바꾸지 말 것",
                  "Indicators against targets, matching results and key outcomes; never change a number"),
    "g_startups": ("기업별 성과 표를 쓰고 눈에 띄는 기업 2~3곳을 글머리표로", "A results table by startup and 2 or 3 highlights"),
    "g_budget": ("예산 대비 집행 표와 집행률. 금액은 절대 바꾸지 말 것", "Budget against spending; never change an amount"),
    "g_issues": ("추진상 문제점과 개선방안을 각각 2~3개씩. 근거 없는 내용은 (확인 필요)", "2 or 3 issues and improvements each"),
    "g_next": ("남은 일정과 참가기업 후속 지원 계획을 정리", "Remaining stages and follow-up support"),
    "g_annex": ("붙임 표는 그대로 둘 것", "Keep the attachment tables as they are"),
    "overview": ("사업명, 발주처, 기간, 참가기업 수와 분야 분포, 사업 목적을 3~6개 글머리표로 정리",
                 "Program, client, dates, number of startups and sectors, objective, in 3 to 6 bullets"),
    "progress": ("완료된 단계와 진행 중인 단계를 날짜와 함께 정리하고, 일정 지연이 있으면 사유를 (확인 필요)로 표시",
                 "Completed and ongoing stages with dates; flag delays with (to be confirmed)"),
    "kpi": ("지표별 목표 대비 실적과 달성률을 표로 쓰고, 눈에 띄는 점 2~3개를 글머리표로",
            "Targets against actuals as a table, then 2 or 3 bullets on what stands out"),
    "matching": ("미팅 총계, 완료와 노쇼, 많이 만난 기업과 파트너를 정리하고 후속 성과와 연결",
                 "Totals, done and no-shows, most active startups and partners, and follow-up outcomes"),
    "startups": ("기업별로 1~2줄씩 현황과 성과를 정리. intake 요약과 미팅, 성과 기록을 근거로",
                 "One or two lines per startup from the intake summary, meetings and outcomes"),
    "next": ("남은 단계와 날짜, 보완할 점을 정리", "Remaining stages with dates and what to improve"),
    "lessons": ("성과 분석, 잘된 점, 아쉬운 점, 다음 사업을 위한 제언을 정리",
                "Analysis, what worked, what did not, and recommendations for the next program"),
    "background": ("사업 목적 메모를 바탕으로 추진 배경, 필요성, 목적을 3~5개 글머리표로. 근거 없는 통계나 수치는 쓰지 말 것",
                   "Background, need and objectives in 3 to 5 bullets from the program notes; no invented statistics"),
    "plan": ("단계별 세부 추진 내용을 정리. 단계마다 1~2줄 설명과 체크리스트 항목을 하위 글머리표로",
             "What happens in each stage, one or two lines each, with the checklist items as sub bullets"),
    "schedule": ("단계별 일정을 표로 정리", "The stages and dates as a table"),
    "team": ("PM과 팀원, 역할 분담을 정리. 없는 사람을 만들지 말 것", "PM, team and roles; do not invent people"),
    "budget": ("견적 항목을 표로 정리하고 소계, 부가세, 합계를 표시. 금액은 절대 바꾸지 말 것",
               "The quote items as a table with subtotal, VAT and total; never change any amount"),
    "outcomes": ("성과 지표 목표를 표로 쓰고 기대 효과를 2~3개 글머리표로", "Indicator targets as a table, then 2 or 3 bullets on expected impact"),
}


def section_titles(kind: str, lang: str) -> list[tuple[str, str]]:
    return [(k, ko if lang == "ko" else en) for k, ko, en in SECTIONS[kind]]


def build_section(key: str, c: dict) -> str:
    """Markdown for one section, built only from the data (no AI)."""
    if key.startswith("g_"):
        return build_gov(key, c)
    lg, p = c["lang"], c["program"]
    if key == "overview":
        tags = Counter(t.strip() for s in c["startups"] for t in (s.get("tags") or "").split(",") if t.strip())
        top = ", ".join(f"{k} {v}" for k, v in tags.most_common(6))
        lines = [f"- {tr('name', lg)} : {esc(p.get('name'))}"]
        if p.get("client"):
            lines.append(f"- {tr('client', lg)} : {esc(p['client'])}")
        if p.get("start") or p.get("end"):
            lines.append(f"- {tr('period', lg)} : {kdate(p.get('start'))} ~ {kdate(p.get('end'))}")
        if c["startups"]:
            lines.append(f"- {tr('startups', lg)} : {tr('count_co', lg, n=len(c['startups']))}")
        if top:
            lines.append(f"  - {tr('fields', lg)} : {esc(top)}")
        dist = stage_line([s.get("stage") for s in c["startups"]], lg)
        if dist:
            lines.append(f"  - {tr('invest', lg)} : {esc(dist)}")
        if p.get("pm") or p.get("team"):
            lines.append(f"- {tr('lead', lg)} : {esc(', '.join(x for x in (p.get('pm'), p.get('team')) if x))}")
        if p.get("summary") and c.get("kind") != "proposal":   # the proposal has its own background section
            lines.append(f"- {tr('goal', lg)}")
            lines += [f"  - {esc(x.strip(' -•'))}" for x in str(p['summary']).splitlines() if x.strip()]
        return "\n".join(lines)
    if key == "progress":
        st_ = c["stages"]
        d = sum(1 for s in st_ if s.get("status") == "done")
        head = f"- {tr('of_stages', lg, n=len(st_), d=d, a=kdate(c['asof']))}"
        rows = [[s.get("name"), f"{short(s.get('start'))} ~ {short(s.get('due'))}".strip(" ~"), s.get("status_label"),
                 s.get("note")] for s in st_]
        return head + "\n\n" + md_table([tr("stage", lg), tr("when", lg), tr("status", lg), tr("note", lg)], rows)
    if key == "kpi":
        if not c["kpis"]:
            return f"- {tr('no_kpi', lg)}"
        rows = [[k["name"], f"{k['target_s']}", f"{k['actual_s']}", k["rate_s"]] for k in c["kpis"]]
        return md_table([tr("kpi", lg), tr("target", lg), tr("actual", lg), tr("rate", lg)], rows)
    if key == "matching":
        m = c["matching"]
        if not m["events"]:
            return f"- {tr('no_match', lg)}"
        by = m["by"]
        lines = [f"- {tr('total_meet', lg, n=m['total'], d=by.get('Done', 0), x=by.get('No-Show', 0), u=by.get('Scheduled', 0) + by.get('Ongoing', 0))}",
                 f"- {tr('partners_n', lg, n=len(m['partners']))}"]
        rows = [[s["name"], s["total"], s["done"], s["noshow"]] for s in
                sorted(m["startups"].values(), key=lambda x: (-x["total"], x["name"]))]
        return "\n".join(lines) + "\n\n" + md_table([tr("company", lg), tr("meet", lg), tr("done", lg), tr("noshow", lg)], rows)
    if key == "startups":
        rows = []
        for s in c["startups"]:
            ms = c["matching"]["startups"].get(s["key"], {})
            outs = [o for o in c["outcomes"] if o.get("startup_key") == s["key"]]
            rows.append([s["name"], s.get("tags"), company.stage_label(s.get("stage") or "", lg),
                         tr("done_intake" if c["intake"].get(s["key"], {}).get("status") == "done" else "todo_intake", lg),
                         f"{ms.get('done', 0)}/{ms.get('total', 0)}",
                         ", ".join(f"{o.get('type_label')} ({o.get('partner')})" for o in outs[:3])])
        return md_table([tr("company", lg), tr("fields", lg), tr("invest", lg), tr("intake", lg),
                         f"{tr('meet', lg)} ({tr('done', lg)})", tr("outcome", lg)], rows)
    if key == "next":
        rest = [s for s in c["stages"] if s.get("status") != "done"]
        if not rest:
            return f"- {tr('no_pending', lg)}"
        return "\n".join(f"- {tr('pending', lg, s=esc(s.get('name')), d=kdate(s.get('due')) or '-')}" for s in rest)
    if key == "lessons":
        lines = [f"- {esc(k['name'])} : {k['actual_s']} / {k['target_s']} ({k['rate_s']})" for k in c["kpis"]]
        return "\n".join(lines + ["", tr("write_here", lg)])
    if key == "background":
        pts = [x.strip(" -•") for x in str(p.get("summary") or "").splitlines() if x.strip()]
        return "\n".join([f"- {esc(x)}" for x in pts] + (["", tr("bg_write", lg)] if len(pts) < 2 else []))
    if key == "plan":
        out = []
        for s in c["stages"]:
            when = f"{short(s.get('start'))} ~ {short(s.get('due'))}".strip(" ~")
            out.append(f"- {esc(s.get('name'))}" + (f" ({when})" if when else ""))
            out += [f"  - {esc(x.get('text'))}" for x in s.get("checklist") or [] if x.get("text")]
            if s.get("note"):
                out.append(f"  - {esc(s['note'])}")
        return "\n".join(out) or "-"
    if key == "schedule":
        rows = [[s.get("name"), f"{kdate(s.get('start'))} ~ {kdate(s.get('due'))}".strip(" ~"), s.get("owner")]
                for s in c["stages"]]
        return md_table([tr("stage", lg), tr("when", lg), tr("owner", lg)], rows) or "-"
    if key == "team":
        lines = []
        if p.get("pm"):
            lines.append(f"- {tr('pm', lg)} : {esc(p['pm'])}")
        if p.get("team"):
            lines.append(f"- {tr('team', lg)} : {esc(p['team'])}")
        owners = sorted({s.get("owner") for s in c["stages"] if s.get("owner")})
        if owners:
            lines.append(f"- {tr('by_stage', lg)}")
            for o in owners:
                lines.append(f"  - {esc(o)} : {esc(', '.join(s['name'] for s in c['stages'] if s.get('owner') == o))}")
        return "\n".join(lines) or "-"
    if key == "budget":
        q = p.get("quote") or {}
        cur = q.get("currency") or "KRW"
        unit = CURRENCY.get(cur, (cur, cur))[0 if lg == "ko" else 1]
        items = [it for it in q.get("items") or [] if it.get("item") or it.get("cat")]
        if not items:
            return f"- {tr('budget_text', lg)} : {esc(p['budget'])}" if p.get("budget") else f"- {tr('no_quote', lg)}"
        rows = []
        for it in items:
            try:
                amt = float(it.get("price") or 0) * float(it.get("qty") or 0)
            except (TypeError, ValueError):
                amt = 0
            rows.append([it.get("cat"), it.get("item"), money(it.get("price"), cur),
                         f"{money(it.get('qty'), 'USD')}{(' ' + it['unit']) if it.get('unit') else ''}", money(amt, cur), it.get("note")])
        sub, vat, tot = quote_totals(q)
        rows.append(["", tr("subtotal", lg), "", "", money(sub, cur), ""])
        if q.get("vat", True):
            rows.append(["", tr("vat", lg), "", "", money(vat, cur), ""])
        rows.append(["", tr("total", lg), "", "", money(tot, cur), ""])
        return md_table([tr("q_cat", lg), tr("q_item", lg), f"{tr('q_price', lg)} ({unit})", tr("q_qty", lg),
                         f"{tr('q_amount', lg)} ({unit})", tr("note", lg)], rows, blank=" ")
    if key == "outcomes":
        rows = [[k["name"], k["target_s"]] for k in c["kpis"] if k.get("target_s") not in (None, "", "-")]
        tbl = md_table([tr("kpi", lg), tr("target", lg)], rows)
        return (tbl + "\n\n" if tbl else "") + tr("expect_write", lg)
    return ""


# ---------------------------------------------------------------- government result report (결과보고서)
# The layout Korean ministries and agencies ask for: Ⅰ 사업 개요, Ⅱ 추진 경과, Ⅲ 사업 성과, Ⅳ 참가기업별 성과,
# Ⅴ 예산 집행 현황, Ⅵ 문제점 및 개선방안, Ⅶ 향후 계획, then 붙임. Written 개조식: short lines that end in a noun
# (~함, ~완료, ~예정), □ then - then · by depth, dates as 2026. 12. 7., money with commas and (단위: 원).
# Only what the data says is written; where a person must add something, a ※ line says what.
def _stage_when(s: dict, long: bool = False) -> str:
    f = kdate if long else short
    a, b = f(s.get("start")), f(s.get("due"))
    return a if a and a == b else f"{a} ~ {b}".strip(" ~")


def tags_text(v, lg: str) -> str:
    """Fields in the report's language: 'Energy & climate / 에너지·기후' is 에너지·기후 in Korean and the first half
    in English."""
    import re
    out = []
    for piece in re.split(r"[,;\n]", str(v or "")):
        parts = [p.strip() for p in piece.split("/") if p.strip()]
        if len(parts) == 2 and any("\uac00" <= ch <= "\ud7a3" for ch in parts[1]) != any("\uac00" <= ch <= "\ud7a3" for ch in parts[0]):
            ko_part = parts[1] if any("\uac00" <= ch <= "\ud7a3" for ch in parts[1]) else parts[0]
            en_part = parts[0] if ko_part == parts[1] else parts[1]
            parts = [ko_part if lg == "ko" else en_part]
        out += [p for p in parts if p not in out]
    return ", ".join(out)


def budget_rows(c: dict) -> list[dict]:
    """The quote's items as budget lines, with what was spent on each (from the report's 집행액 boxes)."""
    q = c["program"].get("quote") or {}
    spend = c.get("spend") or {}
    rows = []
    for it in quote_lines(q):
        try:
            spent = float(spend.get(it.get("id")) or 0)
        except (TypeError, ValueError):
            spent = 0.0
        rows.append({"cat": it.get("cat") or "", "item": it.get("item") or "", "budget": it["amount"], "spent": spent,
                     "id": it.get("id")})
    return rows


def build_gov(key: str, c: dict) -> str:
    lg, p = c["lang"], c["program"]
    front = c.get("front") or {}
    if key == "g_overview":
        pts = [x.strip(" -•·□") for x in str(p.get("summary") or "").splitlines() if x.strip(" -•·□")]
        out = [f"### {tr('g_purpose', lg)}", ""]
        out += [f"- {esc(x)}" for x in pts] if pts else [tr("g_purpose_write", lg)]
        q = p.get("quote") or {}
        sub, vat, tot = quote_totals(q)
        cost = (f"금{money(tot)}원 ({tr('g_vat_in', lg) if q.get('vat', True) else tr('g_vat_out', lg)})"
                if tot else str(p.get("budget") or ""))
        rows = [[tr("name", lg), p.get("name")],
                [tr("period", lg), f"{kdate(p.get('start'))} ~ {kdate(p.get('end'))}".strip(" ~")],
                [tr("client", lg), p.get("client")], [tr("g_org", lg), front.get("org")],
                [tr("startups", lg), tr("count_co", lg, n=len(c["startups"])) if c["startups"] else ""],
                [tr("g_cost", lg), cost]]
        rows = [r for r in rows if str(r[1] or "").strip()]
        out += ["", f"### {tr('g_facts', lg)}", "", md_table([tr("q_cat", lg), tr("content", lg)], rows)]
        team = []
        if p.get("pm"):
            team.append(f"- {tr('pm', lg)} : {esc(p['pm'])}")
        if p.get("team"):
            team.append(f"- {tr('team', lg)} : {esc(p['team'])}")
        owners = sorted({s_.get("owner") for s_ in c["stages"] if s_.get("owner")})
        for o in owners:
            team.append(f"  - {esc(o)} : {esc(', '.join(s_['name'] for s_ in c['stages'] if s_.get('owner') == o))}")
        if team:
            out += ["", f"### {tr('g_system', lg)}", ""] + team
        return "\n".join(out)
    if key == "g_progress":
        st_ = c["stages"]
        rows = []
        for s_ in st_:
            items = [x.get("text") for x in s_.get("checklist") or [] if x.get("text")]
            main = " · ".join(items[:2]) + (f" 외 {len(items) - 2}건" if lg == "ko" and len(items) > 2 else
                                            f" and {len(items) - 2} more" if len(items) > 2 else "")
            rows.append([s_.get("name"), _stage_when(s_), main or s_.get("note") or "", s_.get("status_label")])
        out = [f"### {tr('g_sched', lg)}", "", md_table([tr("g_item", lg), tr("when", lg), tr("g_main", lg),
                                                          tr("g_result", lg)], rows) or "-", "", f"### {tr('g_detail', lg)}", ""]
        for s_ in st_:
            when = _stage_when(s_, long=True)
            out.append(f"- {esc(s_.get('name'))}" + (f" ({when})" if when else ""))
            out += [f"  - {esc(x.get('text'))}" for x in s_.get("checklist") or [] if x.get("text")]
            if s_.get("note"):
                out.append(f"  - {esc(s_['note'])}")
        return "\n".join(out)
    if key == "g_results":
        out = [f"### {tr('g_kpi', lg)}", ""]
        if c["kpis"]:
            out.append(md_table([tr("kpi", lg), tr("target", lg), tr("actual", lg), tr("rate", lg)],
                                [[k["name"], k["target_s"], k["actual_s"], k["rate_s"]] for k in c["kpis"]]))
            met = sum(1 for k in c["kpis"] if k.get("rate") is not None and k["rate"] >= 1)
            out += ["", f"- {tr('g_kpi_sum', lg, n=len(c['kpis']), m=met)}"]
        else:
            out.append(f"- {tr('no_kpi', lg)}")
        m = c["matching"]
        out += ["", f"### {tr('g_match', lg)}", ""]
        if m["events"]:
            by = m["by"]
            out += [f"- {tr('g_match_sum', lg, n=m['total'], d=by.get('Done', 0), x=by.get('No-Show', 0), u=by.get('Scheduled', 0) + by.get('Ongoing', 0))}",
                    f"- {tr('g_partners', lg, n=len(m['partners']))}"]
            top = sorted(m["startups"].values(), key=lambda x: (-x["total"], x["name"]))[:10]
            if top:
                out += ["", md_table([tr("company", lg), tr("g_counsel", lg), tr("done", lg), tr("g_top_partner", lg)],
                                     [[x["name"], x["total"], x["done"], ", ".join((x.get("partners") or [])[:3])] for x in top])]
        else:
            out.append(f"- {tr('no_match', lg)}")
        out += ["", f"### {tr('g_cases', lg)}", ""]
        if c["outcomes"]:
            for o in c["outcomes"]:
                bits = [esc(o.get("startup"))]
                if o.get("partner"):
                    bits.append(esc(o["partner"]))
                head = " × ".join(bits) + f" : {esc(o.get('type_label'))}"
                extra = ", ".join(x for x in (kdate(o.get("date")), esc(o.get("amount"))) if x)
                out.append(f"- {head}" + (f" ({extra})" if extra else ""))
                if o.get("note"):
                    out.append(f"  - {esc(o['note'])}")
        else:
            out.append(tr("g_no_cases", lg))
        out += ["", f"### {tr('g_quali', lg)}", "", tr("g_quali_write", lg)]
        return "\n".join(out)
    if key == "g_startups":
        rows = []
        for i, s_ in enumerate(c["startups"], 1):
            ms = c["matching"]["startups"].get(s_["key"], {})
            outs = [o for o in c["outcomes"] if o.get("startup_key") == s_["key"]]
            rows.append([i, s_["name"], tags_text(s_.get("tags"), lg), company.stage_label(s_.get("stage") or "", lg),
                         f"{ms.get('total', 0)} ({ms.get('done', 0)})",
                         ", ".join(f"{o.get('type_label')}" + (f" ({o.get('partner')})" if o.get("partner") else "")
                                   for o in outs[:3])])
        return md_table([tr("no", lg), tr("company", lg), tr("fields", lg), tr("invest", lg),
                         f"{tr('g_counsel', lg)} ({tr('done', lg)})", tr("outcome", lg)], rows) or "-"
    if key == "g_budget":
        rows = budget_rows(c)
        if not rows:
            return tr("g_no_budget", lg)
        q = p.get("quote") or {}
        tb = sum(r["budget"] for r in rows)
        ts = sum(r["spent"] for r in rows)
        body = [[r["cat"], r["item"], money(r["budget"]), money(r["spent"]), money(r["budget"] - r["spent"]),
                 pct(r["spent"], r["budget"])] for r in rows]
        if q.get("vat", True):
            vb = round(tb * 0.1)
            vs = round(ts * 0.1)
            body.append(["", tr("vat", lg), money(vb), money(vs), money(vb - vs), pct(vs, vb)])
            tb, ts = tb + vb, ts + vs
        body.append([tr("g_sum", lg), "", money(tb), money(ts), money(tb - ts), pct(ts, tb)])
        return "\n".join([tr("g_unit", lg), "",
                          md_table([tr("q_cat", lg), tr("q_item", lg), tr("g_budget_col", lg), tr("g_spent", lg),
                                    tr("g_left", lg), tr("g_rate", lg)], body, blank=" "),
                          "", f"- {tr('g_budget_sum', lg, b=money(tb), s=money(ts), r=pct(ts, tb))}", tr("g_evidence", lg)])
    if key == "g_issues":
        hints = []
        m = c["matching"]
        x = m["by"].get("No-Show", 0) if m["events"] else 0
        if x and m["total"]:
            hints.append(f"- {tr('g_noshow', lg, x=x, r=round(x / m['total'] * 100))}")
        today = c.get("asof") or ""
        for s_ in c["stages"]:
            if s_.get("status") != "done" and s_.get("due") and str(s_["due"]) < str(today):
                hints.append(f"- {tr('g_delay', lg, s=esc(s_.get('name')), d=kdate(s_.get('due')))}")
        return "\n".join([f"### {tr('g_problems', lg)}", ""] + hints + [tr("g_problem_write", lg), "",
                         f"### {tr('g_improve', lg)}", "", tr("g_improve_write", lg)])
    if key == "g_next":
        rest = [s_ for s_ in c["stages"] if s_.get("status") != "done"]
        lines = [f"- {tr('pending', lg, s=esc(s_.get('name')), d=kdate(s_.get('due')) or '-')}" for s_ in rest]
        return "\n".join(lines + ([""] if lines else []) + [tr("g_follow_write", lg)])
    if key == "g_annex":
        rows = []
        for i, s_ in enumerate(c["startups"], 1):
            r = s_.get("row") or {}
            rows.append([i, s_["name"], s_.get("ceo") or r.get("CEO"), tags_text(s_.get("tags"), lg), r.get("Location"),
                         company.stage_label(s_.get("stage") or "", lg)])
        out = [f"**{tr('g_annex1', lg)}**", "",
               md_table([tr("no", lg), tr("company", lg), tr("ceo", lg), tr("fields", lg), tr("g_loc", lg),
                         tr("invest", lg)], rows) or "-"]
        m = c["matching"]
        if m["events"] and m["startups"]:
            mrows = [[i, x["name"], ", ".join((x.get("partners") or [])[:6]), x["total"], x["done"]]
                     for i, x in enumerate(sorted(m["startups"].values(), key=lambda x: x["name"]), 1)]
            out += ["", f"**{tr('g_annex2', lg)}**", "",
                    md_table([tr("no", lg), tr("company", lg), tr("partner", lg), tr("g_counsel", lg), tr("done", lg)], mrows)]
        out += ["", f"**{tr('g_annex3', lg)}**", "", tr("g_photos", lg)]
        return "\n".join(out)
    return ""


def gov_markdown(kind: str, sections: dict, lang: str) -> str:
    """The report's body for the government layout: every section a numbered ## heading (Ⅰ, Ⅱ, …), the
    attachments after them without a number."""
    parts = []
    for key, name in section_titles(kind, lang):
        body = (sections.get(key) or "").strip()
        if key == "g_annex":
            parts += [body, ""] if body else []
            continue
        parts += [f"## {name}", "", body or "-", ""]
    return "\n".join(parts)


def report_markdown(title: str, kind: str, sections: dict, lang: str) -> str:
    parts = [f"# {esc(title)}", ""]
    for key, name in section_titles(kind, lang):
        body = (sections.get(key) or "").strip()
        parts += [f"## {name}", "", body or "-", ""]
    return "\n".join(parts)


# ---------------------------------------------------------------- intake documents
def intake_markdown(startup: dict, rec: dict, questions: list[dict], lang: str, heading: int = 1) -> str:
    h = "#" * heading
    lg = lang
    out = [f"{h} {esc(startup.get('name'))}" + (f" ({esc(startup.get('kr'))})" if startup.get("kr") else ""), ""]
    out += [f"{h}# {tr('info', lg)}", "",
            md_table([tr("company", lg), tr("kr", lg), tr("ceo", lg), tr("fields", lg), tr("invest", lg), tr("web", lg)],
                     [[startup.get("name"), startup.get("kr"), startup.get("ceo"), startup.get("tags"),
                       company.stage_label(startup.get("stage") or "", lg), startup.get("web")]]), ""]
    out += [f"{h}# {tr('overview_i', lg)}", "",
            f"- {tr('i_date', lg)} : {kdate(rec.get('date')) or '-'}",
            f"- {tr('i_by', lg)} : {esc(rec.get('interviewer')) or '-'}",
            f"- {tr('i_with', lg)} : {esc(rec.get('attendees')) or '-'}", ""]
    if rec.get("summary"):
        out += [f"{h}# {tr('summary', lg)}", "", rec["summary"].strip(), ""]
    out += [f"{h}# {tr('qa', lg)}", ""]
    ans = rec.get("answers") or {}
    for q in questions:
        a = (ans.get(q["id"]) or "").strip()
        out.append(f"- **{esc(q.get('text'))}**")
        if a:
            out += [f"  - {esc(x)}" for x in a.splitlines() if x.strip()]
        else:
            out.append(f"  - {tr('no_answer', lg)}")
    if (rec.get("notes") or "").strip():
        out += ["", f"{h}# {tr('memo', lg)}", ""] + [f"- {esc(x)}" for x in rec["notes"].splitlines() if x.strip()]
    return "\n".join(out) + "\n"


# ---------------------------------------------------------------- company documents (from the directory)
def stage_line(values, lg: str) -> str:
    """'Seed 12, Pre-A 6, Series A 3' (earliest first; blanks left out)."""
    return ", ".join(f"{company.stage_label(k, lg)} {v}" for k, v in company.stage_counts(values) if k)


DOC_LABEL = {"Tags": ("분야", "Sectors"), "Deck": ("소개 자료", "Deck")}   # wording for documents


def _lab(field: str, lg: str) -> str:
    if field in DOC_LABEL:
        return DOC_LABEL[field][0 if lg == "ko" else 1]
    from i18n import DIR_LABELS
    return DIR_LABELS.get(lg, {}).get(field) or DIR_LABELS["en"].get(field) or field


def co_name(r: dict) -> str:
    en, kr = str(r.get("Company (EN)") or "").strip(), str(r.get("Company (KR)") or "").strip()
    if en and kr and en.lower() != kr.lower():
        return f"{en} ({kr})"
    return en or kr or "?"


def co_ceo(r: dict) -> str:
    ko, en = str(r.get("CEO") or "").strip(), str(r.get("CEO (EN)") or "").strip()
    return f"{ko} ({en})" if ko and en and ko != en else (ko or en)


FACTS = ["CEO", "Founded", "Location", "Employees", "Website", "Tags", "Stage", "Raised", "Last round", "Revenue",
         "Biz No."]
CONTACT_FACTS = ["Contact", "Email", "Phone"]
INVEST = ("Stage", "Raised", "Last round")


def co_facts(r: dict, lg: str, contacts: bool = False, invest: bool = True) -> list[tuple[str, str]]:
    out = []
    for f in FACTS + (CONTACT_FACTS if contacts else []):
        if not invest and f in INVEST:
            continue
        v = co_ceo(r) if f == "CEO" else str(r.get(f) or "").strip()
        if f == "Stage":
            v = company.stage_label(v, lg)
        if v:
            out.append((_lab(f, lg), " ".join(v.split())))
    return out


def fact_table(pairs: list[tuple[str, str]], lg: str) -> str:
    """Two facts per row: 구분 | 내용 | 구분 | 내용."""
    rows = []
    for i in range(0, len(pairs), 2):
        a, b = pairs[i], pairs[i + 1] if i + 1 < len(pairs) else ("", "")
        rows.append([a[0], a[1], b[0], b[1]])
    return md_table([tr("q_cat", lg), tr("content", lg), tr("q_cat", lg), tr("content", lg)], rows, blank=" ")


def co_text(r: dict, lg: str, fields: list[str]) -> str:
    """Labelled bullets; a longer text goes under its label, one line per paragraph."""
    out = []
    for f in fields:
        v = str(r.get(f) or "").strip()
        if f == "Stage":
            v = company.stage_label(v, lg)
        lines = [x.strip(" -•·□") for x in v.splitlines() if x.strip(" -•·□")]
        if not lines:
            continue
        if len(lines) == 1 and len(lines[0]) <= 80:
            out.append(f"- {_lab(f, lg)} : {esc(lines[0])}")
        else:
            out.append(f"- {_lab(f, lg)}")
            out += [f"  - {esc(x)}" for x in lines]
    return "\n".join(out)


def in_lang(r: dict, lg: str) -> dict:
    """The one-liner and description in the document's language when there is a version in it."""
    out = dict(r)
    for base in ("One-liner", "Description"):
        ko, en = str(r.get(f"{base} (KR)") or "").strip(), str(r.get(base) or "").strip()
        out[base] = (ko or en) if lg == "ko" else (en or ko)
        out[f"{base} (KR)"] = ""
    return out


def company_booklet(rows: list[dict], lg: str, title: str = "", asof=None, contacts: bool = False) -> str:
    """All companies in one document: a summary table, then one block per company."""
    rows = [in_lang(r, lg) for r in rows if co_name(r) != "?"]
    out = [f"# {esc(title or tr('booklet', lg))}", "", f"## {tr('co_status', lg)}", "",
           f"- {tr('co_total', lg, n=len(rows), a=kdate(asof or date.today()))}"]
    dist = stage_line([r.get("Stage") for r in rows], lg)
    if dist:
        out.append(f"  - {tr('invest', lg)} : {esc(dist)}")
    tags = Counter(t for r in rows for t in company.tags_of(r.get("Tags")))
    if tags:
        out.append(f"  - {tr('fields', lg)} : {esc(', '.join(f'{k} {v}' for k, v in tags.most_common(8)))}")
    out += ["", md_table([tr("no", lg), tr("company", lg), tr("fields", lg), tr("invest", lg), tr("ceo", lg)],
                         [[i, co_name(r), r.get("Tags"), company.stage_label(r.get("Stage") or "", lg), co_ceo(r)]
                          for i, r in enumerate(rows, 1)]), ""]
    out += [f"## {tr('co_each', lg)}", ""]
    for i, r in enumerate(rows, 1):
        out += [f"### {i}. {esc(co_name(r))}", ""]
        facts = co_facts(r, lg, contacts)
        if facts:
            out += [fact_table(facts, lg), ""]
        text = co_text(r, lg, ["One-liner", "One-liner (KR)", "Description", "Product", "Raising"])
        if text:
            out += [text, ""]
    return "\n".join(out) + "\n"


def company_onepager(r: dict, lg: str, history: list[dict] | None = None, contacts: bool = True) -> str:
    """One company: overview table, business, funding, contact and the programs it took part in."""
    r = in_lang(r, lg)
    out = [f"# {esc(co_name(r))}", ""]
    facts = co_facts(r, lg, contacts=False, invest=False)
    out += [f"## {tr('co_overview', lg)}", "", fact_table(facts, lg) if facts else "-", ""]
    biz = co_text(r, lg, ["One-liner", "One-liner (KR)", "Description", "Product", "Global", "IP"])
    if biz:
        out += [f"## {tr('co_business', lg)}", "", biz, ""]
    inv = co_text(r, lg, ["Stage", "Raised", "Last round", "Investors", "Raising"])
    if inv:
        out += [f"## {tr('co_invest', lg)}", "", inv, ""]
    if contacts:
        con = co_text(r, lg, CONTACT_FACTS)
        if con:
            out += [f"## {tr('co_contact', lg)}", "", con, ""]
    if history:
        out += [f"## {tr('co_programs', lg)}", ""]
        for h in history:
            when = f"{kdate(h.get('start'))} ~ {kdate(h.get('end'))}".strip(" ~")
            out.append(f"- {esc(h.get('name'))}" + (f" ({when})" if when else ""))
            if h.get("intake") == "done":
                out.append(f"  - {tr('intake_done', lg)}")
            if h.get("meetings"):
                out.append(f"  - {tr('meet_n', lg, n=h['meetings'], d=h.get('done', 0))}")
            if h.get("outcomes"):
                out.append(f"  - {tr('outcome_list', lg)} : " + esc(", ".join(
                    f"{o.get('type')} ({o.get('partner')})" if o.get("partner") else str(o.get("type"))
                    for o in h["outcomes"])))
        out.append("")
    return "\n".join(out) + "\n"


# ---------------------------------------------------------------- export
def report_style():
    from dataclasses import replace

    from hwpx_automation.markdown import MarkdownStyle
    style = MarkdownStyle.report()
    try:   # the app's navy and blue: title band, section boxes and table headers
        style = replace(style, banner_colors=("#152C5B", "#8FB0F0", "#8FB0F0", "#152C5B"),
                        section_colors=("#152C5B", "#8FB0F0", "#152C5B"), table_header_shading="#E6EDFB")
    except Exception:  # noqa: BLE001
        pass
    return style


def to_hwpx(md: str, byline: str | None = None) -> tuple[bytes, list[str]]:
    """Markdown -> .hwpx bytes, plus any problems the open-safety check found (empty list = fine)."""
    import hwpx
    from hwpx_automation.markdown import from_markdown
    doc = from_markdown(md, style=report_style(), byline=byline or None)
    buf = io.BytesIO()
    doc.save(buf)
    data = buf.getvalue()
    issues: list[str] = []
    try:
        rep = hwpx.validate_editor_open_safety(data)
        if not rep.reopen_ok:
            issues.append(f"reopen failed: {rep.reopen_error}")
        issues += [str(e) for e in (rep.blocking_package_errors or ())]
        if rep.document_validation_error:
            issues.append(str(rep.document_validation_error))
    except Exception as e:  # noqa: BLE001
        issues.append(str(e))
    return data, issues


def preview_html(hwpx_bytes: bytes) -> str:
    """An approximate page preview (drawn by python-hwpx-automation, not by 한글)."""
    from hwpx_automation.preview import render_layout_preview
    return render_layout_preview(hwpx_bytes).html


# ---------------------------------------------------------------- government layout: cover, letter, contents
def _runs(p, size=None, bold=None, font=None, spacing=None):
    for r in p.runs:
        if size:
            r.size = size
        if bold is not None:
            r.bold = bold
        if font:
            r.font = font
        if spacing is not None:
            r.letter_spacing = spacing


def _spread(word: str) -> str:
    """'결과보고서' -> '결 과 보 고 서', as covers and letters set short titles."""
    w = str(word or "").strip()
    return " ".join(w) if w and len(w) <= 6 and " " not in w else w


def _md_line(text: str) -> str:
    """One line of plain text that Markdown keeps as it is (no list, heading or emphasis)."""
    import re
    t = esc(text)
    t = re.sub(r"^(\d+)([.)])", r"\1\\\2", t)
    return ("\\" + t) if t[:1] in "#->+" else t


def gov_hwpx(body_md: str, front: dict, lang: str = "ko") -> tuple[bytes, list[str]]:
    """The report as a government office expects it: a cover, a letter of submission (제출문), a table of
    contents that 한글 fills with page numbers when the file is opened, then the body with Ⅰ, Ⅱ … sections and
    page numbers that start at 1 on its first page (the front pages show none)."""
    from dataclasses import replace

    import hwpx
    from hwpx_automation.markdown import append_markdown, from_markdown

    ko = lang == "ko"
    style = replace(report_style(), section_look="plain", heading_sizes=(21.0, 17.0, 14.0, 12.0),
                    heading_bold=(True, True, True, False), heading_space_before_pt=16.0, heading_space_after_pt=6.0)
    head_font, body_font = "HY헤드라인M", "휴먼명조"
    title = str(front.get("title") or "").strip() or "-"
    doc_name = str(front.get("doc_name") or ("결과보고서" if ko else "Final Report")).strip()
    # cover: the program's name, the document's name, the month, who wrote it
    doc = from_markdown(_md_line(title), style=style)
    cover = doc.paragraphs[0]
    cover.alignment = "CENTER"
    cover.spacing_before_pt = 150
    _runs(cover, size=22, font=head_font)
    p = doc.add_paragraph(_spread(doc_name) if ko else doc_name)
    p.alignment = "CENTER"
    p.spacing_before_pt = 12
    _runs(p, size=34 if ko else 30, bold=True, font=head_font, spacing=8 if ko else 0)
    when = front.get("date")
    try:
        d0 = date.fromisoformat(str(when)[:10]) if when else date.today()
    except ValueError:
        d0 = date.today()
    p = doc.add_paragraph(f"{d0.year}. {d0.month}.")
    p.alignment = "CENTER"
    p.spacing_before_pt = 230
    _runs(p, size=16, font=head_font)
    if front.get("org"):
        p = doc.add_paragraph(str(front["org"]))
        p.alignment = "CENTER"
        p.spacing_before_pt = 26
        _runs(p, size=20, bold=True, font=head_font)
    pages = [cover]
    # letter of submission
    if front.get("letter", True):
        s0 = doc.add_paragraph("제   출   문" if ko else "Letter of Submission")
        s0.page_break = True
        s0.alignment = "CENTER"
        s0.spacing_before_pt = 40
        _runs(s0, size=24, bold=True, font=head_font)
        pages.append(s0)
        if front.get("to"):
            p = doc.add_paragraph(f"{front['to']}  귀하" if ko else f"To: {front['to']}")
            p.spacing_before_pt = 54
            _runs(p, size=15, bold=True, font=body_font)
        project = str(front.get("project") or title).strip("「」 ")
        kind_word = doc_name.replace(" ", "")
        text = (f"본 보고서를 「{project}」의 {kind_word}로 제출합니다." if ko else
                f"We submit this document as the {doc_name.lower()} of {project}.")
        p = doc.add_paragraph(text)
        p.spacing_before_pt = 36
        p.first_line_indent_mm = 5
        _runs(p, size=14, font=body_font)
        p = doc.add_paragraph(f"{d0.year}.  {d0.month}.  {d0.day}." if ko else d0.strftime("%d %B %Y"))
        p.alignment = "CENTER"
        p.spacing_before_pt = 150
        _runs(p, size=15, font=body_font)
        for lab, val in ((("수행기관", "Organisation"), front.get("org")), (("대 표 자", "Representative"), front.get("ceo"))):
            if not val and lab[0] != "대 표 자":
                continue
            line = f"{lab[0]} : {val or ''}" + ("  (인)" if lab[0] == "대 표 자" else "") if ko else f"{lab[1]}: {val or ''}"
            p = doc.add_paragraph(line)
            p.indent_left_mm = 72
            p.spacing_before_pt = 14
            _runs(p, size=15, font=body_font)
    n_front = len(doc.paragraphs)
    append_markdown(doc, body_md, style=style)
    if len(doc.paragraphs) > n_front:
        doc.paragraphs[n_front].page_break = True
        try:
            doc.page.add_number_restart(doc.paragraphs[n_front], number=1)
        except Exception:  # noqa: BLE001
            pass
    issues: list[str] = []
    if front.get("toc", True):
        try:
            doc.refs.add_table_of_contents(index=n_front, title="목   차" if ko else "Contents", levels=3)
            doc.paragraphs[n_front].page_break = True
            pages.append(doc.paragraphs[n_front])
        except Exception as e:  # noqa: BLE001
            issues.append(f"toc: {e}")
    for para in pages:   # no page number on the cover, the letter and the contents
        try:
            doc.page.add_page_hiding(para, footer=True, page_num=True)
        except Exception:  # noqa: BLE001
            pass
    for para in doc.paragraphs[n_front:]:   # each attachment starts a page
        t = para.text.strip()
        if t.startswith(("[붙임", "[Attachment")):
            para.page_break = True
    buf = io.BytesIO()
    doc.save(buf)
    data = buf.getvalue()
    issues += _open_check(data)
    return data, issues


def _open_check(data: bytes) -> list[str]:
    import hwpx
    issues: list[str] = []
    try:
        rep = hwpx.validate_editor_open_safety(data)
        if not rep.reopen_ok:
            issues.append(f"reopen failed: {rep.reopen_error}")
        issues += [str(e) for e in (rep.blocking_package_errors or ())]
        if rep.document_validation_error:
            issues.append(str(rep.document_validation_error))
    except Exception as e:  # noqa: BLE001
        issues.append(str(e))
    return issues


# ---------------------------------------------------------------- 견적서 (quotation)
Q_SHADE = "#EEF3FB"
Q_FONT = "맑은 고딕"


def _cell(t, r, c, text, size=10, bold=False, align="CENTER", shade=None):
    ce = t.cell(r, c)
    ce.text = str(text if text is not None else "")
    for p in ce.paragraphs:
        p.alignment = align
        _runs(p, size=size, bold=bold or None, font=Q_FONT)
    if shade:
        t.set_cell_shading(r, c, shade)


def _qpara(doc, text, size=10.5, bold=False, align=None, font=Q_FONT, before=None, after=None, spacing=None):
    p = doc.add_paragraph(text)
    if align:
        p.alignment = align
    _runs(p, size=size, bold=bold or None, font=font, spacing=spacing)
    if before is not None:
        p.spacing_before_pt = before
    if after is not None:
        p.spacing_after_pt = after
    return p


def quote_hwpx(q: dict, org: dict, lang: str = "ko") -> tuple[bytes, list[str]]:
    """A 견적서 as Korean offices send them: title, number and date, whom it is for, the supplier's box (등록번호,
    상호, 대표자 (인), 주소, 업태·종목, 전화), the total in words (일금 …원정) and figures, the items with 공급가액,
    부가세 and 합계, and the conditions (유효기간, 사업명, 기간, 결제)."""
    from hwpx import HwpxDocument

    ko = lang == "ko"
    org = org or {}
    cur = q.get("currency") or "KRW"
    lines = quote_lines(q)
    sub = sum(x["amount"] for x in lines)
    vat_on = bool(q.get("vat", True))
    vat = round(sub * 0.1) if vat_on else 0
    tot = sub + vat
    try:
        d0 = date.fromisoformat(str(q.get("date") or "")[:10])
    except ValueError:
        d0 = date.today()

    doc = HwpxDocument.new(inherit_style=False)
    doc.page.setup(paper_size="A4", margin_left_mm=18, margin_right_mm=18, margin_top_mm=18, margin_bottom_mm=15)
    _qpara(doc, "견  적  서" if ko else "QUOTATION", size=26, bold=True, align="CENTER", font="HY헤드라인M", after=14,
           spacing=20 if ko else 4)
    meta = [x for x in ((("견적번호", "No."), q.get("no")), (("견적일자", "Date"), kdate(d0))) if x[1]]
    _qpara(doc, "        ".join(f"{(a[0] if ko else a[1])} : {b}" for a, b in meta), size=10, align="RIGHT", after=8)
    if q.get("to"):
        _qpara(doc, f"{q['to']}  귀하" if ko else f"To: {q['to']}", size=15, bold=True, after=4)
    _qpara(doc, "아래와 같이 견적합니다." if ko else "We are pleased to quote as follows.", size=11, after=8)

    # the supplier's box
    t = doc.add_table(5, 5)
    t.set_column_widths([7, 16, 33, 12, 32])
    t.set_row_heights([2270] * 5)
    _cell(t, 0, 0, "공\n급\n자" if ko else "Sup-\nplier", bold=True, shade=Q_SHADE)
    t.merge_cells(0, 0, 4, 0)
    rows = [(("등록번호", "Business no."), org.get("biz_no"), None, None),
            (("상호(법인명)", "Company"), org.get("name"), ("성명", "Representative"),
             (f"{org.get('ceo') or ''}  (인)" if ko else org.get("ceo"))),
            (("사업장 주소", "Address"), org.get("address"), None, None),
            (("업태", "Business type"), org.get("biz_type"), ("종목", "Line"), org.get("biz_item")),
            (("전화", "Phone"), org.get("tel"), ("담당자", "Contact"),
             " ".join(x for x in (org.get("contact"), org.get("email")) if x))]
    for i, (a, b, c_, d) in enumerate(rows):
        _cell(t, i, 1, a[0] if ko else a[1], bold=True, shade=Q_SHADE)
        _cell(t, i, 2, b or "", align="LEFT")
        if c_ is None:
            t.merge_cells(i, 2, i, 4)
        else:
            _cell(t, i, 3, c_[0] if ko else c_[1], bold=True, shade=Q_SHADE)
            _cell(t, i, 4, d or "", align="LEFT")
    _qpara(doc, "", size=6)

    # the total, in words and figures
    tt = doc.add_table(1, 2)
    tt.set_column_widths([30, 70])
    tt.set_row_heights([2840])
    lab = ("합계금액 (부가세 포함)" if vat_on else "합계금액 (부가세 별도)") if ko else \
        ("Total (VAT included)" if vat_on else "Total (VAT excluded)")
    if cur == "KRW":
        words = f"일금 {kor_amount(tot)}원정  (₩{money(tot)})" if ko else f"KRW {money(tot)}"
    else:
        words = f"{cur} {money(tot, cur)}"
    _cell(tt, 0, 0, lab, bold=True, shade=Q_SHADE, size=11)
    _cell(tt, 0, 1, words, bold=True, size=12, align="LEFT")
    _qpara(doc, "", size=6)

    # the items
    hdr = ["No", "품명", "규격", "수량", "단위", "단가", "공급가액", "비고"] if ko else \
        ["No", "Item", "Spec", "Qty", "Unit", "Unit price", "Amount", "Notes"]
    n = max(1, len(lines))
    extra = 3 if vat_on else 1
    it = doc.add_table(n + 1 + extra, 8)
    it.set_column_widths([5, 30, 10, 7, 7, 13, 15, 13])

    def lines_for(text: str, per_line: float) -> int:
        w = sum(1.0 if ord(ch) > 0x2E80 else 0.55 for ch in str(text or ""))
        return max(1, int(-(-w // per_line)))
    heights = [2130]
    for x in lines or [{}]:
        if not x:
            break
        k = max(lines_for(x.get("item") or x.get("cat"), 14), lines_for(x.get("note"), 6), lines_for(x.get("spec"), 4))
        heights.append(2130 + (k - 1) * 1250)
    heights += [2130] * (n + 1 + extra - len(heights))
    it.set_row_heights(heights)
    for j, h in enumerate(hdr):
        _cell(it, 0, j, h, bold=True, shade=Q_SHADE)
    for i, x in enumerate(lines or [{}], 1):
        if not x:
            break
        vals = [str(i), x.get("item") or x.get("cat") or "", x.get("spec") or "", money(x.get("qty"), "USD"),
                x.get("unit") or "", money(x.get("price"), cur), money(x["amount"], cur), x.get("note") or ""]
        for j, v in enumerate(vals):
            _cell(it, i, j, v, align="LEFT" if j in (1, 7) else ("RIGHT" if j in (3, 5, 6) else "CENTER"))
    sums = [("공급가액 합계" if ko else "Subtotal", sub)]
    if vat_on:
        sums += [("부가세 (10%)" if ko else "VAT (10%)", vat), ("합    계" if ko else "Total", tot)]
    for k, (lab_, val) in enumerate(sums):
        r = n + 1 + k
        _cell(it, r, 0, lab_, bold=True, shade=Q_SHADE)
        it.merge_cells(r, 0, r, 5)
        _cell(it, r, 6, money(val, cur), bold=(k == len(sums) - 1), align="RIGHT")
    _qpara(doc, "", size=6)

    # conditions
    notes = []
    days = int(q.get("valid_days") or 30)
    until = date.fromordinal(d0.toordinal() + days)
    notes.append(f"견적 유효기간 : 견적일로부터 {days}일 ({kdate(until)}까지)" if ko else
                 f"Valid for {days} days (until {until.isoformat()})")
    if q.get("title"):
        notes.append(f"사업명 : {q['title']}" if ko else f"Project: {q['title']}")
    if q.get("period"):
        notes.append(f"사업기간 : {q['period']}" if ko else f"Period: {q['period']}")
    if q.get("terms"):
        notes.append(f"결제조건 : {q['terms']}" if ko else f"Payment: {q['terms']}")
    notes += [x.strip(" -•·") for x in str(q.get("notes") or "").splitlines() if x.strip(" -•·")]
    _qpara(doc, "특기사항" if ko else "Conditions", size=11, bold=True, after=4)
    for line in notes:
        _qpara(doc, f"- {line}", size=10.5, after=2)
    buf = io.BytesIO()
    doc.save(buf)
    data = buf.getvalue()
    return data, _open_check(data)
