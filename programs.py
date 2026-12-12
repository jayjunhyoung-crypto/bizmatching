"""Accelerator programs: stages and schedule, participants, intake interviews, KPIs and outcomes, reports.

app.py fills API with the helpers this module needs (database, current user, company directory, matching
results), so this file never imports app.py.
"""
from __future__ import annotations

import copy
import hashlib
import json
import re
import time
import uuid
from datetime import date, timedelta

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

import ai
import company
import docgen
from i18n import lang

API: dict = {}   # store, me, norm, dir_rows, dir_name, dir_update, matching_stats, event_choices, pages


def ss():
    return st.session_state


def T(key: str, **kw) -> str:
    en, ko = STR.get(key, (key, key))
    s = ko if lang() == "ko" else en
    return s.format(**kw) if kw else s


def L2(pair) -> str:
    """(en, ko) pair in the current language."""
    return pair[1] if lang() == "ko" else pair[0]


def who() -> str:
    """The signed in name, or '' in personal mode (nobody to show)."""
    name = API["me"]() if API.get("me") else ""
    return "" if name in ("", "someone") else name


def norm(x) -> str:
    return API["norm"](x) if API.get("norm") else str(x or "").strip().lower()


STR = {
    "programs": ("Programs", "프로그램"),
    "programs_cap": ("Every accelerator program in one place: stages and deadlines, startups, intake interviews, "
                     "results and reports.", "액셀러레이터 프로그램을 한곳에서 관리해요. 단계와 마감, 참가사, intake interview, 성과, 보고서까지."),
    "new_program": ("New program", "새 프로그램"),
    "np_all": ("Add all {n} startups from Companies", "회사 정보의 스타트업 {n}곳 모두 참가사로 넣기"),
    "add_all": ("Add all {n} from Companies", "회사 정보에서 {n}곳 모두 넣기"),
    "added_all": ("{n} startups added.", "참가사 {n}곳을 넣었어요."),
    "sched_add": ("Add to schedule", "일정 추가"),
    "sched_name": ("What", "일정 이름"), "sched_ph": ("Offline workshop", "오프라인 워크숍"),
    "sched_from": ("Date", "날짜"), "sched_to": ("Until (leave empty for one day)", "끝나는 날 (하루면 비워두기)"),
    "sched_owner": ("Owner", "담당"), "sched_note": ("Note", "메모"), "sched_note_ph": ("Place, time, speakers", "장소, 시간, 연사"),
    "sched_go": ("Add", "추가하기"), "sched_added": ("{n} added to the schedule.", "일정에 추가했어요 ({n})."),
    "sched_need": ("Give it a name and a date.", "일정 이름과 날짜를 넣어주세요."),
    "p_name": ("Program name", "프로그램 이름"), "p_client": ("Client", "발주처"),
    "p_template": ("Template", "템플릿"), "p_start": ("Start", "시작일"), "p_end": ("End", "종료일"),
    "p_pm": ("PM", "PM"), "p_team": ("Team", "팀원"), "p_budget": ("Budget", "예산"),
    "p_summary": ("Objective and scope (one point per line)", "사업 목적과 범위 (한 줄에 하나씩)"),
    "create": ("Create", "만들기"), "need_name": ("Give the program a name.", "프로그램 이름을 적어주세요."),
    "empty_hub": ("No programs yet. Create one from a template, or start with an example to look around.",
                  "아직 프로그램이 없어요. 템플릿으로 새로 만들거나, 예시 프로그램으로 둘러보세요."),
    "example": ("Create an example program", "예시 프로그램 만들기"),
    "upcoming": ("Coming up", "다가오는 마감"), "nothing_due": ("Nothing due in the next two weeks.", "2주 안에 마감되는 단계가 없어요."),
    "overdue": ("overdue {n}d", "{n}일 지남"), "dday": ("D-{n}", "D-{n}"), "today": ("today", "오늘"),
    "open": ("Open", "열기"), "back": ("← All programs", "← 프로그램 목록"),
    "n_startups": ("{n} startups", "{n}개사"), "stage_now": ("Now: {s}", "진행 중: {s}"),
    "next_due": ("Next: {s} {d}", "다음 마감: {s} {d}"), "progress": ("{d}/{n} stages done", "{n}단계 중 {d}단계 완료"),
    "all_done": ("All stages done", "모든 단계 완료"),
    "tab_overview": ("Overview", "개요"), "tab_stages": ("Stages & schedule", "단계·일정"),
    "tab_startups": ("Startups", "참가사"), "tab_intake": ("Intake interview", "Intake interview"),
    "tab_kpi": ("Results & KPIs", "성과·KPI"), "tab_report": ("Reports", "보고서"),
    "events_link": ("Business matching events in this program", "이 프로그램의 비즈매칭 일정"),
    "events_help": ("Their meetings count toward KPIs and reports.", "여기서 고른 일정의 미팅이 KPI와 보고서에 들어가요."),
    "no_events": ("No business matching schedule yet. Make one on the Business matching page.",
                  "아직 비즈매칭 일정이 없어요. 비즈매칭 페이지에서 만들면 여기서 연결할 수 있어요."),
    "manage": ("Manage", "관리"), "delete_prog": ("Delete this program", "이 프로그램 삭제"),
    "delete_confirm": ("Yes, delete it for everyone", "팀 전체에서 삭제할게요"),
    "deleted": ("Program deleted.", "프로그램을 삭제했어요."), "missing": ("That program no longer exists.", "그 프로그램은 삭제됐어요."),
    "col_status": ("Status", "상태"), "col_stage": ("Stage", "단계"), "col_start": ("Start", "시작"),
    "col_due": ("Due", "마감"), "col_owner": ("Owner", "담당"), "col_note": ("Notes", "메모"),
    "checklist": ("Checklist", "체크리스트"), "ck_item": ("Item", "항목"), "ck_done": ("Done", "완료"),
    "ck_for": ("Checklist for", "체크리스트 단계"), "ck_count": ("{d}/{n} checked", "{n}개 중 {d}개 완료"),
    "no_dates": ("Add start and due dates to see the timeline.", "시작일과 마감일을 넣으면 일정표가 보여요."),
    "stages_help": ("Add, remove or reorder stages freely. Every program can have its own steps.",
                    "단계는 자유롭게 추가하고 지울 수 있어요. 프로그램마다 단계가 달라도 돼요."),
    "pick_startups": ("Startups in this program", "이 프로그램 참가사"),
    "pick_help": ("From the company directory. Add or fix company details on the Companies page.",
                  "회사 정보에서 골라요. 회사 정보 수정은 회사 정보 페이지에서 해요."),
    "dir_empty": ("The company directory is empty. Add the startups there first.", "회사 정보가 비어 있어요. 먼저 회사 정보에 스타트업을 넣어주세요."),
    "go_companies": ("Open Companies", "회사 정보 열기"),
    "c_company": ("Company", "회사"), "c_kr": ("Korean name", "국문명"), "c_tags": ("Tags", "분야"),
    "c_intake": ("Intake", "Intake"), "c_meet": ("Meetings", "미팅"), "c_done": ("Done", "완료"),
    "c_out": ("Outcomes", "성과"), "c_stage": ("Stage", "투자 단계"),
    "booklet_dl": ("Company booklet (한글)", "참가기업 소개 자료 (한글)"),
    "booklet_help": ("These startups in one 한글 file: a summary table, then a profile of each, from Companies.",
                     "이 프로그램 참가사를 한글 파일 하나로 받아요. 회사 정보의 내용으로 현황표와 기업별 소개를 만들어요."),
    "by_stage": ("By funding stage", "투자 단계별"),
    "ik_none": ("Add startups to the program first (Startups tab).", "먼저 참가사 탭에서 스타트업을 넣어주세요."),
    "ik_pick": ("Startup", "스타트업"), "ik_progress": ("{d} of {n} interviews done", "{n}곳 중 {d}곳 인터뷰 완료"),
    "ik_date": ("Date", "일시"), "ik_by": ("Interviewer", "면담자"), "ik_with": ("Attendees (startup side)", "참석자 (스타트업)"),
    "ik_status": ("Status", "상태"), "ik_todo": ("Planned", "예정"), "ik_done": ("Done", "완료"),
    "ik_notes": ("Other notes", "기타 메모"), "ik_questions": ("Questions", "질문 관리"),
    "ik_q_help": ("The same questions are used for every startup in this program.", "이 프로그램의 모든 스타트업에 같은 질문을 써요."),
    "q_section": ("Section", "구분"), "q_text": ("Question", "질문"),
    "ik_ai": ("Summarize with AI", "AI로 정리"), "ik_ai_off": ("AI summary is off (add an API key, see README).",
                                                              "AI 정리는 꺼져 있어요 (API 키를 넣으면 켜져요, README 참고)."),
    "ik_summary": ("Summary", "요약"), "ik_suggest": ("Suggested company details", "회사 정보 제안"),
    "ik_apply": ("Apply to the company directory", "회사 정보에 반영"), "ik_applied": ("Company details updated.", "회사 정보를 갱신했어요."),
    "ik_now": ("now: {v}", "지금: {v}"), "ik_doc": ("This startup (.hwpx)", "이 기업 한글 파일"),
    "ik_doc_all": ("All startups (.hwpx)", "전체 기업 한글 파일"),
    "ik_summary_help": ("Edit freely. It goes into the intake file and the reports.", "자유롭게 고쳐도 돼요. intake 파일과 보고서에 들어가요."),
    "ai_fail": ("The AI call failed: {e}", "AI 호출이 실패했어요: {e}"),
    "kpi_title": ("Indicators", "성과 지표"), "kpi_edit": ("Set up indicators (targets, how they count)", "지표 설정 (목표, 집계 방식)"), "kpi_help": ("Auto indicators count from meetings, interviews and the outcome log. "
                                                        "Manual ones use the number you type.",
                                                        "자동 지표는 미팅, 인터뷰, 성과 기록에서 세고, 수동 지표는 적은 숫자를 써요."),
    "k_name": ("Indicator", "지표"), "k_target": ("Target", "목표"), "k_unit": ("Unit", "단위"),
    "k_source": ("Counts from", "집계 방식"), "k_manual": ("Value (manual ones)", "실적 (수동 지표만)"),
    "k_actual": ("Actual", "실적"), "k_rate": ("Achieved", "달성률"),
    "out_title": ("Outcome log", "성과 기록"), "out_help": ("Follow-up meetings, MOUs, PoCs, investments… one row each.",
                                                        "후속 미팅, MOU, PoC, 투자 등을 한 줄씩 적어요."),
    "o_date": ("Date", "일자"), "o_startup": ("Startup", "스타트업"), "o_partner": ("Partner", "파트너"),
    "o_type": ("Type", "유형"), "o_amount": ("Amount", "금액"), "o_note": ("Notes", "메모"),
    "m_title": ("Business matching", "비즈매칭"), "m_total": ("Meetings", "전체 미팅"), "m_done": ("Done", "완료"),
    "m_noshow": ("No-shows", "노쇼"), "m_up": ("Upcoming", "예정"), "m_partners": ("Partners", "파트너"),
    "rp_kind": ("Document", "문서"), "rp_proposal": ("Proposal", "제안서"), "rp_quote": ("Quote", "견적서"),
    "rp_interim": ("Interim report", "중간 보고서"), "rp_final": ("Final report", "결과보고서"),
    "rp_doc_proposal": ("Proposal", "사업 제안서"), "rp_doc_interim": ("Interim report", "중간 보고서"),
    "rp_doc_final": ("Final report", "결과보고서"),
    "rp_quote_hint": ("The budget section uses the items in Quote.", "예산 섹션은 견적서의 항목으로 채워져요."),
    "gv_front": ("Cover and letter of submission", "표지·제출문"),
    "gv_front_cap": ("The cover, the letter (제출문) and a table of contents go before the report, as government "
                     "offices ask. 한글 fills the contents' page numbers when the file opens.",
                     "정부 제출 양식대로 보고서 앞에 표지, 제출문, 목차가 들어가요. 목차 쪽 번호는 한글에서 열 때 채워져요."),
    "gv_title": ("Program name on the cover", "표지 사업명"), "gv_to": ("Submitted to", "제출처 (귀하)"),
    "gv_to_ph": ("e.g. 대전정보문화산업진흥원장", "예: 대전정보문화산업진흥원장"),
    "gv_org": ("Organisation", "수행기관"), "gv_ceo": ("Representative", "대표자"), "gv_date": ("Date", "제출일"),
    "gv_spend": ("Spent per item", "항목별 집행액"),
    "gv_spend_cap": ("Type what was spent on each quote item; the table, balance and rate follow.",
                     "견적 항목마다 쓴 금액을 넣으면 표와 잔액, 집행률이 따라 바뀌어요."),
    "gv_budget": ("Budget", "예산"), "gv_spent": ("Spent", "집행액"),
    "org_btn": ("Our company", "우리 회사 정보"),
    "org_cap": ("Used on every quote (supplier) and letter of submission. Saved for the whole team.",
                "견적서의 공급자 칸과 제출문에 들어가요. 팀 전체가 같이 써요."),
    "org_name": ("Company name", "상호(법인명)"), "org_ceo": ("Representative", "대표자"),
    "org_biz_no": ("Business registration no.", "사업자등록번호"), "org_address": ("Address", "사업장 주소"),
    "org_biz_type": ("Business type", "업태"), "org_biz_item": ("Line of business", "종목"),
    "org_tel": ("Phone", "전화"), "org_email": ("Email", "이메일"), "org_contact": ("Contact person", "담당자"),
    "org_save": ("Save", "저장"), "org_saved": ("Company details saved.", "회사 정보를 저장했어요."),
    "org_missing": ("Fill in Our company once and every quote carries it.", "우리 회사 정보를 한 번 넣어두면 견적서마다 들어가요."),
    "gm_title": ("Start from the official letter (공문)", "공문으로 시작하기"),
    "gm_cap": ("Drop the 공문 (PDF, 한글, Word). The recipient, project, period, budget and tasks are read from it.",
               "공문 파일(PDF, 한글, 워드)을 올리면 수신처, 사업명, 기간, 예산, 과업을 읽어서 채워요."),
    "gm_upload": ("공문 file", "공문 파일"), "gm_paste": ("No file? Paste the text", "파일이 없으면 내용 붙여넣기"),
    "gm_paste_ph": ("Paste the letter's text here", "공문 내용을 여기에 붙여넣어 주세요"),
    "gm_read": ("Read", "읽기"), "gm_found": ("Found in {f}", "{f}에서 찾은 내용"),
    "gm_none": ("Nothing usable was found. Check the file, or paste the text.", "쓸 만한 내용을 못 찾았어요. 파일을 확인하거나 내용을 붙여넣어 주세요."),
    "gm_scanned": ("This PDF is a picture of the letter, so there is no text to read. Paste the text instead.",
                   "이 PDF는 공문을 사진처럼 찍은 파일이라 글자를 읽을 수 없어요. 내용을 복사해서 붙여넣어 주세요."),
    "gm_type": ("This file type cannot be read. Use PDF, 한글 (.hwp, .hwpx), Word (.docx) or text.",
                "이 형식은 읽을 수 없어요. PDF, 한글(.hwp, .hwpx), 워드(.docx), 텍스트 파일을 올려 주세요."),
    "gm_fail": ("Could not read the file: {e}", "파일을 읽지 못했어요: {e}"),
    "gm_apply": ("Fill the quote", "견적서에 채우기"), "gm_apply_prog": ("Also fill the program details", "프로그램 정보에도 넣기"),
    "gm_applied": ("Filled from the 공문. Check the amounts before sending.", "공문 내용으로 채웠어요. 보내기 전에 금액을 꼭 확인해 주세요."),
    "gm_prog_applied": ("Program details filled from the 공문.", "공문 내용으로 프로그램 정보를 채웠어요."),
    "gm_f_from": ("From", "발신"), "gm_f_head": ("Signed by", "발신명의"), "gm_f_subject": ("Subject", "제목"),
    "gm_f_project": ("Project", "사업명"), "gm_f_period": ("Period", "기간"), "gm_f_budget": ("Budget", "예산"),
    "gm_f_due": ("Reply by", "제출기한"), "gm_f_tasks": ("Tasks", "과업"), "gm_f_startups": ("Companies", "참가기업"),
    "gm_f_contact": ("Their contact", "담당자"), "gm_vat_in": ("VAT incl.", "부가세 포함"), "gm_vat_out": ("VAT excl.", "부가세 별도"),
    "gm_due_note": ("Reply by {d}", "제출기한 : {d}"),
    "np_from_gm": ("Fill from a 공문", "공문으로 채우기"),
    "np_gm_cap": ("Drop the official letter and the name, client and dates fill in.", "공문을 올리면 이름, 발주처, 기간이 채워져요."),
    "np_gm_ok": ("Read the 공문: {n} details filled in.", "공문에서 {n}가지를 채웠어요."),
    "qt_doc": ("Quote details", "견적 정보"), "qt_to": ("To (귀하)", "수신 (귀하)"),
    "qt_to_ph": ("e.g. 대전정보문화산업진흥원장", "예: 대전정보문화산업진흥원장"),
    "qt_no": ("Quote no.", "견적번호"), "qt_date": ("Date", "견적일자"), "qt_valid": ("Valid (days)", "유효기간 (일)"),
    "qt_titlef": ("Project", "사업명 (건명)"), "qt_period": ("Period", "사업기간"), "qt_terms": ("Payment terms", "결제조건"),
    "qt_terms_ph": ("e.g. as in the contract", "예: 계약 조건에 따름"), "qt_notes": ("Other conditions", "특기사항"),
    "qt_notes_ph": ("One per line", "한 줄에 하나씩"), "qt_items": ("Items", "견적 항목"),
    "qt_spec": ("Spec", "규격"), "qt_budget_ref": ("Budget in the 공문", "공문 예산"),
    "qt_left": ("Left in the budget", "예산 대비 남은 금액"), "qt_over": ("Over the budget", "예산 초과"),
    "qt_dl": ("Download the quote (한글)", "견적서 받기 (한글)"),
    "qt_words": ("In words", "한글 금액"),
    "qt_split": ("Spread the rest of the budget over empty prices", "남은 예산을 빈 단가에 나눠 넣기"),
    "qt_split_help": ("A starting point: the budget left after the priced items, shared evenly (VAT taken out when it "
                      "is included), rounded to 10,000. Adjust after.", "단가를 넣은 항목을 빼고 남은 예산을 빈 항목에 똑같이 "
                      "나눠요 (부가세 포함 예산이면 부가세를 빼고, 만 원 단위로). 시작점이니 나중에 고치면 돼요."),
    "qt_split_done": ("Prices filled from the budget. Check each one.", "예산에 맞춰 단가를 채웠어요. 하나씩 확인해 주세요."),

    "rp_ai_wait": ("Writing drafts… this can take a minute.", "초안 쓰는 중이에요. 1분 정도 걸릴 수 있어요."),
    "rp_preview_btn": ("Preview pages", "쪽 미리보기"),
    "rp_pv_old": ("The text changed after this preview. Click Preview pages again to update it.",
                  "미리보기 뒤에 내용이 바뀌었어요. 쪽 미리보기를 다시 누르면 새로 그려요."),
    "qt_title": ("Quote", "견적"), "qt_help": ("Amount = unit price × quantity. The proposal's budget uses these too.",
                                              "금액은 단가 × 수량으로 계산돼요. 제안서 예산에도 같은 항목이 들어가요."),
    "qt_currency": ("Currency", "통화"), "qt_vat": ("Add VAT (10%)", "부가세 10% 포함"),
    "qt_cat": ("Category", "구분"), "qt_item": ("Item", "품명"), "qt_price": ("Unit price", "단가"),
    "qt_qty": ("Qty", "수량"), "qt_unit": ("Unit", "단위"), "qt_note": ("Notes", "비고"),
    "qt_sub": ("Subtotal", "소계"), "qt_vatv": ("VAT", "부가세"), "qt_total": ("Total", "합계"),
    "rp_title": ("Title", "제목"), "rp_asof": ("As of", "기준일"), "rp_byline": ("Byline (under the title)", "제목 아래 줄"),
    "rp_fill_all": ("Refill every section from the data", "모든 섹션 데이터로 다시 채우기"),
    "rp_ai_all": ("Draft every section with AI", "모든 섹션 AI 초안"),
    "rp_fill": ("Refill from data", "데이터로 채우기"), "rp_ai": ("AI draft", "AI 초안"),
    "rp_help": ("Each section starts filled from the program data. Edit on the left, see how it reads on the right "
                "('- ' bullets, two spaces for sub bullets, | tables |).", "섹션마다 프로그램 데이터로 먼저 채워져요. "
                "왼쪽에서 고치면 오른쪽에 어떻게 보이는지 바로 나와요 ('- ' 글머리표, 두 칸 들여쓰면 하위 항목, | 표 |)."),
    "rp_download": ("한글 file (.hwpx)", "한글 파일 받기"),
    "rp_hwp_note": ("Opens in 한글 2014 or later. HWPX is now the standard for Korean public offices, so it can be "
                    "submitted as it is.", "한글 2014 이상에서 열려요. 공공기관은 이제 HWPX가 표준 형식이라 그대로 제출하면 돼요."),
    "rp_preview": ("Page preview (approximate: 한글 draws the □ and - bullets, this preview does not)",
                   "쪽 미리보기 (대략적인 모습이에요. □, - 글머리표는 한글에서 열면 보여요)"),
    "rp_issues": ("The file check found problems: {e}", "파일 점검에서 문제가 나왔어요: {e}"),
    "rp_ai_done": ("AI drafts are in. Check numbers and names before sending.", "AI 초안을 넣었어요. 보내기 전에 숫자와 이름을 꼭 확인해 주세요."),
    "conflict": ("{who} changed the same thing at the same moment, so their version was kept there. Please check it.",
                 "{who} 님이 같은 부분을 같은 순간에 고쳐서 그 부분은 그쪽 내용으로 두었어요. 한 번 확인해 주세요."),
    "saved_by": ("Saved {when} · {who}", "저장됨 {when} · {who}"),
    "saved_at": ("Saved {when}", "저장됨 {when}"),
}

STATUS = {"todo": ("Planned", "예정"), "doing": ("In progress", "진행 중"), "done": ("Done", "완료"), "hold": ("On hold", "보류")}
STATUS_COLORS = {"todo": "#D5DAE1", "doing": "#2B65D9", "done": "#9FD8B8", "hold": "#F7C77A"}
OUTCOMES = {"followup": ("Follow-up meeting", "후속 미팅"), "nda": ("NDA", "NDA"), "mou": ("MOU / LOI", "MOU·LOI"),
            "poc": ("PoC", "PoC"), "inv_review": ("Investment review", "투자 검토"),
            "inv_closed": ("Investment closed", "투자 유치"), "contract": ("Contract / sales", "계약·매출"),
            "other": ("Other", "기타")}
SOURCES = {"": ("Manual", "수동 입력"), "meetings_done": ("Matching: meetings done", "비즈매칭 완료 미팅 수"),
           "meetings_all": ("Matching: all meetings", "비즈매칭 전체 미팅 수"), "intake_done": ("Intake interviews done", "Intake 완료 기업 수"),
           **{f"outcome:{k}": (f"Outcome log: {v[0]}", f"성과 기록: {v[1]}") for k, v in OUTCOMES.items()},
           "amount:inv_closed": ("Outcome log: investment amount", "성과 기록: 투자 유치 금액 합계"),
           "amount:contract": ("Outcome log: contract amount", "성과 기록: 계약·매출 금액 합계")}


def label_of(table: dict, code: str) -> str:
    return L2(table.get(code, (code, code)))


def code_of(table: dict, label) -> str:
    for k, (en, ko) in table.items():
        if label in (en, ko, k):
            return k
    return "" if label is None else str(label)


# ---------------------------------------------------------------- templates
TEMPLATES = {
    "accel": (("Global acceleration", "글로벌 액셀러레이팅"), [
        (("Proposal and quote", "제안서·견적 제출"), 0.00, 0.04, ["제안서 작성", "견적서 작성", "제출"]),
        (("Contract", "계약 체결"), 0.04, 0.08, ["계약서 검토", "서명·날인"]),
        (("Startup selection", "참가기업 선발"), 0.06, 0.15, ["모집 공고", "서류 심사", "발표 평가", "선정 통보"]),
        (("Kick-off", "킥오프·OT"), 0.15, 0.18, ["일정 공지", "OT 자료 준비"]),
        (("Intake interviews", "Intake interview"), 0.16, 0.28, ["질문지 확정", "인터뷰 일정 잡기", "결과 정리"]),
        (("Workshops and mentoring", "워크숍·멘토링"), 0.25, 0.75, ["연사·멘토 섭외", "세션 운영", "참석 기록"]),
        (("Business matching", "비즈매칭"), 0.40, 0.80, ["파트너 섭외", "매칭 일정 생성", "행사 운영", "후속 성과 조사"]),
        (("Interim report", "중간 보고"), 0.48, 0.52, ["실적 집계", "보고서 작성", "제출"]),
        (("Demo day / IR", "데모데이·IR"), 0.80, 0.88, ["피칭 코칭", "심사위원 섭외", "행사 운영"]),
        (("Final report", "최종 보고"), 0.90, 0.98, ["성과 조사", "보고서 작성", "제출"]),
        (("Settlement", "정산"), 0.95, 1.00, ["증빙 정리", "정산 보고"]),
    ]),
    "expo": (("Exhibition / CES delegation", "전시회·CES 참가 지원"), [
        (("Proposal and contract", "제안·계약"), 0.00, 0.08, ["제안서·견적 제출", "계약 체결"]),
        (("Confirm startups", "참가기업 확정"), 0.05, 0.15, ["참가 확정", "참가비·서류 수합"]),
        (("Intake interviews", "Intake interview"), 0.12, 0.25, ["질문지 확정", "인터뷰", "결과 정리"]),
        (("Booth and logistics", "부스·물류 준비"), 0.15, 0.60, ["부스 디자인", "물품 운송", "숙소·항공"]),
        (("Pre-arranged matching", "사전 비즈매칭 섭외"), 0.25, 0.70, ["파트너 리스트업", "미팅 요청", "매칭 일정 생성"]),
        (("Interim report", "중간 보고"), 0.45, 0.50, ["실적 집계", "보고서 작성", "제출"]),
        (("On-site schedule", "현지 일정 확정"), 0.60, 0.75, ["현장 운영 계획", "비상 연락망"]),
        (("Show days and matching", "전시 운영·현장 비즈매칭"), 0.78, 0.86, ["부스 운영", "미팅 진행", "현장 사진·기록"]),
        (("Follow-ups", "후속 연결·성과 조사"), 0.86, 0.95, ["후속 미팅 연결", "성과 설문"]),
        (("Final report", "최종 보고"), 0.92, 0.99, ["성과 집계", "보고서 작성", "제출"]),
        (("Settlement", "정산"), 0.95, 1.00, ["증빙 정리", "정산 보고"]),
    ]),
    "matching": (("Business matching event", "비즈매칭 행사"), [
        (("Partner outreach", "파트너 섭외"), 0.00, 0.40, ["리스트업", "초청 메일", "참가 확정"]),
        (("Startup registration", "참가사 접수"), 0.10, 0.45, ["신청 접수", "참가 확정"]),
        (("Intake and needs", "Intake·니즈 파악"), 0.30, 0.55, ["인터뷰", "희망 파트너 정리"]),
        (("Build the schedule", "매칭 일정 생성"), 0.55, 0.70, ["일정 생성", "참가자 공지"]),
        (("Event day", "행사 운영"), 0.70, 0.75, ["현장 운영", "노쇼 대체"]),
        (("Follow-up survey", "후속 성과 조사"), 0.75, 0.92, ["설문", "후속 미팅 확인"]),
        (("Result report", "결과 보고"), 0.92, 1.00, ["보고서 작성", "제출"]),
    ]),
    "blank": (("Blank", "빈 프로그램"), []),
}

QUESTIONS = [  # (section, question) in (en, ko)
    (("Company", "기업 현황"), ("Main product or service, and key customers?", "주요 제품·서비스와 핵심 고객은?")),
    (("Company", "기업 현황"), ("Current stage: revenue, customers, key metrics?", "현재 단계 (매출, 고객 수, 주요 지표)는?")),
    (("Company", "기업 현황"), ("Team and overseas experience?", "팀 구성과 해외 경험은?")),
    (("Global", "글로벌 진출"), ("Target markets and progress so far?", "목표 시장과 지금까지 진출 현황은?")),
    (("Global", "글로벌 진출"), ("What do you most want from this program?", "이번 프로그램에서 가장 얻고 싶은 것은?")),
    (("Needs", "니즈"), ("Fundraising plans: round, amount, timing?", "투자 유치 계획 (라운드, 금액, 시기)은?")),
    (("Needs", "니즈"), ("Partners you want to meet (type or named companies)?", "만나고 싶은 파트너 (기업·투자자·기관 유형이나 구체 기업)는?")),
    (("Needs", "니즈"), ("Support needed: entity, certification, localization, hiring…?", "필요한 지원 (법인, 인증, 현지화, 채용 등)은?")),
    (("Other", "기타"), ("Main risks or difficulties?", "주요 리스크나 애로사항은?")),
    (("Other", "기타"), ("Anything else?", "기타 요청사항은?")),
]

KPIS = [  # (name en, name ko, target, unit en, unit ko, source)
    ("Business matching meetings done", "비즈매칭 미팅 (완료)", 100, "meetings", "건", "meetings_done"),
    ("Intake interviews", "Intake interview", None, "startups", "개사", "intake_done"),
    ("Follow-up meetings", "후속 미팅", 20, "", "건", "outcome:followup"),
    ("MOU / LOI", "MOU·LOI", 5, "", "건", "outcome:mou"),
    ("PoC", "PoC", 3, "", "건", "outcome:poc"),
    ("Investments closed", "투자 유치", 2, "", "건", "outcome:inv_closed"),
    ("Startup satisfaction", "참가기업 만족도", 4.5, "/ 5", "점", ""),
]


def new_id(prefix: str = "") -> str:
    return prefix + uuid.uuid4().hex[:10]


def make_program(name: str, tpl: str, start: date | None, end: date | None, client: str = "",
                 startups: list | None = None) -> dict:
    ko = lang() == "ko"
    start = start or date.today()
    end = end if end and end > start else start + timedelta(days=90)
    span = (end - start).days
    stages = []
    for (names, a, b, ck) in TEMPLATES.get(tpl, TEMPLATES["blank"])[1]:
        stages.append({"id": new_id("s"), "name": names[1] if ko else names[0],
                       "start": (start + timedelta(days=round(span * a))).isoformat(),
                       "due": (start + timedelta(days=max(round(span * b), round(span * a)))).isoformat(),
                       "owner": "", "status": "todo", "note": "",
                       "checklist": [{"text": x, "done": False} for x in ck]})
    kpis = [] if tpl == "blank" else [
        {"id": new_id("k"), "name": ko and k[1] or k[0], "target": k[2] if k[2] is not None else len(startups or []) or None,
         "unit": ko and k[4] or k[3], "source": k[5], "manual": None} for k in KPIS]
    return {"name": name, "client": client, "template": tpl, "start": start.isoformat(), "end": end.isoformat(),
            "pm": who(), "team": "", "budget": "", "summary": "",
            "startups": list(startups or []), "stages": stages, "kpis": kpis, "outcomes": [], "events": [],
            "questions": [{"id": f"q{i + 1}", "section": L2(sec), "text": L2(q)} for i, (sec, q) in enumerate(QUESTIONS)]}


# ---------------------------------------------------------------- storage: team database or this browser
class Docs:
    def __init__(self):
        self.S = API["store"]() if API.get("store") else None

    @property
    def local(self) -> dict:
        return ss().setdefault("local_docs", {})

    def list(self, kind: str, parent: str | None = None, with_data: bool = False) -> list[dict]:
        if self.S:
            rows = self.S.doc_list(kind, parent, with_data)
            for r in rows:
                if with_data:
                    r["data"] = json.loads(r.get("data") or "{}")
            return rows
        out = []
        for k, v in self.local.items():
            kd, _, id_ = k.partition("|")
            if kd == kind and not v.get("archived") and (parent is None or v.get("parent") == parent):
                out.append({"id": id_, "name": v.get("name", ""), "parent": v.get("parent", ""),
                            "version": v["version"], "updated_at": v.get("updated_at"), "updated_by": v.get("updated_by"),
                            **({"data": copy.deepcopy(v["data"])} if with_data else {})})
        return sorted(out, key=lambda r: -(r.get("updated_at") or 0))

    def get(self, kind: str, id_: str) -> tuple[dict | None, int, dict]:
        if self.S:
            r = self.S.doc_get(kind, id_)
            if not r or r.get("archived"):
                return None, 0, {}
            return json.loads(r["data"]), r["version"], r
        v = self.local.get(f"{kind}|{id_}")
        if not v or v.get("archived"):
            return None, 0, {}
        return copy.deepcopy(v["data"]), v["version"], v

    def version(self, kind: str, id_: str) -> int:
        if self.S:
            return self.S.doc_version(kind, id_)
        v = self.local.get(f"{kind}|{id_}")
        return v["version"] if v else 0

    def put(self, kind: str, id_: str, data: dict, version: int, parent: str = "", name: str = "") -> int | None:
        who = API["me"]() if API.get("me") else ""
        if self.S:
            return self.S.doc_put(kind, id_, json.dumps(data, ensure_ascii=False, default=str), version, who,
                                  parent, name)
        k = f"{kind}|{id_}"
        cur = self.local.get(k)
        if (cur["version"] if cur else 0) != version:
            return None
        self.local[k] = {"data": copy.deepcopy(data), "version": version + 1, "parent": parent, "name": name,
                         "updated_at": time.time(), "updated_by": who, "archived": False}
        return version + 1

    def archive(self, kind: str, id_: str) -> None:
        if self.S:
            self.S.doc_archive(kind, id_, API["me"]() if API.get("me") else "")
        elif f"{kind}|{id_}" in self.local:
            self.local[f"{kind}|{id_}"]["archived"] = True


def h(data: dict) -> str:
    return hashlib.sha1(json.dumps(data, sort_keys=True, ensure_ascii=False, default=str).encode()).hexdigest()


class Working:
    """An open document. `data` is edited live. A widget starts from `data` whenever Streamlit holds no value
    for it (first draw, or a value Streamlit dropped), and `gen` is part of every widget key: when the data is
    replaced from outside the widgets (a reload, an AI draft, a refill) `rebase` bumps it so every widget starts
    over from the new data."""

    def __init__(self, kind: str, id_: str, parent: str = ""):
        self.kind, self.id, self.parent = kind, id_, parent
        self.data, self.version, self.meta = Docs().get(kind, id_)
        self.saved = h(self.data) if self.data is not None else None
        self.loaded = copy.deepcopy(self.data)   # the document as last read or written (for merging)
        self.gen = int(time.time() * 1000) % 10_000_000
        self.reg: dict = {}   # widget key -> how its value goes into data (see text_box, table_box, capture)
        self.epochs: dict = {}   # table -> restarts after the browser dropped its edits (see table_box)

    def rebase(self, keep_last: bool = False):
        """New widget keys, so every widget starts over from the data. `keep_last` keeps the bindings of the
        keys being retired for one more run: after a page switch Streamlit can still deliver a value typed
        just before the click, under the old key."""
        old = self.gen
        self.gen += 1
        self.reg = {k: v for k, v in self.reg.items() if v["gen"] == old} if keep_last else {}
        self.epochs = {}

    def reload(self):
        self.data, self.version, self.meta = Docs().get(self.kind, self.id)
        self.saved = h(self.data) if self.data is not None else None
        self.loaded = copy.deepcopy(self.data)
        self.rebase()

    def refresh_if_stale(self):
        """Someone else saved a newer version and we have nothing unsaved: take theirs."""
        docs = Docs()
        if docs.S and self.data is not None and h(self.data) == self.saved and docs.version(self.kind, self.id) > self.version:
            self.reload()

    def save(self, name: str = "") -> None:
        if self.data is None or h(self.data) == self.saved:
            return
        if API.get("viewer") and API["viewer"]():   # view only: nothing is written
            return
        docs = Docs()
        v = docs.put(self.kind, self.id, self.data, self.version, self.parent, name)
        if v:
            self._written(v)
            return
        # A teammate saved in between. Put our changes on top of theirs; where both changed the same thing,
        # theirs stays and we say so.
        for _ in range(3):
            theirs, tv, meta = docs.get(self.kind, self.id)
            if theirs is None:
                self.reload()
                return
            merged, clash = merge3(self.loaded if self.loaded is not None else {}, self.data, theirs)
            if merged == theirs:      # nothing of ours left to add: just take theirs
                self.data, self.version, self.meta = theirs, tv, meta
                self.saved, self.loaded = h(theirs), copy.deepcopy(theirs)
                self.rebase()
                ss()["_pg_rerun"] = True
                if clash:
                    ss()["pg_flash"] = ("warning", T("conflict", who=(meta or {}).get("updated_by") or "?"))
                return
            v = docs.put(self.kind, self.id, merged, tv, self.parent, name)
            if v:
                self.data = merged
                self._written(v)
                self.rebase()
                ss()["_pg_rerun"] = True   # draw the widgets again from the merged document
                if clash:
                    ss()["pg_flash"] = ("warning", T("conflict", who=(meta or {}).get("updated_by") or "?"))
                return
        self.reload()
        ss()["pg_flash"] = ("warning", T("conflict", who="?"))

    def _written(self, v: int) -> None:
        self.version, self.saved, self.loaded = v, h(self.data), copy.deepcopy(self.data)
        self.meta = {"updated_by": API["me"]() if API.get("me") else "", "updated_at": time.time()}


_MISSING = object()


def merge3(base, mine, theirs):
    """Three way merge of JSON values: what we changed since `base` goes on top of `theirs`, key by key (nested
    dicts too). A key both sides changed differently keeps their value and is reported as a clash."""
    if not (isinstance(base, dict) and isinstance(mine, dict) and isinstance(theirs, dict)):
        if mine == base or theirs == mine:
            return theirs, []
        if theirs == base:
            return mine, []
        return theirs, ["*"]
    out, clash = dict(theirs), []
    for k in set(base) | set(mine):
        b, m, t = base.get(k, _MISSING), mine.get(k, _MISSING), theirs.get(k, _MISSING)
        if m == b:
            continue
        if t == b or t == m:
            if m is _MISSING:
                out.pop(k, None)
            else:
                out[k] = m
        elif isinstance(b, dict) and isinstance(m, dict) and isinstance(t, dict):
            out[k], sub = merge3(b, m, t)
            clash += [f"{k}.{x}" for x in sub]
        else:
            clash.append(k)
    return out, clash


def wc(slot: str, kind: str, id_: str, parent: str = "", default: dict | None = None) -> Working:
    """The working copy in session slot `slot` for document (kind, id); created from `default` when new
    (and only written once something in it changes)."""
    w = ss().get(slot)
    if not isinstance(w, Working) or (w.kind, w.id) != (kind, id_):
        w = Working(kind, id_, parent)
        if w.data is None and default is not None:
            w.data, w.version = copy.deepcopy(default), 0
            w.saved, w.loaded = h(w.data), copy.deepcopy(default)
        ss()[slot] = w
    else:
        w.refresh_if_stale()
    return w


SLOTS = ("pg_w", "ik_w", "rp_w")


def txt(v) -> str:
    """A box or cell value as clean text ('' for None, NaN and the like)."""
    if v is None:
        return ""
    try:
        if pd.isna(v):
            return ""
    except (TypeError, ValueError):
        pass
    return str(v).strip()


def num(v):
    if v is None or v == "":
        return None
    try:
        if pd.isna(v):
            return None
        f = float(re.sub(r"[^0-9.\-]", "", v) if isinstance(v, str) else v)
    except (TypeError, ValueError):
        return None
    return int(f) if f == int(f) else f


def num_text(v) -> str:
    """A number shown in a text cell: '' when empty, thousands separated."""
    n = num(v)
    return "" if n is None else (f"{n:,}" if isinstance(n, int) else f"{n:,.2f}".rstrip("0").rstrip("."))


def flag(v) -> bool:
    if v is None:
        return False
    try:
        if pd.isna(v):
            return False
    except (TypeError, ValueError):
        pass
    if isinstance(v, str):
        return v.strip().lower() in ("true", "1", "yes", "y", "o", "✓", "✅")
    return bool(v)


def _get(slot: str, data: dict, f: str) -> str:
    if slot == "ik_w":
        if f in ("by", "with"):
            return data.get("interviewer" if f == "by" else "attendees") or ""
        if f in ("notes", "summary"):
            return data.get(f) or ""
        return (data.get("answers") or {}).get(f) or ""
    if slot == "rp_w" and f not in ("title", "byline"):
        return (data.get("sections") or {}).get(f) or ""
    return data.get(f) or ""


def _put(slot: str, data: dict, f: str, v: str) -> None:
    if slot == "pg_w":
        if f != "name" or v.strip():
            data[f] = v
    elif slot == "ik_w":
        if f in ("by", "with"):
            data["interviewer" if f == "by" else "attendees"] = v
        elif f in ("notes", "summary"):
            data[f] = v
        else:
            data.setdefault("answers", {})[f] = v
    elif f in ("title", "byline"):
        data[f] = v
    else:
        data.setdefault("sections", {})[f] = v


def wkey(slot: str, f: str) -> str:
    return f"{slot[:2]}_{ss()[slot].gen}_{f}"


def text_box(slot: str, where, label: str, f: str, area: bool = False, **kw) -> str:
    """A text box bound to field `f` of the working copy in `slot`. Its default is the live value, so whenever
    the browser has no value of its own for the box (first draw, or it dropped it) it shows the document."""
    w = ss()[slot]
    key = wkey(slot, f)
    v = (where.text_area if area else where.text_input)(label, value=_get(slot, w.data, f), key=key, **kw)
    v = v if isinstance(v, str) else ""
    _put(slot, w.data, f, v)
    w.reg[key] = {"kind": "text", "f": f, "gen": w.gen}
    return v


def date_box(slot: str, where, label: str, f: str, data: dict) -> str:
    v = where.date_input(label, value=pdate(data.get(f)), key=wkey(slot, f))
    data[f] = v.isoformat() if isinstance(v, date) else ""
    return data[f]


def drop_if_invalid(key: str, ok) -> None:
    """Forget a picker's value that is no longer among its options, so it starts from its default."""
    if key in ss() and not ok(ss()[key]):
        del ss()[key]


def _delta(v) -> dict:
    v = v if isinstance(v, dict) else {}
    return {"edited_rows": {str(k): dict(x or {}) for k, x in (v.get("edited_rows") or {}).items()},
            "added_rows": [dict(x) for x in v.get("added_rows") or [] if isinstance(x, dict)],
            "deleted_rows": sorted(int(x) for x in v.get("deleted_rows") or [] if str(x).lstrip("-").isdigit())}


def lost_edits(last: dict | None, cur: dict) -> bool:
    """True when the browser's copy of a table no longer holds edits it sent before: it was drawn again from
    scratch (a page switch can race an edit). Applying it would undo those edits, so the table starts over
    from the document instead."""
    if not last:
        return False
    le, ce = last["edited_rows"], cur["edited_rows"]
    if any(not set(cols) <= set(ce.get(r, {})) for r, cols in le.items()):
        return True
    if set(last["deleted_rows"]) - set(cur["deleted_rows"]):
        return True
    had = bool(le or last["added_rows"] or last["deleted_rows"])
    return had and not (ce or cur["added_rows"] or cur["deleted_rows"])


def _has_edits(d: dict | None) -> bool:
    return bool(d and (d["edited_rows"] or d["added_rows"] or d["deleted_rows"]))


def _browser_ids() -> set | None:
    """IDs of the widgets whose values the browser sent for this run (None when it sent none, e.g. a page
    change or st.rerun, or when Streamlit's internals can't be read)."""
    try:
        from streamlit.runtime.state.session_state_proxy import get_session_state
        fresh = get_session_state()._state._new_widget_state.states
        return set(fresh) if fresh else None
    except Exception:  # noqa: BLE001
        return None


def _dropped(key: str, e: dict) -> bool:
    """The browser sent values this run but none for this table, although the table holds edits: it drew the
    table again from scratch and shows it without them."""
    sent = ss().get("_pg_sent")
    if not sent or not _has_edits(e.get("last")):
        return False
    try:
        from streamlit.runtime.state.session_state_proxy import get_session_state
        wid = get_session_state()._state._key_id_mapper.get_id_from_key(key, None)
    except Exception:  # noqa: BLE001
        return False
    return wid is not None and wid not in sent


def table_box(slot: str, where, f: str, rows_of, cols: list[str], to_doc, **kw) -> list[dict]:
    """A table editor. It starts from `rows_of(data)` and keeps those starting rows while it lives, because the
    edits Streamlit stores for it are relative to them; `to_doc(data, records)` writes its rows back. When the
    browser lost its copy of the edits, the table starts over (new key) from the document, which has them."""
    w = ss()[slot]
    key = f"{wkey(slot, f)}_{w.epochs.get(f, 0)}"
    e = w.reg.get(key)
    if e and key in ss() and (e.get("restart") or lost_edits(e.get("last"), _delta(ss()[key])) or _dropped(key, e)):
        w.epochs[f] = w.epochs.get(f, 0) + 1
        key, e = f"{wkey(slot, f)}_{w.epochs[f]}", None
    rows = e["rows"] if e and key in ss() else rows_of(w.data)
    ed = where.data_editor(pd.DataFrame(rows, columns=cols), key=key, **kw)
    recs = ed.to_dict("records")
    to_doc(w.data, recs)
    w.reg[key] = {"kind": "table", "to_doc": to_doc, "rows": rows, "cols": cols, "rows_of": rows_of, "gen": w.gen,
                  "last": _delta(ss().get(key)), "restart": False}
    return recs


def apply_delta(rows: list[dict], delta: dict, cols: list[str]) -> list[dict]:
    """What a table editor shows: its starting rows with the edits it keeps in session state
    (cell edits, then deleted rows, then added rows, the order Streamlit uses)."""
    out = [dict(r) for r in rows]
    for i, ch in (delta.get("edited_rows") or {}).items():
        try:
            i = int(i)
        except (TypeError, ValueError):
            continue
        if 0 <= i < len(out) and isinstance(ch, dict):
            out[i].update(ch)
    gone = set()
    for i in delta.get("deleted_rows") or []:
        try:
            gone.add(int(i))
        except (TypeError, ValueError):
            pass
    out = [r for i, r in enumerate(out) if i not in gone]
    out += [{c: a.get(c) for c in cols} for a in delta.get("added_rows") or [] if isinstance(a, dict)]
    return out


def apply_onto(snap: list[dict], now: list[dict], delta: dict, cols: list[str]) -> list[dict]:
    """Edits made against the starting rows `snap`, put on the rows the document has `now` (matched by id when
    the table has one, else by position)."""
    rows = [dict(r) for r in now]
    if "id" in cols:
        pos = {r.get("id"): j for j, r in enumerate(rows) if r.get("id")}

        def at(i: int):
            return pos.get(snap[i].get("id")) if 0 <= i < len(snap) else None
    else:
        def at(i: int):
            return i if 0 <= i < min(len(snap), len(rows)) else None
    for i, ch in (delta.get("edited_rows") or {}).items():
        try:
            j = at(int(i))
        except (TypeError, ValueError):
            continue
        if j is not None and isinstance(ch, dict):
            rows[j].update(ch)
    gone = set()
    for i in delta.get("deleted_rows") or []:
        try:
            gone.add(at(int(i)))
        except (TypeError, ValueError):
            pass
    rows = [r for j, r in enumerate(rows) if j not in gone]
    rows += [{c: a.get(c) for c in cols} for a in delta.get("added_rows") or [] if isinstance(a, dict)]
    return rows


def begin_run() -> None:
    """app.py calls this first in every run, before anything is drawn."""
    ss()["_pg_sent"] = _browser_ids()
    capture()


def capture(slots=SLOTS) -> None:
    """Copy the latest box and table values of the open documents into their working copies, then save.

    app.py calls this first in every run, before anything is drawn. When a click leaves the page right after
    typing, Streamlit may run the new page first and send the typed value a moment later in a run of its own,
    or cut the run the box started short; the start of a run is the one place such a value is always seen."""
    for slot in slots:
        w = ss().get(slot)
        if not isinstance(w, Working) or w.data is None or not w.reg:
            continue
        for key, e in list(w.reg.items()):
            if key not in ss():
                continue
            v = ss()[key]
            if e["kind"] == "text":
                if isinstance(v, str):
                    _put(slot, w.data, e["f"], v)
            elif isinstance(v, dict):
                cur = _delta(v)
                try:
                    if lost_edits(e.get("last"), cur):
                        # drawn again from scratch: its new edits go on top of the document, then it starts over
                        e["to_doc"](w.data, apply_onto(e["rows"], e["rows_of"](w.data), v, e["cols"]))
                        e["restart"] = True
                    else:
                        e["to_doc"](w.data, apply_delta(e["rows"], v, e["cols"]))
                    e["last"] = cur
                except Exception:  # noqa: BLE001
                    pass
        w.save(w.data.get("name") or w.data.get("startup") or w.data.get("title") or "")
    ss().pop("_pg_rerun", None)   # nothing is drawn yet, so a merged document needs no extra run


def harvest_all() -> None:
    capture()


def on_page_switch():
    """Called by app.py when the person moves between pages: keep what was typed last, then give every widget a
    new key so it is drawn again from the live document (the browser may have dropped its own copy)."""
    capture()
    for slot in SLOTS:
        w = ss().get(slot)
        if isinstance(w, Working) and w.data is not None:
            w.rebase(keep_last=True)


# ---------------------------------------------------------------- helpers
def pdate(x) -> date | None:
    if isinstance(x, date):
        return x
    try:
        return date.fromisoformat(str(x)[:10]) if x else None
    except ValueError:
        return None


def iso(v) -> str:
    """A date cell from a table editor as YYYY-MM-DD ('' for empty, NaT or junk)."""
    try:
        if v is None or pd.isna(v):
            return ""
    except (TypeError, ValueError):
        pass
    d = pdate(v.date() if hasattr(v, "date") and callable(v.date) else v)
    return d.isoformat() if d else ""


def fmt_num(v) -> str:
    if v is None or v == "":
        return "-"
    try:
        f = float(v)
    except (TypeError, ValueError):
        return str(v)
    return f"{int(f):,}" if f == int(f) else f"{f:,.1f}"


def stage_summary(d: dict) -> dict:
    st_ = d.get("stages") or []
    done = sum(1 for s in st_ if s.get("status") == "done")
    now = next((s for s in st_ if s.get("status") == "doing"), None)
    nxt = sorted([s for s in st_ if s.get("status") != "done" and pdate(s.get("due"))], key=lambda s: s["due"])
    return {"n": len(st_), "done": done, "now": now, "next": nxt[0] if nxt else None}


def dday(due: date) -> str:
    n = (due - date.today()).days
    return T("today") if n == 0 else T("dday", n=n) if n > 0 else T("overdue", n=-n)


def directory_startups() -> list[dict]:
    return API["dir_rows"]("startup") if API.get("dir_rows") else []


def startup_rows(d: dict) -> list[dict]:
    """The program's startups with their directory details (names that left the directory are kept). A startup is
    found by its English or Korean name, so renaming one of the two keeps the link."""
    by, loose = {}, {}
    for r in directory_startups():
        for n in (r.get("Company (KR)"), r.get("Company (EN)"), API["dir_name"]("startup", r)):
            if n:
                by[norm(n)] = r
                loose.setdefault(company.name_key(n), r)   # 'COILS Co., Ltd' and 'COILS' are one company
    out = []
    for n in d.get("startups") or []:
        r = by.get(norm(n)) or loose.get(company.name_key(n)) or {}
        out.append({"key": norm(n), "name": n, "kr": r.get("Company (KR)", ""), "tags": r.get("Tags", ""),
                    "ceo": r.get("CEO", ""), "web": r.get("Website", ""), "stage": r.get("Stage", ""),
                    "raised": r.get("Raised", ""), "one_liner": ((r.get("One-liner (KR)") if lang() == "ko" else "") or r.get("One-liner")
                                                  or r.get("One-liner (KR)") or ""),
                    "row": dict(r) if r else {"Company (EN)": n}})
    return out


def rename_startup(old: str, new: str) -> list[str]:
    """A startup was renamed in Companies: follow the new name in every program (its startups and outcomes) and
    move its intake interview, which is filed under the name. Returns the programs that changed."""
    o = norm(old)
    if not o or not norm(new) or o == norm(new):
        return []
    docs, done = Docs(), []
    for r in docs.list("program"):
        pid = r["id"]
        for _ in range(3):   # a teammate may save the program at the same moment: read again and retry
            d, ver, _m = docs.get("program", pid)
            if d is None:
                break
            hit = [x for x in d.get("startups") or [] if norm(x) == o]
            outs = [x for x in d.get("outcomes") or [] if norm(x.get("startup")) == o]
            if not hit and not outs:
                break
            d["startups"] = [new if norm(x) == o else x for x in d.get("startups") or []]
            for x in outs:
                x["startup"] = new
            if docs.put("program", pid, d, ver, "", d.get("name") or "") is None:
                continue
            done.append(d.get("name") or pid)
            for x in hit:
                ik, _v, _m2 = docs.get("intake", f"{pid}:{x}")
                if ik is not None and docs.version("intake", f"{pid}:{new}") == 0:
                    ik["startup"] = new
                    if docs.put("intake", f"{pid}:{new}", ik, 0, pid, new) is not None:
                        docs.archive("intake", f"{pid}:{x}")
            mem = ss().get("ik_pick_mem") or {}
            if norm(mem.get(pid)) == o:
                mem[pid] = new
            for slot in ("pg_w", "ik_w"):   # open copies start again from the renamed documents
                w = ss().get(slot)
                if isinstance(w, Working) and pid in (w.id, w.parent):
                    ss().pop(slot, None)
            break
    ss()["_pg_cache"] = {}
    return done


def company_history(names: list[str]) -> list[dict]:
    """The programs a startup took part in, with its interview, meetings and outcomes (for its profile)."""
    keys = {norm(n) for n in names if n}
    out = []
    if not keys:
        return out
    for r in Docs().list("program", with_data=True):
        d = r.get("data") or {}
        hit = next((n for n in d.get("startups") or [] if norm(n) in keys), None)
        if not hit:
            continue
        k = norm(hit)
        ik = intake_map(r["id"]).get(k, {})
        m = matching_for(d)["startups"].get(k, {}) if d.get("events") else {}
        outs = [o for o in d.get("outcomes") or [] if norm(o.get("startup")) == k]
        out.append({"id": r["id"], "name": d.get("name") or r.get("name") or "", "start": d.get("start"),
                    "end": d.get("end"), "intake": ik.get("status") or "", "meetings": m.get("total", 0),
                    "done": m.get("done", 0),
                    "outcomes": [{"type": label_of(OUTCOMES, o.get("type") or "other"), "partner": o.get("partner") or "",
                                  "date": o.get("date") or "", "amount": o.get("amount") or ""} for o in outs]})
    return sorted(out, key=lambda x: str(x.get("start") or ""), reverse=True)


def _cache() -> dict:
    return ss().setdefault("_pg_cache", {})


def matching_for(d: dict) -> dict:
    keys = {norm(n) for n in d.get("startups") or []}
    ck = ("m", tuple(d.get("events") or []))
    if ck not in _cache():
        _cache()[ck] = API["matching_stats"](d.get("events") or []) if API.get("matching_stats") else None
    stats = _cache()[ck]
    if not stats:
        return {"events": [], "total": 0, "by": {}, "partners": set(), "startups": {}}
    if keys:   # only this program's startups
        sts = {k: v for k, v in stats["startups"].items() if k in keys}
        by: dict = {}
        for v in sts.values():
            for s_, n in v["by"].items():
                by[s_] = by.get(s_, 0) + n
        partners = set().union(*[set(v["partners"]) for v in sts.values()]) if sts else set()
        return {"events": stats["events"], "total": sum(v["total"] for v in sts.values()), "by": by,
                "partners": partners, "startups": sts}
    return stats


def intake_map(pid: str) -> dict:
    ck = ("ik", pid)
    if ck not in _cache():
        _cache()[ck] = {norm(r["data"].get("startup")): r["data"] for r in Docs().list("intake", pid, with_data=True)
                        if r.get("data")}
    out = dict(_cache()[ck])
    w = ss().get("ik_w")
    if isinstance(w, Working) and w.parent == pid and w.data:     # the open interview as it is right now
        out[norm(w.data.get("startup"))] = w.data
    return out


def kpi_values(d: dict, match: dict, intakes: dict) -> list[dict]:
    outs = d.get("outcomes") or []
    rows = []
    for k in d.get("kpis") or []:
        src = k.get("source") or ""
        if src == "meetings_done":
            actual = match["by"].get("Done", 0)
        elif src == "meetings_all":
            actual = match["total"]
        elif src == "intake_done":
            actual = sum(1 for v in intakes.values() if v.get("status") == "done")
        elif src.startswith("outcome:"):
            actual = sum(1 for o in outs if o.get("type") == src.split(":", 1)[1])
        elif src.startswith("amount:"):
            actual = sum(float(o.get("amount") or 0) for o in outs if o.get("type") == src.split(":", 1)[1])
        else:
            actual = k.get("manual")
        try:
            rate = float(actual) / float(k["target"]) if k.get("target") not in (None, "", 0) and actual not in (None, "") else None
        except (TypeError, ValueError, ZeroDivisionError):
            rate = None
        unit = k.get("unit") or ""
        rows.append({**k, "actual": actual, "rate": rate,
                     "target_s": f"{fmt_num(k.get('target'))}{unit if unit and not unit.startswith('/') else ''}"
                     if k.get("target") not in (None, "") else "-",
                     "actual_s": f"{fmt_num(actual)}{unit if unit and not unit.startswith('/') else ''}"
                     if actual not in (None, "") else "-",
                     "rate_s": f"{rate * 100:.1f}%" if rate is not None else "-"})
    return rows


# ---------------------------------------------------------------- table rows -> document
STAGE_COLS = ["id", "status", "name", "start", "due", "owner", "note"]


def _rid(r: dict, prefix: str, g: int, i: int) -> str:
    v = r.get("id")
    return v if isinstance(v, str) and v else f"{prefix}{g}n{i}"


def stage_rows(data: dict) -> list[dict]:
    return [{"id": s_.get("id"), "status": label_of(STATUS, s_.get("status", "todo")), "name": s_.get("name", ""),
             "start": pdate(s_.get("start")), "due": pdate(s_.get("due")), "owner": s_.get("owner", ""),
             "note": s_.get("note", "")} for s_ in data.get("stages") or []]


def stages_to_doc(g: int):
    def conv(data: dict, recs: list[dict]) -> None:
        cur = {s_.get("id"): s_ for s_ in data.get("stages") or []}
        out = []
        for i, r in enumerate(recs):
            if not txt(r.get("name")):
                continue
            sid = _rid(r, "s", g, i)
            out.append({"id": sid, "name": txt(r.get("name")), "status": code_of(STATUS, txt(r.get("status"))) or "todo",
                        "start": iso(r.get("start")), "due": iso(r.get("due")), "owner": txt(r.get("owner")),
                        "note": txt(r.get("note")), "checklist": (cur.get(sid) or {}).get("checklist", [])})
        data["stages"] = out
    return conv


def checklist_rows(pick: str):
    def rows_of(data: dict) -> list[dict]:
        ck = next((s_.get("checklist", []) for s_ in data.get("stages") or [] if s_.get("id") == pick), [])
        return [{"done": bool(x.get("done")), "text": x.get("text", "")} for x in ck]
    return rows_of


def checklist_to_doc(pick: str):
    def conv(data: dict, recs: list[dict]) -> None:
        items = [{"text": txt(r.get("text")), "done": flag(r.get("done"))} for r in recs if txt(r.get("text"))]
        for s_ in data.get("stages") or []:
            if s_.get("id") == pick:
                s_["checklist"] = items
    return conv


def questions_to_doc(g: int):
    def conv(data: dict, recs: list[dict]) -> None:
        data["questions"] = [{"id": _rid(r, "q", g, i), "section": txt(r.get("section")), "text": txt(r.get("text"))}
                             for i, r in enumerate(recs) if txt(r.get("text"))]
    return conv


def kpi_rows(src_labels: dict):
    def rows_of(data: dict) -> list[dict]:
        return [{"id": k.get("id"), "name": k.get("name"), "target": k.get("target"), "unit": k.get("unit"),
                 "source": src_labels.get(k.get("source") or "", k.get("source")), "manual": num_text(k.get("manual"))}
                for k in data.get("kpis") or []]
    return rows_of


def kpis_to_doc(g: int, inv: dict):
    def conv(data: dict, recs: list[dict]) -> None:
        data["kpis"] = [{"id": _rid(r, "k", g, i), "name": txt(r.get("name")), "target": num(r.get("target")),
                         "unit": txt(r.get("unit")), "source": inv.get(txt(r.get("source")), ""),
                         "manual": num(r.get("manual"))}
                        for i, r in enumerate(recs) if txt(r.get("name"))]
    return conv


def outcome_rows(olab: dict):
    def rows_of(data: dict) -> list[dict]:
        return [{"id": o.get("id"), "date": pdate(o.get("date")), "startup": o.get("startup"),
                 "partner": o.get("partner"), "type": olab.get(o.get("type"), o.get("type")),
                 "amount": num_text(o.get("amount")), "note": o.get("note")} for o in data.get("outcomes") or []]
    return rows_of


def outcomes_to_doc(g: int, oinv: dict):
    def conv(data: dict, recs: list[dict]) -> None:
        data["outcomes"] = [{"id": _rid(r, "o", g, i), "date": iso(r.get("date")), "startup": txt(r.get("startup")),
                             "partner": txt(r.get("partner")),
                             "type": oinv.get(txt(r.get("type")), txt(r.get("type")) or "other"),
                             "amount": num(r.get("amount")), "note": txt(r.get("note"))}
                            for i, r in enumerate(recs) if txt(r.get("startup")) or txt(r.get("partner"))]
    return conv


def quote_to_doc(g: int):
    def conv(data: dict, recs: list[dict]) -> None:
        q = data.setdefault("quote", {"currency": "KRW", "vat": True, "items": []})
        q["items"] = [{"id": _rid(r, "i", g, i), "cat": txt(r.get("cat")), "item": txt(r.get("item")),
                       "spec": txt(r.get("spec")), "price": num(r.get("price")), "qty": num(r.get("qty")),
                       "unit": txt(r.get("unit")), "note": txt(r.get("note"))}
                      for i, r in enumerate(recs) if txt(r.get("item")) or txt(r.get("cat"))]
    return conv


# ---------------------------------------------------------------- hub
def page():
    ss()["_pg_cache"] = {}
    box = st.container()
    for fk in ("flash", "pg_flash"):
        flash = ss().pop(fk, None)
        if flash and flash[0] == "success":
            st.toast(flash[1], icon=":material/check_circle:")
        elif flash:
            getattr(box, flash[0])(flash[1])
    qp = st.query_params.get("program")
    if qp and ss().get("pg_open") != qp and not ss().get("pg_closed"):
        ss().pg_open = qp
    pid = ss().get("pg_open")
    if pid:
        program_view(pid)
    else:
        hub()
    if ss().pop("_pg_rerun", False):
        st.rerun()


def cb_open(pid: str):
    ss().pg_open = pid
    ss().pg_closed = False
    st.query_params["program"] = pid


def cb_close():
    harvest_all()
    ss().pg_open = None
    ss().pg_closed = True
    st.query_params.pop("program", None)


def cb_create(example: bool = False):
    s = ss()
    name = (s.get("np_name") or "").strip()
    if example:
        today = date.today()
        names = [API["dir_name"]("startup", r) for r in directory_startups()][:33]
        d = make_program("예시 · CES 2027 참가 지원" if lang() == "ko" else "Example · CES 2027 delegation", "expo",
                         today - timedelta(days=40), today + timedelta(days=60), "창업진흥원" if lang() == "ko" else "Client",
                         names)
        for st_ in d["stages"]:   # stages before today look done, the current one in progress
            if pdate(st_["due"]) < today:
                st_["status"] = "done"
                for c in st_["checklist"]:
                    c["done"] = True
            elif pdate(st_["start"]) <= today:
                st_["status"] = "doing"
    else:
        if not name:
            s.pg_flash = ("error", T("need_name"))
            return
        names = [API["dir_name"]("startup", r) for r in directory_startups()] if s.get("np_all") else []
        d = make_program(name, s.get("np_tpl", "accel"), s.get("np_start"), s.get("np_end"), s.get("np_client", ""),
                         names)
        facts = s.pop("np_gm", None)
        if facts:   # what the 공문 said: budget, tasks, and a quote ready to fill in
            gm_program_fill(d, {**facts, "sender": "", "start": None, "end": None})
            gm_quote_fill(d.setdefault("quote", {"currency": "KRW", "vat": True, "items": []}), facts)
    pid = new_id("p")
    Docs().put("program", pid, d, 0, "", d["name"])
    for k in ("np_name", "np_client"):
        s[k] = ""
    for k in ("np_gm_up", "np_start", "np_end"):
        try:
            s.pop(k, None)
        except Exception:  # noqa: BLE001
            pass
    cb_open(pid)


def cb_np_gongmun():
    """New program from a 공문: the name, client and dates fill in; the budget, tasks and quote come along."""
    import gongmun
    f_ = ss().get("np_gm_up")
    if not f_:
        ss().pop("np_gm", None)
        return
    try:
        facts = gongmun.parse(gongmun.read_text(f_.name, f_.getvalue()))
    except ValueError as e:
        ss().pg_flash = ("warning", {"scanned": T("gm_scanned"), "type": T("gm_type")}.get(str(e), T("gm_fail", e=e)))
        return
    except Exception as e:  # noqa: BLE001
        ss().pg_flash = ("warning", T("gm_fail", e=e))
        return
    n = 0
    if facts.get("project"):
        ss()["np_name"] = facts["project"]
        n += 1
    if facts.get("sender"):
        ss()["np_client"] = facts["sender"]
        n += 1
    if facts.get("start"):
        ss()["np_start"] = facts["start"]
        n += 1
    if facts.get("end"):
        ss()["np_end"] = facts["end"]
        n += 1
    ss()["np_gm"] = facts
    n += sum(1 for k_ in ("budget", "tasks", "due") if facts.get(k_))
    ss().pg_flash = ("success", T("np_gm_ok", n=n)) if n else ("warning", T("gm_none"))


def new_program_form():
    import gongmun
    st.caption(f":material/description: **{T('np_from_gm')}** · {T('np_gm_cap')}")
    st.file_uploader(T("np_from_gm"), type=list(gongmun.SUFFIXES), key="np_gm_up", on_change=cb_np_gongmun,
                     label_visibility="collapsed")
    st.text_input(T("p_name"), key="np_name", placeholder="CES 2027 Korea Startup Delegation")
    st.text_input(T("p_client"), key="np_client", placeholder="창업진흥원")
    st.selectbox(T("p_template"), list(TEMPLATES), key="np_tpl", format_func=lambda k: L2(TEMPLATES[k][0]))
    a, b = st.columns(2)
    if "np_start" not in ss():   # defaults set here, so a 공문 can fill them without a clash
        ss()["np_start"] = date.today()
    if "np_end" not in ss():
        ss()["np_end"] = date.today() + timedelta(days=90)
    a.date_input(T("p_start"), key="np_start")
    b.date_input(T("p_end"), key="np_end")
    n = len(directory_startups())
    if n:
        st.checkbox(T("np_all", n=n), value=True, key="np_all")
    st.button(T("create"), type="primary", on_click=cb_create)


def hub():
    docs = Docs()
    progs = docs.list("program", with_data=True)
    h1, h2 = st.columns([4, 1], vertical_alignment="center")
    h1.subheader(T("programs"), anchor=False)
    with h2.container(horizontal=True, horizontal_alignment="right"):
        with st.popover(T("new_program"), type="primary", icon=":material/add:"):
            new_program_form()
    if not progs:
        st.info(T("empty_hub"))
        st.button(T("example"), on_click=cb_create, args=(True,))
        return

    # deadlines across every program
    today = date.today()
    due = []
    for p in progs:
        for s_ in p["data"].get("stages") or []:
            dd = pdate(s_.get("due"))
            if s_.get("status") != "done" and dd and dd <= today + timedelta(days=14):
                due.append((dd, p, s_))
    with st.container(border=True):
        st.markdown(f"**{T('upcoming')}**")
        if not due:
            st.caption(T("nothing_due"))
        for dd, p, s_ in sorted(due, key=lambda x: x[0])[:10]:
            late = dd < today
            a, b, c = st.columns([0.7, 6, 1], vertical_alignment="center")
            a.markdown(f":{'red' if late else 'orange' if (dd - today).days <= 3 else 'blue'}-badge[{dday(dd)}]")
            b.markdown(f"**{s_.get('name')}** · {p['data'].get('name')}"
                       + (f" · {s_['owner']}" if s_.get("owner") else ""))
            with c.container(horizontal=True, horizontal_alignment="right"):
                st.button(T("open"), key=f"due_{p['id']}_{s_.get('id')}", on_click=cb_open, args=(p["id"],),
                          type="tertiary", icon=":material/arrow_forward:", icon_position="right")

    cols = st.columns(3)
    for i, p in enumerate(progs):
        d = p["data"]
        sm = stage_summary(d)
        with cols[i % 3].container(border=True):
            st.markdown(f"#### {d.get('name')}")
            st.caption(" · ".join(x for x in (d.get("client"), period_md(d),
                                              T("n_startups", n=len(d.get('startups') or []))) if x))
            st.progress(sm["done"] / sm["n"] if sm["n"] else 0.0,
                        text=T("progress", d=sm["done"], n=sm["n"]) if sm["n"] else "")
            lines = []
            if sm["now"]:
                lines.append(T("stage_now", s=sm["now"]["name"]))
            if sm["next"]:
                lines.append(T("next_due", s=sm["next"]["name"], d=dday(pdate(sm["next"]["due"]))))
            elif sm["n"]:
                lines.append(T("all_done"))
            if lines:
                st.markdown("  \n".join(lines))
            st.button(T("open"), key=f"open_{p['id']}", on_click=cb_open, args=(p["id"],), width="stretch")


# ---------------------------------------------------------------- one program
TAB_KEYS = ("tab_overview", "tab_stages", "tab_startups", "tab_intake", "tab_kpi", "tab_report")


def period_md(d: dict) -> str:
    """2026. 12. 7. ~ 2027. 1. 31. for a caption. The year's dot is escaped: a line that starts "2026. " is a
    numbered list to Markdown, which pushes the text out to the left."""
    if not (d.get("start") or d.get("end")):
        return ""
    return f"{docgen.kdate(d.get('start'))} ~ {docgen.kdate(d.get('end'))}".replace(". ", "\\. ", 1)


def program_view(pid: str):
    w = wc("pg_w", "program", pid)
    if w.data is None:
        st.warning(T("missing"))
        st.button(T("back"), on_click=cb_close)
        return
    d, g = w.data, w.gen
    top1, top2 = st.columns([5, 1.6], vertical_alignment="center")
    top1.button(T("back"), on_click=cb_close, type="tertiary")
    if w.meta.get("updated_at"):
        when = time.strftime("%m-%d %H:%M", time.localtime(w.meta.get("updated_at") or time.time()))
        by = w.meta.get("updated_by") if w.meta.get("updated_by") not in (None, "", "someone") else ""
        top2.caption(T("saved_by", when=when, who=by) if by else T("saved_at", when=when))
    st.markdown(f"## {d.get('name')}")
    sm = stage_summary(d)
    st.caption(" · ".join(x for x in (d.get("client"), period_md(d),
                                      T("n_startups", n=len(d.get('startups') or [])),
                                      T("progress", d=sm["done"], n=sm["n"]) if sm["n"] else "") if x))
    # The open tab survives reruns (it is tracked by key) and coming back from another page (remembered here).
    # It is remembered by position, so switching the language keeps the same tab open.
    labels = [T(k) for k in TAB_KEYS]
    tkey, mem = f"pg_tab_{pid}_{lang()}", ss().setdefault("pg_tab_mem", {})
    at = mem.get(pid) if isinstance(mem.get(pid), int) and 0 <= mem.get(pid) < len(labels) else 0
    tabs = st.tabs(labels, key=tkey, on_change="rerun", default=labels[at])
    if ss().get(tkey) in labels:
        mem[pid] = labels.index(ss()[tkey])
    parts = (lambda: tab_overview(pid, d), lambda: tab_stages(d, g), lambda: tab_startups(pid, d),
             lambda: tab_intake(pid, d, g), lambda: tab_kpi(pid, d, g), lambda: tab_report(pid, d, g))
    for tab, draw in zip(tabs, parts):
        if tab.open is False:   # only the open tab is drawn: a click on another tab reruns anyway
            continue
        with tab:
            draw()
    if ss().get("pg_w") is w and ss().get("pg_open"):
        w.save(d.get("name", ""))


def cb_delete(pid: str):
    if ss().get("pg_del_ok"):
        Docs().archive("program", pid)
        ss().pg_del_ok = False
        ss().pg_flash = ("success", T("deleted"))
        cb_close()


def tab_overview(pid: str, d: dict):
    c1, c2 = st.columns(2)
    text_box("pg_w", c1, T("p_name"), "name")
    text_box("pg_w", c2, T("p_client"), "client")
    c3, c4, c5, c6 = st.columns(4)
    date_box("pg_w", c3, T("p_start"), "start", d)
    date_box("pg_w", c4, T("p_end"), "end", d)
    text_box("pg_w", c5, T("p_pm"), "pm")
    text_box("pg_w", c6, T("p_team"), "team")
    text_box("pg_w", st, T("p_summary"), "summary", area=True, height=110)
    text_box("pg_w", st, T("p_budget"), "budget")
    choices = API["event_choices"]() if API.get("event_choices") else []
    if choices:
        names = dict(choices)
        k = wkey("pg_w", "events")
        drop_if_invalid(k, lambda v: all(e in names for e in v or []))
        d["events"] = st.multiselect(T("events_link"), list(names), default=[e for e in d.get("events") or [] if e in names],
                                     format_func=lambda e: names.get(e, e), key=k, help=T("events_help"))
    else:
        st.caption(T("no_events"))
    with st.popover(T("manage")):
        st.checkbox(T("delete_confirm"), key="pg_del_ok")
        st.button(T("delete_prog"), on_click=cb_delete, args=(pid,), disabled=not ss().get("pg_del_ok"))


def cb_sched_add():
    s = ss()
    name, start = " ".join((s.get("sc_name") or "").split()), s.get("sc_from")
    if not name or not start:
        s.pg_flash = ("error", T("sched_need"))
        return
    end = s.get("sc_to") or start
    s["pg_sched_add"] = {"id": new_id("s"), "name": name, "status": "todo", "start": iso(start),
                         "due": iso(max(start, end)), "owner": (s.get("sc_owner") or "").strip(),
                         "note": (s.get("sc_note") or "").strip(), "checklist": []}
    for k in ("sc_name", "sc_owner", "sc_note"):
        s[k] = ""
    s["sc_to"] = None


def tab_stages(d: dict, g: int):
    w = ss()["pg_w"]
    add = ss().pop("pg_sched_add", None)
    if add:   # an event from the form: into the list in date order, and the table starts again from it
        st_ = list(d.get("stages") or [])
        at = next((i for i, x in enumerate(st_) if (x.get("start") or x.get("due") or "9") > add["start"]), len(st_))
        st_.insert(at, add)
        d["stages"] = st_
        for key, e in w.reg.items():
            if key.startswith(wkey("pg_w", "stages")):
                e["restart"] = True
        ss().pg_flash = ("success", T("sched_added", n=add["name"]))
        ss()["_pg_rerun"] = True
    top = st.container(horizontal=True, vertical_alignment="center")
    top.caption(T("stages_help"))
    with top.popover(T("sched_add"), icon=":material/event:", type="primary"):
        st.text_input(T("sched_name"), key="sc_name", placeholder=T("sched_ph"))
        a, b = st.columns(2)
        a.date_input(T("sched_from"), value=date.today() + timedelta(days=1), key="sc_from")
        b.date_input(T("sched_to"), value=None, key="sc_to")
        st.text_input(T("sched_owner"), key="sc_owner")
        st.text_input(T("sched_note"), key="sc_note", placeholder=T("sched_note_ph"))
        st.button(T("sched_go"), type="primary", on_click=cb_sched_add, key="sc_go")
    labels = [L2(v) for v in STATUS.values()]
    table_box("pg_w", st, "stages", stage_rows, STAGE_COLS, stages_to_doc(g),
              num_rows="dynamic", hide_index=True, width="stretch",
              column_config={"id": None,
                             "status": st.column_config.SelectboxColumn(T("col_status"), options=labels, width="small"),
                             "name": st.column_config.TextColumn(T("col_stage"), width="medium"),
                             "start": st.column_config.DateColumn(T("col_start"), format="YYYY-MM-DD"),
                             "due": st.column_config.DateColumn(T("col_due"), format="YYYY-MM-DD"),
                             "owner": st.column_config.TextColumn(T("col_owner"), width="small"),
                             "note": st.column_config.TextColumn(T("col_note"), width="large")})
    out = d.get("stages") or []

    # timeline
    tl = [s_ for s_ in out if pdate(s_["due"])]
    if tl:
        import altair as alt
        data = pd.DataFrame([{"stage": s_["name"], "from": pdate(s_["start"]) or pdate(s_["due"]) - timedelta(days=1),
                              "to": pdate(s_["due"]) + timedelta(days=1), "status": label_of(STATUS, s_["status"]),
                              "owner": s_["owner"]} for s_ in tl])
        bars = alt.Chart(data).mark_bar(cornerRadius=4).encode(
            x=alt.X("from:T", title=None, axis=alt.Axis(format="%m/%d", grid=True)), x2="to:T",
            y=alt.Y("stage:N", sort=None, title=None, axis=alt.Axis(labelOverlap=False, labelLimit=220, labelFontSize=12)),
            color=alt.Color("status:N", title=None, legend=alt.Legend(orient="top"),
                            scale=alt.Scale(domain=[L2(v) for v in STATUS.values()], range=list(STATUS_COLORS.values()))),
            tooltip=["stage", "status", "owner", alt.Tooltip("from:T", format="%Y-%m-%d"), alt.Tooltip("to:T", format="%Y-%m-%d")])
        rule = alt.Chart(pd.DataFrame({"t": [pd.Timestamp(date.today())]})).mark_rule(color="#E5484D", strokeDash=[4, 3]).encode(x="t:T")
        st.altair_chart((bars + rule).properties(height=max(160, 30 * len(tl) + 30)), width="stretch")
    else:
        st.caption(T("no_dates"))

    # checklist of one stage
    if out:
        st.markdown(f"**{T('checklist')}**")
        names = {s_["id"]: s_["name"] for s_ in out}
        k = wkey("pg_w", "ckpick")
        drop_if_invalid(k, lambda v: v in names)
        first_open = next((s_["id"] for s_ in out if s_["status"] == "doing"), out[0]["id"])
        pick = st.selectbox(T("ck_for"), list(names), index=list(names).index(first_open), format_func=lambda x: names[x],
                            key=k, label_visibility="collapsed")
        table_box("pg_w", st, f"ck_{pick}", checklist_rows(pick), ["done", "text"], checklist_to_doc(pick),
                  num_rows="dynamic", hide_index=True, width="stretch",
                  column_config={"done": st.column_config.CheckboxColumn(T("ck_done"), width="small"),
                                 "text": st.column_config.TextColumn(T("ck_item"), width="large")})
        items = next((s_.get("checklist", []) for s_ in d.get("stages") or [] if s_["id"] == pick), [])
        st.caption(T("ck_count", d=sum(1 for x in items if x["done"]), n=len(items)))


def tab_startups(pid: str, d: dict):
    rows = directory_startups()
    names = [API["dir_name"]("startup", r) for r in rows]
    if not names and not d.get("startups"):
        st.info(T("dir_empty"))
        if API.get("pages", {}).get("companies"):
            st.page_link(API["pages"]["companies"], label=T("go_companies"))
        return
    opts = names + [n for n in (d.get("startups") or []) if n not in names]
    w = ss()["pg_w"]
    if ss().pop("pg_add_all", None) == pid:
        have = {norm(n) for n in d.get("startups") or []} | {company.name_key(n) for n in d.get("startups") or []}
        new = [n for n in names if norm(n) not in have and company.name_key(n) not in have]
        d["startups"] = list(d.get("startups") or []) + new
        w.epochs["startups_ms"] = w.epochs.get("startups_ms", 0) + 1   # the box starts again from the list
        ss().pg_flash = ("success", T("added_all", n=len(new)))
        ss()["_pg_rerun"] = True
    k = f"{wkey('pg_w', 'startups')}_{w.epochs.get('startups_ms', 0)}"
    drop_if_invalid(k, lambda v: all(n in opts for n in v or []))
    d["startups"] = st.multiselect(T("pick_startups"), opts, default=[n for n in d.get("startups") or [] if n in opts],
                                   key=k, help=T("pick_help"))
    have = {company.name_key(x) for x in d["startups"]} | {norm(x) for x in d["startups"]}
    missing = [n for n in names if norm(n) not in have and company.name_key(n) not in have]
    if missing:
        st.button(T("add_all", n=len(missing)), key=f"pg_addall_{pid}", icon=":material/playlist_add:",
                  on_click=lambda: ss().__setitem__("pg_add_all", pid))
    if not d["startups"]:
        return
    match = matching_for(d)
    intakes = intake_map(pid)
    outs = d.get("outcomes") or []
    srows = startup_rows(d)
    table = []
    for s_ in srows:
        m = match["startups"].get(s_["key"], {})
        table.append({T("c_company"): s_["name"], T("c_kr"): s_["kr"],
                      T("c_stage"): company.stage_label(s_["stage"], lang()), T("c_tags"): company.tags_of(s_["tags"]),
                      T("c_intake"): "✅" if intakes.get(s_["key"], {}).get("status") == "done" else "·",
                      T("c_meet"): m.get("total", 0), T("c_done"): m.get("done", 0),
                      T("c_out"): sum(1 for o in outs if norm(o.get("startup")) == s_["key"])})
    dist = docgen.stage_line([s_["stage"] for s_ in srows], lang())
    if dist:
        st.caption(f"{T('by_stage')} · {dist}")
    st.dataframe(pd.DataFrame(table), hide_index=True, width="stretch", placeholder="")
    bar = st.container(horizontal=True, vertical_alignment="center")
    title = f"{d.get('name') or ''} {docgen.tr('booklet', lang())}".strip()
    rows_, lg_ = [s_["row"] for s_ in srows], lang()
    bar.download_button(T("booklet_dl"), deferred_hwpx(lambda: docgen.company_booklet(rows_, lg_, title)),
                        fname(title), key=f"pg_bk_{pid}", mime=HWPX_MIME, icon=":material/description:",
                        on_click="ignore", help=T("booklet_help"))
    if API.get("pages", {}).get("companies"):
        bar.page_link(API["pages"]["companies"], label=T("go_companies"), icon=":material/apartment:")


# ---------------------------------------------------------------- intake interviews
def tab_intake(pid: str, d: dict, g: int):
    srows = startup_rows(d)
    if not srows:
        st.info(T("ik_none"))
        return
    intakes = intake_map(pid)
    done = sum(1 for s_ in srows if intakes.get(s_["key"], {}).get("status") == "done")
    names = [s_["name"] for s_ in srows]
    pk, mem = f"ik_pick_{pid}", ss().setdefault("ik_pick_mem", {})
    drop_if_invalid(pk, lambda v: v in names)
    top1, top2, top3 = st.columns([1.3, 2, 0.9], vertical_alignment="bottom")
    pick = top1.selectbox(T("ik_pick"), names, index=names.index(mem[pid]) if mem.get(pid) in names else 0, key=pk,
                          format_func=lambda n: f"{n}  ·  {T('ik_done')}" if intakes.get(norm(n), {}).get("status") == "done" else n)
    top2.progress(done / len(srows), text=T("ik_progress", d=done, n=len(srows)))
    with top3.container(horizontal=True, horizontal_alignment="right"):
        with st.popover(T("ik_questions"), icon=":material/edit_note:"):
            st.caption(T("ik_q_help"))
            table_box("pg_w", st, "questions", lambda data: data.get("questions") or [], ["id", "section", "text"],
                      questions_to_doc(g), num_rows="dynamic", hide_index=True, width="stretch",
                      column_config={"id": None, "section": st.column_config.TextColumn(T("q_section"), width="small"),
                                     "text": st.column_config.TextColumn(T("q_text"), width="large")})
    mem[pid] = pick
    srow = next(s_ for s_ in srows if s_["name"] == pick)
    default = {"startup": pick, "date": date.today().isoformat(), "interviewer": who(),
               "attendees": "", "status": "todo", "answers": {q["id"]: "" for q in d.get("questions") or []},
               "notes": "", "summary": "", "suggest": {}}
    w = wc("ik_w", "intake", f"{pid}:{pick}", pid, default)
    r, rg = w.data, w.gen
    a1, a2, a3, a4 = st.columns([1, 1.2, 2, 1])
    date_box("ik_w", a1, T("ik_date"), "date", r)
    text_box("ik_w", a2, T("ik_by"), "by")
    text_box("ik_w", a3, T("ik_with"), "with")
    stl = {"todo": T("ik_todo"), "done": T("ik_done")}
    k = wkey("ik_w", "status")
    drop_if_invalid(k, lambda v: v in stl)
    r["status"] = a4.selectbox(T("ik_status"), list(stl), index=1 if r.get("status") == "done" else 0,
                               format_func=stl.get, key=k)
    section = None
    for q in d.get("questions") or []:
        if q.get("section") and q["section"] != section:
            section = q["section"]
            st.markdown(f"**{section}**")
        text_box("ik_w", st, q["text"], q["id"], area=True, height=80)
    text_box("ik_w", st, T("ik_notes"), "notes", area=True, height=80)

    bar = st.container(horizontal=True, vertical_alignment="center")
    c1 = c2 = c3 = bar
    if ai.available():
        if c1.button(T("ik_ai"), key=f"ik_{rg}_ai", type="primary", icon=":material/auto_awesome:"):
            qa = [(q.get("section", ""), q["text"], (r.get("answers") or {}).get(q["id"], "")) for q in d.get("questions") or []]
            profile = {k_: srow.get(k_) for k_ in ("name", "kr", "tags", "stage", "one_liner")}
            try:
                with st.spinner(T("rp_ai_wait")):
                    r["summary"], r["suggest"] = ai.summarize_intake(pick, profile, qa, r.get("notes", ""), lang())
                w.rebase()
                w.save(pick)
                st.rerun()
            except Exception as e:  # noqa: BLE001
                st.error(T("ai_fail", e=e))
    md_one = docgen.intake_markdown(srow, r, d.get("questions") or [], lang())
    c2.download_button(T("ik_doc"), deferred_hwpx(md_one), fname(f"Intake_{pick}"), key=f"ik_{rg}_dl",
                       mime=HWPX_MIME, icon=":material/download:", on_click="ignore")
    allr = intake_map(pid)
    md_all = f"# {docgen.esc(d.get('name'))} Intake Interview\n\n" + "\n".join(
        docgen.intake_markdown(s_, allr.get(s_["key"], {}), d.get("questions") or [], lang(), heading=2) for s_ in srows)
    c3.download_button(T("ik_doc_all"), deferred_hwpx(md_all), fname(f"Intake_{d.get('name')}"), key=f"ik_{rg}_all",
                       mime=HWPX_MIME, icon=":material/download:", on_click="ignore")

    if r.get("summary"):
        st.markdown(f"**{T('ik_summary')}**")
        text_box("ik_w", st, T("ik_summary"), "summary", area=True, height=200, label_visibility="collapsed",
                 help=T("ik_summary_help"))
    sug = r.get("suggest") or {}
    if sug:
        with st.expander(T("ik_suggest")):
            fields = {"tags": "Tags", "stage": "Stage", "one_liner": "One-liner"}
            if sug.get("stage"):
                sug = {**sug, "stage": company.normalize_stage(sug["stage"])}
            for k_, col in fields.items():
                if sug.get(k_):
                    st.checkbox(f"{col} → {sug[k_]}  ({T('ik_now', v=srow.get(k_) or '-')})", value=not srow.get(k_),
                                key=f"ik_{rg}_ap_{k_}")
            if st.button(T("ik_apply"), key=f"ik_{rg}_apply"):
                upd = {col: sug[k_] for k_, col in fields.items() if sug.get(k_) and ss().get(f"ik_{rg}_ap_{k_}")}
                if upd and API.get("dir_update"):
                    API["dir_update"]("startup", pick, upd)
                    st.success(T("ik_applied"))
    w.save(pick)


HWPX_MIME = "application/hwp+zip"


def deferred_hwpx(md, byline: str | None = None):
    """The .hwpx file, made only when someone clicks download (it takes a moment to build). md is the Markdown,
    or a function that writes it then (it runs on another thread: give it everything it needs)."""
    def make() -> bytes:
        return docgen.to_hwpx(md() if callable(md) else md, byline)[0]
    return make


def fname(name: str, ext: str = "hwpx") -> str:
    bad = '\\/:*?"<>|\n\r\t'
    clean = "".join("_" if ch in bad else ch for ch in str(name or "document")).strip(" ._") or "document"
    return f"{clean[:80]}.{ext}"


# ---------------------------------------------------------------- results and KPIs
def tab_kpi(pid: str, d: dict, g: int):
    match = matching_for(d)
    intakes = intake_map(pid)
    st.markdown(f"**{T('m_title')}**")
    if match["events"]:
        by = match["by"]
        with st.container(horizontal=True):
            st.metric(T("m_total"), match["total"], border=True)
            st.metric(T("m_done"), by.get("Done", 0), border=True)
            st.metric(T("m_noshow"), by.get("No-Show", 0), border=True)
            st.metric(T("m_up"), by.get("Scheduled", 0) + by.get("Ongoing", 0), border=True)
            st.metric(T("m_partners"), len(match["partners"]), border=True)
    else:
        st.caption(T("no_events") if not (API.get("event_choices") and API["event_choices"]()) else T("events_help"))

    st.markdown(f"**{T('kpi_title')}**")
    vals = kpi_values(d, match, intakes)
    if vals:
        st.dataframe(pd.DataFrame([{T("k_name"): v["name"], T("k_target"): v["target_s"], T("k_actual"): v["actual_s"],
                                    T("k_rate"): min(1.0, v["rate"]) if v["rate"] is not None else None} for v in vals]),
                     hide_index=True, width="stretch",
                     column_config={T("k_rate"): st.column_config.ProgressColumn(T("k_rate"), min_value=0.0, max_value=1.0, format="percent")})
    src_labels = {k: L2(v) for k, v in SOURCES.items()}
    inv = {v: k for k, v in src_labels.items()}
    with st.expander(T("kpi_edit"), icon=":material/tune:", expanded=not vals):
        st.caption(T("kpi_help"))
        table_box("pg_w", st, "kpis", kpi_rows(src_labels), ["id", "name", "target", "unit", "source", "manual"],
                  kpis_to_doc(g, inv), num_rows="dynamic", hide_index=True, width="stretch",
                  column_config={"id": None, "name": st.column_config.TextColumn(T("k_name"), width="medium"),
                                 "target": st.column_config.NumberColumn(T("k_target")),
                                 "unit": st.column_config.TextColumn(T("k_unit"), width="small"),
                                 "source": st.column_config.SelectboxColumn(T("k_source"), options=list(src_labels.values()), width="medium"),
                                 "manual": st.column_config.TextColumn(T("k_manual"))})

    st.markdown(f"**{T('out_title')}**")
    st.caption(T("out_help"))
    olab = {k: L2(v) for k, v in OUTCOMES.items()}
    oinv = {v: k for k, v in olab.items()}
    table_box("pg_w", st, "outcomes", outcome_rows(olab), ["id", "date", "startup", "partner", "type", "amount", "note"],
              outcomes_to_doc(g, oinv), num_rows="dynamic", hide_index=True, width="stretch",
              column_config={"id": None, "date": st.column_config.DateColumn(T("o_date"), format="YYYY-MM-DD"),
                             "startup": st.column_config.SelectboxColumn(T("o_startup"), options=d.get("startups") or []),
                             "partner": st.column_config.TextColumn(T("o_partner")),
                             "type": st.column_config.SelectboxColumn(T("o_type"), options=list(olab.values())),
                             "amount": st.column_config.TextColumn(T("o_amount")),
                             "note": st.column_config.TextColumn(T("o_note"), width="large")})


# ---------------------------------------------------------------- reports
def report_context(pid: str, d: dict, kind: str, asof: date) -> dict:
    match = matching_for(d)
    intakes = intake_map(pid)
    outs = [{**o, "startup_key": norm(o.get("startup")), "type_label": label_of(OUTCOMES, o.get("type", "other"))}
            for o in d.get("outcomes") or []]
    stages = [{**s_, "status_label": label_of(STATUS, s_.get("status", "todo"))} for s_ in d.get("stages") or []]
    return {"lang": lang(), "asof": asof.isoformat(), "kind": kind, "program": d, "startups": startup_rows(d),
            "stages": stages, "kpis": kpi_values(d, match, intakes), "matching": match, "outcomes": outs,
            "intake": intakes}


GOV_AI = {"g_overview": "overview", "g_progress": "plan", "g_results": "lessons", "g_startups": "startups",
          "g_budget": "budget", "g_issues": "lessons", "g_next": "next", "g_annex": "startups"}


def ai_data(key: str, c: dict) -> dict:
    """Only what one section needs goes to the AI."""
    if key in GOV_AI:
        base = ai_data(GOV_AI[key], c)
        if key == "g_budget":
            base["spent"] = c.get("spend") or {}
        if key == "g_results":
            base["matching"] = {k_: (sorted(v) if isinstance(v, set) else v) for k_, v in c["matching"].items()
                                if k_ != "startups"}
        return base
    p = c["program"]
    base = {"program": {k: p.get(k) for k in ("name", "client", "start", "end", "pm", "team", "summary")},
            "as_of": c["asof"]}
    m = c["matching"]
    msum = {"events": m["events"], "total": m["total"], "by_status": m["by"], "partners": sorted(m["partners"])[:40]}
    kpis = [{k: v.get(k) for k in ("name", "target_s", "actual_s", "rate_s")} for v in c["kpis"]]
    if key == "overview":
        base["startups"] = [{"name": s["name"], "tags": s["tags"], "stage": s.get("stage") or ""} for s in c["startups"]]
    elif key in ("progress", "schedule"):
        base["stages"] = [{k: s.get(k) for k in ("name", "start", "due", "status_label", "owner", "note")} for s in c["stages"]]
    elif key == "plan":
        base["stages"] = [{"name": s.get("name"), "start": s.get("start"), "due": s.get("due"), "note": s.get("note"),
                           "checklist": [x.get("text") for x in s.get("checklist") or []]} for s in c["stages"]]
    elif key == "team":
        base["stage_owners"] = [{"stage": s.get("name"), "owner": s.get("owner")} for s in c["stages"] if s.get("owner")]
    elif key == "budget":
        q = p.get("quote") or {}
        sub, vat, tot = docgen.quote_totals(q)
        base["quote"] = {"currency": q.get("currency") or "KRW", "items": q.get("items") or [], "subtotal": sub,
                         "vat": vat, "total": tot, "budget_note": p.get("budget")}
    elif key in ("background",):
        base["startups_count"] = len(c["startups"])
    elif key == "outcomes":
        base["indicator_targets"] = [{k: v.get(k) for k in ("name", "target_s")} for v in c["kpis"]]
    elif key in ("kpi", "lessons"):
        base["indicators"] = kpis
        base["matching"] = msum
        if key == "lessons":
            base["outcomes"] = [{k: o.get(k) for k in ("startup", "partner", "type_label", "date", "amount", "note")} for o in c["outcomes"]]
    elif key == "matching":
        base["matching"] = msum
        base["by_startup"] = [{"name": v["name"], "total": v["total"], "done": v["done"], "no_show": v["noshow"],
                               "partners": v["partners"][:10]} for v in m["startups"].values()]
        base["outcomes"] = [{k: o.get(k) for k in ("startup", "partner", "type_label")} for o in c["outcomes"]]
    elif key == "startups":
        base["startups"] = [{"name": s["name"], "tags": s["tags"], "stage": s.get("stage") or "",
                             "raised": s.get("raised") or "",
                             "intake_summary": (c["intake"].get(s["key"], {}).get("summary") or "")[:700],
                             "meetings": {k: m["startups"].get(s["key"], {}).get(k, 0) for k in ("total", "done", "noshow")},
                             "outcomes": [f"{o['type_label']} · {o.get('partner')}" for o in c["outcomes"] if o["startup_key"] == s["key"]]}
                            for s in c["startups"]]
    elif key == "next":
        base["remaining_stages"] = [{k: s.get(k) for k in ("name", "due", "status_label", "owner", "note")} for s in c["stages"] if s.get("status") != "done"]
        base["indicators"] = kpis
    return base


def default_kind(d: dict) -> str:
    """Which document a program most likely needs now."""
    stages = d.get("stages") or []
    if not stages or all(s_.get("status") == "todo" for s_ in stages):
        return "proposal"
    for s_ in stages:
        if s_.get("status") in ("doing", "done") and any(x in str(s_.get("name")) for x in ("최종", "Final", "final")):
            return "final"
    return "interim"


# ---------------------------------------------------------------- our company (supplier on quotes, letters)
ORG_FIELDS = ("name", "ceo", "biz_no", "address", "biz_type", "biz_item", "tel", "email", "contact")


def org_info() -> dict:
    """Our company's details, saved once for the whole team (kept for the run)."""
    cache = ss().setdefault("_pg_cache", {})
    if "org" not in cache:
        try:
            d, v, _ = Docs().get("settings", "org")
        except Exception:  # noqa: BLE001
            d, v = None, 0
        cache["org"] = (d or {}, v)
    return dict(cache["org"][0])


def cb_org_save():
    data = {f: str(ss().get(f"org_{f}") or "").strip() for f in ORG_FIELDS}
    docs = Docs()
    for _ in range(3):
        if docs.put("settings", "org", data, docs.version("settings", "org")) is not None:
            ss().pg_flash = ("success", T("org_saved"))
            break
        if docs.S:
            docs.S.forget()
    ss().get("_pg_cache", {}).pop("org", None)


def org_popover(where) -> None:
    o = org_info()
    with where.popover(T("org_btn"), icon=":material/domain:"):
        st.caption(T("org_cap"))
        for a, b in (("name", "ceo"), ("biz_no", "tel"), ("biz_type", "biz_item"), ("email", "contact")):
            c1, c2 = st.columns(2)
            for col, f in ((c1, a), (c2, b)):
                k = f"org_{f}"
                if k not in ss():
                    ss()[k] = o.get(f, "")
                col.text_input(T(k), key=k)
        if "org_address" not in ss():
            ss()["org_address"] = o.get("address", "")
        st.text_input(T("org_address"), key="org_address")
        st.button(T("org_save"), key="org_save_btn", type="primary", on_click=cb_org_save, width="stretch")


# ---------------------------------------------------------------- 공문: read the official letter
def cb_gm_read(pid: str, source: str):
    """A 공문 came in (a file, or pasted text): its text and the facts found in it, kept for this program."""
    import gongmun
    key = f"gm_up_{pid}" if source == "file" else f"gm_txt_{pid}"
    v = ss().get(key)
    if not v:
        return
    try:
        if source == "file":
            name, text = v.name, gongmun.read_text(v.name, v.getvalue())
        else:
            name, text = T("gm_paste"), str(v)
    except ValueError as e:
        msg = {"scanned": T("gm_scanned"), "type": T("gm_type")}.get(str(e), T("gm_fail", e=e))
        ss().pg_flash = ("warning", msg)
        return
    except Exception as e:  # noqa: BLE001
        ss().pg_flash = ("warning", T("gm_fail", e=e))
        return
    facts = gongmun.parse(text)
    if not gongmun.found_count(facts):
        ss().pg_flash = ("warning", T("gm_none"))
    ss()[f"gm_res_{pid}"] = {"name": name, "facts": facts}


def gm_quote_fill(q: dict, f: dict) -> None:
    """The quote takes what the letter says: whom it is for, the project and period, the reply date, the budget
    (to compare against) and its tasks as items (added; items already there stay)."""
    import gongmun
    if gongmun.recipient(f):
        q["to"] = gongmun.recipient(f)
    if f.get("project"):
        q["title"] = f"「{f['project']}」" if lang() == "ko" else f["project"]
    if f.get("period"):
        q["period"] = f["period"]
    if f.get("budget"):
        q["budget_ref"] = f["budget"]
        if f.get("vat") is not None:
            q["vat"] = True   # a budget is a total the client will pay: the quote shows VAT
    if f.get("due"):
        line = T("gm_due_note", d=docgen.kdate(f["due"]))
        notes = [x for x in str(q.get("notes") or "").splitlines() if x.strip() and not x.startswith(line.split(":")[0])]
        q["notes"] = "\n".join(notes + [line])
    have = {norm(it.get("item")) for it in q.get("items") or []}
    for t_ in f.get("tasks") or []:
        if norm(t_) not in have:
            q.setdefault("items", []).append({"id": new_id("i"), "cat": "", "item": t_, "spec": "", "price": 0, "qty": 1,
                                              "unit": "식" if lang() == "ko" else "lot", "note": ""})


def gm_program_fill(d: dict, f: dict) -> None:
    if f.get("sender"):
        d["client"] = f["sender"]
    if f.get("start"):
        d["start"] = f["start"].isoformat()
    if f.get("end"):
        d["end"] = f["end"].isoformat()
    if f.get("budget_text"):
        d["budget"] = f["budget_text"]
    if f.get("tasks") and not str(d.get("summary") or "").strip():
        d["summary"] = "\n".join(f["tasks"])


def cb_gm_apply(pid: str, what: str):
    w = ss().get("pg_w")
    res = ss().get(f"gm_res_{pid}")
    if not w or not res or w.data is None:
        return
    d, f = w.data, res["facts"]
    if what == "quote":
        gm_quote_fill(d.setdefault("quote", {"currency": "KRW", "vat": True, "items": []}), f)
        res["applied"] = True
        ss().pg_flash = ("success", T("gm_applied"))
    else:
        gm_program_fill(d, f)
        ss().pg_flash = ("success", T("gm_prog_applied"))
    w.rebase()


GM_CSS = """<style>
.gm-kv{display:grid;grid-template-columns:max-content 1fr;gap:6px 18px;margin:4px 0 10px 0;font-size:.92rem}
.gm-kv .k{color:#8B95A1;white-space:nowrap}.gm-kv .v{color:#191F28;word-break:keep-all}
.gm-tasks{margin:0 0 6px 0;padding-left:1.1rem;font-size:.92rem;color:#333D4B}.gm-tasks li{margin:2px 0}
</style>"""


def gm_facts_view(f: dict) -> None:
    """What the letter says, as one compact list of labels and values."""
    import html as _h
    rows = []

    def add(k, v):
        if v not in (None, "", []):
            rows.append(f'<div class="k">{T("gm_f_" + k)}</div><div class="v">{_h.escape(str(v))}</div>')
    add("from", f.get("sender"))
    add("head", f.get("head") if f.get("head") != f.get("sender") else "")
    add("subject", f.get("subject"))
    add("project", f.get("project"))
    add("period", f.get("period"))
    if f.get("budget"):
        vat = {True: T("gm_vat_in"), False: T("gm_vat_out")}.get(f.get("vat"), "")
        add("budget", f"{docgen.money(f['budget'])}원" + (f" ({vat})" if vat else ""))
    add("due", docgen.kdate(f.get("due")) if f.get("due") else "")
    add("startups", f"{f['startups']}" if f.get("startups") else "")
    add("contact", " · ".join(x for x in (f.get("contact"), f.get("phone"), f.get("email")) if x))
    tasks = "".join(f"<li>{_h.escape(t_)}</li>" for t_ in f.get("tasks") or [])
    st.html(GM_CSS)
    st.markdown(f'<div class="gm-kv">{"".join(rows)}'
                + (f'<div class="k">{T("gm_f_tasks")}</div><div class="v"><ul class="gm-tasks">{tasks}</ul></div>'
                   if tasks else "") + "</div>", unsafe_allow_html=True)


def gm_box(pid: str) -> None:
    import gongmun
    with st.container(border=True):
        st.markdown(f"**{T('gm_title')}**")
        st.caption(T("gm_cap"))
        st.file_uploader(T("gm_upload"), type=list(gongmun.SUFFIXES), key=f"gm_up_{pid}", on_change=cb_gm_read,
                         args=(pid, "file"), label_visibility="collapsed")
        with st.expander(T("gm_paste"), icon=":material/content_paste:"):
            st.text_area(T("gm_paste"), key=f"gm_txt_{pid}", height=160, placeholder=T("gm_paste_ph"),
                         label_visibility="collapsed")
            st.button(T("gm_read"), key=f"gm_read_{pid}", on_click=cb_gm_read, args=(pid, "text"))
        res = ss().get(f"gm_res_{pid}")
        if res and gongmun.found_count(res["facts"]):
            if res.get("applied"):   # done: the details fold away, one line says where they came from
                with st.expander(T("gm_found", f=res["name"]), icon=":material/task_alt:"):
                    gm_facts_view(res["facts"])
                    st.button(T("gm_apply_prog"), key=f"gm_applyp_{pid}", icon=":material/view_timeline:",
                              on_click=cb_gm_apply, args=(pid, "program"))
                return
            st.caption(T("gm_found", f=res["name"]))
            gm_facts_view(res["facts"])
            bar = st.container(horizontal=True)
            bar.button(T("gm_apply"), key=f"gm_apply_{pid}", type="primary", icon=":material/edit_document:",
                       on_click=cb_gm_apply, args=(pid, "quote"))
            bar.button(T("gm_apply_prog"), key=f"gm_applyp_{pid}", icon=":material/view_timeline:",
                       on_click=cb_gm_apply, args=(pid, "program"))


# ---------------------------------------------------------------- 견적서 (quote)
def quote_fields(q: dict) -> None:
    """The quote's own details: whom it is for, its number and date, the project, period and conditions."""
    def box(where, label, f, **kw):
        k = wkey("pg_w", "q_" + f)
        q[f] = where.text_input(label, value=str(q.get(f) or ""), key=k, **kw)
    c1, c2, c3, c4 = st.columns([3, 1.4, 1.4, 1])
    box(c1, T("qt_to"), "to", placeholder=T("qt_to_ph"))
    if not q.get("no"):
        q["no"] = f"PNP-{date.today():%Y%m%d}-01"
    box(c2, T("qt_no"), "no")
    v = c3.date_input(T("qt_date"), value=pdate(q.get("date")) or date.today(), key=wkey("pg_w", "q_date"))
    q["date"] = v.isoformat() if isinstance(v, date) else date.today().isoformat()
    q["valid_days"] = int(c4.number_input(T("qt_valid"), min_value=1, max_value=365, step=1,
                                          value=int(q.get("valid_days") or 30), key=wkey("pg_w", "q_valid")))
    c1, c2, c3 = st.columns([3, 2, 2])
    box(c1, T("qt_titlef"), "title")
    box(c2, T("qt_period"), "period")
    box(c3, T("qt_terms"), "terms", placeholder=T("qt_terms_ph"))
    q["notes"] = st.text_area(T("qt_notes"), value=str(q.get("notes") or ""), key=wkey("pg_w", "q_notes"), height=80,
                              placeholder=T("qt_notes_ph"))


def quote_items(d: dict, g: int) -> None:
    q = d.setdefault("quote", {"currency": "KRW", "vat": True, "items": []})
    c1, c2, _ = st.columns([1, 1.2, 3], vertical_alignment="bottom")
    curs = list(docgen.CURRENCY)
    k = wkey("pg_w", "qcur")
    drop_if_invalid(k, lambda v: v in curs)
    q["currency"] = c1.selectbox(T("qt_currency"), curs, index=curs.index(q.get("currency")) if q.get("currency") in curs else 0,
                                 key=k)
    q["vat"] = c2.toggle(T("qt_vat"), value=bool(q.get("vat", True)), key=wkey("pg_w", "qvat"))
    table_box("pg_w", st, "quote", lambda data: (data.get("quote") or {}).get("items") or [],
              ["id", "cat", "item", "spec", "qty", "unit", "price", "note"], quote_to_doc(g),
              num_rows="dynamic", hide_index=True, width="stretch",
              column_config={"id": None, "cat": st.column_config.TextColumn(T("qt_cat"), width="small"),
                             "item": st.column_config.TextColumn(T("qt_item"), width="large"),
                             "spec": st.column_config.TextColumn(T("qt_spec"), width="small"),
                             "qty": st.column_config.NumberColumn(T("qt_qty"), width="small"),
                             "unit": st.column_config.TextColumn(T("qt_unit"), width="small"),
                             "price": st.column_config.NumberColumn(T("qt_price"), format="localized"),
                             "note": st.column_config.TextColumn(T("qt_note"), width="medium")})
    sub, vat, tot = docgen.quote_totals(q)
    cur = q["currency"]
    unit = docgen.CURRENCY.get(cur, ("", ""))[0 if lang() == "ko" else 1]
    with st.container(horizontal=True):
        st.metric(T("qt_sub"), f"{docgen.money(sub, cur)} {unit}", border=True)
        st.metric(T("qt_vatv"), f"{docgen.money(vat, cur)} {unit}", border=True)
        st.metric(T("qt_total"), f"{docgen.money(tot, cur)} {unit}", border=True)
        ref = q.get("budget_ref")
        if ref and cur == "KRW":
            left = float(ref) - tot
            st.metric(T("qt_left") if left >= 0 else T("qt_over"), f"{docgen.money(abs(left))} {unit}", border=True,
                      help=f"{T('qt_budget_ref')} {docgen.money(ref)} {unit}")
    row = st.container(horizontal=True, vertical_alignment="center")
    if cur == "KRW" and tot:
        row.caption(f"{T('qt_words')} · 일금 {docgen.kor_amount(tot)}원정 (₩{docgen.money(tot)})")
    if q.get("budget_ref") and cur == "KRW" and any(not num(it.get("price")) for it in q.get("items") or []):
        row.button(T("qt_split"), key=f"qt_split_{g}", type="tertiary", icon=":material/call_split:",
                   on_click=cb_q_split, help=T("qt_split_help"))


def cb_q_split():
    """Empty unit prices take an even share of what the 공문's budget leaves (a first draft to adjust)."""
    w = ss().get("pg_w")
    if not w or w.data is None:
        return
    q = w.data.get("quote") or {}
    ref = float(q.get("budget_ref") or 0)
    supply = float(round(ref / 1.1)) if q.get("vat", True) else ref
    items = q.get("items") or []
    empty = [it for it in items if not num(it.get("price"))]
    if not empty or supply <= 0:
        return
    used = sum(float(num(it.get("price")) or 0) * float(num(it.get("qty")) or 0) for it in items if num(it.get("price")))
    left = max(0.0, supply - used)
    share = left / len(empty)
    for i, it in enumerate(empty):
        qty = float(num(it.get("qty")) or 1) or 1
        if not num(it.get("qty")):
            it["qty"] = 1
        if i < len(empty) - 1:
            it["price"] = int(share / qty // 10000 * 10000)
        else:   # the last one takes what is left, to the 10 won
            rest = left - sum(float(x["price"]) * float(num(x.get("qty")) or 1) for x in empty[:-1])
            it["price"] = int(max(0.0, rest) / qty // 10 * 10)
    ss().pg_flash = ("success", T("qt_split_done"))
    w.rebase()


def quote_view(pid: str, d: dict, g: int) -> None:
    gm_box(pid)
    q = d.setdefault("quote", {"currency": "KRW", "vat": True, "items": []})
    st.markdown(f"**{T('qt_doc')}**")
    quote_fields(q)
    st.markdown(f"**{T('qt_items')}**")
    st.caption(T("qt_help"))
    quote_items(d, g)
    org = org_info()
    foot = st.container(horizontal=True, vertical_alignment="center")
    q_now = copy.deepcopy(q)
    lg = lang()

    def make() -> bytes:
        return docgen.quote_hwpx(q_now, org, lg)[0]
    name = str(q.get("title") or d.get("name") or "").strip("「」 ")
    foot.download_button(T("qt_dl"), make, fname(f"견적서_{name}" if lg == "ko" else f"Quote_{name}"),
                         mime=HWPX_MIME, key=f"qt_dl_{pid}_{g}", type="primary", icon=":material/download:",
                         on_click="ignore")
    org_popover(foot)
    if not org.get("name"):
        foot.caption(T("org_missing"))


def refresh_auto(r: dict, titles: list, c: dict) -> bool:
    """Rebuild every section that still holds exactly what was last built from the data (nobody edited it)."""
    secs, auto = r.setdefault("sections", {}), r.setdefault("auto", {})
    changed = False
    for k, _ in titles:
        new = docgen.build_section(k, c)
        if k not in secs or (k in auto and secs[k] == auto[k] and new != auto[k]):
            secs[k] = auto[k] = new
            changed = True
    return changed


def gov_front_defaults(d: dict) -> dict:
    """The cover and letter, first filled from the program, the quote and our company's details."""
    o = org_info()
    q = d.get("quote") or {}
    ko = lang() == "ko"
    to = q.get("to") or (f"{d['client']}장" if ko and d.get("client") and str(d["client"]).endswith("원") else d.get("client") or "")
    return {"title": f"「{d.get('name') or ''}」" if ko else str(d.get("name") or ""), "project": d.get("name") or "",
            "to": to, "org": o.get("name") or "", "ceo": o.get("ceo") or "",
            "date": d.get("end") or date.today().isoformat()}


def gov_front_box(r: dict, d: dict) -> dict:
    """Cover and letter of submission (결과보고서 only): their few boxes, kept with the report."""
    fr = r.setdefault("front", {})
    base = gov_front_defaults(d)
    for k_, v in base.items():
        if not str(fr.get(k_) or "").strip():
            fr[k_] = v
    g = ss()["rp_w"].gen
    with st.expander(T("gv_front"), icon=":material/description:"):
        st.caption(T("gv_front_cap"))
        c1, c2 = st.columns([3, 2])
        fr["title"] = c1.text_input(T("gv_title"), value=fr.get("title", ""), key=f"gv_{g}_title")
        fr["to"] = c2.text_input(T("gv_to"), value=fr.get("to", ""), key=f"gv_{g}_to", placeholder=T("gv_to_ph"))
        c1, c2, c3 = st.columns([2, 2, 1.3])
        fr["org"] = c1.text_input(T("gv_org"), value=fr.get("org", ""), key=f"gv_{g}_org")
        fr["ceo"] = c2.text_input(T("gv_ceo"), value=fr.get("ceo", ""), key=f"gv_{g}_ceo")
        v = c3.date_input(T("gv_date"), value=pdate(fr.get("date")) or date.today(), key=f"gv_{g}_date")
        fr["date"] = v.isoformat() if isinstance(v, date) else fr.get("date")
    return {**fr, "doc_name": T("rp_doc_final"), "toc": True, "letter": True}


def spend_rows(d: dict):
    def rows_of(data: dict) -> list[dict]:
        spend = data.get("spend") or {}
        return [{"id": it.get("id"), "item": it.get("item") or it.get("cat") or "", "budget": it["amount"],
                 "spent": spend.get(it.get("id"))} for it in docgen.quote_lines(d.get("quote") or {})]
    return rows_of


def spend_to_doc(data: dict, recs: list[dict]) -> None:
    data["spend"] = {r_["id"]: num(r_.get("spent")) for r_ in recs if r_.get("id") and num(r_.get("spent")) is not None}


def spend_box(d: dict) -> None:
    if not docgen.quote_lines(d.get("quote") or {}):
        return
    st.markdown(f"**{T('gv_spend')}**")
    st.caption(T("gv_spend_cap"))
    table_box("rp_w", st, "spend", spend_rows(d), ["id", "item", "budget", "spent"], spend_to_doc,
              num_rows="fixed", hide_index=True, width="stretch",
              column_config={"id": None, "item": st.column_config.TextColumn(T("qt_item"), disabled=True, width="large"),
                             "budget": st.column_config.NumberColumn(T("gv_budget"), disabled=True, format="localized"),
                             "spent": st.column_config.NumberColumn(T("gv_spent"), format="localized", min_value=0)})


def tab_report(pid: str, d: dict, g: int):
    kinds = {"proposal": T("rp_proposal"), "quote": T("rp_quote"), "interim": T("rp_interim"), "final": T("rp_final")}
    kk, mem = f"rp_kind_{pid}", ss().setdefault("rp_kind_mem", {})
    drop_if_invalid(kk, lambda v: v in kinds)
    kind = st.segmented_control(T("rp_kind"), list(kinds), format_func=kinds.get, key=kk, required=True,
                                default=mem[pid] if mem.get(pid) in kinds else default_kind(d),
                                label_visibility="collapsed") or "interim"
    mem[pid] = kind
    if kind == "quote":
        quote_view(pid, d, g)
        return
    gov = kind == "final"
    titles = docgen.section_titles(kind, lang())
    default = {"kind": kind, "title": f"{d.get('name')} {T('rp_doc_' + kind)}", "asof": date.today().isoformat(),
               "byline": f"{docgen.kdate(date.today())}  {d.get('pm') or 'Plug and Play'}", "sections": {}, "auto": {}}
    w = wc("rp_w", "report", f"{pid}:{kind}", pid, default)
    r = w.data
    if kind == "proposal":
        st.caption(T("rp_quote_hint"))

    def context(asof_: date) -> dict:
        c_ = report_context(pid, d, kind, asof_)
        if gov:
            c_["front"] = {**gov_front_defaults(d), **{k_: v for k_, v in (r.get("front") or {}).items() if v}}
            c_["spend"] = r.get("spend") or {}
        return c_
    # Sections nobody has edited follow the program data. That is not a change worth saving: anyone who opens
    # the report gets them rebuilt the same way, so the document is only written once someone edits it.
    in_sync = h(r) == w.saved
    if refresh_auto(r, titles, context(pdate(r.get("asof")) or date.today())):
        w.rebase()
        if in_sync:
            w.saved = h(r)
    rg = w.gen
    if gov:
        front = gov_front_box(r, d)
        a1, a2 = st.columns([4, 1])
        text_box("rp_w", a1, T("rp_title"), "title")
        asof = pdate(date_box("rp_w", a2, T("rp_asof"), "asof", r)) or date.today()
    else:
        front = None
        a1, a2, a3 = st.columns([3, 1, 2])
        text_box("rp_w", a1, T("rp_title"), "title")
        asof = pdate(date_box("rp_w", a2, T("rp_asof"), "asof", r)) or date.today()
        text_box("rp_w", a3, T("rp_byline"), "byline")
    c = context(asof)

    def draft(k: str, name: str) -> str:
        return ai.draft_section(kinds[kind], name, docgen.AI_HINTS[k][0 if lang() == "ko" else 1], ai_data(k, c),
                                r["sections"].get(k, ""), lang())

    bar = st.container(horizontal=True, vertical_alignment="center")
    if bar.button(T("rp_fill_all"), key=f"rp_{rg}_fillall", icon=":material/refresh:"):
        r["sections"] = {k: docgen.build_section(k, c) for k, _ in titles}
        r["auto"] = dict(r["sections"])
        w.rebase()
        st.rerun()
    if ai.available():
        if bar.button(T("rp_ai_all"), key=f"rp_{rg}_aiall", type="primary", icon=":material/auto_awesome:"):
            try:
                with st.spinner(T("rp_ai_wait")):
                    for k, name in titles:
                        r["sections"][k] = draft(k, name)
                        r.setdefault("auto", {}).pop(k, None)
                w.rebase()
                ss()["pg_flash"] = ("info", T("rp_ai_done"))
                st.rerun()
            except Exception as e:  # noqa: BLE001
                st.error(T("ai_fail", e=e))
    st.caption(T("rp_help"))
    for k, name in titles:
        with st.expander(name, expanded=False):
            if k == "g_budget":
                spend_box(d)
            row = st.container(horizontal=True)
            if row.button(T("rp_fill"), key=f"rp_{rg}_fill_{k}", type="tertiary", icon=":material/refresh:"):
                r["sections"][k] = docgen.build_section(k, c)
                r.setdefault("auto", {})[k] = r["sections"][k]
                w.rebase()
                st.rerun()
            if ai.available() and row.button(T("rp_ai"), key=f"rp_{rg}_ai_{k}", type="tertiary",
                                             icon=":material/auto_awesome:"):
                try:
                    with st.spinner(T("rp_ai_wait")):
                        r["sections"][k] = draft(k, name)
                        r.setdefault("auto", {}).pop(k, None)
                    w.rebase()
                    st.rerun()
                except Exception as e:  # noqa: BLE001
                    st.error(T("ai_fail", e=e))
            e1, e2 = st.columns(2, gap="medium")
            text_box("rp_w", e1, name, k, area=True, height=340, label_visibility="collapsed")
            with e2.container(border=True, height=340):   # how it reads, next to the text being edited
                st.markdown(r["sections"].get(k) or "")
    if gov:
        md = docgen.gov_markdown(kind, r["sections"], lang())
        fr_now, lg = dict(front), lang()

        def build() -> tuple[bytes, list[str]]:
            return docgen.gov_hwpx(md, fr_now, lg)

        def make() -> bytes:
            return build()[0]
    else:
        md = docgen.report_markdown(r.get("title") or "", kind, r["sections"], lang())
        byline = r.get("byline")

        def build() -> tuple[bytes, list[str]]:
            return docgen.to_hwpx(md, byline)
        make = deferred_hwpx(md, byline)
    foot = st.container(horizontal=True, vertical_alignment="center")
    foot.download_button(T("rp_download"), make, fname(r.get("title") or kinds[kind]),
                         mime=HWPX_MIME, key=f"rp_{rg}_dl", type="primary", icon=":material/download:", on_click="ignore")
    if foot.button(T("rp_preview_btn"), key=f"rp_{rg}_pv", icon=":material/visibility:"):
        try:
            data, issues = build()
            ss()["rp_pv"] = (w.id, h(r), docgen.preview_html(data), issues)
        except Exception as e:  # noqa: BLE001
            st.error(T("rp_issues", e=e))
    if gov:
        org_popover(foot)
    foot.caption(T("rp_hwp_note"))
    pv = ss().get("rp_pv")
    if pv and pv[0] == w.id:
        if pv[3]:
            st.warning(T("rp_issues", e="; ".join(pv[3])))
        if pv[1] != h(r):
            st.caption(T("rp_pv_old"))
        with st.expander(T("rp_preview"), expanded=True):
            components.html(pv[2], height=900, scrolling=True)
    w.save(r.get("title", ""))
