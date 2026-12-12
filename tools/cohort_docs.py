#!/usr/bin/env python3
"""Make Cohort's documents outside the app: a 견적서 from an official letter (공문), and a program's reports
(결과보고서 in the government layout, 중간 보고서, 제안서) from its data.

It uses the app's own code (gongmun.py to read letters, programs.py to gather a program's figures, docgen.py
to write the 한글 files), so a document made here matches one made in the app.

    python tools/cohort_docs.py facts 공문.pdf
    python tools/cohort_docs.py quote 공문.pdf --out 견적서.hwpx [--items items.json] [--set to=…] [--org org.json]
    python tools/cohort_docs.py report --bundle bundle.json --dump sections.json
    python tools/cohort_docs.py report --bundle bundle.json --sections sections.json --out 결과보고서.hwpx
    python tools/cohort_docs.py render 결과보고서.hwpx --out-dir pages

bundle.json is one export of the program from the database (see BUNDLE_SQL below): the program document, its
intake records, its saved final report (cover, letter and spent amounts), the directory rows of its startups,
its business matching events and their statuses, and our company's details.

render needs LibreOffice with the H2Orestart extension (apt-get install -y libreoffice-h2orestart). Its pages
are an approximation of what 한글 draws (fonts are substituted, and it prints stray marks before numbered
headings that 한글 does not draw).
"""
from __future__ import annotations

import argparse
import json
import logging
import os
import re
import subprocess
import sys
import warnings
from datetime import date
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
warnings.filterwarnings("ignore")
logging.disable(logging.WARNING)            # Streamlit warns about running without `streamlit run`

import streamlit as st  # noqa: E402

BUNDLE_SQL = r"""
-- One program as a single JSON value. Replace :pid with the program id (bm_docs kind 'program').
select jsonb_build_object(
  'pid', p.id,
  'program', p.data::jsonb,
  'intake', (select coalesce(jsonb_agg(i.data::jsonb), '[]'::jsonb) from bm_docs i
             where i.kind = 'intake' and i.parent = p.id and not i.archived),
  'report', (select r.data::jsonb from bm_docs r where r.kind = 'report' and r.id = p.id || ':final' and not r.archived),
  'org', (select o.data::jsonb from bm_docs o where o.kind = 'settings' and o.id = 'org' and not o.archived),
  'startups', (select coalesce(jsonb_agg(jsonb_build_object(
                 'Company (EN)', x->>'Company (EN)', 'Company (KR)', x->>'Company (KR)', 'CEO', x->>'CEO',
                 'Tags', x->>'Tags', 'Stage', x->>'Stage', 'Location', x->>'Location', 'Raised', x->>'Raised',
                 'Website', x->>'Website', 'One-liner', x->>'One-liner', 'One-liner (KR)', x->>'One-liner (KR)')), '[]'::jsonb)
               from bm_directory d, jsonb_array_elements((d.data::jsonb)->'rows') x where d.kind = 'startup'),
  'events', (select coalesce(jsonb_agg(jsonb_build_object('id', e.id, 'name', e.name,
                 'meetings', (e.data::jsonb)->'result'->'meetings', 'days', (e.data::jsonb)->'days')), '[]'::jsonb)
             from bm_events e where e.id in (select jsonb_array_elements_text(coalesce((p.data::jsonb)->'events', '[]'::jsonb)))),
  'statuses', (select coalesce(jsonb_object_agg(it.item_id, it.value), '{}'::jsonb) from bm_event_items it
               where it.kind = 'status' and it.value <> ''
                 and it.event_id in (select jsonb_array_elements_text(coalesce((p.data::jsonb)->'events', '[]'::jsonb))))
) as bundle
from bm_docs p where p.kind = 'program' and p.id = ':pid';
"""


def norm(t) -> str:
    return re.sub(r"\s+", " ", str(t or "").strip().lower())


def setup(lang: str):
    """The app's modules, run without Streamlit's server: the language is set and the helpers the app normally
    passes in are filled with plain ones."""
    st.session_state["lang"] = lang
    import programs
    programs.API.update(norm=norm, me=lambda: "Claude", store=lambda: None,
                        dir_name=lambda kind, r: (r.get("Company (EN)") or r.get("Company (KR)") or "?")
                        if kind == "startup" else (r.get("Organisation") or "?"))
    return programs


# ---------------------------------------------------------------------------------------------- facts / quote
def cmd_facts(a) -> None:
    import gongmun
    text = gongmun.read_text(a.file, Path(a.file).read_bytes())
    f = gongmun.parse(text)
    print(json.dumps({**f, "recipient": gongmun.recipient(f)}, ensure_ascii=False, indent=1, default=str))
    if a.text:
        print("\n----- text -----\n" + text)


def cmd_quote(a) -> None:
    import docgen
    import gongmun
    programs = setup(a.lang)
    q = {"currency": "KRW", "vat": True, "items": [], "date": date.today().isoformat(),
         "no": f"PNP-{date.today():%Y%m%d}-01", "valid_days": 30}
    if a.file:
        f = gongmun.parse(gongmun.read_text(a.file, Path(a.file).read_bytes()))
        programs.gm_quote_fill(q, f)
        print(json.dumps({k: v for k, v in f.items() if v}, ensure_ascii=False, default=str), file=sys.stderr)
    if a.items:   # the items as decided (they replace the ones read from the letter)
        items = json.loads(Path(a.items).read_text(encoding="utf-8"))
        q["items"] = [{"id": f"i{i}", "cat": it.get("cat", ""), "item": it.get("item", ""), "spec": it.get("spec", ""),
                       "qty": it.get("qty", 1), "unit": it.get("unit", "식"), "price": it.get("price", 0),
                       "note": it.get("note", "")} for i, it in enumerate(items)]
    for kv in a.set or []:
        k, _, v = kv.partition("=")
        q[k] = (v.lower() in ("1", "true", "yes", "y")) if k == "vat" else (int(v) if k == "valid_days" else v)
    org = json.loads(Path(a.org).read_text(encoding="utf-8")) if a.org else {}
    data, issues = docgen.quote_hwpx(q, org, a.lang)
    out = Path(a.out or f"견적서_{str(q.get('title') or 'quote').strip('「」 ')}.hwpx")
    out.write_bytes(data)
    sub, vat, tot = docgen.quote_totals(q)
    print(json.dumps({"out": str(out), "issues": issues, "items": len(q["items"]), "subtotal": sub, "vat": vat,
                      "total": tot, "in_words": f"일금 {docgen.kor_amount(tot)}원정", "quote": q},
                     ensure_ascii=False, indent=1, default=str))


# ---------------------------------------------------------------------------------------------- report
def matching_stats(events: list, statuses: dict, assume_done: bool) -> dict:
    """Meetings of the program's events by status, overall and per startup (as the app counts them, using the
    statuses saved during the event; with assume_done, a meeting with no status counts as done)."""
    out = {"events": [], "total": 0, "by": {}, "partners": set(), "startups": {}}
    for ev in events or []:
        meetings = ev.get("meetings") or []
        if not meetings:
            continue
        out["events"].append(ev.get("name") or ev.get("id"))
        for m in meetings:
            if not isinstance(m, dict) or not m.get("startup") or not m.get("host"):
                continue
            stt = statuses.get(f"{m['startup']}|{m['host']}") or ("Done" if assume_done else "Scheduled")
            out["total"] += 1
            out["by"][stt] = out["by"].get(stt, 0) + 1
            out["partners"].add(m["host"])
            e = out["startups"].setdefault(norm(m["startup"]), {"name": m["startup"], "total": 0, "done": 0,
                                                                "noshow": 0, "by": {}, "partners": []})
            e["total"] += 1
            e["by"][stt] = e["by"].get(stt, 0) + 1
            e["done"] += stt == "Done"
            e["noshow"] += stt == "No-Show"
            if stt == "Done":
                e["partners"].append(m["host"])
    return out


def cmd_report(a) -> None:
    import docgen
    programs = setup(a.lang)
    b = json.loads(Path(a.bundle).read_text(encoding="utf-8"))
    if isinstance(b, list):   # the SQL tool's [{"bundle": {...}}]
        b = b[0]
    b = b.get("bundle", b)
    d, pid = b["program"], b.get("pid") or "program"
    rows = b.get("startups") or []
    stats = matching_stats(b.get("events") or [], b.get("statuses") or {}, a.assume_done)
    programs.API["dir_rows"] = lambda kind: rows if kind == "startup" else []
    programs.API["matching_stats"] = lambda ids: stats if stats["events"] else None
    st.session_state["_pg_cache"] = {("ik", pid): {norm(x.get("startup")): x for x in b.get("intake") or []}}
    asof = date.fromisoformat(a.asof) if a.asof else date.today()
    kind = a.kind
    c = programs.report_context(pid, d, kind, asof)
    saved = b.get("report") or {}
    if kind == "final":
        front = {**programs.gov_front_defaults(d), **{k: v for k, v in (saved.get("front") or {}).items() if v}}
        org = b.get("org") or {}
        front["org"] = front.get("org") or org.get("name") or ""
        front["ceo"] = front.get("ceo") or org.get("ceo") or ""
        if a.front:
            front.update(json.loads(Path(a.front).read_text(encoding="utf-8")))
        c["front"] = front
        c["spend"] = saved.get("spend") or {}
        if a.spend:
            c["spend"] = json.loads(Path(a.spend).read_text(encoding="utf-8"))
    titles = docgen.section_titles(kind, a.lang)
    sections = {k: docgen.build_section(k, c) for k, _ in titles}
    if a.sections:   # written text replaces what the data alone gives
        sections.update({k: v for k, v in json.loads(Path(a.sections).read_text(encoding="utf-8")).items()
                         if isinstance(v, str)})
    if a.dump:
        Path(a.dump).write_text(json.dumps(sections, ensure_ascii=False, indent=1), encoding="utf-8")
        print(json.dumps({"dumped": a.dump, "sections": [k for k, _ in titles],
                          "front": c.get("front"), "kpis": [{k: v.get(k) for k in ("name", "target_s", "actual_s", "rate_s")}
                                                             for v in c["kpis"]],
                          "matching": {**stats, "partners": sorted(stats["partners"]), "startups": len(stats["startups"])},
                          "startups": len(c["startups"]), "outcomes": len(c["outcomes"])},
                         ensure_ascii=False, indent=1, default=str))
        if not a.out:
            return
    if kind == "final":
        md = docgen.gov_markdown(kind, sections, a.lang)
        data, issues = docgen.gov_hwpx(md, {**c["front"], "doc_name": "결과보고서" if a.lang == "ko" else "Final report",
                                            "toc": True, "letter": True}, a.lang)
    else:
        title = a.title or f"{d.get('name')} {programs.T('rp_doc_' + kind)}"
        md = docgen.report_markdown(title, kind, sections, a.lang)
        data, issues = docgen.to_hwpx(md, a.byline or f"{docgen.kdate(asof)}  {d.get('pm') or 'Plug and Play'}")
    if a.md_out:
        Path(a.md_out).write_text(md, encoding="utf-8")
    out = Path(a.out or f"{d.get('name') or 'program'} {'결과보고서' if kind == 'final' else kind}.hwpx")
    out.write_bytes(data)
    print(json.dumps({"out": str(out), "issues": issues, "bytes": len(data)}, ensure_ascii=False))


# ---------------------------------------------------------------------------------------------- render
def cmd_render(a) -> None:
    """Pages as pictures, to look at the layout (LibreOffice + H2Orestart; an approximation of 한글)."""
    src = Path(a.file).resolve()
    out = Path(a.out_dir).resolve()
    out.mkdir(parents=True, exist_ok=True)
    env = {**os.environ, "SAL_DISABLESKIA": "1"}
    subprocess.run(["soffice", "--headless", "--norestore", "--convert-to", "pdf", "--outdir", str(out), str(src)],
                   env=env, check=False, timeout=240, capture_output=True)
    pdf = out / (src.stem + ".pdf")
    if not pdf.exists():
        sys.exit("render: LibreOffice made no PDF (is libreoffice-h2orestart installed?)")
    subprocess.run(["pdftoppm", "-r", str(a.dpi), "-png", str(pdf), str(out / src.stem)], check=True)
    pages = sorted(out.glob(src.stem + "-*.png"))
    sheet = None
    try:
        from PIL import Image
        ims = [Image.open(p) for p in pages[:12]]
        if ims:
            w, h = ims[0].size
            cols = min(4, len(ims))
            rows_n = (len(ims) + cols - 1) // cols
            canvas = Image.new("RGB", (cols * (w + 8), rows_n * (h + 8)), "#777777")
            for i, im in enumerate(ims):
                canvas.paste(im, ((i % cols) * (w + 8), (i // cols) * (h + 8)))
            sheet = out / f"{src.stem}_sheet.png"
            canvas.save(sheet)
    except Exception:  # noqa: BLE001
        pass
    print(json.dumps({"pdf": str(pdf), "pages": [str(p) for p in pages], "sheet": str(sheet) if sheet else None},
                     ensure_ascii=False, indent=1))


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("facts", help="what a 공문 says, as JSON")
    p.add_argument("file")
    p.add_argument("--text", action="store_true", help="print the letter's text too")
    p.set_defaults(fn=cmd_facts)
    p = sub.add_parser("quote", help="a 견적서 (.hwpx), from a 공문 and/or items")
    p.add_argument("file", nargs="?", help="the 공문 (PDF, hwp, hwpx, docx, txt)")
    p.add_argument("--items", help="JSON list of {item, spec, qty, unit, price, note, cat}")
    p.add_argument("--set", action="append", help="key=value for to, title, period, terms, notes, no, date, valid_days, vat")
    p.add_argument("--org", help="JSON of our company: name, ceo, biz_no, address, biz_type, biz_item, tel, email, contact")
    p.add_argument("--lang", default="ko")
    p.add_argument("--out")
    p.set_defaults(fn=cmd_quote)
    p = sub.add_parser("report", help="a program's report (.hwpx) from a database bundle")
    p.add_argument("--bundle", required=True)
    p.add_argument("--kind", default="final", choices=["final", "interim", "proposal"])
    p.add_argument("--sections", help="JSON {section key: Markdown} that replaces sections")
    p.add_argument("--front", help="JSON for the cover and letter: title, to, project, date, org, ceo")
    p.add_argument("--spend", help="JSON {quote item id: amount spent}")
    p.add_argument("--asof", help="YYYY-MM-DD (default today)")
    p.add_argument("--assume-done", action="store_true", help="meetings with no status count as done")
    p.add_argument("--title")
    p.add_argument("--byline")
    p.add_argument("--dump", help="write the sections as JSON (to edit, then pass back with --sections)")
    p.add_argument("--md-out")
    p.add_argument("--lang", default="ko")
    p.add_argument("--out")
    p.set_defaults(fn=cmd_report)
    p = sub.add_parser("render", help="pages of a .hwpx as PNG pictures")
    p.add_argument("file")
    p.add_argument("--out-dir", default="pages")
    p.add_argument("--dpi", type=int, default=50)
    p.set_defaults(fn=cmd_render)
    p = sub.add_parser("sql", help="print the SQL that exports one program as a bundle")
    p.set_defaults(fn=lambda a: print(BUNDLE_SQL))
    a = ap.parse_args()
    a.fn(a)


if __name__ == "__main__":
    main()
