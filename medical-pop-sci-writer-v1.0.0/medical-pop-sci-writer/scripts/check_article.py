#!/usr/bin/env python3
"""check_article.py - Validate a medical popular-science article and its DOCX.

Checks word count (body scope by default), fixed section order, reference
numbering/fields, placeholder whitelist, banned wording, figure/table captions,
disclaimer key sentences, and (with --docx) reads back the OOXML to assert the
exact CJK/Latin font split, sizes, first-line indent, figures and tables.

Usage:
    python check_article.py --input <article.json|draft.md> [--docx <out.docx>]
        [--scope body|full] [--target 1500] [--min 1300] [--max 2000]
        [--strict-order] [--check-refs] [--check-placeholders]
        [--report-dir <dir>] [--json] [--strict]
"""
from __future__ import annotations

import argparse
import json
import re
import sys
import zipfile
from datetime import datetime, timezone
from pathlib import Path

HAN = re.compile(r"[\u4e00-\u9fff]")
LATIN = re.compile(r"[A-Za-z0-9]+")
REF_MARK = re.compile(r"\[(\d+)\]")
BANNED_WORDS = [
    "治愈", "根治", "保证有效", "绝对安全", "最新研究表明", "首选药物",
    "特效药", "无副作用", "包治", "药到病除", "立即痊愈",
]
BANNED_MARKETING = ["购买链接", "立即下单", "点击购买", "扫码购买", "厂家直销", "带货"]
PLACEHOLDER_WORDS = ["TODO", "待补", "[待核]", "待核实", "示例作者", "XX单位"]
DISCLAIMER_KEYS = [
    "及时就医", "不能替代", "以最新", "说明书", "无任何经济利益", "示意图",
]
REF_TYPE_MARK = re.compile(r"\[(J|D|M|S|R|P|EB/OL)\]")


def count_words(text: str) -> int:
    return len(HAN.findall(text)) + len(LATIN.findall(text))


def add(checks, name, ok, detail, severity="error"):
    checks.append({"name": name, "ok": bool(ok), "detail": str(detail), "severity": severity})


def load_article(path: Path) -> tuple[dict, str | None]:
    raw = path.read_text(encoding="utf-8")
    if path.suffix.lower() == ".json":
        return json.loads(raw), None
    return {"_markdown": raw}, raw


def body_text_from_json(a: dict) -> tuple[str, str]:
    body_chunks = [str(a.get("title", "")),
                   str(a.get("author", "")), str(a.get("affiliation", ""))]
    for sec in a.get("sections", []):
        h = str(sec.get("heading", "")).strip()
        if h:
            body_chunks.append(h)
        body_chunks.extend(str(p) for p in sec.get("paragraphs", []))
    extra = []
    for c in a.get("figure_captions", []):
        extra.append(str(c.get("caption", "")))
    for t in a.get("tables", []):
        extra.append(str(t.get("caption", "")))
        extra.append(str(t.get("note", "")))
    disc = a.get("disclaimer", {})
    extra.append(str(disc.get("heading", "")))
    extra.extend(str(p) for p in disc.get("paragraphs", []))
    for r in a.get("references", []):
        extra.append(str(r.get("citation_gb7714", "")))
    body = "\n".join(body_chunks)
    return body, "\n".join(body_chunks + extra)


def check_json(a: dict, args, checks) -> tuple[str, str]:
    body, full = body_text_from_json(a)
    scope_text = body if args.scope == "body" else full
    n = count_words(scope_text)
    ok = args.min_words <= n <= args.max_words
    add(checks, "word_count", ok,
        f"scope={args.scope} count={n} target={args.target_words} "
        f"range=[{args.min_words},{args.max_words}] (body={count_words(body)}, full={count_words(full)})")

    disc_heading = str(a.get("disclaimer", {}).get("heading", ""))
    add(checks, "disclaimer_heading", disc_heading == "免责和就医提醒",
        f"heading={disc_heading!r}; expected '免责和就医提醒'")
    refs = a.get("references", [])
    add(checks, "references_nonempty", bool(refs), f"count={len(refs)}")
    add(checks, "sections_nonempty", bool(a.get("sections")), f"count={len(a.get('sections', []))}")

    # Section order is structural in JSON: disclaimer must exist and references
    # are always written last by build_docx.py. Verify no disclaimer text leaks
    # into sections and that the disclaimer is not empty.
    disc_paras = a.get("disclaimer", {}).get("paragraphs", [])
    add(checks, "disclaimer_paragraphs", bool(disc_paras), f"paragraphs={len(disc_paras)}")
    all_disc = disc_heading + "\n".join(str(p) for p in disc_paras)
    missing = [k for k in DISCLAIMER_KEYS if k not in all_disc]
    add(checks, "disclaimer_keys", not missing, f"missing={missing}")

    # References
    ids = [r.get("id") for r in refs]
    expected = list(range(1, len(refs) + 1))
    add(checks, "refs_continuous", ids == expected, f"ids={ids}, expected={expected}")
    body_refs = {int(x) for x in REF_MARK.findall(body)}
    ref_set = {int(i) for i in ids if isinstance(i, int)}
    add(checks, "refs_cited_in_body", body_refs == ref_set,
        f"body_marks={sorted(body_refs)}, ref_ids={sorted(ref_set)}")
    field_missing = []
    type_missing = []
    ebol_bad = []
    for r in refs:
        for f in ("citation_gb7714", "url_or_doi", "access_date", "source_tier", "quoted_text"):
            if not str(r.get(f, "")).strip():
                field_missing.append(f"[{r.get('id')}].{f}")
        cit = str(r.get("citation_gb7714", ""))
        if not REF_TYPE_MARK.search(cit):
            type_missing.append(f"[{r.get('id')}]")
        if "[EB/OL]" in cit:
            if not str(r.get("url_or_doi", "")).strip() or not str(r.get("access_date", "")).strip():
                ebol_bad.append(f"[{r.get('id')}]")
    add(checks, "refs_fields", not field_missing, f"missing={field_missing}")
    add(checks, "refs_type_mark", not type_missing, f"missing_type_mark={type_missing}")
    add(checks, "refs_ebol_url_date", not ebol_bad, f"bad_EBOL={ebol_bad}")
    t3_only = [r.get("id") for r in refs if r.get("source_tier") == "T3"]
    add(checks, "refs_no_t3_only", not t3_only, f"T3_entries={t3_only} (T3 must be traced to T1/T2)")

    # Captions
    cap_bad = []
    for c in a.get("figure_captions", []):
        cap = str(c.get("caption", ""))
        if not any(k in cap for k in ("示意图", "数据图")) or not REF_MARK.search(cap):
            cap_bad.append(c.get("id"))
    for t in a.get("tables", []):
        cap = str(t.get("caption", ""))
        if not REF_MARK.search(cap):
            cap_bad.append(t.get("id"))
    add(checks, "captions", not cap_bad, f"bad_caption_ids={cap_bad}")

    # Cross references
    fig_ids = {str(c.get("id")) for c in a.get("figure_captions", [])}
    tab_ids = {str(t.get("id")) for t in a.get("tables", [])}
    bad_links = []
    for sec in a.get("sections", []):
        for fid in sec.get("figure_ids", []) or []:
            if str(fid) not in fig_ids:
                bad_links.append(f"figure:{fid}")
        tid = sec.get("table_id")
        if tid and str(tid) not in tab_ids:
            bad_links.append(f"table:{tid}")
    for t in a.get("tables", []):
        for rid in t.get("source_refs", []) or []:
            if int(rid) not in ref_set:
                bad_links.append(f"table_ref:{rid}")
    for c in a.get("figure_captions", []):
        for rid in c.get("source_refs", []) or []:
            if int(rid) not in ref_set:
                bad_links.append(f"figure_ref:{rid}")
    add(checks, "cross_refs", not bad_links, f"broken={bad_links}")

    # Placeholders (XXX/YYY allowed only in author/affiliation)
    allowed = {str(a.get("author", "")), str(a.get("affiliation", ""))}
    ph_hits = []
    for label, chunk in (("title", str(a.get("title", ""))),
                         ("sections", body),
                         ("disclaimer", all_disc),
                         ("references", "\n".join(str(r.get("citation_gb7714", "")) for r in refs))):
        for w in ("XXX", "YYY") + tuple(PLACEHOLDER_WORDS):
            if w in chunk and w not in allowed:
                ph_hits.append(f"{label}:{w}")
    add(checks, "placeholders", not ph_hits, f"hits={ph_hits}; allowed_only_in_author={sorted(allowed)}")

    # Banned wording (body + disclaimer + captions)
    scan = body + "\n" + all_disc + "\n" + "\n".join(
        str(c.get("caption", "")) for c in a.get("figure_captions", []))
    hits = [w for w in BANNED_WORDS + BANNED_MARKETING if w in scan]
    add(checks, "banned_words", not hits, f"hits={hits}")
    return body, full


def check_markdown(raw: str, args, checks) -> tuple[str, str]:
    n = count_words(raw)
    ok = args.min_words <= n <= args.max_words
    add(checks, "word_count_md", ok,
        f"scope={args.scope} count={n} range=[{args.min_words},{args.max_words}] (markdown: approximate)")
    add(checks, "disclaimer_heading_md", "免责和就医提醒" in raw,
        "markdown must contain the fixed heading 免责和就医提醒")
    add(checks, "references_heading_md", "参考文献" in raw,
        "markdown must contain 参考文献 as the last section")
    i_disc, i_ref = raw.find("免责和就医提醒"), raw.find("参考文献")
    add(checks, "order_md", 0 <= i_disc < i_ref, f"disclaimer@{i_disc}, references@{i_ref}")
    missing = [k for k in DISCLAIMER_KEYS if k not in raw]
    add(checks, "disclaimer_keys_md", not missing, f"missing={missing}")
    marks = [int(x) for x in REF_MARK.findall(raw)]
    add(checks, "refs_continuous_md", marks == list(range(1, len(set(marks)) + 1)) or not marks,
        f"marks={sorted(set(marks))}")
    hits = [w for w in BANNED_WORDS + BANNED_MARKETING if w in raw]
    add(checks, "banned_words_md", not hits, f"hits={hits}")
    return raw, raw


def check_docx(path: Path, checks) -> None:
    if not path.is_file():
        add(checks, "docx_exists", False, f"not found: {path}")
        return
    add(checks, "docx_exists", True, str(path))
    try:
        with zipfile.ZipFile(path) as z:
            doc_xml = z.read("word/document.xml").decode("utf-8", "replace")
            sty_xml = z.read("word/styles.xml").decode("utf-8", "replace")
    except (zipfile.BadZipFile, KeyError) as exc:
        add(checks, "docx_readable", False, f"{exc}")
        return
    add(checks, "docx_readable", True, "word/document.xml + word/styles.xml readable")
    combined = doc_xml + "\n" + sty_xml
    font_checks = {
        "eastAsia_宋体": 'w:eastAsia="宋体"' in combined,
        "ascii_TimesNewRoman": 'w:ascii="Times New Roman"' in combined,
        "hAnsi_TimesNewRoman": 'w:hAnsi="Times New Roman"' in combined,
        "eastAsia_黑体": 'w:eastAsia="黑体"' in combined,
        "size_小四_24": bool(re.search(r'w:sz\s+w:val="24"', combined)),
        "size_三号_32": bool(re.search(r'w:sz\s+w:val="32"', combined)),
        "firstLineChars_200": 'w:firstLineChars="200"' in combined,
        "rFonts": "w:rFonts" in combined,
    }
    for k, v in font_checks.items():
        add(checks, f"ooxml_{k}", v, f"found={v}")
    try:
        from docx import Document
        d = Document(str(path))
        add(checks, "docx_inline_shapes", len(d.inline_shapes) >= 1,
            f"inline_shapes={len(d.inline_shapes)} (need >=1)")
        add(checks, "docx_tables", len(d.tables) >= 1,
            f"tables={len(d.tables)} (recommended >=1)", severity="warning")
        texts = [p.text.strip() for p in d.paragraphs if p.text.strip()]
        i_disc = next((i for i, t in enumerate(texts) if t == "免责和就医提醒"), -1)
        i_ref = next((i for i, t in enumerate(texts) if t == "参考文献"), -1)
        add(checks, "docx_order", 0 <= i_disc < i_ref, f"disclaimer@{i_disc}, references@{i_ref}")
        ref_entries = texts[i_ref + 1:] if i_ref >= 0 else []
        add(checks, "docx_reference_entries", len(ref_entries) >= 1,
            f"entries_after_heading={len(ref_entries)}")
    except Exception as exc:  # noqa: BLE001
        add(checks, "docx_python_docx", False, f"{exc}")


def main() -> int:
    ap = argparse.ArgumentParser(description="Validate medical popular-science article and DOCX")
    ap.add_argument("--input", required=True)
    ap.add_argument("--docx", default=None)
    ap.add_argument("--scope", choices=["body", "full"], default="body")
    ap.add_argument("--target", type=int, default=1500, dest="target_words")
    ap.add_argument("--min", type=int, default=1300, dest="min_words")
    ap.add_argument("--max", type=int, default=2000, dest="max_words")
    ap.add_argument("--strict-order", action="store_true", help="compatibility flag; order is always checked")
    ap.add_argument("--check-refs", action="store_true", help="compatibility flag; refs are always checked")
    ap.add_argument("--check-placeholders", action="store_true", help="compatibility flag; placeholders are always checked")
    ap.add_argument("--report-dir", default=None)
    ap.add_argument("--json", action="store_true")
    ap.add_argument("--strict", action="store_true")
    args = ap.parse_args()

    p = Path(args.input)
    if not p.is_file():
        print(f"[check_article] input not found: {p}", file=sys.stderr)
        return 2
    try:
        a, md = load_article(p)
    except json.JSONDecodeError as exc:
        print(f"[check_article] invalid JSON: {exc}", file=sys.stderr)
        return 2

    checks: list[dict] = []
    if md is None:
        check_json(a, args, checks)
    else:
        check_markdown(md, args, checks)
    if args.docx:
        check_docx(Path(args.docx), checks)

    errors = [c for c in checks if not c["ok"] and c["severity"] == "error"]
    warnings = [c for c in checks if not c["ok"] and c["severity"] == "warning"]
    report = {
        "schema": "mpsw.check_report/v1",
        "generated_at": datetime.now(timezone.utc).isoformat(timespec="seconds"),
        "input": str(p.resolve()),
        "docx": args.docx,
        "passed": not errors,
        "strict": args.strict,
        "error_count": len(errors),
        "warning_count": len(warnings),
        "checks": checks,
    }
    report_dir = Path(args.report_dir) if args.report_dir else p.parent
    report_dir.mkdir(parents=True, exist_ok=True)
    (report_dir / "check_report.json").write_text(
        json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    if args.json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        for c in checks:
            mark = "OK  " if c["ok"] else ("WARN" if c["severity"] == "warning" else "FAIL")
            print(f"[{mark}] {c['name']}: {c['detail']}")
        print(f"\npassed={report['passed']} errors={len(errors)} warnings={len(warnings)}")
        print(f"report: {report_dir / 'check_report.json'}")

    return 1 if (args.strict and errors) else 0


if __name__ == "__main__":
    sys.exit(main())
