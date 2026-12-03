#!/usr/bin/env python3
"""build_docx.py - Precisely typeset the final Chinese medical popular-science DOCX.

This script deliberately bypasses the host's HTML->DOCX chain and editor_sdk
font API: neither can split CJK and Latin fonts. It writes OOXML w:rFonts
directly via python-docx.

Fixed section order:
    Title -> Author -> Body sections -> Disclaimer -> References

Usage:
    python build_docx.py --input <article.json> --figures <figures_manifest.json>
                         --outdir <dir> [--author "XXX"] [--affiliation "YYY"]
                         [--config <docx_config.json>] [--filename <name.docx>]
                         [--strict] [--force]
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from datetime import datetime, timezone
from pathlib import Path

try:
    from docx import Document
    from docx.enum.style import WD_STYLE_TYPE
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.shared import Inches, Mm, Pt
except ImportError as exc:  # pragma: no cover
    print(f"[build_docx] python-docx unavailable: {exc}", file=sys.stderr)
    sys.exit(1)

try:
    import docx as _docx_pkg
    DOCX_VERSION = getattr(_docx_pkg, "__version__", "unknown")
except Exception:  # noqa: BLE001
    DOCX_VERSION = "unknown"

DEFAULTS = {
    "author": "XXX",
    "affiliation": "YYY",
    "word_count_scope": "body",
    "target_words": 1500,
    "min_words": 1300,
    "max_words": 2000,
    "fonts": {
        "east_asia_body": "宋体",
        "east_asia_title": "黑体",
        "latin": "Times New Roman",
        "body_size_pt": 12,
        "title_size_pt": 16,
        "caption_size_pt": 10.5,
    },
    "page": {
        "width_mm": 210, "height_mm": 297,
        "top_mm": 25, "bottom_mm": 25, "left_mm": 20, "right_mm": 20,
        "line_spacing": 1.5,
    },
    "first_line_chars": 200,
    "image_width_inches": 5.5,
    "table_style": "Table Grid",
}

INVALID_FILENAME_CHARS = re.compile(r'[\\/:*?"<>|\r\n\t]')


def set_run_font(run_or_style, east: str, latin: str, size_pt: float, bold: bool = False):
    """Write w:eastAsia / w:ascii / w:hAnsi in one idempotent operation.

    python-docx's `font.name` only writes ascii/hAnsi, so eastAsia must be set
    explicitly. get_or_add_* avoids duplicate w:rFonts nodes (Word would then
    report the document needs repair).
    """
    f = run_or_style.font
    f.name = latin
    f.size = Pt(size_pt)
    f.bold = bold
    rPr = run_or_style._element.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    rFonts.set(qn("w:eastAsia"), east)
    rFonts.set(qn("w:ascii"), latin)
    rFonts.set(qn("w:hAnsi"), latin)
    return rFonts


def count_words(text: str) -> int:
    han = len(re.findall(r"[\u4e00-\u9fff]", text))
    latin = len(re.findall(r"[A-Za-z0-9]+", text))
    return han + latin


def sanitize_filename(title: str) -> str:
    cleaned = INVALID_FILENAME_CHARS.sub("", title).strip()
    return (cleaned[:40] or "医药科普") + "-医药科普.docx"


class Builder:
    def __init__(self, article: dict, cfg: dict, figures: dict, strict: bool):
        self.a = article
        self.cfg = cfg
        self.strict = strict
        self.figures = {str(f.get("id")): f for f in figures.get("figures", [])}
        self.tables = {str(t.get("id")): t for t in article.get("tables", [])}
        self.captions = {str(c.get("id")): c for c in article.get("figure_captions", [])}
        self.errors: list[str] = []
        self.warnings: list[str] = []
        self.body_chunks: list[str] = []
        self.full_chunks: list[str] = []
        self.inline_shapes = 0
        self.table_count = 0
        self.caption_count = 0

        fonts = cfg["fonts"]
        self.east = fonts["east_asia_body"]
        self.east_title = fonts["east_asia_title"]
        self.latin = fonts["latin"]
        self.sz_body = float(fonts["body_size_pt"])
        self.sz_title = float(fonts["title_size_pt"])
        self.sz_caption = float(fonts["caption_size_pt"])

        self.doc = Document()
        self._setup_page()
        self._setup_styles()

    # ---------- setup ----------
    def _setup_page(self):
        page = self.cfg["page"]
        sec = self.doc.sections[0]
        sec.page_width = Mm(float(page["width_mm"]))
        sec.page_height = Mm(float(page["height_mm"]))
        sec.top_margin = Mm(float(page["top_mm"]))
        sec.bottom_margin = Mm(float(page["bottom_mm"]))
        sec.left_margin = Mm(float(page["left_mm"]))
        sec.right_margin = Mm(float(page["right_mm"]))

    def _setup_styles(self):
        normal = self.doc.styles["Normal"]
        set_run_font(normal, self.east, self.latin, self.sz_body, False)
        normal.paragraph_format.line_spacing = float(self.cfg["page"]["line_spacing"])

        title = self.doc.styles["Title"]
        set_run_font(title, self.east_title, self.latin, self.sz_title, True)
        title.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER

        try:
            sub = self.doc.styles.add_style("SubHeading", WD_STYLE_TYPE.PARAGRAPH)
        except ValueError:
            sub = self.doc.styles["SubHeading"]
        sub.base_style = self.doc.styles["Normal"]
        set_run_font(sub, self.east, self.latin, self.sz_body, True)
        sub.paragraph_format.space_before = Pt(8)
        sub.paragraph_format.space_after = Pt(4)

    # ---------- helpers ----------
    def _para(self, text: str, *, style=None, center=False, indent=False,
              size=None, bold=False, east=None):
        p = self.doc.add_paragraph(style=style)
        if center:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if indent:
            pPr = p._p.get_or_add_pPr()
            ind = pPr.get_or_add_ind()
            ind.set(qn("w:firstLineChars"), str(self.cfg["first_line_chars"]))
        run = p.add_run(text)
        set_run_font(run, east or self.east, self.latin,
                     size if size is not None else self.sz_body, bold)
        return p

    def _caption(self, text: str):
        self._para(text, center=True, size=self.sz_caption)
        self.caption_count += 1

    def _insert_figure(self, fid: str):
        meta = self.figures.get(fid)
        if not meta:
            msg = f"figure id {fid} missing from figures_manifest.json"
            (self.errors if self.strict else self.warnings).append(msg)
            return
        path = Path(str(meta.get("path", "")))
        if not path.is_file():
            msg = f"figure {fid} file not found: {path}"
            (self.errors if self.strict else self.warnings).append(msg)
            return
        try:
            p = self.doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.add_run().add_picture(str(path), width=Inches(float(self.cfg["image_width_inches"])))
            self.inline_shapes += 1
        except Exception as exc:  # noqa: BLE001
            (self.errors if self.strict else self.warnings).append(
                f"figure {fid} insert failed: {exc}")
            return
        cap = self.captions.get(fid, {})
        caption = str(cap.get("caption") or meta.get("caption") or "")
        if not any(k in caption for k in ("示意图", "数据图")):
            self.warnings.append(f"figure {fid} caption lacks 示意图/数据图 marker")
        self._caption(caption or f"图　{fid}（示意图；来源见正文引用）")
        self.full_chunks.append(caption)

    def _insert_table(self, tid: str):
        spec = self.tables.get(tid)
        if not spec:
            msg = f"table id {tid} missing from article.tables"
            (self.errors if self.strict else self.warnings).append(msg)
            return
        header = [str(x) for x in spec.get("header", [])]
        rows = [[str(c) for c in row] for row in spec.get("rows", [])]
        if not header:
            self.errors.append(f"table {tid} has no header")
            return
        self._para(str(spec.get("caption", "")), bold=True, size=self.sz_body)
        self.full_chunks.append(str(spec.get("caption", "")))
        table = self.doc.add_table(rows=1, cols=len(header))
        try:
            table.style = self.cfg["table_style"]
        except KeyError:
            self.warnings.append(f"table style {self.cfg['table_style']} not found; using default")
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        hdr = table.rows[0].cells
        for i, text in enumerate(header):
            cell = hdr[i]
            cell.text = ""
            run = cell.paragraphs[0].add_run(text)
            set_run_font(run, self.east, self.latin, self.sz_body, True)
        for row in rows:
            cells = table.add_row().cells
            for i, text in enumerate(row[:len(header)]):
                cells[i].text = ""
                run = cells[i].paragraphs[0].add_run(text)
                set_run_font(run, self.east, self.latin, self.sz_body, False)
        self.table_count += 1
        note = str(spec.get("note", ""))
        if note:
            self._caption(note)
            self.full_chunks.append(note)

    # ---------- main build ----------
    def build(self):
        a = self.a
        title = str(a.get("title", "")).strip()
        author = str(a.get("author", self.cfg["author"]))
        affiliation = str(a.get("affiliation", self.cfg["affiliation"]))
        if not title:
            self.errors.append("title is empty")

        # 1. Title
        self._para(title, style="Title", center=True, size=self.sz_title,
                   bold=True, east=self.east_title)
        self.body_chunks.extend([title])
        # 2. Author
        author_line = f"{author}\u3000{affiliation}"
        self._para(author_line, center=True, size=self.sz_body)
        self.body_chunks.append(author_line)

        # 3. Body sections
        sections = a.get("sections", [])
        if not isinstance(sections, list) or not sections:
            self.errors.append("sections is empty")
        for sec in sections:
            heading = str(sec.get("heading", "")).strip()
            if heading:
                self._para(heading, style="SubHeading", bold=True, size=self.sz_body)
                self.body_chunks.append(heading)
            for para in sec.get("paragraphs", []):
                text = str(para)
                self._para(text, indent=True)
                self.body_chunks.append(text)
            for fid in sec.get("figure_ids", []) or []:
                self._insert_figure(str(fid))
            tid = sec.get("table_id")
            if tid:
                self._insert_table(str(tid))

        # 4. Disclaimer (fixed heading, before references)
        disc = a.get("disclaimer", {})
        disc_heading = str(disc.get("heading", "免责和就医提醒"))
        self._para(disc_heading, style="SubHeading", bold=True, size=self.sz_body)
        for para in disc.get("paragraphs", []) or []:
            text = str(para)
            self._para(text, indent=True)
            self.full_chunks.append(text)
        self.full_chunks.append(disc_heading)

        # 5. References (last section)
        self._para("参考文献", style="SubHeading", bold=True, size=self.sz_body)
        refs = a.get("references", [])
        if not isinstance(refs, list) or not refs:
            self.errors.append("references is empty")
        for ref in refs:
            line = f"[{ref.get('id')}] {ref.get('citation_gb7714', '')}".strip()
            self._para(line, size=self.sz_body)
            self.full_chunks.append(line)

        self.body_text = "\n".join(self.body_chunks)
        self.full_text = "\n".join(self.body_chunks + self.full_chunks)
        return self

    # ---------- assertions ----------
    def assert_order(self) -> dict:
        texts = [p.text.strip() for p in self.doc.paragraphs if p.text.strip()]
        def find(pred):
            for i, t in enumerate(texts):
                if pred(t):
                    return i
            return -1
        title = str(self.a.get("title", "")).strip()
        i_title = find(lambda t: t == title)
        i_author = find(lambda t: "XXX" in t or "\u3000" in t)
        i_disc = find(lambda t: t == "免责和就医提醒")
        i_refs = find(lambda t: t == "参考文献")
        checks = {
            "title_first": i_title == 0,
            "author_after_title": i_author > i_title >= 0,
            "disclaimer_present": i_disc >= 0,
            "references_present": i_refs >= 0,
            "disclaimer_before_references": 0 <= i_disc < i_refs,
            "references_last_heading": i_refs == max(
                [i for i, t in enumerate(texts)
                 if t in ("免责和就医提醒", "参考文献")] or [-1]),
        }
        failed = [k for k, v in checks.items() if not v]
        for k in failed:
            (self.errors if self.strict else self.warnings).append(f"order assertion failed: {k}")
        return checks

    def font_assertions(self) -> dict:
        def read(style_name):
            st = self.doc.styles[style_name]
            rPr = st._element.get_or_add_rPr()
            rf = rPr.get_or_add_rFonts()
            return {
                "eastAsia": rf.get(qn("w:eastAsia")),
                "ascii": rf.get(qn("w:ascii")),
                "hAnsi": rf.get(qn("w:hAnsi")),
                "size_pt": st.font.size.pt if st.font.size else None,
                "bold": st.font.bold,
            }
        normal = read("Normal")
        title = read("Title")
        checks = {
            "normal_eastAsia_宋体": normal["eastAsia"] == self.east,
            "normal_latin_TimesNewRoman": normal["ascii"] == self.latin and normal["hAnsi"] == self.latin,
            "normal_小四_12pt": normal["size_pt"] == self.sz_body,
            "title_eastAsia_黑体": title["eastAsia"] == self.east_title,
            "title_三号_16pt": title["size_pt"] == self.sz_title,
            "title_bold": bool(title["bold"]),
        }
        for k, v in checks.items():
            if not v:
                (self.errors if self.strict else self.warnings).append(f"font assertion failed: {k}")
        return {"normal": normal, "title": title, "checks": checks}

    def report(self, out_path: Path, order: dict, fonts: dict) -> dict:
        body_n = count_words(self.body_text)
        full_n = count_words(self.full_text)
        cfg = self.cfg
        word_ok = (cfg["min_words"] <= body_n <= cfg["max_words"])
        if self.strict and not word_ok:
            self.errors.append(
                f"body word count {body_n} outside [{cfg['min_words']}, {cfg['max_words']}]")
        if self.strict and self.inline_shapes < 1:
            self.errors.append("no figure inserted (need at least 1)")
        if self.strict and self.table_count < 1:
            self.warnings.append("no table inserted (data tables are recommended)")
        return {
            "schema": "mpsw.build_report/v1",
            "generated_at": datetime.now(timezone.utc).isoformat(timespec="seconds"),
            "output_path": str(out_path.resolve()),
            "word_count_scope": cfg["word_count_scope"],
            "word_count_body": body_n,
            "word_count_full": full_n,
            "word_count_target": cfg["target_words"],
            "word_count_ok": word_ok,
            "font_assertions": fonts,
            "order_assertions": order,
            "inline_shapes": self.inline_shapes,
            "tables": self.table_count,
            "figure_captions": self.caption_count,
            "references": len(self.a.get("references", [])),
            "sections": len(self.a.get("sections", [])),
            "branch": self.a.get("metadata", {}).get("probe_branch", "unknown"),
            "tool_versions": {"python-docx": DOCX_VERSION},
            "errors": self.errors,
            "warnings": self.warnings,
            "strict": self.strict,
        }


def load_config(path: str | None, args) -> dict:
    cfg = json.loads(json.dumps(DEFAULTS))  # deep copy
    if path:
        p = Path(path)
        if not p.is_file():
            print(f"[build_docx] config not found: {p}", file=sys.stderr)
            sys.exit(2)
        user = json.loads(p.read_text(encoding="utf-8"))
        for k, v in user.items():
            if isinstance(v, dict) and isinstance(cfg.get(k), dict):
                cfg[k].update(v)
            elif not k.startswith("_"):
                cfg[k] = v
    if args.author:
        cfg["author"] = args.author
    if args.affiliation:
        cfg["affiliation"] = args.affiliation
    return cfg


def main() -> int:
    ap = argparse.ArgumentParser(description="Build precisely typeset medical popular-science DOCX")
    ap.add_argument("--input", required=True, help="Absolute path to article.json")
    ap.add_argument("--figures", required=True, help="Absolute path to figures_manifest.json")
    ap.add_argument("--outdir", required=True, help="Absolute output directory")
    ap.add_argument("--author", default=None)
    ap.add_argument("--affiliation", default=None)
    ap.add_argument("--config", default=None)
    ap.add_argument("--filename", default=None)
    ap.add_argument("--strict", action="store_true")
    ap.add_argument("--force", action="store_true")
    args = ap.parse_args()

    for label, path in (("input", args.input), ("figures", args.figures)):
        if not Path(path).is_file():
            print(f"[build_docx] {label} not found: {path}", file=sys.stderr)
            return 2
    try:
        article = json.loads(Path(args.input).read_text(encoding="utf-8"))
        figures = json.loads(Path(args.figures).read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        print(f"[build_docx] invalid JSON: {exc}", file=sys.stderr)
        return 2

    cfg = load_config(args.config, args)
    outdir = Path(args.outdir)
    outdir.mkdir(parents=True, exist_ok=True)
    filename = (args.filename
                or article.get("metadata", {}).get("output_filename")
                or sanitize_filename(str(article.get("title", ""))))
    out_path = outdir / filename
    if out_path.exists() and not args.force:
        print(f"[build_docx] output exists, use --force to overwrite: {out_path}", file=sys.stderr)
        return 2

    builder = Builder(article, cfg, figures, args.strict).build()
    order = builder.assert_order()
    fonts = builder.font_assertions()
    report = builder.report(out_path, order, fonts)

    if report["errors"] and args.strict:
        for err in report["errors"]:
            print(f"[build_docx] ERROR {err}", file=sys.stderr)
        print("[build_docx] strict mode: document NOT saved", file=sys.stderr)
        (outdir / "build_report.json").write_text(
            json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        return 1

    builder.doc.save(out_path)
    (outdir / "build_report.json").write_text(
        json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    for w in report["warnings"]:
        print(f"[build_docx] WARN {w}", file=sys.stderr)
    print(f"[build_docx] OK: {out_path}")
    print(f"[build_docx] body={report['word_count_body']} full={report['word_count_full']} "
          f"figures={report['inline_shapes']} tables={report['tables']} "
          f"refs={report['references']}")
    print(f"[build_docx] report: {outdir / 'build_report.json'}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
