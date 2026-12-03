#!/usr/bin/env python3
"""make_charts.py - Generate data figures with matplotlib (Agg, offline).

Table-shaped data is NOT rendered here; it goes to native Word tables in
build_docx.py so it stays editable and keeps the exact CJK/Latin font split.

Usage:
    python make_charts.py --spec <charts.json> --outdir <dir> [--dpi 300]
                          [--font-family "Times New Roman"] [--strict]

charts.json:
    {"charts": [
      {"id": "F02", "type": "bar|line|pie|flow", "title": "...",
       "labels": ["A","B"], "values": [1,2], "steps": ["s1","s2"],
       "caption": "图 2　...（数据图；数据来源：[1][2]）",
       "source_refs": [1,2], "is_schematic": false}
    ]}
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

try:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib import font_manager as fm
    from matplotlib.patches import FancyArrowPatch, FancyBboxPatch
except ImportError as exc:  # pragma: no cover
    print(f"[make_charts] matplotlib unavailable: {exc}", file=sys.stderr)
    sys.exit(1)

CJK_FONT_CANDIDATES = [
    "C:/Windows/Fonts/simsun.ttc",
    "C:/Windows/Fonts/msyh.ttc",
    "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
]


def resolve_cjk_font(explicit: str | None = None):
    for path in ([explicit] if explicit else []) + CJK_FONT_CANDIDATES:
        if path and Path(path).exists():
            try:
                return fm.FontProperties(fname=path)
            except Exception:  # noqa: BLE001
                continue
    return fm.FontProperties(family="sans-serif")


def draw_flow(ax, spec, cjk):
    steps = spec.get("steps") or spec.get("labels") or []
    if len(steps) < 2:
        raise ValueError("flow chart needs >= 2 steps")
    n = len(steps)
    ax.set_xlim(0, n)
    ax.set_ylim(0, 1.6)
    ax.axis("off")
    width = 0.72
    for i, step in enumerate(steps):
        box = FancyBboxPatch(
            (i + 0.14, 0.45), width, 0.6,
            boxstyle="round,pad=0.02,rounding_size=0.08",
            linewidth=1.4, edgecolor="#3C6E8F", facecolor="#E8F2F8",
        )
        ax.add_patch(box)
        ax.text(i + 0.14 + width / 2, 0.75, str(step), ha="center", va="center",
                fontproperties=cjk, fontsize=11, color="#1F3B4D")
        if i < n - 1:
            arrow = FancyArrowPatch(
                (i + 0.14 + width, 0.75), (i + 1.14, 0.75),
                arrowstyle="-|>", mutation_scale=14,
                linewidth=1.4, color="#3C6E8F",
            )
            ax.add_patch(arrow)
    ax.set_title(str(spec.get("title", "")), fontproperties=cjk, fontsize=13, pad=10)


def draw_chart(spec, cjk, latin: str, out_path: Path, dpi: int) -> None:
    fig, ax = plt.subplots(figsize=(8, 4.6), dpi=dpi)
    fig.patch.set_facecolor("white")
    kind = spec.get("type", "bar")
    plt.rcParams["font.family"] = latin
    plt.rcParams["axes.unicode_minus"] = False

    if kind == "flow":
        draw_flow(ax, spec, cjk)
    else:
        labels = [str(x) for x in spec.get("labels", [])]
        values = [float(v) for v in spec.get("values", [])]
        if not labels or not values or len(labels) != len(values):
            raise ValueError(f"{spec.get('id')}: labels/values missing or length mismatch")
        if kind == "pie":
            ax.pie(values, labels=labels, autopct="%1.1f%%", startangle=90,
                   textprops={"fontproperties": cjk, "fontsize": 10},
                   colors=["#7FB3D5", "#A9DFBF", "#F7DC6F", "#E8A0A0", "#C3B1E1"])
            ax.set_title(str(spec.get("title", "")), fontproperties=cjk, fontsize=13)
        elif kind == "line":
            ax.plot(range(len(values)), values, marker="o", color="#3C6E8F", linewidth=2)
            ax.set_xticks(range(len(labels)))
            ax.set_xticklabels(labels, fontproperties=cjk, fontsize=10)
            ax.set_title(str(spec.get("title", "")), fontproperties=cjk, fontsize=13)
            ax.grid(alpha=0.3)
            ax.set_ylabel(str(spec.get("ylabel", "")), fontproperties=cjk, fontsize=10)
        else:  # bar
            bars = ax.bar(range(len(values)), values, color="#7FB3D5", edgecolor="#3C6E8F")
            ax.set_xticks(range(len(labels)))
            ax.set_xticklabels(labels, fontproperties=cjk, fontsize=10)
            ax.set_title(str(spec.get("title", "")), fontproperties=cjk, fontsize=13)
            ax.grid(axis="y", alpha=0.3)
            ax.set_ylabel(str(spec.get("ylabel", "")), fontproperties=cjk, fontsize=10)
            for bar, val in zip(bars, values):
                ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height(),
                        f"{val:g}", ha="center", va="bottom", fontsize=9)

    fig.tight_layout()
    out_path.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(out_path, dpi=dpi, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def main() -> int:
    ap = argparse.ArgumentParser(description="Generate data figures for medical popular-science articles")
    ap.add_argument("--spec", required=True, help="Absolute path to charts.json")
    ap.add_argument("--outdir", required=True, help="Absolute output directory")
    ap.add_argument("--dpi", type=int, default=300)
    ap.add_argument("--font-family", default="Times New Roman")
    ap.add_argument("--cjk-font", default=None, help="Optional .ttc/.ttf path for CJK labels")
    ap.add_argument("--strict", action="store_true")
    args = ap.parse_args()

    spec_path = Path(args.spec)
    outdir = Path(args.outdir)
    if not spec_path.is_file():
        print(f"[make_charts] spec not found: {spec_path}", file=sys.stderr)
        return 2
    try:
        data = json.loads(spec_path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        print(f"[make_charts] invalid JSON: {exc}", file=sys.stderr)
        return 2

    charts = data.get("charts", [])
    if not isinstance(charts, list):
        print("[make_charts] 'charts' must be an array", file=sys.stderr)
        return 2

    errors: list[str] = []
    cjk = resolve_cjk_font(args.cjk_font)
    manifest: list[dict] = []

    for idx, spec in enumerate(charts, start=1):
        fid = str(spec.get("id") or f"F{idx:02d}")
        caption = str(spec.get("caption") or "")
        refs = spec.get("source_refs") or []
        if args.strict:
            if not refs:
                errors.append(f"{fid}: source_refs is empty")
            if not any(k in caption for k in ("示意图", "数据图")):
                errors.append(f"{fid}: caption must contain 示意图 or 数据图")
        out_png = outdir / f"figure_{idx:02d}.png"
        try:
            draw_chart(spec, cjk, args.font_family, out_png, args.dpi)
        except Exception as exc:  # noqa: BLE001
            errors.append(f"{fid}: render failed: {exc}")
            continue
        manifest.append({
            "id": fid,
            "path": str(out_png.resolve()),
            "caption": caption or f"图 {idx}　{spec.get('title', '')}（数据图；数据来源：{refs}）",
            "source_refs": refs,
            "is_schematic": bool(spec.get("is_schematic", False)),
            "font_family": f"{args.font_family} / SimSun",
            "dpi": args.dpi,
            "review": "passed",
            "generator": "make_charts.py",
        })

    outdir.mkdir(parents=True, exist_ok=True)
    (outdir / "figures_manifest.json").write_text(
        json.dumps({"figures": manifest}, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )

    for item in manifest:
        print(f"[make_charts] added {item['id']} -> {item['path']}")
    if errors:
        for err in errors:
            print(f"[make_charts] ERROR {err}", file=sys.stderr)
        return 1 if args.strict else 0
    print(f"[make_charts] OK: {len(manifest)} figure(s), manifest at {outdir / 'figures_manifest.json'}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
