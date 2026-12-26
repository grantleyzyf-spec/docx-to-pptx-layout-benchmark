#!/usr/bin/env python3
"""Inspect native table, image, bilingual text, and empty-slide fidelity of .pptx exports."""
import argparse
import json
import re
import sys
from pathlib import Path
from pptx import Presentation

CJK_RE = re.compile(r"[\u4e00-\u9fff]")
LATIN_RE = re.compile(r"[A-Za-z]")


def inspect_pptx(path: Path) -> dict:
    prs = Presentation(str(path))
    tables = 0
    images = 0
    empty_slides = 0
    total_chars = 0
    titled_slides = 0
    has_cjk = False
    has_latin = False

    for slide in prs.slides:
        s_chars = 0
        s_imgs = 0
        s_tbls = 0
        if slide.shapes.title and slide.shapes.title.text.strip():
            titled_slides += 1
        for sh in slide.shapes:
            if sh.has_table:
                tables += 1
                s_tbls += 1
                for row in sh.table.rows:
                    for cell in row.cells:
                        txt = cell.text.strip()
                        s_chars += len(txt)
                        if CJK_RE.search(txt):
                            has_cjk = True
                        if LATIN_RE.search(txt):
                            has_latin = True
            if sh.shape_type == 13:  # PICTURE
                images += 1
                s_imgs += 1
            if sh.has_text_frame:
                txt = sh.text_frame.text.strip()
                s_chars += len(txt)
                if CJK_RE.search(txt):
                    has_cjk = True
                if LATIN_RE.search(txt):
                    has_latin = True
        total_chars += s_chars
        if s_chars == 0 and s_imgs == 0 and s_tbls == 0:
            empty_slides += 1

    slides_n = len(prs.slides)
    passed = slides_n > 0 and empty_slides == 0 and total_chars > 0
    return {
        "file": path.name,
        "slides": slides_n,
        "titled_slides": titled_slides,
        "native_tables": tables,
        "images": images,
        "chars": total_chars,
        "bilingual_cjk_latin": bool(has_cjk and has_latin),
        "empty_slides": empty_slides,
        "pass": passed,
    }


def main() -> int:
    ap = argparse.ArgumentParser(description="Verify PPTX layout fidelity metrics.")
    ap.add_argument("target", help="Path to a .pptx file or directory containing .pptx files")
    ap.add_argument("--json-out", default="", help="Optional path to write JSON report")
    args = ap.parse_args()

    p = Path(args.target)
    files = sorted(p.glob("*.pptx")) if p.is_dir() else [p]
    if not files:
        print(f"No .pptx files found at {p}", file=sys.stderr)
        return 2

    results = []
    for fp in files:
        r = inspect_pptx(fp)
        results.append(r)
        verdict = "PASS" if r["pass"] else "FAIL"
        print(
            f"FILE={r['file']} | SLIDES={r['slides']} | NATIVE_TABLES={r['native_tables']} "
            f"| IMAGES={r['images']} | CHARS={r['chars']} | BILINGUAL={r['bilingual_cjk_latin']} "
            f"| EMPTY_SLIDES={r['empty_slides']} | {verdict}"
        )

    if args.json_out:
        out_p = Path(args.json_out)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text(json.dumps(results, ensure_ascii=False, indent=2), encoding="utf-8")

    return 0 if all(r["pass"] for r in results) else 1


if __name__ == "__main__":
    raise SystemExit(main())
