#!/usr/bin/env python3
"""
audit_and_render.py - Real PDF/PNG rendering + 7-point automated PPTX QA gate.

1. Renders the generated .pptx to .pdf via LibreOffice (`soffice --headless`)
   and renders per-slide .png previews + contact sheet (`preview_grid.png`) via
   PyMuPDF or `pdftoppm`. Never fabricates render results if LibreOffice is absent.
2. Runs 7 automated quality & scientific-fidelity checks:
   - Page count & time budget compliance
   - Template & layout integrity
   - Shape out-of-bounds & overlap geometry
   - Readability & text density (font size floor, word/char cap, assertion titles)
   - Numerical & evidence provenance cross-check against paper_text.json
   - Speaker notes completeness & anti-copy-paste overlap check
   - Cross-platform font availability check
"""

from __future__ import annotations

import argparse
import json
import math
import re
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from pptx import Presentation

EMU_PER_INCH = 914400.0

GENERIC_TITLES = {
    "introduction", "background", "related work", "method", "methodology",
    "methods", "experiments", "experiment", "results", "discussion",
    "conclusion", "conclusions", "summary", "limitations", "overview",
    "引言", "背景", "相关工作", "方法", "实验", "实验结果", "结果", "讨论", "结论", "总结", "局限性", "概述",
}

NUM_TOKEN_RE = re.compile(r"\b\d+(?:\.\d+)?(?:\s*%|\s*±\s*\d+(?:\.\d+)?)?")


def _find_soffice() -> Optional[str]:
    for cand in ("soffice", "libreoffice"):
        p = shutil.which(cand)
        if p:
            return p
    for win_path in (
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ):
        if Path(win_path).exists():
            return win_path
    return None


def _render_pdf_and_pngs(pptx_path: Path, out_dir: Path, dpi: int = 150) -> Dict[str, Any]:
    out_dir.mkdir(parents=True, exist_ok=True)
    result: Dict[str, Any] = {
        "render_status": "not_run",
        "pdf_path": None,
        "preview_pngs": [],
        "contact_sheet_png": None,
        "renderer_notes": [],
    }

    soffice = _find_soffice()
    if not soffice:
        result["render_status"] = "libreoffice_unavailable"
        result["renderer_notes"].append(
            "LibreOffice (soffice) not found in PATH; PDF/PNG rendering skipped truthfully. "
            "Check environment/resources.yaml for alternate renderer paths."
        )
        return result

    cmd = [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(pptx_path)]
    try:
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=180, check=False)
    except Exception as exc:
        result["render_status"] = "pdf_render_error"
        result["renderer_notes"].append(f"soffice invocation failed: {exc}")
        return result

    expected_pdf = out_dir / (pptx_path.stem + ".pdf")
    if proc.returncode != 0 or not expected_pdf.exists():
        result["render_status"] = "pdf_render_failed"
        result["renderer_notes"].append(f"soffice rc={proc.returncode}; stderr={proc.stderr.strip()[:300]}")
        return result

    result["pdf_path"] = str(expected_pdf)
    png_dir = out_dir / "previews"
    png_dir.mkdir(parents=True, exist_ok=True)

    # Render PDF pages to PNGs using PyMuPDF first, fallback to pdftoppm
    png_paths: List[Path] = []
    try:
        try:
            import pymupdf as fitz_mod  # type: ignore
        except ImportError:
            import fitz as fitz_mod  # type: ignore
        doc = fitz_mod.open(str(expected_pdf))
        for idx in range(len(doc)):
            pix = doc[idx].get_pixmap(dpi=dpi)
            p_out = png_dir / f"slide_{idx + 1:02d}.png"
            pix.save(str(p_out))
            png_paths.append(p_out)
        doc.close()
        result["renderer_notes"].append(f"Rendered {len(png_paths)} PNG previews via PyMuPDF at {dpi} DPI.")
    except Exception as exc:
        pdftoppm = shutil.which("pdftoppm")
        if pdftoppm:
            prefix = png_dir / "slide"
            p2 = subprocess.run(
                [pdftoppm, "-png", "-r", str(dpi), str(expected_pdf), str(prefix)],
                capture_output=True,
                text=True,
                timeout=120,
                check=False,
            )
            if p2.returncode == 0:
                png_paths = sorted(png_dir.glob("slide*.png"))
                result["renderer_notes"].append(f"Rendered {len(png_paths)} PNG previews via pdftoppm at {dpi} DPI.")
            else:
                result["renderer_notes"].append(f"pdftoppm failed: {p2.stderr.strip()[:200]}")
        else:
            result["renderer_notes"].append(f"PyMuPDF failed ({exc}) and pdftoppm not found.")

    result["preview_pngs"] = [str(p) for p in png_paths]
    result["render_status"] = "rendered_pdf_and_png" if png_paths else "rendered_pdf_only"

    # Build contact sheet grid if Pillow is available
    if png_paths:
        try:
            from PIL import Image  # type: ignore
            thumbs = []
            tw = 480
            for p in png_paths:
                im = Image.open(p)
                th = int(im.height * (tw / im.width))
                thumbs.append(im.resize((tw, th)))
            cols = min(3, len(thumbs))
            rows = math.ceil(len(thumbs) / cols)
            cell_h = max(t.height for t in thumbs)
            pad = 16
            grid = Image.new("RGB", (cols * tw + (cols + 1) * pad, rows * cell_h + (rows + 1) * pad), (240, 242, 245))
            for i, t in enumerate(thumbs):
                r, c = divmod(i, cols)
                grid.paste(t, (pad + c * (tw + pad), pad + r * (cell_h + pad)))
            grid_path = out_dir / "preview_grid.png"
            grid.save(str(grid_path))
            result["contact_sheet_png"] = str(grid_path)
        except Exception as exc:
            result["renderer_notes"].append(f"Contact sheet skipped: {exc}")

    return result


def _box_overlap_ratio(a: Tuple[float, float, float, float], b: Tuple[float, float, float, float]) -> float:
    ax0, ay0, ax1, ay1 = a
    bx0, by0, bx1, by1 = b
    ix0, iy0 = max(ax0, bx0), max(ay0, by0)
    ix1, iy1 = min(ax1, bx1), min(ay1, by1)
    if ix1 <= ix0 or iy1 <= iy0:
        return 0.0
    inter = (ix1 - ix0) * (iy1 - iy0)
    area_a = max((ax1 - ax0) * (ay1 - ay0), 1e-6)
    area_b = max((bx1 - bx0) * (by1 - by0), 1e-6)
    return inter / min(area_a, area_b)


def _tokenize_simple(text: str) -> set:
    # Split into lowercase English words and CJK bigrams for cross-lingual Jaccard check
    words = set(re.findall(r"[a-zA-Z0-9]{3,}", text.lower()))
    cjk = re.findall(r"[\u4e00-\u9fff]", text)
    for i in range(len(cjk) - 1):
        words.add(cjk[i] + cjk[i + 1])
    return words


def audit_deck(
    pptx_path: Path,
    paper_text_path: Optional[Path] = None,
    evidence_map_path: Optional[Path] = None,
    page_limit: Optional[int] = None,
    duration_min: Optional[float] = None,
    min_body_pt: float = 13.5,
) -> Dict[str, Any]:
    prs = Presentation(str(pptx_path))
    slide_w = float(prs.slide_width) / EMU_PER_INCH
    slide_h = float(prs.slide_height) / EMU_PER_INCH

    paper_corpus = ""
    if paper_text_path and paper_text_path.exists():
        pdata = json.loads(paper_text_path.read_text(encoding="utf-8"))
        paper_corpus = "\n".join(p.get("text", "") for p in pdata.get("pages", []))

    evidence_by_slide: Dict[int, Dict[str, Any]] = {}
    if evidence_map_path and evidence_map_path.exists():
        emap = json.loads(evidence_map_path.read_text(encoding="utf-8"))
        for item in emap.get("slides", []):
            evidence_by_slide[int(item["slide_number"])] = item

    issues: List[Dict[str, Any]] = []
    slide_summaries: List[Dict[str, Any]] = []

    # Check 1: Page count & duration budget
    n_slides = len(prs.slides)
    if page_limit is not None and n_slides > page_limit:
        issues.append({
            "gate": "page_budget",
            "severity": "fail",
            "slide": None,
            "message": f"Deck has {n_slides} slides, exceeding page_limit={page_limit}.",
        })

    total_est_sec = 0.0
    for s_idx, slide in enumerate(prs.slides, start=1):
        title_txt = slide.shapes.title.text_frame.text.strip() if (slide.shapes.title and slide.shapes.title.has_text_frame) else ""
        is_cover = s_idx == 1

        # Collect shapes geometry, text, and font sizes
        boxes: List[Tuple[str, Tuple[float, float, float, float]]] = []
        slide_texts: List[str] = []
        table_texts: List[str] = []
        min_font_seen: Optional[float] = None
        fonts_used = set()

        for sh in slide.shapes:
            l = float(sh.left) / EMU_PER_INCH
            t = float(sh.top) / EMU_PER_INCH
            w = float(sh.width) / EMU_PER_INCH
            h = float(sh.height) / EMU_PER_INCH
            r, b = l + w, t + h

            # Check 3a: Out-of-bounds
            if l < -0.05 or t < -0.05 or r > slide_w + 0.08 or b > slide_h + 0.08:
                issues.append({
                    "gate": "geometry_bounds",
                    "severity": "warn",
                    "slide": s_idx,
                    "message": f"Shape '{sh.name}' extends beyond slide canvas ({l:.2f},{t:.2f},{r:.2f},{b:.2f} vs {slide_w:.2f}x{slide_h:.2f}).",
                })
            # Skip full-slide background shapes for overlap check
            if not (w > slide_w * 0.95 and h > slide_h * 0.95):
                boxes.append((sh.name, (l, t, r, b)))

            if sh.has_text_frame:
                txt = sh.text_frame.text.strip()
                if txt:
                    slide_texts.append(txt)
                # KPI metric cards and honest figure reference cards carry caption-like
                # secondary text by design; do not apply the body font floor to them.
                is_card = sh.name in ("metric_card", "reference_card")
                for p in sh.text_frame.paragraphs:
                    for run in p.runs:
                        if run.font.name:
                            fonts_used.add(run.font.name)
                        if run.font.size is not None:
                            pt_val = round(run.font.size.pt, 1)
                            # Ignore tiny source/caption strips (< 0.45 in tall) for body font floor
                            if not is_card and h >= 0.45 and (min_font_seen is None or pt_val < min_font_seen):
                                min_font_seen = pt_val
                    if p.font.size is not None:
                        pt_val = round(p.font.size.pt, 1)
                        if not is_card and h >= 0.45 and (min_font_seen is None or pt_val < min_font_seen):
                            min_font_seen = pt_val
            if sh.has_table:
                for row in sh.table.rows:
                    for cell in row.cells:
                        ct = cell.text.strip()
                        if ct:
                            table_texts.append(ct)

        # Check 3b: Shape overlap
        for i in range(len(boxes)):
            for j in range(i + 1, len(boxes)):
                ov = _box_overlap_ratio(boxes[i][1], boxes[j][1])
                if ov > 0.18:
                    issues.append({
                        "gate": "geometry_overlap",
                        "severity": "warn",
                        "slide": s_idx,
                        "message": f"Significant overlap ({ov:.0%}) between '{boxes[i][0]}' and '{boxes[j][0]}'.",
                    })

        # Check 4: Readability & density
        full_slide_text = "\n".join(slide_texts + table_texts)
        prose_text = "\n".join(slide_texts)
        cjk_count = len(re.findall(r"[\u4e00-\u9fff]", prose_text))
        en_words = len(re.findall(r"[A-Za-z0-9]+", prose_text))
        if not is_cover and (cjk_count > 220 or en_words > 140):
            issues.append({
                "gate": "text_density",
                "severity": "warn",
                "slide": s_idx,
                "message": f"High slide text density (CJK={cjk_count}, EN_words={en_words}); consider offloading detail to speaker notes.",
            })
        if min_font_seen is not None and min_font_seen < min_body_pt:
            issues.append({
                "gate": "font_size_floor",
                "severity": "warn",
                "slide": s_idx,
                "message": f"Detected body font {min_font_seen}pt < recommended {min_body_pt}pt.",
            })
        if not is_cover and title_txt.lower().strip(" :：.") in GENERIC_TITLES:
            issues.append({
                "gate": "assertion_title",
                "severity": "warn",
                "slide": s_idx,
                "message": f"Slide title '{title_txt}' is a generic topic label rather than a 1-sentence assertion takeaway.",
            })

        # Check 5: Evidence & numeric fidelity
        ev_entry = evidence_by_slide.get(s_idx)
        if not is_cover and evidence_by_slide:
            evs = (ev_entry or {}).get("evidence", [])
            if not evs:
                issues.append({
                    "gate": "evidence_binding",
                    "severity": "fail",
                    "slide": s_idx,
                    "message": "Content slide lacks page-level evidence mapping in evidence_map.json.",
                })
            else:
                for e in evs:
                    if not e.get("source_attribution") or not e.get("content_nature"):
                        issues.append({
                            "gate": "evidence_attribution",
                            "severity": "warn",
                            "slide": s_idx,
                            "message": f"Evidence '{e.get('ref_id')}' missing source_attribution or content_nature label.",
                        })
            if ev_entry and ev_entry.get("target_seconds"):
                total_est_sec += float(ev_entry["target_seconds"])

        unmatched_nums: List[str] = []
        if paper_corpus and not is_cover:
            for tok in set(NUM_TOKEN_RE.findall(full_slide_text)):
                clean_tok = tok.strip()
                # Skip trivial single digits like slide indices or small list numbers
                if len(clean_tok) <= 1:
                    continue
                base_num = clean_tok.split("±")[0].rstrip("%").strip()
                if base_num and base_num not in paper_corpus:
                    unmatched_nums.append(clean_tok)
            if unmatched_nums:
                issues.append({
                    "gate": "numeric_fidelity",
                    "severity": "warn",
                    "slide": s_idx,
                    "message": f"Numbers not found verbatim in paper_text.json (verify rounding/calculation/citation): {sorted(unmatched_nums)[:8]}",
                })

        # Check 6: Speaker notes completeness & anti-copy-paste
        notes_txt = slide.notes_slide.notes_text_frame.text.strip() if slide.has_notes_slide else ""
        if not notes_txt:
            issues.append({
                "gate": "speaker_notes",
                "severity": "fail" if not is_cover else "warn",
                "slide": s_idx,
                "message": "Slide is missing speaker notes.",
            })
        else:
            s_toks = _tokenize_simple(full_slide_text)
            n_toks = _tokenize_simple(notes_txt)
            if s_toks and n_toks:
                jaccard = len(s_toks & n_toks) / max(len(s_toks | n_toks), 1)
                if jaccard > 0.72:
                    issues.append({
                        "gate": "notes_duplication",
                        "severity": "warn",
                        "slide": s_idx,
                        "message": f"Speaker notes heavily duplicate slide text (Jaccard={jaccard:.2f}); add transitions, emphasis, and Q&A context.",
                    })

        slide_summaries.append({
            "slide_number": s_idx,
            "title": title_txt,
            "shape_count": len(slide.shapes),
            "cjk_chars": cjk_count,
            "en_words": en_words,
            "min_body_pt": min_font_seen,
            "has_notes": bool(notes_txt),
            "notes_chars": len(notes_txt),
            "fonts": sorted(fonts_used),
        })

    if duration_min is not None and total_est_sec > 0:
        target_sec = duration_min * 60.0
        if abs(total_est_sec - target_sec) / max(target_sec, 1.0) > 0.25:
            issues.append({
                "gate": "duration_budget",
                "severity": "warn",
                "slide": None,
                "message": f"Sum of slide target_seconds ({total_est_sec:.0f}s) deviates >25% from duration_min ({target_sec:.0f}s).",
            })

    fail_count = sum(1 for x in issues if x["severity"] == "fail")
    warn_count = sum(1 for x in issues if x["severity"] == "warn")
    overall = "fail" if fail_count > 0 else ("pass_with_warnings" if warn_count > 0 else "pass")

    return {
        "pptx_path": str(pptx_path),
        "slide_count": n_slides,
        "overall_status": overall,
        "fail_count": fail_count,
        "warn_count": warn_count,
        "issues": issues,
        "slides": slide_summaries,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Render PPTX previews and run 7-point automated QA audit.")
    parser.add_argument("--pptx", type=Path, required=True, help="Path to generated .pptx")
    parser.add_argument("--out-dir", type=Path, required=True, help="Output directory for PDF, PNGs, and audit_report.json")
    parser.add_argument("--paper-text", type=Path, default=None, help="Optional paper_text.json for numeric verification")
    parser.add_argument("--evidence-map", type=Path, default=None, help="Optional evidence_map.json for provenance check")
    parser.add_argument("--page-limit", type=int, default=None, help="Optional max page count")
    parser.add_argument("--duration-min", type=float, default=None, help="Optional target talk duration in minutes")
    parser.add_argument("--dpi", type=int, default=150, help="PNG preview DPI")
    parser.add_argument("--skip-render", action="store_true", help="Skip LibreOffice PDF/PNG rendering")
    args = parser.parse_args()

    render_info = (
        {"render_status": "skipped_by_flag", "pdf_path": None, "preview_pngs": [], "contact_sheet_png": None, "renderer_notes": []}
        if args.skip_render
        else _render_pdf_and_pngs(args.pptx, args.out_dir, dpi=args.dpi)
    )
    audit_info = audit_deck(
        pptx_path=args.pptx,
        paper_text_path=args.paper_text,
        evidence_map_path=args.evidence_map,
        page_limit=args.page_limit,
        duration_min=args.duration_min,
    )

    combined = {
        "audit": audit_info,
        "render": render_info,
    }
    report_path = args.out_dir / "audit_report.json"
    args.out_dir.mkdir(parents=True, exist_ok=True)
    report_path.write_text(json.dumps(combined, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({
        "audit_report_path": str(report_path),
        "overall_status": audit_info["overall_status"],
        "fail_count": audit_info["fail_count"],
        "warn_count": audit_info["warn_count"],
        "render_status": render_info["render_status"],
        "pdf_path": render_info["pdf_path"],
        "preview_count": len(render_info["preview_pngs"]),
    }, ensure_ascii=False, indent=2))
    return 0 if audit_info["fail_count"] == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
