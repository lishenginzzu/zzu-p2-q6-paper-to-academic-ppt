#!/usr/bin/env python3
"""
build_deck.py - Deterministic, template-preserving academic PPTX compiler.

Compiles a structured `slide_plan.json` into a natively editable `.pptx`
presentation while strictly respecting an input template's Slide Master,
Slide Layouts, theme colors, fonts, and footer/slide-number safe zones.

Also emits:
- `evidence_map.json`: slide-by-slide paper provenance ledger
- `build_report.json`: geometry, layout, font, and fallback telemetry
"""

from __future__ import annotations

import argparse
import csv
import json
import re
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, PP_PLACEHOLDER
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

EMU_PER_INCH = 914400.0

# Minimum readable typography floors (points)
MIN_TITLE_PT = 20.0
MIN_BODY_PT = 14.0
MIN_TABLE_PT = 11.0
MIN_CAPTION_PT = 9.5

DEFAULT_PALETTE = {
    "primary": "#1B365D",      # Deep academic navy
    "accent": "#0072B2",       # Colorblind-safe blue
    "highlight": "#D55E00",    # Colorblind-safe vermilion
    "muted": "#4A5568",        # Slate gray
    "text": "#1A202C",         # Near-black
    "bg_tint": "#F4F7FA",      # Soft card fill
    "border": "#CBD5E0",       # Subtle hairline
    "white": "#FFFFFF",
    "this_paper_bg": "#EBF5FF",
    "prior_work_bg": "#F7FAFC",
}


def _hex_to_rgb(hex_str: str, fallback: str = "#1B365D") -> RGBColor:
    s = (hex_str or fallback).strip().lstrip("#")
    if len(s) != 6 or not re.fullmatch(r"[0-9A-Fa-f]{6}", s):
        s = fallback.lstrip("#")
    return RGBColor(int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16))


def _resolve_palette(template_profile: Optional[Dict[str, Any]], plan_theme: Optional[Dict[str, Any]]) -> Dict[str, str]:
    pal = dict(DEFAULT_PALETTE)
    if template_profile:
        tc = template_profile.get("theme", {}).get("colors", {})
        if tc.get("accent1"):
            pal["primary"] = tc["accent1"]
        if tc.get("accent2"):
            pal["accent"] = tc["accent2"]
        if tc.get("accent3"):
            pal["highlight"] = tc["accent3"]
        if tc.get("dk1"):
            pal["text"] = tc["dk1"]
    if plan_theme:
        for k, v in plan_theme.items():
            if isinstance(v, str) and v.startswith("#") and len(v) == 7:
                pal[k] = v
    return pal


def _choose_font(template_profile: Optional[Dict[str, Any]], language: str = "zh") -> str:
    if template_profile:
        fa = template_profile.get("font_audit", {})
        if language.lower().startswith("zh"):
            return fa.get("recommended_cjk_fallback") or "Noto Sans CJK SC"
        return fa.get("recommended_latin_fallback") or "DejaVu Sans"
    return "Noto Sans CJK SC" if language.lower().startswith("zh") else "DejaVu Sans"


def _clear_existing_slides(prs: Presentation) -> int:
    """Cleanly remove existing template sample slides while preserving Slide Master and Layouts."""
    removed = 0
    sldIdLst = prs.slides._sldIdLst
    for sldId in list(sldIdLst):
        rId = sldId.rId
        prs.part.drop_rel(rId)
        sldIdLst.remove(sldId)
        removed += 1
    return removed


def _pick_layout(
    prs: Presentation,
    template_profile: Optional[Dict[str, Any]],
    role: str,
    has_metrics_cards: bool = False,
) -> Tuple[Any, Dict[str, float]]:
    slide_w = float(prs.slide_width) / EMU_PER_INCH
    slide_h = float(prs.slide_height) / EMU_PER_INCH
    default_safe = {
        "left_in": 0.55,
        "top_in": round(slide_h * 0.19, 3),
        "width_in": round(slide_w - 1.1, 3),
        "height_in": round(slide_h * 0.72, 3),
    }

    idx: Optional[int] = None
    if template_profile:
        recs = template_profile.get("role_recommendations", {})
        if role == "title_slide":
            idx = recs.get("title_slide")
        elif role in ("two_column_compare", "summary_limitations") and recs.get("two_content") is not None:
            idx = recs.get("two_content")
        elif role == "assertion_bullets_metrics" and not has_metrics_cards and recs.get("title_and_content") is not None:
            idx = recs.get("title_and_content")
        else:
            idx = recs.get("title_only") if recs.get("title_only") is not None else recs.get("title_and_content")
        if idx is None:
            idx = recs.get("blank")

    if idx is None or idx >= len(prs.slide_layouts):
        if role == "title_slide":
            idx = 0
        else:
            idx = min(5, len(prs.slide_layouts) - 1) if len(prs.slide_layouts) > 5 else min(1, len(prs.slide_layouts) - 1)

    layout = prs.slide_layouts[idx]
    safe_box = dict(default_safe)
    if template_profile:
        for linfo in template_profile.get("layouts", []):
            if linfo["layout_idx"] == idx and linfo.get("safe_content_box"):
                safe_box = dict(linfo["safe_content_box"])
                break
    return layout, safe_box


def _get_native_body_placeholders(slide: Any) -> List[Any]:
    """Return non-title, non-footer body/object placeholders sorted left-to-right."""
    bodies = []
    for ph in slide.placeholders:
        ph_type = ph.placeholder_format.type
        if ph_type in (PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT) and ph.has_text_frame:
            bodies.append(ph)
    bodies.sort(key=lambda s: (int(s.left), int(s.top)))
    return bodies


def _fill_native_placeholder(
    ph: Any,
    bullets: List[str],
    font_name: str,
    palette: Dict[str, str],
    header: Optional[str] = None,
) -> None:
    tf = ph.text_frame
    tf.clear()
    tf.word_wrap = True
    total_chars = sum(len(b) for b in bullets) + (len(header) if header else 0)
    body_pt = 16.0 if total_chars < 160 else (15.0 if total_chars < 260 else MIN_BODY_PT)
    first = True
    if header:
        p = tf.paragraphs[0]
        first = False
        p.text = header
        p.font.name = font_name
        p.font.size = Pt(max(body_pt + 1.0, 15.5))
        p.font.bold = True
        p.font.color.rgb = _hex_to_rgb(palette["primary"])
        p.space_after = Pt(8)
    for b in bullets:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        clean_b = b.strip()
        if not clean_b.startswith(("•", "-", "▪", "▸")):
            clean_b = f"▪  {clean_b}"
        p.text = clean_b
        p.font.name = font_name
        p.font.size = Pt(body_pt)
        p.font.color.rgb = _hex_to_rgb(palette["text"])
        p.space_after = Pt(8)


def _remove_empty_body_placeholders(slide: Any) -> None:
    """Remove unused non-title, non-footer placeholders so no 'Click to add text' boxes remain."""
    keep_types = {
        PP_PLACEHOLDER.TITLE,
        PP_PLACEHOLDER.CENTER_TITLE,
        PP_PLACEHOLDER.DATE,
        PP_PLACEHOLDER.SLIDE_NUMBER,
        PP_PLACEHOLDER.FOOTER,
        PP_PLACEHOLDER.HEADER,
    }
    for ph in list(slide.placeholders):
        if ph.placeholder_format.type in keep_types:
            continue
        if ph.has_text_frame and not ph.text_frame.text.strip():
            sp = ph._element
            sp.getparent().remove(sp)


def _set_title(slide: Any, title_text: str, font_name: str, color_hex: str, slide_w: float, is_cover: bool = False) -> float:
    """Populate native title placeholder (or create safe title box) and return bottom_in."""
    title_shape = slide.shapes.title
    # Adjust font size gently for long assertion titles while obeying MIN_TITLE_PT
    char_len = len(title_text)
    if is_cover:
        font_pt = 32.0 if char_len <= 42 else (28.0 if char_len <= 68 else 24.0)
    else:
        font_pt = 23.0 if char_len <= 32 else (21.0 if char_len <= 52 else MIN_TITLE_PT)

    if title_shape is not None and title_shape.has_text_frame:
        tf = title_shape.text_frame
        tf.clear()
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = title_text
        p.font.name = font_name
        p.font.size = Pt(font_pt)
        p.font.bold = True
        p.font.color.rgb = _hex_to_rgb(color_hex)
        bottom_in = (float(title_shape.top) + float(title_shape.height)) / EMU_PER_INCH
        return round(min(bottom_in, 1.55 if not is_cover else 3.8), 3)

    tb = slide.shapes.add_textbox(Inches(0.55), Inches(0.32), Inches(slide_w - 1.1), Inches(0.95))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = title_text
    p.font.name = font_name
    p.font.size = Pt(font_pt)
    p.font.bold = True
    p.font.color.rgb = _hex_to_rgb(color_hex)
    return 1.32


def _add_source_footer_badge(
    slide: Any,
    evidence: List[Dict[str, Any]],
    left_in: float,
    top_in: float,
    width_in: float,
    font_name: str,
    palette: Dict[str, str],
) -> None:
    """Add compact bottom-left evidence & attribution strip inside safe area."""
    if not evidence:
        return
    parts: List[str] = []
    for ev in evidence[:4]:
        ref = ev.get("ref_id", "")
        page = ev.get("page")
        attr = ev.get("source_attribution", "")
        nature = ev.get("content_nature", "")
        attr_tag = {
            "this_paper": "This Paper",
            "prior_work": "Prior Work",
            "mixed_comparison": "This Paper vs. Prior Work",
        }.get(attr, attr)
        nature_tag = {
            "empirical_data": "Empirical Data",
            "schematic_illustration": "Schematic / Method",
            "theoretical_derivation": "Derivation",
            "protocol_setup": "Protocol",
            "limitation_scope": "Scope / Limitation",
        }.get(nature, nature)
        loc = f"{ref} (p.{page})" if page else ref
        meta = " · ".join(x for x in (loc, nature_tag, attr_tag) if x)
        if meta:
            parts.append(meta)
    badge_text = "Source: " + "  |  ".join(parts)

    tb = slide.shapes.add_textbox(Inches(left_in), Inches(top_in), Inches(width_in), Inches(0.32))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    p = tf.paragraphs[0]
    p.text = badge_text[:180]
    p.font.name = font_name
    p.font.size = Pt(MIN_CAPTION_PT)
    p.font.italic = True
    p.font.color.rgb = _hex_to_rgb(palette["muted"])


def _add_bullets_box(
    slide: Any,
    bullets: List[str],
    left_in: float,
    top_in: float,
    width_in: float,
    height_in: float,
    font_name: str,
    palette: Dict[str, str],
    header: Optional[str] = None,
    fill_hex: Optional[str] = None,
) -> None:
    if fill_hex:
        bg = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(left_in),
            Inches(top_in),
            Inches(width_in),
            Inches(height_in),
        )
        bg.fill.solid()
        bg.fill.fore_color.rgb = _hex_to_rgb(fill_hex)
        bg.line.color.rgb = _hex_to_rgb(palette["border"])
        bg.line.width = Pt(0.75)
        tf = bg.text_frame
    else:
        tb = slide.shapes.add_textbox(Inches(left_in), Inches(top_in), Inches(width_in), Inches(height_in))
        tf = tb.text_frame

    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    tf.margin_left = Inches(0.14)
    tf.margin_right = Inches(0.12)
    tf.margin_top = Inches(0.10)
    tf.margin_bottom = Inches(0.08)

    # Adapt font size based on total text volume while never dropping below MIN_BODY_PT
    total_chars = sum(len(b) for b in bullets) + (len(header) if header else 0)
    body_pt = 16.0 if total_chars < 160 else (15.0 if total_chars < 260 else MIN_BODY_PT)

    first = True
    if header:
        p = tf.paragraphs[0]
        first = False
        p.text = header
        p.font.name = font_name
        p.font.size = Pt(max(body_pt + 1.0, 15.5))
        p.font.bold = True
        p.font.color.rgb = _hex_to_rgb(palette["primary"])
        p.space_after = Pt(8)

    for b in bullets:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        clean_b = b.strip()
        if not clean_b.startswith(("•", "-", "▪", "▸")):
            clean_b = f"▪  {clean_b}"
        p.text = clean_b
        p.font.name = font_name
        p.font.size = Pt(body_pt)
        p.font.color.rgb = _hex_to_rgb(palette["text"])
        p.space_after = Pt(8)


def _get_image_aspect(img_path: Path) -> Optional[float]:
    try:
        from PIL import Image  # type: ignore
        with Image.open(img_path) as im:
            w, h = im.size
            if w > 0 and h > 0:
                return w / h
    except Exception:
        pass
    return None


def _extract_inline_pdf_region(
    pdf_region: Dict[str, Any],
    crop_dir: Path,
    slide_num: int,
    ref_id: str,
    base_dir: Optional[Path],
) -> Optional[Path]:
    """Crop a PDF figure region directly via PyMuPDF (supports bbox_norm 0..1 or bbox_pt)."""
    raw_pdf = pdf_region.get("pdf_path") or ""
    if not raw_pdf:
        return None
    pdf_path = Path(raw_pdf)
    if not pdf_path.is_absolute() and base_dir is not None:
        pdf_path = (base_dir / pdf_path).resolve()
    if not pdf_path.exists():
        return None
    try:
        try:
            import pymupdf as fitz_mod  # type: ignore
        except ImportError:
            import fitz as fitz_mod  # type: ignore
        page_num = int(pdf_region.get("page", 1))
        dpi = int(pdf_region.get("dpi", 220))
        with fitz_mod.open(str(pdf_path)) as doc:
            page = doc[page_num - 1]
            r = page.rect
            if "bbox_norm" in pdf_region and len(pdf_region["bbox_norm"]) == 4:
                x0, y0, x1, y1 = [float(v) for v in pdf_region["bbox_norm"]]
                clip = fitz_mod.Rect(r.x0 + x0 * r.width, r.y0 + y0 * r.height, r.x0 + x1 * r.width, r.y0 + y1 * r.height)
            elif "bbox_pt" in pdf_region and len(pdf_region["bbox_pt"]) == 4:
                x0, y0, x1, y1 = [float(v) for v in pdf_region["bbox_pt"]]
                clip = fitz_mod.Rect(x0, y0, x1, y1)
            elif "bbox" in pdf_region and len(pdf_region["bbox"]) == 4:
                vals = [float(v) for v in pdf_region["bbox"]]
                if max(vals) <= 1.05:
                    clip = fitz_mod.Rect(r.x0 + vals[0] * r.width, r.y0 + vals[1] * r.height, r.x0 + vals[2] * r.width, r.y0 + vals[3] * r.height)
                else:
                    clip = fitz_mod.Rect(*vals)
            else:
                return None
            pix = page.get_pixmap(clip=clip, dpi=dpi)
            crop_dir.mkdir(parents=True, exist_ok=True)
            safe_ref = re.sub(r"[^A-Za-z0-9_-]+", "_", ref_id or "fig").strip("_") or "fig"
            out_img = crop_dir / f"s{slide_num:02d}_p{page_num:02d}_{safe_ref}.png"
            pix.save(str(out_img))
            return out_img
    except Exception:
        return None


def _place_figure_or_fallback(
    slide: Any,
    fig_spec: Dict[str, Any],
    left_in: float,
    top_in: float,
    width_in: float,
    height_in: float,
    font_name: str,
    palette: Dict[str, str],
    base_dir: Optional[Path],
    fallbacks_log: List[Dict[str, Any]],
    slide_num: int,
    crop_dir: Optional[Path] = None,
) -> None:
    caption = fig_spec.get("caption", "")
    cap_h = 0.36 if caption else 0.0
    img_box_h = max(height_in - cap_h - 0.06, 0.8)

    raw_path = fig_spec.get("image_path") or ""
    img_path: Optional[Path] = None
    if raw_path:
        p = Path(raw_path)
        if not p.is_absolute() and base_dir is not None:
            p = (base_dir / p).resolve()
        if p.exists() and p.is_file():
            img_path = p

    # Inline PDF region cropping when no pre-extracted image_path is provided
    if img_path is None and isinstance(fig_spec.get("pdf_region"), dict) and crop_dir is not None:
        img_path = _extract_inline_pdf_region(
            fig_spec["pdf_region"], crop_dir, slide_num, fig_spec.get("ref_id", "fig"), base_dir
        )

    if img_path is not None:
        aspect = _get_image_aspect(img_path)
        if aspect:
            box_aspect = width_in / img_box_h
            if aspect > box_aspect:
                fit_w = width_in
                fit_h = width_in / aspect
            else:
                fit_h = img_box_h
                fit_w = img_box_h * aspect
            off_x = left_in + (width_in - fit_w) / 2.0
            off_y = top_in + (img_box_h - fit_h) / 2.0
            slide.shapes.add_picture(str(img_path), Inches(off_x), Inches(off_y), width=Inches(fit_w), height=Inches(fit_h))
        else:
            slide.shapes.add_picture(str(img_path), Inches(left_in), Inches(top_in), width=Inches(width_in))
    else:
        # Honest visual placeholder box when figure extraction failed or image is unavailable
        fallbacks_log.append({
            "slide": slide_num,
            "ref_id": fig_spec.get("ref_id", "unknown"),
            "requested_path": raw_path,
            "reason": "Figure image missing or extraction unavailable; rendered structured reference card.",
        })
        card = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            Inches(left_in),
            Inches(top_in),
            Inches(width_in),
            Inches(img_box_h),
        )
        card.name = "reference_card"
        card.fill.solid()
        card.fill.fore_color.rgb = _hex_to_rgb(palette["bg_tint"])
        card.line.color.rgb = _hex_to_rgb(palette["accent"])
        card.line.width = Pt(1.25)
        tf = card.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = Inches(0.18)
        tf.margin_right = Inches(0.18)
        p1 = tf.paragraphs[0]
        p1.alignment = PP_ALIGN.CENTER
        p1.text = f"[{fig_spec.get('ref_id', 'Figure')} — {fig_spec.get('nature_label', 'Visual Reference')}]"
        p1.font.name = font_name
        p1.font.size = Pt(14)
        p1.font.bold = True
        p1.font.color.rgb = _hex_to_rgb(palette["primary"])
        p2 = tf.add_paragraph()
        p2.alignment = PP_ALIGN.CENTER
        p2.text = fig_spec.get("fallback_summary") or caption or "Refer to source paper figure (raster extraction unavailable)."
        p2.font.name = font_name
        p2.font.size = Pt(12)
        p2.font.color.rgb = _hex_to_rgb(palette["muted"])

    if caption:
        ctb = slide.shapes.add_textbox(
            Inches(left_in),
            Inches(top_in + img_box_h + 0.04),
            Inches(width_in),
            Inches(cap_h),
        )
        ctf = ctb.text_frame
        ctf.word_wrap = True
        cp = ctf.paragraphs[0]
        cp.alignment = PP_ALIGN.CENTER
        cp.text = caption[:150]
        cp.font.name = font_name
        cp.font.size = Pt(10.5)
        cp.font.color.rgb = _hex_to_rgb(palette["muted"])


def _add_native_table(
    slide: Any,
    table_spec: Dict[str, Any],
    left_in: float,
    top_in: float,
    width_in: float,
    height_in: float,
    font_name: str,
    palette: Dict[str, str],
) -> None:
    headers: List[str] = table_spec.get("headers", [])
    rows: List[List[Any]] = table_spec.get("rows", [])
    highlight_rows = set(table_spec.get("highlight_row_indices", []))
    if not headers or not rows:
        return

    n_rows = len(rows) + 1
    n_cols = len(headers)
    # Keep row height compact and readable
    target_h = min(height_in, max(1.4, n_rows * 0.48))
    tbl_shape = slide.shapes.add_table(n_rows, n_cols, Inches(left_in), Inches(top_in), Inches(width_in), Inches(target_h))
    tbl = tbl_shape.table

    font_pt = 12.5 if (n_rows <= 6 and n_cols <= 5) else MIN_TABLE_PT

    # Header row
    for c_idx, h_text in enumerate(headers):
        cell = tbl.cell(0, c_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = _hex_to_rgb(palette["primary"])
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = cell.text_frame.paragraphs[0]
        p.text = str(h_text)
        p.font.name = font_name
        p.font.size = Pt(font_pt)
        p.font.bold = True
        p.font.color.rgb = _hex_to_rgb(palette["white"])
        p.alignment = PP_ALIGN.CENTER if c_idx > 0 else PP_ALIGN.LEFT

    # Data rows
    for r_idx, row in enumerate(rows):
        is_hl = r_idx in highlight_rows
        row_bg = palette["this_paper_bg"] if is_hl else (palette["bg_tint"] if r_idx % 2 == 1 else palette["white"])
        for c_idx in range(n_cols):
            val = str(row[c_idx]) if c_idx < len(row) else ""
            cell = tbl.cell(r_idx + 1, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = _hex_to_rgb(row_bg)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.text = val
            p.font.name = font_name
            p.font.size = Pt(font_pt)
            p.font.bold = is_hl
            p.font.color.rgb = _hex_to_rgb(palette["primary"] if is_hl else palette["text"])
            p.alignment = PP_ALIGN.CENTER if c_idx > 0 else PP_ALIGN.LEFT


def _format_speaker_notes(notes_spec: Any) -> str:
    if isinstance(notes_spec, str):
        return notes_spec.strip()
    if not isinstance(notes_spec, dict):
        return ""
    lines: List[str] = []
    if notes_spec.get("target_seconds"):
        lines.append(f"[Pacing] ~{notes_spec['target_seconds']}s")
    if notes_spec.get("opening_transition"):
        lines.append(f"[Transition] {notes_spec['opening_transition']}")
    if notes_spec.get("key_emphasis"):
        lines.append(f"[Key Emphasis] {notes_spec['key_emphasis']}")
    if notes_spec.get("methodology_or_data_context"):
        lines.append(f"[Context & Conditions] {notes_spec['methodology_or_data_context']}")
    if notes_spec.get("qa_backup"):
        lines.append(f"[Q&A Backup] {notes_spec['qa_backup']}")
    if notes_spec.get("closing_bridge"):
        lines.append(f"[Bridge to Next] {notes_spec['closing_bridge']}")
    return "\n".join(lines)


def _write_evidence_csv(evidence_map: List[Dict[str, Any]], csv_path: Path) -> None:
    csv_path.parent.mkdir(parents=True, exist_ok=True)
    fieldnames = [
        "slide_number",
        "role",
        "title_assertion",
        "ref_id",
        "page",
        "source_attribution",
        "content_nature",
        "support",
        "verbatim",
        "target_seconds",
        "uncertainties",
    ]
    with csv_path.open("w", encoding="utf-8", newline="") as fh:
        writer = csv.DictWriter(fh, fieldnames=fieldnames)
        writer.writeheader()
        for slide in evidence_map:
            evs = slide.get("evidence") or [{}]
            unc_str = "; ".join(slide.get("uncertainties") or [])
            for ev in evs:
                writer.writerow({
                    "slide_number": slide.get("slide_number"),
                    "role": slide.get("role", ""),
                    "title_assertion": slide.get("title_assertion", ""),
                    "ref_id": ev.get("ref_id", ""),
                    "page": ev.get("page", ""),
                    "source_attribution": ev.get("source_attribution", ""),
                    "content_nature": ev.get("content_nature", ""),
                    "support": ev.get("support", ""),
                    "verbatim": ev.get("verbatim", ""),
                    "target_seconds": slide.get("target_seconds", ""),
                    "uncertainties": unc_str,
                })


def build_deck(
    plan_path: Path,
    out_pptx: Path,
    template_path: Optional[Path] = None,
    template_profile_path: Optional[Path] = None,
    clear_existing: bool = True,
    evidence_map_out: Optional[Path] = None,
    evidence_csv_out: Optional[Path] = None,
    build_report_out: Optional[Path] = None,
) -> Dict[str, Any]:
    plan = json.loads(plan_path.read_text(encoding="utf-8"))
    template_profile = (
        json.loads(template_profile_path.read_text(encoding="utf-8"))
        if template_profile_path and template_profile_path.exists()
        else None
    )

    if template_path and template_path.exists():
        prs = Presentation(str(template_path))
        removed_existing = _clear_existing_slides(prs) if clear_existing else 0
    else:
        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
        removed_existing = 0

    slide_w = float(prs.slide_width) / EMU_PER_INCH
    slide_h = float(prs.slide_height) / EMU_PER_INCH
    meta = plan.get("metadata", {})
    language = meta.get("language", "zh")
    palette = _resolve_palette(template_profile, meta.get("theme_overrides"))
    font_name = meta.get("font_override") or _choose_font(template_profile, language)
    base_dir = plan_path.parent

    slides_spec: List[Dict[str, Any]] = plan.get("slides", [])
    evidence_map: List[Dict[str, Any]] = []
    fallbacks_log: List[Dict[str, Any]] = []
    slide_build_stats: List[Dict[str, Any]] = []
    crop_dir = out_pptx.parent / "_inline_crops"

    for s_idx, s_spec in enumerate(slides_spec, start=1):
        layout_type = s_spec.get("layout", "assertion_bullets_metrics")
        has_metrics = bool(s_spec.get("metrics_cards"))
        layout, safe_box = _pick_layout(prs, template_profile, layout_type, has_metrics_cards=has_metrics)
        slide = prs.slides.add_slide(layout)

        title_text = s_spec.get("title", f"Slide {s_idx}")
        evidence = s_spec.get("evidence", [])
        is_cover = layout_type == "title_slide"
        placeholder_binding = "native_placeholder" if is_cover else "safe_box_subdivision"

        if is_cover:
            _set_title(slide, title_text, font_name, palette["primary"], slide_w, is_cover=True)
            subtitle_text = s_spec.get("subtitle", "")
            meta_line = s_spec.get("meta_line", "")
            # Populate subtitle placeholder if present
            sub_ph = None
            for ph in slide.placeholders:
                if int(ph.placeholder_format.type) in (2, 4):
                    sub_ph = ph
                    break
            full_sub = "\n".join(x for x in (subtitle_text, meta_line) if x)
            if sub_ph is not None and sub_ph.has_text_frame:
                tf = sub_ph.text_frame
                tf.clear()
                tf.word_wrap = True
                p = tf.paragraphs[0]
                p.text = full_sub
                p.font.name = font_name
                p.font.size = Pt(16)
                p.font.color.rgb = _hex_to_rgb(palette["muted"])
            elif full_sub:
                tb = slide.shapes.add_textbox(Inches(0.8), Inches(3.9), Inches(slide_w - 1.6), Inches(1.8))
                tf = tb.text_frame
                tf.word_wrap = True
                p = tf.paragraphs[0]
                p.text = full_sub
                p.font.name = font_name
                p.font.size = Pt(16)
                p.font.color.rgb = _hex_to_rgb(palette["muted"])
            _remove_empty_body_placeholders(slide)
        else:
            title_bottom = _set_title(slide, title_text, font_name, palette["primary"], slide_w, is_cover=False)
            native_bodies = _get_native_body_placeholders(slide)

            # Safe content coordinates (strictly below title and above footer/source strip)
            c_left = max(safe_box["left_in"], 0.5)
            c_top = max(safe_box["top_in"], title_bottom + 0.10)
            c_width = min(safe_box["width_in"], slide_w - c_left - 0.5)
            source_strip_h = 0.34 if evidence else 0.0
            c_bottom = min(safe_box["top_in"] + safe_box["height_in"], slide_h - 0.42)
            c_height = max(c_bottom - c_top - source_strip_h - 0.06, 2.0)

            if layout_type == "assertion_figure_split":
                _remove_empty_body_placeholders(slide)
                fig_spec = s_spec.get("figure", {})
                bullets = s_spec.get("bullets", [])
                fig_pos = s_spec.get("figure_position", "left")
                fig_w = round(c_width * 0.56, 3)
                gap = 0.25
                txt_w = round(c_width - fig_w - gap, 3)
                if fig_pos == "right":
                    _add_bullets_box(slide, bullets, c_left, c_top, txt_w, c_height, font_name, palette, header=s_spec.get("panel_header"), fill_hex=palette["bg_tint"])
                    _place_figure_or_fallback(slide, fig_spec, c_left + txt_w + gap, c_top, fig_w, c_height, font_name, palette, base_dir, fallbacks_log, s_idx, crop_dir=crop_dir)
                else:
                    _place_figure_or_fallback(slide, fig_spec, c_left, c_top, fig_w, c_height, font_name, palette, base_dir, fallbacks_log, s_idx, crop_dir=crop_dir)
                    _add_bullets_box(slide, bullets, c_left + fig_w + gap, c_top, txt_w, c_height, font_name, palette, header=s_spec.get("panel_header"), fill_hex=palette["bg_tint"])

            elif layout_type == "assertion_table":
                _remove_empty_body_placeholders(slide)
                table_spec = s_spec.get("table", {})
                bullets = s_spec.get("bullets", [])
                tbl_h = round(c_height * (0.64 if bullets else 0.92), 3)
                _add_native_table(slide, table_spec, c_left, c_top, c_width, tbl_h, font_name, palette)
                if bullets:
                    _add_bullets_box(slide, bullets, c_left, c_top + tbl_h + 0.14, c_width, c_height - tbl_h - 0.14, font_name, palette, fill_hex=palette["bg_tint"])

            elif layout_type in ("two_column_compare", "summary_limitations"):
                left_col = s_spec.get("left_column", {})
                right_col = s_spec.get("right_column", {})
                if len(native_bodies) >= 2:
                    _fill_native_placeholder(native_bodies[0], left_col.get("bullets", []), font_name, palette, header=left_col.get("header", ""))
                    _fill_native_placeholder(native_bodies[1], right_col.get("bullets", []), font_name, palette, header=right_col.get("header", ""))
                    _remove_empty_body_placeholders(slide)
                    placeholder_binding = "native_two_column_placeholder"
                else:
                    _remove_empty_body_placeholders(slide)
                    gap = 0.28
                    col_w = round((c_width - gap) / 2.0, 3)
                    _add_bullets_box(
                        slide,
                        left_col.get("bullets", []),
                        c_left,
                        c_top,
                        col_w,
                        c_height,
                        font_name,
                        palette,
                        header=left_col.get("header", ""),
                        fill_hex=palette["prior_work_bg"],
                    )
                    _add_bullets_box(
                        slide,
                        right_col.get("bullets", []),
                        c_left + col_w + gap,
                        c_top,
                        col_w,
                        c_height,
                        font_name,
                        palette,
                        header=right_col.get("header", ""),
                        fill_hex=palette["this_paper_bg"],
                    )

            elif layout_type == "multi_figure_grid":
                _remove_empty_body_placeholders(slide)
                figs: List[Dict[str, Any]] = s_spec.get("figures", [])[:3]
                bullets = s_spec.get("bullets", [])
                fig_row_h = round(c_height * (0.66 if bullets else 0.94), 3)
                n_figs = max(len(figs), 1)
                gap = 0.22
                each_w = round((c_width - gap * (n_figs - 1)) / n_figs, 3)
                for f_i, f_spec in enumerate(figs):
                    _place_figure_or_fallback(
                        slide,
                        f_spec,
                        c_left + f_i * (each_w + gap),
                        c_top,
                        each_w,
                        fig_row_h,
                        font_name,
                        palette,
                        base_dir,
                        fallbacks_log,
                        s_idx,
                        crop_dir=crop_dir,
                    )
                if bullets:
                    _add_bullets_box(slide, bullets, c_left, c_top + fig_row_h + 0.14, c_width, c_height - fig_row_h - 0.14, font_name, palette, fill_hex=palette["bg_tint"])

            else:
                # Default: assertion_bullets_metrics
                metrics_cards: List[Dict[str, str]] = s_spec.get("metrics_cards", [])[:4]
                bullets = s_spec.get("bullets", [])
                if not metrics_cards and len(native_bodies) == 1:
                    _fill_native_placeholder(native_bodies[0], bullets, font_name, palette, header=s_spec.get("panel_header"))
                    _remove_empty_body_placeholders(slide)
                    placeholder_binding = "native_body_placeholder"
                else:
                    _remove_empty_body_placeholders(slide)
                    cur_top = c_top
                    if metrics_cards:
                        card_h = 1.12
                        gap = 0.20
                        card_w = round((c_width - gap * (len(metrics_cards) - 1)) / len(metrics_cards), 3)
                        for m_i, mc in enumerate(metrics_cards):
                            card = slide.shapes.add_shape(
                                MSO_SHAPE.ROUNDED_RECTANGLE,
                                Inches(c_left + m_i * (card_w + gap)),
                                Inches(cur_top),
                                Inches(card_w),
                                Inches(card_h),
                            )
                            card.name = "metric_card"
                            card.fill.solid()
                            card.fill.fore_color.rgb = _hex_to_rgb(palette["this_paper_bg"])
                            card.line.color.rgb = _hex_to_rgb(palette["accent"])
                            card.line.width = Pt(1.0)
                            tf = card.text_frame
                            tf.word_wrap = True
                            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
                            p_val = tf.paragraphs[0]
                            p_val.alignment = PP_ALIGN.CENTER
                            p_val.text = str(mc.get("value", ""))
                            p_val.font.name = font_name
                            p_val.font.size = Pt(20)
                            p_val.font.bold = True
                            p_val.font.color.rgb = _hex_to_rgb(palette["primary"])
                            p_lbl = tf.add_paragraph()
                            p_lbl.alignment = PP_ALIGN.CENTER
                            p_lbl.text = str(mc.get("label", ""))
                            p_lbl.font.name = font_name
                            p_lbl.font.size = Pt(11.5)
                            p_lbl.font.color.rgb = _hex_to_rgb(palette["muted"])
                        cur_top += card_h + 0.18
                    rem_h = max(c_height - (cur_top - c_top), 1.2)
                    _add_bullets_box(slide, bullets, c_left, cur_top, c_width, rem_h, font_name, palette, header=s_spec.get("panel_header"), fill_hex=palette["bg_tint"])

            if evidence:
                _add_source_footer_badge(slide, evidence, c_left, c_top + c_height + 0.05, c_width, font_name, palette)

        # Inject structured speaker notes
        notes_text = _format_speaker_notes(s_spec.get("speaker_notes"))
        if notes_text:
            notes_slide = slide.notes_slide
            notes_slide.notes_text_frame.text = notes_text

        evidence_map.append({
            "slide_number": s_idx,
            "role": s_spec.get("storyline_role", layout_type),
            "title_assertion": title_text,
            "target_seconds": (s_spec.get("speaker_notes") or {}).get("target_seconds") if isinstance(s_spec.get("speaker_notes"), dict) else None,
            "evidence": evidence,
            "uncertainties": s_spec.get("uncertainties", []),
        })
        slide_build_stats.append({
            "slide_number": s_idx,
            "layout_type": layout_type,
            "template_layout_used": layout.name,
            "placeholder_binding": placeholder_binding,
            "shape_count": len(slide.shapes),
            "has_notes": bool(notes_text),
            "evidence_count": len(evidence),
        })

    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_pptx))

    if evidence_map_out:
        evidence_map_out.parent.mkdir(parents=True, exist_ok=True)
        evidence_map_out.write_text(json.dumps({
            "deck_path": str(out_pptx),
            "paper_title": meta.get("paper_title", ""),
            "audience": meta.get("audience", ""),
            "duration_min": meta.get("duration_min"),
            "slide_count": len(slides_spec),
            "slides": evidence_map,
        }, ensure_ascii=False, indent=2), encoding="utf-8")

    if evidence_csv_out:
        _write_evidence_csv(evidence_map, evidence_csv_out)

    report = {
        "out_pptx": str(out_pptx),
        "template_used": str(template_path) if template_path else "fallback_academic_16x9",
        "existing_slides_cleared": removed_existing,
        "slide_count": len(slides_spec),
        "font_used": font_name,
        "palette_used": palette,
        "evidence_csv_path": str(evidence_csv_out) if evidence_csv_out else None,
        "figure_fallbacks": fallbacks_log,
        "slides": slide_build_stats,
    }
    if build_report_out:
        build_report_out.parent.mkdir(parents=True, exist_ok=True)
        build_report_out.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    return report


def main() -> int:
    parser = argparse.ArgumentParser(description="Compile slide_plan.json into a template-compliant editable PPTX.")
    parser.add_argument("--plan", type=Path, required=True, help="Path to slide_plan.json")
    parser.add_argument("--out", type=Path, required=True, help="Output .pptx path")
    parser.add_argument("--template", type=Path, default=None, help="Optional template or starter .pptx")
    parser.add_argument("--template-profile", type=Path, default=None, help="Optional template_profile.json")
    parser.add_argument("--keep-existing", action="store_true", help="Keep existing slides in starter deck instead of clearing")
    parser.add_argument("--evidence-map-out", type=Path, default=None, help="Output path for evidence_map.json")
    parser.add_argument("--evidence-csv-out", type=Path, default=None, help="Output path for reviewer-friendly evidence_matrix.csv")
    parser.add_argument("--build-report-out", type=Path, default=None, help="Output path for build_report.json")
    args = parser.parse_args()

    res = build_deck(
        plan_path=args.plan,
        out_pptx=args.out,
        template_path=args.template,
        template_profile_path=args.template_profile,
        clear_existing=not args.keep_existing,
        evidence_map_out=args.evidence_map_out,
        evidence_csv_out=args.evidence_csv_out,
        build_report_out=args.build_report_out,
    )
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
