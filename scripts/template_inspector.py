#!/usr/bin/env python3
"""
template_inspector.py - PPTX/POTX template and starter-deck forensics.

Inspects slide master, slide layouts, placeholder geometry, theme colors/fonts,
existing slides (for starter-deck editing), and system-installed fonts (fc-list)
so build_deck.py strictly respects template constraints without overriding masters
or colliding with footers/slide numbers.
"""

from __future__ import annotations

import argparse
import json
import shutil
import subprocess
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional

EMU_PER_INCH = 914400.0


def _ph_type_name(ph_type: Any) -> str:
    return getattr(ph_type, "name", str(ph_type))


def _emu_to_in(val: Optional[int]) -> float:
    if val is None:
        return 0.0
    return round(float(val) / EMU_PER_INCH, 3)


def _detect_system_fonts() -> List[str]:
    fc_list = shutil.which("fc-list")
    if not fc_list:
        return []
    try:
        proc = subprocess.run(
            [fc_list, ":", "family"],
            capture_output=True,
            text=True,
            timeout=10,
            check=False,
        )
        if proc.returncode != 0:
            return []
        families = set()
        for line in proc.stdout.splitlines():
            for part in line.split(","):
                name = part.strip()
                if name:
                    families.add(name)
        return sorted(families)
    except Exception:
        return []


def _extract_theme_from_zip(pptx_path: Path) -> Dict[str, Any]:
    theme_info: Dict[str, Any] = {"colors": {}, "fonts": {}}
    try:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            theme_files = [n for n in zf.namelist() if n.startswith("ppt/theme/theme") and n.endswith(".xml")]
            if not theme_files:
                return theme_info
            root = ET.fromstring(zf.read(sorted(theme_files)[0]))
            ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
            clr = root.find(".//a:clrScheme", ns)
            if clr is not None:
                for child in clr:
                    tag = child.tag.split("}")[-1]
                    srgb = child.find("a:srgbClr", ns)
                    sys_clr = child.find("a:sysClr", ns)
                    if srgb is not None and "val" in srgb.attrib:
                        theme_info["colors"][tag] = "#" + srgb.attrib["val"]
                    elif sys_clr is not None:
                        val = sys_clr.attrib.get("lastClr") or sys_clr.attrib.get("val", "")
                        if len(val) == 6:
                            theme_info["colors"][tag] = "#" + val

            font_scheme = root.find(".//a:fontScheme", ns)
            if font_scheme is not None:
                for kind in ("majorFont", "minorFont"):
                    node = font_scheme.find(f"a:{kind}", ns)
                    if node is not None:
                        latin = node.find("a:latin", ns)
                        ea = node.find("a:ea", ns)
                        theme_info["fonts"][kind] = {
                            "latin": latin.attrib.get("typeface", "") if latin is not None else "",
                            "ea": ea.attrib.get("typeface", "") if ea is not None else "",
                        }
    except Exception as exc:
        theme_info["parse_warning"] = str(exc)
    return theme_info


def _choose_safe_fonts(theme_fonts: Dict[str, Any], installed_fonts: List[str]) -> Dict[str, Any]:
    installed_lower = {f.lower(): f for f in installed_fonts}
    cjk_candidates = [
        "Noto Sans CJK SC",
        "Noto Sans SC",
        "Source Han Sans SC",
        "WenQuanYi Zen Hei",
        "WenQuanYi Micro Hei",
        "Microsoft YaHei",
        "PingFang SC",
        "SimHei",
        "Droid Sans Fallback",
    ]
    latin_candidates = [
        "Calibri",
        "Arial",
        "Carlito",
        "Liberation Sans",
        "DejaVu Sans",
        "Noto Sans",
        "Helvetica",
    ]

    major_latin = theme_fonts.get("majorFont", {}).get("latin", "")
    minor_latin = theme_fonts.get("minorFont", {}).get("latin", "")
    minor_ea = theme_fonts.get("minorFont", {}).get("ea", "")

    missing: List[str] = []
    for f in (major_latin, minor_latin, minor_ea):
        if f and installed_fonts and f.lower() not in installed_lower:
            missing.append(f)

    rec_cjk = next((installed_lower[c.lower()] for c in cjk_candidates if c.lower() in installed_lower), minor_ea or "Noto Sans CJK SC")
    rec_latin = next((installed_lower[c.lower()] for c in latin_candidates if c.lower() in installed_lower), minor_latin or "DejaVu Sans")

    return {
        "installed_font_count": len(installed_fonts),
        "missing_template_fonts": sorted(set(missing)),
        "recommended_latin_fallback": rec_latin,
        "recommended_cjk_fallback": rec_cjk,
        "font_audit_note": (
            "fc-list unavailable; verify fonts during PDF render."
            if not installed_fonts
            else (
                "All template fonts detected on system."
                if not missing
                else f"Template fonts missing on host: {', '.join(sorted(set(missing)))}. Use safe fallback or verify LibreOffice substitution."
            )
        ),
    }


def inspect_template(template_path: Path, out_path: Optional[Path] = None) -> Dict[str, Any]:
    try:
        from pptx import Presentation  # type: ignore
    except ImportError as exc:
        raise RuntimeError("python-pptx is required to inspect PPTX templates.") from exc

    prs = Presentation(str(template_path))
    slide_w = _emu_to_in(prs.slide_width)
    slide_h = _emu_to_in(prs.slide_height)
    aspect = "16:9" if abs((slide_w / max(slide_h, 0.1)) - 16 / 9) < 0.12 else (
        "4:3" if abs((slide_w / max(slide_h, 0.1)) - 4 / 3) < 0.12 else f"{slide_w}:{slide_h}"
    )

    layouts_info: List[Dict[str, Any]] = []
    role_recommendations: Dict[str, Optional[int]] = {
        "title_slide": None,
        "title_and_content": None,
        "two_content": None,
        "title_only": None,
        "blank": None,
        "section_header": None,
    }

    for idx, layout in enumerate(prs.slide_layouts):
        phs: List[Dict[str, Any]] = []
        title_phs = []
        body_phs = []
        footer_top_min = slide_h
        for ph in layout.placeholders:
            ph_type = _ph_type_name(ph.placeholder_format.type)
            left = _emu_to_in(ph.left)
            top = _emu_to_in(ph.top)
            width = _emu_to_in(ph.width)
            height = _emu_to_in(ph.height)
            entry = {
                "idx": ph.placeholder_format.idx,
                "type": ph_type,
                "name": ph.name,
                "left_in": left,
                "top_in": top,
                "width_in": width,
                "height_in": height,
                "right_in": round(left + width, 3),
                "bottom_in": round(top + height, 3),
            }
            phs.append(entry)
            if ph_type in ("TITLE", "CENTER_TITLE"):
                title_phs.append(entry)
            elif ph_type in ("BODY", "OBJECT", "PICTURE", "TABLE", "CHART"):
                body_phs.append(entry)
            elif ph_type in ("FOOTER", "DATE", "SLIDE_NUMBER"):
                footer_top_min = min(footer_top_min, top)

        # Compute safe content box avoiding title and footer
        title_bottom = max((t["bottom_in"] for t in title_phs), default=round(slide_h * 0.16, 3))
        safe_top = round(min(max(title_bottom + 0.12, slide_h * 0.15), slide_h * 0.30), 3)
        safe_bottom = round(min(footer_top_min - 0.12, slide_h - 0.45), 3)
        safe_box = {
            "left_in": 0.5,
            "top_in": safe_top,
            "width_in": round(slide_w - 1.0, 3),
            "height_in": round(max(safe_bottom - safe_top, 1.5), 3),
        }
        if len(body_phs) == 1:
            b = body_phs[0]
            safe_box = {
                "left_in": b["left_in"],
                "top_in": b["top_in"],
                "width_in": b["width_in"],
                "height_in": min(b["height_in"], round(max(safe_bottom - b["top_in"], 1.5), 3)),
            }

        lname = (layout.name or "").lower()
        if role_recommendations["title_slide"] is None and ("title slide" in lname or (any(p["type"] == "CENTER_TITLE" for p in phs))):
            role_recommendations["title_slide"] = idx
        if role_recommendations["two_content"] is None and (len(body_phs) >= 2 or "two" in lname or "comparison" in lname):
            role_recommendations["two_content"] = idx
        if role_recommendations["title_and_content"] is None and len(title_phs) >= 1 and len(body_phs) == 1:
            role_recommendations["title_and_content"] = idx
        if role_recommendations["title_only"] is None and len(title_phs) >= 1 and len(body_phs) == 0 and "section" not in lname:
            role_recommendations["title_only"] = idx
        if role_recommendations["section_header"] is None and "section" in lname:
            role_recommendations["section_header"] = idx
        if role_recommendations["blank"] is None and len(title_phs) == 0 and len(body_phs) == 0:
            role_recommendations["blank"] = idx

        layouts_info.append({
            "layout_idx": idx,
            "name": layout.name,
            "title_placeholder_count": len(title_phs),
            "body_placeholder_count": len(body_phs),
            "safe_content_box": safe_box,
            "placeholders": phs,
        })

    # Inspect existing slides (important when given a starter deck to edit)
    existing_slides: List[Dict[str, Any]] = []
    for s_idx, slide in enumerate(prs.slides, start=1):
        title_txt = ""
        if slide.shapes.title and slide.shapes.title.has_text_frame:
            title_txt = slide.shapes.title.text_frame.text.strip()
        existing_slides.append({
            "slide_number": s_idx,
            "layout_name": slide.slide_layout.name,
            "title": title_txt[:120],
            "shape_count": len(slide.shapes),
            "has_notes": bool(slide.has_notes_slide and slide.notes_slide.notes_text_frame.text.strip()),
        })

    theme = _extract_theme_from_zip(template_path)
    installed_fonts = _detect_system_fonts()
    font_audit = _choose_safe_fonts(theme.get("fonts", {}), installed_fonts)

    # Flag placeholder insufficiency
    placeholder_notes: List[str] = []
    if role_recommendations["two_content"] is None:
        placeholder_notes.append(
            "Template has no native 2-column layout; build_deck.py will subdivide the Title+Content safe_content_box cleanly without overriding the slide master."
        )
    if role_recommendations["title_and_content"] is None and role_recommendations["title_only"] is None:
        placeholder_notes.append(
            "Template lacks standard Title+Content layout; build_deck.py will use layout 0/blank with safe_content_box margins."
        )

    profile = {
        "template_path": str(template_path),
        "slide_width_in": slide_w,
        "slide_height_in": slide_h,
        "aspect_ratio": aspect,
        "layout_count": len(layouts_info),
        "existing_slide_count": len(existing_slides),
        "is_starter_deck": len(existing_slides) > 0,
        "role_recommendations": role_recommendations,
        "theme": theme,
        "font_audit": font_audit,
        "placeholder_notes": placeholder_notes,
        "layouts": layouts_info,
        "existing_slides": existing_slides,
    }

    if out_path:
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(json.dumps(profile, ensure_ascii=False, indent=2), encoding="utf-8")

    return profile


def main() -> int:
    parser = argparse.ArgumentParser(description="Inspect a PPTX/POTX template or starter deck.")
    parser.add_argument("--template", type=Path, required=True, help="Path to template or starter .pptx")
    parser.add_argument("--out", type=Path, default=Path("/app/work/template_profile.json"), help="Output profile JSON")
    args = parser.parse_args()

    profile = inspect_template(args.template, args.out)
    summary = {
        "template_path": profile["template_path"],
        "aspect_ratio": profile["aspect_ratio"],
        "slide_size_in": [profile["slide_width_in"], profile["slide_height_in"]],
        "layout_count": profile["layout_count"],
        "existing_slide_count": profile["existing_slide_count"],
        "role_recommendations": profile["role_recommendations"],
        "font_audit": profile["font_audit"],
        "placeholder_notes": profile["placeholder_notes"],
        "out": str(args.out),
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
