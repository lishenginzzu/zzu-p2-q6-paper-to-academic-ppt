#!/usr/bin/env python3
"""
paper_ingest.py - Multi-format academic paper ingestion and evidence indexing.

Extracts structured page/section text, figure/table/equation catalogs, numeric
facts with units/conditions, and (when PyMuPDF is available) embedded raster
figures or caption-anchored figure crops. Handles encrypted PDFs, scanned/image
PDFs, and image-based equations transparently without fabricating content.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple


# Regex patterns for bilingual (EN / ZH) academic evidence indexing
FIG_CAPTION_RE = re.compile(
    r"(?im)^[\s\*]*(?:Fig(?:ure|\.)?\s*(\d+[A-Za-z]?)|图\s*(\d+[A-Za-z]?))\s*[:：.\-–—]?\s*(.+)$"
)
TABLE_CAPTION_RE = re.compile(
    r"(?im)^[\s\*]*(?:Tab(?:le|\.)?\s*(\d+[A-Za-z]?)|表\s*(\d+[A-Za-z]?))\s*[:：.\-–—]?\s*(.+)$"
)
EQ_RE = re.compile(
    r"(?im)(?:Eq(?:uation|\.)?\s*\(?(\d+[A-Za-z]?)\)?|公式\s*\(?(\d+[A-Za-z]?)\)?|\((\d+)\)\s*$)"
)
SECTION_RE = re.compile(
    r"(?m)^(?:#{1,4}\s+.+|(?:\d+(?:\.\d+){0,2})\s+[A-Z\u4e00-\u9fff][^\n]{2,90}|(?:Abstract|Introduction|Related Work|Method(?:ology|s)?|Experiments?|Results?|Discussion|Limitations?|Conclusion(?:s)?|References|摘要|引言|相关工作|方法|实验|结果|讨论|局限性|结论)\s*)$"
)
# Numeric facts with common scientific units, percentages, p-values, sample sizes, +/- intervals
METRIC_RE = re.compile(
    r"(?:"
    r"[pP]\s*[<≤=]\s*0?\.\d+(?:e-?\d+)?"
    r"|[nN]\s*=\s*\d[\d,]*"
    r"|\b\d+(?:\.\d+)?\s*(?:±|\+/-)\s*\d+(?:\.\d+)?\s*(?:%|ms|s|min|h|Hz|kHz|MHz|GHz|nm|μm|um|mm|cm|m|mg|g|kg|mL|L|μM|uM|mM|M|K|°C|℃|eV|keV|MeV|W|mW|kW|V|mV|A|mA|Pa|kPa|MPa|GPa|dB|fps|MB|GB|TB|FLOPs|GFLOPs|params|x|×)?"
    r"|\b\d+(?:\.\d+)?\s*(?:%|ms|μs|us|ns|min|Hz|kHz|MHz|GHz|nm|μm|um|mm|cm|mg|kg|mL|μM|uM|mM|°C|℃|eV|keV|MeV|mW|kW|mV|mA|kPa|MPa|GPa|dB|fps|MB|GB|TB|GFLOPs|TFLOPs|×)\b"
    r")"
)
SCHEMATIC_HINT_RE = re.compile(
    r"(?i)\b(overview|architecture|framework|pipeline|workflow|schematic|diagram|illustration|concept|mechanism|flowchart)\b|示意图|架构图|框架图|流程图|机制图|原理图"
)
PRIOR_WORK_HINT_RE = re.compile(
    r"(?i)\b(baseline|prior work|previous|existing|state-of-the-art|sota|compared with|et al\.|literature)\b|现有方法|前人|基线|文献|对比方法"
)


def _try_import_pymupdf():
    try:
        import pymupdf  # type: ignore
        return pymupdf
    except ImportError:
        try:
            import fitz  # type: ignore
            return fitz
        except ImportError:
            return None


def _try_import_pypdf():
    for mod_name in ("pypdf", "PyPDF2"):
        try:
            return __import__(mod_name)
        except ImportError:
            continue
    return None


def _extract_docx_text(path: Path) -> Tuple[List[Dict[str, Any]], List[str]]:
    warnings: List[str] = []
    try:
        with zipfile.ZipFile(path, "r") as zf:
            xml_bytes = zf.read("word/document.xml")
        root = ET.fromstring(xml_bytes)
        ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
        paras: List[str] = []
        for p in root.findall(".//w:p", ns):
            texts = [t.text for t in p.findall(".//w:t", ns) if t.text]
            if texts:
                paras.append("".join(texts))
        full_text = "\n".join(paras)
        return [{"page": 1, "text": full_text, "char_count": len(full_text), "is_low_text": len(full_text) < 40}], warnings
    except Exception as exc:
        warnings.append(f"DOCX extraction error: {exc}")
        return [], warnings


def _extract_text_file(path: Path) -> Tuple[List[Dict[str, Any]], List[str]]:
    warnings: List[str] = []
    try:
        text = path.read_text(encoding="utf-8")
    except UnicodeDecodeError:
        text = path.read_text(encoding="utf-8", errors="replace")
        warnings.append("Input text contained non-UTF-8 bytes; decoded with replacement characters.")
    return [{"page": 1, "text": text, "char_count": len(text), "is_low_text": len(text) < 40}], warnings


def _extract_pdf(
    path: Path,
    out_dir: Path,
    extract_figures: bool = True,
    render_low_text_pages: bool = True,
    dpi: int = 180,
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]], List[Dict[str, Any]], List[str]]:
    pages: List[Dict[str, Any]] = []
    extracted_images: List[Dict[str, Any]] = []
    exceptions: List[Dict[str, Any]] = []
    warnings: List[str] = []

    pymupdf = _try_import_pymupdf()
    if pymupdf is not None:
        try:
            doc = pymupdf.open(str(path))
        except Exception as exc:
            exceptions.append({
                "type": "pdf_open_failed",
                "file": str(path),
                "detail": str(exc),
                "action": "Report failure truthfully; inspect alternative text/markdown inputs if provided.",
            })
            return pages, extracted_images, exceptions, warnings

        if getattr(doc, "is_encrypted", False):
            # Try empty password (some PDFs have owner-only permissions lock)
            auth_ok = False
            try:
                auth_ok = bool(doc.authenticate(""))
            except Exception:
                auth_ok = False
            if not auth_ok:
                exceptions.append({
                    "type": "encrypted_pdf",
                    "file": str(path),
                    "detail": "PDF requires a user password and cannot be decrypted automatically.",
                    "action": "Do not fabricate paper content; check for sidecar text/abstract/notes or report blocked status.",
                })
                doc.close()
                return pages, extracted_images, exceptions, warnings
            warnings.append("PDF had permission encryption; unlocked with empty user password.")

        fig_dir = out_dir / "extracted_figures"
        page_img_dir = out_dir / "paper_pages"
        if extract_figures:
            fig_dir.mkdir(parents=True, exist_ok=True)

        low_text_pages = 0
        for idx in range(len(doc)):
            page = doc[idx]
            page_num = idx + 1
            text = page.get_text("text") or ""
            char_count = len(text.strip())
            is_low_text = char_count < 40
            if is_low_text:
                low_text_pages += 1

            page_record: Dict[str, Any] = {
                "page": page_num,
                "width_pt": round(float(page.rect.width), 2),
                "height_pt": round(float(page.rect.height), 2),
                "char_count": char_count,
                "is_low_text": is_low_text,
                "text": text,
            }

            # Render low-text/scanned pages for visual inspection or OCR
            if is_low_text and render_low_text_pages:
                page_img_dir.mkdir(parents=True, exist_ok=True)
                pix = page.get_pixmap(dpi=dpi)
                img_path = page_img_dir / f"page_{page_num:03d}.png"
                pix.save(str(img_path))
                page_record["rendered_page_png"] = str(img_path)

            # Extract embedded raster images above icon threshold
            if extract_figures:
                try:
                    img_list = page.get_images(full=True)
                except Exception:
                    img_list = []
                for img_idx, img_info in enumerate(img_list, start=1):
                    xref = img_info[0]
                    try:
                        base_img = doc.extract_image(xref)
                        w = int(base_img.get("width", 0))
                        h = int(base_img.get("height", 0))
                        ext = base_img.get("ext", "png")
                        # Skip tiny decorative icons/logos
                        if w < 120 or h < 80:
                            continue
                        img_name = f"p{page_num:02d}_img{img_idx:02d}_xref{xref}.{ext}"
                        img_out = fig_dir / img_name
                        img_out.write_bytes(base_img["image"])
                        extracted_images.append({
                            "asset_id": f"p{page_num}_img{img_idx}",
                            "page": page_num,
                            "xref": xref,
                            "path": str(img_out),
                            "width_px": w,
                            "height_px": h,
                            "aspect_ratio": round(w / max(h, 1), 3),
                            "possible_formula_image": (w / max(h, 1) > 3.5 and h < 180),
                            "extraction_method": "pymupdf_embedded",
                        })
                    except Exception as exc:
                        warnings.append(f"Page {page_num} image xref={xref} extraction skipped: {exc}")

            pages.append(page_record)

        if low_text_pages > 0:
            exceptions.append({
                "type": "scanned_or_low_text_pages",
                "pages": [p["page"] for p in pages if p["is_low_text"]],
                "detail": f"{low_text_pages}/{len(pages)} pages have <40 characters of selectable text.",
                "action": "Inspect rendered PNGs in paper_pages/ or run OCR if available; mark any uncertain transcription.",
            })

        formula_imgs = [im for im in extracted_images if im.get("possible_formula_image")]
        if formula_imgs:
            warnings.append(
                f"Detected {len(formula_imgs)} wide/thin raster image(s) that may be image-based equations; "
                "verify whether to embed as cropped image or transcribe to verified text."
            )

        doc.close()
        return pages, extracted_images, exceptions, warnings

    # Fallback: pypdf / PyPDF2
    pypdf = _try_import_pypdf()
    if pypdf is not None:
        warnings.append("PyMuPDF unavailable; falling back to pypdf (text-only extraction, no raster figure crops).")
        try:
            reader = pypdf.PdfReader(str(path))
            if getattr(reader, "is_encrypted", False):
                try:
                    res = reader.decrypt("")
                    if not res:
                        raise ValueError("Password required")
                except Exception:
                    exceptions.append({
                        "type": "encrypted_pdf",
                        "file": str(path),
                        "detail": "Encrypted PDF cannot be decrypted with empty password.",
                        "action": "Report blocked status or use provided sidecar text.",
                    })
                    return pages, extracted_images, exceptions, warnings
            for idx, page in enumerate(reader.pages):
                text = page.extract_text() or ""
                pages.append({
                    "page": idx + 1,
                    "char_count": len(text.strip()),
                    "is_low_text": len(text.strip()) < 40,
                    "text": text,
                })
        except Exception as exc:
            exceptions.append({
                "type": "pdf_parse_failed",
                "file": str(path),
                "detail": str(exc),
                "action": "Check alternative PDF parser or sidecar materials.",
            })
        return pages, extracted_images, exceptions, warnings

    exceptions.append({
        "type": "no_pdf_backend",
        "file": str(path),
        "detail": "Neither PyMuPDF (pymupdf/fitz) nor pypdf/PyPDF2 is installed.",
        "action": "Install pymupdf or pypdf, or use pdftotext if available in environment/resources.yaml.",
    })
    return pages, extracted_images, exceptions, warnings


def _build_evidence_catalog(pages: List[Dict[str, Any]]) -> Dict[str, Any]:
    sections: List[Dict[str, Any]] = []
    figures: List[Dict[str, Any]] = []
    tables: List[Dict[str, Any]] = []
    equations: List[Dict[str, Any]] = []
    metrics: List[Dict[str, Any]] = []
    seen_figs = set()
    seen_tabs = set()

    for p in pages:
        pnum = p["page"]
        text = p.get("text", "")
        if not text:
            continue

        # Sections
        for m in SECTION_RE.finditer(text):
            heading = m.group(0).strip().lstrip("#").strip()
            if 2 <= len(heading) <= 100:
                sections.append({"page": pnum, "heading": heading})

        # Figures
        for m in FIG_CAPTION_RE.finditer(text):
            num = m.group(1) or m.group(2)
            caption = m.group(3).strip()
            key = (num, pnum)
            if key in seen_figs:
                continue
            seen_figs.add(key)
            nature = "schematic_illustration" if SCHEMATIC_HINT_RE.search(caption) else "empirical_data_or_result"
            figures.append({
                "ref_id": f"Fig. {num}",
                "number": num,
                "page": pnum,
                "caption": caption[:300],
                "inferred_nature": nature,
            })

        # Tables
        for m in TABLE_CAPTION_RE.finditer(text):
            num = m.group(1) or m.group(2)
            caption = m.group(3).strip()
            key = (num, pnum)
            if key in seen_tabs:
                continue
            seen_tabs.add(key)
            has_prior = bool(PRIOR_WORK_HINT_RE.search(caption))
            tables.append({
                "ref_id": f"Table {num}",
                "number": num,
                "page": pnum,
                "caption": caption[:300],
                "likely_contains_prior_work_comparison": has_prior,
            })

        # Equations
        for m in EQ_RE.finditer(text):
            num = m.group(1) or m.group(2) or m.group(3)
            if num:
                start = max(0, m.start() - 60)
                end = min(len(text), m.end() + 40)
                snippet = " ".join(text[start:end].split())
                equations.append({"ref_id": f"Eq. ({num})", "page": pnum, "context": snippet})

        # Metrics with surrounding sentence context
        sentences = re.split(r"(?<=[.!?。！？])\s+|\n+", text)
        for sent in sentences:
            sent_clean = " ".join(sent.split())
            if len(sent_clean) < 8:
                continue
            found = METRIC_RE.findall(sent_clean)
            if found:
                attribution_hint = "prior_work_or_comparison" if PRIOR_WORK_HINT_RE.search(sent_clean) else "check_attribution"
                metrics.append({
                    "page": pnum,
                    "values": list(dict.fromkeys(v.strip() for v in found if v.strip())),
                    "attribution_hint": attribution_hint,
                    "sentence": sent_clean[:260],
                })

    return {
        "sections": sections,
        "figures": figures,
        "tables": tables,
        "equations": equations[:60],
        "metrics_index": metrics[:250],
    }


def crop_pdf_region(
    pdf_path: Path,
    page_num: int,
    bbox_norm: Tuple[float, float, float, float],
    out_path: Path,
    dpi: int = 220,
) -> Dict[str, Any]:
    """Crop a normalized bounding box (x0, y0, x1, y1 in 0..1) from a PDF page at high DPI."""
    pymupdf = _try_import_pymupdf()
    if pymupdf is None:
        raise RuntimeError("PyMuPDF is required for PDF region cropping.")
    doc = pymupdf.open(str(pdf_path))
    try:
        page = doc[page_num - 1]
        r = page.rect
        clip = pymupdf.Rect(
            r.x0 + bbox_norm[0] * r.width,
            r.y0 + bbox_norm[1] * r.height,
            r.x0 + bbox_norm[2] * r.width,
            r.y0 + bbox_norm[3] * r.height,
        )
        pix = page.get_pixmap(clip=clip, dpi=dpi)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        pix.save(str(out_path))
        return {
            "path": str(out_path),
            "page": page_num,
            "bbox_norm": list(bbox_norm),
            "width_px": pix.width,
            "height_px": pix.height,
            "dpi": dpi,
        }
    finally:
        doc.close()


def ingest_paper(input_path: Path, out_dir: Path, extract_figures: bool = True, dpi: int = 180) -> Dict[str, Any]:
    out_dir.mkdir(parents=True, exist_ok=True)
    suffix = input_path.suffix.lower()
    pages: List[Dict[str, Any]] = []
    extracted_images: List[Dict[str, Any]] = []
    exceptions: List[Dict[str, Any]] = []
    warnings: List[str] = []

    if not input_path.exists():
        exceptions.append({
            "type": "input_missing",
            "file": str(input_path),
            "detail": "Input paper file does not exist.",
            "action": "Verify path in /input/case.json.",
        })
    elif suffix == ".pdf":
        pages, extracted_images, exceptions, warnings = _extract_pdf(
            input_path, out_dir, extract_figures=extract_figures, dpi=dpi
        )
    elif suffix == ".docx":
        pages, warnings = _extract_docx_text(input_path)
    elif suffix in (".md", ".markdown", ".txt", ".tex", ".rst", ".json"):
        pages, warnings = _extract_text_file(input_path)
    else:
        warnings.append(f"Unrecognized extension '{suffix}'; attempting UTF-8 text read.")
        pages, w2 = _extract_text_file(input_path)
        warnings.extend(w2)

    catalog = _build_evidence_catalog(pages)

    paper_text_path = out_dir / "paper_text.json"
    catalog_path = out_dir / "evidence_catalog.json"

    file_sha256 = None
    file_bytes = None
    if input_path.exists() and input_path.is_file():
        raw_bytes = input_path.read_bytes()
        file_sha256 = hashlib.sha256(raw_bytes).hexdigest()
        file_bytes = len(raw_bytes)

    paper_payload = {
        "source_file": str(input_path),
        "sha256": file_sha256,
        "bytes": file_bytes,
        "format": suffix.lstrip(".") or "unknown",
        "page_count": len(pages),
        "total_chars": sum(p.get("char_count", 0) for p in pages),
        "pages": pages,
        "warnings": warnings,
        "exceptions": exceptions,
    }
    catalog_payload = {
        "source_file": str(input_path),
        "sha256": file_sha256,
        "bytes": file_bytes,
        "summary": {
            "pages": len(pages),
            "sections": len(catalog["sections"]),
            "figures_indexed": len(catalog["figures"]),
            "tables_indexed": len(catalog["tables"]),
            "equations_indexed": len(catalog["equations"]),
            "metrics_sentences": len(catalog["metrics_index"]),
            "extracted_raster_images": len(extracted_images),
        },
        "extracted_images": extracted_images,
        **catalog,
        "warnings": warnings,
        "exceptions": exceptions,
    }

    paper_text_path.write_text(json.dumps(paper_payload, ensure_ascii=False, indent=2), encoding="utf-8")
    catalog_path.write_text(json.dumps(catalog_payload, ensure_ascii=False, indent=2), encoding="utf-8")

    return {
        "paper_text_path": str(paper_text_path),
        "evidence_catalog_path": str(catalog_path),
        "summary": catalog_payload["summary"],
        "warnings": warnings,
        "exceptions": exceptions,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Ingest an academic paper and build an evidence catalog.")
    sub = parser.add_subparsers(dest="cmd", required=False)

    # Default direct mode
    parser.add_argument("--input", type=Path, help="Path to paper (PDF/MD/TEX/TXT/DOCX)")
    parser.add_argument("--out-dir", type=Path, default=Path("/app/work/ingest"), help="Output directory")
    parser.add_argument("--no-figures", action="store_true", help="Skip embedded figure extraction")
    parser.add_argument("--dpi", type=int, default=180, help="DPI for scanned page rendering")

    # Optional crop subcommand for vector figures in PDFs
    crop_p = sub.add_parser("crop", help="Crop a normalized bounding box from a PDF page at high DPI")
    crop_p.add_argument("--pdf", type=Path, required=True)
    crop_p.add_argument("--page", type=int, required=True, help="1-based page number")
    crop_p.add_argument("--bbox", type=float, nargs=4, required=True, metavar=("X0", "Y0", "X1", "Y1"))
    crop_p.add_argument("--out", type=Path, required=True)
    crop_p.add_argument("--dpi", type=int, default=220)

    args = parser.parse_args()
    if args.cmd == "crop":
        res = crop_pdf_region(args.pdf, args.page, tuple(args.bbox), args.out, dpi=args.dpi)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    if not args.input:
        parser.error("--input is required when not using the 'crop' subcommand.")

    res = ingest_paper(args.input, args.out_dir, extract_figures=not args.no_figures, dpi=args.dpi)
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
