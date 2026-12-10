#!/usr/bin/env python3
"""
verify_evidence.py - Independent page-level provenance & verbatim quote verifier.

Checks each slide's `evidence[]` entries in `slide_plan.json` against either:
  1. The real source PDF (via PyMuPDF, checking both natural and reading-order
     text extraction with NFKC & cross-line hyphenation normalization), or
  2. An ingested `paper_text.json` (for Markdown / LaTeX / DOCX / TXT papers).

Also verifies optional source file SHA-256 & byte-length integrity and reports
`alternative_pages` when a quote exists on a different page than cited.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
import unicodedata
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

VALID_SUPPORT = {"direct", "bounded_synthesis", "inference", "context"}

# Figure/table/equation number tokens in an evidence ref_id string.
FIG_NUM_RE = re.compile(r"(?:Fig(?:ure)?\.?|图)\s*(\d+[A-Za-z]?)", re.IGNORECASE)
TAB_NUM_RE = re.compile(r"(?:Tab(?:le)?\.?|表)\s*(\d+[A-Za-z]?)", re.IGNORECASE)
EQ_NUM_RE = re.compile(r"(?:Eq(?:uation)?\.?\s*\(?|公式\s*\(?)(\d+[A-Za-z]?)\)?|\((\d+)\)\s*$", re.IGNORECASE)


def _normalize_text(text: str) -> str:
    text = unicodedata.normalize("NFKC", text or "").replace("\u00ad", "")
    # Rejoin hyphenated line breaks common in two-column academic PDFs
    text = re.sub(r"(?<=\w)-[ \t]*\r?\n[ \t]*(?=\w)", "", text)
    return " ".join(text.split())


def _load_pdf_pages(pdf_path: Path) -> Tuple[List[Tuple[str, str]], Dict[str, Any]]:
    try:
        import pymupdf as fitz_mod  # type: ignore
    except ImportError:
        import fitz as fitz_mod  # type: ignore

    data = pdf_path.read_bytes()
    meta = {
        "path": str(pdf_path),
        "sha256": hashlib.sha256(data).hexdigest(),
        "bytes": len(data),
        "kind": "pdf",
    }
    if not data.startswith(b"%PDF-"):
        raise ValueError("File does not start with %PDF- header")

    pages: List[Tuple[str, str]] = []
    with fitz_mod.open(stream=data, filetype="pdf") as doc:
        if getattr(doc, "is_encrypted", False):
            try:
                if not doc.authenticate(""):
                    raise ValueError("PDF is password-encrypted")
            except Exception as exc:
                raise ValueError(f"Encrypted PDF cannot be verified: {exc}") from exc
        for p in doc:
            t_raw = _normalize_text(p.get_text("text", sort=False) or "")
            t_sorted = _normalize_text(p.get_text("text", sort=True) or "")
            pages.append((t_raw, t_sorted))
    return pages, meta


def _load_paper_text_pages(paper_text_path: Path) -> Tuple[List[Tuple[str, str]], Dict[str, Any]]:
    pdata = json.loads(paper_text_path.read_text(encoding="utf-8"))
    pages: List[Tuple[str, str]] = []
    for p in pdata.get("pages", []):
        norm = _normalize_text(p.get("text", ""))
        pages.append((norm, norm))
    meta = {
        "path": pdata.get("source_file", str(paper_text_path)),
        "sha256": pdata.get("sha256"),
        "bytes": pdata.get("bytes"),
        "kind": pdata.get("format", "text"),
    }
    return pages, meta


def verify_plan_evidence(
    plan_path: Path,
    pdf_path: Optional[Path] = None,
    paper_text_path: Optional[Path] = None,
    out_path: Optional[Path] = None,
    catalog_path: Optional[Path] = None,
) -> Dict[str, Any]:
    plan = json.loads(plan_path.read_text(encoding="utf-8"))
    pages: List[Tuple[str, str]] = []
    source_meta: Dict[str, Any] = {}
    source_errors: List[str] = []
    source_warnings: List[str] = []

    # Optional cross-check of cited Fig./Table numbers against the ingested catalog.
    catalog_fig_nums: set = set()
    catalog_tab_nums: set = set()
    catalog_eq_nums: set = set()
    catalog_loaded = False
    if catalog_path and catalog_path.exists():
        try:
            cat = json.loads(catalog_path.read_text(encoding="utf-8"))
            catalog_fig_nums = {str(x.get("number")) for x in cat.get("figures", []) if x.get("number")}
            catalog_tab_nums = {str(x.get("number")) for x in cat.get("tables", []) if x.get("number")}
            catalog_eq_nums = {str(x.get("number")) for x in cat.get("equations", []) if x.get("number")}
            for x in cat.get("equations", []):
                m = re.search(r"Eq\.\s*\(?(\d+[A-Za-z]?)\)?", x.get("ref_id", "") or "")
                if m:
                    catalog_eq_nums.add(m.group(1))
            catalog_loaded = True
        except Exception as exc:
            source_errors.append(f"Evidence catalog load error ({catalog_path}): {exc}")

    # Load primary source document (prefer real PDF if supplied, else paper_text.json).
    # If PyMuPDF is unavailable for a PDF, transparently fall back to the already-ingested
    # paper_text.json (which paper_ingest.py can produce via the pypdf text fallback).
    if pdf_path and pdf_path.exists():
        try:
            pages, source_meta = _load_pdf_pages(pdf_path)
        except Exception as exc:
            if paper_text_path and paper_text_path.exists():
                try:
                    pages, source_meta = _load_paper_text_pages(paper_text_path)
                    source_warnings.append(f"PDF load failed ({exc}); fell back to paper_text.json for verbatim verification.")
                except Exception as exc2:
                    source_errors.append(f"PDF load error ({pdf_path}): {exc}; paper_text load error: {exc2}")
            else:
                source_errors.append(f"PDF load error ({pdf_path}): {exc}")
    elif paper_text_path and paper_text_path.exists():
        try:
            pages, source_meta = _load_paper_text_pages(paper_text_path)
        except Exception as exc:
            source_errors.append(f"paper_text load error ({paper_text_path}): {exc}")
    else:
        source_errors.append("No source PDF or paper_text.json provided for verbatim verification.")

    # Verify declared sources[] hashes if present in plan
    hash_checks: List[Dict[str, Any]] = []
    for src in plan.get("sources", []):
        sp = Path(src.get("path", ""))
        if not sp.exists():
            hash_checks.append({"source_id": src.get("source_id"), "status": "missing_file", "path": str(sp)})
            continue
        raw = sp.read_bytes()
        actual_sha = hashlib.sha256(raw).hexdigest()
        actual_bytes = len(raw)
        ok = True
        if src.get("sha256") and src["sha256"] != actual_sha:
            ok = False
        if src.get("bytes") is not None and int(src["bytes"]) != actual_bytes:
            ok = False
        hash_checks.append({
            "source_id": src.get("source_id"),
            "path": str(sp),
            "status": "verified" if ok else "hash_mismatch",
            "actual_sha256": actual_sha,
            "actual_bytes": actual_bytes,
        })

    checks: List[Dict[str, Any]] = []
    ref_id_checks: List[Dict[str, Any]] = []
    for s_idx, slide in enumerate(plan.get("slides", []), start=1):
        is_cover = slide.get("layout") == "title_slide"
        evs = slide.get("evidence", [])
        if not evs and not is_cover:
            checks.append({
                "slide": s_idx,
                "ref_id": None,
                "page": None,
                "status": "missing_evidence",
                "alternative_pages": [],
            })
            continue

        for ev in evs:
            ref_id = ev.get("ref_id", "")
            page_num = ev.get("page")
            verbatim = _normalize_text(ev.get("verbatim", ""))
            support = ev.get("support", "")
            alt_pages: List[int] = []

            # Cross-check cited Fig./Table numbers against the ingested evidence catalog.
            # Supports subpanel suffixes (e.g., "Fig. 2a" matches catalog "2") and skips
            # gracefully if the catalog extracted zero entries for that category (e.g., scanned PDF).
            ref_id_status = "ref_id_check_skipped"
            if catalog_loaded:
                fig_nums = FIG_NUM_RE.findall(ref_id or "")
                tab_nums = TAB_NUM_RE.findall(ref_id or "")
                if fig_nums or tab_nums:
                    checked_any = False
                    bad_nums: List[str] = []
                    if fig_nums and catalog_fig_nums:
                        checked_any = True
                        for n in fig_nums:
                            base_n = re.sub(r"[A-Za-z]+$", "", n)
                            if n not in catalog_fig_nums and base_n not in catalog_fig_nums:
                                bad_nums.append(n)
                    if tab_nums and catalog_tab_nums:
                        checked_any = True
                        for n in tab_nums:
                            base_n = re.sub(r"[A-Za-z]+$", "", n)
                            if n not in catalog_tab_nums and base_n not in catalog_tab_nums:
                                bad_nums.append(n)
                    if not checked_any:
                        ref_id_status = "catalog_empty_skipped"
                    else:
                        ref_id_status = "ref_id_not_in_catalog" if bad_nums else "ref_id_verified"
            ref_id_checks.append({
                "slide": s_idx,
                "ref_id": ref_id,
                "status": ref_id_status,
            })

            if source_errors:
                status = "source_unavailable"
            elif not isinstance(page_num, int) or not (1 <= page_num <= len(pages)):
                status = "page_out_of_range"
            elif not any(pages[page_num - 1]):
                status = "page_no_text_layer"
            elif not verbatim:
                status = "no_verbatim_provided"
            elif len(verbatim) < 6:
                status = "quote_too_short"
            elif any(verbatim in txt for txt in pages[page_num - 1]):
                status = "quote_verified"
            else:
                status = "quote_not_found_on_cited_page"
                alt_pages = [
                    p_i
                    for p_i, p_txts in enumerate(pages, start=1)
                    if any(verbatim in txt for txt in p_txts)
                ]

            checks.append({
                "slide": s_idx,
                "ref_id": ref_id,
                "page": page_num,
                "source_attribution": ev.get("source_attribution"),
                "content_nature": ev.get("content_nature"),
                "support": support if support in VALID_SUPPORT else (support or "unspecified"),
                "status": status,
                "alternative_pages": alt_pages,
            })

    counts: Dict[str, int] = {}
    for row in checks:
        st = row["status"]
        counts[st] = counts.get(st, 0) + 1

    ref_id_bad_count = sum(1 for r in ref_id_checks if r["status"] == "ref_id_not_in_catalog")
    hard_errors = (
        counts.get("missing_evidence", 0)
        + counts.get("page_out_of_range", 0)
        + counts.get("quote_not_found_on_cited_page", 0)
        + ref_id_bad_count
        + sum(1 for h in hash_checks if h["status"] != "verified")
    )
    overall = "pass" if (not source_errors and hard_errors == 0 and len(checks) > 0) else "review_needed"

    report = {
        "overall_status": overall,
        "source_meta": source_meta,
        "source_errors": source_errors,
        "source_warnings": source_warnings,
        "hash_checks": hash_checks,
        "counts": counts,
        "checks": checks,
        "ref_id_checks": ref_id_checks,
        "ref_id_check_summary": {
            "catalog_loaded": catalog_loaded,
            "not_in_catalog": ref_id_bad_count,
        },
        "scope_note": (
            "Text location verification confirms source provenance only; "
            "always review scientific claim support, table context, and rendered figure panels visually."
        ),
    }

    if out_path:
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    return report


def main() -> int:
    parser = argparse.ArgumentParser(description="Verify per-slide evidence citations and verbatim quotes against source paper.")
    parser.add_argument("--plan", type=Path, required=True, help="Path to slide_plan.json")
    parser.add_argument("--pdf", type=Path, default=None, help="Path to source PDF (preferred when input is PDF)")
    parser.add_argument("--paper-text", type=Path, default=None, help="Path to paper_text.json (for MD/TEX/DOCX/TXT)")
    parser.add_argument("--catalog", type=Path, default=None, help="Optional evidence_catalog.json for Fig./Table ref_id cross-check")
    parser.add_argument("--out", type=Path, default=Path("/app/output/evidence_verify_report.json"), help="Output verification report JSON")
    parser.add_argument("--strict", action="store_true", help="Exit with code 1 if overall_status != pass")
    args = parser.parse_args()

    report = verify_plan_evidence(
        plan_path=args.plan,
        pdf_path=args.pdf,
        paper_text_path=args.paper_text,
        out_path=args.out,
        catalog_path=args.catalog,
    )
    print(json.dumps({
        "overall_status": report["overall_status"],
        "counts": report["counts"],
        "source_errors": report["source_errors"],
        "out": str(args.out),
    }, ensure_ascii=False, indent=2))
    if args.strict and report["overall_status"] != "pass":
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
