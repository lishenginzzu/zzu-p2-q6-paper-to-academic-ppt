#!/usr/bin/env python3
"""
pack_result.py - Contract-first bootstrap and final result.json assembler.

Two modes:
1. `--bootstrap`: Run in Phase 0 BEFORE building any slide. Copies `case_id`
   verbatim and instantiates every field declared in `output_contract` with
   honest `partial` status via atomic JSON write, guaranteeing a valid contract
   file even if later steps hit time or tool limits.
2. Default (final pack): Preserves 100% of original `output_contract` fields
   plus `case_id` and populates real artifact paths (.pptx, .pdf, previews,
   evidence_map.json, evidence_matrix.csv, evidence_verify_report.json,
   audit_report.json, build_report.json), status, uncertainties, and revisions.
"""

from __future__ import annotations

import argparse
import json
import os
import sys
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional


def _atomic_write_json(path: Path, payload: Dict[str, Any]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=path.name + ".", suffix=".tmp", dir=str(path.parent))
    try:
        with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as fh:
            json.dump(payload, fh, ensure_ascii=False, indent=2)
            fh.write("\n")
            fh.flush()
            os.fsync(fh.fileno())
        os.replace(tmp_name, str(path))
    finally:
        if os.path.exists(tmp_name):
            os.unlink(tmp_name)


# Keys that describe the contract/schema itself rather than being output fields.
_SCHEMA_META_KEYS = {
    "properties", "required", "required_fields", "fields", "schema",
    "description", "title", "type", "additionalProperties", "definitions",
    "$schema", "items", "default", "examples", "enum", "minimum", "maximum",
}


def _collect_field_names(raw_fields: Any) -> List[str]:
    """Return field names declared by a 'fields' style contract entry."""
    names: List[str] = []
    if isinstance(raw_fields, dict):
        names.extend(str(k) for k in raw_fields)
    elif isinstance(raw_fields, list):
        for item in raw_fields:
            if isinstance(item, str) and item:
                names.append(item)
            elif isinstance(item, dict):
                name = item.get("name") or item.get("key") or item.get("id")
                if isinstance(name, str) and name:
                    names.append(name)
    return names


def _extract_contract_skeleton(case_data: Dict[str, Any]) -> Dict[str, Any]:
    """Build a baseline dict preserving every key declared in case.json's output_contract."""
    result: Dict[str, Any] = {}
    if "case_id" in case_data:
        result["case_id"] = case_data["case_id"]

    oc = case_data.get("output_contract")
    if isinstance(oc, dict):
        properties = oc.get("properties")

        # JSON-Schema style: {"type": "object", "properties": {...}, "required": [...]}.
        # Only the declared properties (plus required/fields declarations) are output fields;
        # schema keywords must never leak into result.json as data fields.
        if isinstance(properties, dict):
            for k in properties:
                result.setdefault(k, None)
            for src_key in ("required", "required_fields"):
                if isinstance(oc.get(src_key), list):
                    for k in oc[src_key]:
                        if isinstance(k, str) and k:
                            result.setdefault(k, None)
            for name in _collect_field_names(oc.get("fields")):
                result.setdefault(name, None)
            return result

        # 'fields' / 'required_fields' declared fields, plus any non-meta scalar entries.
        declared = _collect_field_names(oc.get("fields")) + _collect_field_names(oc.get("required_fields"))
        for name in declared:
            result.setdefault(name, None)
        for k, v in oc.items():
            if k in _SCHEMA_META_KEYS:
                continue
            result.setdefault(k, v)
        return result

    if isinstance(oc, list):
        for name in _collect_field_names(oc):
            result.setdefault(name, None)
    return result


def bootstrap_result(
    case_json_path: Optional[Path],
    out_path: Path,
    case_id_override: Optional[str] = None,
) -> Dict[str, Any]:
    """Phase 0 contract-first bootstrap: writes honest partial result.json immediately."""
    case_data: Dict[str, Any] = {}
    if case_json_path and case_json_path.exists():
        case_data = json.loads(case_json_path.read_text(encoding="utf-8-sig"))

    res = _extract_contract_skeleton(case_data)
    if case_id_override:
        res["case_id"] = case_id_override
    else:
        res.setdefault("case_id", case_data.get("id") or "unknown_case")

    res["status"] = "partial"
    res.setdefault("uncertainties", [])
    if isinstance(res["uncertainties"], list) and "Bootstrapped before slide generation; awaiting final build and audit." not in res["uncertainties"]:
        res["uncertainties"].append("Bootstrapped before slide generation; awaiting final build and audit.")

    _atomic_write_json(out_path, res)
    return res


def pack_result(
    case_json_path: Optional[Path],
    out_path: Path,
    pptx_path: Path,
    evidence_map_path: Optional[Path] = None,
    evidence_csv_path: Optional[Path] = None,
    evidence_verify_path: Optional[Path] = None,
    audit_report_path: Optional[Path] = None,
    build_report_path: Optional[Path] = None,
    revision_log_path: Optional[Path] = None,
    extra_overrides_path: Optional[Path] = None,
    case_id_override: Optional[str] = None,
) -> Dict[str, Any]:
    case_data: Dict[str, Any] = {}
    if case_json_path and case_json_path.exists():
        case_data = json.loads(case_json_path.read_text(encoding="utf-8-sig"))

    res = _extract_contract_skeleton(case_data)
    if case_id_override:
        res["case_id"] = case_id_override
    elif "case_id" not in res:
        res["case_id"] = case_data.get("id") or "unknown_case"

    audit_data: Dict[str, Any] = {}
    if audit_report_path and audit_report_path.exists():
        audit_data = json.loads(audit_report_path.read_text(encoding="utf-8"))

    build_data: Dict[str, Any] = {}
    if build_report_path and build_report_path.exists():
        build_data = json.loads(build_report_path.read_text(encoding="utf-8"))

    ev_data: Dict[str, Any] = {}
    if evidence_map_path and evidence_map_path.exists():
        ev_data = json.loads(evidence_map_path.read_text(encoding="utf-8"))

    verify_data: Dict[str, Any] = {}
    if evidence_verify_path and evidence_verify_path.exists():
        verify_data = json.loads(evidence_verify_path.read_text(encoding="utf-8"))

    rev_data: Any = []
    if revision_log_path and revision_log_path.exists():
        rev_data = json.loads(revision_log_path.read_text(encoding="utf-8"))

    render_info = audit_data.get("render", {})
    audit_info = audit_data.get("audit", {})

    # Preserve source provenance (paper + template) in result.json for independent audit.
    verify_meta = verify_data.get("source_meta", {}) if isinstance(verify_data, dict) else {}
    source = {
        "paper": {
            "source_file": verify_meta.get("path"),
            "sha256": verify_meta.get("sha256"),
            "bytes": verify_meta.get("bytes"),
            "format": verify_meta.get("kind"),
        },
        "template": build_data.get("template_used"),
    }

    # Collect truthful uncertainties & exceptions
    uncertainties: List[str] = []
    for s in ev_data.get("slides", []):
        for u in s.get("uncertainties", []):
            uncertainties.append(f"Slide {s.get('slide_number')}: {u}")
    for fb in build_data.get("figure_fallbacks", []):
        uncertainties.append(f"Slide {fb.get('slide')} ({fb.get('ref_id')}): {fb.get('reason')}")
    if verify_data and verify_data.get("overall_status") != "pass":
        uncertainties.append(f"Evidence verification status: {verify_data.get('overall_status')} ({verify_data.get('counts')})")
    if render_info.get("render_status") not in ("rendered_pdf_and_png", None):
        uncertainties.append(f"Render status: {render_info.get('render_status')} - {'; '.join(render_info.get('renderer_notes', []))}")

    status = "completed"
    if not pptx_path.exists():
        status = "failed"
    elif audit_info.get("fail_count", 0) > 0:
        status = "partial_with_audit_failures"
    elif render_info.get("render_status") not in ("rendered_pdf_and_png",):
        status = "completed_partial_render"

    artifacts = {
        "pptx_path": str(pptx_path) if pptx_path.exists() else None,
        "pdf_path": render_info.get("pdf_path"),
        "preview_pngs": render_info.get("preview_pngs", []),
        "contact_sheet_png": render_info.get("contact_sheet_png"),
        "evidence_map_path": str(evidence_map_path) if (evidence_map_path and evidence_map_path.exists()) else None,
        "evidence_csv_path": str(evidence_csv_path) if (evidence_csv_path and evidence_csv_path.exists()) else None,
        "evidence_verify_path": str(evidence_verify_path) if (evidence_verify_path and evidence_verify_path.exists()) else None,
        "audit_report_path": str(audit_report_path) if (audit_report_path and audit_report_path.exists()) else None,
        "build_report_path": str(build_report_path) if (build_report_path and build_report_path.exists()) else None,
    }

    common_fills = {
        "status": status,
        "pptx_path": artifacts["pptx_path"],
        "deck_path": artifacts["pptx_path"],
        "output_pptx": artifacts["pptx_path"],
        "pdf_path": artifacts["pdf_path"],
        "preview_pngs": artifacts["preview_pngs"],
        "previews": artifacts["preview_pngs"],
        "slide_count": audit_info.get("slide_count") or build_data.get("slide_count"),
        "evidence_map": ev_data.get("slides", []),
        "evidence_csv_path": artifacts["evidence_csv_path"],
        "template_used": build_data.get("template_used"),
        "font_used": build_data.get("font_used"),
        "render_status": render_info.get("render_status"),
        "evidence_verification": {
            "overall_status": verify_data.get("overall_status"),
            "counts": verify_data.get("counts"),
        } if verify_data else None,
        "audit_summary": {
            "overall_status": audit_info.get("overall_status"),
            "fail_count": audit_info.get("fail_count"),
            "warn_count": audit_info.get("warn_count"),
        },
        "uncertainties": uncertainties,
        "revisions": rev_data,
    }

    for k, v in common_fills.items():
        if k in res and res[k] in (None, [], "", {}):
            res[k] = v

    res.setdefault("status", status)
    res.setdefault("artifacts", artifacts)
    res.setdefault("slide_count", common_fills["slide_count"])
    res.setdefault("evidence_map_path", artifacts["evidence_map_path"])
    res.setdefault("evidence_csv_path", artifacts["evidence_csv_path"])
    res.setdefault("render_status", render_info.get("render_status"))
    res.setdefault("audit_summary", common_fills["audit_summary"])
    if verify_data:
        res.setdefault("evidence_verification", common_fills["evidence_verification"])
    res.setdefault("uncertainties", uncertainties)
    res.setdefault("revisions", rev_data)

    if "source" not in res or res["source"] in (None, [], "", {}):
        res["source"] = source

    if extra_overrides_path and extra_overrides_path.exists():
        overrides = json.loads(extra_overrides_path.read_text(encoding="utf-8"))
        if isinstance(overrides, dict):
            res.update(overrides)

    _atomic_write_json(out_path, res)
    return res


def main() -> int:
    parser = argparse.ArgumentParser(description="Bootstrap or assemble contract-compliant /app/output/result.json.")
    parser.add_argument("--bootstrap", action="store_true", help="Phase 0 mode: write partial contract skeleton before building slides")
    parser.add_argument("--case-json", type=Path, default=None, help="Path to /input/case.json")
    parser.add_argument("--out", type=Path, required=True, help="Output result.json path")
    parser.add_argument("--pptx", type=Path, default=None, help="Generated .pptx path (required unless --bootstrap)")
    parser.add_argument("--evidence-map", type=Path, default=None)
    parser.add_argument("--evidence-csv", type=Path, default=None)
    parser.add_argument("--evidence-verify", type=Path, default=None)
    parser.add_argument("--audit-report", type=Path, default=None)
    parser.add_argument("--build-report", type=Path, default=None)
    parser.add_argument("--revision-log", type=Path, default=None)
    parser.add_argument("--overrides", type=Path, default=None, help="Optional JSON file with additional contract fields")
    parser.add_argument("--case-id", type=str, default=None)
    args = parser.parse_args()

    if args.bootstrap:
        res = bootstrap_result(args.case_json, args.out, case_id_override=args.case_id)
        print(json.dumps({
            "mode": "bootstrap",
            "result_json_path": str(args.out),
            "case_id": res.get("case_id"),
            "status": res.get("status"),
            "keys": list(res.keys()),
        }, ensure_ascii=False, indent=2))
        return 0

    if not args.pptx:
        parser.error("--pptx is required unless --bootstrap is set.")

    res = pack_result(
        case_json_path=args.case_json,
        out_path=args.out,
        pptx_path=args.pptx,
        evidence_map_path=args.evidence_map,
        evidence_csv_path=args.evidence_csv,
        evidence_verify_path=args.evidence_verify,
        audit_report_path=args.audit_report,
        build_report_path=args.build_report,
        revision_log_path=args.revision_log,
        extra_overrides_path=args.overrides,
        case_id_override=args.case_id,
    )
    print(json.dumps({
        "mode": "final_pack",
        "result_json_path": str(args.out),
        "case_id": res.get("case_id"),
        "status": res.get("status"),
        "keys": list(res.keys()),
    }, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
