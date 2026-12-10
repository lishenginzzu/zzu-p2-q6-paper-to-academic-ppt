#!/usr/bin/env python3
"""
End-to-end unit and integration tests for paper-to-academic-ppt skill.

All generated binary artifacts (.pptx, .pdf, .png) are created strictly inside
temporary directories and cleaned up automatically.
"""

from __future__ import annotations

import json
import sys
import tempfile
import unittest
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches

SKILL_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(SKILL_ROOT / "scripts"))

import audit_and_render  # noqa: E402
import build_deck  # noqa: E402
import pack_result  # noqa: E402
import paper_ingest  # noqa: E402
import template_inspector  # noqa: E402
import validate_submission  # noqa: E402
import verify_evidence  # noqa: E402


class TestPaperToAcademicPptPipeline(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.tmp_dir = Path(self.tmp.name)

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def _make_sample_template(self) -> Path:
        tpl_path = self.tmp_dir / "institution_template.pptx"
        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
        # Add 2 sample slides that should be cleanly removed when clear_existing=True
        s1 = prs.slides.add_slide(prs.slide_layouts[0])
        if s1.shapes.title:
            s1.shapes.title.text = "Sample Template Title"
        s2 = prs.slides.add_slide(prs.slide_layouts[1])
        if s2.shapes.title:
            s2.shapes.title.text = "Sample Content Slide"
        prs.save(str(tpl_path))
        return tpl_path

    def _make_sample_pdf_with_image(self) -> Path:
        try:
            import pymupdf as fitz_mod  # type: ignore
        except ImportError:
            import fitz as fitz_mod  # type: ignore
        from PIL import Image  # type: ignore

        img_path = self.tmp_dir / "synthetic_fig.png"
        Image.new("RGB", (320, 200), (40, 110, 180)).save(img_path)

        pdf_path = self.tmp_dir / "synthetic_paper.pdf"
        doc = fitz_mod.open()
        page = doc.new_page(width=595, height=842)
        page.insert_text((50, 70), "1. Introduction\nOur method achieves 94.2 ± 0.3% accuracy (n = 1200, p < 0.01).", fontsize=11)
        page.insert_image(fitz_mod.Rect(50, 120, 350, 300), filename=str(img_path))
        page.insert_text((50, 320), "Fig. 1: Conceptual framework schematic of the proposed method.", fontsize=10)
        page.insert_text((50, 360), "Table 1: Comparison against prior work baselines on Dataset-X.", fontsize=10)
        doc.save(str(pdf_path))
        doc.close()
        return pdf_path

    def test_markdown_ingest_and_full_pipeline_with_template(self) -> None:
        # 1. Ingest demo markdown paper
        ingest_dir = self.tmp_dir / "ingest"
        ingest_res = paper_ingest.ingest_paper(SKILL_ROOT / "examples" / "sample_paper.md", ingest_dir)
        self.assertGreaterEqual(ingest_res["summary"]["figures_indexed"], 2)
        self.assertGreaterEqual(ingest_res["summary"]["tables_indexed"], 1)
        self.assertGreaterEqual(ingest_res["summary"]["metrics_sentences"], 3)

        # 2. Inspect synthetic institution template
        tpl_path = self._make_sample_template()
        tpl_prof_path = self.tmp_dir / "template_profile.json"
        profile = template_inspector.inspect_template(tpl_path, tpl_prof_path)
        self.assertEqual(profile["aspect_ratio"], "16:9")
        self.assertEqual(profile["existing_slide_count"], 2)
        self.assertTrue(profile["is_starter_deck"])

        # 3. Verify verbatim evidence quotes BEFORE building
        verify_path = self.tmp_dir / "output" / "evidence_verify_report.json"
        v_res = verify_evidence.verify_plan_evidence(
            plan_path=SKILL_ROOT / "examples" / "sample_slide_plan.json",
            paper_text_path=ingest_dir / "paper_text.json",
            out_path=verify_path,
        )
        self.assertEqual(v_res["overall_status"], "pass", msg=f"Verify failed: {v_res}")
        self.assertEqual(v_res["counts"].get("quote_verified"), 6)

        # 4. Compile demo slide plan using template (with native two-column binding + CSV matrix)
        out_dir = self.tmp_dir / "output"
        out_pptx = out_dir / "thermogate_deck.pptx"
        ev_map_path = out_dir / "evidence_map.json"
        ev_csv_path = out_dir / "evidence_matrix.csv"
        build_rep_path = out_dir / "build_report.json"

        build_res = build_deck.build_deck(
            plan_path=SKILL_ROOT / "examples" / "sample_slide_plan.json",
            out_pptx=out_pptx,
            template_path=tpl_path,
            template_profile_path=tpl_prof_path,
            clear_existing=True,
            evidence_map_out=ev_map_path,
            evidence_csv_out=ev_csv_path,
            build_report_out=build_rep_path,
        )
        self.assertTrue(out_pptx.exists())
        self.assertTrue(ev_csv_path.exists())
        self.assertIn("ThermoGate", ev_csv_path.read_text(encoding="utf-8"))
        self.assertEqual(build_res["existing_slides_cleared"], 2)
        self.assertEqual(build_res["slide_count"], 6)
        # Slide 2 (two_column_compare) should bind native Two Content placeholders
        self.assertEqual(build_res["slides"][1]["placeholder_binding"], "native_two_column_placeholder")
        # Slide 3 had empty image_path -> honest fallback card recorded
        self.assertEqual(len(build_res["figure_fallbacks"]), 1)

        # Re-open PPTX to confirm native editability and speaker notes
        prs = Presentation(str(out_pptx))
        self.assertEqual(len(prs.slides), 6)
        for slide in prs.slides:
            self.assertTrue(slide.has_notes_slide)
            self.assertIn("[Transition]", slide.notes_slide.notes_text_frame.text)
            self.assertIn("[Q&A Backup]", slide.notes_slide.notes_text_frame.text)

        # 4. Run 7-point automated audit (skip-render to isolate audit logic cleanly)
        audit_res = audit_and_render.audit_deck(
            pptx_path=out_pptx,
            paper_text_path=ingest_dir / "paper_text.json",
            evidence_map_path=ev_map_path,
            page_limit=6,
            duration_min=5.0,
        )
        self.assertEqual(audit_res["fail_count"], 0, msg=f"Unexpected audit fails: {audit_res['issues']}")
        self.assertEqual(audit_res["slide_count"], 6)

        audit_file = out_dir / "audit_report.json"
        audit_file.write_text(
            json.dumps({"audit": audit_res, "render": {"render_status": "skipped_in_unit_test", "preview_pngs": []}}),
            encoding="utf-8",
        )

        # 5. Pack contract-preserving result.json (including bootstrap check)
        result_path = out_dir / "result.json"
        boot = pack_result.bootstrap_result(SKILL_ROOT / "examples" / "sample_case.json", result_path)
        self.assertEqual(boot["status"], "partial")
        self.assertEqual(boot["case_id"], "demo-thermogate-001")

        packed = pack_result.pack_result(
            case_json_path=SKILL_ROOT / "examples" / "sample_case.json",
            out_path=result_path,
            pptx_path=out_pptx,
            evidence_map_path=ev_map_path,
            evidence_csv_path=ev_csv_path,
            evidence_verify_path=verify_path,
            audit_report_path=audit_file,
            build_report_path=build_rep_path,
        )
        self.assertEqual(packed["case_id"], "demo-thermogate-001")
        for req_key in ("case_id", "status", "pptx_path", "pdf_path", "preview_pngs", "slide_count", "evidence_map", "uncertainties"):
            self.assertIn(req_key, packed)
        self.assertEqual(packed["slide_count"], 6)
        self.assertGreaterEqual(len(packed["evidence_map"]), 6)
        self.assertEqual(packed["evidence_verification"]["overall_status"], "pass")

    def test_pdf_ingest_and_crop(self) -> None:
        pdf_path = self._make_sample_pdf_with_image()
        ingest_dir = self.tmp_dir / "pdf_ingest"
        res = paper_ingest.ingest_paper(pdf_path, ingest_dir, extract_figures=True)
        self.assertEqual(res["summary"]["pages"], 1)
        self.assertEqual(res["summary"]["extracted_raster_images"], 1)
        self.assertEqual(res["summary"]["figures_indexed"], 1)
        self.assertEqual(res["summary"]["tables_indexed"], 1)

        crop_out = self.tmp_dir / "crop.png"
        crop_info = paper_ingest.crop_pdf_region(pdf_path, 1, (0.05, 0.1, 0.65, 0.4), crop_out, dpi=150)
        self.assertTrue(crop_out.exists())
        self.assertGreater(crop_info["width_px"], 100)

        # Test inline pdf_region cropping inside build_deck + wrong-page quote detection in verify_evidence
        inline_plan = {
            "metadata": {"language": "en"},
            "slides": [
                {
                    "layout": "assertion_figure_split",
                    "title": "Inline PDF region crops Fig. 1 cleanly without external files",
                    "figure": {
                        "ref_id": "Fig. 1",
                        "pdf_region": {"pdf_path": str(pdf_path), "page": 1, "bbox_norm": [0.05, 0.12, 0.65, 0.38], "dpi": 150},
                        "caption": "Fig. 1 cropped directly from PDF",
                    },
                    "bullets": ["Achieves 94.2 ± 0.3% accuracy (n = 1200, p < 0.01)."],
                    "evidence": [
                        {
                            "ref_id": "Fig. 1",
                            "page": 1,
                            "verbatim": "Conceptual framework schematic of the proposed method",
                            "support": "direct",
                            "source_attribution": "this_paper",
                            "content_nature": "schematic_illustration",
                        }
                    ],
                    "speaker_notes": {"opening_transition": "Next.", "key_emphasis": "See Fig. 1.", "qa_backup": "p.1"},
                }
            ],
        }
        p_file = self.tmp_dir / "inline_plan.json"
        p_file.write_text(json.dumps(inline_plan), encoding="utf-8")
        v_pdf = verify_evidence.verify_plan_evidence(p_file, pdf_path=pdf_path)
        self.assertEqual(v_pdf["overall_status"], "pass")

        out_inline_pptx = self.tmp_dir / "inline_deck.pptx"
        b_inline = build_deck.build_deck(p_file, out_inline_pptx)
        self.assertEqual(len(b_inline["figure_fallbacks"]), 0, msg="Inline pdf_region should render real cropped image, not fallback")

    def test_audit_catches_defects(self) -> None:
        bad_plan = {
            "metadata": {"language": "en"},
            "slides": [
                {"layout": "title_slide", "title": "Cover", "speaker_notes": ""},
                {
                    "layout": "assertion_bullets_metrics",
                    "title": "Results",  # Generic title -> should warn
                    "bullets": ["Alpha beta gamma delta epsilon zeta eta theta"],
                    "evidence": [],  # Missing evidence -> should fail
                    "speaker_notes": "Alpha beta gamma delta epsilon zeta eta theta",  # Copy-paste -> should warn
                },
                {
                    "layout": "assertion_bullets_metrics",
                    "title": "Extra slide exceeding limit",
                    "bullets": ["Point one"],
                    "evidence": [{"ref_id": "Fig. 1", "page": 1, "source_attribution": "this_paper", "content_nature": "empirical_data"}],
                    "speaker_notes": "",  # Missing notes -> should fail
                },
            ],
        }
        plan_path = self.tmp_dir / "bad_plan.json"
        plan_path.write_text(json.dumps(bad_plan), encoding="utf-8")
        out_pptx = self.tmp_dir / "bad.pptx"
        ev_path = self.tmp_dir / "bad_ev.json"
        build_deck.build_deck(plan_path, out_pptx, evidence_map_out=ev_path)

        audit = audit_and_render.audit_deck(out_pptx, evidence_map_path=ev_path, page_limit=2)
        gates = {iss["gate"] for iss in audit["issues"]}
        self.assertIn("page_budget", gates)
        self.assertIn("assertion_title", gates)
        self.assertIn("evidence_binding", gates)
        self.assertIn("speaker_notes", gates)
        self.assertIn("notes_duplication", gates)
        self.assertEqual(audit["overall_status"], "fail")

    def test_submission_package_compliance(self) -> None:
        res = validate_submission.validate_submission(SKILL_ROOT)
        self.assertTrue(res["ok"], msg=f"Submission validation errors: {res['errors']}")
        self.assertLessEqual(res["file_count"], 50)
        self.assertLessEqual(res["total_bytes"], 2 * 1024 * 1024)

    def test_ref_id_catalog_crosscheck(self) -> None:
        ingest_dir = self.tmp_dir / "ingest"
        paper_ingest.ingest_paper(SKILL_ROOT / "examples" / "sample_paper.md", ingest_dir)
        base_evidence = {
            "page": 1,
            "verbatim": "Continuous edge vision workloads trigger SoC thermal limits (85 °C) within 3 minutes",
            "support": "direct",
            "source_attribution": "this_paper",
            "content_nature": "empirical_data",
        }

        def write_plan(name: str, ref_id: str) -> Path:
            p = self.tmp_dir / name
            p.write_text(json.dumps({
                "slides": [{
                    "layout": "assertion_bullets_metrics",
                    "title": "Assertion title",
                    "bullets": ["Point"],
                    "evidence": [{**base_evidence, "ref_id": ref_id}],
                }],
            }), encoding="utf-8")
            return p

        good = verify_evidence.verify_plan_evidence(
            write_plan("good.json", "Fig. 2"),
            paper_text_path=ingest_dir / "paper_text.json",
            catalog_path=ingest_dir / "evidence_catalog.json",
        )
        self.assertEqual(good["overall_status"], "pass", msg=good)

        good_subpanel = verify_evidence.verify_plan_evidence(
            write_plan("good_sub.json", "Fig. 2a"),
            paper_text_path=ingest_dir / "paper_text.json",
            catalog_path=ingest_dir / "evidence_catalog.json",
        )
        self.assertEqual(good_subpanel["overall_status"], "pass", msg=good_subpanel)

        bad = verify_evidence.verify_plan_evidence(
            write_plan("bad.json", "Fig. 9"),
            paper_text_path=ingest_dir / "paper_text.json",
            catalog_path=ingest_dir / "evidence_catalog.json",
        )
        self.assertEqual(bad["overall_status"], "review_needed")
        self.assertEqual(bad["ref_id_check_summary"]["not_in_catalog"], 1)

        # Empty catalog (e.g., scanned PDF with no parsed captions) should not false-fail
        empty_cat = self.tmp_dir / "empty_catalog.json"
        empty_cat.write_text(json.dumps({"figures": [], "tables": [], "equations": []}), encoding="utf-8")
        empty_res = verify_evidence.verify_plan_evidence(
            write_plan("empty_cat_plan.json", "Fig. 1"),
            paper_text_path=ingest_dir / "paper_text.json",
            catalog_path=empty_cat,
        )
        self.assertEqual(empty_res["overall_status"], "pass", msg=empty_res)

    def test_json_schema_contract_does_not_pollute(self) -> None:
        case = {
            "case_id": "schema-case-001",
            "output_contract": {
                "type": "object",
                "properties": {
                    "case_id": {"type": "string"},
                    "deck_file": {"type": "string"},
                    "preview_files": {"type": "array"},
                },
                "required": ["case_id", "deck_file", "preview_files"],
                "additionalProperties": False,
            },
        }
        case_path = self.tmp_dir / "schema_case.json"
        case_path.write_text(json.dumps(case), encoding="utf-8")
        out_path = self.tmp_dir / "result.json"
        res = pack_result.bootstrap_result(case_path, out_path)
        self.assertEqual(res["case_id"], "schema-case-001")
        self.assertIn("deck_file", res)
        self.assertIn("preview_files", res)
        self.assertNotIn("required", res)
        self.assertNotIn("additionalProperties", res)
        self.assertNotIn("type", res)


if __name__ == "__main__":
    unittest.main()
