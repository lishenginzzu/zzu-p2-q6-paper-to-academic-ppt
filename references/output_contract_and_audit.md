# Harbor Output Contract, 7-Point Audit Gate & Exception Taxonomy

## 1. Harbor Container Paths & Execution Budget

- **Installed Skill**: `/skills/weekly-skill` (loaded from `/app/submission/SKILL.md`)
- **Inputs**: `/input/case.json`, `task.md`, and provided paper/template/material files
- **Environment inventory**: check `environment/resources.yaml` first to verify available CLI tools and Python packages
- **Working directory**: `/app/work` (store `paper_text.json`, `evidence_catalog.json`, `template_profile.json`, `slide_plan.json`, `extracted_figures/`, `revision_log.json`)
- **Final output directory**: `/app/output` (store final `.pptx`, rendered `.pdf`, `previews/slide_*.png`, `preview_grid.png`, `evidence_map.json`, `audit_report.json`, `build_report.json`, and `result.json`)
- **Budget discipline**: **64 model requests, 900 seconds, 16384 tokens/response**.
  - Checkpoint early: produce a valid v1 `.pptx` + `evidence_map.json` + `audit_report.json` + `result.json` by ~turn 15–20, then iterate once (v2) to fix any audit warnings or visual glitches.

## 2. `result.json` Contract Preservation

Never overwrite or drop keys from `/input/case.json`'s `output_contract`.
Always use `scripts/pack_result.py`:
- Copies `case_id` and every field declared in `output_contract`.
- Fills real artifact paths (`pptx_path`, `pdf_path`, `preview_pngs`, `evidence_map_path`, `audit_report_path`).
- Records truthful `status`, `render_status`, `uncertainties`, and `revisions`.
- If the case's `output_contract` expects custom domain-specific keys, pass them via `--overrides /app/work/result_overrides.json` so both original contract keys and custom keys are 100% populated.
- `pack_result.py` recognizes both plain-dict contracts (`{"pptx_path": null, ...}`) and JSON-Schema contracts (`{"type": "object", "properties": {...}, "required": [...]}`). Schema keywords are never copied into `result.json` as data fields; only the declared `properties`/`required`/`fields` are instantiated.

## 3. Seven-Point Automated QA Gate (`scripts/audit_and_render.py`)

| Gate | What It Verifies | Fix Action on Fail/Warn |
| :--- | :--- | :--- |
| 1. Page & Time Budget | `slide_count <= page_limit`; `sum(target_seconds)` within ±25% of `duration_min` | Merge low-priority slides; move extras to `qa_backup` |
| 2. Template Integrity | Loaded provided template; master & layouts preserved | Verify `--template` passed to `build_deck.py` |
| 3. Geometry & Overlap | Zero out-of-bounds shapes; zero >18% shape-to-shape overlaps | Trim bullet count or switch layout (`assertion_figure_split` / `two_column_compare`) |
| 4. Readability & Density | Body font ≥ 14pt; CJK ≤ 220 / EN ≤ 140 words; no generic topic titles | Rewrite generic titles into 1-sentence assertions; move prose to notes |
| 5. Numeric & Evidence Fidelity | Every content slide has `evidence` + `source_attribution` + `content_nature`; numbers cross-checked against `paper_text.json`; cited Fig./Table numbers cross-checked against `evidence_catalog.json` (`verify_evidence.py --catalog`) | Correct any misquoted value/unit, non-existent figure/table number, or annotate derived deltas explicitly |
| 6. Speaker Notes Quality | Every slide has notes; Jaccard overlap with slide text ≤ 0.72 | Add transition, visual cue, condition context, and Q&A backup |
| 7. Render & Font Safety | Real PDF + PNG previews rendered via LibreOffice + PyMuPDF/pdftoppm; installed font verified | Switch to `recommended_cjk_fallback` / `recommended_latin_fallback` and re-render |

## 4. Exception Handling Taxonomy (Truthful Degradation, Never Fabrication)

| Exception | Detection | Required Behavior |
| :--- | :--- | :--- |
| **Encrypted PDF** | `paper_ingest.py` logs `encrypted_pdf` | Attempt empty-password unlock; if still locked, check sidecar text/abstract files; never fabricate content; record in `result.json.uncertainties`. |
| **Scanned / Image-Only PDF** | `is_low_text: true` (<40 chars/page) | `paper_ingest.py` renders `paper_pages/page_*.png`; inspect visually or run OCR if available; mark uncertain numbers explicitly. |
| **Figure Extraction Failure** | Missing/corrupt image or vector-only figure | Try `paper_ingest.py crop --pdf ... --page N --bbox ...`; if still unavailable, let `build_deck.py` render an honest structured reference card and log in `uncertainties`. |
| **Image-Based Formulas** | Wide/thin raster flagged `possible_formula_image` | Embed high-DPI crop or transcribe carefully with explicit `source_type` note. |
| **Insufficient Placeholders** | Template lacks 2-column or multi-figure layout | `build_deck.py` subdivides `safe_content_box` mathematically without modifying Slide Master. |
| **Missing Fonts** | `template_inspector.py` lists `missing_template_fonts` | Use `recommended_cjk_fallback` / `recommended_latin_fallback` and verify rendered PNGs. |
| **Exceeds Page Limit** | Draft outline > `page_limit` | Merge secondary method/ablation slides; preserve full details in `speaker_notes.qa_backup`. |
| **LibreOffice Absent** | `audit_and_render.py` reports `libreoffice_unavailable` | Check `environment/resources.yaml` for alternate path; never claim PDF/PNGs were rendered if they do not exist. |
