---
name: paper-to-academic-ppt
description: Convert an academic paper (PDF, Markdown, LaTeX, DOCX, or text) into a speakable, natively editable, template-compliant academic PowerPoint (.pptx) presentation with assertion-evidence slide restructuring, per-slide paper provenance mapping, distinct structured speaker notes, real PDF/PNG preview rendering, and a 7-point automated fidelity audit. Trigger whenever converting a research paper into slides, adapting a paper deck to a target .pptx/.potx template or starter deck, or auditing academic slide evidence and layout.
---

# Paper-to-Academic-PPT Skill

Transform a research paper into a **speakable, editable, template-compliant, evidence-bound academic presentation** (`*.pptx` + real `.pdf`/`.png` previews + `evidence_map.json` + contract-preserving `result.json`).

## 1. Scope & Task Boundary

- **In scope**: Restructuring a paper's research storyline into Assertion-Evidence slides; extracting and binding paper figures, tables, equations, numbers, units, and conditions; adapting strictly to a provided `.pptx`/`.potx` template or starter deck; generating value-added 5-part speaker notes separate from slide text; rendering real PDF/PNG previews; running automated 7-point QA; preserving `/input/case.json`'s `output_contract`.
- **Out of scope**: Deep literature-review synthesis beyond the provided paper, bespoke scientific vector illustration redrawing, or manuscript copy-editing. Never fabricate scientific numbers, figures, or render results.

## 2. Harbor Execution Paths & Budget Discipline

- **Skill root**: `/skills/weekly-skill` (scripts in `scripts/`, guides in `references/`)
- **Inputs**: `/input/case.json`, `task.md`, paper files, and template/starter `.pptx`
- **Environment check**: Read `environment/resources.yaml` first; never assume a tool exists without checking.
- **Working directory**: `/app/work`
- **Final outputs**: `/app/output` (`.pptx`, `.pdf`, `previews/slide_*.png`, `preview_grid.png`, `evidence_map.json`, `audit_report.json`, `build_report.json`, `result.json`)
- **Budget discipline** (64 requests, 900 s, 16384 tokens/response): Produce a complete, verified **v1** deck + previews + `result.json` by turn ~15–20, then run one targeted **v2** refinement pass to resolve audit warnings or visual glitches, logging changes in `/app/work/revision_log.json`.

## 3. End-to-End 6-Phase Workflow

### Phase 0: Contract-First Bootstrap & Environment Lock
1. Read `environment/resources.yaml`, `/input/case.json`, and `task.md`.
2. Immediately initialize `/app/output/result.json` with `case_id` and every field from `output_contract` set to honest `partial` status (atomic write), so the contract is valid even before building slides:
```bash
python /skills/weekly-skill/scripts/pack_result.py \
  --bootstrap \
  --case-json /input/case.json \
  --out /app/output/result.json
```
3. Extract and lock immutable parameters: `audience`, `duration_min`, `page_limit`, `language`, paper path(s), and template/starter deck path. Never invent constraints when specified in the case; if omitted, log the assumption in `result.json.uncertainties`.

### Phase 1: Paper Ingestion & Evidence Indexing
Run `scripts/paper_ingest.py` on the real paper file(s) (never assume a pre-parsed answer layer):
```bash
python /skills/weekly-skill/scripts/paper_ingest.py \
  --input <paper_path> \
  --out-dir /app/work/ingest
```
- Outputs `/app/work/ingest/paper_text.json`, `evidence_catalog.json`, and extracted raster figures in `/app/work/ingest/extracted_figures/`.
- For vector figures in PDFs (not extracted as standalone rasters), inspect rendered page PNGs or use high-DPI normalized cropping:
```bash
python /skills/weekly-skill/scripts/paper_ingest.py crop \
  --pdf <paper_pdf> --page <N> --bbox <x0> <y0> <x1> <y1> \
  --out /app/work/ingest/extracted_figures/fig_<N>.png --dpi 220
```

### Phase 2: Template & Starter-Deck Forensics
If a template or starter `.pptx`/`.potx` is provided, run `scripts/template_inspector.py`:
```bash
python /skills/weekly-skill/scripts/template_inspector.py \
  --template <template_pptx> \
  --out /app/work/template_profile.json
```
- Inspect `role_recommendations`, `safe_content_box`, `theme.colors`, `font_audit` (installed CJK/Latin fallbacks), and `existing_slides` (when editing a starter deck).
- Read `references/template_and_layout.md` before designing slide layouts.

### Phase 3: Storyline Restructuring & Evidence-Bound `slide_plan.json`
Read `references/storyline_and_evidence.md` and `references/speaker_notes_guide.md`, then author `/app/work/slide_plan.json`:
1. **Research Storyline (NOT section dump)**: Organize as `Title -> Problem & Gap -> Core Framework [Schematic] -> Key Mechanism -> Experimental Protocol -> Main Results [Empirical] -> Ablation/Mechanism -> Limitations & Takeaway`, compressed to strictly obey `page_limit` and `duration_min`.
2. **Assertion Titles**: Every content slide title MUST be a 1-sentence takeaway (≤ 22 CJK chars / ≤ 15 EN words), never a generic heading like `"Results"` or `"实验结果"`.
3. **Strict Provenance, Verbatim Quotes & Distinction**:
   - Every content slide MUST have `evidence[]` with `ref_id` (existing in `evidence_catalog.json`), `page`, `verbatim` (short exact quote from that page for automated verification), `support` (`"direct"` | `"bounded_synthesis"` | `"inference"` | `"context"`), `source_attribution` (`"this_paper"` | `"prior_work"` | `"mixed_comparison"`), and `content_nature` (`"empirical_data"` | `"schematic_illustration"` | `"theoretical_derivation"` | `"protocol_setup"` | `"limitation_scope"`).
   - Never mix schematic illustrations with empirical data, or prior-work results with this paper's results.
   - Preserve exact numbers, `±` uncertainty, `%`, physical units, sample size `n`, and experimental conditions.
4. **Separate 5-Part Speaker Notes**: Populate `target_seconds`, `opening_transition`, `key_emphasis`, `methodology_or_data_context`, `qa_backup` (with exact paper citation), and `closing_bridge`. Never copy-paste slide bullets into notes.
5. **Supported Layouts & Inline PDF Figure Cropping**: `title_slide`, `assertion_figure_split`, `assertion_table`, `two_column_compare`, `multi_figure_grid`, `assertion_bullets_metrics`, `summary_limitations`. For PDF vector figures or sub-panels, either point `figure.image_path` to an extracted asset or set inline `figure.pdf_region: {"pdf_path": "<paper.pdf>", "page": N, "bbox_norm": [x0, y0, x1, y1]}` so `build_deck.py` crops directly at 220 DPI.

### Phase 3.5: Independent Pre-Build Evidence & Quote Verification
Before compiling the PPTX, verify every cited page number and `verbatim` quote against the real source PDF (or `paper_text.json`):
```bash
python /skills/weekly-skill/scripts/verify_evidence.py \
  --plan /app/work/slide_plan.json \
  --pdf <paper_pdf> \
  --catalog /app/work/ingest/evidence_catalog.json \
  --out /app/output/evidence_verify_report.json
```
*(For Markdown/DOCX/LaTeX inputs, pass `--paper-text /app/work/ingest/paper_text.json` instead of `--pdf`; keep `--catalog`.)* Fix any `page_out_of_range`, `quote_not_found_on_cited_page` (using `alternative_pages` hints), or `ref_id_not_in_catalog` (a cited Fig./Table number absent from `evidence_catalog.json`) before compiling.

### Phase 4: Deterministic Template-Compliant Compilation
Compile `/app/work/slide_plan.json` into a natively editable `.pptx`, prioritizing native template body placeholders first and emitting both `evidence_map.json` and reviewer-friendly `evidence_matrix.csv`:
```bash
python /skills/weekly-skill/scripts/build_deck.py \
  --plan /app/work/slide_plan.json \
  --out /app/output/<deck_name>.pptx \
  --template <template_pptx> \
  --template-profile /app/work/template_profile.json \
  --evidence-map-out /app/output/evidence_map.json \
  --evidence-csv-out /app/output/evidence_matrix.csv \
  --build-report-out /app/output/build_report.json
```
- Omit `--template` and `--template-profile` only when no template is supplied.
- When the case supplies a starter deck to adapt: keep `--template <starter>.pptx`; by default `build_deck.py` clears sample slides and rebuilds the paper storyline on the starter deck's preserved Slide Master and layouts. Only pass `--keep-existing` if the task explicitly asks to retain and extend existing slides (new slides are then appended after them).
- All text, tables, callouts, and speaker notes are native editable PowerPoint elements; master, theme, and footer zones are preserved.

### Phase 5: Real Rendering, Visual Inspection & 7-Point Audit Gate
Run `scripts/audit_and_render.py`:
```bash
python /skills/weekly-skill/scripts/audit_and_render.py \
  --pptx /app/output/<deck_name>.pptx \
  --out-dir /app/output \
  --paper-text /app/work/ingest/paper_text.json \
  --evidence-map /app/output/evidence_map.json \
  --page-limit <page_limit> \
  --duration-min <duration_min>
```
- Converts `.pptx` → `.pdf` (LibreOffice) and `.pdf` → `previews/slide_*.png` + `preview_grid.png`.
- Inspect `audit_report.json` (7 gates: page/time budget, template integrity, bounds/overlap geometry, readability/density/assertion titles, numeric & evidence fidelity, notes anti-duplication, render/font safety) and visually inspect rendered PNGs if image reading is available.
- Fix any `fail` or actionable `warn` in `slide_plan.json`, re-run Phase 4 + Phase 5, and record the diff in `/app/work/revision_log.json`.

### Phase 6: Contract-Preserving `result.json` Assembly
Run `scripts/pack_result.py` so **100% of original `output_contract` fields and `case_id`** are preserved:
```bash
python /skills/weekly-skill/scripts/pack_result.py \
  --case-json /input/case.json \
  --out /app/output/result.json \
  --pptx /app/output/<deck_name>.pptx \
  --evidence-map /app/output/evidence_map.json \
  --evidence-csv /app/output/evidence_matrix.csv \
  --evidence-verify /app/output/evidence_verify_report.json \
  --audit-report /app/output/audit_report.json \
  --build-report /app/output/build_report.json \
  --revision-log /app/work/revision_log.json
```
- Pass `--overrides /app/work/result_overrides.json` if the case's `output_contract` requires extra domain-specific fields.

## 4. Exception Handling & Truthfulness Rules

See `references/output_contract_and_audit.md` for full taxonomy. Key rules:
- **Encrypted PDF**: Attempt empty-password unlock; if locked, check sidecar text/abstract; never fabricate content; log in `uncertainties`.
- **Scanned / Low-Text PDF**: Use rendered `paper_pages/page_*.png` for visual reading/OCR; flag uncertain transcriptions.
- **Figure Extraction Failure**: Try `paper_ingest.py crop`; if still unavailable, allow `build_deck.py`'s honest structured reference card and log in `uncertainties`. Never fabricate fake charts.
- **Image-Based Formulas**: Crop at ≥ 220 DPI or transcribe carefully with explicit variable definitions and units.
- **Insufficient Placeholders / Missing Fonts / Page Overflow**: Handled automatically via `safe_content_box` subdivision, `fc-list` font fallback, and storyline compression into `qa_backup`.
- **LibreOffice Unavailable**: Report `render_status: "libreoffice_unavailable"` honestly; never claim PDF/PNGs exist when they do not.

## 5. Reference Files

- `references/storyline_and_evidence.md` — Storyline arc, Assertion-Evidence rules, attribution & schematic/data separation
- `references/template_and_layout.md` — Template master preservation, safe-box geometry, long titles, big tables, CJK font matrix
- `references/speaker_notes_guide.md` — 5-part speaker notes schema, anti-duplication threshold, time pacing
- `references/output_contract_and_audit.md` — Harbor paths, `result.json` contract rules, 7-point QA gate, exception taxonomy
- `examples/README.md` — Illustrative minimal demo (clearly labeled as demo, NOT official case output)
