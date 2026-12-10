# Paper-to-Academic-PPT (`paper-to-academic-ppt`)

An Agent Skill for converting academic papers (PDF, Markdown, LaTeX, DOCX, or plain text) into **speakable, natively editable, template-compliant, evidence-bound PowerPoint (`.pptx`) presentations** with real PDF/PNG previews and a 7-point automated QA audit.

## Highlights

- **Research Storyline Restructuring**: Uses the Assertion-Evidence model rather than pasting paper sections sequentially.
- **Per-Slide Scientific Provenance**: Binds every content slide to exact `Fig.` / `Table` / `Eq.` / `Sec.` / page references, explicitly separating `this_paper` vs. `prior_work` and `empirical_data` vs. `schematic_illustration`.
- **Template-First Compilation**: Inspects and preserves the input `.pptx`/`.potx` Slide Master, layouts, theme colors, fonts, and footer/slide-number safe zones.
- **Separated 5-Part Speaker Notes**: Generates pacing, transitions, visual emphasis cues, experimental conditions, and Q&A backup citations—checked against slide text via Jaccard overlap to prevent copy-pasting.
- **Real Rendering & 7-Point QA Gate**: Renders real PDF + per-slide PNG + contact-sheet previews via LibreOffice + PyMuPDF/`pdftoppm`, and verifies page/time budgets, geometry/overlaps, font floors, numeric fidelity, and `output_contract` preservation.
- **Graceful Exception Handling**: Transparently handles encrypted PDFs, scanned/low-text PDFs, vector figures, image-based formulas, insufficient placeholders, missing CJK fonts, and strict page limits without fabricating data.

## Directory Layout

```text
.
├── SKILL.md                              # Agent Skill entry point (YAML frontmatter + 6-phase workflow)
├── SUBMISSION.md                         # Competition summary (好任务 / 好作品 / 好效果)
├── README.md                             # Overview, installation, usage, limitations, maintenance
├── requirements.txt                      # Python & system tool dependencies
├── LICENSE                               # MIT License
├── references/
│   ├── storyline_and_evidence.md         # Storyline arc, Assertion-Evidence & fidelity rules
│   ├── template_and_layout.md            # Template compliance, safe-box geometry, CJK font fallback
│   ├── speaker_notes_guide.md            # 5-part speaker notes spec & pacing rules
│   └── output_contract_and_audit.md      # Harbor paths, result.json contract, 7-point QA & exceptions
├── scripts/
│   ├── paper_ingest.py                   # Multi-format paper ingestion, SHA-256 hashing, figure/table/metric indexing, PDF crop
│   ├── verify_evidence.py                # Independent PDF/text verbatim quote, page-locator & SHA-256 provenance verifier
│   ├── template_inspector.py             # PPTX/POTX master, layout, placeholder, theme & font forensics
│   ├── build_deck.py                     # Deterministic template-preserving PPTX compiler (native placeholders, inline pdf_region, CSV matrix)
│   ├── audit_and_render.py               # LibreOffice PDF/PNG rendering + 7-point automated QA gate
│   ├── pack_result.py                    # Contract-first bootstrap (--bootstrap) & atomic result.json assembler
│   └── validate_submission.py            # UTF-8/no-binary/size/frontmatter submission compliance checker
├── examples/
│   ├── README.md                         # Minimal demo instructions (explicitly marked as illustrative demo)
│   ├── sample_paper.md                   # Synthetic mini-paper demo input
│   ├── sample_case.json                  # Demo case.json with output_contract
│   ├── sample_slide_plan.json            # Demo evidence-bound slide_plan.json
│   └── sample_result.json                # Demo result.json structure
└── tests/
    └── test_pipeline.py                  # Automated unit & end-to-end integration tests
```

## Dependencies & Installation

Python 3.9+ is required. Install Python dependencies:

```bash
pip install -r requirements.txt
```

Optional system tools (checked dynamically at runtime; never assumed):
- **LibreOffice (`soffice`)**: Required for `.pptx -> .pdf` rendering.
- **Poppler (`pdftoppm`)**: Fallback for `.pdf -> .png` rendering if `pymupdf` is absent.
- **`fontconfig` (`fc-list`)**: Used by `template_inspector.py` to detect installed CJK/Latin fonts.

## Quickstart (Illustrative Demo)

See [`examples/README.md`](examples/README.md) for the complete 5-command walkthrough on `examples/sample_paper.md`.

Run automated self-tests (creates all temporary `.pptx`/`.pdf` artifacts in an OS temp directory and cleans up automatically):

```bash
python -m unittest discover -s tests -v
```

Validate submission package constraints (UTF-8 only, zero binaries, ≤ 50 files, ≤ 2 MB):

```bash
python scripts/validate_submission.py --dir .
```

## Submission Packaging Checklist (Q6)

- Root must contain `SKILL.md`, `SUBMISSION.md`, and (to claim the +5 GitHub bonus) `GITHUB_URL.txt` whose first line is an anonymous-accessible link to this project; the second line may give the relative path to this skill inside the repo.
- Ship only UTF-8 text files: no `.pdf/.docx/.pptx/.png/.zip` binaries, no symlinks, ≤ 50 files, ≤ 500 KB each, ≤ 2 MB total. Run `python scripts/validate_submission.py --dir .` before packaging.
- Generated `.pptx/.pdf/.png` artifacts belong in `/app/output` at runtime and must never be committed back into the submission directory.
- Remove any `__pycache__/` directories (created by running tests locally) before zipping.

## Scope, Limitations & Maintenance

- **Scope**: Paper-to-PPTX conversion, evidence mapping, template compliance, and QA auditing. Does not perform multi-paper literature synthesis or custom vector illustration redrawing.
- **Limitations**:
  - Automatic PDF figure extraction works best on embedded raster images; vector-only diagrams require passing normalized crop coordinates to `scripts/paper_ingest.py crop`.
  - Scanned/image-only PDFs require visual inspection of rendered `paper_pages/page_*.png` or an external OCR tool if installed in the container.
  - Real PDF/PNG preview rendering requires LibreOffice (`soffice`) in the execution environment; otherwise `audit_and_render.py` truthfully reports `libreoffice_unavailable`.
- **Maintenance**: All scripts use standard library + minimal well-maintained packages (`python-pptx`, `Pillow`, `pymupdf`) with graceful fallbacks. Extend layouts by adding handlers in `scripts/build_deck.py` and corresponding checks in `scripts/audit_and_render.py`.
