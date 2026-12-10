# Template Compliance, Layout Geometry & Cross-Platform Font Guide

## 1. Template-First Principle (Never Override the Slide Master)

1. Always run `scripts/template_inspector.py` on the case's `.pptx` / `.potx` template or starter deck **before** drafting `slide_plan.json`.
2. Open the template directly in `build_deck.py` (`--template <path>`):
   - Preserve the Slide Master, Slide Layouts, theme colors (`accent1`–`accent6`, `dk1`), background graphics, logos, and footer/slide-number placeholders.
   - If the template contains sample placeholder slides, `build_deck.py` cleanly removes them (`clear_existing=True`) while keeping the master intact.
   - If the task asks to **edit/adapt a starter deck**, pass `--keep-existing` or map the revised slides cleanly onto the starter deck's layouts and record every modification in `revision_log.json`.
3. Never draw full-slide opaque rectangles over the slide master. Never place content over `FOOTER`, `DATE`, or `SLIDE_NUMBER` placeholders.

## 2. Safe Content Box & Placeholder Insufficiency Handling

Many real academic templates only provide `Title Slide`, `Title and Content` (1 body placeholder), and `Title Only`:
- `template_inspector.py` computes a `safe_content_box` per layout bounded strictly below the title placeholder (`bottom + 0.12 in`) and above the footer/slide-number zone (`min(footer_top - 0.12 in, slide_h - 0.45 in)`).
- When a slide requires 2 columns (`two_column_compare`, `assertion_figure_split`, `summary_limitations`) or a 2–3 panel figure grid (`multi_figure_grid`), `build_deck.py` subdivides `safe_content_box` mathematically with explicit gutters (`0.22–0.28 in`), preventing overlaps and empty `"Click to add text"` ghosts.

## 3. Handling Long Titles, Multi-Figure Panels, and Big Tables

| Edge Case | Required Strategy |
| :--- | :--- |
| **Long Assertion Title** | Tighten wording to ≤ 22 CJK chars / ≤ 15 EN words. `build_deck.py` steps font size from `23pt -> 21pt -> 20pt` (never below `20pt`) and enables `word_wrap=True`. |
| **Multi-Figure Panels** | Use `multi_figure_grid` (max 3 panels per slide) with individual captions and aspect-ratio-locked scaling. Never stretch/distort aspect ratios. If a paper figure has 6 subpanels, crop only the 2–3 subpanels directly proving the slide's assertion via `paper_ingest.py crop`. |
| **Large Paper Tables** | Never dump a 15-row × 10-column table onto one slide. Extract the **key rows** (top 2–3 baselines + This Paper) and **key columns** (≤ 5–6 cols), keep font ≥ `11pt`, highlight This Paper's row, and note `"Selected rows from Table X; full table in paper p. Y"` in the source badge and speaker notes. |
| **Image-Based Formulas** | If an equation is an embedded raster image in PDF, crop it at high DPI (≥ 220 DPI) and place with `content_nature: "theoretical_derivation"`, OR transcribe into verified Unicode/plain math with explicit variable definitions and units. |
| **Figure Extraction Failure** | If a PDF figure cannot be extracted (vector-only without crop coordinates, corrupted xref, or missing file), `build_deck.py` renders an honest structured reference card (`[Fig. X — Visual Reference]`) and logs it in `build_report.json` + `result.json.uncertainties`. Never fabricate synthetic plots pretending to be the paper's figure. |

## 4. Typography Floor & Cross-Platform Font Matrix

Minimum font floors enforced by `build_deck.py` and checked by `audit_and_render.py`:
- **Slide Title**: ≥ `20 pt` (bold)
- **Body Bullets**: ≥ `14 pt`
- **Table Cells**: ≥ `11 pt`
- **Source / Caption Strip**: ≥ `9.5 pt`

### Font Substitution & LibreOffice PDF Safety
Linux Harbor containers often lack proprietary Windows/macOS fonts (`Microsoft YaHei`, `SimSun`, `Calibri`, `PingFang SC`), causing LibreOffice PDF export to reflow text or render tofu boxes (`□□□`).
- `template_inspector.py` queries `fc-list` and selects an installed font fallback automatically:
  - **CJK fallback order**: `Noto Sans CJK SC` → `Noto Sans SC` → `Source Han Sans SC` → `WenQuanYi Zen Hei` → `WenQuanYi Micro Hei` → `Microsoft YaHei`.
  - **Latin fallback order**: `Calibri` → `Arial` → `Carlito` → `Liberation Sans` → `DejaVu Sans` → `Noto Sans`.
- Always visually inspect rendered PNGs (`previews/slide_*.png` or `preview_grid.png`) to verify zero CJK tofu, zero text clipping, and zero bullet symbol corruption.
