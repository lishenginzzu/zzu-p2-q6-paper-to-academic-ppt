# Storyline Restructuring & Evidence Binding Guide

This reference defines how to convert an academic paper into a speakable, evidence-bound slide sequence without copying paper sections verbatim.

## 1. Storyline Arc (Research Logic, Not Section Order)

Never dump paper sections sequentially (`1. Intro -> 2. Related Work -> 3. Method -> ...`). Reconstruct the narrative around **one research question -> one core claim -> empirical proof -> honest boundary**:

| Storyline Stage | Core Question Answered | Recommended Layout | Target Share of Deck |
| :--- | :--- | :--- | :---: |
| 1. Title & Positioning | What problem, what paper, who/where? | `title_slide` | 1 slide |
| 2. Problem & Research Gap | Why do existing approaches fail? (Cite prior work explicitly) | `two_column_compare` or `assertion_bullets_metrics` | 1–2 slides |
| 3. Core Idea / Framework | What is our high-level mechanism? (Mark as **Schematic / Method**) | `assertion_figure_split` | 1 slide |
| 4. Key Technical Details | How does the core formulation/algorithm work? (Preserve variables & units) | `assertion_figure_split` or `assertion_bullets_metrics` | 1–2 slides |
| 5. Experimental Protocol | What datasets, baselines, metrics, sample sizes (`n`), and conditions? | `assertion_bullets_metrics` or `assertion_table` | 1 slide |
| 6. Main Empirical Results | Does it work? Exact numbers, units, error bars, `[This Paper]` vs `[Prior Work]` | `assertion_table` or `assertion_figure_split` | 1–3 slides |
| 7. Ablation / Mechanism Proof | Why does it work, and where are the trade-offs? | `multi_figure_grid` or `assertion_figure_split` | 1–2 slides |
| 8. Limitations & Takeaway | What are the boundary conditions, threats to validity, and key contributions? | `summary_limitations` | 1 slide |

### Adapting to Fixed `page_limit`, `duration_min`, and `audience`
- **Strict page cap**: Never exceed `page_limit`. If `page_limit` is tight (e.g., 6–8 slides), merge Stages 3+4 and Stages 5+6, and offload secondary details into `speaker_notes.qa_backup`.
- **Audience calibration**:
  - *Domain experts / thesis committee*: keep equations, statistical tests (`p`, `CI`, `n`), ablation evidence, and threats to validity.
  - *Cross-disciplinary / general faculty*: lead with concrete problem impact, explain notation in plain terms, focus on 1–2 headline metrics.
- **Pacing rule**: Allocate ~45–75 seconds per content slide (and ~20–30s for the title slide) so `sum(target_seconds)` matches `duration_min * 60` within ±15%.

## 2. Assertion-Evidence Slide Design Rules

1. **Assertion Title (Action Title)**:
   - Every content slide title MUST be a single concise takeaway sentence (≤ 22 Chinese chars or ≤ 15 English words) summarizing the claim proven on that slide.
   - **Bad**: `"Experimental Results"` / `"实验结果"`
   - **Good**: `"Method X cuts MAE by 23.4% on Benchmark-A (n=1,200)"` / `"所提框架将 MAE 降低 23.4%（Benchmark-A, n=1,200）"`
2. **Slide Density Ceiling**:
   - At most **3–4 concise bullets** per slide (≤ 20 English words or ≤ 32 Chinese chars per bullet), OR a native table / figure paired with 2–3 key callouts.
   - Move narrative prose, derivations, and Q&A defenses into `speaker_notes`.

## 3. Non-Negotiable Scientific Fidelity Rules

Every content slide MUST include a non-empty `evidence` array in `slide_plan.json` with:
- `ref_id`: exact identifier from the paper (`Fig. 2`, `Table 1`, `Eq. (3)`, `Sec. 4.1`, `p. 6`). Never cite a figure or table that does not exist in `evidence_catalog.json`.
- `page`: 1-based page number in the source paper.
- `source_attribution`: MUST be one of:
  - `"this_paper"` — results, methods, or measurements produced by the paper itself.
  - `"prior_work"` — cited literature or baseline limitations.
  - `"mixed_comparison"` — direct table/plot comparing this paper against baselines (explicitly highlight/label which row/bar is `"This Paper"`).
- `content_nature`: MUST be one of:
  - `"empirical_data"` — experimental measurements, benchmark metrics, statistical plots.
  - `"schematic_illustration"` — conceptual diagrams, architecture pipelines, mechanism illustrations (NEVER present a schematic as measured data!).
  - `"theoretical_derivation"` — theorems, equations, proofs.
  - `"protocol_setup"` — datasets, hardware, hyperparameters, experimental conditions.
  - `"limitation_scope"` — boundary conditions, failure modes, assumptions.
- `exact_metrics`: preserve exact digits, `±` uncertainty, `%`, physical units (`nm`, `ms`, `MPa`, `°C`), sample size (`n`), and experimental conditions. Never silently round or drop units.
- **Derived numbers**: if a slide shows a computed delta (e.g., `89.2 − 77.6 = 11.6 °C`), keep both source numbers verbatim and label the result as `derived`; `audit_and_render.py` flags numbers that do not appear verbatim in `paper_text.json`, so offload the arithmetic to speaker notes or annotate it in the slide's `uncertainties`.
- `uncertainties`: explicitly state if a figure crop failed, a value was read from a low-res plot, or a condition was not reported in the source paper.
