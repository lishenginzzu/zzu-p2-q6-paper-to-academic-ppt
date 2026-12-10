# Structured Speaker Notes & Oral Delivery Guide

## 1. Core Principle: Separation of Concerns

Slides are **visual anchors** (assertion headline + visual/table proof + minimal keywords).  
Speaker notes are the **oral script and defense layer**.

**Anti-Duplication Rule**: Speaker notes MUST NOT merely copy-paste the slide's bullet points. `audit_and_render.py` computes token Jaccard overlap between each slide's on-slide text and its speaker notes and flags any slide with Jaccard > `0.72`.

## 2. Five-Part Speaker Notes Schema

In `slide_plan.json`, every slide's `speaker_notes` object should populate these fields:

```json
"speaker_notes": {
  "target_seconds": 60,
  "opening_transition": "Connect directly from the previous slide's gap or finding.",
  "key_emphasis": "Direct the audience's eye (e.g., 'Look at the orange curve in Fig. 2b...') and state why the delta matters.",
  "methodology_or_data_context": "State experimental conditions, units, sample size (n), statistical significance, and baseline fairness.",
  "qa_backup": "Anticipate 1 tough reviewer/audience question and provide the exact paper citation (Sec./Table/Fig./p.) to answer it.",
  "closing_bridge": "One-sentence lead-in to the next slide's assertion."
}
```

`build_deck.py` formats these cleanly into each slide's native PowerPoint `notes_slide` so presenters can read them in Presenter View or export them directly.

## 3. Pacing & Time Budget Allocation

Given `duration_min` (e.g., 10 min = 600s) and `page_limit` (e.g., 10 slides):
- **Title slide**: 20–30s (hook + core thesis in 2 sentences).
- **Motivation / Problem**: 45–60s.
- **Method / Mechanism**: 60–90s per slide (spend time walking through the schematic step-by-step).
- **Main Results / Ablation**: 60–75s per slide (walk axes, units, baseline comparison, then takeaway).
- **Limitations & Takeaway**: 45–60s (end on the single message the audience should remember).
- Keep `sum(target_seconds)` within ±15% of `duration_min * 60`.
