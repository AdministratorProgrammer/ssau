# Lab 3.1 — presentation package

**Article:** Liang et al., *Internet’s Invisible Enemy: Detecting and
Measuring Web Cache Poisoning in the Wild*, ACM CCS 2024.

## Presentations

- `WCP_HCache_presentation_v1.pptx` — 12-slide deck, English, plain built-in
  PowerPoint styles, speaker notes on every slide.
- `WCP_HCache_presentation_v2_ru.pptx` — Russian version of the same 12-slide
  deck. Same simple PowerPoint layouts, native table and chart, no animations.

Both decks use one method (HCache) and one experiment (Tranco Top 1,000).
There are no `Adapted from` captions and no arrow glyphs; all arrows are shapes.

## Generators

- `build_presentation.py` — rebuilds the English deck.
- `build_presentation_ru.py` — rebuilds the Russian deck.

## Supporting files

- `presentation_plan.md` — two-level plan with slide numbers and timing.
- `annotate_zotero.py` — adds 14 yellow highlights with Russian comments.
- `fix_zotero_duplicate_annotations.py` — copies those 14 highlights to the
  duplicate copy of the article in Zotero (run only with Zotero closed).
- `zotero_annotations_report.md` — list of all highlights and their comments.
- `report_script_ru.md` — full Russian speaker script with timing and a short
  explanation of the topic.

Run the Zotero scripts only when Zotero is fully closed; each creates a backup.

Title slide is filled in: Комаров Александр Евгеньевич, 6114-100503D.
Before submitting: get peer review, then save the revised deck as `..._final.pptx`.
