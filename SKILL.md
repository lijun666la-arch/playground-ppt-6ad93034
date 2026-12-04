---
name: source-bound-slides
description: Generate, adapt, or locally edit scientific presentations from actual papers, data, work orders, and PPTX templates. Use when a task requires an editable academic deck with a fixed slide count, template inheritance, speaker notes, page-level evidence, PDF/PNG rendering, and a structured result.json.
---

# Source-bound scientific slides

Produce a real editable presentation, not a textual promise. The source files and work order are authoritative; never infer scientific content from a filename, discipline label, or this Skill's examples. The examples are synthetic interface fixtures, not answers to evaluation cases.

## Runtime contract and budget

At evaluation time, read `/input/case.json`, `/input/task.md`, `/input/material.json`, and `/input/artifacts/slide-workorder.json` when present. Locate the actual `target-template.pptx`, `starting-deck.pptx`, papers, tables, and figures rather than assuming that any one exists. Work under `/app/work` and deliver under `/app/output`.

The installed Skill root is `/skills/weekly-skill`. Use `python3`; the bundled build and validation scripts require `python-pptx`. PDF extraction/rendering and Office export depend on the tools actually available in the case environment. Read `environment/resources.yaml` if present and check executable availability. Do not claim a missing renderer or dependency worked.

Budget checkpoints for the 900-second run:

- By 120 s: inventory inputs, write an honest partial `result.json`, extract source text, and identify the exact output contract.
- By 300 s: freeze the slide plan and page-level evidence map.
- By 620 s: write the native PPTX and attempt the first PDF/PNG render.
- By 800 s: validate, repair concrete errors, and record changes.
- Remaining time: preserve the best valid artifacts and truthful status; do not start an unverified rebuild.

Read [references/runtime-contract.md](references/runtime-contract.md) for file schemas and script commands. Read [references/scientific-slides.md](references/scientific-slides.md) before choosing claims, figures, and page order.

## 1. Inspect and preserve the contract

Set the Skill root and run the inventory from the actual case files:

```bash
SKILL_HOME="${SKILL_HOME:-/skills/weekly-skill}"
python3 "$SKILL_HOME/scripts/inspect_case.py" --input /input --work /app/work --output /app/output
```

Read `/app/work/input_inventory.json` and the actual JSON files. Preserve `case_id` and every root key listed by the original `output_contract`, including keys whose value must temporarily be null. Determine from the work order:

- requested mode (`generate`, `edit`, or `adapt`), exact final slide count, audience, language, and speaking time;
- required source preservation, permitted deletions/reordering, and whether a starting deck must remain the editing base;
- required template, layouts, master, footer, fonts, colors, and protected objects;
- requested figures, required sections, forbidden changes, and output naming rules.

`inspect_case.py` creates `/app/output/result.json` with `status: partial` only when no result exists. Update this file incrementally; never overwrite a later valid result with the scaffold.

## 2. Extract claims and visuals with locators

Use the actual PDF or research material. Prefer `pdftotext -layout` for text and `pdftoppm` for page inspection; use the provided OCR tool only when text extraction is insufficient. Record source path, PDF page, section, table/figure number, caption, and nearby qualifier for each candidate claim. For source decks, record slide number and shape name. For data tables, record sheet/table, row/column or cell range.

Copy values with their signs, significant figures, units, conditions, uncertainty, and comparison direction. Distinguish reported results from interpretation. Do not replace missing values with plausible numbers, silently round, fabricate citations, or generate an unsupported scientific curve.

Use original figures when exact graphical features matter. Crop only empty margins or clearly separable panels and record the source page/panel. Replot only when underlying numerical values are actually available and the work order permits it; preserve the value-to-series mapping and provide native chart data or a reproducible script. Never use a decorative placeholder as a scientific figure.

If source evidence is incomplete, narrow the page claim and add an explicit exception. A partial deck with traceable claims is preferable to a polished but unsupported one.

## 3. Freeze the page plan before styling

Write `/app/work/deck_spec.json` and `/app/work/content_map.json`. Each final slide must have one narrative role and one page-level claim, with:

- slide number, layout name/index, concise title, and page role;
- audience-appropriate takeaways rather than copied abstract paragraphs;
- visual/table/chart binding and its source locator;
- speaker notes containing the explanation, transitions, and source citations;
- evidence entries that identify exactly which claim each source supports;
- intended time and any preserve/change/delete operation for an existing deck.

Match the requested slide count exactly, counting title and closing slides according to the work order. Allocate enough slides to the principal results; do not let background displace the evidence. Do not change scientific meaning when compressing or translating.

For a local edit, use a copy of the actual starting deck and the smallest sufficient change. Record the authorized shape IDs, slide order and notes permissions in edit_scope. For explicit cross-template adaptation, use the actual target PPTX as the base, map each protected source slide and native object into target layouts, and retain requested speaker notes. See the runtime contract for the migration plan.

## 4. Build the native PPTX early

For a generation case, use the target template and append page content into its real layouts:

```bash
python3 "$SKILL_HOME/scripts/deck_tool.py" build --spec /app/work/deck_spec.json --output /app/output/presentation.pptx --record /app/output/deck_build_record.json
```

For local editing, use the starting deck and `operations`. For cross-template adaptation, give both actual decks and target `slides`, with source-page and native-object mappings. The builder never supplies scientific content. Inspect its record and fix missing layouts, unbound visuals, or unsupported operations immediately.

Keep text in native placeholders/text boxes, tables in native tables, and replotted quantitative visuals in native charts where feasible. Do not paste a full-slide screenshot as a substitute for an editable deck. Do not flatten native source visuals when editing locally. Preserve theme inheritance and avoid ad hoc font/color overrides unless the work order requires them.

## 5. Export and inspect real renderings

Export the actual saved PPTX and render every PDF page:

```bash
python3 "$SKILL_HOME/scripts/export_deck.py" --deck /app/output/presentation.pptx --output-dir /app/output --work /app/work/render --record /app/output/export_record.json
```

The script uses an available LibreOffice/`soffice` renderer, or an explicitly selected supported local renderer. It writes failures to the export record and exits nonzero. Do not create a PDF from an unrelated slide plan and call it the PPTX export.

Inspect all slide previews, not only the first. Check text overflow/clipping, substituted or missing fonts, distorted figures, illegible labels, cropped charts, empty placeholders, page footers, and master consistency. Compare the rendered page order and count with the plan. Repair the source PPTX and rerender after each substantive fix.

## 6. Validate and finalize

Record initial construction and every subsequent revision in `/app/output/change_records.json`. Include timestamp or sequence, target slide/object, before/after summary, reason, evidence, and validation outcome. For editing/adaptation also run:

```bash
python3 "$SKILL_HOME/scripts/deck_tool.py" diff --before /input/artifacts/starting-deck.pptx --after /app/output/presentation.pptx --output /app/output/deck_diff.json
```

For central quantitative results, use the numeric checks in the runtime contract to bind the source category, number, unit and experiment condition to the saved chart or claim. Finish the presentation first and add these checks before final validation.

Update `result.json` with real relative paths, all original contract fields, `case_id`, sources, uncertainties, exceptions, and change-record path. `editable_source` points to the actual PPTX; `export_artifact` points to the actual exported PDF or is null. `content_map` contains one entry per final slide with its claim and evidence. `compliance_checks` reports observed checks rather than aspirations.

Run:

```bash
python3 "$SKILL_HOME/scripts/validate_delivery.py" --case /input/case.json --work-order /input/artifacts/slide-workorder.json --result /app/output/result.json --spec /app/work/deck_spec.json --output-dir /app/output --report /app/output/validation.json
```

Treat missing native files, wrong slide/page counts, absent page evidence, absent notes, broken archives, and false success status as blocking errors. Treat renderer/font/tool limitations as recorded exceptions; set `status` to `partial` unless all required artifacts and checks are genuinely present. Return the PPTX, PDF and previews when available, structured JSON, evidence/change records, and validation report. Never invent a benchmark score.

## Failure handling

- **Missing paper/data/template:** preserve the partial result, identify the missing path and affected slides, and do not invent replacement evidence.
- **Insufficient template slots:** choose another actual layout or add minimally styled native objects; record any necessary local addition without altering the master.
- **Unreadable figure values:** quote the original figure with a locator rather than estimating data from pixels.
- **Missing font or renderer:** keep the editable PPTX and source map; record the failed command and absent export honestly.
- **Slide-count conflict:** follow the explicit work order; report the conflict if source-preservation requirements cannot all be met.
- **Validation failure:** repair a specific cause, rerender, and append a change record. If time is insufficient, retain the last valid partial artifacts and state the remaining defect.

## Minimal synthetic example

`examples/README.md` contains a four-slide synthetic generation example and an intentionally incomplete failure check. It exercises the same scripts and produces real files outside the Skill directory. These files demonstrate the interface only and must not be copied into evaluation output.
