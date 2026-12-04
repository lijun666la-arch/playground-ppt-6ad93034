# Runtime and file contract

## Inputs and outputs

Read the original case and work order before creating the specification. Public interface root fields are:

```json
["case_id", "status", "editable_source", "export_artifact", "content_map", "compliance_checks", "exceptions"]
```

The actual case's `output_contract` takes precedence over this public list. Additional keys such as `sources`, `uncertainty`, `change_records`, `validation`, and `artifacts` are permitted when needed to satisfy the runtime instruction. Keep all paths relative to `/app/output` in `result.json` so the delivery remains portable.

Recommended final layout:

```text
/app/output/
├── presentation.pptx
├── presentation.pdf
├── previews/slide-001.png ...
├── result.json
├── content_map.json
├── deck_build_record.json
├── deck_diff.json                 # edit/adapt cases
├── export_record.json
├── validation.json
├── change_records.json
└── run.log                        # actual commands, results, and limitations
```

`result.status` is one of `success`, `partial`, or `failed`. A successful status requires a valid native PPTX, requested slide count, page notes and evidence, actual PDF export, and page previews. Missing optional scientific inputs must be distinguished from execution failure. Null artifact paths are valid only for an honest partial/failed result.

Each `content_map` entry has this minimum shape:

```json
{
  "slide": 2,
  "role": "method",
  "title": "Concise page claim",
  "claim": "One scope-qualified statement supported by the source",
  "sources": [
    {"path": "paper.pdf", "locator": "PDF p. 4, Fig. 2a and caption", "supports": "Named trend or value"}
  ],
  "notes": "Speaker explanation, transition, and evidence citation",
  "time_seconds": 60
}
```

For an edit case, add `operation`, `source_slide`, and `object_id`/`shape_name` where relevant. For a generated chart, add `data_binding` with the source table range and exact series/value mapping.

## Build specification

`deck_spec.json` accepts:

```json
{
  "case_id": "actual-case-id",
  "mode": "generate",
  "template_path": "/input/artifacts/target-template.pptx",
  "starting_deck_path": null,
  "remove_template_slides": true,
  "slide_count": 4,
  "slides": [],
  "operations": []
}
```

`generate` requires `template_path` and appends all `slides`. `edit` and `adapt` require `starting_deck_path` and apply `operations` in order. If an adapt case also supplies a template, use the actual work order to decide whether the starting deck already inherits it; do not silently replace the starting deck's master.

### Slide entries

A slide entry supports:

- `layout`: zero-based layout index or exact layout name;
- `title`, `subtitle`, `body`, `notes`, `claim`, `role`, `time_seconds`;
- `bullets`: strings or `{ "text": "...", "level": 0 }` objects;
- `text_boxes`: `{ "text", "x", "y", "w", "h", "font_size" }`, with geometry in inches; use only when real placeholders are insufficient;
- `sources`: the same evidence objects used in the content map;
- `visuals`: native image, chart, or table definitions.

Image definition:

```json
{"type":"image","path":"/app/work/figure-2a.png","x":6.4,"y":1.5,"w":6.1,"h":4.8,"crop_left":0.0,"crop_right":0.0,"crop_top":0.0,"crop_bottom":0.0,"alt":"Source Fig. 2a","source":{"path":"paper.pdf","locator":"PDF p. 4, Fig. 2a"}}
```

Native chart definition:

```json
{"type":"chart","chart_type":"column","x":0.8,"y":1.6,"w":7.2,"h":4.5,"categories":["A","B"],"series":[{"name":"Measured","values":[1.0,1.4]}],"title":"Exact source-qualified title","y_axis_title":"Unit","has_legend":true,"source":{"path":"data.csv","locator":"rows 2-3, columns A-B"}}
```

Supported chart types are `column`, `bar`, `line`, `scatter`, and `pie`. Scatter series must provide `x_values` and `values` of equal length. Chart numbers must come directly from actual source data. Table definitions use `type: table`, geometry, and `rows`, a rectangular array of scalar cell values; the first row is a header unless `header: false` is specified.

### Edit/adapt operations

Operations are applied in sequence and one-based slide numbers refer to the deck state at that step:

```json
[
  {"op":"set_text","slide":2,"shape":"Title 1","text":"Replacement title"},
  {"op":"set_notes","slide":2,"notes":"Updated explanation and source"},
  {"op":"set_bullets","slide":3,"shape":"Content Placeholder 2","bullets":[{"text":"...","level":0}]},
  {"op":"move_slide","from":4,"to":2},
  {"op":"delete_slide","slide":5},
  {"op":"append_slide","slide":{"layout":"Title and Content","title":"...","bullets":["..."],"notes":"...","sources":[...]}}
]
```

Shapes can be selected by exact name, shape id, or zero-based shape index. Use `deck_tool.py inspect` first. No operation copies visual content into a rasterized full-slide image.

## Commands

Inventory inputs and create a partial result only if none exists:

```bash
python3 scripts/inspect_case.py --input /input --work /app/work --output /app/output
```

Inspect a deck:

```bash
python3 scripts/deck_tool.py inspect --deck /input/artifacts/starting-deck.pptx --output /app/work/starting_deck_inventory.json
```

Build and compare:

```bash
python3 scripts/deck_tool.py build --spec /app/work/deck_spec.json --output /app/output/presentation.pptx --record /app/output/deck_build_record.json
python3 scripts/deck_tool.py diff --before /input/artifacts/starting-deck.pptx --after /app/output/presentation.pptx --output /app/output/deck_diff.json
```

Export and validate:

```bash
python3 scripts/export_deck.py --deck /app/output/presentation.pptx --output-dir /app/output --work /app/work/render --record /app/output/export_record.json
python3 scripts/validate_delivery.py --case /input/case.json --work-order /input/artifacts/slide-workorder.json --result /app/output/result.json --spec /app/work/deck_spec.json --output-dir /app/output --report /app/output/validation.json
```

`export_deck.py --renderer libreoffice` selects LibreOffice explicitly. `--renderer powerpoint` and `--renderer keynote` are available only where the corresponding macOS application and AppleScript automation are installed and authorized. Automatic rendering never substitutes another file for the saved PPTX.

## Dependencies and limits

- Python 3 and the standard library for all scripts.
- `python-pptx` for deck construction and structural inspection.
- LibreOffice/`soffice`, plus Poppler `pdfinfo` and `pdftoppm`, for the standard headless render path.
- Optional Pillow only for preview image sanity checks in local inspection; it is not required by the core builder.

The submission contains UTF-8 text resources only. It does not bundle a template, paper, formal-case answer, or pre-generated binary output. Install dependencies only through the environment's documented mechanism and record actual versions. Missing dependencies produce explicit exceptions rather than claims of success.

## Target template adaptation and protected content

Keep the original build and validation commands. For an in-place edit, set mode to edit and open the actual starting deck. When the work order protects non-target content, add edit_scope.pages keyed by source slide number. List the authorized native shape IDs under shape_ids. Set notes to true only for an authorized notes change. If the work order requests a new source-page order, declare it as edit_scope.source_order. The validator compares actual slide identities, protected shape XML and dependent chart/media data, layer order, notes and layout.

For cross-template adaptation, set mode to adapt with both template_path (the actual target) and starting_deck_path. Write the final per-page plan in slides using the target layouts. For each mapped page, declare source_slide. Add retain_notes:true when preserving speaker text. Use native_objects with shape_id and the final x, y, w, h in inches to rehome a source native chart, table or image. Use the target's actual placeholders for text. The build record at output/deck_build_record.json maps source object IDs to saved destination IDs. Never replace a protected chart with a flattened picture. The validator compares the target's actual layout, master and theme, and reads back the native migrated object and notes. For complex groups and protected non-text notes objects use a supported Office operation and document the resulting exceptions if preservation cannot be verified.

When the work order supplies total_time_seconds, include time_seconds for each slide in result.content_map. A time tolerance in the build spec is appropriate only when the work order allows it. Re-export after edits. The export record binds the actual PPTX and PDF with SHA-256 so a stale PDF fails validation.

## Key quantitative claims

Use the quantitative interface selectively for central results or a chart the work order requires you to replot. Build the editable draft first. Keep the ordinary page-level evidence and register the specific reported quantities for the final readback. When a source does not provide exact values, use the original figure with its locator and explain the uncertainty.

The build spec can reference evidence_registry and numeric_checks. The registry consists of sha256 (source text file paths to their SHA-256), anchors, contexts and facts. An anchor declares file, section and exact quote, and may declare until for the next section. Files are relative to the registry. Contexts declare study, condition, anchor, source_condition, source_unit, unit, and optionally unit_anchor. Each fact declares context, anchor, a short source_pair containing the original source_category and its unique value, a display label, series and value. Check scientific meaning and any translated alias against the original. For a PDF, use text extracted from the actual file with explicit page/section markers, and manually confirm chart/table coordinates against the actual source.

Each numeric check declares a one-based slide. A text claim gives a claim object with text, fact_ids, study, condition and sources (file, locator and anchor). Use the canonical `Category: value unit` phrase for these checks and include it in the actual editable slide. A native categorical chart check gives chart (shape ID or name), unit, study, condition and fact_ids as row lists in chart category order, with one fact ID per series. The validator reads chart values, labels, series and unit from the saved PPTX. A check entry may combine both. Include the locator in the regular output evidence and validate translations, experiment conditions and interpretive claims against the original source.
