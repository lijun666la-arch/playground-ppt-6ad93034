# Synthetic minimal example

This example tests the interface only. `SYN-SLIDES` and all numerical values are synthetic; they are not a formal case, paper, template, whiteboard, or expected answer.

## Files

- `case.json`: four-slide generation request and original output contract.
- `material.json`: tiny synthetic research record with explicit table values and limitations.
- `slide-workorder.json`: audience, timing, template, and preservation constraints.
- `deck_spec.json`: illustrative native PPTX build specification.
- `make_fixture.py`: creates a simple master/layout-based PPTX template in the chosen work directory.

## Run

From the Skill directory:

```bash
python3 examples/make_fixture.py --work /tmp/source-bound-slides-example
python3 scripts/inspect_case.py --input examples --work /tmp/source-bound-slides-example/inventory --output /tmp/source-bound-slides-example/output
python3 scripts/deck_tool.py build --spec /tmp/source-bound-slides-example/deck_spec.resolved.json --output /tmp/source-bound-slides-example/output/presentation.pptx --record /tmp/source-bound-slides-example/output/deck_build_record.json
python3 scripts/export_deck.py --deck /tmp/source-bound-slides-example/output/presentation.pptx --output-dir /tmp/source-bound-slides-example/output --work /tmp/source-bound-slides-example/render --record /tmp/source-bound-slides-example/output/export_record.json
python3 examples/make_fixture.py --work /tmp/source-bound-slides-example --finalize
```

The fixture generator copies the case files and resolves `deck_spec.json` paths into the work directory. It also writes an initially partial `result.json` and `change_records.json` for the synthetic example. The `--finalize` step marks artifact availability only after the native PPTX, actual PDF, and four previews exist. These are explicitly example outputs and must not be reused for formal cases.

After export, inspect every preview and validate:

```bash
python3 scripts/validate_delivery.py --case /tmp/source-bound-slides-example/input/case.json --work-order /tmp/source-bound-slides-example/input/slide-workorder.json --result /tmp/source-bound-slides-example/output/result.json --spec /tmp/source-bound-slides-example/deck_spec.resolved.json --output-dir /tmp/source-bound-slides-example/output --report /tmp/source-bound-slides-example/output/validation.json
```

Expected success evidence: `presentation.pptx` contains four editable slides, native notes and an editable chart; `presentation.pdf` and four PNG previews come from the saved deck; `validation.json` has no errors. If no renderer is available, export fails honestly and the example must remain `partial` until its result status is adjusted.

## Failure check

To test evidence enforcement without changing the fixture, remove `sources` from one slide in a disposable copy of `result.json` and run the validator. It must report missing page evidence and exit nonzero. This test demonstrates failure detection; it is not a successful deliverable.
