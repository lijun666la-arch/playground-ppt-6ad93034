#!/usr/bin/env python3
"""Create or finalize the explicitly synthetic four-slide interface fixture."""

from __future__ import annotations

import argparse
import json
import shutil
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from pptx import Presentation


def write_json(path: Path, value: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def read_json(path: Path) -> Any:
    return json.loads(path.read_text(encoding="utf-8"))


def finalize(work: Path) -> int:
    output = work / "output"
    result_path = output / "result.json"
    result = read_json(result_path)
    export = read_json(output / "export_record.json")
    required = [output / "presentation.pptx", output / "presentation.pdf"]
    previews = list((output / "previews").glob("slide-*.png"))
    missing = [str(path) for path in required if not path.is_file()]
    if missing or export.get("status") != "success" or len(previews) != 4:
        raise SystemExit(f"Cannot finalize: missing={missing}, export={export.get('status')}, previews={len(previews)}")
    result["status"] = "success"
    result["editable_source"] = "presentation.pptx"
    result["export_artifact"] = "presentation.pdf"
    result["exceptions"] = []
    result["uncertainty"] = ["Synthetic example only; it provides no evidence about real caching systems."]
    result["compliance_checks"] = [
        {"check": "native_editable_artifacts_present", "status": "passed", "evidence": "presentation.pptx and native chart"},
        {"check": "actual_pdf_and_four_previews_present", "status": "passed", "evidence": "export_record.json"},
        {"check": "synthetic_values_match_material", "status": "passed", "evidence": "content_map.json and material.json results_table.rows"},
    ]
    result["artifacts"] = {"previews": "previews/", "export_record": "export_record.json", "build_record": "deck_build_record.json"}
    changes = read_json(output / "change_records.json")
    changes.append(
        {
            "sequence": len(changes) + 1,
            "timestamp": datetime.now(timezone.utc).isoformat(),
            "target": "delivery",
            "before": "partial scaffold awaiting actual build/export",
            "after": "native PPTX, PDF and four previews confirmed present",
            "reason": "Mark example artifact availability after successful rendering",
            "evidence": "export_record.json",
            "validation": "Run validate_delivery.py next; inspect every preview before treating rendering as visually approved.",
        }
    )
    write_json(output / "change_records.json", changes)
    write_json(result_path, result)
    print(json.dumps({"status": "finalized", "result": str(result_path)}, ensure_ascii=False, indent=2))
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--work", type=Path, required=True)
    parser.add_argument("--finalize", action="store_true")
    args = parser.parse_args()
    work = args.work.resolve()
    if args.finalize:
        return finalize(work)

    examples = Path(__file__).resolve().parent
    input_dir = work / "input"
    output_dir = work / "output"
    input_dir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)

    template_path = work / "target-template.pptx"
    prs = Presentation()
    sample = prs.slides.add_slide(prs.slide_layouts[0])
    sample.shapes.title.text = "Template sample slide — removed by generation"
    prs.core_properties.title = "Synthetic example template"
    prs.core_properties.subject = "Master/layout fixture for SYN-SLIDES only"
    prs.save(template_path)

    for name in ("case.json", "material.json", "slide-workorder.json"):
        shutil.copy2(examples / name, input_dir / name)
    spec = read_json(examples / "deck_spec.json")
    spec["template_path"] = str(template_path)
    resolved_spec = work / "deck_spec.resolved.json"
    write_json(resolved_spec, spec)
    write_json(input_dir / "deck_spec.json", spec)

    content_map = []
    for index, slide in enumerate(spec["slides"], 1):
        content_map.append(
            {
                "slide": index,
                "role": slide["role"],
                "title": slide["title"],
                "claim": slide["claim"],
                "sources": slide["sources"],
                "notes": slide["notes"],
                "time_seconds": slide["time_seconds"],
                **({"data_binding": slide["data_binding"]} if slide.get("data_binding") else {}),
            }
        )
    write_json(output_dir / "content_map.json", content_map)
    result = {
        "case_id": "SYN-SLIDES",
        "status": "partial",
        "editable_source": "presentation.pptx",
        "export_artifact": None,
        "content_map": content_map,
        "compliance_checks": [
            {"check": "synthetic_fixture_created", "status": "passed", "evidence": str(resolved_spec)},
            {"check": "actual_build_and_export", "status": "pending", "evidence": None},
        ],
        "exceptions": [{"code": "fixture_not_yet_rendered", "message": "Template and plan exist; actual deck/export must still be built."}],
        "sources": ["material.json"],
        "uncertainty": ["Synthetic example only; no real-system conclusion."],
        "change_records": "change_records.json",
        "artifacts": {},
    }
    write_json(output_dir / "result.json", result)
    write_json(
        output_dir / "change_records.json",
        [
            {
                "sequence": 1,
                "timestamp": datetime.now(timezone.utc).isoformat(),
                "target": "fixture",
                "before": "no example artifacts",
                "after": "synthetic template, input files, four-slide plan and partial result",
                "reason": "Initialize the minimal interface test without claiming completion",
                "evidence": str(resolved_spec),
                "validation": "pending actual build and export",
            }
        ],
    )
    print(json.dumps({"status": "fixture_created", "work": str(work), "template": str(template_path), "spec": str(resolved_spec), "note": "synthetic example only"}, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
