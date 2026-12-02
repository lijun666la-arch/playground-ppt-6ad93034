#!/usr/bin/env python3
"""Inventory actual presentation inputs and initialize an honest partial result."""

from __future__ import annotations

import argparse
import json
import shutil
import sys
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

PUBLIC_CONTRACT = [
    "case_id",
    "status",
    "editable_source",
    "export_artifact",
    "content_map",
    "compliance_checks",
    "exceptions",
]


def utc_now() -> str:
    return datetime.now(timezone.utc).isoformat()


def write_json(path: Path, value: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def load_json(path: Path) -> tuple[Any | None, str | None]:
    try:
        return json.loads(path.read_text(encoding="utf-8")), None
    except (OSError, UnicodeError, json.JSONDecodeError) as exc:
        return None, str(exc)


def locate(root: Path, filename: str) -> Path | None:
    for candidate in (root / filename, root / "artifacts" / filename):
        if candidate.is_file():
            return candidate
    matches = sorted(p for p in root.rglob(filename) if p.is_file())
    return matches[0] if matches else None


def deck_summary(path: Path) -> dict[str, Any]:
    record: dict[str, Any] = {"path": str(path), "bytes": path.stat().st_size}
    try:
        from pptx import Presentation

        prs = Presentation(str(path))
        record.update(
            {
                "slide_count": len(prs.slides),
                "slide_width_emu": prs.slide_width,
                "slide_height_emu": prs.slide_height,
                "master_count": len(prs.slide_masters),
                "layouts": [
                    {
                        "index": i,
                        "name": layout.name,
                        "placeholders": [
                            {"idx": ph.placeholder_format.idx, "name": ph.name, "type": str(ph.placeholder_format.type)}
                            for ph in layout.placeholders
                        ],
                    }
                    for master in prs.slide_masters
                    for i, layout in enumerate(master.slide_layouts)
                ],
                "slides": [],
            }
        )
        for index, slide in enumerate(prs.slides, 1):
            title = slide.shapes.title.text if slide.shapes.title and slide.shapes.title.has_text_frame else None
            shapes = [
                {
                    "index": i,
                    "id": shape.shape_id,
                    "name": shape.name,
                    "type": str(shape.shape_type),
                    "has_text_frame": bool(shape.has_text_frame),
                    "text": shape.text if shape.has_text_frame else None,
                }
                for i, shape in enumerate(slide.shapes)
            ]
            notes = None
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None:
                notes = slide.notes_slide.notes_text_frame.text
            record["slides"].append({"slide": index, "title": title, "layout": slide.slide_layout.name, "notes": notes, "shapes": shapes})
    except Exception as exc:  # Inventory must survive missing dependencies or malformed files.
        record["inspection_error"] = f"{type(exc).__name__}: {exc}"
    return record


def contract_fields(case: Any, work_order: Any) -> tuple[list[str], str]:
    for owner_name, owner in (("case.output_contract", case), ("work_order.output_contract", work_order)):
        if not isinstance(owner, dict):
            continue
        contract = owner.get("output_contract")
        if isinstance(contract, list) and all(isinstance(item, str) for item in contract):
            return list(contract), owner_name
        if isinstance(contract, dict):
            if isinstance(contract.get("fields"), list):
                return [str(item) for item in contract["fields"]], owner_name + ".fields"
            return [str(key) for key in contract], owner_name + ".keys"
    return list(PUBLIC_CONTRACT), "public fallback (actual contract absent)"


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", type=Path, required=True)
    parser.add_argument("--work", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    args = parser.parse_args()

    input_root = args.input.resolve()
    work = args.work.resolve()
    output = args.output.resolve()
    work.mkdir(parents=True, exist_ok=True)
    output.mkdir(parents=True, exist_ok=True)
    exceptions: list[dict[str, str]] = []

    if not input_root.is_dir():
        raise SystemExit(f"Input directory does not exist: {input_root}")

    case_path = locate(input_root, "case.json")
    material_path = locate(input_root, "material.json")
    work_order_path = locate(input_root, "slide-workorder.json")
    task_path = locate(input_root, "task.md")

    if case_path is None:
        raise SystemExit("Required case.json was not found; case_id and contract cannot be inferred safely.")
    case, case_error = load_json(case_path)
    if case_error or not isinstance(case, dict):
        raise SystemExit(f"Cannot parse case.json: {case_error or 'root is not an object'}")
    material, material_error = load_json(material_path) if material_path else (None, None)
    work_order, work_order_error = load_json(work_order_path) if work_order_path else (None, None)

    for label, path, value, error in (
        ("material.json", material_path, material, material_error),
        ("slide-workorder.json", work_order_path, work_order, work_order_error),
    ):
        if path is None:
            exceptions.append({"code": "missing_input", "item": label, "message": f"{label} was not present; inspect other actual materials."})
        elif error:
            exceptions.append({"code": "invalid_input", "item": label, "message": error})

    case_id = case.get("case_id")
    if not isinstance(case_id, (str, int)) or str(case_id).strip() == "":
        exceptions.append({"code": "missing_case_id", "item": "case_id", "message": "case_id is absent or empty."})

    files = []
    deck_extensions = {".pptx", ".pptm"}
    decks = []
    for path in sorted(p for p in input_root.rglob("*") if p.is_file()):
        rel = str(path.relative_to(input_root))
        item = {"path": rel, "absolute_path": str(path), "bytes": path.stat().st_size, "suffix": path.suffix.lower()}
        files.append(item)
        if path.suffix.lower() in deck_extensions:
            decks.append(deck_summary(path))

    tools = {
        name: shutil.which(name)
        for name in ("python3", "pdftotext", "pdftoppm", "pdfinfo", "soffice", "libreoffice", "tesseract")
    }
    contract, contract_source = contract_fields(case, work_order)
    if contract_source.startswith("public fallback"):
        exceptions.append({"code": "contract_fallback", "item": "output_contract", "message": "Actual output_contract was not found; public interface fields used provisionally."})

    inventory = {
        "schema": "source-bound-slides/input-inventory-v1",
        "created_at": utc_now(),
        "input_root": str(input_root),
        "case_id": case_id,
        "case_path": str(case_path),
        "material_path": str(material_path) if material_path else None,
        "work_order_path": str(work_order_path) if work_order_path else None,
        "task_path": str(task_path) if task_path else None,
        "output_contract": contract,
        "output_contract_source": contract_source,
        "files": files,
        "decks": decks,
        "tools": tools,
        "case": case,
        "material": material,
        "work_order": work_order,
        "exceptions": exceptions,
    }
    inventory_path = work / "input_inventory.json"
    write_json(inventory_path, inventory)

    result_path = output / "result.json"
    scaffold = {
        "case_id": case_id,
        "status": "partial",
        "editable_source": None,
        "export_artifact": None,
        "content_map": [],
        "compliance_checks": [
            {"check": "input_inventory", "status": "passed", "evidence": str(inventory_path)},
            {"check": "delivery_complete", "status": "pending", "evidence": None},
        ],
        "exceptions": exceptions + [{"code": "delivery_in_progress", "message": "Only the input inventory has been completed."}],
        "sources": [str(path) for path in (case_path, material_path, work_order_path, task_path) if path],
        "uncertainty": ["No presentation, source-to-slide verification, or export has been completed yet."],
        "change_records": "change_records.json",
        "artifacts": {},
    }
    # Preserve every required original root field, including unfamiliar fields.
    for field in contract:
        if field not in scaffold:
            scaffold[field] = None
    scaffold_created = False
    if not result_path.exists():
        write_json(result_path, scaffold)
        scaffold_created = True

    print(json.dumps({"status": "inventoried", "inventory": str(inventory_path), "result": str(result_path), "result_scaffold_created": scaffold_created, "files": len(files), "decks": len(decks), "exceptions": len(exceptions)}, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
