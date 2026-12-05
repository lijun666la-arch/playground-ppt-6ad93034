#!/usr/bin/env python3
"""Validate the native deck, source map, export, versions, and structured delivery."""

from __future__ import annotations

import argparse
import hashlib
import json
import math
import re
import shutil
import subprocess
import sys
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

sys.path.insert(0, str(Path(__file__).resolve().parent))
from deck_tool import inspect_deck  # noqa: E402

PUBLIC_CONTRACT = ["case_id", "status", "editable_source", "export_artifact", "content_map", "compliance_checks", "exceptions"]
COUNT_KEYS = ("total_slide_count", "slide_count", "requested_slide_count", "total_slides", "final_slide_count")


def read_json(path: Path, default: Any = None) -> Any:
    if not path.is_file():
        return default
    return json.loads(path.read_text(encoding="utf-8"))


def write_json(path: Path, value: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def find_key(value: Any, keys: tuple[str, ...], numeric_types: tuple = (int,)) -> Any:
    if isinstance(value, dict):
        for key in keys:
            if key in value and type(value[key]) in numeric_types:
                return value[key]
        for child in value.values():
            found = find_key(child, keys, numeric_types)
            if found is not None:
                return found
    elif isinstance(value, list):
        for child in value:
            found = find_key(child, keys, numeric_types)
            if found is not None:
                return found
    return None


def contract(case: dict[str, Any]) -> list[str]:
    value = case.get("output_contract")
    if isinstance(value, list):
        return [str(item) for item in value]
    if isinstance(value, dict):
        if isinstance(value.get("fields"), list):
            return [str(item) for item in value["fields"]]
        return [str(key) for key in value]
    return list(PUBLIC_CONTRACT)


def output_path(output_dir: Path, value: Any) -> Path | None:
    if isinstance(value, dict):
        value = value.get("path")
    if not isinstance(value, str) or not value.strip():
        return None
    path = Path(value)
    return path if path.is_absolute() else output_dir / path


def pdf_pages(path: Path) -> tuple[int | None, str | None]:
    executable = shutil.which("pdfinfo")
    if executable:
        completed = subprocess.run([executable, str(path)], capture_output=True, text=True, timeout=60, check=False)
        if completed.returncode != 0:
            return None, completed.stderr.strip() or "pdfinfo failed"
        match = re.search(r"^Pages:\s+(\d+)\s*$", completed.stdout, re.MULTILINE)
        return (int(match.group(1)), None) if match else (None, "pdfinfo did not report Pages")
    try:
        count = len(re.findall(rb"/Type\s*/Page(?!s)\b", path.read_bytes()))
        return (count if count else None, None if count else "No PDF pages detected by fallback")
    except OSError as exc:
        return None, str(exc)


def zip_hashes(path: Path, prefix: str) -> dict[str, str]:
    with zipfile.ZipFile(path) as archive:
        return {
            name: hashlib.sha256(archive.read(name)).hexdigest()
            for name in archive.namelist()
            if name.startswith(prefix) and not name.endswith("/")
        }


def check_source(source: dict, roots, cache) -> None:
    raw = Path(source["path"])
    candidates = [raw] if raw.is_absolute() else [root / raw for root in roots]
    matches = {path.resolve() for path in candidates if path.is_file()}
    if not matches:
        raise ValueError(f"Source file not found: {raw}")
    if len(matches) > 1:
        raise ValueError(f"Ambiguous source file: {raw}. Use its actual absolute path.")
    path = matches.pop()
    page, quote = source.get("pdf_page"), source.get("quote")
    if page is not None and (type(page) is not int or page < 1 or path.suffix.casefold() != ".pdf"):
        raise ValueError("pdf_page must be a positive physical page number for the cited PDF")
    if page is not None:
        count_key = (path, "page_count")
        if count_key not in cache:
            count, detail = pdf_pages(path)
            if count is None:
                raise ValueError(f"Cannot confirm PDF page count: {detail}")
            cache[count_key] = count
        if page > cache[count_key]:
            raise ValueError(f"PDF page {page} is outside the actual file's page count")
    if quote is None:
        return
    if not isinstance(quote, str) or not quote.strip():
        raise ValueError("Provide a nonempty verbatim quote or omit the quote field")
    key = (path, page)
    if key not in cache:
        if path.suffix.casefold() == ".pdf":
            tool = shutil.which("pdftotext")
            if not tool:
                raise ValueError("pdftotext is unavailable; supply a checkable text source alongside the visual locator")
            args = [tool, "-layout"]
            if page is not None:
                args.extend(["-f", str(page), "-l", str(page)])
            result = subprocess.run([*args, str(path), "-"], capture_output=True, text=True, timeout=30)
            if result.returncode:
                raise ValueError("Could not extract text from the cited PDF")
            cache[key] = " ".join(result.stdout.split())
        else:
            cache[key] = " ".join(path.read_text(encoding="utf-8-sig").split())
    if " ".join(quote.split()) not in cache[key]:
        raise ValueError(f"Verbatim quote was not found in {path.name}" + (f" on physical page {page}" if page else ""))


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--case", type=Path, required=True)
    parser.add_argument("--input-dir", type=Path, help="Root of the actual case input; defaults to case.json's directory")
    parser.add_argument("--work-order", type=Path)
    parser.add_argument("--result", type=Path, required=True)
    parser.add_argument("--spec", type=Path)
    parser.add_argument("--output-dir", type=Path, required=True)
    parser.add_argument("--report", type=Path, required=True)
    args = parser.parse_args()

    errors: list[dict[str, Any]] = []
    warnings: list[dict[str, Any]] = []
    checks: list[dict[str, Any]] = []

    def error(code: str, message: str, **extra: Any) -> None:
        errors.append({"code": code, "message": message, **extra})

    def warning(code: str, message: str, **extra: Any) -> None:
        warnings.append({"code": code, "message": message, **extra})

    def check(name: str, status: str, evidence: Any = None) -> None:
        checks.append({"check": name, "status": status, "evidence": evidence})

    output_dir = args.output_dir.resolve()
    try:
        case = read_json(args.case)
        result = read_json(args.result)
        work_order = read_json(args.work_order, {}) if args.work_order else {}
        spec = read_json(args.spec, {}) if args.spec else {}
        if not isinstance(case, dict) or not isinstance(result, dict):
            raise ValueError("case and result roots must be JSON objects")
    except Exception as exc:
        report = {"status": "fail", "errors": [{"code": "invalid_json", "message": str(exc)}], "warnings": [], "checks": []}
        write_json(args.report, report)
        print(json.dumps(report, ensure_ascii=False, indent=2), file=sys.stderr)
        return 1

    for field in contract(case):
        if field not in result:
            error("missing_contract_field", f"Required root field is absent: {field}", field=field)
    if result.get("case_id") != case.get("case_id"):
        error("case_id_mismatch", "result.case_id does not match the original case")
    status = result.get("status")
    if status not in ("success", "partial", "failed"):
        error("invalid_status", "status must be success, partial, or failed")

    expected_count = find_key(work_order, COUNT_KEYS)
    if expected_count is None:
        expected_count = find_key(spec, COUNT_KEYS)
    if expected_count is None:
        expected_count = find_key(case, COUNT_KEYS)
    if expected_count is None:
        warning("slide_count_unavailable", "No explicit slide count was found; validate it manually against the original wording")
    check("requested_slide_count", "observed" if expected_count is not None else "warning", expected_count)

    pptx_path = output_path(output_dir, result.get("editable_source"))
    deck = None
    if pptx_path is None or not pptx_path.is_file():
        error("missing_pptx", "editable_source does not resolve to an actual PPTX")
        check("native_pptx", "failed")
    else:
        try:
            with zipfile.ZipFile(pptx_path) as archive:
                corrupt = archive.testzip()
                if corrupt:
                    error("corrupt_pptx", f"Corrupt PPTX member: {corrupt}")
                required_members = {"[Content_Types].xml", "ppt/presentation.xml"}
                missing = sorted(required_members.difference(archive.namelist()))
                if missing:
                    error("invalid_pptx_structure", f"Missing PPTX members: {missing}")
            deck = inspect_deck(pptx_path)
            if expected_count is not None and deck["slide_count"] != expected_count:
                error("slide_count_mismatch", f"Expected {expected_count} slides, found {deck['slide_count']}")
            check("native_pptx", "passed", {"slides": deck["slide_count"], "sha256": deck["sha256"]})
            if deck["slide_width_emu"] <= 0 or deck["slide_height_emu"] <= 0:
                error("invalid_slide_geometry", "Slide dimensions must be positive")
            for slide in deck["slides"]:
                if not (slide.get("title") or "").strip():
                    warning("missing_slide_title", "Slide has no title placeholder text", slide=slide["slide"])
                if not (slide.get("notes") or "").strip():
                    error("missing_speaker_notes", "Slide has no speaker notes", slide=slide["slide"])
                for shape in slide["shapes"]:
                    tolerance = 20000
                    if (
                        shape["left"] < -tolerance
                        or shape["top"] < -tolerance
                        or shape["left"] + shape["width"] > deck["slide_width_emu"] + tolerance
                        or shape["top"] + shape["height"] > deck["slide_height_emu"] + tolerance
                    ):
                        warning("shape_outside_slide", f"Shape {shape['name']} extends beyond slide bounds; inspect render", slide=slide["slide"], shape=shape["name"])
                character_count = sum(len(shape.get("text") or "") for shape in slide["shapes"])
                if character_count > 900:
                    warning("dense_slide", f"Slide contains {character_count} text characters; inspect readability", slide=slide["slide"])
        except Exception as exc:
            error("pptx_inspection_failed", f"{type(exc).__name__}: {exc}")
            check("native_pptx", "failed")

    base_value = spec.get("starting_deck_path") if spec.get("mode") in ("edit", "adapt") else spec.get("template_path")
    if deck and base_value:
        base_path = Path(str(base_value))
        if base_path.is_file():
            try:
                base_deck = inspect_deck(base_path)
                old_master = zip_hashes(base_path, "ppt/slideMasters/")
                new_master = zip_hashes(pptx_path, "ppt/slideMasters/")
                old_theme = zip_hashes(base_path, "ppt/theme/")
                new_theme = zip_hashes(pptx_path, "ppt/theme/")
                # Creating notes may legitimately add a notes-master theme (for example theme2.xml).
                # Every original master/theme part must nevertheless remain byte-identical.
                changed_base_parts = [name for name, digest in {**old_master, **old_theme}.items() if new_master.get(name, new_theme.get(name)) != digest]
                if changed_base_parts or deck["master_count"] != base_deck["master_count"]:
                    error("template_not_preserved", f"Original slide master/theme parts changed or master count differs: {changed_base_parts}")
                elif (deck["slide_width_emu"], deck["slide_height_emu"]) != (base_deck["slide_width_emu"], base_deck["slide_height_emu"]):
                    error("slide_size_changed", "Slide dimensions differ from the required base deck")
                else:
                    check("master_theme_preservation", "passed", str(base_path))
            except Exception as exc:
                warning("template_comparison_failed", f"{type(exc).__name__}: {exc}")
        else:
            warning("base_deck_unavailable", f"Cannot verify base master/theme: {base_path}")

    content_map = result.get("content_map")
    if not isinstance(content_map, list):
        error("invalid_content_map", "content_map must be a list with one entry per final slide")
        content_map = []
    if deck and len(content_map) != deck["slide_count"]:
        error("content_map_count", f"Deck has {deck['slide_count']} slides but content_map has {len(content_map)} entries")
    seen_slides = set()
    roots = [(args.input_dir or args.case.parent).resolve()]
    if args.work_order:
        roots.append(args.work_order.resolve().parent)
    cache = {}
    for position, entry in enumerate(content_map, 1):
        if not isinstance(entry, dict):
            error("invalid_content_map_entry", "Entry must be an object", slide=position)
            continue
        slide_number = entry.get("slide")
        if not isinstance(slide_number, int):
            error("invalid_map_slide_number", "content_map entry requires an integer slide", position=position)
            slide_number = position
        seen_slides.add(slide_number)
        if not str(entry.get("claim") or "").strip():
            error("missing_page_claim", "Slide lacks an explicit page-level claim", slide=slide_number)
        sources = entry.get("sources")
        if not isinstance(sources, list) or not sources:
            error("missing_page_evidence", "Slide has no source/evidence locator", slide=slide_number)
        else:
            for source in sources:
                if (not isinstance(source, dict) or not isinstance(source.get("path"), str)
                        or not source["path"].strip() or not isinstance(source.get("locator"), str)
                        or not source["locator"].strip()):
                    error("incomplete_source_locator", "Each evidence item requires path and locator", slide=slide_number)
                    continue
                try:
                    check_source(source, roots, cache)
                except (OSError, ValueError, subprocess.SubprocessError) as exc:
                    error("unverifiable_source", str(exc), slide=slide_number, locator=source["locator"])
        if deck and 1 <= slide_number <= len(deck["slides"]):
            deck_title = deck["slides"][slide_number - 1].get("title")
            if entry.get("title") and deck_title and str(entry["title"]).strip() != str(deck_title).strip():
                warning("map_title_differs", "Content-map title differs from PPTX title", slide=slide_number)
    if deck:
        for slide_number in range(1, deck["slide_count"] + 1):
            if slide_number not in seen_slides:
                error("unmapped_slide", "Slide is absent from content_map", slide=slide_number)
    evidence_codes = {"missing_page_evidence", "incomplete_source_locator", "unmapped_slide", "unverifiable_source"}
    check("page_evidence", "failed" if any(item["code"] in evidence_codes for item in errors) else "passed")

    time_keys = ("total_time_seconds", "duration_seconds", "speaking_time_seconds")
    requested = find_key(work_order, time_keys, (int, float))
    if requested is None:
        requested = find_key(case, time_keys, (int, float))
    if requested is not None:
        times = [entry.get("time_seconds") if isinstance(entry, dict) else None for entry in content_map]
        tolerance = find_key(work_order, ("time_tolerance_seconds", "duration_tolerance_seconds"), (int, float))
        if tolerance is None:
            tolerance = 0
        if not math.isfinite(requested) or requested <= 0 or not math.isfinite(tolerance) or tolerance < 0:
            error("invalid_time_requirement", "Use a positive finite time and a nonnegative finite tolerance")
            check("speaking_time", "failed")
        elif not times or any(type(t) not in (int, float) or not math.isfinite(t) or t <= 0 for t in times):
            error("missing_slide_duration", "Each slide needs a positive finite time_seconds")
            check("speaking_time", "failed")
        else:
            total = math.fsum(times)
            facts = {"requested_seconds": requested, "observed_seconds": total, "tolerance_seconds": tolerance}
            if abs(total-requested) > tolerance + 1e-6:
                error("duration_mismatch", f"Planned {total:g} s; requested {requested:g} s")
                check("speaking_time", "failed", facts)
            else:
                check("speaking_time", "passed", facts)

    pdf_path = output_path(output_dir, result.get("export_artifact"))
    page_count = None
    if pdf_path is None or not pdf_path.is_file():
        error("missing_pdf", "export_artifact does not resolve to an actual PDF")
        check("pdf_export", "failed")
    else:
        page_count, pdf_error = pdf_pages(pdf_path)
        if pdf_error or page_count is None:
            error("invalid_pdf", pdf_error or "PDF page count unavailable")
        else:
            check("pdf_export", "passed", {"pages": page_count, "bytes": pdf_path.stat().st_size})
            if deck and page_count != deck["slide_count"]:
                error("pdf_page_count_mismatch", f"PPTX has {deck['slide_count']} slides but PDF has {page_count} pages")
    previews_dir = output_dir / "previews"
    previews = sorted(previews_dir.glob("slide-*.png"))
    if deck and len(previews) != deck["slide_count"]:
        error("preview_count_mismatch", f"Expected {deck['slide_count']} previews, found {len(previews)}")
    for preview in previews:
        data = preview.read_bytes()
        if not data.startswith(b"\x89PNG\r\n\x1a\n") or len(data) < 100:
            error("invalid_preview", f"Invalid or empty PNG preview: {preview.name}")
    check("png_previews", "passed" if deck and len(previews) == deck["slide_count"] else "failed", len(previews))

    export_record = read_json(output_dir / "export_record.json", {})
    if export_record.get("status") != "success":
        error("export_not_verified", "export_record.json does not record a successful actual-deck export")
    change_records = read_json(output_dir / "change_records.json", None)
    if not isinstance(change_records, list) or not change_records:
        error("missing_change_records", "change_records.json must contain at least the initial construction record")
    check("change_records", "passed" if isinstance(change_records, list) and change_records else "failed")

    compliance = result.get("compliance_checks")
    if not isinstance(compliance, list):
        error("invalid_compliance_checks", "compliance_checks must be a list")
    elif status == "success":
        for item in compliance:
            if isinstance(item, dict) and item.get("status") in ("pending", "failed"):
                error("unresolved_compliance_check", f"Successful result contains {item.get('status')} check: {item.get('check')}")

    if status == "success" and errors:
        error("false_success_status", "status is success although blocking validation errors remain")
    if status in ("partial", "failed") and not result.get("exceptions"):
        warning("partial_without_exception", "Partial/failed result should explain its limitations in exceptions")

    report = {
        "schema": "source-bound-slides/validation-v1",
        "created_at": datetime.now(timezone.utc).isoformat(),
        "status": "pass" if not errors else "fail",
        "case_id": result.get("case_id"),
        "declared_status": status,
        "expected_slide_count": expected_count,
        "actual_slide_count": deck["slide_count"] if deck else None,
        "pdf_page_count": page_count,
        "preview_count": len(previews),
        "checks": checks,
        "errors": errors,
        "warnings": warnings,
        "note": "Structural checks do not replace scientific source-to-slide verification or visual review of every preview.",
    }
    write_json(args.report, report)
    print(json.dumps({"status": report["status"], "errors": len(errors), "warnings": len(warnings), "report": str(args.report)}, ensure_ascii=False, indent=2))
    return 0 if not errors else 1


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception as exc:
        print(json.dumps({"status": "error", "error_type": type(exc).__name__, "message": str(exc)}, ensure_ascii=False), file=sys.stderr)
        sys.exit(2)
