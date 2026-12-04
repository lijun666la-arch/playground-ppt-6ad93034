#!/usr/bin/env python3
"""Build editable decks from explicit evidence-bound specifications and compare PPTX files."""

from __future__ import annotations

import argparse
import hashlib
import json
import sys
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

try:
    from pptx import Presentation
    from pptx.chart.data import CategoryChartData, XyChartData
    from pptx.enum.chart import XL_CHART_TYPE
    from pptx.enum.shapes import PP_PLACEHOLDER
    from pptx.util import Inches, Pt
except ImportError as exc:
    raise SystemExit("python-pptx is required. Install it using the case environment's documented package mechanism.") from exc


from preserve import shape_by_id, transfer


def now() -> str:
    return datetime.now(timezone.utc).isoformat()


def write_json(path: Path, value: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for block in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def read_json(path: Path) -> Any:
    return json.loads(path.read_text(encoding="utf-8"))


def slide_notes(slide: Any) -> str:
    if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None:
        return slide.notes_slide.notes_text_frame.text
    return ""


def inspect_deck(path: Path) -> dict[str, Any]:
    prs = Presentation(str(path))
    result: dict[str, Any] = {
        "path": str(path),
        "sha256": sha256(path),
        "bytes": path.stat().st_size,
        "slide_count": len(prs.slides),
        "slide_width_emu": prs.slide_width,
        "slide_height_emu": prs.slide_height,
        "master_count": len(prs.slide_masters),
        "layouts": [],
        "slides": [],
    }
    for master_index, master in enumerate(prs.slide_masters):
        for layout_index, layout in enumerate(master.slide_layouts):
            result["layouts"].append(
                {
                    "master": master_index,
                    "index": layout_index,
                    "name": layout.name,
                    "placeholders": [
                        {"idx": ph.placeholder_format.idx, "name": ph.name, "type": str(ph.placeholder_format.type)}
                        for ph in layout.placeholders
                    ],
                }
            )
    for slide_index, slide in enumerate(prs.slides, 1):
        shapes = []
        for shape_index, shape in enumerate(slide.shapes):
            shapes.append(
                {
                    "index": shape_index,
                    "id": shape.shape_id,
                    "name": shape.name,
                    "type": str(shape.shape_type),
                    "left": shape.left,
                    "top": shape.top,
                    "width": shape.width,
                    "height": shape.height,
                    "text": shape.text if shape.has_text_frame else None,
                    "has_chart": bool(shape.has_chart),
                    "has_table": bool(shape.has_table),
                }
            )
        result["slides"].append(
            {
                "slide": slide_index,
                "title": slide.shapes.title.text if slide.shapes.title and slide.shapes.title.has_text_frame else None,
                "layout": slide.slide_layout.name,
                "notes": slide_notes(slide),
                "shapes": shapes,
            }
        )
    return result


def select_layout(prs: Any, reference: Any) -> Any:
    layouts = [layout for master in prs.slide_masters for layout in master.slide_layouts]
    if not layouts:
        raise ValueError("The base deck has no slide layouts.")
    if reference is None:
        if len(prs.slide_layouts) > 1:
            return prs.slide_layouts[1]
        return layouts[0]
    if isinstance(reference, int):
        if 0 <= reference < len(prs.slide_layouts):
            return prs.slide_layouts[reference]
        if 0 <= reference < len(layouts):
            return layouts[reference]
        raise ValueError(f"Layout index out of range: {reference}")
    matches = [layout for layout in layouts if layout.name == str(reference)]
    if not matches:
        names = [layout.name for layout in layouts]
        raise ValueError(f"Unknown layout {reference!r}; available layouts: {names}")
    return matches[0]


def set_text(shape: Any, text: Any) -> None:
    if not shape.has_text_frame:
        raise ValueError(f"Shape {shape.name!r} has no text frame")
    shape.text_frame.clear()
    shape.text_frame.paragraphs[0].text = "" if text is None else str(text)


def set_bullets(shape: Any, bullets: list[Any]) -> None:
    if not shape.has_text_frame:
        raise ValueError(f"Shape {shape.name!r} has no text frame")
    tf = shape.text_frame
    tf.clear()
    for index, item in enumerate(bullets):
        paragraph = tf.paragraphs[0] if index == 0 else tf.add_paragraph()
        if isinstance(item, dict):
            paragraph.text = str(item.get("text", ""))
            paragraph.level = int(item.get("level", 0))
        else:
            paragraph.text = str(item)
            paragraph.level = 0


def find_shape(slide: Any, reference: Any) -> Any:
    if isinstance(reference, int):
        for shape in slide.shapes:
            if shape.shape_id == reference:
                return shape
        if 0 <= reference < len(slide.shapes):
            return slide.shapes[reference]
    else:
        for shape in slide.shapes:
            if shape.name == str(reference):
                return shape
    raise ValueError(f"Shape {reference!r} was not found on the requested slide")


def set_alt_text(shape: Any, description: str, title: str | None = None) -> None:
    try:
        nodes = shape._element.xpath(".//p:cNvPr")
        if nodes:
            nodes[0].set("descr", description)
            if title:
                nodes[0].set("title", title)
    except Exception:
        # Alt text is helpful metadata but should not invalidate the scientific artifact.
        pass


def source_note(sources: Any) -> str:
    if not isinstance(sources, list):
        return ""
    lines = []
    for source in sources:
        if not isinstance(source, dict):
            continue
        path = source.get("path", "unspecified source")
        locator = source.get("locator", "unspecified locator")
        supports = source.get("supports")
        line = f"- {path} — {locator}"
        if supports:
            line += f" — supports: {supports}"
        lines.append(line)
    return "\n".join(lines)


def apply_notes(slide: Any, entry: dict[str, Any]) -> None:
    notes = str(entry.get("notes") or "")
    citations = source_note(entry.get("sources"))
    if citations and citations not in notes:
        notes = (notes + "\n\nSources:\n" + citations).strip()
    if notes:
        slide.notes_slide.notes_text_frame.text = notes


def add_visual(slide: Any, visual: dict[str, Any]) -> Any:
    kind = visual.get("type")
    geometry = tuple(Inches(float(visual[key])) for key in ("x", "y", "w", "h"))
    source = visual.get("source") or {}
    alt = str(visual.get("alt") or f"{source.get('path', 'source')} {source.get('locator', '')}").strip()
    if kind == "image":
        image_path = Path(str(visual.get("path", "")))
        if not image_path.is_file():
            raise FileNotFoundError(f"Visual image does not exist: {image_path}")
        shape = slide.shapes.add_picture(str(image_path), *geometry)
        for side in ("left", "right", "top", "bottom"):
            key = "crop_" + side
            if key in visual:
                value = float(visual[key])
                if not 0 <= value < 1:
                    raise ValueError(f"{key} must be in [0, 1): {value}")
                setattr(shape, key, value)
        set_alt_text(shape, alt, str(visual.get("name") or "Source visual"))
        return shape
    if kind == "chart":
        chart_type = str(visual.get("chart_type", "column"))
        categories = visual.get("categories") or []
        series = visual.get("series") or []
        if not series:
            raise ValueError("A native chart requires at least one series")
        if chart_type == "scatter":
            data = XyChartData()
            for item in series:
                xs = item.get("x_values") or []
                ys = item.get("values") or []
                if len(xs) != len(ys) or not xs:
                    raise ValueError("Scatter x_values and values must be nonempty and have equal length")
                target = data.add_series(str(item.get("name", "Series")))
                for x_value, y_value in zip(xs, ys):
                    target.add_data_point(float(x_value), float(y_value))
            enum_value = XL_CHART_TYPE.XY_SCATTER
        else:
            if not categories:
                raise ValueError("A categorical chart requires categories")
            data = CategoryChartData()
            data.categories = [str(value) for value in categories]
            for item in series:
                values = item.get("values") or []
                if len(values) != len(categories):
                    raise ValueError("Chart series values must match the number of categories")
                data.add_series(str(item.get("name", "Series")), [float(value) for value in values])
            enum_value = {
                "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
                "bar": XL_CHART_TYPE.BAR_CLUSTERED,
                "line": XL_CHART_TYPE.LINE_MARKERS,
                "pie": XL_CHART_TYPE.PIE,
            }.get(chart_type)
            if enum_value is None:
                raise ValueError(f"Unsupported chart_type: {chart_type}")
        shape = slide.shapes.add_chart(enum_value, *geometry, data)
        chart = shape.chart
        chart.has_legend = bool(visual.get("has_legend", len(series) > 1))
        if visual.get("title"):
            chart.has_title = True
            chart.chart_title.text_frame.text = str(visual["title"])
        if chart_type != "pie":
            if visual.get("y_axis_title"):
                chart.value_axis.has_title = True
                chart.value_axis.axis_title.text_frame.text = str(visual["y_axis_title"])
            if visual.get("x_axis_title"):
                chart.category_axis.has_title = True
                chart.category_axis.axis_title.text_frame.text = str(visual["x_axis_title"])
        set_alt_text(shape, alt, str(visual.get("name") or "Source-bound native chart"))
        return shape
    if kind == "table":
        rows = visual.get("rows") or []
        if not rows or not isinstance(rows, list) or not isinstance(rows[0], list):
            raise ValueError("A native table requires a rectangular nonempty rows array")
        column_count = len(rows[0])
        if column_count == 0 or any(len(row) != column_count for row in rows):
            raise ValueError("Table rows must be rectangular and nonempty")
        shape = slide.shapes.add_table(len(rows), column_count, *geometry)
        table = shape.table
        for row_index, row in enumerate(rows):
            for column_index, value in enumerate(row):
                cell = table.cell(row_index, column_index)
                cell.text = "" if value is None else str(value)
                if visual.get("header", True) and row_index == 0:
                    for paragraph in cell.text_frame.paragraphs:
                        for run in paragraph.runs:
                            run.font.bold = True
        set_alt_text(shape, alt, str(visual.get("name") or "Source-bound native table"))
        return shape
    raise ValueError(f"Unsupported visual type: {kind!r}")


def append_slide(prs: Any, entry: dict[str, Any]) -> Any:
    slide = prs.slides.add_slide(select_layout(prs, entry.get("layout")))
    used_placeholder_ids: set[int] = set()
    if slide.shapes.title is not None and entry.get("title") is not None:
        set_text(slide.shapes.title, entry["title"])
        used_placeholder_ids.add(slide.shapes.title.shape_id)
    placeholders = sorted(slide.placeholders, key=lambda shape: shape.placeholder_format.idx)
    subtitle_shape = None
    if entry.get("subtitle") is not None:
        for shape in placeholders:
            if shape.placeholder_format.type == PP_PLACEHOLDER.SUBTITLE:
                subtitle_shape = shape
                break
        if subtitle_shape is not None:
            set_text(subtitle_shape, entry["subtitle"])
            used_placeholder_ids.add(subtitle_shape.shape_id)
    content_shape = None
    for shape in placeholders:
        if shape.shape_id in used_placeholder_ids or not shape.has_text_frame:
            continue
        if shape.placeholder_format.type in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.SUBTITLE):
            continue
        content_shape = shape
        break
    if entry.get("bullets") is not None:
        if content_shape is None:
            raise ValueError(f"Layout {slide.slide_layout.name!r} has no available body placeholder for bullets")
        set_bullets(content_shape, list(entry["bullets"]))
        used_placeholder_ids.add(content_shape.shape_id)
    elif entry.get("body") is not None:
        if content_shape is None:
            raise ValueError(f"Layout {slide.slide_layout.name!r} has no available body placeholder for text")
        set_text(content_shape, entry["body"])
        used_placeholder_ids.add(content_shape.shape_id)
    for box in entry.get("text_boxes") or []:
        shape = slide.shapes.add_textbox(Inches(float(box["x"])), Inches(float(box["y"])), Inches(float(box["w"])), Inches(float(box["h"])))
        set_text(shape, box.get("text", ""))
        if box.get("font_size"):
            for paragraph in shape.text_frame.paragraphs:
                for run in paragraph.runs:
                    run.font.size = Pt(float(box["font_size"]))
    for visual in entry.get("visuals") or []:
        add_visual(slide, visual)
    apply_notes(slide, entry)
    return slide


def remove_slide(prs: Any, one_based_index: int) -> None:
    if not 1 <= one_based_index <= len(prs.slides):
        raise IndexError(f"Slide index out of range: {one_based_index}")
    slide_id = prs.slides._sldIdLst[one_based_index - 1]
    relationship_id = slide_id.rId
    prs.part.drop_rel(relationship_id)
    del prs.slides._sldIdLst[one_based_index - 1]


def move_slide(prs: Any, source: int, target: int) -> None:
    if not 1 <= source <= len(prs.slides) or not 1 <= target <= len(prs.slides):
        raise IndexError(f"Move indices out of range: {source} -> {target}")
    slide_ids = prs.slides._sldIdLst
    item = slide_ids[source - 1]
    del slide_ids[source - 1]
    slide_ids.insert(target - 1, item)


def apply_operation(prs: Any, operation: dict[str, Any]) -> str:
    op = operation.get("op")
    if op == "append_slide":
        append_slide(prs, operation.get("slide") or {})
        return "appended slide"
    if op == "delete_slide":
        remove_slide(prs, int(operation["slide"]))
        return f"deleted slide {operation['slide']}"
    if op == "move_slide":
        move_slide(prs, int(operation["from"]), int(operation["to"]))
        return f"moved slide {operation['from']} to {operation['to']}"
    slide = prs.slides[int(operation["slide"]) - 1]
    if op == "set_text":
        shape = find_shape(slide, operation["shape"])
        set_text(shape, operation.get("text", ""))
        return f"set text on slide {operation['slide']} shape {shape.name}"
    if op == "set_bullets":
        shape = find_shape(slide, operation["shape"])
        set_bullets(shape, operation.get("bullets") or [])
        return f"set bullets on slide {operation['slide']} shape {shape.name}"
    if op == "set_notes":
        apply_notes(slide, operation)
        return f"set notes on slide {operation['slide']}"
    if op == "add_visual":
        shape = add_visual(slide, operation.get("visual") or {})
        return f"added visual {shape.name} to slide {operation['slide']}"
    raise ValueError(f"Unsupported operation: {op!r}")


def uses_target_template(spec: dict[str, Any]) -> bool:
    target, source = spec.get("template_path"), spec.get("starting_deck_path")
    return spec.get("mode") == "adapt" and bool(target) and (
        not source or Path(target).resolve() != Path(source).resolve()
    )


def build(spec_path: Path, output: Path, record_path: Path) -> dict[str, Any]:
    spec = read_json(spec_path)
    if not isinstance(spec, dict):
        raise ValueError("Build specification root must be an object")
    mode = spec.get("mode", "generate")
    template_path = spec.get("template_path")
    starting_path = spec.get("starting_deck_path")
    migrating = uses_target_template(spec)
    if mode == "generate" or migrating:
        if not template_path:
            raise ValueError("generate mode requires template_path")
        base_path = Path(template_path)
    elif mode in ("edit", "adapt"):
        if not starting_path:
            raise ValueError(f"{mode} mode requires starting_deck_path")
        base_path = Path(starting_path)
    else:
        raise ValueError(f"Unsupported mode: {mode!r}")
    if not base_path.is_file():
        raise FileNotFoundError(f"Base PPTX does not exist: {base_path}")

    prs = Presentation(str(base_path))
    actions: list[str] = []
    migrations = []
    if migrating and (not starting_path or not spec.get("slides") or spec.get("operations")):
        raise ValueError("Cross-template adaptation needs the starting deck and target slide plan in slides")
    source = Presentation(starting_path) if migrating else None
    copied, reserved = {}, set()
    if mode == "generate" or migrating:
        if spec.get("remove_template_slides", True):
            while len(prs.slides):
                remove_slide(prs, 1)
            actions.append("removed template sample slides; retained masters and layouts")
        for index, entry in enumerate(spec.get("slides") or [], 1):
            target = append_slide(prs, entry)
            if migrating:
                source_page = entry.get("source_slide")
                if source_page is not None:
                    if type(source_page) is not int or not 1 <= source_page <= len(source.slides):
                        raise ValueError(f"Source slide out of range: {source_page}")
                    old = source.slides[source_page - 1]
                    if entry.get("retain_notes"):
                        target.notes_slide.notes_text_frame.text = slide_notes(old)
                    for mapping in entry.get("native_objects", []):
                        copied_shape = transfer(shape_by_id(old, mapping["shape_id"]),
                                                target, mapping, copied, reserved)
                        migrations.append({"source_slide":source_page, "source_shape":mapping["shape_id"],
                                           "slide":len(prs.slides), "shape":copied_shape.shape_id})
                elif entry.get("retain_notes") or entry.get("native_objects"):
                    raise ValueError(f"Slide {index} needs source_slide for its protected content")
            actions.append(f"appended planned slide {index}")
    else:
        for operation in spec.get("operations") or []:
            actions.append(apply_operation(prs, operation))

    output.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(output))
    actual = inspect_deck(output)
    expected_count = spec.get("slide_count")
    count_matches = expected_count is None or int(expected_count) == len(prs.slides)
    record = {
        "schema": "source-bound-slides/build-record-v1",
        "created_at": now(),
        "case_id": spec.get("case_id"),
        "mode": mode,
        "spec_path": str(spec_path),
        "base_path": str(base_path),
        "base_sha256": sha256(base_path),
        "output_path": str(output),
        "output_sha256": sha256(output),
        "expected_slide_count": expected_count,
        "actual_slide_count": len(prs.slides),
        "slide_count_matches": count_matches,
        "master_count": actual["master_count"],
        "layouts": actual["layouts"],
        "actions": actions,
        **({"migrations": migrations} if migrating else {}),
        "slides": [
            {"slide": slide["slide"], "title": slide["title"], "layout": slide["layout"], "notes_present": bool(slide["notes"].strip())}
            for slide in actual["slides"]
        ],
    }
    write_json(record_path, record)
    if not count_matches:
        raise ValueError(f"Built {len(prs.slides)} slides but the specification requires {expected_count}; see {record_path}")
    return record


def diff_decks(before_path: Path, after_path: Path) -> dict[str, Any]:
    before = inspect_deck(before_path)
    after = inspect_deck(after_path)
    rows = []
    count = max(len(before["slides"]), len(after["slides"]))
    for index in range(count):
        old = before["slides"][index] if index < len(before["slides"]) else None
        new = after["slides"][index] if index < len(after["slides"]) else None
        if old is None:
            rows.append({"slide": index + 1, "status": "added", "after_title": new["title"]})
            continue
        if new is None:
            rows.append({"slide": index + 1, "status": "removed", "before_title": old["title"]})
            continue
        old_text = [{"id": s["id"], "name": s["name"], "text": s["text"]} for s in old["shapes"]]
        new_text = [{"id": s["id"], "name": s["name"], "text": s["text"]} for s in new["shapes"]]
        old_geometry = [{k: s[k] for k in ("id", "name", "left", "top", "width", "height")} for s in old["shapes"]]
        new_geometry = [{k: s[k] for k in ("id", "name", "left", "top", "width", "height")} for s in new["shapes"]]
        changes = []
        if old["layout"] != new["layout"]:
            changes.append("layout")
        if old_text != new_text:
            changes.append("text_or_shapes")
        if old_geometry != new_geometry:
            changes.append("geometry")
        if old["notes"] != new["notes"]:
            changes.append("notes")
        rows.append(
            {
                "slide": index + 1,
                "status": "modified" if changes else "unchanged",
                "changes": changes,
                "before_title": old["title"],
                "after_title": new["title"],
                "before_text": old_text if "text_or_shapes" in changes else None,
                "after_text": new_text if "text_or_shapes" in changes else None,
            }
        )
    return {
        "schema": "source-bound-slides/deck-diff-v1",
        "created_at": now(),
        "before": {"path": str(before_path), "sha256": before["sha256"], "slide_count": before["slide_count"]},
        "after": {"path": str(after_path), "sha256": after["sha256"], "slide_count": after["slide_count"]},
        "unchanged_slides": sum(row["status"] == "unchanged" for row in rows),
        "modified_slides": sum(row["status"] == "modified" for row in rows),
        "slides": rows,
        "note": "Index-based structural diff; moved slides appear as modified content. Inspect change records for move semantics.",
    }


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    subparsers = parser.add_subparsers(dest="command", required=True)

    inspect_parser = subparsers.add_parser("inspect")
    inspect_parser.add_argument("--deck", type=Path, required=True)
    inspect_parser.add_argument("--output", type=Path, required=True)

    build_parser = subparsers.add_parser("build")
    build_parser.add_argument("--spec", type=Path, required=True)
    build_parser.add_argument("--output", type=Path, required=True)
    build_parser.add_argument("--record", type=Path, required=True)

    diff_parser = subparsers.add_parser("diff")
    diff_parser.add_argument("--before", type=Path, required=True)
    diff_parser.add_argument("--after", type=Path, required=True)
    diff_parser.add_argument("--output", type=Path, required=True)
    args = parser.parse_args()

    if args.command == "inspect":
        result = inspect_deck(args.deck.resolve())
        write_json(args.output, result)
    elif args.command == "build":
        result = build(args.spec.resolve(), args.output.resolve(), args.record.resolve())
    else:
        result = diff_decks(args.before.resolve(), args.after.resolve())
        write_json(args.output, result)
    print(json.dumps({"status": "ok", "command": args.command, "slide_count": result.get("slide_count", result.get("actual_slide_count"))}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception as exc:
        print(json.dumps({"status": "error", "error_type": type(exc).__name__, "message": str(exc)}, ensure_ascii=False), file=sys.stderr)
        sys.exit(1)
