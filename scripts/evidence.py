"""Verify source anchors, transcription bindings and saved editable visuals."""
import hashlib
import json
import re
import unicodedata
from decimal import Decimal, InvalidOperation
from pathlib import Path

NUMBER = re.compile(r"(?<![\w.])[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?(?:[eE][+-]?\d+)?")


def normalized(text):
    return " ".join(unicodedata.normalize("NFKC", text).split())


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def numbers(text):
    return {Decimal(n.replace(",", "")) for n in NUMBER.findall(normalized(text))}


def load(path):
    registry = json.loads(path.read_text(encoding="utf-8"))
    sources = {}
    anchors = {}
    for key, item in registry["anchors"].items():
        file = (path.parent / item["file"]).resolve()
        if file not in sources:
            if digest(file) != registry["sha256"][item["file"]]:
                raise ValueError(f"Source changed: {item['file']}")
            sources[file] = normalized(file.read_text(encoding="utf-8"))
        section, quote = normalized(item["section"]), normalized(item["quote"])
        source = sources[file]
        start = source.find(section)
        end = len(source)
        if item.get("until"):
            end = source.find(normalized(item["until"]), start + len(section))
        if not section or not quote or start < 0 or end < 0 or quote not in source[start:end]:
            raise ValueError(f"Anchor {key}: quote not found within its declared section")
        anchors[key] = {**item, "file": str(file), "quote": quote}
    if not anchors:
        raise ValueError("Evidence registry has no anchors")
    return anchors


def claim(anchors, item, root):
    supported = set()
    for source in item.get("sources", []):
        ref = anchors.get(source.get("anchor"))
        if not ref or str((root / source["file"]).resolve()) != ref["file"] or source["locator"] != ref["section"]:
            raise ValueError(f"Unverified source locator for {item.get('text', 'claim')!r}")
        supported |= numbers(ref["quote"])
    if not item.get("sources"):
        raise ValueError("Claim has no verified anchor")
    asserted = numbers(item["text"]) | numbers(item.get("visible_text", ""))
    if asserted - supported:
        raise ValueError(f"Claim contains unverified numeric tokens: {sorted(map(str, asserted - supported))}")


def rows(anchors, columns, values, bindings):
    if len(values) != len(bindings) or any(len(r) != len(columns) for r in values + bindings):
        raise ValueError("Bind every table/chart cell to a source anchor (category and missing cells included)")
    for row, refs in zip(values, bindings):
        for idx, (value, key) in enumerate(zip(row, refs)):
            anchor = anchors.get(key)
            if not anchor:
                raise ValueError(f"Unknown cell anchor {key!r} for {row[0]!r}, {columns[idx]!r}")
            quote = anchor["quote"]
            if not value.strip():
                if not anchor.get("missing_value"):
                    raise ValueError("Blank values require explicit evidence of missingness")
                continue
            try:
                numeric = Decimal(value.replace(",", ""))
            except InvalidOperation:
                numeric = None
            if numeric is not None:
                if not numeric.is_finite() or numeric not in numbers(quote):
                    raise ValueError(f"Value {value!r} for {row[0]!r}, {columns[idx]!r} is absent from anchor {key!r}")
            elif normalized(value).casefold() not in quote.casefold():
                raise ValueError(f"Cell {value!r} is absent from anchor {key!r}")


def visual(slide, refs, anchors, root, catalog=None):
    remaining = [s for s in slide.shapes if s.has_chart or s.has_table or
                 str(s.shape_type).startswith("PICTURE")]
    for ref in refs:
        anchor = anchors.get(ref.get("anchor"))
        if not anchor or str((root / ref["file"]).resolve()) != anchor["file"] or ref["locator"] != anchor["section"]:
            raise ValueError("Visual has an unverified source locator")
        if "transcription" in ref:
            data = ref["transcription"]
            columns, values = data["columns"], data["rows"]
            if catalog is None:
                rows(anchors, columns, values, data["bindings"])
            else:
                check_rows(catalog, columns, values, data["fact_ids"], study=ref["study"],
                           condition=ref["condition"], unit=ref["unit"])
            match = next((s for s in remaining if matches(s, ref["representation"], columns, values, ref.get("unit"))), None)
        elif "image_sha1" in ref:
            match = next((s for s in remaining if str(s.shape_type).startswith("PICTURE") and
                          s.image.sha1 == ref["image_sha1"]), None)
        else:
            raise ValueError("Visual must record source transcription or original image fingerprint")
        if match is None:
            raise ValueError(f"Saved visual differs from evidence for {ref.get('figure_id', ref['locator'])}")
        remaining.remove(match)
    if remaining:
        raise ValueError(f"{len(remaining)} saved figure objects lack a verified binding")


def matches(shape, mode, columns, values, unit):
    if mode == "table" and shape.has_table:
        return [[c.text for c in row.cells] for row in shape.table.rows] == [columns, *values]
    if mode in {"bar", "line"} and shape.has_chart:
        chart = shape.chart
        expect = [(columns[i], tuple(float(row[i]) if row[i].strip() else None for row in values))
                  for i in range(1, len(columns))]
        axis = chart.value_axis
        if unit and (not axis.has_title or unit not in axis.axis_title.text_frame.text):
            return False
        return ([str(c.label) for c in chart.plots[0].categories] == [row[0] for row in values] and
                [(s.name, tuple(s.values)) for s in chart.series] == expect)
    return False


def _token(text):
    return normalized(str(text)).casefold()


def facts(path, anchors):
    document = json.loads(path.read_text(encoding="utf-8"))
    contexts = document.get("contexts", {})
    result = {}
    for key, record in document.get("facts", {}).items():
        context = contexts[record["context"]]
        anchor = anchors[record["anchor"]]
        context_anchor = anchors[context["anchor"]]
        unit_anchor = anchors[context.get("unit_anchor", context["anchor"])]
        pair = normalized(record["source_pair"])
        category = _token(record["source_category"])
        value = Decimal(str(record["value"]).replace(",", ""))
        if not value.is_finite() or pair not in anchor["quote"] or numbers(pair) != {value} or not category or category not in _token(pair):
            raise ValueError(f"Fact {key} has no unique source category/value pair")
        condition = normalized(context["source_condition"])
        if not condition or condition not in context_anchor["quote"]:
            raise ValueError(f"Fact {key} has no verified study condition")
        if (not normalized(context["study"]) or not normalized(context["condition"]) or
                not _token(context["source_unit"]) or _token(context["source_unit"]) not in _token(unit_anchor["quote"])):
            raise ValueError(f"Fact {key} has an incomplete study, condition or source unit")
        if not all(anchors[context[k]]["file"] == anchor["file"] and
                   anchors[context[k]]["section"] == anchor["section"]
                   for k in ("anchor", "unit_anchor") if k in context):
            raise ValueError(f"Fact {key} crosses source contexts")
        label, unit = normalized(record["label"]), normalized(context["unit"])
        if not label or not unit:
            raise ValueError(f"Fact {key} has no display label or unit")
        result[key] = {**record, "label":label, "unit":unit, "value":value,
                       "study":context["study"], "condition":context["condition"],
                       "source_condition":condition, "source_unit":context["source_unit"]}
    return result


def _display_value(value):
    return format(value, "f")


def mention(fact):
    return f'{fact["label"]}: {_display_value(fact["value"])} {fact["unit"]}'


def check_claim(catalog, item):
    keys = item.get("fact_ids", [])
    text, visible = normalized(item["text"]), normalized(item.get("visible_text", ""))
    if not keys and not (numbers(text) or numbers(visible)):
        return
    if not keys or len(keys) != len(set(keys)):
        raise ValueError("Quantitative claims need distinct fact IDs")
    sources = {source.get("anchor") for source in item.get("sources", [])}
    for key in keys:
        fact = catalog.get(key)
        if fact is None or fact["anchor"] not in sources:
            raise ValueError(f"Quantitative claim lacks the paired locator for {key}")
        if item.get("study") != fact["study"] or item.get("condition") != fact["condition"]:
            raise ValueError(f"Claim study/condition differs from fact {key}")
        phrase = mention(fact)
        if phrase not in text or (visible and phrase not in visible):
            raise ValueError(f"Claim must contain the exact category/value/unit phrase {phrase!r}")
        text = text.replace(phrase, "", 1)
        visible = visible.replace(phrase, "", 1)
    if numbers(text) or numbers(visible):
        raise ValueError("Claim contains a number outside its fact phrases")


def check_rows(catalog, columns, data, bindings, *, study, condition, unit):
    if len(data) != len(bindings):
        raise ValueError("Each chart/table row needs matching fact IDs")
    for row, keys in zip(data, bindings):
        if len(keys) != len(columns)-1:
            raise ValueError("Each value column needs a fact ID")
        for column, key, value in zip(columns[1:], keys, row[1:]):
            fact = catalog.get(key)
            if fact is None:
                raise ValueError(f"Missing or unknown fact ID {key!r}")
            raw = Decimal(value.replace(",", "")) if value.strip() else None
            if (_token(row[0]) != _token(fact["label"]) or raw != fact["value"] or
                _token(column) != _token(fact["series"]) or _token(unit) != _token(fact["unit"]) or
                study != fact["study"] or condition != fact["condition"]):
                raise ValueError(f"Row {row[0]!r}/{column!r} does not match category, value, series, unit and study condition for {key}")
