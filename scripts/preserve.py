"""Preserve native slide objects while moving content into a different template."""
from copy import deepcopy
from pathlib import PurePosixPath

from lxml import etree
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI
from pptx.util import Inches

REL_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
SUPPORTED_PARTS = ("/ppt/charts/", "/ppt/media/", "/ppt/embeddings/")


def shape_by_id(slide, shape_id):
    return next(shape for shape in slide.shapes if shape.shape_id == int(shape_id))


def _rewrite(element, rel_ids):
    for child in element.iter():
        for attr, value in list(child.attrib.items()):
            if attr.startswith(REL_NS) and value in rel_ids:
                child.set(attr, rel_ids[value])


def _clone_part(original, package, copied, reserved):
    if original in copied:
        return copied[original]
    if not str(original.partname).startswith(SUPPORTED_PARTS):
        raise ValueError(f"Protected object has an unsupported linked part: {original.partname}")
    path = PurePosixPath(str(original.partname))
    used = {str(part.partname) for part in package.iter_parts()} | reserved
    index = 1
    while True:
        name = str(path.with_name(f"migrated{index}_{path.name}"))
        if name not in used:
            break
        index += 1
    reserved.add(name)
    part = Part.load(PackURI(name), original.content_type, package, original.blob)
    copied[original] = part
    remap = {}
    for rel in original.rels.values():
        if rel.is_external:
            target = rel.target_ref
        else:
            target = _clone_part(rel.target_part, package, copied, reserved)
        remap[rel.rId] = part.relate_to(target, rel.reltype, rel.is_external)
    if remap:
        xml = etree.fromstring(part.blob)
        _rewrite(xml, remap)
        part.blob = etree.tostring(xml, encoding="UTF-8")
    return part


def transfer(shape, new_slide, mapping, copied, reserved):
    if shape.is_placeholder or not (shape.has_chart or shape.has_table or
                                    str(shape.shape_type).startswith("PICTURE")):
        raise ValueError("Native transfer supports non-placeholder pictures, charts and tables; map other text into target placeholders")
    element = deepcopy(shape._element)
    source_part = shape.part
    ids = {value for child in element.iter() for attr, value in child.attrib.items()
           if attr.startswith(REL_NS)}
    remap = {}
    for rid in sorted(ids):
        rel = source_part.rels[rid]
        target = rel.target_ref if rel.is_external else _clone_part(
            rel.target_part, new_slide.part.package, copied, reserved)
        remap[rid] = new_slide.part.relate_to(target, rel.reltype, rel.is_external)
    _rewrite(element, remap)
    shape_id = new_slide.shapes._next_shape_id
    element.xpath(".//p:cNvPr")[0].set("id", str(shape_id))
    new_slide.shapes._spTree.insert_element_before(element, "p:extLst")
    saved = shape_by_id(new_slide, shape_id)
    for src, attr in (("x", "left"), ("y", "top"), ("w", "width"), ("h", "height")):
        setattr(saved, attr, Inches(float(mapping[src])))
    return saved


def _content(part, visited):
    if part in visited:
        return None
    links = tuple(sorted((r.rId, r.reltype, r.target_ref if r.is_external else
                          _content(r.target_part, visited | {part})) for r in part.rels.values()))
    return part.blob, links


def fingerprint(shape):
    dependencies = {}
    for el in shape._element.iter():
        for attr, rid in el.attrib.items():
            if attr.startswith(REL_NS) and rid in shape.part.rels:
                rel = shape.part.rels[rid]
                dependencies[rid] = rel.target_ref if rel.is_external else _content(rel.target_part, {shape.part})
    return shape._element.xml, dependencies


def protected_content_equal(source, target):
    if source.has_chart and target.has_chart:
        a, b = source.chart.part, target.chart.part
        def payload(part):
            return sorted(r.target_part.blob for r in part.rels.values() if not r.is_external
                          and "/embeddings/" in str(r.target_part.partname))
        def chart_xml(part):
            xml = etree.fromstring(part.blob)
            for node in xml.iter():
                for name in list(node.attrib):
                    if name.startswith(REL_NS):
                        node.set(name, "")
            return etree.tostring(xml, method="c14n")
        return chart_xml(a) == chart_xml(b) and payload(a) == payload(b)
    if source.has_table and target.has_table:
        return [[cell.text for cell in row.cells] for row in source.table.rows] == [
            [cell.text for cell in row.cells] for row in target.table.rows]
    if all(str(s.shape_type).startswith("PICTURE") for s in (source, target)):
        return source.image.sha1 == target.image.sha1
    if source.has_text_frame and target.has_text_frame:
        return source.text == target.text
    return False
