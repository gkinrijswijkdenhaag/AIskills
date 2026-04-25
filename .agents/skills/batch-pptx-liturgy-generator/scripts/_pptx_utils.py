from __future__ import annotations

from copy import deepcopy
from io import BytesIO
import json
import os
from pathlib import Path
from pathlib import PurePosixPath
import posixpath
import shutil
import subprocess
import tempfile
import uuid
import warnings
import zipfile
from typing import Any

from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from _batch_common import clear_unresolved_placeholders, ensure_parent, repo_path, write_json


A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
P14_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main"
PPT_NS = {"a": A_NS, "p": P_NS, "r": R_NS}
CTYPE_NS = {"ct": CT_NS}
PKG_RELTYPE_SLIDE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
PKG_RELTYPE_NOTES_SLIDE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide"


def load_presentation(path: str | Path) -> Presentation:
    return Presentation(str(path))


def copy_pptx_template(template_path: str | Path, output_path: str | Path) -> Path:
    source = Path(template_path)
    target = Path(output_path)
    ensure_parent(target)
    shutil.copyfile(source, target)
    return target


def _read_pptx_members(pptx_path: Path) -> dict[str, bytes]:
    with zipfile.ZipFile(pptx_path, "r") as archive:
        return {info.filename: archive.read(info) for info in archive.infolist()}


def _write_pptx_members(pptx_path: Path, members: dict[str, bytes]) -> None:
    temp_path = _create_temp_pptx_path(pptx_path)
    try:
        with zipfile.ZipFile(temp_path, "w", compression=zipfile.ZIP_DEFLATED) as target_archive:
            for name, data in members.items():
                target_archive.writestr(name, data)
        temp_path.replace(pptx_path)
    finally:
        temp_path.unlink(missing_ok=True)


def _create_temp_pptx_path(target_path: Path) -> Path:
    ensure_parent(target_path)
    fd, temp_name = tempfile.mkstemp(
        suffix=target_path.suffix or ".pptx",
        dir=str(target_path.parent),
    )
    os.close(fd)
    return Path(temp_name)


def save_presentation(prs: Presentation, output_path: str | Path) -> Path:
    resolved = Path(output_path)
    ensure_parent(resolved)
    temp_path = _create_temp_pptx_path(resolved)
    try:
        with warnings.catch_warnings():
            warnings.filterwarnings(
                "ignore",
                message=r"Duplicate name: .*",
                category=UserWarning,
                module=r"zipfile",
            )
            prs.save(str(temp_path))
        _deduplicate_pptx_members(temp_path)
        temp_path.replace(resolved)
    finally:
        temp_path.unlink(missing_ok=True)
    return resolved


def delete_slide(prs: Presentation, index: int) -> None:
    slide_id = prs.slides._sldIdLst[index]
    rel_id = slide_id.rId
    prs.part.drop_rel(rel_id)
    del prs.slides._sldIdLst[index]


def clear_all_slides(prs: Presentation) -> None:
    for index in range(len(prs.slides) - 1, -1, -1):
        delete_slide(prs, index)


def _remove_default_shapes(slide) -> None:
    shape_tree = slide.shapes._spTree
    for shape in list(shape_tree):
        if shape.tag.endswith("extLst"):
            continue
        shape_tree.remove(shape)


def _matching_layout(prs: Presentation, layout_name: str):
    for layout in prs.slide_layouts:
        if layout.name == layout_name:
            return layout
    return prs.slide_layouts[0]


def set_slide_hidden(slide, hidden: bool) -> None:
    if hidden:
        slide._element.set("show", "0")
    elif "show" in slide._element.attrib:
        del slide._element.attrib["show"]


def _shape_id_nodes(slide) -> list[Any]:
    return slide._element.xpath(".//*[local-name()='cNvPr']")


def _next_shape_id(slide) -> int:
    shape_ids = [int(node.get("id")) for node in _shape_id_nodes(slide) if node.get("id")]
    return max(shape_ids, default=0) + 1


def _ensure_unique_shape_ids(slide) -> None:
    seen: set[int] = set()
    next_id = _next_shape_id(slide)
    for node in _shape_id_nodes(slide):
        raw_id = node.get("id")
        if not raw_id:
            continue
        shape_id = int(raw_id)
        if shape_id in seen:
            node.set("id", str(next_id))
            next_id += 1
            continue
        seen.add(shape_id)


def _copy_picture(src_shape, dst_slide) -> None:
    image_stream = BytesIO(src_shape.image.blob)
    picture = dst_slide.shapes.add_picture(image_stream, src_shape.left, src_shape.top, src_shape.width, src_shape.height)
    picture.crop_left = src_shape.crop_left
    picture.crop_right = src_shape.crop_right
    picture.crop_top = src_shape.crop_top
    picture.crop_bottom = src_shape.crop_bottom
    picture.rotation = src_shape.rotation
    _ensure_unique_shape_ids(dst_slide)


def copy_slide_contents(src_slide, dst_slide, same_package: bool) -> None:
    if same_package:
        for shape in src_slide.shapes:
            dst_slide.shapes._spTree.insert_element_before(deepcopy(shape.element), "p:extLst")
    else:
        for shape in src_slide.shapes:
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                _copy_picture(shape, dst_slide)
            else:
                dst_slide.shapes._spTree.insert_element_before(deepcopy(shape.element), "p:extLst")
    _ensure_unique_shape_ids(dst_slide)
    set_slide_hidden(dst_slide, src_slide._element.get("show") == "0")
    set_notes_text(dst_slide, get_notes_text(src_slide))


def append_slide(prs: Presentation, source_slide, same_package: bool = False):
    slide_layout = _matching_layout(prs, source_slide.slide_layout.name)
    new_slide = prs.slides.add_slide(slide_layout)
    _remove_default_shapes(new_slide)
    copy_slide_contents(source_slide, new_slide, same_package=same_package)
    return new_slide


def replace_placeholders_in_text(text: str, replacements: dict[str, Any], clear_unknown: bool = True) -> str:
    updated = text
    for placeholder, value in replacements.items():
        updated = updated.replace(placeholder, "" if value is None else str(value))
    if clear_unknown:
        updated = clear_unresolved_placeholders(updated)
    return updated


def _replace_in_text_frame(text_frame, replacements: dict[str, Any], clear_unknown: bool) -> None:
    for paragraph in text_frame.paragraphs:
        if paragraph.runs:
            for run in paragraph.runs:
                run.text = replace_placeholders_in_text(run.text, replacements, clear_unknown=clear_unknown)
        else:
            paragraph.text = replace_placeholders_in_text(paragraph.text, replacements, clear_unknown=clear_unknown)


def replace_placeholders_in_slide(slide, replacements: dict[str, Any], clear_unknown: bool = True) -> None:
    for shape in iter_shapes_recursive(slide):
        if getattr(shape, "has_text_frame", False):
            _replace_in_text_frame(shape.text_frame, replacements, clear_unknown)
        if getattr(shape, "has_table", False):
            for row in shape.table.rows:
                for cell in row.cells:
                    _replace_in_text_frame(cell.text_frame, replacements, clear_unknown)


def iter_shapes_recursive(container):
    for shape in container.shapes:
        yield shape
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from iter_shapes_recursive(shape)


def iter_text_shapes(slide):
    for shape in iter_shapes_recursive(slide):
        if getattr(shape, "has_text_frame", False):
            yield shape


def find_shapes_with_token(slide, token: str) -> list[Any]:
    return [shape for shape in iter_text_shapes(slide) if token in shape.text]


def set_shape_text(shape, text: str) -> None:
    text_frame = shape.text_frame
    text_frame.clear()
    lines = str(text).splitlines() or [""]
    text_frame.paragraphs[0].text = lines[0]
    for line in lines[1:]:
        paragraph = text_frame.add_paragraph()
        paragraph.text = line


def _replace_placeholder_in_text_frame(text_frame, token: str, value: str) -> bool:
    replaced = False
    for paragraph in text_frame.paragraphs:
        if paragraph.runs:
            paragraph_text = "".join(run.text for run in paragraph.runs)
            if token not in paragraph_text:
                continue
            paragraph_text = paragraph_text.replace(token, value)
            paragraph.runs[0].text = paragraph_text
            for run in paragraph.runs[1:]:
                run.text = ""
            replaced = True
            continue

        if token in paragraph.text:
            paragraph.text = paragraph.text.replace(token, value)
            replaced = True
    return replaced


def replace_placeholder_by_shape_text(slide, token: str, value: str) -> None:
    for shape in find_shapes_with_token(slide, token):
        _replace_placeholder_in_text_frame(shape.text_frame, token, value)


def _paragraph_text_nodes(paragraph) -> list[Any]:
    return paragraph.xpath(".//a:t", namespaces=PPT_NS)


def _shape_text_paragraphs(shape) -> list[Any]:
    return shape.xpath("./p:txBody/a:p", namespaces=PPT_NS)


def _timing_paragraph_ranges(slide_root, shape_id: str) -> list[Any]:
    return slide_root.xpath(
        f".//p:spTgt[@spid='{shape_id}']/p:txEl/p:pRg",
        namespaces=PPT_NS,
    )


def _timing_group_for_range(slide_root, shape_id: str, paragraph_index: int):
    for paragraph_range in _timing_paragraph_ranges(slide_root, shape_id):
        start = paragraph_range.get("st")
        end = paragraph_range.get("end")
        if start != str(paragraph_index) or end != str(paragraph_index):
            continue
        node = paragraph_range
        while node is not None:
            parent = node.getparent()
            if parent is not None and parent.tag == f"{{{P_NS}}}childTnLst" and node.tag == f"{{{P_NS}}}par":
                return node
            node = parent
    return None


def _timing_delay(group) -> int | None:
    if group is None:
        return None
    values = group.xpath("./p:cTn/p:stCondLst/p:cond/@delay", namespaces=PPT_NS)
    for value in values:
        if value and str(value).isdigit():
            return int(value)
    return None


def _retarget_timing_group(group, old_index: int, new_index: int) -> None:
    for paragraph_range in group.xpath(".//p:pRg", namespaces=PPT_NS):
        if paragraph_range.get("st") == str(old_index):
            paragraph_range.set("st", str(new_index))
        if paragraph_range.get("end") == str(old_index):
            paragraph_range.set("end", str(new_index))


def _renumber_timing_ids(slide_root, group) -> None:
    ids = [int(value) for value in slide_root.xpath(".//p:cTn/@id", namespaces=PPT_NS) if str(value).isdigit()]
    next_id = max(ids, default=0) + 1
    for node in group.xpath(".//p:cTn", namespaces=PPT_NS):
        node.set("id", str(next_id))
        next_id += 1


def _apply_timing_expansions(slide_root, shape_id: str, expansions: list[tuple[int, int]]) -> None:
    for paragraph_index, added_count in expansions:
        if added_count <= 0:
            continue

        for paragraph_range in _timing_paragraph_ranges(slide_root, shape_id):
            start = paragraph_range.get("st")
            end = paragraph_range.get("end")
            if start and start.isdigit() and int(start) > paragraph_index:
                paragraph_range.set("st", str(int(start) + added_count))
            if end and end.isdigit() and int(end) > paragraph_index:
                paragraph_range.set("end", str(int(end) + added_count))

        base_group = _timing_group_for_range(slide_root, shape_id, paragraph_index)
        if base_group is None:
            continue

        parent = base_group.getparent()
        if parent is None:
            continue

        base_delay = _timing_delay(base_group)
        sibling_groups = [child for child in parent if child.tag == f"{{{P_NS}}}par"]
        current_position = sibling_groups.index(base_group)
        previous_delay = _timing_delay(sibling_groups[current_position - 1]) if current_position > 0 else None
        delay_increment = base_delay - previous_delay if base_delay is not None and previous_delay is not None else 1000
        if delay_increment <= 0:
            delay_increment = 1000

        insert_at = parent.index(base_group) + 1
        for offset in range(1, added_count + 1):
            clone = deepcopy(base_group)
            _retarget_timing_group(clone, paragraph_index, paragraph_index + offset)
            if base_delay is not None:
                for cond in clone.xpath("./p:cTn/p:stCondLst/p:cond[@delay]", namespaces=PPT_NS):
                    if cond.get("delay", "").isdigit():
                        cond.set("delay", str(base_delay + (delay_increment * offset)))
            _renumber_timing_ids(slide_root, clone)
            parent.insert(insert_at, clone)
            insert_at += 1


def _set_paragraph_xml_text(paragraph, text: str) -> None:
    for line_break in paragraph.xpath("./a:br", namespaces=PPT_NS):
        paragraph.remove(line_break)
    text_nodes = _paragraph_text_nodes(paragraph)
    if not text_nodes:
        run = etree.SubElement(paragraph, f"{{{A_NS}}}r")
        etree.SubElement(run, f"{{{A_NS}}}rPr")
        text_node = etree.SubElement(run, f"{{{A_NS}}}t")
        text_nodes = [text_node]
    text_nodes[0].text = text
    for node in text_nodes[1:]:
        node.text = ""


def _replace_text_placeholders_in_xml_root(root, replacements: dict[str, Any], clear_unknown: bool = False) -> None:
    for shape in root.xpath(".//p:sp[p:txBody]", namespaces=PPT_NS):
        shape_ids = shape.xpath("./p:nvSpPr/p:cNvPr/@id", namespaces=PPT_NS)
        shape_id = shape_ids[0] if shape_ids else None
        expansions: list[tuple[int, int]] = []
        paragraphs = list(_shape_text_paragraphs(shape))
        inserted_offset = 0
        for original_index, paragraph in enumerate(paragraphs):
            text_nodes = _paragraph_text_nodes(paragraph)
            if not text_nodes:
                continue
            original = "".join(node.text or "" for node in text_nodes)
            updated = original
            for placeholder, value in replacements.items():
                updated = updated.replace(placeholder, "" if value is None else str(value))
            if updated == original:
                continue
            if clear_unknown:
                updated = clear_unresolved_placeholders(updated)
            lines = updated.split("\n") if "\n" in updated else [updated]
            paragraph_index = original_index + inserted_offset
            _set_paragraph_xml_text(paragraph, lines[0])
            parent = paragraph.getparent()
            insert_at = parent.index(paragraph) + 1
            for line in lines[1:]:
                clone = deepcopy(paragraph)
                _set_paragraph_xml_text(clone, line)
                parent.insert(insert_at, clone)
                insert_at += 1
            if shape_id and len(lines) > 1:
                expansions.append((paragraph_index, len(lines) - 1))
                inserted_offset += len(lines) - 1

        if shape_id and expansions and root.xpath(".//p:timing", namespaces=PPT_NS):
            _apply_timing_expansions(root, shape_id, expansions)


def replace_text_placeholders_in_pptx_member_xml(
    pptx_path: str | Path,
    member_path: str,
    replacements: dict[str, Any],
    clear_unknown: bool = False,
) -> None:
    pptx_file = Path(pptx_path)
    with zipfile.ZipFile(pptx_file, "r") as archive:
        root = etree.fromstring(archive.read(member_path))

    _replace_text_placeholders_in_xml_root(root, replacements, clear_unknown=clear_unknown)
    updated_xml = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")
    _rewrite_pptx_member(pptx_file, member_path, updated_xml)


def _max_part_number(members: dict[str, bytes], prefix: str, suffix: str) -> int:
    values: list[int] = []
    for name in members:
        if not name.startswith(prefix) or not name.endswith(suffix):
            continue
        number = name[len(prefix) : -len(suffix)]
        if number.isdigit():
            values.append(int(number))
    return max(values, default=0)


def _max_relationship_number(root) -> int:
    values: list[int] = []
    for rel in root.xpath("./pr:Relationship", namespaces={"pr": PKG_REL_NS}):
        rel_id = rel.get("Id", "")
        if rel_id.startswith("rId") and rel_id[3:].isdigit():
            values.append(int(rel_id[3:]))
    return max(values, default=0)


def _normalize_part_path(part_path: str) -> str:
    return posixpath.normpath(PurePosixPath(part_path).as_posix()).lstrip("/")


def _resolve_relationship_target(source_part: str, target: str) -> str:
    source_dir = PurePosixPath(source_part).parent
    return _normalize_part_path(str(source_dir.joinpath(PurePosixPath(target))))


def _relative_target(source_part: str, target_part: str) -> str:
    source_dir_parts = PurePosixPath(source_part).parent.parts
    target_parts = PurePosixPath(target_part).parts
    common = 0
    max_common = min(len(source_dir_parts), len(target_parts))
    while common < max_common and source_dir_parts[common] == target_parts[common]:
        common += 1
    upward = [".."] * (len(source_dir_parts) - common)
    downward = list(target_parts[common:])
    return PurePosixPath(*(upward + downward)).as_posix()


def _relationship_part_path(part_path: str) -> str:
    part = PurePosixPath(part_path)
    return part.parent.joinpath("_rels", part.name + ".rels").as_posix()


def _ensure_content_type_override(content_types_root, part_name: str, content_type: str) -> None:
    xpath = f"./ct:Override[@PartName='{part_name}']"
    if content_types_root.xpath(xpath, namespaces=CTYPE_NS):
        return
    override = etree.Element(f"{{{CT_NS}}}Override")
    override.set("PartName", part_name)
    override.set("ContentType", content_type)
    content_types_root.append(override)


def _refresh_duplicate_part_xml(xml_bytes: bytes) -> bytes:
    root = etree.fromstring(xml_bytes)
    for creation_id in root.xpath(".//p14:creationId", namespaces={"p14": P14_NS}):
        creation_id.set("val", str(uuid.uuid4().int % 2147483647))
    for field in root.xpath(".//a:fld", namespaces=PPT_NS):
        field.set("id", "{" + str(uuid.uuid4()).upper() + "}")
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")


def duplicate_slide_in_pptx(
    pptx_path: str | Path,
    source_slide_index: int,
    insert_after_index: int | None = None,
) -> int:
    pptx_file = Path(pptx_path)
    members = _read_pptx_members(pptx_file)

    presentation_root = etree.fromstring(members["ppt/presentation.xml"])
    presentation_rels_root = etree.fromstring(members["ppt/_rels/presentation.xml.rels"])
    content_types_root = etree.fromstring(members["[Content_Types].xml"])

    slide_ids = presentation_root.xpath("./p:sldIdLst/p:sldId", namespaces=PPT_NS)
    source_index = source_slide_index - 1
    if source_index < 0 or source_index >= len(slide_ids):
        raise IndexError("source_slide_index is out of range")

    insert_index = source_index if insert_after_index is None else insert_after_index - 1
    if insert_index < 0 or insert_index >= len(slide_ids):
        raise IndexError("insert_after_index is out of range")

    rel_lookup = {
        rel.get("Id"): rel
        for rel in presentation_rels_root.xpath("./pr:Relationship", namespaces={"pr": PKG_REL_NS})
    }

    source_rid = slide_ids[source_index].get(f"{{{R_NS}}}id")
    source_rel = rel_lookup[source_rid]
    source_slide_part = _resolve_relationship_target("ppt/presentation.xml", source_rel.get("Target"))
    source_slide_rels_part = _relationship_part_path(source_slide_part)

    next_slide_number = _max_part_number(members, "ppt/slides/slide", ".xml") + 1
    new_slide_part = f"ppt/slides/slide{next_slide_number}.xml"
    members[new_slide_part] = _refresh_duplicate_part_xml(members[source_slide_part])

    if source_slide_rels_part in members:
        slide_rels_root = etree.fromstring(members[source_slide_rels_part])
        notes_rel = None
        for rel in slide_rels_root.xpath("./pr:Relationship", namespaces={"pr": PKG_REL_NS}):
            if rel.get("Type") == PKG_RELTYPE_NOTES_SLIDE:
                notes_rel = rel
                break

        if notes_rel is not None:
            source_notes_part = _resolve_relationship_target(source_slide_part, notes_rel.get("Target"))
            source_notes_rels_part = _relationship_part_path(source_notes_part)
            next_notes_number = _max_part_number(members, "ppt/notesSlides/notesSlide", ".xml") + 1
            new_notes_part = f"ppt/notesSlides/notesSlide{next_notes_number}.xml"
            members[new_notes_part] = _refresh_duplicate_part_xml(members[source_notes_part])

            notes_rel.set("Target", _relative_target(new_slide_part, new_notes_part))

            if source_notes_rels_part in members:
                notes_rels_root = etree.fromstring(members[source_notes_rels_part])
                for rel in notes_rels_root.xpath("./pr:Relationship", namespaces={"pr": PKG_REL_NS}):
                    if rel.get("Type") == PKG_RELTYPE_SLIDE:
                        rel.set("Target", _relative_target(new_notes_part, new_slide_part))
                members[_relationship_part_path(new_notes_part)] = etree.tostring(
                    notes_rels_root,
                    xml_declaration=True,
                    encoding="UTF-8",
                    standalone="yes",
                )

            _ensure_content_type_override(
                content_types_root,
                f"/{new_notes_part}",
                "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml",
            )

        members[_relationship_part_path(new_slide_part)] = etree.tostring(
            slide_rels_root,
            xml_declaration=True,
            encoding="UTF-8",
            standalone="yes",
        )

    next_relationship_id = _max_relationship_number(presentation_rels_root) + 1
    new_relationship = etree.Element(f"{{{PKG_REL_NS}}}Relationship")
    new_relationship.set("Id", f"rId{next_relationship_id}")
    new_relationship.set("Type", PKG_RELTYPE_SLIDE)
    new_relationship.set("Target", _relative_target("ppt/presentation.xml", new_slide_part))
    presentation_rels_root.append(new_relationship)

    next_slide_id = max((int(node.get("id")) for node in slide_ids if node.get("id", "").isdigit()), default=255) + 1
    new_slide_id = etree.Element(f"{{{P_NS}}}sldId")
    new_slide_id.set("id", str(next_slide_id))
    new_slide_id.set(f"{{{R_NS}}}id", f"rId{next_relationship_id}")
    slide_ids[insert_index].addnext(new_slide_id)

    _ensure_content_type_override(
        content_types_root,
        f"/{new_slide_part}",
        "application/vnd.openxmlformats-officedocument.presentationml.slide+xml",
    )

    members["ppt/presentation.xml"] = etree.tostring(
        presentation_root,
        xml_declaration=True,
        encoding="UTF-8",
        standalone="yes",
    )
    members["ppt/_rels/presentation.xml.rels"] = etree.tostring(
        presentation_rels_root,
        xml_declaration=True,
        encoding="UTF-8",
        standalone="yes",
    )
    members["[Content_Types].xml"] = etree.tostring(
        content_types_root,
        xml_declaration=True,
        encoding="UTF-8",
        standalone="yes",
    )
    _write_pptx_members(pptx_file, members)
    return insert_index + 2


def get_pptx_ordered_slide_members(pptx_path: str | Path) -> list[dict[str, str | None]]:
    pptx_file = Path(pptx_path)
    members = _read_pptx_members(pptx_file)
    presentation_root = etree.fromstring(members["ppt/presentation.xml"])
    presentation_rels_root = etree.fromstring(members["ppt/_rels/presentation.xml.rels"])

    rel_lookup = {
        rel.get("Id"): rel
        for rel in presentation_rels_root.xpath("./pr:Relationship", namespaces={"pr": PKG_REL_NS})
    }

    ordered_members: list[dict[str, str | None]] = []
    for slide_id in presentation_root.xpath("./p:sldIdLst/p:sldId", namespaces=PPT_NS):
        slide_rel = rel_lookup[slide_id.get(f"{{{R_NS}}}id")]
        slide_part = _resolve_relationship_target("ppt/presentation.xml", slide_rel.get("Target"))
        notes_part = None
        slide_rels_part = _relationship_part_path(slide_part)
        if slide_rels_part in members:
            slide_rels_root = etree.fromstring(members[slide_rels_part])
            for rel in slide_rels_root.xpath("./pr:Relationship", namespaces={"pr": PKG_REL_NS}):
                if rel.get("Type") == PKG_RELTYPE_NOTES_SLIDE:
                    notes_part = _resolve_relationship_target(slide_part, rel.get("Target"))
                    break
        ordered_members.append({"slide": slide_part, "notes": notes_part})
    return ordered_members


def replace_text_placeholders_in_pptx_xml(
    pptx_path: str | Path,
    replacements: dict[str, Any],
    clear_unknown: bool = False,
) -> None:
    with zipfile.ZipFile(pptx_path, "r") as archive:
        slide_members = sorted(
            [info.filename for info in archive.infolist() if info.filename.startswith("ppt/slides/slide") and info.filename.endswith(".xml")]
        )

    for member in slide_members:
        with zipfile.ZipFile(pptx_path, "r") as archive:
            root = etree.fromstring(archive.read(member))

        _replace_text_placeholders_in_xml_root(root, replacements, clear_unknown=clear_unknown)

        updated_xml = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")
        _rewrite_pptx_member(Path(pptx_path), member, updated_xml)


def get_notes_text(slide) -> str:
    try:
        return slide.notes_slide.notes_text_frame.text.strip()
    except Exception:
        return ""


def set_notes_text(slide, text: str) -> None:
    notes_frame = slide.notes_slide.notes_text_frame
    notes_frame.text = text or ""


def replace_notes_placeholders(slide, replacements: dict[str, Any], clear_unknown: bool = True) -> None:
    for shape in slide.notes_slide.shapes:
        if getattr(shape, "has_text_frame", False):
            _replace_in_text_frame(shape.text_frame, replacements, clear_unknown)


def add_picture_fit(slide, image_path: str | Path, left, top, width, height):
    image_file = Path(image_path)
    with Image.open(image_file) as image:
        img_width, img_height = image.size
    box_ratio = width / height
    image_ratio = img_width / img_height
    if image_ratio > box_ratio:
        render_width = width
        render_height = width / image_ratio
    else:
        render_height = height
        render_width = height * image_ratio
    render_left = left + int((width - render_width) / 2)
    render_top = top + int((height - render_height) / 2)
    picture = slide.shapes.add_picture(str(image_file), render_left, render_top, int(render_width), int(render_height))
    _ensure_unique_shape_ids(slide)
    return picture


def _powershell_literal(value: str) -> str:
    return "'" + value.replace("'", "''") + "'"


def smoke_test_component_merge_via_powerpoint(component_paths: list[str | Path]) -> dict[str, Any]:
    resolved_components = [repo_path(path) or Path(path) for path in component_paths]
    if not resolved_components:
        raise ValueError("At least one component PPTX is required for the merge smoke-test.")

    missing = [str(path) for path in resolved_components if not path.exists()]
    if missing:
        return {
            "ran": False,
            "passed": False,
            "reason": f"Missing component PPTX files: {', '.join(missing)}",
            "base_component": str(resolved_components[0]),
            "tested_components": [str(path) for path in resolved_components[1:]],
        }

    if os.name != "nt":
        return {
            "ran": False,
            "passed": None,
            "reason": "PowerPoint COM merge smoke-test is only available on Windows.",
            "base_component": str(resolved_components[0]),
            "tested_components": [str(path) for path in resolved_components[1:]],
        }

    if len(resolved_components) == 1:
        return {
            "ran": True,
            "passed": True,
            "base_component": str(resolved_components[0]),
            "tested_components": [],
        }

    probe_output = _create_temp_pptx_path(resolved_components[0].parent / "_merge_smoke_test.pptx")
    probe_output.unlink(missing_ok=True)
    copy_pptx_template(resolved_components[0], probe_output)

    component_literals = ", ".join(_powershell_literal(str(path)) for path in resolved_components[1:])
    command = "\n".join(
        [
            "$ErrorActionPreference = 'Stop'",
            f"$outputPath = {_powershell_literal(str(probe_output))}",
            f"$componentPaths = @({component_literals})",
            "$result = [ordered]@{passed = $true; failing_component = $null; inserted_components = @(); error = $null}",
            "$powerPoint = $null",
            "$presentation = $null",
            "try {",
            "  $powerPoint = New-Object -ComObject PowerPoint.Application",
            "  $presentation = $powerPoint.Presentations.Open($outputPath, $false, $false, $false)",
            "  foreach ($componentPath in $componentPaths) {",
            "    try {",
            "      [void]$presentation.Slides.InsertFromFile($componentPath, $presentation.Slides.Count)",
            "      $result.inserted_components += $componentPath",
            "    } catch {",
            "      $result.passed = $false",
            "      $result.failing_component = $componentPath",
            "      $result.error = $_.Exception.Message",
            "      break",
            "    }",
            "  }",
            "  if ($presentation) { $presentation.Save() }",
            "} finally {",
            "  if ($presentation) { $presentation.Close() }",
            "  if ($powerPoint) { $powerPoint.Quit() }",
            "}",
            "$result | ConvertTo-Json -Compress",
        ]
    )

    try:
        result = subprocess.run(
            ["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", command],
            capture_output=True,
            text=True,
            check=False,
        )
        output_lines = [line for line in (result.stdout or "").splitlines() if line.strip()]
        payload = json.loads(output_lines[-1]) if output_lines else {}
        if result.returncode != 0 and not payload:
            message = (result.stderr or result.stdout or "PowerPoint merge smoke-test failed.").strip()
            return {
                "ran": True,
                "passed": False,
                "base_component": str(resolved_components[0]),
                "tested_components": [str(path) for path in resolved_components[1:]],
                "error": message,
            }

        return {
            "ran": True,
            "passed": bool(payload.get("passed", False)),
            "base_component": str(resolved_components[0]),
            "tested_components": [str(path) for path in resolved_components[1:]],
            "inserted_components": list(payload.get("inserted_components") or []),
            "failing_component": payload.get("failing_component"),
            "error": payload.get("error"),
        }
    finally:
        probe_output.unlink(missing_ok=True)


def _merge_presentations_via_powerpoint(component_paths: list[Path], output_path: Path) -> None:
    if os.name != "nt":
        raise RuntimeError("PowerPoint-native deck merge is only available on Windows.")

    ensure_parent(output_path)
    copy_pptx_template(component_paths[0], output_path)
    if len(component_paths) == 1:
        return

    component_literals = ", ".join(_powershell_literal(str(path)) for path in component_paths[1:])
    command = "\n".join(
        [
            "$ErrorActionPreference = 'Stop'",
            f"$outputPath = {_powershell_literal(str(output_path))}",
            f"$componentPaths = @({component_literals})",
            "$powerPoint = $null",
            "$presentation = $null",
            "try {",
            "  $powerPoint = New-Object -ComObject PowerPoint.Application",
            "  $presentation = $powerPoint.Presentations.Open($outputPath, $false, $false, $false)",
            "  foreach ($componentPath in $componentPaths) {",
            "    [void]$presentation.Slides.InsertFromFile($componentPath, $presentation.Slides.Count)",
            "  }",
            "  $presentation.Save()",
            "} finally {",
            "  if ($presentation) { $presentation.Close() }",
            "  if ($powerPoint) { $powerPoint.Quit() }",
            "}",
        ]
    )
    result = subprocess.run(
        ["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", command],
        capture_output=True,
        text=True,
        check=False,
    )
    if result.returncode != 0:
        message = (result.stderr or result.stdout or "PowerPoint merge failed.").strip()
        raise RuntimeError(f"PowerPoint-native deck merge failed: {message}")


def merge_presentations(component_paths: list[str | Path], output_path: str | Path, provenance_path: str | Path | None = None) -> dict[str, Any]:
    if not component_paths:
        raise ValueError("At least one component PPTX is required for merge.")

    resolved_components = [repo_path(path) or Path(path) for path in component_paths]
    missing = [str(path) for path in resolved_components if not path.exists()]
    if missing:
        raise FileNotFoundError(f"Component PPTX files not found for merge: {', '.join(missing)}")

    resolved_output = repo_path(output_path) or Path(output_path)
    provenance = {
        "final_pptx": str(resolved_output),
        "slides": [],
    }

    final_slide_no = 0
    for component_file in resolved_components:
        component_prs = Presentation(str(component_file))
        for slide_index in range(1, len(component_prs.slides) + 1):
            final_slide_no += 1
            provenance["slides"].append(
                {
                    "final_slide_no": final_slide_no,
                    "component": str(component_file),
                    "component_slide_no": slide_index,
                }
            )

    _merge_presentations_via_powerpoint(resolved_components, resolved_output)
    if provenance_path is not None:
        write_json(provenance, provenance_path)
    return provenance


def _rewrite_pptx_member(pptx_path: Path, member_path: str, member_bytes: bytes) -> None:
    members = _read_pptx_members(pptx_path)
    members[member_path] = member_bytes
    _write_pptx_members(pptx_path, members)


def _deduplicate_pptx_members(pptx_path: Path) -> None:
    with zipfile.ZipFile(pptx_path, "r") as source_archive:
        members: dict[str, bytes] = {}
        info_names = [info.filename for info in source_archive.infolist()]
        if len(info_names) == len(set(info_names)):
            return
        for info in source_archive.infolist():
            members[info.filename] = source_archive.read(info)

    temp_path = _create_temp_pptx_path(pptx_path)
    try:
        with zipfile.ZipFile(temp_path, "w", compression=zipfile.ZIP_DEFLATED) as target_archive:
            for name, data in members.items():
                target_archive.writestr(name, data)
        temp_path.replace(pptx_path)
    finally:
        temp_path.unlink(missing_ok=True)


def create_custom_show(pptx_path: str | Path, slide_numbers: list[int], show_name: str = "Intro") -> None:
    presentation_path = Path(pptx_path)
    with zipfile.ZipFile(presentation_path, "r") as archive:
        root = etree.fromstring(archive.read("ppt/presentation.xml"))

    slide_ids = root.findall("p:sldIdLst/p:sldId", namespaces=PPT_NS)
    slide_id_values = [int(node.get("id")) for node in slide_ids]
    selected_ids = [slide_id_values[number - 1] for number in slide_numbers]
    selected_rel_ids = [slide_ids[number - 1].get(f"{{{R_NS}}}id") for number in slide_numbers]

    cust_show_list = root.find("p:custShowLst", namespaces=PPT_NS)
    if cust_show_list is None:
        cust_show_list = etree.SubElement(root, f"{{{P_NS}}}custShowLst")
    else:
        for cust_show in list(cust_show_list):
            if cust_show.get("name") == show_name:
                cust_show_list.remove(cust_show)

    custom_ids = [int(show.get("id")) for show in cust_show_list.findall("p:custShow", namespaces=PPT_NS) if show.get("id")]
    next_id = str(max(custom_ids, default=0) + 1)

    cust_show = etree.SubElement(cust_show_list, f"{{{P_NS}}}custShow", name=show_name, id=next_id)
    sld_list = etree.SubElement(cust_show, f"{{{P_NS}}}sldLst")
    for slide_id, rel_id in zip(selected_ids, selected_rel_ids):
        attributes: dict[str, str] = {}
        if rel_id:
            attributes[f"{{{R_NS}}}id"] = rel_id
        else:
            attributes["id"] = str(slide_id)
        etree.SubElement(sld_list, f"{{{P_NS}}}sld", **attributes)

    updated = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")
    _rewrite_pptx_member(presentation_path, "ppt/presentation.xml", updated)


def read_custom_shows(pptx_path: str | Path) -> dict[str, list[int]]:
    with zipfile.ZipFile(pptx_path, "r") as archive:
        root = etree.fromstring(archive.read("ppt/presentation.xml"))

    slide_entries = root.findall("p:sldIdLst/p:sldId", namespaces=PPT_NS)
    position_by_id = {
        int(node.get("id")): index
        for index, node in enumerate(slide_entries, start=1)
        if node.get("id") is not None
    }
    position_by_rel_id = {
        node.get(f"{{{R_NS}}}id"): index
        for index, node in enumerate(slide_entries, start=1)
        if node.get(f"{{{R_NS}}}id") is not None
    }
    shows: dict[str, list[int]] = {}
    for cust_show in root.findall("p:custShowLst/p:custShow", namespaces=PPT_NS):
        name = cust_show.get("name", "")
        members: list[int] = []
        for slide in cust_show.findall("p:sldLst/p:sld", namespaces=PPT_NS):
            if slide.get("id") is not None:
                slide_id = int(slide.get("id"))
                if slide_id in position_by_id:
                    members.append(position_by_id[slide_id])
                continue

            rel_id = slide.get(f"{{{R_NS}}}id")
            if rel_id and rel_id in position_by_rel_id:
                members.append(position_by_rel_id[rel_id])
        shows[name] = members
    return shows
