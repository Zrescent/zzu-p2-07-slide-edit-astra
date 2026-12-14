#!/usr/bin/env python3
"""Controlled academic PPTX generation, object-level editing, evidence, and validation."""
from __future__ import annotations

import argparse
from copy import deepcopy
from datetime import datetime, timezone
import hashlib
import json
import math
from pathlib import Path
import re
import shutil
import sys
from typing import Any

from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER
from pptx.util import Inches, Pt

from rendering import (
    RenderError,
    compare_preview_sets,
    load_layout_metrics,
    pdf_to_pngs,
    render_pdf,
    select_backend,
)


SUPPORTED_CATEGORY_CHARTS = {
    "COLUMN_CLUSTERED", "COLUMN_STACKED", "COLUMN_STACKED_100",
    "BAR_CLUSTERED", "BAR_STACKED", "BAR_STACKED_100",
    "LINE", "LINE_MARKERS", "AREA", "AREA_STACKED",
}


class PipelineError(RuntimeError):
    def __init__(self, message: str, status: str = "failed"):
        super().__init__(message)
        self.status = status


def utc_now() -> str:
    return datetime.now(timezone.utc).isoformat()


def read_json(path: Path) -> Any:
    return json.loads(path.read_text(encoding="utf-8-sig"))


def write_json(path: Path, value: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_suffix(path.suffix + ".tmp")
    temporary.write_text(
        json.dumps(value, ensure_ascii=False, indent=2, sort_keys=True) + "\n",
        encoding="utf-8",
    )
    temporary.replace(path)


def write_text(path: Path, text: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(text, encoding="utf-8")


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for block in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def text_hash(text: str) -> str:
    return sha256_bytes(text.encode("utf-8"))


def enum_name(value: Any) -> str:
    return str(value) if value is not None else ""


def shape_text(shape: Any) -> str:
    if getattr(shape, "has_text_frame", False):
        return shape.text_frame.text
    return ""


def chart_points(series_xml: Any, branch: str) -> list[dict]:
    points = []
    for point in series_xml.xpath(f"./c:{branch}//c:pt"):
        values = point.xpath("./c:v/text()")
        points.append({"index": int(point.get("idx", "0")), "value": values[0] if values else ""})
    points.sort(key=lambda item: item["index"])
    return points


def axis_title(chart: Any, axis_name: str) -> str:
    try:
        axis = getattr(chart, axis_name)
        return axis.axis_title.text_frame.text if axis.has_title else ""
    except (AttributeError, ValueError):
        return ""


def chart_audit(chart: Any) -> dict:
    chart_space = chart._chartSpace
    series_records = []
    categories: list[dict] = []
    for index, series_xml in enumerate(chart_space.xpath(".//c:ser")):
        names = series_xml.xpath("./c:tx//c:v/text()")
        formats = series_xml.xpath("./c:val/c:numRef/c:numCache/c:formatCode/text()")
        formulas = series_xml.xpath("./c:val/c:numRef/c:f/text()")
        cat_formulas = series_xml.xpath("./c:cat//c:f/text()")
        if index == 0:
            categories = chart_points(series_xml, "cat")
        series_records.append({
            "name": names[0] if names else "",
            "values": chart_points(series_xml, "val"),
            "number_format": formats[0] if formats else "",
            "value_formula": formulas[0] if formulas else "",
            "category_formula": cat_formulas[0] if cat_formulas else "",
        })
    workbooks = []
    external_relationships = []
    for relationship in chart.part.rels.values():
        if relationship.is_external:
            external_relationships.append({
                "rId": relationship.rId, "reltype": relationship.reltype, "target": relationship.target_ref,
            })
        elif relationship.reltype.endswith("/package"):
            blob = relationship.target_part.blob
            workbooks.append({
                "partname": str(relationship.target_part.partname),
                "sha256": sha256_bytes(blob),
                "bytes": len(blob),
            })
    title = ""
    if chart.has_title:
        title = chart.chart_title.text_frame.text
    figure_match = re.search(r"(?:图|Figure|Fig\.)\s*\d+(?:[-–.]\d+)*", title, re.I)
    value_axis_title = axis_title(chart, "value_axis")
    return {
        "chart_type": enum_name(chart.chart_type),
        "title": title,
        "figure_label": figure_match.group(0) if figure_match else "",
        "units": value_axis_title,
        "axis_titles": {"value": value_axis_title, "category": axis_title(chart, "category_axis")},
        "external_relationships": sorted(external_relationships, key=lambda item: item["rId"]),
        "categories": categories,
        "series": series_records,
        "workbooks": sorted(workbooks, key=lambda item: item["partname"]),
        "chart_xml_sha256": sha256_bytes(etree.tostring(chart_space)),
    }


def iter_shapes(shapes: Any, slide_key: str, prefix: str = ""):
    for shape in shapes:
        object_id = f"{slide_key}:{prefix}sh{shape.shape_id}"
        yield shape, object_id
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from iter_shapes(shape.shapes, slide_key, f"{prefix}sh{shape.shape_id}/")


def object_audit(shape: Any, object_id: str) -> dict:
    record = {
        "object_id": object_id,
        "shape_id": shape.shape_id,
        "name": shape.name,
        "shape_type": enum_name(shape.shape_type),
        "bbox_emu": [int(shape.left), int(shape.top), int(shape.width), int(shape.height)],
        "xml_sha256": sha256_bytes(etree.tostring(shape._element)),
        "text": shape_text(shape),
        "text_sha256": text_hash(shape_text(shape)),
        "placeholder": None,
        "chart": None,
        "table": None,
        "image_sha256": None,
    }
    if shape.is_placeholder:
        record["placeholder"] = {
            "index": shape.placeholder_format.idx,
            "type": enum_name(shape.placeholder_format.type),
        }
    if getattr(shape, "has_chart", False):
        record["chart"] = chart_audit(shape.chart)
    if getattr(shape, "has_table", False):
        record["table"] = [
            [
                {"text": cell.text, "text_sha256": text_hash(cell.text)}
                for cell in row.cells
            ]
            for row in shape.table.rows
        ]
    if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
        try:
            record["image_sha256"] = sha256_bytes(shape.image.blob)
        except Exception as error:
            record["image_error"] = str(error)
    return record


def role_guess(slide_number: int, slide_count: int, title: str) -> str:
    lowered = title.lower()
    if slide_number == 1:
        return "title_or_problem"
    if re.search(r"参考文献|references|bibliography", lowered):
        return "references"
    if re.search(r"谢谢|致谢|thanks|acknowledg", lowered) and slide_number == slide_count:
        return "closing"
    if re.search(r"方法|实验设计|method|materials|workflow", lowered):
        return "methods"
    if re.search(r"结果|发现|result|finding", lowered):
        return "results"
    if re.search(r"讨论|局限|limitation|discussion", lowered):
        return "discussion"
    if re.search(r"结论|总结|conclusion|summary", lowered):
        return "conclusion"
    return "content_unclassified"


def slide_non_shape_hash(slide: Any) -> str:
    slide_xml = deepcopy(slide._element)
    shape_tags = {"sp", "grpSp", "graphicFrame", "pic", "cxnSp", "contentPart"}
    for shape_tree in slide_xml.xpath(".//p:cSld/p:spTree"):
        for child in list(shape_tree):
            if etree.QName(child).localname in shape_tags:
                shape_tree.remove(child)
    return sha256_bytes(etree.tostring(slide_xml))


def inspect_presentation(path: Path) -> dict:
    path = path.resolve()
    presentation = Presentation(str(path))
    slide_count = len(presentation.slides)
    masters = []
    for master_index, master in enumerate(presentation.slide_masters, start=1):
        layouts = []
        for layout in master.slide_layouts:
            layouts.append({
                "name": layout.name,
                "partname": str(layout.part.partname),
                "placeholders": [
                    {
                        "index": placeholder.placeholder_format.idx,
                        "type": enum_name(placeholder.placeholder_format.type),
                        "name": placeholder.name,
                    }
                    for placeholder in layout.placeholders
                ],
            })
        masters.append({"index": master_index, "partname": str(master.part.partname), "layouts": layouts})
    slides = []
    for slide_number, slide in enumerate(presentation.slides, start=1):
        slide_key = f"s{slide_number:03d}"
        objects = [object_audit(shape, object_id) for shape, object_id in iter_shapes(slide.shapes, slide_key)]
        title = slide.shapes.title.text if slide.shapes.title is not None else ""
        notes = ""
        if slide.has_notes_slide:
            notes_frame = slide.notes_slide.notes_text_frame
            notes = notes_frame.text if notes_frame is not None else ""
        relationships = []
        for relationship in slide.part.rels.values():
            if relationship.is_external:
                relationships.append({
                    "reltype": relationship.reltype,
                    "target": relationship.target_ref,
                    "external": True,
                })
        citation_candidates = [
            item["object_id"] for item in objects
            if re.search(r"doi\s*:|https?://|\[[0-9,;\- ]+\]|et al\.|参考文献|来源[:：]", item["text"], re.I)
        ]
        slides.append({
            "slide_key": slide_key,
            "slide_number": slide_number,
            "slide_id": slide.slide_id,
            "title": title,
            "role_guess": role_guess(slide_number, slide_count, title),
            "role_basis": "filename-independent title/position heuristic; requires human evidence review",
            "layout": slide.slide_layout.name,
            "layout_partname": str(slide.slide_layout.part.partname),
            "master_partname": str(slide.slide_layout.slide_master.part.partname),
            "objects": objects,
            "notes": notes,
            "notes_sha256": text_hash(notes),
            "citation_candidates": citation_candidates,
            "external_relationships": sorted(relationships, key=lambda item: (item["reltype"], item["target"])),
            "slide_xml_sha256": sha256_bytes(etree.tostring(slide._element)),
            "slide_non_shape_xml_sha256": slide_non_shape_hash(slide),
        })
    return {
        "file": str(path),
        "sha256": sha256_file(path),
        "slide_width_emu": presentation.slide_width,
        "slide_height_emu": presentation.slide_height,
        "slide_count": slide_count,
        "masters": masters,
        "slides": slides,
    }


def command_inspect(args: argparse.Namespace) -> int:
    source = Path(args.input)
    if not source.is_file():
        raise PipelineError(f"Input PPTX not found: {source}", "missing_input")
    audit = inspect_presentation(source)
    write_json(Path(args.output), audit)
    print(json.dumps({"status": "completed", "output": str(Path(args.output).resolve()), "slides": audit["slide_count"]}, ensure_ascii=False))
    return 0


def flatten_objects(audit: dict) -> dict[str, dict]:
    return {
        item["object_id"]: item
        for slide in audit["slides"]
        for item in slide["objects"]
    }


def revision_permissions(revision: dict) -> tuple[set[int], set[str]]:
    allowed_slides = set(revision.get("allowed_slides", []))
    allowed_objects = set()
    for edit in revision.get("edits", []):
        if edit.get("action") != "set_notes" and edit.get("object_id"):
            allowed_objects.add(edit["object_id"])
        if "citations" in edit:
            if edit.get("citation_object_id"):
                allowed_objects.add(edit["citation_object_id"])
            else:
                allowed_objects.add(f"s{edit['slide']:03d}:CITATIONS_AUTO")
    return allowed_slides, allowed_objects


def diff_audits(before: dict, after: dict, allowed_slides: set[int], allowed_objects: set[str]) -> dict:
    changes = []
    violations = []
    before_slides = {slide["slide_key"]: slide for slide in before["slides"]}
    after_slides = {slide["slide_key"]: slide for slide in after["slides"]}
    all_keys = sorted(set(before_slides) | set(after_slides))
    changed_slide_numbers = []
    for key in all_keys:
        old_slide = before_slides.get(key)
        new_slide = after_slides.get(key)
        slide_number = (old_slide or new_slide)["slide_number"]
        permitted_page = slide_number in allowed_slides
        if old_slide is None or new_slide is None:
            change = {"slide": slide_number, "kind": "slide_added_or_removed", "before": old_slide, "after": new_slide}
            changes.append(change)
            changed_slide_numbers.append(slide_number)
            if not permitted_page:
                violations.append(change)
            continue
        for field in ("slide_id", "layout", "layout_partname", "master_partname", "slide_non_shape_xml_sha256"):
            if old_slide[field] != new_slide[field]:
                change = {"slide": slide_number, "kind": field, "before": old_slide[field], "after": new_slide[field]}
                changes.append(change)
                violations.append(change)
        old_objects = {item["object_id"]: item for item in old_slide["objects"]}
        new_objects = {item["object_id"]: item for item in new_slide["objects"]}
        slide_changed = False
        for object_id in sorted(set(old_objects) | set(new_objects)):
            old_object = old_objects.get(object_id)
            new_object = new_objects.get(object_id)
            if old_object == new_object:
                continue
            slide_changed = True
            auto_citation = bool(new_object and new_object.get("name") == "CITATIONS_AUTO")
            auto_permission = f"{key}:CITATIONS_AUTO" in allowed_objects
            permitted_object = object_id in allowed_objects or (auto_citation and auto_permission)
            change = {
                "slide": slide_number,
                "kind": "object",
                "object_id": object_id,
                "before": old_object,
                "after": new_object,
                "permitted": permitted_page and permitted_object,
            }
            changes.append(change)
            if not (permitted_page and permitted_object):
                violations.append(change)
        for field in ("notes", "external_relationships"):
            if old_slide[field] != new_slide[field]:
                slide_changed = True
                change = {"slide": slide_number, "kind": field, "before": old_slide[field], "after": new_slide[field]}
                changes.append(change)
                if not permitted_page:
                    violations.append(change)
        if old_slide["slide_xml_sha256"] != new_slide["slide_xml_sha256"] and not slide_changed:
            slide_changed = True
            change = {"slide": slide_number, "kind": "slide_xml", "before": old_slide["slide_xml_sha256"], "after": new_slide["slide_xml_sha256"]}
            changes.append(change)
            if not permitted_page:
                violations.append(change)
        if slide_changed or old_slide["title"] != new_slide["title"]:
            changed_slide_numbers.append(slide_number)
    return {
        "allowed_slides": sorted(allowed_slides),
        "allowed_objects": sorted(allowed_objects),
        "changed_slides": sorted(set(changed_slide_numbers)),
        "changes": changes,
        "violations": violations,
        "passed": not violations,
    }


def require_keys(value: dict, keys: list[str], context: str) -> None:
    missing = [key for key in keys if key not in value]
    if missing:
        raise PipelineError(f"{context} missing required fields: {', '.join(missing)}", "conflict")


def validate_series(categories: list, series: list, context: str) -> None:
    if not series:
        raise PipelineError(f"{context} requires at least one series.", "conflict")
    for item in series:
        require_keys(item, ["name", "values"], context)
        if len(item["values"]) != len(categories):
            raise PipelineError(f"{context} series/category length mismatch.", "conflict")
        for number in item["values"]:
            if isinstance(number, bool) or not isinstance(number, (int, float)) or not math.isfinite(number):
                raise PipelineError(f"{context} contains a non-finite or non-numeric value.", "conflict")


def validate_plan(plan: dict, task_path: Path) -> None:
    require_keys(plan, ["mode", "audience", "duration_minutes", "slide_count", "source_materials"], "plan")
    if plan["mode"] not in ("generate", "edit"):
        raise PipelineError("plan.mode must be generate or edit.", "conflict")
    if not str(plan["audience"]).strip() or plan["duration_minutes"] <= 0 or plan["slide_count"] < 1:
        raise PipelineError("Audience, positive duration, and positive slide count are required.", "conflict")
    if not task_path.is_file():
        raise PipelineError(f"task.md not found: {task_path}", "missing_input")
    for source in plan["source_materials"]:
        source_path = Path(source if isinstance(source, str) else source.get("path", ""))
        if not source_path.is_absolute() or not source_path.is_file():
            raise PipelineError(f"Source material missing or path not absolute: {source_path}", "missing_input")
    if plan["mode"] == "generate":
        template = Path(plan.get("template_pptx", ""))
        if not template.is_absolute() or not template.is_file():
            raise PipelineError("Generation requires an existing absolute template_pptx path.", "missing_input")
        specs = plan.get("slide_specs", [])
        if len(specs) != plan["slide_count"]:
            raise PipelineError("slide_specs length does not equal required slide_count.", "conflict")
        duration = 0
        for index, spec in enumerate(specs, start=1):
            require_keys(spec, ["layout", "title", "claim", "bullets", "duration_seconds", "evidence", "citations"], f"slide_specs[{index}]")
            duration += spec["duration_seconds"]
            if spec.get("chart"):
                chart = spec["chart"]
                require_keys(chart, ["categories", "series", "x", "y", "width", "height", "title", "figure_label", "units", "number_format"], f"slide {index} chart")
                validate_series(chart["categories"], chart["series"], f"slide {index} chart")
                if chart.get("chart_type", "COLUMN_CLUSTERED") not in SUPPORTED_CATEGORY_CHARTS:
                    raise PipelineError(f"Unsupported generated category chart type: {chart.get('chart_type')}", "conflict")
        if abs(duration - plan["duration_minutes"] * 60) > 0.001:
            raise PipelineError("Sum of slide durations does not equal duration_minutes.", "conflict")
    else:
        source = Path(plan.get("source_pptx", ""))
        if not source.is_absolute() or not source.is_file():
            raise PipelineError("Editing requires an existing absolute source_pptx path.", "missing_input")
        revisions = plan.get("revisions", [])
        if not revisions:
            raise PipelineError("Editing requires at least one explicit revision.", "conflict")
        source_evidence = plan.get("source_evidence", [])
        evidence_pages = [item.get("slide") for item in source_evidence]
        if sorted(evidence_pages) != list(range(1, plan["slide_count"] + 1)):
            raise PipelineError("source_evidence must cover every original slide exactly once.", "conflict")
        for item in source_evidence:
            require_keys(item, ["slide", "claim", "evidence", "citations", "duration_seconds"], "source_evidence")
        if sum(item["duration_seconds"] for item in source_evidence) != plan["duration_minutes"] * 60:
            raise PipelineError("source_evidence durations do not equal duration_minutes.", "conflict")
        revision_ids = set()
        for revision in revisions:
            require_keys(revision, ["revision_id", "reason", "allowed_slides", "edits"], "revision")
            if not re.fullmatch(r"[A-Za-z0-9._-]+", revision["revision_id"]):
                raise PipelineError("revision_id may contain only ASCII letters, digits, dot, underscore, and hyphen.", "conflict")
            if not str(revision["reason"]).strip():
                raise PipelineError("Every revision requires a non-empty reason.", "conflict")
            if revision["revision_id"] in revision_ids:
                raise PipelineError("revision_id values must be unique.", "conflict")
            revision_ids.add(revision["revision_id"])
            if not revision["edits"]:
                raise PipelineError("A revision must contain at least one edit.", "conflict")
            for edit in revision["edits"]:
                require_keys(edit, ["slide", "action", "reason"], f"revision {revision['revision_id']}")
                if edit["slide"] not in revision["allowed_slides"]:
                    raise PipelineError("An edit targets a slide outside revision.allowed_slides.", "conflict")
                if not 1 <= edit["slide"] <= plan["slide_count"]:
                    raise PipelineError("An edit targets a nonexistent slide number.", "conflict")
                action = edit["action"]
                if action == "set_notes":
                    if "notes" not in edit:
                        raise PipelineError("set_notes requires notes.", "conflict")
                    continue
                require_keys(edit, ["object_id"], f"{action} edit")
                if "/" in edit["object_id"]:
                    raise PipelineError(
                        "Nested group-object editing is disabled because group-coordinate rendered scope cannot be safely mapped.",
                        "conflict",
                    )
                if action in ("set_text", "replace_text", "set_table_cell", "replace_chart"):
                    associated_update = all(key in edit for key in ("claim", "notes", "citations", "evidence"))
                    if not edit.get("preserve_associated", False) and not associated_update:
                        raise PipelineError(
                            f"{action} requires preserve_associated=true or updated claim, notes, citations, and evidence.",
                            "conflict",
                        )
                if action == "set_text" and ("text" not in edit or "text" not in edit.get("expect", {})):
                    raise PipelineError("set_text requires text and expect.text.", "conflict")
                if action == "replace_text" and not all(key in edit for key in ("old", "new", "expected_count")):
                    raise PipelineError("replace_text requires old, new, and expected_count.", "conflict")
                if action == "set_table_cell":
                    require_keys(edit, ["row", "column", "text"], "set_table_cell")
                    if "text" not in edit.get("expect", {}):
                        raise PipelineError("set_table_cell requires expect.text.", "conflict")
                if action == "replace_chart":
                    require_keys(edit, ["categories", "series", "number_format", "units", "figure_label"], "replace_chart")
                    if not str(edit["figure_label"]).strip():
                        raise PipelineError("replace_chart requires a non-empty figure_label.", "conflict")
                    validate_series(edit["categories"], edit["series"], "replace_chart")
                if action not in ("set_text", "replace_text", "set_table_cell", "replace_chart", "set_notes"):
                    raise PipelineError(f"Unsupported edit action: {action}", "conflict")


def find_layout(presentation: Presentation, name: str, partname: str | None = None) -> Any:
    matches = [layout for master in presentation.slide_masters for layout in master.slide_layouts if layout.name == name]
    if partname:
        matches = [layout for layout in matches if str(layout.part.partname) == partname]
    if len(matches) != 1:
        raise PipelineError(f"Template layout must resolve uniquely, found {len(matches)}: {name} {partname or ''}", "conflict")
    return matches[0]


def remove_all_slides(presentation: Presentation) -> None:
    slide_ids = list(presentation.slides._sldIdLst)
    for slide_id in slide_ids:
        presentation.part.drop_rel(slide_id.rId)
        presentation.slides._sldIdLst.remove(slide_id)


def set_plain_paragraph(paragraph: Any, text: str) -> None:
    runs = list(paragraph.runs)
    if runs:
        runs[0].text = text
        for run in runs[1:]:
            run.text = ""
    else:
        paragraph.add_run().text = text


def set_text_preserving_format(text_frame: Any, value: str | list[str]) -> None:
    lines = value if isinstance(value, list) else value.split("\n")
    if not lines:
        lines = [""]
    paragraphs = list(text_frame.paragraphs)
    original_count = len(paragraphs)
    for index, line in enumerate(lines):
        if index < len(paragraphs):
            paragraph = paragraphs[index]
        else:
            paragraph = text_frame.add_paragraph()
            source_properties = paragraphs[-1]._p.pPr
            if source_properties is not None:
                paragraph._p.insert(0, deepcopy(source_properties))
            paragraphs.append(paragraph)
        set_plain_paragraph(paragraph, line)
    for paragraph in list(text_frame.paragraphs)[len(lines):]:
        text_frame._txBody.remove(paragraph._p)
    if original_count == 0:
        raise PipelineError("Text frame has no editable paragraph.")


def set_citations(slide: Any, citations: list[str], citation_object_id: str | None, slide_number: int) -> str:
    text = "\n".join(citations)
    target = None
    if citation_object_id:
        shape, _ = find_object(slide, citation_object_id, slide_number)
        target = shape
    else:
        for shape in slide.shapes:
            if shape.name == "CITATIONS_AUTO":
                target = shape
                break
    if target is None:
        width = max(Inches(1), slide.part.package.presentation_part.presentation.slide_width - Inches(1.0))
        left = Inches(0.5)
        top = slide.part.package.presentation_part.presentation.slide_height - Inches(0.48)
        target = slide.shapes.add_textbox(left, top, width, Inches(0.32))
        target.name = "CITATIONS_AUTO"
    if not getattr(target, "has_text_frame", False):
        raise PipelineError("Citation target is not a text shape.", "conflict")
    set_text_preserving_format(target.text_frame, text)
    for paragraph in target.text_frame.paragraphs:
        for run in paragraph.runs:
            run.font.size = Pt(9)
            run.font.color.rgb = RGBColor(89, 89, 89)
    return target.name


def merge_notes_preserving_history(current: str, proposed: str) -> str:
    marker = r"(?m)^\[修订 [^\]]+\]"
    current_match = re.search(marker, current)
    current_history = current[current_match.start():].rstrip() if current_match else ""
    proposed_core = re.split(marker, proposed, maxsplit=1)[0].rstrip()
    return "\n".join(part for part in (proposed_core, current_history) if part)


def notes_with_revision(base: str, revision_id: str, edit: dict) -> str:
    lines = [base.rstrip(), f"[修订 {revision_id}] {edit['reason']}"]
    if edit.get("object_id"):
        lines.append(f"对象: {edit['object_id']}")
    if edit.get("action") == "replace_chart":
        lines.append(f"图号: {edit['figure_label']} | 单位: {edit['units'] or '无'} | 数字格式: {edit['number_format']}")
    if "evidence" in edit:
        lines.append("证据更新:")
        for item in edit["evidence"]:
            lines.append(f"- {item['source']} | {item['locator']} | {item['statement']}")
    if "citations" in edit:
        lines.append("引用更新:")
        lines.extend(f"- {citation}" for citation in edit["citations"])
    return "\n".join(part for part in lines if part != "").strip()


def find_object(slide: Any, object_id: str, slide_number: int) -> tuple[Any, str]:
    expected_prefix = f"s{slide_number:03d}:"
    if not object_id.startswith(expected_prefix):
        raise PipelineError(f"Object {object_id} does not belong to slide {slide_number}.", "conflict")
    matches = [(shape, oid) for shape, oid in iter_shapes(slide.shapes, expected_prefix[:-1]) if oid == object_id]
    if len(matches) != 1:
        raise PipelineError(f"Object not found: {object_id}", "conflict")
    return matches[0]


def replace_in_runs(text_frame: Any, old: str, new: str, expected_count: int) -> None:
    if not old or expected_count < 1 or any(c in old + new for c in "\r\n\v"):
        raise PipelineError("Use nonempty single-line search and positive count.", "conflict")
    changes = []
    for paragraph in text_frame.paragraphs:
        if old not in paragraph.text:
            continue
        runs = paragraph.runs
        if any(etree.QName(x).localname not in {"pPr","r","endParaRPr"} for x in paragraph._p):
            raise PipelineError("Matching paragraph contains field or break.", "conflict")
        spans = []
        pos = 0
        for run in runs:
            spans.append((pos, pos + len(run.text), run))
            pos += len(run.text)
        for match in re.finditer(re.escape(old), paragraph.text):
            a, b = match.span()
            parts = [(r,max(0,a-i),min(b,j)-i) for i,j,r in spans if i < b and j > a and i < j]
            if not parts or any(r._r.xpath(".//a:hlinkClick|.//a:hlinkMouseOver") for r,_,_ in parts):
                raise PipelineError("Protected hyperlink or unmapped text.", "conflict")
            changes.append(parts)
    if len(changes) != expected_count or text_frame.text.count(old) != expected_count:
        raise PipelineError(f"Expected {expected_count}, found {len(changes)}.", "conflict")
    # Reverse order keeps earlier offsets stable even when replacements grow.
    for parts in reversed(changes):
        for index,(run,left,right) in enumerate(parts):
            run.text = run.text[:left] + (new if index == 0 else "") + run.text[right:]


def apply_edit(presentation: Presentation, revision: dict, edit: dict) -> None:
    slide = presentation.slides[edit["slide"] - 1]
    action = edit["action"]
    current_notes = ""
    if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None:
        current_notes = slide.notes_slide.notes_text_frame.text
    if action == "set_notes":
        new_notes = notes_with_revision(merge_notes_preserving_history(current_notes, edit["notes"]), revision["revision_id"], edit)
    else:
        shape, object_id = find_object(slide, edit["object_id"], edit["slide"])
        if action == "set_text":
            if not getattr(shape, "has_text_frame", False):
                raise PipelineError(f"Object has no text frame: {object_id}", "conflict")
            if shape.text_frame.text != edit["expect"]["text"]:
                raise PipelineError(f"Old-text assertion failed for {object_id}.", "conflict")
            set_text_preserving_format(shape.text_frame, edit["text"])
        elif action == "replace_text":
            if not getattr(shape, "has_text_frame", False):
                raise PipelineError(f"Object has no text frame: {object_id}", "conflict")
            replace_in_runs(shape.text_frame, edit["old"], edit["new"], edit["expected_count"])
        elif action == "set_table_cell":
            if not getattr(shape, "has_table", False):
                raise PipelineError(f"Object is not a table: {object_id}", "conflict")
            cell = shape.table.cell(edit["row"], edit["column"])
            if cell.text != edit["expect"]["text"]:
                raise PipelineError(f"Old-cell assertion failed for {object_id}.", "conflict")
            set_text_preserving_format(cell.text_frame, edit["text"])
        elif action == "replace_chart":
            if not getattr(shape, "has_chart", False):
                raise PipelineError(f"Object is not a chart: {object_id}", "conflict")
            original_chart_type = enum_name(shape.chart.chart_type).split(" ")[0]
            if original_chart_type not in SUPPORTED_CATEGORY_CHARTS:
                raise PipelineError(f"Unsupported source chart type for CategoryChartData: {original_chart_type}", "conflict")
            expected_chart_hash = edit.get("expect", {}).get("chart_xml_sha256")
            if expected_chart_hash and chart_audit(shape.chart)["chart_xml_sha256"] != expected_chart_hash:
                raise PipelineError(f"Old-chart assertion failed for {object_id}.", "conflict")
            chart_data = CategoryChartData(number_format=edit["number_format"])
            chart_data.categories = [str(item) for item in edit["categories"]]
            for series in edit["series"]:
                chart_data.add_series(series["name"], series["values"])
            shape.chart.replace_data(chart_data)
            if enum_name(shape.chart.chart_type).split(" ")[0] != original_chart_type:
                raise PipelineError("Chart replacement changed the chart type.", "failed")
            geometry = {"x": "left", "y": "top", "width": "width", "height": "height"}
            for key, attribute in geometry.items():
                if key in edit:
                    if key in ("width", "height") and edit[key] <= 0:
                        raise PipelineError("Chart width and height must be positive.", "conflict")
                    setattr(shape, attribute, Inches(edit[key]))
            if shape.left < 0 or shape.top < 0 or shape.left + shape.width > presentation.slide_width or shape.top + shape.height > presentation.slide_height:
                raise PipelineError("Chart geometry extends beyond the slide.", "conflict")
            if edit.get("chart_title"):
                shape.chart.has_title = True
                shape.chart.chart_title.text_frame.text = edit["chart_title"]
            elif edit["figure_label"] and not shape.chart.has_title:
                shape.chart.has_title = True
                shape.chart.chart_title.text_frame.text = edit["figure_label"]
            elif edit["figure_label"] and edit["figure_label"] not in shape.chart.chart_title.text_frame.text:
                raise PipelineError("figure_label is absent from existing chart title; provide chart_title explicitly.", "conflict")
            if edit["units"]:
                shape.chart.value_axis.has_title = True
                shape.chart.value_axis.axis_title.text_frame.text = edit["units"]
            elif shape.chart.value_axis.has_title:
                shape.chart.value_axis.has_title = False
            actual_chart = chart_audit(shape.chart)
            if re.sub(r"\s+", "", actual_chart["figure_label"]) != re.sub(r"\s+", "", edit["figure_label"]):
                raise PipelineError("Actual chart title/figure label differs from the declared figure_label.", "conflict")
            if actual_chart["units"] != edit["units"]:
                raise PipelineError("Actual chart axis units differ from the declared units.", "conflict")
        else:
            raise PipelineError(f"Unsupported action: {action}", "conflict")
        base_notes = merge_notes_preserving_history(current_notes, edit["notes"]) if "notes" in edit else current_notes
        new_notes = notes_with_revision(base_notes, revision["revision_id"], edit)
        if "citations" in edit:
            if edit.get("citation_object_id") == edit.get("object_id"):
                raise PipelineError("Citation target and edited content object must differ.", "conflict")
            set_citations(slide, edit["citations"], edit.get("citation_object_id"), edit["slide"])
    notes_frame = slide.notes_slide.notes_text_frame
    if notes_frame is None:
        raise PipelineError("PowerPoint notes placeholder is unavailable.", "failed")
    notes_frame.text = new_notes


def build_generated(plan: dict, output_pptx: Path) -> dict:
    presentation = Presentation(plan["template_pptx"])
    template_audit = inspect_presentation(Path(plan["template_pptx"]))
    remove_all_slides(presentation)
    for spec in plan["slide_specs"]:
        layout = find_layout(presentation, spec["layout"], spec.get("layout_partname"))
        slide = presentation.slides.add_slide(layout)
        if slide.shapes.title is None:
            raise PipelineError(f"Layout has no title placeholder: {spec['layout']}", "conflict")
        slide.shapes.title.text = spec["title"]
        if spec.get("subtitle"):
            subtitles = [p for p in slide.placeholders if p.placeholder_format.type == PP_PLACEHOLDER.SUBTITLE]
            if not subtitles:
                raise PipelineError("Subtitle requested but selected layout has no subtitle placeholder.", "conflict")
            subtitles[0].text = spec["subtitle"]
        body = None
        for placeholder in slide.placeholders:
            if placeholder == slide.shapes.title:
                continue
            if placeholder.placeholder_format.type in (PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT):
                body = placeholder
                break
        if body is None and spec["bullets"]:
            body = slide.shapes.add_textbox(Inches(0.65), Inches(1.4), presentation.slide_width - Inches(1.3), Inches(1.0))
        if body is not None:
            if spec.get("chart"):
                body.left = Inches(0.65)
                body.top = Inches(1.25)
                body.width = presentation.slide_width - Inches(1.3)
                body.height = Inches(0.65)
                set_text_preserving_format(body.text_frame, "；".join(spec["bullets"]))
            else:
                set_text_preserving_format(body.text_frame, spec["bullets"])
                for paragraph in body.text_frame.paragraphs:
                    paragraph.level = 0
        if spec.get("chart"):
            chart_spec = spec["chart"]
            chart_data = CategoryChartData(number_format=chart_spec.get("number_format", "General"))
            chart_data.categories = [str(item) for item in chart_spec["categories"]]
            for series in chart_spec["series"]:
                chart_data.add_series(series["name"], series["values"])
            chart_type = getattr(XL_CHART_TYPE, chart_spec.get("chart_type", "COLUMN_CLUSTERED"), None)
            if chart_type is None:
                raise PipelineError(f"Unsupported chart type: {chart_spec.get('chart_type')}", "conflict")
            chart = slide.shapes.add_chart(
                chart_type, Inches(chart_spec["x"]), Inches(chart_spec["y"]),
                Inches(chart_spec["width"]), Inches(chart_spec["height"]), chart_data,
            ).chart
            chart.has_title = bool(chart_spec.get("title") or chart_spec.get("figure_label"))
            if chart.has_title:
                chart.chart_title.text_frame.text = chart_spec.get("title") or chart_spec["figure_label"]
            chart.has_legend = len(chart_spec["series"]) > 1
            if chart.has_legend:
                chart.legend.position = XL_LEGEND_POSITION.BOTTOM
                chart.legend.include_in_layout = False
            if chart_spec.get("units"):
                chart.value_axis.has_title = True
                chart.value_axis.axis_title.text_frame.text = chart_spec["units"]
            actual_chart = chart_audit(chart)
            if re.sub(r"\s+", "", actual_chart["figure_label"]) != re.sub(r"\s+", "", chart_spec["figure_label"]):
                raise PipelineError("Generated chart title/figure label differs from its declaration.", "conflict")
            if actual_chart["units"] != chart_spec["units"]:
                raise PipelineError("Generated chart axis units differ from their declaration.", "conflict")
        set_citations(slide, spec["citations"], None, len(presentation.slides))
        evidence_lines = [f"- {item['source']} | {item['locator']} | {item['statement']}" for item in spec["evidence"]]
        citation_lines = [f"- {item}" for item in spec["citations"]]
        notes = "\n".join([
            f"受众: {plan['audience']}",
            f"本页时长: {spec['duration_seconds']} 秒",
            f"主张: {spec['claim']}",
            f"备注: {spec.get('notes', '')}",
            "证据:", *evidence_lines,
            "引用:", *citation_lines,
        ])
        slide.notes_slide.notes_text_frame.text = notes
    output_pptx.parent.mkdir(parents=True, exist_ok=True)
    presentation.save(str(output_pptx))
    return template_audit


def chart_values_for_evidence(slide_audit: dict) -> list[dict]:
    values = []
    for item in slide_audit["objects"]:
        if item.get("chart"):
            values.append({"object_id": item["object_id"], **item["chart"]})
    return values


def evidence_from_generate(plan: dict, audit: dict) -> list[dict]:
    records = []
    for spec, slide in zip(plan["slide_specs"], audit["slides"]):
        records.append({
            "slide": slide["slide_number"],
            "slide_id": slide["slide_id"],
            "role": spec.get("role", slide["role_guess"]),
            "layout": slide["layout"],
            "title": slide["title"],
            "claim": spec["claim"],
            "evidence": deepcopy(spec["evidence"]),
            "citations": deepcopy(spec["citations"]),
            "notes": slide["notes"],
            "duration_seconds": spec["duration_seconds"],
            "charts": chart_values_for_evidence(slide),
            "limitations": deepcopy(spec.get("limitations", [])),
        })
    return records


def evidence_from_edit(plan: dict, audit: dict, stop_after: int | None = None) -> list[dict]:
    by_slide = {item["slide"]: deepcopy(item) for item in plan["source_evidence"]}
    revisions = plan["revisions"] if stop_after is None else plan["revisions"][:stop_after]
    for revision in revisions:
        for edit in revision["edits"]:
            record = by_slide[edit["slide"]]
            if "claim" in edit:
                record["claim"] = edit["claim"]
            if "evidence" in edit:
                record["evidence"] = deepcopy(edit["evidence"])
            if "citations" in edit:
                record["citations"] = deepcopy(edit["citations"])
            if "limitations" in edit:
                record["limitations"] = deepcopy(edit["limitations"])
            record.setdefault("changes", []).append({
                "revision_id": revision["revision_id"], "action": edit["action"],
                "object_id": edit.get("object_id"), "reason": edit["reason"],
            })
    records = []
    for slide in audit["slides"]:
        record = by_slide[slide["slide_number"]]
        record.update({
            "slide_id": slide["slide_id"], "role": slide["role_guess"], "layout": slide["layout"],
            "title": slide["title"], "notes": slide["notes"], "charts": chart_values_for_evidence(slide),
        })
        records.append(record)
    return records


def write_evidence(output_dir: Path, records: list[dict]) -> list[str]:
    paths = []
    for record in records:
        number = record["slide"]
        json_path = output_dir / "evidence" / f"slide-{number:03d}.json"
        md_path = output_dir / "evidence" / f"slide-{number:03d}.md"
        write_json(json_path, record)
        evidence_lines = [
            f"- 来源：`{item['source']}`；定位：{item['locator']}；支持内容：{item['statement']}"
            for item in record.get("evidence", [])
        ] or ["- 未提供证据；不得据此推断科学结论。"]
        citation_lines = [f"- {item}" for item in record.get("citations", [])] or ["- 无可见引用。"]
        limitation_lines = [f"- {item}" for item in record.get("limitations", [])] or ["- 未记录额外限制。"]
        chart_lines = []
        for chart in record.get("charts", []):
            chart_lines.append(f"- 对象 `{chart['object_id']}`；图号：{chart.get('figure_label', '')}；图题：{chart.get('title', '')}；单位：{chart.get('units', '') or '无'}；数据：{json.dumps({'categories': chart.get('categories'), 'series': chart.get('series')}, ensure_ascii=False)}")
        markdown = "\n".join([
            f"# 第 {number} 页：{record.get('title', '')}", "",
            f"- 角色：{record.get('role', '')}",
            f"- 真实版式：{record.get('layout', '')}",
            f"- 主张：{record.get('claim', '')}", "",
            "## 证据", *evidence_lines, "",
            "## 引用", *citation_lines, "",
            "## 图表数据", *(chart_lines or ["- 无原生图表。"]), "",
            "## 备注", record.get("notes", ""), "",
            "## 限制", *limitation_lines, "",
        ])
        write_text(md_path, markdown)
        paths.extend([str(json_path), str(md_path)])
    return paths


def one_source_record(path: Path, role: str) -> dict:
    record = {"path": str(path.resolve()), "role": role, "status": "present" if path.is_file() else "missing"}
    if path.is_file():
        record["sha256"] = sha256_file(path)
    return record


def source_records(plan: dict, task_path: Path) -> list[dict]:
    records = [one_source_record(task_path, "task")]
    for key in ("source_pptx", "template_pptx"):
        if plan.get(key):
            records.append(one_source_record(Path(plan[key]), key))
    for item in plan.get("source_materials", []):
        path = Path(item if isinstance(item, str) else item.get("path", ""))
        records.append(one_source_record(path, "source_material" if isinstance(item, str) else item.get("role", "source_material")))
    return records


def prepare_output(output_dir: Path) -> None:
    for name in ("academic_presentation.pptx", "academic_presentation.pdf", "validation.json"):
        target = output_dir / name
        if target.is_file():
            target.unlink()
    for name in ("previews", "evidence", "versions", "audit"):
        target = output_dir / name
        if target.is_dir():
            shutil.rmtree(target)


def flatten_contract(value: Any, prefix: str = "output_contract") -> list[str]:
    if isinstance(value, dict) and value:
        return [leaf for key, item in value.items() for leaf in flatten_contract(item, f"{prefix}.{key}")]
    if isinstance(value, list) and value:
        return [leaf for index, item in enumerate(value) for leaf in flatten_contract(item, f"{prefix}[{index}]")]
    return [prefix]


def result_field_exists(result: dict, dotted: str) -> bool:
    current: Any = result
    for part in dotted.split("."):
        if not isinstance(current, dict) or part not in current:
            return False
        current = current[part]
    return True


def check_output_contract(plan: dict, contract: Any, output_dir: Path, result: dict) -> list[dict]:
    mapping = plan.get("contract_mapping", {})
    checks = []
    for field in flatten_contract(contract):
        entry = mapping.get(field)
        check = {"field": field, "mapping": deepcopy(entry), "satisfied": False}
        if not entry:
            check["reason"] = "No explicit delivery/result mapping was provided."
            checks.append(check)
            continue
        deliverable = entry.get("deliverable")
        result_field = entry.get("result_field")
        reasons = []
        if deliverable:
            candidate = (output_dir / deliverable).resolve()
            if not candidate.is_relative_to(output_dir):
                reasons.append("Deliverable escapes the output directory.")
            elif not candidate.is_file():
                reasons.append("Mapped deliverable is missing.")
        if result_field and not result_field_exists(result, result_field):
            reasons.append("Mapped result field is missing.")
        if not deliverable and not result_field:
            reasons.append("Mapping has neither deliverable nor result_field.")
        check["reason"] = "; ".join(reasons)
        check["satisfied"] = not reasons
        checks.append(check)
    return checks


def output_file_records(output_dir: Path) -> list[dict]:
    records = []
    for path in sorted(output_dir.rglob("*")):
        if not path.is_file() or path.name == "result.json" or path.suffix == ".tmp":
            continue
        records.append({
            "path": str(path.resolve()), "relative_path": str(path.relative_to(output_dir)),
            "bytes": path.stat().st_size, "sha256": sha256_file(path),
        })
    return records


def allowed_pixel_boxes(
    before_audit: dict, after_audit: dict, permissions: dict, slide_number: int,
    image_width: int, image_height: int,
) -> list[tuple[int, int, int, int]]:
    if slide_number not in permissions.get("slides", set()):
        return []
    before_slide = before_audit["slides"][slide_number - 1]
    after_slide = after_audit["slides"][slide_number - 1]
    before_objects = {item["object_id"]: item for item in before_slide["objects"]}
    after_objects = {item["object_id"]: item for item in after_slide["objects"]}
    object_ids = set(permissions.get("objects", set()))
    if f"s{slide_number:03d}:CITATIONS_AUTO" in permissions.get("objects", set()):
        object_ids.update(
            object_id for object_id, item in after_objects.items()
            if item.get("name") == "CITATIONS_AUTO"
        )
    boxes = []
    for object_id in object_ids:
        root_id = object_id.split("/")[0]
        for objects in (before_objects, after_objects):
            item = objects.get(root_id)
            if item is None:
                continue
            left, top, width, height = item["bbox_emu"]
            boxes.append((
                math.floor(left / after_audit["slide_width_emu"] * image_width),
                math.floor(top / after_audit["slide_height_emu"] * image_height),
                math.ceil((left + width) / after_audit["slide_width_emu"] * image_width) - 1,
                math.ceil((top + height) / after_audit["slide_height_emu"] * image_height) - 1,
            ))
    return boxes


def render_sequence(
    version_paths: list[tuple[str, Path]], output_dir: Path, work_dir: Path,
    requested_backend: str, expected_slide_count: int,
    permissions_by_version: dict[str, dict], audits_by_version: dict[str, dict],
) -> dict:
    result = {"requested": requested_backend, "backend": None, "versions": [], "violations": [], "completed_final": False}
    try:
        backend = select_backend(requested_backend)
    except RenderError as error:
        result["error"] = str(error)
        return result
    if backend is None:
        result["error"] = "No real presentation renderer is available."
        return result
    result["backend"] = backend
    previous_previews = None
    previous_version = None
    for version, pptx_path in version_paths:
        render_work = work_dir / "render" / version
        try:
            metadata = render_pdf(pptx_path, render_work / f"{version}.pdf", backend, render_work)
            previews = render_work / "previews"
            png_records = pdf_to_pngs(render_work / f"{version}.pdf", previews)
            if metadata["page_count"] != expected_slide_count or len(png_records) != expected_slide_count:
                raise RenderError(
                    f"Rendered coverage mismatch in {version}: PPTX={expected_slide_count}, "
                    f"PDF={metadata['page_count']}, PNG={len(png_records)}."
                )
            entry = {"version": version, "metadata": metadata, "pngs": png_records, "comparison_to_previous": []}
            if previous_previews is not None and previous_version is not None:
                permissions = permissions_by_version.get(version, {"slides": set(), "objects": set()})
                sample = png_records[0]
                boxes_by_slide = {
                    slide_number: allowed_pixel_boxes(
                        audits_by_version[previous_version], audits_by_version[version], permissions,
                        slide_number, sample["width"], sample["height"],
                    )
                    for slide_number in range(1, expected_slide_count + 1)
                }
                comparisons = compare_preview_sets(previous_previews, previews, boxes_by_slide)
                entry["comparison_to_previous"] = comparisons
                for comparison in comparisons:
                    if comparison.get("size_mismatch") or comparison["unauthorized_changed_pixels"] > 0:
                        result["violations"].append({"version": version, **comparison})
                if result["violations"]:
                    result["versions"].append(entry)
                    result["error"] = f"Out-of-scope rendered changes detected in {version}."
                    return result
            result["versions"].append(entry)
            previous_previews = previews
            previous_version = version
            if (version, pptx_path) == version_paths[-1]:
                shutil.copy2(render_work / f"{version}.pdf", output_dir / "academic_presentation.pdf")
                final_previews = output_dir / "previews"
                if final_previews.exists():
                    shutil.rmtree(final_previews)
                shutil.copytree(previews, final_previews)
                result["completed_final"] = True
                result["layout_metrics"] = load_layout_metrics(metadata)
        except (RenderError, OSError) as error:
            if requested_backend == "auto" and backend == "powerpoint" and not result["versions"] and shutil.which("soffice"):
                fallback = render_sequence(
                    version_paths, output_dir, work_dir, "libreoffice", expected_slide_count,
                    permissions_by_version, audits_by_version,
                )
                fallback["fallback_from"] = "powerpoint"
                fallback["fallback_reason"] = str(error)
                return fallback
            result["error"] = str(error)
            return result
    return result


def native_and_layout_warnings(audit: dict, render_report: dict) -> dict:
    warnings = []
    slide_area = audit["slide_width_emu"] * audit["slide_height_emu"]
    for slide in audit["slides"]:
        for item in slide["objects"]:
            if item["image_sha256"] and item["bbox_emu"][2] * item["bbox_emu"][3] >= slide_area * 0.9:
                warnings.append({"slide": slide["slide_number"], "object_id": item["object_id"], "kind": "large_raster_object_review_editability"})
    overflow = []
    overlaps = []
    metrics = render_report.get("layout_metrics") or []
    if isinstance(metrics, dict):
        metrics = [metrics]

    def actual_text_rect(item: dict) -> tuple[float, float, float, float]:
        return (
            float(item["shape_left_points"]), float(item["shape_top_points"]),
            float(item["bound_width_points"]), float(item["bound_height_points"]),
        )

    def shape_rect(item: dict) -> tuple[float, float, float, float]:
        return (
            float(item["shape_left_points"]), float(item["shape_top_points"]),
            float(item["shape_width_points"]), float(item["shape_height_points"]),
        )

    for slide in metrics:
        objects = slide.get("objects", [])
        for item in objects:
            if item.get("possible_overflow"):
                overflow.append({"slide": slide.get("slide"), "shape_id": item.get("shape_id"), "name": item.get("name")})
        text_objects = [item for item in objects if item.get("has_text") and all(key in item for key in ("bound_width_points", "bound_height_points"))]
        for text_item in text_objects:
            left, top, width, height = actual_text_rect(text_item)
            for other in objects:
                if other["shape_id"] == text_item["shape_id"]:
                    continue
                other_is_text = other in text_objects
                if not other_is_text and other.get("shape_type") not in (3, 11, 13, 19):
                    continue
                other_left, other_top, other_width, other_height = actual_text_rect(other) if other_is_text else shape_rect(other)
                overlap_width = min(left + width, other_left + other_width) - max(left, other_left)
                overlap_height = min(top + height, other_top + other_height) - max(top, other_top)
                if overlap_width > 1.0 and overlap_height > 1.0:
                    overlaps.append({
                        "slide": slide.get("slide"), "text_shape_id": text_item["shape_id"], "text_name": text_item["name"],
                        "other_shape_id": other["shape_id"], "other_name": other["name"], "other_shape_type": other.get("shape_type"),
                        "overlap_width_points": overlap_width, "overlap_height_points": overlap_height,
                    })
    return {
        "large_raster_warnings": warnings,
        "possible_text_overflow": overflow,
        "possible_text_overlap": overlaps,
        "font_note": "PowerPoint metrics record declared fonts; actual font substitution still requires visual review.",
        "editable_counts": {
            "text_objects": sum(bool(item["text"]) for slide in audit["slides"] for item in slide["objects"]),
            "charts": sum(bool(item.get("chart")) for slide in audit["slides"] for item in slide["objects"]),
            "tables": sum(bool(item.get("table")) for slide in audit["slides"] for item in slide["objects"]),
        },
    }


def combined_permissions(revisions: list[dict]) -> tuple[set[int], set[str]]:
    slides = set()
    objects = set()
    for revision in revisions:
        revision_slides, revision_objects = revision_permissions(revision)
        slides.update(revision_slides)
        objects.update(revision_objects)
    return slides, objects


def initial_result(case: dict, plan: dict, task_path: Path) -> dict:
    result = deepcopy(plan.get("result_fields", {}))
    result.update({
        "case_id": deepcopy(case.get("case_id")),
        "output_contract": deepcopy(case.get("output_contract")),
        "status": "in_progress",
        "sources": source_records(plan, task_path),
        "files": [], "uncertainties": [], "limitations": [], "changes": [], "versions": [],
        "human_confirmation": ["逐页观察 PNG，并核对科学主张、字体替换、溢出和引用可读性。"],
        "updated_at": utc_now(),
    })
    return result


def command_run(args: argparse.Namespace) -> int:
    case_path = Path(args.case)
    task_path = Path(args.task)
    plan_path = Path(args.plan)
    work_dir = Path(args.work).resolve()
    output_dir = Path(args.output).resolve()
    work_dir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)
    prepare_output(output_dir)
    case = {}
    plan = {}
    result = {
        "case_id": deepcopy(case.get("case_id")),
        "output_contract": deepcopy(case.get("output_contract")),
        "status": "in_progress", "files": [], "sources": source_records(plan, task_path),
        "limitations": [], "changes": [], "versions": [], "contract_checks": [],
    }
    write_json(output_dir / "result.json", result)
    try:
        case = read_json(case_path) if case_path.is_file() else {}
        plan = read_json(plan_path) if plan_path.is_file() else {}
        result["case_id"] = deepcopy(case.get("case_id"))
        result["output_contract"] = deepcopy(case.get("output_contract"))
        result["sources"] = source_records(plan, task_path)
        write_json(output_dir / "result.json", result)
        if not case_path.is_file() or "case_id" not in case or "output_contract" not in case:
            raise PipelineError("case.json must exist and contain case_id and output_contract.", "missing_input")
        if not plan_path.is_file():
            raise PipelineError(f"Plan not found: {plan_path}", "missing_input")
        validate_plan(plan, task_path)
        result = initial_result(case, plan, task_path)
        write_json(output_dir / "result.json", result)
        intake = {
            "case": str(case_path.resolve()), "task": str(task_path.resolve()), "plan": str(plan_path.resolve()),
            "mode": plan["mode"], "audience": plan["audience"], "duration_minutes": plan["duration_minutes"],
            "required_slide_count": plan["slide_count"], "render_requested": args.render,
            "allowed_revisions": [
                {
                    "revision_id": item["revision_id"], "reason": item["reason"], "allowed_slides": item["allowed_slides"],
                    "edits": [{"action": edit["action"], "slide": edit["slide"], "object_id": edit.get("object_id"), "citation_object_id": edit.get("citation_object_id")} for edit in item["edits"]],
                }
                for item in plan.get("revisions", [])
            ],
            "protected": "All slides and objects not explicitly listed are protected." if plan["mode"] == "edit" else "Template masters/layouts are retained; source claims require evidence.",
            "source_materials": source_records(plan, task_path),
            "contract_mapping": deepcopy(plan.get("contract_mapping", {})),
        }
        intake_path = work_dir / "intake-checklist.json"
        if intake_path.is_file():
            intake = {"execution": intake, "agent_checklist": read_json(intake_path)}
        write_json(intake_path, intake)
        stop_after = args.stop_after
        if stop_after is not None and (stop_after < 1 or stop_after > len(plan.get("revisions", []))):
            raise PipelineError("--stop-after is outside the revision range.", "conflict")
        active_revisions = plan.get("revisions", []) if stop_after is None else plan["revisions"][:stop_after]
        version_manifest = {
            "created_at": utc_now(), "mode": plan["mode"], "versions": [], "rollbacks": [],
            "contract_mapping": deepcopy(plan.get("contract_mapping", {})),
            "rollback_methods": [
                "python scripts/pptx_pipeline.py rollback --output /app/output --version v001",
                "python scripts/pptx_pipeline.py run [original arguments] --stop-after 1",
            ],
        }
        version_paths = []
        audits_by_version = {}
        permissions_by_version = {}
        if plan["mode"] == "edit":
            source_path = Path(plan["source_pptx"])
            original_version = output_dir / "versions" / "v000_original.pptx"
            original_version.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(source_path, original_version)
            shutil.copy2(source_path, output_dir / "academic_presentation.pptx")
            original_audit = inspect_presentation(original_version)
            if original_audit["slide_count"] != plan["slide_count"]:
                raise PipelineError("plan.slide_count does not match source PPTX.", "conflict")
            write_json(output_dir / "audit" / "original.json", original_audit)
            version_manifest["versions"].append({
                "version": "v000", "revision_id": "original", "reason": "Unmodified source copy",
                "path": str(original_version), "sha256": sha256_file(original_version),
                "audit": str(output_dir / "audit" / "original.json"), "evidence": evidence_from_edit(plan, original_audit, 0),
            })
            version_paths.append(("v000", original_version))
            audits_by_version["v000"] = original_audit
            permissions_by_version["v000"] = {"slides": set(), "objects": set()}
            write_json(output_dir / "versions" / "versions.json", version_manifest)
            result["versions"] = [{key: value for key, value in item.items() if key != "evidence"} for item in version_manifest["versions"]]
            result["current_version"] = "v000"
            write_json(output_dir / "result.json", result)
            previous_pptx = original_version
            previous_audit = original_audit
            revisions_to_apply = active_revisions
            for index, revision in enumerate(revisions_to_apply, start=1):
                version = f"v{index:03d}"
                candidate = work_dir / "candidates" / f"{version}_{revision['revision_id']}.pptx"
                presentation = Presentation(str(previous_pptx))
                for edit in revision["edits"]:
                    apply_edit(presentation, revision, edit)
                candidate.parent.mkdir(parents=True, exist_ok=True)
                presentation.save(str(candidate))
                candidate_audit = inspect_presentation(candidate)
                allowed_slides, allowed_objects = revision_permissions(revision)
                difference = diff_audits(previous_audit, candidate_audit, allowed_slides, allowed_objects)
                difference_path = output_dir / "audit" / f"diff-{version}.json"
                write_json(difference_path, difference)
                if not difference["passed"]:
                    raise PipelineError(f"Unauthorized object-level change detected in {version}; see {difference_path}.")
                version_path = output_dir / "versions" / f"{version}_{revision['revision_id']}.pptx"
                shutil.copy2(candidate, version_path)
                shutil.copy2(candidate, output_dir / "academic_presentation.pptx")
                audit_path = output_dir / "audit" / f"{version}.json"
                write_json(audit_path, candidate_audit)
                evidence = evidence_from_edit(plan, candidate_audit, index)
                version_manifest["versions"].append({
                    "version": version, "revision_id": revision["revision_id"], "reason": revision["reason"],
                    "path": str(version_path), "sha256": sha256_file(version_path), "audit": str(audit_path),
                    "diff_from_previous": str(difference_path), "evidence": evidence,
                    "rollback": f"python scripts/pptx_pipeline.py rollback --output {output_dir} --version {version}",
                })
                result["changes"].append({
                    "version": version, "revision_id": revision["revision_id"], "reason": revision["reason"],
                    "allowed_slides": sorted(allowed_slides), "changed_slides": difference["changed_slides"],
                    "object_change_count": sum(item["kind"] == "object" for item in difference["changes"]),
                })
                audits_by_version[version] = candidate_audit
                permissions_by_version[version] = {"slides": set(allowed_slides), "objects": set(allowed_objects)}
                write_json(output_dir / "versions" / "versions.json", version_manifest)
                result["versions"] = [{key: value for key, value in item.items() if key != "evidence"} for item in version_manifest["versions"]]
                result["current_version"] = version
                write_json(output_dir / "result.json", result)
                previous_pptx = version_path
                previous_audit = candidate_audit
                version_paths.append((version, version_path))
            final_audit = inspect_presentation(output_dir / "academic_presentation.pptx")
            all_allowed_slides, all_allowed_objects = combined_permissions(revisions_to_apply)
            final_diff = diff_audits(original_audit, final_audit, all_allowed_slides, all_allowed_objects)
            write_json(output_dir / "audit" / "diff-final.json", final_diff)
            if not final_diff["passed"]:
                raise PipelineError("Final cumulative object-level scope check failed.")
            evidence_records = evidence_from_edit(plan, final_audit, stop_after)
        else:
            generated_version = output_dir / "versions" / "v001_generated.pptx"
            template_audit = build_generated(plan, generated_version)
            write_json(output_dir / "audit" / "template.json", template_audit)
            shutil.copy2(generated_version, output_dir / "academic_presentation.pptx")
            final_audit = inspect_presentation(output_dir / "academic_presentation.pptx")
            if final_audit["slide_count"] != plan["slide_count"]:
                raise PipelineError("Generated slide count differs from contract.")
            evidence_records = evidence_from_generate(plan, final_audit)
            write_json(output_dir / "audit" / "final.json", final_audit)
            version_manifest["versions"].append({
                "version": "v001", "revision_id": "generated", "reason": "Evidence-constrained generation from real template",
                "path": str(generated_version), "sha256": sha256_file(generated_version),
                "audit": str(output_dir / "audit" / "final.json"), "evidence": evidence_records,
                "rollback": "Regenerate from the retained plan; v001 is the initial generated version.",
            })
            result["changes"].append({"version": "v001", "revision_id": "generated", "reason": "Generated all slides from evidence and template."})
            version_paths.append(("v001", generated_version))
            audits_by_version["v001"] = final_audit
            permissions_by_version["v001"] = {"slides": set(range(1, plan["slide_count"] + 1)), "objects": set()}
            result["current_version"] = "v001"
            final_diff = {"passed": True, "changes": [], "violations": [], "changed_slides": list(range(1, plan["slide_count"] + 1))}
        if plan["mode"] == "edit":
            write_json(output_dir / "audit" / "final.json", final_audit)
        write_evidence(output_dir, evidence_records)
        write_json(output_dir / "versions" / "versions.json", version_manifest)
        write_json(output_dir / "result.json", result)
        render_report = render_sequence(
            version_paths, output_dir, work_dir, args.render, plan["slide_count"],
            permissions_by_version, audits_by_version,
        )
        if render_report["violations"]:
            write_json(output_dir / "validation.json", {"render": render_report})
            raise PipelineError("Unauthorized rendered change detected.")
        layout_report = native_and_layout_warnings(final_audit, render_report)
        validation = {
            "status": "passed" if render_report["completed_final"] else "structural_only",
            "slide_count": {"expected": plan["slide_count"], "actual": final_audit["slide_count"], "passed": final_audit["slide_count"] == plan["slide_count"]},
            "real_layouts": sorted(set(slide["layout"] for slide in final_audit["slides"])),
            "object_scope_passed": final_diff["passed"],
            "final_diff": str(output_dir / "audit" / "diff-final.json") if plan["mode"] == "edit" else None,
            "render": render_report,
            "layout": layout_report,
            "scientific_content": "Not inferred from file/render checks; compare evidence and source materials.",
        }
        write_json(output_dir / "validation.json", validation)
        result["validation"] = str((output_dir / "validation.json").resolve())
        result["versions"] = [{key: value for key, value in item.items() if key != "evidence"} for item in version_manifest["versions"]]
        result["contract_checks"] = check_output_contract(plan, case["output_contract"], output_dir, result)
        validation["contract_checks"] = result["contract_checks"]
        if not all(item["satisfied"] for item in result["contract_checks"]):
            validation["status"] = "contract_unsatisfied"
        write_json(output_dir / "validation.json", validation)
        version_manifest["rendered_versions"] = [item["version"] for item in render_report["versions"]]
        write_json(output_dir / "versions" / "versions.json", version_manifest)
        if not render_report["completed_final"]:
            result["status"] = "partial"
            result["limitations"].append(render_report.get("error", "Final real rendering was not completed."))
            result["uncertainties"].append("PDF/PNG preview, rendered scope, font substitution, and visual overflow remain unverified.")
        elif not all(item["satisfied"] for item in result["contract_checks"]):
            result["status"] = "partial"
            result["limitations"].append("One or more output_contract fields lack a satisfied explicit mapping.")
        else:
            result["status"] = "completed"
        if layout_report["possible_text_overflow"]:
            result["limitations"].append("PowerPoint reported possible text overflow; inspect listed objects before delivery.")
        if layout_report["possible_text_overlap"]:
            result["limitations"].append("PowerPoint text bounds intersect another text or visual object; inspect listed collisions before delivery.")
        if layout_report["large_raster_warnings"]:
            result["limitations"].append("Large raster objects require editability review; this is inherited unless explicitly generated.")
        result["files"] = output_file_records(output_dir)
        result["updated_at"] = utc_now()
        write_json(output_dir / "result.json", result)
        print(json.dumps({"status": result["status"], "output": str(output_dir), "versions": len(result["versions"])}, ensure_ascii=False))
        return 0
    except PipelineError as error:
        result["status"] = error.status
        result.setdefault("limitations", []).append(str(error))
        result["files"] = output_file_records(output_dir)
        result["updated_at"] = utc_now()
        write_json(output_dir / "result.json", result)
        print(json.dumps({"status": error.status, "error": str(error)}, ensure_ascii=False), file=sys.stderr)
        return 2
    except Exception as error:
        result["status"] = "failed"
        result.setdefault("limitations", []).append(f"{type(error).__name__}: {error}")
        result["files"] = output_file_records(output_dir)
        result["updated_at"] = utc_now()
        write_json(output_dir / "result.json", result)
        print(json.dumps({"status": "failed", "error": f"{type(error).__name__}: {error}"}, ensure_ascii=False), file=sys.stderr)
        return 3


def rollback_impl(args: argparse.Namespace) -> int:
    output_dir = Path(args.output).resolve()
    manifest_path = output_dir / "versions" / "versions.json"
    result_path = output_dir / "result.json"
    if not manifest_path.is_file() or not result_path.is_file():
        raise PipelineError("Rollback requires versions/versions.json and result.json.", "missing_input")
    manifest = read_json(manifest_path)
    matches = [item for item in manifest["versions"] if item["version"] == args.version]
    if len(matches) != 1:
        raise PipelineError(f"Version not found or ambiguous: {args.version}", "missing_input")
    version = matches[0]
    source = Path(version["path"])
    if not source.is_file() or sha256_file(source) != version["sha256"]:
        raise PipelineError("Version file is missing or its hash differs from the manifest.", "failed")
    selected_index = manifest["versions"].index(version)
    selected_versions = manifest["versions"][:selected_index + 1]
    permissions_by_version = {}
    audits_by_version = {}
    cumulative_slides, cumulative_objects = set(), set()
    for item in selected_versions:
        difference_path = item.get("diff_from_previous")
        permissions_by_version[item["version"]] = {"slides": set(), "objects": set()}
        audits_by_version[item["version"]] = read_json(Path(item["audit"]))
        if audits_by_version[item["version"]].get("sha256") != item["sha256"]:
            raise PipelineError(f"Stored audit/version hash mismatch: {item['version']}", "failed")
        if difference_path:
            previous_difference = read_json(Path(difference_path))
            allowed = set(previous_difference["allowed_slides"])
            allowed_objects = set(previous_difference["allowed_objects"])
            permissions_by_version[item["version"]] = {"slides": allowed, "objects": allowed_objects}
            cumulative_slides.update(allowed)
            cumulative_objects.update(allowed_objects)
    restored_audit = inspect_presentation(source)
    if manifest["mode"] == "edit":
        original_audit = read_json(output_dir / "audit" / "original.json")
        final_diff = diff_audits(original_audit, restored_audit, cumulative_slides, cumulative_objects)
    else:
        final_diff = {"passed": True, "violations": [], "changed_slides": list(range(1, restored_audit["slide_count"] + 1))}
    result = read_json(result_path)
    result["status"] = "in_progress"
    result["rollback_in_progress"] = args.version
    result["updated_at"] = utc_now()
    write_json(result_path, result)
    old_pdf = output_dir / "academic_presentation.pdf"
    old_previews = output_dir / "previews"
    if old_pdf.exists():
        old_pdf.unlink()
    if old_previews.exists():
        shutil.rmtree(old_previews)
    final = output_dir / "academic_presentation.pptx"
    rollback_work = output_dir.parent / "work"
    rollback_work.mkdir(parents=True, exist_ok=True)
    incoming = rollback_work / "rollback-incoming.pptx"
    shutil.copy2(source, incoming)
    if sha256_file(incoming) != version["sha256"]:
        raise PipelineError("Rollback incoming-file hash verification failed.", "failed")
    incoming.replace(final)
    result["current_version"] = args.version
    result["status"] = "partial"
    result.pop("rollback_in_progress", None)
    write_json(result_path, result)
    write_json(output_dir / "audit" / "final.json", restored_audit)
    write_json(output_dir / "audit" / "diff-final.json", final_diff)
    write_evidence(output_dir, version["evidence"])
    event = {"timestamp": utc_now(), "version": args.version, "sha256": version["sha256"], "method": "preflight checks followed by atomic verified-version replacement"}
    manifest.setdefault("rollbacks", []).append(event)
    write_json(manifest_path, manifest)
    result.setdefault("changes", []).append({"rollback": args.version, "reason": "User-requested version restoration", "sha256_verified": True})
    result["limitations"] = [item for item in result.get("limitations", []) if not str(item).startswith("Rolled back")]
    result["limitations"].append(f"Rolled back to {args.version}; evidence and audit restored from the same verified version.")
    render_report = render_sequence(
        [(item["version"], Path(item["path"])) for item in selected_versions], output_dir,
        output_dir.parent / "work" / "rollback-render", args.render, restored_audit["slide_count"],
        permissions_by_version, audits_by_version,
    )
    layout_report = native_and_layout_warnings(restored_audit, render_report)
    validation = {
        "status": "passed" if render_report["completed_final"] and final_diff["passed"] else "partial_or_failed",
        "current_version": args.version, "version_hash_verified": True,
        "slide_count": {"expected": restored_audit["slide_count"], "actual": restored_audit["slide_count"], "passed": True},
        "real_layouts": sorted(set(slide["layout"] for slide in restored_audit["slides"])),
        "object_scope_passed": final_diff["passed"], "final_diff": str(output_dir / "audit" / "diff-final.json"),
        "render": render_report, "layout": layout_report,
        "scientific_content": "Restored evidence belongs to the hash-verified version; source correctness still requires evidence review.",
    }
    write_json(output_dir / "validation.json", validation)
    result["validation"] = str((output_dir / "validation.json").resolve())
    result["contract_checks"] = check_output_contract(
        {"contract_mapping": manifest.get("contract_mapping", {})}, result["output_contract"], output_dir, result
    )
    validation["contract_checks"] = result["contract_checks"]
    write_json(output_dir / "validation.json", validation)
    if render_report["completed_final"] and final_diff["passed"] and not render_report["violations"] and all(item["satisfied"] for item in result["contract_checks"]):
        result["status"] = "completed"
    elif render_report["violations"] or not final_diff["passed"]:
        result["status"] = "failed"
        result["limitations"].append("Rollback validation detected an out-of-scope difference.")
    elif render_report["completed_final"]:
        result["status"] = "partial"
        result["limitations"].append("Rollback completed, but one or more output_contract mappings are unsatisfied.")
    else:
        result["limitations"].append(render_report.get("error", "Rollback preview was not rendered."))
    result["rollback_render"] = {"backend": render_report["backend"], "completed_final": render_report["completed_final"]}
    result["files"] = output_file_records(output_dir)
    result["updated_at"] = utc_now()
    write_json(result_path, result)
    print(json.dumps({"status": result["status"], "rolled_back_to": args.version, "sha256": version["sha256"]}, ensure_ascii=False))
    return 2 if result["status"] == "failed" else 0


def command_rollback(args: argparse.Namespace) -> int:
    output_dir = Path(args.output).resolve()
    result_path = output_dir / "result.json"
    try:
        return rollback_impl(args)
    except Exception as error:
        if result_path.is_file():
            try:
                result = read_json(result_path)
                result["status"] = "failed"
                result.pop("rollback_in_progress", None)
                result.setdefault("limitations", []).append(f"Rollback aborted: {type(error).__name__}: {error}")
                result["files"] = output_file_records(output_dir)
                result["updated_at"] = utc_now()
                write_json(result_path, result)
            except Exception as write_error:
                print(json.dumps({"status": "failed", "error": str(error), "result_update_error": str(write_error)}, ensure_ascii=False), file=sys.stderr)
                return 2
        print(json.dumps({"status": "failed", "error": f"{type(error).__name__}: {error}"}, ensure_ascii=False), file=sys.stderr)
        return 2


def parser() -> argparse.ArgumentParser:
    root = argparse.ArgumentParser(description=__doc__)
    subparsers = root.add_subparsers(dest="command", required=True)
    inspect_parser = subparsers.add_parser("inspect", help="Inventory slides, objects, charts, notes, and citations.")
    inspect_parser.add_argument("--input", required=True)
    inspect_parser.add_argument("--output", required=True)
    inspect_parser.set_defaults(function=command_inspect)
    run_parser = subparsers.add_parser("run", help="Generate or edit according to an explicit plan.")
    for name in ("case", "task", "plan", "work", "output"):
        run_parser.add_argument(f"--{name}", required=True)
    run_parser.add_argument("--render", choices=("auto", "powerpoint", "libreoffice", "none"), default="auto")
    run_parser.add_argument("--stop-after", type=int)
    run_parser.set_defaults(function=command_run)
    rollback_parser = subparsers.add_parser("rollback", help="Restore a hash-verified immutable version.")
    rollback_parser.add_argument("--output", required=True)
    rollback_parser.add_argument("--version", required=True)
    rollback_parser.add_argument("--render", choices=("auto", "powerpoint", "libreoffice", "none"), default="auto")
    rollback_parser.set_defaults(function=command_rollback)
    return root


def main() -> int:
    args = parser().parse_args()
    return args.function(args)


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except PipelineError as error:
        print(json.dumps({"status": error.status, "error": str(error)}, ensure_ascii=False), file=sys.stderr)
        raise SystemExit(2)
