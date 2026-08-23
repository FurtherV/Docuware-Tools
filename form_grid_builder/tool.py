"""Build an Excel-sized grid of synchronized web controls and PDF zones."""

from __future__ import annotations

import argparse
import base64
import copy
import html
import math
import os
import re
import struct
import sys
import tempfile
import zipfile
from dataclasses import dataclass
from pathlib import Path, PurePosixPath
from typing import Sequence

import fitz
from lxml import etree
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import range_to_tuple

from dwf_common import DwfArchive, DwfError, parse_xml, read_dwf, write_dwf


ROW_TOKEN = "ROWID"
WEB_START_ID = "ROWSTART"
WEB_STOP_ID = "ROWSTOP"
PDF_MARKERS = ("TABLELEFT", "TABLETOP", "TABLERIGHT", "TABLEBOTTOM")

FormGridError = DwfError


@dataclass(frozen=True)
class ExcelGrid:
    worksheet: str
    coordinate: str
    rows: int
    columns: int
    column_widths: tuple[int, ...]


@dataclass(frozen=True)
class ConversionResult:
    output_path: Path
    zones_created: int
    controls_created: int
    first_zone_id: int
    last_zone_id: int
    preview_page: int
    preview_width: int
    png_path: Path
    preview_path: Path


@dataclass(frozen=True)
class PreviewResult:
    png_path: Path
    output_path: Path
    zones: int
    page: int
    width: int


@dataclass(frozen=True)
class _BuildResult:
    xml_data: bytes
    zones_created: int
    controls_created: int
    first_zone_id: int
    last_zone_id: int
    generated_rows: dict[int, int]
    page_index: int
    preview_width: int
    pdf_file_name: str | None
    table_bounds: tuple[int, int, int, int]


def _children(element: etree._Element, name: str) -> list[etree._Element]:
    return element.xpath(f"./*[local-name()='{name}']")


def _required_child(element: etree._Element, name: str) -> etree._Element:
    matches = _children(element, name)
    if len(matches) != 1:
        raise FormGridError(
            f"{etree.QName(element).localname} must contain exactly one {name}; found {len(matches)}."
        )
    return matches[0]


def _text(element: etree._Element, name: str) -> str:
    return (_required_child(element, name).text or "").strip()


def _integer(element: etree._Element, name: str) -> int:
    value = _text(element, name)
    try:
        return int(value)
    except ValueError as exc:
        raise FormGridError(f"{name} must be an integer; found {value!r}.") from exc


def _set_text(element: etree._Element, name: str, value: str | int) -> None:
    _required_child(element, name).text = str(value)


def _position(control: etree._Element) -> tuple[int, int, int, int]:
    position = _required_child(control, "Position")
    return tuple(_integer(position, name) for name in ("x", "y", "width", "height"))


def _set_control_y(control: etree._Element, value: int) -> None:
    _set_text(_required_child(control, "Position"), "y", value)


def _zone_geometry(zone: etree._Element) -> tuple[int, int, int, int]:
    return tuple(_integer(zone, name) for name in ("X", "Y", "W", "H"))


def _marker_value(zone: etree._Element) -> str | None:
    values = _children(zone, "SampleText")
    return (values[0].text or "").strip() if len(values) == 1 else None


def _replace_token(element: etree._Element, row: int) -> None:
    replacement = str(row)
    for node in element.iter():
        if node.text and ROW_TOKEN in node.text:
            node.text = node.text.replace(ROW_TOKEN, replacement)
        for name, value in tuple(node.attrib.items()):
            if ROW_TOKEN in value:
                node.attrib[name] = value.replace(ROW_TOKEN, replacement)


def _single(elements: list[etree._Element], description: str) -> etree._Element:
    if len(elements) != 1:
        raise FormGridError(f"Expected exactly one {description}; found {len(elements)}.")
    return elements[0]


def _direct_text(element: etree._Element, name: str) -> str | None:
    matches = _children(element, name)
    if len(matches) != 1:
        return None
    return (matches[0].text or "").strip() or None


def _find_form_xml(archive: DwfArchive) -> tuple[int, etree._ElementTree]:
    candidates: list[tuple[int, etree._ElementTree]] = []
    parsed = 0
    for index, (info, data) in enumerate(archive.entries):
        if info.is_dir() or not info.filename.lower().endswith(".xml"):
            continue
        tree = parse_xml(data, info.filename)
        parsed += 1
        control_ids = {
            _text(control, "ID")
            for control in tree.xpath("//*[local-name()='WebFormControl']")
            if len(_children(control, "ID")) == 1
        }
        markers = {
            value
            for zone in tree.xpath("//*[local-name()='Zone']")
            if (value := _marker_value(zone)) in PDF_MARKERS
        }
        if markers or {WEB_START_ID, WEB_STOP_ID} & control_ids:
            candidates.append((index, tree))
    if not parsed:
        raise FormGridError("The DWF archive does not contain an XML form definition.")
    if len(candidates) != 1:
        raise FormGridError(
            "Exactly one XML form definition must contain the grid markers; "
            f"found {len(candidates)} candidates."
        )
    return candidates[0]


def _read_excel_grid(path: Path | str, range_spec: str) -> ExcelGrid:
    source = Path(path)
    if not source.is_file():
        raise FormGridError(f"Excel file does not exist or is not a file: {source}")
    try:
        worksheet_name, bounds = range_to_tuple(range_spec)
    except (TypeError, ValueError) as exc:
        raise FormGridError(
            "Excel range must be one rectangular range such as Tabelle1!A7:AB36."
        ) from exc
    min_col, min_row, max_col, max_row = bounds
    if min_col > max_col or min_row > max_row:
        raise FormGridError(f"Excel range is invalid: {range_spec!r}.")
    try:
        workbook = load_workbook(source, data_only=False, read_only=False)
    except Exception as exc:
        raise FormGridError(f"Could not read Excel workbook {source}: {exc}.") from exc
    try:
        if worksheet_name not in workbook.sheetnames:
            raise FormGridError(
                f"Worksheet {worksheet_name!r} was not found in {source}; "
                f"available sheets: {', '.join(workbook.sheetnames)}."
            )
        sheet = workbook[worksheet_name]
        for merged in sheet.merged_cells.ranges:
            if not (
                merged.max_col < min_col
                or merged.min_col > max_col
                or merged.max_row < min_row
                or merged.min_row > max_row
            ):
                raise FormGridError(
                    f"Merged cells are not allowed inside the Excel grid; found {merged}."
                )

        default_height = sheet.sheet_format.defaultRowHeight or 15.0
        heights: list[float] = []
        for row in range(min_row, max_row + 1):
            dimension = sheet.row_dimensions[row]
            if dimension.hidden:
                raise FormGridError(f"Excel grid row {row} is hidden.")
            height = float(dimension.height if dimension.height is not None else default_height)
            if height <= 0:
                raise FormGridError(f"Excel grid row {row} has zero height.")
            heights.append(height)
        if any(not math.isclose(height, heights[0], abs_tol=0.01) for height in heights[1:]):
            raise FormGridError("All rows in the Excel grid must have equal height.")

        default_width = sheet.sheet_format.defaultColWidth or 8.43
        widths: list[int] = []
        for column in range(min_col, max_col + 1):
            letter = get_column_letter(column)
            dimension = sheet.column_dimensions.get(letter)
            if dimension is not None and dimension.hidden:
                raise FormGridError(f"Excel grid column {letter} is hidden.")
            width = float(
                dimension.width
                if dimension is not None and dimension.width is not None
                else default_width
            )
            pixels = math.floor(width * 7 + 5)
            if width <= 0 or pixels <= 0:
                raise FormGridError(f"Excel grid column {letter} has zero width.")
            widths.append(pixels)
        return ExcelGrid(
            worksheet=worksheet_name,
            coordinate=f"{get_column_letter(min_col)}{min_row}:{get_column_letter(max_col)}{max_row}",
            rows=max_row - min_row + 1,
            columns=max_col - min_col + 1,
            column_widths=tuple(widths),
        )
    finally:
        workbook.close()


def _boundaries(start: int, end: int, weights: Sequence[int]) -> list[int]:
    if end <= start or not weights or any(weight <= 0 for weight in weights):
        raise FormGridError("Grid dimensions and weights must be positive.")
    total = sum(weights)
    cumulative = 0
    result = [start]
    for weight in weights[:-1]:
        cumulative += weight
        result.append(round(start + cumulative / total * (end - start)))
    result.append(end)
    if any(right <= left for left, right in zip(result, result[1:])):
        raise FormGridError("Calculated grid contains a zero-width or zero-height cell.")
    return result


def _inside(geometry: tuple[int, int, int, int], bounds: tuple[int, int, int, int]) -> bool:
    x, y, width, height = geometry
    left, top, right, bottom = bounds
    return (
        width > 0
        and height > 0
        and x >= left - 2
        and y >= top - 2
        and x + width <= right + 2
        and y + height <= bottom + 2
    )


def _is_descendant_of(element: etree._Element, roots: set[etree._Element]) -> bool:
    current: etree._Element | None = element
    while current is not None:
        if current in roots:
            return True
        current = current.getparent()
    return False


def _validate_token_scope(tree: etree._ElementTree, roots: set[etree._Element]) -> None:
    for element in tree.iter():
        values = [element.text or "", *element.attrib.values()]
        if any(ROW_TOKEN in value for value in values) and not _is_descendant_of(element, roots):
            raise FormGridError(
                f"{ROW_TOKEN} appears outside the selected row templates in "
                f"<{etree.QName(element).localname}>."
            )


def _build_grid(tree: etree._ElementTree, excel: ExcelGrid) -> _BuildResult:
    controls = tree.xpath("//*[local-name()='WebFormControl']")
    web_start = _single(
        [control for control in controls if _text(control, "ID") == WEB_START_ID],
        f"SpacerField ID {WEB_START_ID}",
    )
    web_stop = _single(
        [control for control in controls if _text(control, "ID") == WEB_STOP_ID],
        f"SpacerField ID {WEB_STOP_ID}",
    )
    if _text(web_start, "Type") != "SpacerField" or _text(web_stop, "Type") != "SpacerField":
        raise FormGridError("ROWSTART and ROWSTOP must both be SpacerField controls.")
    if web_start.getparent() is not web_stop.getparent():
        raise FormGridError("ROWSTART and ROWSTOP must share one Fields container.")
    fields_parent = web_start.getparent()
    if fields_parent is None:
        raise FormGridError("Web markers have no Fields container.")

    _, start_y, _, start_height = _position(web_start)
    _, stop_y, _, stop_height = _position(web_stop)
    start_bottom = start_y + start_height
    web_pitch = stop_y - start_y
    if web_pitch <= 0 or start_bottom > stop_y:
        raise FormGridError("ROWSTOP must be positioned below ROWSTART.")

    direct_controls = [
        child
        for child in fields_parent
        if isinstance(child.tag, str) and etree.QName(child).localname == "WebFormControl"
    ]
    template_controls: list[etree._Element] = []
    downstream_controls: list[etree._Element] = []
    for control in direct_controls:
        if control in {web_start, web_stop}:
            continue
        _, y, _, height = _position(control)
        bottom = y + height
        if y >= start_bottom and bottom <= stop_y:
            template_controls.append(control)
        elif y >= stop_y + stop_height:
            downstream_controls.append(control)
        elif y < start_bottom and bottom > start_y:
            raise FormGridError(f"Web control {_text(control, 'ID')!r} overlaps ROWSTART.")
        elif y < stop_y + stop_height and bottom > stop_y:
            raise FormGridError(f"Web control {_text(control, 'ID')!r} overlaps ROWSTOP.")
    if not template_controls:
        raise FormGridError("No web controls were found between ROWSTART and ROWSTOP.")
    template_ids = [_text(control, "ID") for control in template_controls]
    if any(ROW_TOKEN not in value for value in template_ids):
        invalid = [value for value in template_ids if ROW_TOKEN not in value]
        raise FormGridError(
            f"Every selected web control ID must contain {ROW_TOKEN}: {', '.join(invalid)}"
        )
    if len(template_ids) != len(set(template_ids)):
        raise FormGridError("Template web control IDs must be unique.")
    template_types = {
        _text(control, "ID"): _text(control, "Type") for control in template_controls
    }

    zones = tree.xpath("//*[local-name()='Zone']")
    legacy_markers = sorted(
        {
            value
            for zone in zones
            if (value := _marker_value(zone)) in {"START", "STOP"}
            or re.fullmatch(r"ROWFRAME\d+", value or "")
        }
    )
    if legacy_markers:
        raise FormGridError(
            "Legacy PDF row markers are not supported; remove: "
            + ", ".join(legacy_markers)
            + "."
        )
    marker_zones = {
        marker: _single(
            [zone for zone in zones if _marker_value(zone) == marker],
            f"PDF zone with SampleText {marker}",
        )
        for marker in PDF_MARKERS
    }
    parents = {zone.getparent() for zone in marker_zones.values()}
    pages = {_integer(zone, "PageNumber") for zone in marker_zones.values()}
    if len(parents) != 1 or None in parents:
        raise FormGridError("All PDF table markers must share one Zones container.")
    if len(pages) != 1:
        raise FormGridError("All PDF table markers must be on the same page.")
    zones_parent = next(iter(parents))
    page_index = next(iter(pages))
    for marker, zone in marker_zones.items():
        _, _, width, height = _zone_geometry(zone)
        if width <= 0 or height <= 0:
            raise FormGridError(f"PDF marker {marker} must have positive width and height.")

    left = _zone_geometry(marker_zones["TABLELEFT"])[0]
    top = _zone_geometry(marker_zones["TABLETOP"])[1]
    right_zone = _zone_geometry(marker_zones["TABLERIGHT"])
    bottom_zone = _zone_geometry(marker_zones["TABLEBOTTOM"])
    right = right_zone[0] + right_zone[2]
    bottom = bottom_zone[1] + bottom_zone[3]
    if right <= left or bottom <= top:
        raise FormGridError(
            f"Invalid DocuWare table bounds: left={left}, top={top}, right={right}, bottom={bottom}."
        )
    table_bounds = (left, top, right, bottom)
    x_boundaries = _boundaries(left, right, excel.column_widths)
    y_boundaries = _boundaries(top, bottom, [1] * excel.rows)
    if x_boundaries[-1] != right or y_boundaries[-1] != bottom:
        raise FormGridError("Calculated final grid boundary does not match TABLE RIGHT/BOTTOM.")

    mapped_token_zones = [
        zone
        for zone in zones
        if len(_children(zone, "MappedWebFormFieldName")) == 1
        and ROW_TOKEN in _text(zone, "MappedWebFormFieldName")
    ]
    for zone in mapped_token_zones:
        mapping = _text(zone, "MappedWebFormFieldName")
        if zone.getparent() is not zones_parent or _integer(zone, "PageNumber") != page_index:
            raise FormGridError(f"Template zone mapping {mapping!r} is not on the marker page.")
    template_zones = sorted(mapped_token_zones, key=lambda zone: (_integer(zone, "X"), _integer(zone, "ZoneID")))
    if len(template_zones) != excel.columns:
        raise FormGridError(
            f"Excel range has {excel.columns} columns but the DWF has "
            f"{len(template_zones)} template PDF zones."
        )
    x_positions = [_integer(zone, "X") for zone in template_zones]
    if len(x_positions) != len(set(x_positions)):
        raise FormGridError("Template PDF zones must have unique left-to-right X positions.")
    first_row_bounds = (left, y_boundaries[0], right, y_boundaries[1])
    for zone in template_zones:
        if not _inside(_zone_geometry(zone), first_row_bounds):
            raise FormGridError(
                f"Template zone mapping {_text(zone, 'MappedWebFormFieldName')!r} "
                "must be inside the calculated first table row."
            )
    template_mappings = [_text(zone, "MappedWebFormFieldName") for zone in template_zones]
    if len(template_mappings) != len(set(template_mappings)):
        raise FormGridError("Template PDF zone mappings must be unique.")
    unknown = sorted(set(template_mappings) - set(template_ids))
    if unknown:
        raise FormGridError(
            "Template PDF zones do not match selected web control IDs: " + ", ".join(unknown)
        )

    width_zones = [*marker_zones.values(), *template_zones]
    original_widths = {_integer(zone, "OriginalImageWidth") for zone in width_zones}
    if len(original_widths) != 1 or next(iter(original_widths)) <= 0:
        raise FormGridError("PDF markers and template zones must share one positive OriginalImageWidth.")
    preview_width = next(iter(original_widths))
    zone_ids = [_integer(zone, "ZoneID") for zone in zones]
    if not zone_ids or len(zone_ids) != len(set(zone_ids)):
        raise FormGridError("Existing ZoneID values must be present and unique.")
    _validate_token_scope(tree, set(template_controls) | set(template_zones))

    existing_ids = [
        _text(control, "ID")
        for control in controls
        if control not in template_controls and control not in {web_start, web_stop}
    ]
    generated_ids = [
        value.replace(ROW_TOKEN, str(row))
        for row in range(1, excel.rows + 1)
        for value in template_ids
    ]
    separator_ids = [f"ROWSPACER{row}" for row in range(1, excel.rows)]
    all_ids = existing_ids + generated_ids + separator_ids
    if len(all_ids) != len(set(all_ids)):
        raise FormGridError("Generated web control or spacer IDs would collide.")

    marker_set = set(marker_zones.values())
    existing_fill_names = {
        _text(zone, "FillAreaName")
        for zone in zones
        if zone not in set(template_zones) | marker_set
        and len(_children(zone, "FillAreaName")) == 1
    }
    generated_fill_names = {
        mapping.replace(ROW_TOKEN, str(row))
        for row in range(1, excel.rows + 1)
        for mapping in template_mappings
    }
    collisions = sorted(existing_fill_names & generated_fill_names)
    if collisions:
        raise FormGridError("Generated fill-area names already exist: " + ", ".join(collisions))

    web_insert = fields_parent.index(web_start)
    control_templates = [copy.deepcopy(control) for control in template_controls]
    separator_template = copy.deepcopy(web_stop)
    for control in template_controls:
        fields_parent.remove(control)
    fields_parent.remove(web_start)
    fields_parent.remove(web_stop)
    for control in downstream_controls:
        _, y, _, _ = _position(control)
        _set_control_y(control, y + (excel.rows - 1) * web_pitch)

    generated_controls: list[etree._Element] = []
    for row in range(1, excel.rows + 1):
        shift = (row - 1) * web_pitch
        for template in control_templates:
            control = copy.deepcopy(template)
            _, y, _, _ = _position(control)
            _replace_token(control, row)
            _set_control_y(control, y + shift)
            generated_controls.append(control)
        if row < excel.rows:
            separator = copy.deepcopy(separator_template)
            _set_text(separator, "ID", f"ROWSPACER{row}")
            _set_control_y(separator, stop_y + shift)
            generated_controls.append(separator)
    for offset, control in enumerate(generated_controls):
        fields_parent.insert(web_insert + offset, control)

    zone_insert = min(zones_parent.index(zone) for zone in marker_set | set(template_zones))
    zone_templates = [copy.deepcopy(zone) for zone in template_zones]
    for zone in marker_set | set(template_zones):
        zones_parent.remove(zone)
    next_zone_id = max(zone_ids) + 1
    first_zone_id = next_zone_id
    generated_rows: dict[int, int] = {}
    generated_zones: list[etree._Element] = []
    for row in range(1, excel.rows + 1):
        for column, (template, template_mapping) in enumerate(
            zip(zone_templates, template_mappings)
        ):
            zone = copy.deepcopy(template)
            mapping = template_mapping.replace(ROW_TOKEN, str(row))
            _replace_token(zone, row)
            _set_text(zone, "ZoneID", next_zone_id)
            _set_text(zone, "X", x_boundaries[column])
            _set_text(zone, "Y", y_boundaries[row - 1])
            _set_text(zone, "W", x_boundaries[column + 1] - x_boundaries[column])
            _set_text(zone, "H", y_boundaries[row] - y_boundaries[row - 1])
            _set_text(zone, "MappedWebFormFieldName", mapping)
            _set_text(zone, "MappedWebFormFieldType", template_types[template_mapping])
            _set_text(zone, "FillAreaName", mapping)
            generated_rows[next_zone_id] = row
            generated_zones.append(zone)
            next_zone_id += 1
    for offset, zone in enumerate(generated_zones):
        zones_parent.insert(zone_insert + offset, zone)

    remaining_tokens = [
        etree.QName(element).localname
        for element in tree.iter()
        if ROW_TOKEN in (element.text or "")
        or any(ROW_TOKEN in value for value in element.attrib.values())
    ]
    if remaining_tokens:
        raise FormGridError(
            f"Generated XML still contains {ROW_TOKEN} in: "
            + ", ".join(sorted(set(remaining_tokens)))
        )
    final_ids = [_text(control, "ID") for control in tree.xpath("//*[local-name()='WebFormControl']")]
    final_zone_ids = [_integer(zone, "ZoneID") for zone in tree.xpath("//*[local-name()='Zone']")]
    if len(final_ids) != len(set(final_ids)):
        raise FormGridError("Generated XML contains duplicate web control IDs.")
    if len(final_zone_ids) != len(set(final_zone_ids)):
        raise FormGridError("Generated XML contains duplicate ZoneID values.")

    form_template = zones_parent.getparent()
    pdf_name = _direct_text(form_template, "FileName") if form_template is not None else None
    xml_data = etree.tostring(tree, encoding="UTF-8", xml_declaration=True, pretty_print=False)
    parse_xml(xml_data, "generated form XML")
    return _BuildResult(
        xml_data=xml_data,
        zones_created=len(generated_zones),
        controls_created=excel.rows * len(control_templates),
        first_zone_id=first_zone_id,
        last_zone_id=next_zone_id - 1,
        generated_rows=generated_rows,
        page_index=page_index,
        preview_width=preview_width,
        pdf_file_name=pdf_name,
        table_bounds=table_bounds,
    )


def _matching_pdf(archive: DwfArchive, file_name: str | None) -> bytes:
    pdfs = [
        (info, data)
        for info, data in archive.entries
        if not info.is_dir() and info.filename.lower().endswith(".pdf")
    ]
    if file_name:
        expected = PurePosixPath(file_name.replace("\\", "/")).name.casefold()
        matches = [
            data
            for info, data in pdfs
            if PurePosixPath(info.filename).name.casefold() == expected
        ]
        if len(matches) == 1:
            return matches[0]
    if len(pdfs) == 1:
        return pdfs[0][1]
    raise FormGridError("Could not identify exactly one embedded PDF for the form template.")


def _render_pdf(pdf_data: bytes, page_index: int, width: int) -> tuple[bytes, int, int]:
    try:
        document = fitz.open(stream=pdf_data, filetype="pdf")
        if page_index < 0 or page_index >= document.page_count:
            raise FormGridError(
                f"PDF page {page_index + 1} does not exist; embedded PDF has {document.page_count} pages."
            )
        page = document[page_index]
        scale = width / page.rect.width
        pixmap = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
        png_data = pixmap.tobytes("png")
        png_width, png_height = pixmap.width, pixmap.height
        document.close()
    except FormGridError:
        raise
    except Exception as exc:
        raise FormGridError(f"Could not render embedded PDF: {exc}.") from exc
    if png_width != width:
        raise FormGridError(
            f"Rendered PNG is {png_width}px wide but DocuWare expects {width}px."
        )
    return png_data, png_width, png_height


def _zone_preview_data(
    xml_data: bytes, page_index: int, generated_rows: dict[int, int]
) -> list[dict[str, str | int]]:
    tree = parse_xml(xml_data, "preview XML")
    result: list[dict[str, str | int]] = []
    for zone in tree.xpath("//*[local-name()='Zone']"):
        if _integer(zone, "PageNumber") != page_index:
            continue
        zone_id = _integer(zone, "ZoneID")
        x, y, width, height = _zone_geometry(zone)
        result.append(
            {
                "id": zone_id,
                "x": x,
                "y": y,
                "width": width,
                "height": height,
                "mapping": _text(zone, "MappedWebFormFieldName"),
                "fill": _text(zone, "FillAreaName"),
                "row": generated_rows.get(zone_id, 0),
            }
        )
    return result


def _preview_html(
    png_data: bytes,
    width: int,
    height: int,
    zones: list[dict[str, str | int]],
    page_number: int,
) -> bytes:
    image = base64.b64encode(png_data).decode("ascii")
    markup: list[str] = []
    rows = sorted({int(zone["row"]) for zone in zones if zone["row"]})
    for zone in zones:
        row = int(zone["row"])
        category = "generated" if row else "existing"
        color = f"hsl({(row * 67) % 360} 78% 42%)" if row else "#0969da"
        mapping = str(zone["mapping"] or zone["fill"] or "Unmapped")
        title = (
            f"ZoneID {zone['id']} | {mapping} | X={zone['x']} Y={zone['y']} "
            f"W={zone['width']} H={zone['height']}"
        )
        markup.append(
            f'<g class="zone {category}" style="--zone:{color}"><title>{html.escape(title)}</title>'
            f'<rect x="{zone["x"]}" y="{zone["y"]}" width="{zone["width"]}" '
            f'height="{zone["height"]}"/><text x="{int(zone["x"]) + 2}" '
            f'y="{int(zone["y"]) + 12}">{html.escape(mapping)}</text></g>'
        )
    legend = "".join(f"<span>Row {row}</span>" for row in rows)
    document = f"""<!doctype html><html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>DocuWare zones</title>
<style>body{{margin:0;font:14px system-ui;background:#ddd}}header{{position:sticky;top:0;z-index:2;padding:10px;background:white}}
#view{{padding:12px;overflow:auto}}svg{{display:block;width:100%;background:white}}.zone rect{{fill:var(--zone);fill-opacity:.15;stroke:var(--zone);stroke-width:2;vector-effect:non-scaling-stroke}}
.zone text{{fill:var(--zone);font:bold 11px system-ui;paint-order:stroke;stroke:white;stroke-width:3px}}body.no-existing .existing,body.no-generated .generated,body.no-labels .zone text{{display:none}}</style></head>
<body><header><strong>DocuWare zones — page {page_number}</strong> <label><input id="existing" type="checkbox" checked> Existing zones</label>
<label><input id="generated" type="checkbox" checked> Generated zones</label> <label><input id="labels" type="checkbox" checked> Labels</label> {legend}</header>
<main id="view"><svg viewBox="0 0 {width} {height}"><image href="data:image/png;base64,{image}" width="{width}" height="{height}"/>{''.join(markup)}</svg></main>
<script>for(const [id,c] of [['existing','no-existing'],['generated','no-generated'],['labels','no-labels']])document.getElementById(id).onchange=e=>document.body.classList.toggle(c,!e.target.checked)</script></body></html>"""
    return document.encode("utf-8")


def _temporary_file(destination: Path) -> Path:
    with tempfile.NamedTemporaryFile(
        prefix=f".{destination.name}.", suffix=".tmp", dir=destination.parent, delete=False
    ) as temporary:
        return Path(temporary.name)


def _write_preview_pair(
    png_path: Path, html_path: Path, png_data: bytes, html_data: bytes
) -> None:
    if png_path.exists() or html_path.exists():
        existing = png_path if png_path.exists() else html_path
        raise FormGridError(f"Output file already exists: {existing}")
    for path in (png_path, html_path):
        if not path.parent.is_dir():
            raise FormGridError(f"Output directory does not exist: {path.parent}")
    temporary_png = _temporary_file(png_path)
    temporary_html = _temporary_file(html_path)
    png_final = False
    try:
        temporary_png.write_bytes(png_data)
        temporary_html.write_bytes(html_data)
        os.replace(temporary_png, png_path)
        png_final = True
        os.replace(temporary_html, html_path)
    except OSError as exc:
        if png_final:
            png_path.unlink(missing_ok=True)
        raise FormGridError(f"Could not write preview files: {exc}.") from exc
    finally:
        temporary_png.unlink(missing_ok=True)
        temporary_html.unlink(missing_ok=True)


def convert_dwf(
    input_path: Path | str,
    output_path: Path | str,
    excel_path: Path | str,
    excel_range: str,
) -> ConversionResult:
    source, destination = Path(input_path), Path(output_path)
    if source.resolve() == destination.resolve():
        raise FormGridError("Output must be different from the input DWF.")
    png_path = destination.with_name(f"{destination.stem}_preview.png")
    preview_path = destination.with_name(f"{destination.stem}_preview.html")
    for path in (destination, png_path, preview_path):
        if path.exists():
            raise FormGridError(f"Output file already exists: {path}")
        if not path.parent.is_dir():
            raise FormGridError(f"Output directory does not exist: {path.parent}")

    excel = _read_excel_grid(excel_path, excel_range)
    archive = read_dwf(source)
    xml_index, tree = _find_form_xml(archive)
    build = _build_grid(tree, excel)
    archive.entries[xml_index] = (archive.entries[xml_index][0], build.xml_data)
    pdf_data = _matching_pdf(archive, build.pdf_file_name)
    png_data, png_width, png_height = _render_pdf(
        pdf_data, build.page_index, build.preview_width
    )
    left, top, right, bottom = build.table_bounds
    if left < 0 or top < 0 or right > png_width or bottom > png_height:
        raise FormGridError(
            f"DocuWare table bounds {build.table_bounds} do not fit rendered PNG "
            f"{png_width}x{png_height}."
        )
    html_data = _preview_html(
        png_data,
        png_width,
        png_height,
        _zone_preview_data(build.xml_data, build.page_index, build.generated_rows),
        build.page_index + 1,
    )

    dwf_written = False
    try:
        write_dwf(archive, destination, validate_xml=True)
        dwf_written = True
        _write_preview_pair(png_path, preview_path, png_data, html_data)
    except Exception:
        if dwf_written:
            destination.unlink(missing_ok=True)
        png_path.unlink(missing_ok=True)
        preview_path.unlink(missing_ok=True)
        raise
    return ConversionResult(
        output_path=destination,
        zones_created=build.zones_created,
        controls_created=build.controls_created,
        first_zone_id=build.first_zone_id,
        last_zone_id=build.last_zone_id,
        preview_page=build.page_index + 1,
        preview_width=build.preview_width,
        png_path=png_path,
        preview_path=preview_path,
    )


def create_zone_preview(
    input_path: Path | str,
    png_path: Path | str,
    output_path: Path | str,
) -> PreviewResult:
    archive = read_dwf(input_path)
    xml_candidates: list[tuple[etree._ElementTree, list[etree._Element]]] = []
    for info, data in archive.entries:
        if not info.is_dir() and info.filename.lower().endswith(".xml"):
            tree = parse_xml(data, info.filename)
            zones = tree.xpath("//*[local-name()='Zone']")
            if zones:
                xml_candidates.append((tree, zones))
    if len(xml_candidates) != 1:
        raise FormGridError(
            "Exactly one XML form definition must contain zones for preview; "
            f"found {len(xml_candidates)}."
        )
    tree, zones = xml_candidates[0]
    pages = {_integer(zone, "PageNumber") for zone in zones}
    if len(pages) != 1:
        raise FormGridError("Preview-only mode requires zones on exactly one PDF page.")
    page_index = next(iter(pages))
    widths = {_integer(zone, "OriginalImageWidth") for zone in zones}
    if len(widths) != 1 or next(iter(widths)) <= 0:
        raise FormGridError("Preview zones must share one positive OriginalImageWidth.")
    width = next(iter(widths))
    parent = zones[0].getparent()
    template = parent.getparent() if parent is not None else None
    pdf_name = _direct_text(template, "FileName") if template is not None else None
    png_data, png_width, png_height = _render_pdf(
        _matching_pdf(archive, pdf_name), page_index, width
    )
    xml_data = etree.tostring(tree, encoding="UTF-8", xml_declaration=True)
    html_data = _preview_html(
        png_data,
        png_width,
        png_height,
        _zone_preview_data(xml_data, page_index, {}),
        page_index + 1,
    )
    png_destination, html_destination = Path(png_path), Path(output_path)
    _write_preview_pair(png_destination, html_destination, png_data, html_data)
    return PreviewResult(
        png_path=png_destination,
        output_path=html_destination,
        zones=len(zones),
        page=page_index + 1,
        width=width,
    )


def _default_output(input_path: Path) -> Path:
    return input_path.with_name(f"{input_path.stem}_grid.dwf")


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Build an Excel-sized grid of DocuWare web controls and PDF zones."
    )
    parser.add_argument("input", type=Path, help="input DocuWare .dwf file")
    parser.add_argument("--excel", type=Path, help="source .xlsx workbook")
    parser.add_argument("--excel-range", help="grid range, for example Tabelle1!A7:AB36")
    parser.add_argument("--output", type=Path, help="output .dwf file")
    parser.add_argument("--preview-only", action="store_true", help="preview existing zones")
    parser.add_argument("--preview-output", type=Path, help="HTML path for preview-only mode")
    return parser


def main(argv: Sequence[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    try:
        if args.preview_only:
            if args.excel is not None or args.excel_range is not None or args.output is not None:
                raise FormGridError(
                    "--preview-only cannot be combined with --excel, --excel-range, or --output."
                )
            html_path = args.preview_output or args.input.with_name(
                f"{args.input.stem}_preview.html"
            )
            png_path = html_path.with_suffix(".png")
            result = create_zone_preview(args.input, png_path, html_path)
            print(
                f"Created preview for {result.zones} zones on page {result.page}: "
                f"{result.png_path}, {result.output_path}"
            )
            return 0
        if args.excel is None or args.excel_range is None:
            raise FormGridError("Grid generation requires --excel and --excel-range.")
        output = args.output or _default_output(args.input)
        result = convert_dwf(args.input, output, args.excel, args.excel_range)
    except DwfError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1
    print(
        f"Created {result.controls_created} web controls and {result.zones_created} PDF zones "
        f"(ZoneID {result.first_zone_id}-{result.last_zone_id}) in {result.output_path}"
    )
    print(f"Created preview: {result.png_path}, {result.preview_path}")
    return 0
