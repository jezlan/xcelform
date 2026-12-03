"""Endpoints for the Visual Mapper: show the template as a grid, list the fields that can
go into a cell, and preview the result with a sample document before saving."""

import json

import frappe
from frappe import _
from frappe.model import no_value_fields, table_fields
from openpyxl.utils import get_column_letter

from xcelform.core.output import preview_response
from xcelform.core.pipeline import read_template
from xcelform.core.preview import rgb_to_hex
from xcelform.core.suggest import suggest_mappings
from xcelform.core.template import fill_template, load_template
from xcelform.sources.document import get_document, get_tables

MAX_ROWS = 300
MAX_COLUMNS = 40
FORMAT_DOCTYPE = "XF Excel Format"
STANDARD_FIELDS = [
    ("name", "ID", "Data"),
    ("owner", "Created By", "Link"),
    ("creation", "Created On", "Datetime"),
    ("modified", "Last Updated On", "Datetime"),
]


@frappe.whitelist()
def get_template_grid(format_name):
    """The uploaded template, sheet by sheet, as cells the mapper can draw."""
    excel_format = _get_format(format_name)
    wb = load_template(read_template(excel_format.template_file))
    return {"sheets": [_sheet_grid(ws) for ws in wb.worksheets]}


@frappe.whitelist()
def get_field_options(doctype):
    """Fields of `doctype` and of its child tables, as placeholders a cell can use."""
    frappe.has_permission(FORMAT_DOCTYPE, "write", throw=True)
    meta = frappe.get_meta(doctype)
    groups = [{"label": _(doctype), "table": None, "fields": _fields(meta, "doc", standard=True)}]
    for df in meta.get_table_fields():
        child = frappe.get_meta(df.options)
        fields = [{"expression": f"{df.fieldname}.idx", "label": _("Row No."), "fieldtype": "Int"}]
        fields += _fields(child, df.fieldname)
        groups.append({"label": _(df.label or df.fieldname), "table": df.fieldname, "fields": fields})
        groups[0]["fields"].append(
            {
                "expression": f"{df.fieldname}|length",
                "label": _("Number of rows in {0}").format(_(df.label or df.fieldname)),
                "fieldtype": "Int",
            }
        )
    return groups


@frappe.whitelist()
def preview_mapping(format_name, sample_name, mappings=None):
    """Fill the template with unsaved `mappings` and the sample document, and return preview HTML."""
    excel_format = _get_format(format_name)
    if isinstance(mappings, str):
        mappings = json.loads(mappings or "[]")
    sample = get_document(excel_format.doc_type, sample_name)
    wb = fill_template(
        read_template(excel_format.template_file), {"doc": sample}, get_tables(sample), mappings or []
    )
    return preview_response(wb)


@frappe.whitelist()
def suggest_from_sample(format_name, sample_name):
    """Compare the uploaded (filled) file with `sample_name` and suggest cell mappings."""
    excel_format = _get_format(format_name)
    sample = get_document(excel_format.doc_type, sample_name)
    wb = load_template(read_template(excel_format.template_file))
    mappings, summary = suggest_mappings(wb, sample)
    return {"mappings": mappings, "summary": summary}


def _get_format(format_name):
    excel_format = frappe.get_doc(FORMAT_DOCTYPE, format_name)
    excel_format.check_permission("write")
    if excel_format.format_type != "Template" or not excel_format.template_file:
        frappe.throw(_("Upload an Excel template and save the format before opening the Visual Mapper."))
    return excel_format


def _fields(meta, prefix, standard=False):
    fields = []
    if standard:
        fields += [{"expression": f"{prefix}.{name}", "label": _(label), "fieldtype": ft} for name, label, ft in STANDARD_FIELDS]
    for df in meta.fields:
        if df.fieldtype in no_value_fields or df.fieldtype in table_fields or not df.fieldname:
            continue
        fields.append(
            {"expression": f"{prefix}.{df.fieldname}", "label": _(df.label or df.fieldname), "fieldtype": df.fieldtype}
        )
    return fields


def _sheet_grid(ws):
    max_row, max_column = min(ws.max_row, MAX_ROWS), min(ws.max_column, MAX_COLUMNS)
    cells = {}
    for (row, column), cell in ws._cells.items():
        if row > max_row or column > max_column or cell.__class__.__name__ == "MergedCell":
            continue
        style = {}
        if cell.font and cell.font.bold:
            style["b"] = 1
        if cell.font and cell.font.color is not None and isinstance(cell.font.color.rgb, str):
            color = rgb_to_hex(cell.font.color.rgb)
            if color != "#FFFFFF":
                style["fg"] = color
        if cell.fill and cell.fill.fill_type:
            style["bg"] = rgb_to_hex(cell.fill.start_color.rgb)
        if cell.alignment and cell.alignment.horizontal in ("left", "center", "right"):
            style["al"] = cell.alignment.horizontal
        if cell.value is None and not style:
            continue
        cells[cell.coordinate] = {"v": "" if cell.value is None else str(cell.value), **style}

    return {
        "title": ws.title,
        "max_row": max_row,
        "max_column": max_column,
        "truncated": ws.max_row > MAX_ROWS or ws.max_column > MAX_COLUMNS,
        "cells": cells,
        "merges": [
            [r.min_row, r.min_col, r.max_row, r.max_col]
            for r in ws.merged_cells.ranges
            if r.min_row <= max_row and r.min_col <= max_column
        ],
        "widths": {
            get_column_letter(c): ws.column_dimensions[get_column_letter(c)].width
            for c in range(1, max_column + 1)
            if ws.column_dimensions[get_column_letter(c)].width
        },
    }
