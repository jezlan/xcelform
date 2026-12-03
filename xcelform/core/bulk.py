"""Export many documents at once: one sheet per document in a single workbook, or a ZIP
with one file per document."""

import zipfile
from copy import copy, deepcopy
from io import BytesIO

import frappe
from frappe import _
from openpyxl.drawing.image import Image

from xcelform.core.output import workbook_bytes
from xcelform.core.pipeline import TEMPLATE, read_template
from xcelform.core.template import apply_mappings, fill_workbook, load_template
from xcelform.sources.document import get_document, get_tables

SHEETS = "sheets"
ZIP = "zip"
MAX_SYNC_DOCUMENTS = 50
MAX_DOCUMENTS = 1000
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def build_bulk_file(doctype, names, fmt, mode):
    """Return (content, file name, mime type). Each document is checked for read permission."""
    from xcelform.xcelform.hooks.xf_excel_utils import build_document_workbook

    if not names:
        frappe.throw(_("Select at least one document."))
    if len(names) > MAX_DOCUMENTS:
        frappe.throw(_("You can export up to {0} documents at a time.").format(MAX_DOCUMENTS))
    label = f"{doctype} ({len(names)})"

    if mode == SHEETS:
        return workbook_bytes(_one_sheet_per_document(doctype, names, fmt)).getvalue(), f"{label}.xlsx", XLSX

    output = BytesIO()
    used = set()
    with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as archive:
        for name in names:
            doc = get_document(doctype, name)
            wb, file_name = build_document_workbook(doc, fmt)
            archive.writestr(_unique(file_name, used), workbook_bytes(wb).getvalue())
    return output.getvalue(), f"{label}.zip", "application/zip"


def _one_sheet_per_document(doctype, names, fmt):
    if fmt.format_type != TEMPLATE:
        frappe.throw(_("One sheet per document works with Template formats. Choose a ZIP file for Script formats."))
    wb = load_template(read_template(fmt.template_file))
    if len(wb.worksheets) != 1:
        frappe.throw(_("One sheet per document needs a template with a single sheet. Choose a ZIP file instead."))
    apply_mappings(wb, fmt.get("mappings"))

    base = wb.worksheets[0]
    sheets, used = [], set()
    for index, name in enumerate(names):
        doc = get_document(doctype, name)
        title = _unique(_sheet_title(name), used, sheet=True)
        ws = base if index == 0 else _copy_sheet(wb, base)
        sheets.append((ws, title, doc))
    contexts = {}
    for ws, title, doc in sheets:
        ws.title = title
        contexts[title] = ({"doc": doc}, get_tables(doc))
    return fill_workbook(wb, None, None, contexts)


def _copy_sheet(wb, base):
    """Copy a template sheet with what openpyxl's own copy leaves out."""
    ws = wb.copy_worksheet(base)
    for formatting in base.conditional_formatting:
        for rule in formatting.rules:
            ws.conditional_formatting.add(" ".join(r.coord for r in formatting.sqref.ranges), copy(rule))
    for validation in base.data_validations.dataValidation:
        ws.add_data_validation(deepcopy(validation))
    for picture in base._images:
        image = Image(BytesIO(picture._data()))
        image.width, image.height = picture.width, picture.height
        image.anchor = deepcopy(picture.anchor)
        ws.add_image(image)
    ws.freeze_panes = base.freeze_panes
    if base._print_area:
        ws.print_area = [r.coord for r in base._print_area.ranges]
    ws.sheet_view.showGridLines = base.sheet_view.showGridLines
    return ws


def _sheet_title(name):
    for char in "[]:*?/\\":
        name = name.replace(char, "-")
    return name[:31] or "Sheet"


def _unique(name, used, sheet=False):
    candidate, counter = name, 2
    while candidate.casefold() in used:
        suffix = f" ({counter})"
        if sheet:
            candidate = name[: 31 - len(suffix)] + suffix
        else:
            stem, dot, ext = name.rpartition(".")
            candidate = f"{stem}{suffix}.{ext}" if dot else name + suffix
        counter += 1
    used.add(candidate.casefold())
    return candidate
