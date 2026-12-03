"""Document Excel export (the "XF Excel Export" button on forms)."""

import frappe
from frappe import _
from frappe.utils import cint

from xcelform.core.output import download_response, preview_response, save_private_file, workbook_bytes
from xcelform.core.pipeline import FORMAT_FIELDS, build_workbook, get_mappings, render_file_name
from xcelform.core.preview import generate_excel_preview, rgb_to_hex  # noqa: F401 - kept for existing imports
from xcelform.core.starter import build_starter_template
from xcelform.sources.document import get_document, get_tables


@frappe.whitelist()
def export_to_xf_excel(doctype, doc_name, excel_format=None, attach=False, download=False, is_preview=False):
    attach, download, is_preview = cint(attach), cint(download), cint(is_preview)
    if not (attach or download or is_preview):
        frappe.throw(_("Choose to attach, download or preview the Excel file."))

    doc = get_document(doctype, doc_name, for_write=attach)
    fmt = get_document_format(doctype, excel_format)
    wb, file_name = build_document_workbook(doc, fmt)

    if is_preview:
        return preview_response(wb)
    if attach:
        return save_private_file(workbook_bytes(wb).getvalue(), file_name, doc).file_url
    download_response(wb, file_name)


def build_document_workbook(doc, fmt):
    """The filled workbook and its file name for one document. No permission check here."""
    context = {"doc": doc}
    wb = build_workbook(fmt, context, get_tables(doc))
    return wb, render_file_name(fmt.file_name_pattern, context, f"XF_Excel_{doc.doctype}_{doc.name}")


def attach_document_file(doc, fmt):
    wb, file_name = build_document_workbook(doc, fmt)
    return save_private_file(workbook_bytes(wb).getvalue(), file_name, doc)


@frappe.whitelist()
def get_formats(doctype):
    """Enabled formats for `doctype`, default first, for anyone who can read that doctype."""
    if not frappe.has_permission(doctype, "read"):
        return []
    return frappe.get_all(
        "XF Excel Format",
        filters={"doc_type": doctype, "enable": 1},
        fields=["name", "is_default", "format_type"],
        order_by="is_default desc, name asc",
        ignore_permissions=True,
    )


@frappe.whitelist()
def get_default_excel_format(doctype):
    return frappe.db.get_value("XF Excel Format", {"doc_type": doctype, "is_default": 1, "enable": 1}, "name")


@frappe.whitelist()
def download_starter_template(doctype):
    """An .xlsx with placeholders for the main fields and child tables of `doctype`, ready to restyle."""
    frappe.has_permission("XF Excel Format", "create", throw=True)
    download_response(build_starter_template(doctype), f"{doctype} template.xlsx")


def get_document_format(doctype, excel_format=None):
    filters = {"doc_type": doctype, "enable": 1}
    if excel_format:
        filters["name"] = excel_format
    else:
        filters["is_default"] = 1

    fmt = frappe.db.get_value("XF Excel Format", filters, FORMAT_FIELDS, as_dict=True)
    if not fmt:
        if excel_format:
            frappe.throw(_("Excel Format {0} is not enabled for {1}.").format(excel_format, doctype))
        frappe.throw(_("No enabled default Excel Format is set for {0}.").format(doctype))
    fmt.mappings = get_mappings(fmt.name)
    return fmt
