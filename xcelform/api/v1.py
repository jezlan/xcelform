"""Stable REST endpoints for other systems. Use API keys:

    curl -H "Authorization: token <api_key>:<api_secret>" \\
        "https://site/api/method/xcelform.api.v1.document?doctype=Sales%20Invoice&name=ACC-SINV-0001" -o invoice.xlsx

Every endpoint applies the same permission checks as the desk.
"""

import frappe

from xcelform.api.bulk import export_documents
from xcelform.api.report_export import export_report, get_report_formats
from xcelform.xcelform.hooks.xf_excel_utils import export_to_xf_excel, get_formats


@frappe.whitelist(methods=["GET"])
def formats(doctype=None, report=None):
    """Enabled formats for a doctype or a report, default first."""
    if report:
        return get_report_formats(report)
    if doctype:
        return get_formats(doctype)
    frappe.throw(frappe._("Pass a doctype or a report."))


@frappe.whitelist(methods=["GET", "POST"])
def document(doctype, name, format=None):
    """The .xlsx file for one document."""
    export_to_xf_excel(doctype, name, format, download=1)


@frappe.whitelist(methods=["POST"])
def documents(doctype, names, format=None, mode="zip"):
    """Several documents as a ZIP (mode=zip) or one workbook with a sheet each (mode=sheets)."""
    return export_documents(doctype, names, format, mode)


@frappe.whitelist(methods=["GET", "POST"])
def report(report_name, filters=None, format=None):
    """A report run with `filters` (JSON), as an .xlsx file."""
    export_report(report_name, filters, format)
