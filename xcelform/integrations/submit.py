"""Attach an Excel file to documents automatically when they are submitted."""

import frappe
from frappe import _

CACHE_KEY = "xcelform:attach_on_submit"


def attach_on_submit(doc, method=None):
    formats = _formats_by_doctype().get(doc.doctype)
    if not formats:
        return

    from xcelform.xcelform.hooks.xf_excel_utils import attach_document_file, get_document_format

    for name in formats:
        muted = frappe.flags.mute_messages
        frappe.flags.mute_messages = True
        try:
            attach_document_file(doc, get_document_format(doc.doctype, name))
        except Exception:
            # Never block a submission because of an Excel file.
            frappe.flags.mute_messages = muted
            frappe.log_error(title=f"XcelForm: attach on submit failed for {doc.doctype} {doc.name}")
            frappe.msgprint(
                _("{0} was submitted, but the Excel file from format {1} could not be attached. See the Error Log.").format(
                    doc.name, name
                ),
                indicator="orange",
                alert=True,
            )
        finally:
            frappe.flags.mute_messages = muted


def _formats_by_doctype():
    def load():
        result = {}
        for row in frappe.get_all(
            "XF Excel Format",
            filters={"enable": 1, "attach_on_submit": 1},
            fields=["name", "doc_type"],
            ignore_permissions=True,
        ):
            result.setdefault(row.doc_type, []).append(row.name)
        return result

    return frappe.cache.get_value(CACHE_KEY, load)


def clear_cache(doc=None, method=None):
    frappe.cache.delete_value(CACHE_KEY)
