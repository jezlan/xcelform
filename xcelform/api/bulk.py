"""Bulk export from list views."""

import frappe
from frappe import _

from xcelform.core.bulk import MAX_SYNC_DOCUMENTS, SHEETS, ZIP, build_bulk_file
from xcelform.core.output import save_private_file, send_file


@frappe.whitelist()
def export_documents(doctype, names, excel_format=None, mode=ZIP):
    """Export the selected documents. Up to 50 download at once; more are built in the
    background and the user gets a notification with the file."""
    from xcelform.xcelform.hooks.xf_excel_utils import get_document_format

    names = frappe.parse_json(names) if isinstance(names, str) else list(names or [])
    if mode not in (SHEETS, ZIP):
        frappe.throw(_("Choose one sheet per document or a ZIP file."))
    fmt = get_document_format(doctype, excel_format)

    if len(names) > MAX_SYNC_DOCUMENTS:
        frappe.enqueue(
            "xcelform.api.bulk.build_in_background",
            queue="long",
            timeout=1800,
            doctype=doctype,
            names=names,
            excel_format=fmt.name,
            mode=mode,
            user=frappe.session.user,
        )
        return {"queued": True, "count": len(names)}

    content, file_name, mime_type = build_bulk_file(doctype, names, fmt, mode)
    send_file(content, file_name, mime_type)


def build_in_background(doctype, names, excel_format, mode, user):
    from xcelform.xcelform.hooks.xf_excel_utils import get_document_format

    frappe.set_user(user)
    try:
        content, file_name, _mime = build_bulk_file(doctype, names, get_document_format(doctype, excel_format), mode)
        file_doc = save_private_file(content, file_name)
        subject = _("Your XcelForm export of {0} {1} is ready").format(len(names), _(doctype))
        message = f'<a href="{file_doc.file_url}" target="_blank">{frappe.utils.escape_html(file_doc.file_name)}</a>'
        _notify(user, subject, message, file_doc.name)
    except Exception:
        frappe.log_error(title=f"XcelForm bulk export failed: {doctype}")
        _notify(user, _("Your XcelForm export of {0} failed. See the Error Log.").format(_(doctype)), "", None)


def _notify(user, subject, message, file_name):
    frappe.get_doc(
        {
            "doctype": "Notification Log",
            "for_user": user,
            "type": "Alert",
            "subject": subject,
            "email_content": message,
            "document_type": "File" if file_name else None,
            "document_name": file_name,
        }
    ).insert(ignore_permissions=True)
    frappe.publish_realtime("msgprint", {"message": f"{subject}<br>{message}", "indicator": "green"}, user=user)
