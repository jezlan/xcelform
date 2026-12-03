"""Notifications can attach an XcelForm Excel file, like they attach a print format."""

import frappe
from frappe import _
from frappe.email.doctype.notification.notification import Notification


class XcelFormNotification(Notification):
    def get_attachment(self, doc):
        attachments = super().get_attachment(doc) or []
        if self.get("xf_excel_format"):
            from xcelform.xcelform.hooks.xf_excel_utils import attach_document_file, get_document_format

            # Saved on the document as well, so the email and the document carry the same file.
            file_doc = attach_document_file(doc, get_document_format(doc.doctype, self.xf_excel_format))
            attachments.append({"file_url": file_doc.file_url})
        return attachments


def validate_notification(doc, method=None):
    if not doc.get("xf_excel_format"):
        return
    format_doctype = frappe.db.get_value("XF Excel Format", doc.xf_excel_format, "doc_type")
    if format_doctype != doc.document_type:
        frappe.throw(
            _("Excel Format {0} is for {1}, but this notification is for {2}.").format(
                frappe.bold(doc.xf_excel_format), format_doctype, doc.document_type
            )
        )
