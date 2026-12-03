"""Sends a generated workbook to the browser as a download or as preview HTML."""

import re
from io import BytesIO

import frappe

from xcelform.core.preview import generate_excel_preview

XLSX_MIME_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def workbook_bytes(wb):
    output = BytesIO()
    wb.save(output)
    return output


def preview_response(wb):
    return {"preview": generate_excel_preview(workbook_bytes(wb))}


def download_response(wb, file_name):
    frappe.local.response.filename = safe_file_name(file_name)
    frappe.local.response.filecontent = workbook_bytes(wb).getvalue()
    frappe.local.response.type = "binary"
    frappe.local.response.mime_type = XLSX_MIME_TYPE


def send_file(content, file_name, mime_type=XLSX_MIME_TYPE):
    frappe.local.response.filename = safe_file_name(file_name)
    frappe.local.response.filecontent = content
    frappe.local.response.type = "binary"
    frappe.local.response.mime_type = mime_type


def save_private_file(content, file_name, attached_to=None):
    """Save `content` as a private File, attached to a document when `attached_to` is given."""
    file_doc = frappe.get_doc(
        {
            "doctype": "File",
            "file_name": safe_file_name(file_name),
            "attached_to_doctype": attached_to.doctype if attached_to else None,
            "attached_to_name": attached_to.name if attached_to else None,
            "is_private": 1,
            "content": content,
        }
    )
    file_doc.save(ignore_permissions=True)
    return file_doc


def safe_file_name(file_name):
    """Drop characters that are not allowed in file names on Windows, macOS or Linux."""
    name = re.sub(r'[\\/:*?"<>|\r\n\t]+', "-", file_name).strip(" .-")
    return name or "export.xlsx"
