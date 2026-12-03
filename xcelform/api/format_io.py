"""Share formats as a single .json file: settings, cell mappings and the template file."""

import base64
import json

import frappe
from frappe import _

from xcelform import __version__
from xcelform.core.output import save_private_file, send_file
from xcelform.core.pipeline import read_template

FIELDS = {
    "XF Excel Format": ["name1", "doc_type", "enable", "format_type", "file_name_pattern", "python_script",
                        "post_process_script", "attach_on_submit"],
    "XF Report Excel Format": ["name1", "report", "enabled", "format_type", "file_name_pattern", "python_script",
                               "post_process_script"],
}  # fmt: skip
MARKER = "xcelform_format"
MAX_IMPORT_SIZE = 8 * 1024 * 1024


@frappe.whitelist()
def export_format(doctype, name):
    if doctype not in FIELDS:
        frappe.throw(_("Only XcelForm formats can be exported."))
    doc = frappe.get_doc(doctype, name)
    doc.check_permission("read")

    data = {
        MARKER: 1,
        "app_version": __version__,
        "doctype": doctype,
        "fields": {field: doc.get(field) for field in FIELDS[doctype]},
        "mappings": [
            {"sheet": m.sheet, "cell": m.cell, "expression": m.expression} for m in doc.get("mappings") or []
        ],
    }
    if doc.get("template_file"):
        data["template"] = {
            "file_name": doc.template_file.rsplit("/", 1)[-1],
            "content": base64.b64encode(read_template(doc.template_file)).decode(),
        }
    send_file(json.dumps(data, indent=1).encode(), f"{name}.xcelform.json", "application/json")


@frappe.whitelist(methods=["POST"])
def import_format(content):
    """Create a format from an exported .json file and return its name."""
    if len(content or "") > MAX_IMPORT_SIZE:
        frappe.throw(_("The file is too large to be an XcelForm format."))
    try:
        data = json.loads(content)
    except ValueError:
        frappe.throw(_("This is not an XcelForm format file."))
    doctype = data.get("doctype") if isinstance(data, dict) else None
    if not data.get(MARKER) or doctype not in FIELDS:
        frappe.throw(_("This is not an XcelForm format file."))
    frappe.has_permission(doctype, "create", throw=True)

    doc = frappe.new_doc(doctype)
    fields = data.get("fields") or {}
    for field in FIELDS[doctype]:
        if field in fields:
            doc.set(field, fields[field])
    doc.name1 = _free_name(doctype, fields.get("name1") or _("Imported Format"))
    doc.is_default = 0  # the importing site decides its own default
    for mapping in data.get("mappings") or []:
        doc.append("mappings", {k: mapping.get(k) for k in ("sheet", "cell", "expression")})

    template = data.get("template")
    if template:
        try:
            raw = base64.b64decode(template.get("content") or "", validate=True)
        except Exception:
            frappe.throw(_("The template inside this file is damaged."))
        doc.template_file = save_private_file(raw, template.get("file_name") or "template.xlsx").file_url

    doc.insert()
    return doc.name


def _free_name(doctype, name):
    candidate, counter = name, 2
    while frappe.db.exists(doctype, candidate):
        candidate = f"{name} ({counter})"
        counter += 1
    return candidate
