"""Install-time setup: custom fields on Frappe doctypes that XcelForm extends."""

from frappe.custom.doctype.custom_field.custom_field import create_custom_fields

CUSTOM_FIELDS = {
    "Notification": [
        {
            "fieldname": "xf_excel_format",
            "label": "Attach XcelForm Excel",
            "fieldtype": "Link",
            "options": "XF Excel Format",
            "insert_after": "attach_print",
            "description": "Also attach an Excel file built with this XcelForm format.",
        }
    ],
    "Auto Email Report": [
        {
            "fieldname": "xf_report_format",
            "label": "XcelForm Excel Format",
            "fieldtype": "Link",
            "options": "XF Report Excel Format",
            "insert_after": "format",
            "description": "Send the report as an Excel file built with this XcelForm format (Format is set to XLSX).",
        }
    ],
}


def after_install():
    create_custom_fields(CUSTOM_FIELDS, update=True)


def after_migrate():
    create_custom_fields(CUSTOM_FIELDS, update=True)
