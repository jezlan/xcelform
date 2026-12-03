"""Auto Email Report can send the report as an XcelForm file instead of a plain export."""

import frappe
from frappe import _
from frappe.email.doctype.auto_email_report.auto_email_report import AutoEmailReport

from xcelform.core.output import safe_file_name, workbook_bytes


class XcelFormAutoEmailReport(AutoEmailReport):
    def get_report_content(self):
        if not self.get("xf_report_format"):
            return super().get_report_content()

        from xcelform.api.report_export import build_report_workbook

        self.filters = frappe.parse_json(self.filters) if self.filters else {}
        if self.report_type != "Report Builder" and self.dynamic_date_filters_set():
            self.prepare_dynamic_filters()

        session_user = frappe.session.user
        if self.user and self.user != session_user:
            frappe.set_user(self.user)  # run the report with the permissions of its owner
        try:
            wb, file_name, report = build_report_workbook(self.report, dict(self.filters), self.xf_report_format)
        finally:
            if frappe.session.user != session_user:
                frappe.set_user(session_user)
        if not report.data and self.send_if_data:
            return None
        self._xf_file_name = file_name
        return workbook_bytes(wb).getvalue()

    def get_file_name(self):
        if self.get("xf_report_format"):
            return getattr(self, "_xf_file_name", None) or safe_file_name(f"{self.report}.xlsx")
        return super().get_file_name()


def validate_auto_email_report(doc, method=None):
    if not doc.get("xf_report_format"):
        return
    report = frappe.db.get_value("XF Report Excel Format", doc.xf_report_format, "report")
    if report != doc.report:
        frappe.throw(
            _("Excel Format {0} is for report {1}, but this Auto Email Report sends {2}.").format(
                frappe.bold(doc.xf_report_format), report, doc.report
            )
        )
    doc.format = "XLSX"
