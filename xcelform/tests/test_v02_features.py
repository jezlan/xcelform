# Copyright (c) 2026, Muhamed Jezlan and Contributors
# See license.txt
"""Phase 4 (smarter templates) and Phase 5 (bulk, automation, sharing, API)."""

import json
import os
import zipfile
from io import BytesIO
from unittest.mock import patch

import frappe
from openpyxl import Workbook, load_workbook

try:
    from frappe.tests import IntegrationTestCase
except ImportError:  # Frappe v15
    from frappe.tests.utils import FrappeTestCase as IntegrationTestCase

from xcelform.core.preview import generate_excel_preview
from xcelform.core.suggest import suggest_mappings
from xcelform.core.template import fill_template

FORMAT = "_Test XF v02 Format"
TEMPLATE_FILE = "_test_xf_v02_template.xlsx"
LOGO_FILE = "_test_xf_v02_logo.png"


def save(wb):
    output = BytesIO()
    wb.save(output)
    return output.getvalue()


def png():
    from PIL import Image

    output = BytesIO()
    Image.new("RGB", (200, 100), "blue").save(output, format="PNG")
    return output.getvalue()


def contact_template():
    wb = Workbook()
    ws = wb.active
    ws.title = "Card"
    ws["A1"] = "{{ doc.first_name }}"
    ws["A3"], ws["B3"] = "{{ email_ids.idx }}", "{{ email_ids.email_id }}"
    ws["A4"] = "Total {{ email_ids|length }}"
    return wb


class XcelFormTestCase(IntegrationTestCase):
    def setUp(self):
        frappe.set_user("Administrator")
        self.contacts = [
            frappe.get_doc(
                {
                    "doctype": "Contact",
                    "first_name": f"_Test XF {label}",
                    "email_ids": [{"email_id": f"{label}1@example.com"}, {"email_id": f"{label}2@example.com"}],
                }
            ).insert()
            for label in ("Alpha", "Beta")
        ]

    def tearDown(self):
        frappe.set_user("Administrator")
        frappe.db.rollback()
        for folder in ("private", "public"):
            for name in os.listdir(frappe.get_site_path(folder, "files")):
                if "_test_xf_v02" in name or name.startswith(("XF_Excel_Contact", "Contact (")):
                    os.remove(frappe.get_site_path(folder, "files", name))

    def make_format(self, wb=None, **kwargs):
        file_doc = frappe.get_doc(
            {"doctype": "File", "file_name": TEMPLATE_FILE, "is_private": 1, "content": save(wb or contact_template())}
        ).insert()
        return frappe.get_doc(
            {
                "doctype": "XF Excel Format",
                "name1": FORMAT,
                "doc_type": "Contact",
                "enable": 1,
                "format_type": "Template",
                "template_file": file_doc.file_url,
                **kwargs,
            }
        ).insert()


class TestSmarterTemplates(XcelFormTestCase):
    def test_neighbouring_rows_repeat_as_one_block(self):
        wb = Workbook()
        ws = wb.active
        ws["A1"], ws["B1"] = "{{ items.item_name }}", "{{ items.qty }}"
        ws["A2"], ws["B2"] = "{{ items.description }}", "=B1*2"
        ws.merge_cells("C2:D2")
        ws["A3"], ws["B3"] = "Total", "=SUM(B1:B2)"
        items = [frappe._dict(item_name=f"Item {i}", qty=i, description=f"About {i}") for i in (1, 2, 3)]

        ws = load_workbook(BytesIO(save(fill_template(save(wb), {"doc": {}}, {"items": items})))).active
        self.assertEqual(
            [[c.value for c in row] for row in ws["A1:B7"]],
            [
                ["Item 1", 1], ["About 1", "=B1*2"],
                ["Item 2", 2], ["About 2", "=B3*2"],
                ["Item 3", 3], ["About 3", "=B5*2"],
                ["Total", "=SUM(B1:B6)"],
            ],
        )  # fmt: skip
        self.assertEqual({str(r) for r in ws.merged_cells.ranges}, {"C2:D2", "C4:D4", "C6:D6"})

    def test_hide_row_if_hides_rows_in_file_and_preview(self):
        wb = Workbook()
        ws = wb.active
        ws["A1"], ws["B1"] = "Discount", "{{ hide_row_if(not doc.discount) }}"
        ws["A2"], ws["B2"] = "Total", "{{ doc.total }}"
        filled = fill_template(save(wb), {"doc": frappe._dict(discount=0, total=10)})

        self.assertTrue(filled.active.row_dimensions[1].hidden)
        self.assertIsNone(filled.active["B1"].value)
        html = generate_excel_preview(BytesIO(save(filled)))
        self.assertNotIn("Discount", html)
        self.assertIn("Total", html)

    def test_image_is_placed_and_fitted_to_the_cell(self):
        logo = frappe.get_doc({"doctype": "File", "file_name": LOGO_FILE, "is_private": 0, "content": png()}).insert()
        wb = Workbook()
        ws = wb.active
        ws["B2"], ws["B5"] = "{{ image(doc.logo) }}", "{{ image(doc.missing) }}"
        ws.merge_cells("B2:C3")
        filled = fill_template(save(wb), {"doc": frappe._dict(logo=logo.file_url, missing=None)})

        images = filled.active._images
        self.assertEqual(len(images), 1)
        self.assertEqual(images[0].anchor, "B2")
        self.assertLessEqual(images[0].width, (8.43 * 7 + 5) * 2 + 1)
        self.assertEqual(images[0].width, images[0].height * 2)  # aspect ratio kept
        load_workbook(BytesIO(save(filled)))  # still a valid file

    def test_images_outside_the_site_are_ignored(self):
        wb = Workbook()
        wb.active["A1"] = "{{ image('https://example.com/logo.png') }}{{ image('/etc/passwd') }}"
        wb.active["A2"] = "{{ image('/etc/passwd') }}"
        filled = fill_template(save(wb), {"doc": {}})
        self.assertEqual(filled.active._images, [])

    def test_mapping_is_suggested_from_a_filled_sample(self):
        contact = self.contacts[0]
        wb = Workbook()
        ws = wb.active
        ws["A1"], ws["B1"] = "First Name", contact.first_name
        ws["A3"], ws["B3"] = "#", "Email"
        for i, row in enumerate(contact.email_ids, start=4):
            ws[f"A{i}"], ws[f"B{i}"], ws[f"C{i}"] = row.idx, row.email_id, "No"
        ws["A6"], ws["B6"] = "Status", contact.status

        mappings, summary = suggest_mappings(wb, contact)
        got = {m["cell"]: m["expression"] for m in mappings}
        self.assertEqual(got["B1"], "{{ doc.first_name }}")
        self.assertEqual(got["B6"], "{{ doc.status }}")
        self.assertEqual(got["B4"], "{{ email_ids.email_id }}")
        self.assertEqual(got["A4"], "{{ email_ids.idx }}")
        self.assertEqual(got["A5"], "{{ hide_row_if(true) }}")
        self.assertNotIn("A1", got)  # labels stay labels
        self.assertEqual(summary.repeating, {"email_ids": ["Sheet!4"]})

        # The suggestion turns the sample back into a working template.
        filled = fill_template(save(wb), {"doc": contact}, {"email_ids": contact.email_ids}, mappings).active
        self.assertEqual([filled["B4"].value, filled["B5"].value], ["Alpha1@example.com", "Alpha2@example.com"])
        self.assertTrue(filled.row_dimensions[6].hidden)


class TestBulkAndAutomation(XcelFormTestCase):
    def export(self, mode, names=None):
        from xcelform.api.bulk import export_documents

        frappe.local.response = frappe._dict()
        result = export_documents("Contact", json.dumps(names or [c.name for c in self.contacts]), FORMAT, mode)
        return result, frappe.local.response

    def test_bulk_zip_has_one_file_per_document(self):
        self.make_format(file_name_pattern="{{ doc.first_name }}")
        _result, response = self.export("zip")
        archive = zipfile.ZipFile(BytesIO(response.filecontent))
        self.assertEqual(sorted(archive.namelist()), ["_Test XF Alpha.xlsx", "_Test XF Beta.xlsx"])
        ws = load_workbook(BytesIO(archive.read("_Test XF Beta.xlsx"))).active
        self.assertEqual(ws["B4"].value, "Beta2@example.com")

    def test_bulk_sheets_has_one_sheet_per_document(self):
        self.make_format()
        _result, response = self.export("sheets")
        wb = load_workbook(BytesIO(response.filecontent))
        self.assertEqual(wb.sheetnames, [c.name[:31] for c in self.contacts])
        self.assertEqual([ws["A1"].value for ws in wb.worksheets], ["_Test XF Alpha", "_Test XF Beta"])
        self.assertEqual(wb.worksheets[1]["B3"].value, "Beta1@example.com")

    def test_bulk_checks_each_document(self):
        self.make_format()
        frappe.set_user("Guest")
        with self.assertRaises(frappe.PermissionError):
            self.export("zip")

    def test_large_bulk_exports_run_in_the_background(self):
        from xcelform.api import bulk

        self.make_format()
        with patch.object(bulk, "MAX_SYNC_DOCUMENTS", 1), patch("frappe.enqueue") as enqueue:
            result, _response = self.export("zip")
        self.assertEqual(result, {"queued": True, "count": 2})
        kwargs = enqueue.call_args.kwargs

        with patch("frappe.publish_realtime"):
            bulk.build_in_background(kwargs["doctype"], kwargs["names"], kwargs["excel_format"], kwargs["mode"], kwargs["user"])
        log = frappe.get_last_doc("Notification Log", filters={"for_user": "Administrator"})
        self.assertIn("is ready", log.subject)
        self.assertEqual(log.document_type, "File")

    def test_attach_on_submit(self):
        from xcelform.integrations.submit import attach_on_submit

        self.make_format(attach_on_submit=1)
        attach_on_submit(self.contacts[0])
        files = frappe.get_all("File", filters={"attached_to_doctype": "Contact", "attached_to_name": self.contacts[0].name})
        self.assertEqual(len(files), 1)

        attach_on_submit(frappe._dict(doctype="ToDo", name="x"))  # no format for ToDo: nothing happens
        self.assertIn("xcelform.integrations.submit.attach_on_submit", frappe.get_hooks("doc_events")["*"]["on_submit"])

    def test_failed_attach_does_not_block_submission(self):
        from xcelform.integrations.submit import attach_on_submit

        self.make_format(attach_on_submit=1)
        with patch("xcelform.xcelform.hooks.xf_excel_utils.build_document_workbook", side_effect=ValueError("boom")), patch(
            "frappe.log_error"
        ) as log_error:
            attach_on_submit(self.contacts[0])
        log_error.assert_called_once()

    def test_notification_attaches_the_excel_file(self):
        from xcelform.integrations.notification import validate_notification

        self.make_format()
        notification = frappe.new_doc("Notification")
        notification.update({"document_type": "Contact", "xf_excel_format": FORMAT})
        attachments = notification.get_attachment(self.contacts[0])
        self.assertTrue(attachments[0]["file_url"].startswith("/private/files/XF_Excel_Contact"))

        notification.document_type = "ToDo"
        with self.assertRaises(frappe.ValidationError):
            validate_notification(notification)

    def test_auto_email_report_sends_the_xcelform_file(self):
        frappe.get_doc(
            {
                "doctype": "Report", "report_name": "_Test XF v02 Report", "ref_doctype": "ToDo",
                "report_type": "Query Report", "is_standard": "No", "module": "Desk",
                "query": "select name as `ID:Link/ToDo:120` from `tabToDo` limit 3",
            }
        ).insert()  # fmt: skip
        with patch("frappe.utils.safe_exec.is_safe_exec_enabled", return_value=True):
            frappe.get_doc(
                {
                    "doctype": "XF Report Excel Format", "name1": "_Test XF v02 Report Format",
                    "report": "_Test XF v02 Report", "enabled": 1, "format_type": "Script",
                    "python_script": "ws['A1'] = report_name",
                }
            ).insert()  # fmt: skip
            report = frappe.new_doc("Auto Email Report")
            report.update(
                {"report": "_Test XF v02 Report", "report_type": "Query Report", "user": "Administrator",
                 "filters": "{}", "format": "XLSX", "xf_report_format": "_Test XF v02 Report Format",
                 "send_if_data": 0}
            )  # fmt: skip
            content = report.get_report_content()
        self.assertEqual(load_workbook(BytesIO(content)).active["A1"].value, "_Test XF v02 Report")
        self.assertTrue(report.get_file_name().endswith(".xlsx"))


class TestSharingAndApi(XcelFormTestCase):
    def test_format_round_trips_through_json(self):
        from xcelform.api.format_io import export_format, import_format

        self.make_format(
            file_name_pattern="{{ doc.name }}",
            mappings=[{"sheet": "Card", "cell": "A4", "expression": "Emails: {{ email_ids|length }}"}],
        )
        frappe.local.response = frappe._dict()
        export_format("XF Excel Format", FORMAT)
        data = json.loads(frappe.local.response.filecontent)
        self.assertEqual(data["fields"]["doc_type"], "Contact")

        name = import_format(frappe.local.response.filecontent.decode())
        imported = frappe.get_doc("XF Excel Format", name)
        self.assertEqual(name, f"{FORMAT} (2)")
        self.assertEqual((imported.file_name_pattern, len(imported.mappings)), ("{{ doc.name }}", 1))
        self.assertTrue(imported.template_file.startswith("/private/files/"))  # same content, so Frappe may reuse the file

        with self.assertRaises(frappe.ValidationError):
            import_format('{"doctype": "User"}')

    def test_rest_endpoints(self):
        from xcelform.api import v1

        self.make_format()
        self.assertEqual([f.name for f in v1.formats(doctype="Contact")], [FORMAT])
        frappe.local.response = frappe._dict()
        v1.document("Contact", self.contacts[0].name, FORMAT)
        self.assertEqual(load_workbook(BytesIO(frappe.local.response.filecontent)).active["A1"].value, "_Test XF Alpha")

    def test_export_dialog_lists_formats_for_readers_only(self):
        from xcelform.xcelform.hooks.xf_excel_utils import get_formats

        self.make_format()
        self.assertEqual([f.name for f in get_formats("Contact")], [FORMAT])
        frappe.set_user("Guest")
        self.assertEqual(get_formats("Contact"), [])
