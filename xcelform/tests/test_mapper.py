# Copyright (c) 2026, Muhamed Jezlan and Contributors
# See license.txt

import os
from io import BytesIO
from unittest.mock import patch

import frappe
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

try:
    from frappe.tests import IntegrationTestCase
except ImportError:  # Frappe v15
    from frappe.tests.utils import FrappeTestCase as IntegrationTestCase

from xcelform.api.mapper import get_field_options, get_template_grid, preview_mapping
from xcelform.core.template import fill_template
from xcelform.xcelform.hooks.xf_excel_utils import export_to_xf_excel

FORMAT_NAME = "_Test XF Mapper Format"
TEMPLATE_FILE = "_test_xf_mapper_template.xlsx"
DESIGNER = "_test_xf_designer@example.com"


def client_file():
    """A client's file with no placeholders at all, as it usually arrives."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Card"
    ws["A1"] = "CONTACT CARD"
    ws["A1"].font = Font(bold=True)
    ws["A1"].fill = PatternFill("solid", start_color="FFD54F")
    ws.merge_cells("A1:C1")
    ws["A2"], ws["B2"] = "Name", "John Sample"
    ws["A4"], ws["B4"] = "#", "Email"
    ws["A5"], ws["B5"] = 1, "john@sample.com"
    ws["A6"], ws["B6"] = "Count", "=COUNTA(B5:B5)"
    output = BytesIO()
    wb.save(output)
    return output.getvalue()


MAPPINGS = [
    {"sheet": "Card", "cell": "B2", "expression": "{{ doc.first_name }} {{ doc.last_name }}"},
    {"sheet": "Card", "cell": "A5", "expression": "{{ email_ids.idx }}"},
    {"sheet": "Card", "cell": "b5", "expression": "{{ email_ids.email_id }}"},
]


class TestVisualMapper(IntegrationTestCase):
    def setUp(self):
        frappe.set_user("Administrator")
        self.contact = frappe.get_doc(
            {
                "doctype": "Contact",
                "first_name": "_Test XF",
                "last_name": "Mapper",
                "email_ids": [{"email_id": "one@example.com"}, {"email_id": "two@example.com"}],
            }
        ).insert()
        self.file = frappe.get_doc(
            {"doctype": "File", "file_name": TEMPLATE_FILE, "is_private": 1, "content": client_file()}
        ).insert()

    def tearDown(self):
        frappe.set_user("Administrator")
        frappe.db.rollback()
        for folder in ("private", "public"):
            path = frappe.get_site_path(folder, "files", TEMPLATE_FILE)
            if os.path.exists(path):
                os.remove(path)

    def make_format(self, mappings=(), **kwargs):
        return frappe.get_doc(
            {
                "doctype": "XF Excel Format",
                "name1": FORMAT_NAME,
                "doc_type": "Contact",
                "enable": 1,
                "format_type": "Template",
                "template_file": self.file.file_url,
                "mappings": list(mappings),
                **kwargs,
            }
        ).insert()

    def download(self):
        frappe.local.response = frappe._dict()
        export_to_xf_excel("Contact", self.contact.name, FORMAT_NAME, download=1)
        return load_workbook(BytesIO(frappe.local.response.filecontent)).active

    def test_grid_shows_cells_styles_and_merges(self):
        self.make_format()
        sheet = get_template_grid(FORMAT_NAME)["sheets"][0]

        self.assertEqual(sheet["title"], "Card")
        self.assertEqual(sheet["cells"]["A1"], {"v": "CONTACT CARD", "b": 1, "bg": "#FFD54F"})
        self.assertEqual(sheet["cells"]["B6"]["v"], "=COUNTA(B5:B5)")
        self.assertEqual(sheet["merges"], [[1, 1, 1, 3]])
        self.assertNotIn("B1", sheet["cells"])  # covered by the merge

    def test_field_options_include_child_tables(self):
        groups = get_field_options("Contact")
        expressions = {f["expression"] for g in groups for f in g["fields"]}

        self.assertIsNone(groups[0]["table"])
        self.assertIn("email_ids", [g["table"] for g in groups])
        self.assertTrue({"doc.first_name", "doc.name", "email_ids.email_id", "email_ids.idx", "email_ids|length"} <= expressions)
        self.assertFalse(any(e.startswith("doc.email_ids") for e in expressions))  # tables are groups, not fields

    def test_preview_uses_unsaved_mappings(self):
        self.make_format()
        html = preview_mapping(FORMAT_NAME, self.contact.name, frappe.as_json(MAPPINGS))["preview"]
        self.assertIn("_Test XF Mapper", html)
        self.assertIn("two@example.com", html)
        self.assertNotIn("john@sample.com", html)

    def test_saved_mappings_fill_the_untouched_client_file(self):
        self.make_format(MAPPINGS)
        ws = self.download()
        self.assertEqual(
            [[c.value for c in row] for row in ws["A1:B7"]],
            [
                ["CONTACT CARD", None],
                ["Name", "_Test XF Mapper"],
                [None, None],
                ["#", "Email"],
                [1, "one@example.com"],
                [2, "two@example.com"],
                ["Count", "=COUNTA(B5:B6)"],
            ],
        )

    def test_mapping_wins_over_a_typed_placeholder_and_warns(self):
        wb = load_workbook(BytesIO(client_file()))
        wb.active["B2"] = "{{ doc.last_name }}"
        content = BytesIO()
        wb.save(content)
        ws = fill_template(content.getvalue(), {"doc": self.contact}, {}, [MAPPINGS[0]]).active
        self.assertEqual(ws["B2"].value, "_Test XF Mapper")

        self.file.delete()
        self.file = frappe.get_doc(
            {"doctype": "File", "file_name": TEMPLATE_FILE, "is_private": 1, "content": content.getvalue()}
        ).insert()
        frappe.clear_messages()
        self.make_format([MAPPINGS[0]])
        self.assertIn("Card!B2", str(frappe.message_log))

    def test_bad_mappings_are_rejected_on_save(self):
        bad = [
            {"sheet": "Nope", "cell": "A1", "expression": "x"},
            {"sheet": "Card", "cell": "1A", "expression": "x"},
            {"sheet": "Card", "cell": "B1", "expression": "x"},  # inside the A1:C1 merge
            {"sheet": "Card", "cell": "A5", "expression": "{{ email_ids.email_id }} {{ links.link_name }}"},
        ]
        for mapping in bad:
            with self.subTest(mapping=mapping), self.assertRaises(frappe.ValidationError):
                self.make_format([mapping])

    def test_mapper_needs_write_access(self):
        self.make_format()
        frappe.set_user("Guest")
        with self.assertRaises(frappe.PermissionError):
            get_template_grid(FORMAT_NAME)
        with self.assertRaises(frappe.PermissionError):
            get_field_options("Contact")


class TestFormatDesignerRole(IntegrationTestCase):
    def setUp(self):
        frappe.set_user("Administrator")
        self.file = frappe.get_doc(
            {"doctype": "File", "file_name": TEMPLATE_FILE, "is_private": 1, "content": client_file()}
        ).insert()
        user = frappe.get_doc(
            {"doctype": "User", "email": DESIGNER, "first_name": "Designer", "send_welcome_email": 0}
        ).insert()
        user.add_roles("XF Format Designer")
        frappe.set_user(DESIGNER)

    def tearDown(self):
        frappe.set_user("Administrator")
        frappe.db.rollback()
        path = frappe.get_site_path("private", "files", TEMPLATE_FILE)
        if os.path.exists(path):
            os.remove(path)

    def make_format(self, **kwargs):
        return frappe.get_doc(
            {
                "doctype": "XF Excel Format",
                "name1": FORMAT_NAME,
                "doc_type": "Contact",
                "enable": 1,
                "format_type": "Template",
                "template_file": self.file.file_url,
                **kwargs,
            }
        ).insert()

    def test_designer_can_build_template_formats(self):
        fmt = self.make_format(mappings=MAPPINGS[:1])
        self.assertEqual(fmt.owner, DESIGNER)
        self.assertEqual(len(get_template_grid(FORMAT_NAME)["sheets"]), 1)

    def test_designer_cannot_write_python(self):
        with self.assertRaises(frappe.PermissionError):
            self.make_format(format_type="Script", python_script="ws['A1'] = 1")
        with patch("frappe.utils.safe_exec.is_safe_exec_enabled", return_value=True), self.assertRaises(frappe.PermissionError):
            self.make_format(post_process_script="ws['A1'] = 1")
