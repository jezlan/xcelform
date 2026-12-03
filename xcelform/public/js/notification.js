frappe.ui.form.on("Notification", {
	setup(frm) {
		frm.set_query("xf_excel_format", () => ({
			filters: { doc_type: frm.doc.document_type, enable: 1 },
		}));
	},
});
