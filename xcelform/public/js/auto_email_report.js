frappe.ui.form.on("Auto Email Report", {
	setup(frm) {
		frm.set_query("xf_report_format", () => ({
			filters: { report: frm.doc.report, enabled: 1 },
		}));
	},
	xf_report_format(frm) {
		if (frm.doc.xf_report_format) frm.set_value("format", "XLSX");
	},
});
