// Copyright (c) 2025, Muhamed Jezlan and contributors
// For license information, please see license.txt

frappe.ui.form.on("XF Excel Format", {
	setup(frm) {
		frm.set_query("doc_type", () => ({ filters: { istable: 0, issingle: 0 } }));
	},

	refresh(frm) {
		const field = frm.get_field("template_file");
		if (field) {
			field.df.options = { restrictions: { allowed_file_types: [".xlsx"] } };
		}
		if (!frappe.user.has_role("System Manager")) {
			// XF Format Designers build templates; Python formats stay with System Managers.
			frm.set_df_property("format_type", "options", ["Template"]);
			frm.set_df_property("post_process_script", "read_only", 1);
		}
		frappe.require("/assets/xcelform/js/format_io.js", () => xcelform.format_io.add_export(frm));
		frm.events.add_starter_button(frm);
		frm.events.add_mapper_button(frm);
	},

	doc_type(frm) {
		frm.events.add_starter_button(frm);
	},

	add_starter_button(frm) {
		const label = __("Download Starter Template");
		frm.remove_custom_button(label);
		if (!frm.doc.doc_type) return;
		frm.add_custom_button(label, () => {
			const params = new URLSearchParams({ doctype: frm.doc.doc_type });
			window.open(`/api/method/xcelform.xcelform.hooks.xf_excel_utils.download_starter_template?${params}`);
		});
	},

	add_mapper_button(frm) {
		const label = __("Visual Mapper");
		frm.remove_custom_button(label);
		if (frm.is_new() || frm.doc.format_type !== "Template" || !frm.doc.template_file) return;
		const button = frm.add_custom_button(label, () => {
			if (frm.is_dirty()) {
				frappe.msgprint(__("Save the format first, then open the Visual Mapper."));
				return;
			}
			frappe.require("/assets/xcelform/js/visual_mapper.js", () => {
				new xcelform.VisualMapper(frm).open();
			});
		});
		button.removeClass("btn-default").addClass("btn-primary");
	},
});
