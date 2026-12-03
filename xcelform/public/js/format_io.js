// Export a format to a .json file, and import one from the list view.
frappe.provide("xcelform.format_io");

xcelform.format_io = {
	add_export(frm) {
		if (frm.is_new()) return;
		frm.page.add_menu_item(__("Export as .json"), () => {
			const params = new URLSearchParams({ doctype: frm.doctype, name: frm.doc.name });
			window.open(`/api/method/xcelform.api.format_io.export_format?${params}`);
		});
	},

	add_import(listview) {
		listview.page.add_inner_button(__("Import Format"), () => {
			new frappe.ui.FileUploader({
				allow_multiple: false,
				as_dataurl: true,
				restrictions: { allowed_file_types: [".json"] },
				on_success: (file) => {
					const base64 = (file.dataurl || "").split(",")[1] || "";
					const bytes = Uint8Array.from(atob(base64), (c) => c.charCodeAt(0));
					const content = new TextDecoder().decode(bytes);
					frappe
						.xcall("xcelform.api.format_io.import_format", { content }, "POST", {
							freeze: true,
							freeze_message: __("Importing..."),
						})
						.then((name) => frappe.set_route("Form", listview.doctype, name));
				},
			});
		});
	},
};
