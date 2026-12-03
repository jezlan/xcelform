frappe.listview_settings["XF Report Excel Format"] = {
	onload(listview) {
		frappe.require("/assets/xcelform/js/format_io.js", () => xcelform.format_io.add_import(listview));
	},
};
