// XcelForm: "XF Excel Export" in the list view's Actions menu, for the selected documents.

frappe.provide("xcelform.list_export");

xcelform.list_export = {
	API: "xcelform.api.bulk.export_documents",

	enabled_for(doctype) {
		return ((frappe.boot.xcelform || {}).doctypes || []).includes(doctype);
	},

	patch() {
		const ListView = frappe.views && frappe.views.ListView;
		if (!ListView || ListView.prototype.__xf_patched) return;
		ListView.prototype.__xf_patched = true;

		const get_items = ListView.prototype.get_actions_menu_items;
		ListView.prototype.get_actions_menu_items = function (...args) {
			const items = get_items.apply(this, args);
			if (xcelform.list_export.enabled_for(this.doctype)) {
				items.push({
					label: __("XF Excel Export"),
					action: () => xcelform.list_export.show_dialog(this),
					standard: false,
				});
			}
			return items;
		};
	},

	async show_dialog(listview) {
		const doctype = listview.doctype;
		const names = listview.get_checked_items(true);
		if (!names.length) {
			frappe.msgprint(__("Select the documents to export first."));
			return;
		}
		const formats = await frappe.xcall("xcelform.xcelform.hooks.xf_excel_utils.get_formats", { doctype });
		if (!formats.length) {
			frappe.msgprint(__("No enabled Excel format exists for {0}.", [__(doctype)]));
			return;
		}

		const dialog = new frappe.ui.Dialog({
			title: __("Export {0} {1} to Excel", [names.length, __(doctype)]),
			fields: [
				{
					fieldname: "excel_format",
					label: __("Excel Format"),
					fieldtype: "Select",
					options: formats.map((f) => f.name),
					default: formats[0].name,
					reqd: 1,
				},
				{
					fieldname: "mode",
					label: __("Output"),
					fieldtype: "Select",
					options: [
						{ value: "zip", label: __("One file per document (ZIP)") },
						{ value: "sheets", label: __("One workbook, one sheet per document") },
					],
					default: "zip",
					reqd: 1,
				},
				{
					fieldtype: "HTML",
					options: `<p class="text-muted small">${__(
						"Up to 50 documents download right away. Larger exports are built in the background and you get a notification with the file."
					)}</p>`,
				},
			],
			primary_action_label: __("Export"),
			primary_action: (values) => {
				dialog.hide();
				this.download(doctype, names, values.excel_format, values.mode);
			},
		});
		dialog.show();
	},

	download(doctype, names, excel_format, mode) {
		const body = new URLSearchParams({ doctype, names: JSON.stringify(names), excel_format, mode });
		frappe.dom.freeze(__("Preparing {0} files...", [names.length]));
		fetch(`/api/method/${this.API}`, {
			method: "POST",
			headers: { "X-Frappe-CSRF-Token": frappe.csrf_token, Accept: "application/json" },
			body,
		})
			.then(async (response) => {
				const type = response.headers.get("Content-Type") || "";
				if (response.ok && !type.includes("application/json")) {
					const header = response.headers.get("Content-Disposition") || "";
					const match = header.match(/filename\*=UTF-8''([^;]+)/i) || header.match(/filename="?([^";]+)"?/i);
					const file_name = match ? decodeURIComponent(match[1]) : `${doctype}.zip`;
					const url = URL.createObjectURL(await response.blob());
					const link = Object.assign(document.createElement("a"), { href: url, download: file_name });
					document.body.appendChild(link);
					link.click();
					link.remove();
					setTimeout(() => URL.revokeObjectURL(url), 1000);
					frappe.show_alert({ message: __("Excel export downloaded"), indicator: "green" });
					return;
				}
				const data = await response.json().catch(() => ({}));
				if (data.message && data.message.queued) {
					frappe.msgprint(
						__("Exporting {0} documents in the background. You'll get a notification with the file.", [
							data.message.count,
						])
					);
					return;
				}
				xcelform.report_export.show_server_error(data);
			})
			.catch(() => frappe.msgprint(__("Could not reach the server. Check your connection and try again.")))
			.finally(() => frappe.dom.unfreeze());
	},
};

// Patch as soon as the list view class exists, before the first list is opened.
xcelform.list_export.patch();
$(document).on("app_ready", () => xcelform.list_export.patch());
