// XcelForm Visual Mapper: click a cell of the uploaded template, pick a field, see a preview.
// Mappings are saved in the format's Cell Mappings table; the uploaded file is never changed.

frappe.provide("xcelform");

xcelform.VisualMapper = class VisualMapper {
	constructor(frm) {
		this.frm = frm;
		this.api = "xcelform.api.mapper";
		this.mappings = {};
		(frm.doc.mappings || []).forEach((m) => {
			this.mappings[this.key(m.sheet, m.cell)] = m.expression || "";
		});
		this.selected = null;
		this.sheet_index = 0;
		this.suggested = new Set();
	}

	key(sheet, cell) {
		return `${sheet}!${(cell || "").toUpperCase()}`;
	}

	async open() {
		frappe.dom.freeze(__("Opening the template..."));
		try {
			[this.grid, this.groups] = await Promise.all([
				frappe.xcall(`${this.api}.get_template_grid`, { format_name: this.frm.doc.name }),
				frappe.xcall(`${this.api}.get_field_options`, { doctype: this.frm.doc.doc_type }),
			]);
		} finally {
			frappe.dom.unfreeze();
		}
		this.tables = this.groups.filter((g) => g.table).map((g) => g.table);
		this.make_dialog();
		this.render_tabs();
		this.render_grid();
		this.render_side();
		this.dialog.show();
	}

	make_dialog() {
		this.dialog = new frappe.ui.Dialog({
			title: __("Visual Mapper: {0}", [this.frm.doc.name]),
			size: "extra-large",
			fields: [{ fieldtype: "HTML", fieldname: "body" }],
			primary_action_label: __("Save Mappings"),
			primary_action: () => this.save(),
			secondary_action_label: __("Preview"),
			secondary_action: () => this.preview(),
		});
		this.dialog.$wrapper.find(".modal-dialog").css({ "max-width": "96vw", width: "96vw" });

		const $body = $(this.dialog.fields_dict.body.wrapper).empty();
		$body.html(`
			<style>
				.xf-mapper { display: flex; flex-direction: column; gap: 8px; }
				.xf-toolbar { display: flex; flex-wrap: wrap; align-items: end; gap: 12px; }
				.xf-tabs .btn { margin-right: 4px; }
				.xf-main { display: flex; gap: 12px; min-height: 60vh; }
				.xf-grid-wrap { flex: 1; overflow: auto; max-height: 68vh; border: 1px solid var(--border-color); }
				.xf-grid { border-collapse: collapse; font-size: 12px; table-layout: fixed; }
				.xf-grid th { background: var(--subtle-fg); color: var(--text-muted); font-weight: 500;
					position: sticky; top: 0; z-index: 2; text-align: center; border: 1px solid var(--border-color); }
				.xf-grid th.xf-rowhead { position: sticky; left: 0; z-index: 1; min-width: 44px; }
				.xf-grid td { border: 1px solid #e3e6ea; padding: 2px 4px; height: 22px; overflow: hidden;
					white-space: nowrap; text-overflow: ellipsis; cursor: pointer; }
				.xf-grid td:hover { outline: 2px solid var(--blue-300); outline-offset: -2px; }
				.xf-grid td.xf-selected { outline: 2px solid var(--blue-600); outline-offset: -2px; }
				.xf-grid td.xf-has-ph { box-shadow: inset 3px 0 0 var(--blue-400); }
				.xf-grid td.xf-mapped { box-shadow: inset 3px 0 0 var(--green-500); }
				.xf-grid td.xf-suggested { box-shadow: inset 3px 0 0 var(--orange-500); background-image: linear-gradient(rgba(255,152,0,.08), rgba(255,152,0,.08)); }
				.xf-grid .xf-repeat { color: var(--green-600); font-size: 10px; display: block; }
				.xf-side { width: 340px; flex: none; display: flex; flex-direction: column; gap: 8px; }
				.xf-fields { overflow: auto; max-height: 34vh; border: 1px solid var(--border-color); border-radius: 6px; }
				.xf-group { font-weight: 600; padding: 6px 8px; background: var(--subtle-fg); position: sticky; top: 0; }
				.xf-group small { font-weight: 400; color: var(--text-muted); }
				.xf-field { padding: 4px 8px; cursor: pointer; display: flex; justify-content: space-between; gap: 6px; }
				.xf-field:hover { background: var(--blue-50); }
				.xf-field code { font-size: 10px; color: var(--text-muted); }
				.xf-legend span { margin-right: 10px; font-size: 11px; color: var(--text-muted); }
			</style>
			<div class="xf-mapper">
				<div class="xf-toolbar">
					<div class="xf-tabs"></div>
					<div class="xf-sample" style="min-width: 260px"></div>
					<button class="btn btn-sm btn-default xf-suggest" style="margin-bottom: 1rem">✨ ${__("Suggest from Sample")}</button>
					<div class="xf-legend">
						<span><b style="color: var(--blue-500)">▍</b> ${__("Placeholder in the file")}</span>
						<span><b style="color: var(--green-500)">▍</b> ${__("Mapped here")}</span>
						<span><b style="color: var(--orange-500)">▍</b> ${__("Suggested, please check")}</span>
						<span style="color: var(--green-600)">↻ ${__("Row repeats")}</span>
					</div>
				</div>
				<div class="xf-main">
					<div class="xf-grid-wrap"></div>
					<div class="xf-side"></div>
				</div>
			</div>`);
		this.$body = $body;

		$body.find(".xf-suggest").on("click", () => this.suggest());
		this.sample = frappe.ui.form.make_control({
			parent: $body.find(".xf-sample"),
			df: {
				fieldtype: "Link",
				options: this.frm.doc.doc_type,
				label: __("Sample {0} for Preview", [__(this.frm.doc.doc_type)]),
				fieldname: "sample",
			},
			render_input: true,
		});
	}

	sheet() {
		return this.grid.sheets[this.sheet_index];
	}

	render_tabs() {
		const $tabs = this.$body.find(".xf-tabs").empty();
		if (this.grid.sheets.length < 2) return;
		this.grid.sheets.forEach((sheet, i) => {
			$(`<button class="btn btn-xs ${i === this.sheet_index ? "btn-primary" : "btn-default"}"></button>`)
				.text(sheet.title)
				.on("click", () => {
					this.sheet_index = i;
					this.selected = null;
					this.render_tabs();
					this.render_grid();
					this.render_side();
				})
				.appendTo($tabs);
		});
	}

	content(cell) {
		const key = this.key(this.sheet().title, cell);
		if (key in this.mappings) return { text: this.mappings[key], mapped: true };
		const original = this.sheet().cells[cell];
		return { text: original ? original.v : "", mapped: false };
	}

	repeat_table(text) {
		// `items.qty` makes the row repeat; `doc.items[0]` or `items|length` do not.
		const re = /(?<![\w.])([A-Za-z_]\w*)\s*\.\s*\w/g;
		let match;
		while ((match = re.exec(text || ""))) {
			if (this.tables.includes(match[1])) return match[1];
		}
		return null;
	}

	row_tables(row, skip_cell) {
		const sheet = this.sheet();
		const tables = new Set();
		for (let c = 1; c <= sheet.max_column; c++) {
			if (this.col(c) + row === skip_cell) continue;
			const table = this.repeat_table(this.content(this.col(c) + row).text);
			if (table) tables.add(table);
		}
		return [...tables];
	}

	col(index) {
		let name = "";
		while (index > 0) {
			const rem = (index - 1) % 26;
			name = String.fromCharCode(65 + rem) + name;
			index = Math.floor((index - 1) / 26);
		}
		return name;
	}

	render_grid() {
		const sheet = this.sheet();
		const esc = frappe.utils.escape_html;
		const spans = {};
		const covered = new Set();
		sheet.merges.forEach(([r1, c1, r2, c2]) => {
			spans[`${r1}:${c1}`] = [r2 - r1 + 1, c2 - c1 + 1];
			for (let r = r1; r <= r2; r++)
				for (let c = c1; c <= c2; c++) if (r !== r1 || c !== c1) covered.add(`${r}:${c}`);
		});

		const max_row = Math.max(sheet.max_row + 3, 20);
		const max_col = Math.max(sheet.max_column + 1, 8);
		const parts = ['<table class="xf-grid"><thead><tr><th class="xf-rowhead"></th>'];
		for (let c = 1; c <= max_col; c++) {
			const letter = this.col(c);
			const width = Math.round(((sheet.widths[letter] || 8.43) * 7 + 5));
			parts.push(`<th style="width:${width}px; min-width:${width}px">${letter}</th>`);
		}
		parts.push("</tr></thead><tbody>");

		for (let r = 1; r <= max_row; r++) {
			const tables = this.row_tables(r);
			const repeat = tables.length ? `<span class="xf-repeat">↻ ${esc(tables.join(", "))}</span>` : "";
			parts.push(`<tr><th class="xf-rowhead">${r}${repeat}</th>`);
			for (let c = 1; c <= max_col; c++) {
				if (covered.has(`${r}:${c}`)) continue;
				const cell = this.col(c) + r;
				const original = sheet.cells[cell] || {};
				const { text, mapped } = this.content(cell);
				const [rowspan, colspan] = spans[`${r}:${c}`] || [1, 1];
				const suggested = this.suggested.has(this.key(sheet.title, cell));
				const classes = [
					suggested ? "xf-suggested" : mapped ? "xf-mapped" : text.includes("{{") ? "xf-has-ph" : "",
					this.selected === cell ? "xf-selected" : "",
				].join(" ");
				const style = [
					original.bg && original.bg !== "#FFFFFF" ? `background:${original.bg}` : "",
					original.fg ? `color:${original.fg}` : "",
					original.b ? "font-weight:600" : "",
					original.al ? `text-align:${original.al}` : "",
				].join(";");
				parts.push(
					`<td data-cell="${cell}" class="${classes}" style="${style}"` +
						(rowspan > 1 ? ` rowspan="${rowspan}"` : "") +
						(colspan > 1 ? ` colspan="${colspan}"` : "") +
						` title="${esc(cell + (text ? ": " + text : ""))}">${esc(text)}</td>`
				);
			}
			parts.push("</tr>");
		}
		parts.push("</tbody></table>");
		if (sheet.truncated) {
			parts.push(`<p class="text-muted small p-2">${__("Only the first 300 rows and 40 columns are shown.")}</p>`);
		}

		const $wrap = this.$body.find(".xf-grid-wrap");
		const scroll = [$wrap.scrollTop(), $wrap.scrollLeft()];
		$wrap.html(parts.join(""));
		$wrap.scrollTop(scroll[0]).scrollLeft(scroll[1]);
		$wrap.find("td[data-cell]").on("click", (e) => {
			this.selected = $(e.currentTarget).attr("data-cell");
			this.render_grid();
			this.render_side();
		});
	}

	render_side() {
		const $side = this.$body.find(".xf-side").empty();
		const esc = frappe.utils.escape_html;
		if (!this.selected) {
			$side.html(`<div class="text-muted">
				<p><b>${__("Click a cell in the template.")}</b></p>
				<p>${__("Then pick the field that should appear there. Fields from a child table, such as Items, make that row repeat once per item.")}</p>
				<p>${__("Pick a sample document above and click Preview to see the result. Click Save Mappings when you're done.")}</p>
			</div>`);
			return;
		}

		const sheet = this.sheet().title;
		const cell = this.selected;
		const { text, mapped } = this.content(cell);
		const original = (this.sheet().cells[cell] || {}).v || "";
		const row = parseInt(cell.replace(/^[A-Z]+/, ""), 10);

		$side.html(`
			<div><b>${esc(sheet)}!${esc(cell)}</b>
				${mapped ? `<span class="indicator-pill green">${__("Mapped")}</span>` : ""}</div>
			<div class="small text-muted">${__("In the uploaded file")}: ${original ? `<code>${esc(original)}</code>` : __("empty")}</div>
			<label class="control-label">${__("Cell content")}</label>
			<textarea class="form-control xf-content" rows="2"></textarea>
			<div class="small text-muted">${__("Pick a field below, or type text with {{ placeholders }}.")}</div>
			<div class="d-flex" style="gap: 6px">
				<button class="btn btn-xs btn-primary xf-apply">${__("Apply")}</button>
				<button class="btn btn-xs btn-default xf-reset" ${mapped ? "" : "disabled"}>${__("Use file's content")}</button>
			</div>
			<input class="form-control input-xs xf-search" placeholder="${__("Search fields...")}">
			<div class="xf-fields"></div>`);
		$side.find(".xf-content").val(text);

		const $fields = $side.find(".xf-fields");
		const render_fields = (query) => {
			query = (query || "").toLowerCase();
			const html = [];
			this.groups.forEach((group, gi) => {
				const items = group.fields
					.map((f, fi) => ({ ...f, fi }))
					.filter((f) => !query || f.label.toLowerCase().includes(query) || f.expression.toLowerCase().includes(query));
				if (!items.length) return;
				const note = group.table ? ` <small>${__("row repeats")}</small>` : "";
				html.push(`<div class="xf-group">${esc(group.label)}${note}</div>`);
				items.forEach((f) =>
					html.push(`<div class="xf-field" data-g="${gi}" data-f="${f.fi}">
						<span>${esc(f.label)}</span><code>${esc(f.expression)}</code></div>`)
				);
			});
			$fields.html(html.join("") || `<div class="text-muted p-2">${__("No matching fields")}</div>`);
			$fields.find(".xf-field").on("click", (e) => {
				const field = this.groups[$(e.currentTarget).data("g")].fields[$(e.currentTarget).data("f")];
				this.set(sheet, cell, row, `{{ ${field.expression} }}`);
			});
		};
		render_fields();
		$side.find(".xf-search").on("input", (e) => render_fields(e.target.value)).trigger("focus");
		$side.find(".xf-apply").on("click", () => this.set(sheet, cell, row, $side.find(".xf-content").val()));
		$side.find(".xf-reset").on("click", () => {
			delete this.mappings[this.key(sheet, cell)];
			this.render_grid();
			this.render_side();
		});
	}

	set(sheet, cell, row, text) {
		const table = this.repeat_table(text);
		const others = this.row_tables(row, cell).filter((t) => t !== table);
		if (table && others.length) {
			frappe.msgprint(
				__("Row {0} already repeats for {1}. A row can repeat for one table only, so put {2} fields in another row.", [
					row,
					others.join(", "),
					table,
				])
			);
			return;
		}
		const original = (this.sheet().cells[cell] || {}).v || "";
		const key = this.key(sheet, cell);
		this.suggested.delete(key);
		if (text === original) delete this.mappings[key];
		else this.mappings[key] = text;
		this.render_grid();
		this.render_side();
	}

	async suggest() {
		const sample_name = this.sample.get_value();
		if (!sample_name) {
			frappe.msgprint(
				__("Pick the {0} that the uploaded file was made from, then click Suggest from Sample.", [
					__(this.frm.doc.doc_type),
				])
			);
			return;
		}
		const result = await frappe.xcall(
			`${this.api}.suggest_from_sample`,
			{ format_name: this.frm.doc.name, sample_name },
			"GET",
			{ freeze: true, freeze_message: __("Comparing the file with {0}...", [sample_name]) }
		);
		let added = 0;
		result.mappings.forEach((m) => {
			const key = this.key(m.sheet, m.cell);
			if (key in this.mappings) return; // never overwrite the user's own mapping
			this.mappings[key] = m.expression;
			this.suggested.add(key);
			added++;
		});
		this.render_grid();
		this.render_side();

		const s = result.summary;
		const esc = frappe.utils.escape_html;
		const lines = [__("{0} cells mapped from {1}.", [s.mapped, esc(sample_name)])];
		Object.entries(s.repeating || {}).forEach(([table, rows]) =>
			lines.push(__("Rows repeating for {0}: {1}", [esc(table), esc(rows.join(", "))]))
		);
		if ((s.hidden || []).length) {
			lines.push(__("Extra sample rows hidden in the export: {0}", [esc(s.hidden.join(", "))]));
		}
		lines.push(
			added
				? __("Suggested cells are marked in orange. Check them, fix any that are wrong, then Save Mappings.")
				: __("Nothing new to suggest.")
		);
		frappe.msgprint({ title: __("Suggestions"), message: lines.join("<br>"), indicator: "green" });
	}

	mapping_rows() {
		return Object.entries(this.mappings).map(([key, expression]) => {
			const i = key.lastIndexOf("!");
			return { sheet: key.slice(0, i), cell: key.slice(i + 1), expression };
		});
	}

	preview() {
		const sample_name = this.sample.get_value();
		if (!sample_name) {
			frappe.msgprint(__("Pick a sample {0} first.", [__(this.frm.doc.doc_type)]));
			return;
		}
		frappe.call({
			method: `${this.api}.preview_mapping`,
			args: {
				format_name: this.frm.doc.name,
				sample_name,
				mappings: JSON.stringify(this.mapping_rows()),
			},
			freeze: true,
			freeze_message: __("Building preview..."),
			callback: (r) => {
				if (!r.message) return;
				// The server escapes every cell value before building this table.
				new frappe.ui.Dialog({
					title: __("Preview with {0}", [sample_name]),
					size: "extra-large",
					fields: [
						{
							fieldtype: "HTML",
							options: `<div style="overflow:auto; max-height:70vh;">${r.message.preview}</div>`,
						},
					],
				}).show();
			},
		});
	}

	save() {
		this.frm.clear_table("mappings");
		this.mapping_rows().forEach((m) => this.frm.add_child("mappings", m));
		this.frm.refresh_field("mappings");
		this.frm.save().then(() => this.dialog.hide());
	}
};
