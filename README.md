<p align="center">
  <img src="assets/xcelform_log_sqr.png" alt="XcelForm Logo" width="140"/>
</p>

<h1 align="center">📊 XcelForm</h1>

<p align="center">
  <b>Print formats, but for Excel.</b><br>
  Export any Frappe / ERPNext document or report into the <i>exact</i> Excel file your client asked for.
</p>

<p align="center">
  <img alt="Version" src="https://img.shields.io/badge/version-0.2.0-blue">
  <img alt="Frappe" src="https://img.shields.io/badge/Frappe-v16-0089FF">
  <img alt="License" src="https://img.shields.io/badge/license-MIT-green">
</p>

---

## 🤔 Why XcelForm?

Your client sends you *their* invoice sheet: their colours, their logo, their column order, their formulas.
ERPNext gives you a plain data export. Someone ends up copying values by hand every month.

**XcelForm fills the client's own file for you.** Upload it once, point at the fields, export forever.

```text
  Client's Excel file   ──►   XcelForm maps the cells   ──►   Every invoice, in their format ✨
```

---

## ✨ What it can do

| | Feature | In one line |
|---|---|---|
| 🧩 | **Excel templates** | Type `{{ doc.customer }}` in a cell and upload. Item rows repeat, formulas follow. |
| 🖱️ | **Visual Mapper** | No typing: click a cell, pick a field, preview with a real document. |
| 🪄 | **Smart Mapping** | Upload last month's *filled* invoice and XcelForm works out the mapping for you. |
| 🖼️ | **Logos and smart rows** | `image()` for pictures, `hide_row_if()` for empty lines, multi-row item blocks. |
| 📈 | **Report export** | Script, Query and Custom Reports, with the filters on screen. |
| 📦 | **Bulk export** | Tick 100 invoices in the list → one ZIP, or one workbook with a sheet each. |
| 🤖 | **Automation** | Attach on submit, attach to Notification emails, send with Auto Email Report. |
| 🔁 | **Share formats** | Move a format (with its template) to another site as one `.json` file. |
| 🔌 | **REST API** | Other systems can download the Excel file with an API key. |
| 🐍 | **Python when you need it** | Full openpyxl control in Frappe's safe sandbox, for System Managers. |

---

## 🚀 Quick start

```bash
bench get-app xcelform https://github.com/jezlan/xcelform.git
bench --site your-site install-app xcelform
```

Then, in two minutes:

1. Open **XF Excel Format → New**, pick a doctype such as *Sales Invoice*.
2. Click **Download Starter Template**, colour it in Excel, and upload it back.
3. Open any Sales Invoice → **XF Excel Export** → **Download**. 🎉

👉 Full walkthrough: **[Getting started](docs/getting-started.md)**

---

## 📚 Guides

| Guide | You'll learn |
|---|---|
| [Getting started](docs/getting-started.md) | Install, settings, your first export |
| [Excel templates](docs/templates.md) | Placeholders, repeating rows, images, hidden rows, file names |
| [Visual Mapper and Smart Mapping](docs/visual-mapper.md) | Point-and-click mapping, mapping from a filled sample, the designer role |
| [Report export](docs/report-export.md) | Excel files from reports, with filters and totals |
| [Bulk export and automation](docs/bulk-and-automation.md) | List view export, attach on submit, Notifications, Auto Email Report |
| [Sharing formats and REST API](docs/sharing-and-api.md) | `.json` import / export and the `xcelform.api.v1` endpoints |
| [Python script formats](docs/script-formats.md) | Build the sheet in code, sandbox rules, `xf` helpers |
| [Contributing](docs/contributing.md) | Run the tests, add a translation, send a pull request |

📝 What changed in each version: **[CHANGELOG](CHANGELOG.md)**

---

## 🧪 Status

XcelForm is young and moving fast. It works on **Frappe v16** and is covered by automated tests on every pull request.
Try it, break it, and [open an issue](https://github.com/jezlan/xcelform/issues). Feedback shapes what comes next.

## 🤝 Contributing

Pull requests are welcome, from typo fixes to new features. Start with the **[contributing guide](docs/contributing.md)**.

## 📄 License

MIT. See [license.txt](license.txt).
