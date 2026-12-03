# 🚀 Getting started

[← Back to README](../README.md)

## 1. Install

```bash
bench get-app xcelform https://github.com/jezlan/xcelform.git
bench --site your-site install-app xcelform
```

Template formats (the no-code kind) need nothing else.
If you also want [Python script formats](script-formats.md), turn on Frappe's script sandbox once:

```bash
bench set-config -g server_script_enabled 1
```

## 2. Show the export button on a doctype

1. Open **XF Settings**.
2. Add the doctype, for example *Sales Invoice*, to **Allowed Doctypes**.
3. Save, then reload the page.

The document form now shows an **XF Excel Export** button.
The list view's **Actions → XF Excel Export** appears on these doctypes and on any doctype that has an enabled format.

## 3. Make your first format

1. Open **XF Excel Format → New**.
2. Give it a **Name**, pick the **Doctype**, tick **Enable** and keep **Format Type** = *Template*.
3. Click **Download Starter Template**. You get an `.xlsx` with the doctype's fields and child tables already in place.
4. Open it in Excel or LibreOffice, add colours, a logo, your own layout. Keep the `{{ ... }}` bits.
5. Upload it in **Excel Template (.xlsx)** and **Save**. XcelForm tells you how many placeholders it found and warns you about anything it can't keep.

Prefer clicking to typing? Upload the client's file as it is and use the [Visual Mapper](visual-mapper.md).

## 4. Export

1. Open any document of that doctype.
2. Click **XF Excel Export** and pick the format (the one marked **Is Default** is chosen first).
3. Tick **Download Excel**, **Attach to Document**, or both, and click **Export**.
   **Preview** shows the sheet in the browser first.

That's it. Next: learn what you can type in a cell in **[Excel templates](templates.md)**.
