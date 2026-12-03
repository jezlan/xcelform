# 🧩 Excel templates

[← Back to README](../README.md)

Design the file in Excel exactly as the client wants it, type placeholders into the cells, and upload it.
The uploaded file is never changed; every export fills a fresh copy.

## Placeholders

| Write this in a cell | You get |
|---|---|
| `{{ doc.grand_total }}` | The real value. Numbers and dates stay numbers and dates, using the cell's own number format |
| `Invoice {{ doc.name }} for {{ doc.customer }}` | Text mixed with values |
| `{{ items.qty }}` | The row repeats once per row of the `items` table |
| `{{ items\|length }}` or `{{ doc.items[0].item_code }}` | The whole table or one row of it, in a normal cell (no repeat) |
| `{{ frappe.db.get_value("Customer", doc.customer, "tax_id") }}` | A value from another document, just like in print formats |
| `{{ doc.posting_date.strftime("%d %b %Y") if doc.posting_date }}` | Any Jinja expression, in Frappe's safe Jinja sandbox |

A cell that names a field that doesn't exist is reported when you save, with the sheet and cell, so typos never reach a client.

## Repeating rows

Put `{{ items.<field> }}` cells in one row and that row repeats for every item.
Everything below moves down and stays correct:

- Formulas follow: `=SUM(D5:D5)` under a repeating row 5 becomes `=SUM(D5:D7)` for three items.
- Merged cells, row heights, conditional formatting, dropdowns, pictures and the print area move too.
- A table with no rows leaves one blank row.
- A row can repeat for one table only.

**Multi-row items.** Two neighbouring rows that both use `items`, such as an item line plus a description line, repeat together as one block. Formulas and merges inside the block are copied for each item.

## Pictures

```text
{{ image(doc.company_logo) }}
{{ image(frappe.db.get_value("Company", doc.company, "company_logo"), width=120) }}
```

The picture is placed at the cell and fitted to the cell, or to the merged range it sits in.
`width` and `height` (in pixels) are optional. Only files stored in your site (`/files/...` or `/private/files/...`) are used, and private files only when the user may open them. Links to other websites are ignored.

## Hiding rows

```text
{{ hide_row_if(not doc.discount_amount) }}
```

Put it in any cell of the row. When the condition is true the row is hidden in the exported file and in the preview. Great for "Discount" or "Shipping" lines that are often empty.

## File name

**File Name Pattern** sets the downloaded file's name, with the same placeholders:

```text
{{ doc.name }} - {{ doc.customer_name }}
```

`.xlsx` is added for you, and characters that aren't allowed in file names are removed.

## Post-process script

Need a chart or something placeholders can't do? A System Manager can add a **Post-process Script**. It runs after the template is filled, with the filled workbook in `wb`. See [Python script formats](script-formats.md).

## What isn't kept

openpyxl, the library that writes the file, can't keep these. You get a warning on save if your file has them:

- macros (`.xlsm` files are rejected; save as `.xlsx`)
- pivot tables, slicers, form controls, SmartArt
- shapes and text boxes (use a picture instead)
- threaded comments (they become plain notes)

Old `.xls` files are not supported. Templates can be up to 5 MB.

## Reports

Report formats use the same placeholders with report data:
`{{ data.<fieldname> }}` for the repeating report rows, plus `{{ filters.company }}`, `{{ total_row.amount }}` and `{{ report_name }}`.
See [Report export](report-export.md).
