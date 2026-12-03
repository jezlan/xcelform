# 🐍 Python script formats

[← Back to README](../README.md)

Templates cover most needs. When you need full control (charts, dynamic columns, unusual layouts), a **System Manager** can build the sheet in Python.

## Turn on the sandbox

Scripts run in Frappe's safe sandbox, the same one Server Scripts use. Enable it once per server:

```bash
bench set-config -g server_script_enabled 1
```

## Write a script

Set **Format Type** to *Script* and fill in **Python Script**. The script receives a blank workbook in `wb` and must leave a workbook there.

```python
ws["A1"] = f"Invoice {doc.name}"
ws["A1"].font = Font(bold=True, size=14)

ws.append([])
ws.append(["Item", "Qty", "Amount"])
for item in doc.items:
    ws.append([item.item_name, item.qty, item.amount])

xf.autofit_columns(ws)
```

## What a script can use

| Name | What it is |
|---|---|
| `doc` | The document (document formats) |
| `report_name`, `filters`, `columns`, `data`, `total_row` | The report (report formats, see [Report export](report-export.md)) |
| `wb`, `ws` | The workbook and its active sheet |
| `Font`, `Alignment`, `Border`, `Side`, `PatternFill`, `Image`, `get_column_letter` | openpyxl helpers |
| `xf.write_table(ws, columns, data, start_row=1, start_col=1, total_row=None, header=True)` | A styled table with number and date formats; returns the next empty row |
| `xf.autofit_columns(ws)` | Sizes columns to their content |
| `frappe` | The safe `frappe` namespace, as in Server Scripts |

Imports are limited to `from openpyxl... import Name`.

## Post-process scripts

A Template format can also have a **Post-process Script**. It runs after the template is filled, with the filled workbook in `wb`, so you can add a chart or tweak something placeholders can't reach.

## Who can edit

Only **System Managers** can create Script formats or change any script. Users with the **XF Format Designer** role work with templates and the Visual Mapper only.
