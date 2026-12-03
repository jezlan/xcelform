# 📈 Report export

[← Back to README](../README.md)

Export **Script Reports, Query Reports and Custom Reports** with your own Excel layout, using the filters set on screen.

## Set up

1. Open **XF Report Excel Format → New**.
2. Pick the **Report** and tick **Default for this Report** if you like.
3. Choose a **Format Type**:
   - **Template**: upload an `.xlsx` with placeholders such as `{{ data.amount }}`.
   - **Script**: write Python. A working script is filled in for you.
4. Save.

## Export

1. Open the report and set the filters.
2. In the report's **⋯** menu, choose **XF Excel Export**.
3. Click **Preview** to check it, or **Download** for the `.xlsx` file.

The menu item only appears on reports that have an enabled format, and only for users who can open the report.

## What a template or script can use

| Name | What it is |
|---|---|
| `report_name`, `filters` | The report and the filter values on screen |
| `columns` | List of dicts with `fieldname`, `label`, `fieldtype`, `options`, `width` |
| `data` | Rows as dicts keyed by fieldname (the total row is removed) |
| `total_row` | The report's total row as a dict, or `None` |

In a template, `{{ data.<fieldname> }}` repeats once per report row.
In a script, the `xf` helpers write a styled table for you:

```python
ws["A1"] = report_name
ws["A1"].font = Font(bold=True, size=14)
xf.write_table(ws, columns, data, start_row=3, total_row=total_row)
xf.autofit_columns(ws)
```

More on scripts in [Python script formats](script-formats.md).

## Good to know

- Reports set to run in the background (prepared reports) export the last result generated with the same filters. Generate the report first, then export.
- To email a report on a schedule in your format, see [Auto Email Report](bulk-and-automation.md#auto-email-report).
- Reports with columns that change with the filters (one column per month, say) work with Script formats. Template formats repeat rows, not columns.
