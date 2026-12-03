# 🖱️ Visual Mapper and 🪄 Smart Mapping

[← Back to README](../README.md)

No placeholders to type. Upload the client's file exactly as it is and map it by clicking.

## Visual Mapper

1. Save a Template format with the client's `.xlsx` as the **Excel Template**.
2. Click **Visual Mapper**. The file is drawn as a grid, with its colours and merged cells.
3. Click a cell, then pick a field from the list on the right (you can search).
   Fields under a child table, such as **Items**, make that row repeat once per item. The row is marked ↻.
4. Want something custom? Type any [placeholder](templates.md) into the box and click **Apply**.
5. Pick a sample document at the top and click **Preview** to see the real result.
6. Click **Save Mappings**.

Mappings are stored in the format's **Cell Mappings** table and laid over the uploaded file, which never changes.
A mapping replaces anything typed into that cell of the file.

## Smart Mapping from a filled sample

Clients rarely send a blank template. They send last month's invoice, already filled in.
XcelForm can read that and work out the mapping for you.

1. Upload the filled file as the template of a new Template format and save.
2. Open **Visual Mapper** and pick, as the sample, **the document the file was made from**.
3. Click **✨ Suggest from Sample**.

XcelForm compares every cell with that document:

| In the file | Becomes |
|---|---|
| `Al Noor Trading` | `{{ doc.customer_name }}` |
| `12,450.00` | `{{ doc.grand_total }}` |
| The first item row | The repeating `items` row |
| Extra sample item rows | Hidden, so they never show old data |

Suggested cells are marked orange and never overwrite mappings you made yourself.
Check them, try **Preview** with a *different* document, then **Save Mappings**.

Tips for good suggestions:

- Use a sample with values that are easy to tell apart (not every amount `0` or `1`).
- At least two columns of an item row should match the document's items.
- Labels next to or above a value ("Customer:", "Total") help XcelForm pick the right field.

## XF Format Designer role

Give **XF Format Designer** to people who build formats but should not write Python.
They can create and edit Template formats, use the Visual Mapper and download starter templates.
Script formats and post-process scripts stay with System Managers.
