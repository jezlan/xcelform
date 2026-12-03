# 📦 Bulk export and 🤖 automation

[← Back to README](../README.md)

Stop exporting one document at a time.

## Bulk export from the list

1. Open a list, for example **Sales Invoice**, and tick the documents you want.
2. Choose **Actions → XF Excel Export**.
3. Pick the format and the output:
   - **One file per document (ZIP)**
   - **One workbook, one sheet per document**: each sheet is named after its document.
4. Click **Export**.

Up to 50 documents download right away. Bigger exports (up to 1,000) are built in the background, and a notification with the file appears when it's ready.

> "One sheet per document" needs a Template format whose template has a single sheet.
> The action shows on doctypes listed in **XF Settings** and on any doctype with an enabled format. Reload the page after adding one.

## Attach on Submit

Tick **Attach on Submit** on a format, and the Excel file is attached to every document of that doctype when it's submitted.

- It never blocks a submission. If building the file fails, the document is still submitted, you see an orange alert, and the details go to the **Error Log**.
- The file is saved privately on the document.

## Notification emails

Send the Excel file with any Frappe **Notification**:

1. Open or create a **Notification** for your doctype (for example, *on Submit* of a Sales Invoice).
2. Set **Attach XcelForm Excel** to the format.
3. Save.

Each email carries the designed `.xlsx`, and the file is attached to the document too.

## Auto Email Report

Email a report on a schedule, in your own Excel format:

1. Open or create an **Auto Email Report**.
2. Set **XcelForm Excel Format** to a format made for that report.
   The **Format** switches to *XLSX* for you.
3. Save. Use **Send Now** to try it.

The report runs as the Auto Email Report's user, so they only get what they're allowed to see.
If **Send only if there is any data** is on and the report is empty, nothing is sent.
