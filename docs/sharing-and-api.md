# 🔁 Sharing formats and 🔌 REST API

[← Back to README](../README.md)

## Move a format to another site

A format, its cell mappings and its template file travel together in one `.json` file.

**Export:** open the format → **⋯ → Export as .json**.

**Import:** open the **XF Excel Format** (or **XF Report Excel Format**) list → **Import Format** → pick the file.

- If the name is taken, the copy is saved as `My Format (2)`.
- An imported format is never made the default automatically.
- The template is saved as a private file.

Handy for moving formats from a test site to production, or sharing a good invoice layout with the community.

## REST API

Other systems can download the Excel file directly.
Create an API key and secret under **User → API Access**. The same permissions as the desk apply.

| Endpoint | What it returns |
|---|---|
| `xcelform.api.v1.formats` | Enabled formats for a `doctype` or a `report`, default first |
| `xcelform.api.v1.document` | The `.xlsx` for one document |
| `xcelform.api.v1.documents` | Several documents (`POST`), as a ZIP (`mode=zip`) or one workbook (`mode=sheets`) |
| `xcelform.api.v1.report` | A report run with `filters` (JSON), as an `.xlsx` |

Every endpoint takes an optional `format`. Without it, the default format is used.

```bash
# Formats for Sales Invoice
curl -H "Authorization: token KEY:SECRET" \
  "https://your-site/api/method/xcelform.api.v1.formats?doctype=Sales%20Invoice"

# One document
curl -H "Authorization: token KEY:SECRET" -o invoice.xlsx \
  "https://your-site/api/method/xcelform.api.v1.document?doctype=Sales%20Invoice&name=ACC-SINV-2026-00001"

# Several documents as a ZIP
curl -X POST -H "Authorization: token KEY:SECRET" -o invoices.zip \
  -d 'doctype=Sales Invoice' -d 'names=["ACC-SINV-2026-00001","ACC-SINV-2026-00002"]' -d mode=zip \
  "https://your-site/api/method/xcelform.api.v1.documents"

# A report with filters
curl -H "Authorization: token KEY:SECRET" -o register.xlsx -G \
  --data-urlencode 'report_name=Sales Register' \
  --data-urlencode 'filters={"company":"My Co","from_date":"2026-01-01","to_date":"2026-12-31"}' \
  "https://your-site/api/method/xcelform.api.v1.report"
```

A request for more than 50 documents is built in the background, and the response says so instead of returning the file.
