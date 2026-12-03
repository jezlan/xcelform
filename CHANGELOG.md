# Changelog

All notable changes to XcelForm. Versions follow [Semantic Versioning](https://semver.org).

## [0.2.0] - 2026-12-03

The "no code" release: build Excel formats without writing Python, and send them everywhere.

### Added
- **Excel templates**: upload an `.xlsx` with `{{ placeholders }}`. Rows repeat for child tables, and formulas, merges, formatting and pictures follow. ([guide](docs/templates.md))
- **Starter template** download for any doctype.
- **Visual Mapper**: map cells by clicking, with live preview. ([guide](docs/visual-mapper.md))
- **Smart Mapping**: suggest the mapping from a filled sample file.
- `image()`, `hide_row_if()` and multi-row item blocks in templates.
- **Report export** for Script, Query and Custom Reports. ([guide](docs/report-export.md))
- **Bulk export** from list views, as a ZIP or one workbook with a sheet per document. ([guide](docs/bulk-and-automation.md))
- **Attach on Submit**, **Notification** attachments and **Auto Email Report** in your format.
- **Export / import formats** as `.json`, and a **REST API** under `xcelform.api.v1`. ([guide](docs/sharing-and-api.md))
- **XF Format Designer** role for people who build formats without Python.
- **File Name Pattern** and **Post-process Script** on every format.
- Translation template `xcelform/locale/main.pot`.
- Automated tests and CI on every pull request.

### Changed
- Python scripts run in Frappe's safe sandbox (`server_script_enabled` must be on for Script formats).
- Formats created before templates existed are set to *Script* on `bench migrate`.
- README split into short guides under `docs/`.

### Fixed
- Document export checks the user's permissions before building the file.
- The export dialog lists formats for every user who can read the document, not only System Managers.

## [0.1.0-alpha] - 2025-04-06

- First public version: Excel formats written in Python for any doctype, with preview, download and attach.
