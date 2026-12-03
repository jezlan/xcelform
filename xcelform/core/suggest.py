"""Smart mapping: suggest placeholders for a client's filled sample file.

Clients usually send last month's invoice, not a blank template. Given that file and the
matching document in the system, cells whose values equal the document's values become
placeholders: "Al Noor Trading" -> {{ doc.customer_name }}, and a row holding the first
item's values becomes the repeating item row. Extra sample item rows are hidden.
"""

import datetime
import re
from difflib import SequenceMatcher

import frappe
from frappe.model import no_value_fields, table_fields
from frappe.utils import getdate
from openpyxl.cell.cell import MergedCell

NUMBER_TEXT = re.compile(r"^[^\d\-]{0,4}-?[\d,]+(\.\d+)?[^\d]{0,4}$")
DATE_TEXT = re.compile(r"^\d{1,4}[-/.]\d{1,2}[-/.]\d{1,4}$")
MIN_ROW_MATCHES = 2  # cells that must match one child row before a row is treated as an item row


def suggest_mappings(wb, doc):
    """Return (mappings, summary) for the workbook `wb` filled with the values of `doc`."""
    doc_index = _value_index(doc, doc.meta, "doc", standard=True)
    field_labels = {str(df.label).casefold() for df in doc.meta.fields if df.label}
    tables = [
        (df.fieldname, [_value_index(row, frappe.get_meta(df.options), df.fieldname) for row in doc.get(df.fieldname) or []])
        for df in doc.meta.get_table_fields()
    ]

    mappings, repeating, hidden = [], {}, []
    for ws in wb.worksheets:
        filled = [c for c in ws._cells.values() if not isinstance(c, MergedCell) and c.value not in (None, "")]
        cells = [c for c in filled if _usable(c.value)]
        by_row, all_by_row = {}, {}
        for cell in cells:
            by_row.setdefault(cell.row, []).append(cell)
        for cell in filled:
            all_by_row.setdefault(cell.row, []).append(cell)

        claimed = set()
        table_rows = {}  # table -> list of (row, child index, {cell: expression})
        for row, row_cells in sorted(by_row.items()):
            best = None
            for table, children in tables:
                for index, child_index in enumerate(children):
                    matched = {}
                    for cell in row_cells:
                        expression = _pick(child_index.get(_key(cell.value)), _label_for(ws, cell, above=True))
                        if expression and not expression.endswith(".idx"):
                            matched[cell.coordinate] = expression
                    if matched:
                        for cell in all_by_row[row]:  # a "#" column holding the row number
                            if cell.coordinate not in matched and _key(cell.value) == _key(index + 1):
                                matched[cell.coordinate] = f"{table}.idx"
                                break
                    if len(matched) >= MIN_ROW_MATCHES and (best is None or len(matched) > len(best[2])):
                        best = (table, index, matched)
            if best:
                table, index, matched = best
                table_rows.setdefault(table, []).append((row, index, matched))
                claimed.add(row)

        for table, rows in table_rows.items():
            rows.sort()
            first_row, _index, matched = rows[0]
            for coordinate, expression in matched.items():
                mappings.append(_mapping(ws, coordinate, "{{ " + expression + " }}"))
            repeating.setdefault(table, []).append(f"{ws.title}!{first_row}")
            for row, _index, _matched in rows[1:]:
                # More sample rows of the same table: hide them, the first row repeats instead.
                for position, cell in enumerate(sorted(all_by_row[row], key=lambda c: c.column)):
                    expression = "{{ hide_row_if(true) }}" if position == 0 else ""
                    mappings.append(_mapping(ws, cell.coordinate, expression))
                hidden.append(f"{ws.title}!{row}")

        for cell in cells:
            if cell.row in claimed or (isinstance(cell.value, str) and cell.value.strip().casefold() in field_labels):
                continue  # item rows are done; text equal to a field label is a label, not a value
            expression = _pick(doc_index.get(_key(cell.value)), _label_for(ws, cell))
            if expression:
                mappings.append(_mapping(ws, cell.coordinate, "{{ " + expression + " }}"))

    return mappings, frappe._dict(
        mapped=len([m for m in mappings if m["expression"] and "hide_row_if" not in m["expression"]]),
        repeating=repeating,
        hidden=hidden,
        cells=sum(1 for ws in wb.worksheets for c in ws._cells.values() if _usable(c.value)),
    )


def _mapping(ws, coordinate, expression):
    return {"sheet": ws.title, "cell": coordinate, "expression": expression}


def _value_index(record, meta, prefix, standard=False):
    """Map each normalised value of `record` to the fields holding it, as (expression, label)."""
    index = {}
    fields = [("name", "ID")] if standard else []
    fields += [
        (df.fieldname, df.label or df.fieldname)
        for df in meta.fields
        if df.fieldname and df.fieldtype not in no_value_fields and df.fieldtype not in table_fields
    ]
    for fieldname, label in fields:
        value = record.get(fieldname)
        if not _usable(value):
            continue
        index.setdefault(_key(value), []).append((f"{prefix}.{fieldname}", label))
    if not standard:
        index.setdefault(_key(record.get("idx")), []).append((f"{prefix}.idx", "#"))
    return index


def _usable(value):
    """Skip values too common to mean anything, like 0, 1, booleans and single letters."""
    if value is None or isinstance(value, bool):
        return False
    if isinstance(value, int | float):
        return abs(value) > 1
    if isinstance(value, datetime.date | datetime.datetime):
        return True
    text = str(value).strip()
    return len(text) > 1 and not text.startswith(("=", "{{"))


def _key(value):
    """Normalise a value so a cell and a field compare equal: numbers, dates and text."""
    if isinstance(value, datetime.datetime):
        return ("date", value.date()) if value.time() == datetime.time() else ("datetime", value.replace(tzinfo=None))
    if isinstance(value, datetime.date):
        return ("date", value)
    if isinstance(value, bool):
        return ("bool", value)
    if isinstance(value, int | float) or hasattr(value, "as_integer_ratio"):
        return ("number", round(float(value), 2))
    text = str(value).strip()
    if NUMBER_TEXT.match(text) and any(ch.isdigit() for ch in text):
        try:
            return ("number", round(float(re.sub(r"[^\d.\-]", "", text)), 2))
        except ValueError:
            pass
    if DATE_TEXT.match(text):
        try:
            return ("date", getdate(text))
        except Exception:
            pass
    return ("text", re.sub(r"\s+", " ", text).casefold())


def _label_for(ws, cell, above=False):
    """The text a reader sees as this value's label: the nearest text to the left (skipping
    empty and merged cells), or the column header above. Item rows look above first."""

    def left():
        for column in range(cell.column - 1, max(cell.column - 4, 0), -1):
            neighbour = ws._cells.get((cell.row, column))
            if neighbour is None or neighbour.value in (None, ""):
                continue
            return neighbour.value if isinstance(neighbour.value, str) else None
        return None

    def up():
        for row in range(cell.row - 1, max(cell.row - 4, 0), -1):
            neighbour = ws._cells.get((row, cell.column))
            if neighbour is None or neighbour.value in (None, ""):
                continue
            return neighbour.value if isinstance(neighbour.value, str) else None
        return None

    for finder in (up, left) if above else (left, up):
        label = finder()
        if label and not label.startswith("{{"):
            return label
    return ""


def _pick(candidates, label):
    """Several fields can hold the same value (customer and customer_name); the one whose
    label best matches the cell's label wins, then the first in form order."""
    if not candidates:
        return None
    if len(candidates) == 1 or not label:
        return candidates[0][0]
    label = label.casefold().strip(" :#")

    def score(candidate):
        expression, field_label = candidate
        fieldname = expression.split(".", 1)[1]
        penalty = 0.1 if fieldname.startswith(("base_", "stock_", "price_list", "net_")) else 0
        return SequenceMatcher(None, label, str(field_label).casefold()).ratio() - penalty

    return max(candidates, key=score)[0]
