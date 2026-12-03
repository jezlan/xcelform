"""Fills an uploaded Excel template.

A cell holding `{{ expression }}` gets the value of the expression. A row whose
placeholders use a repeating source (a child table such as `items`, or `data` for report
rows) is written once per record. Everything else in the file is kept as designed:
styles, merged cells, row heights, formulas, conditional formatting, dropdowns, images,
charts and print settings. When rows repeat, anything below them moves down and ranges
that cover the repeating row (like `=SUM(D5:D5)`) stretch to cover every copy.

Expressions run in Frappe's sandboxed Jinja environment, the same one print formats use.
"""

import datetime
import html
import re
from copy import copy
from io import BytesIO

import frappe
from frappe import _
from jinja2 import ChainableUndefined, TemplateSyntaxError, nodes
from openpyxl import load_workbook
from openpyxl.cell.cell import Cell, MergedCell
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.formula.tokenizer import Token, Tokenizer
from openpyxl.styles.numbers import is_date_format
from openpyxl.utils.cell import column_index_from_string, coordinate_from_string
from openpyxl.worksheet.cell_range import CellRange, MultiCellRange
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.merge import MergedCellRange

from xcelform.core.helpers import number_format
from xcelform.core.values import set_cell_value

PLACEHOLDER = re.compile(r"\{\{(.*?)\}\}", re.S)
SINGLE_PLACEHOLDER = re.compile(r"^\s*\{\{(.*?)\}\}\s*$", re.S)
REF_PART = re.compile(r"^(?P<col>\$?[A-Za-z]{1,3})?(?P<row_abs>\$)?(?P<row>[1-9]\d{0,6})?$")
DATE_TYPES = ("Date", "Datetime")


def fill_template(content, context, repeat_sources=None, mappings=None):
    """Return an openpyxl Workbook built from the template bytes `content`.

    `context` holds the names placeholders can use (for example `doc`). `repeat_sources`
    maps a name to a list of records; a row using that name repeats once per record,
    with the name bound to the current record. `mappings` (from the visual mapper) set
    the content of cells before filling, so the uploaded file itself stays untouched.
    """
    wb = load_template(content)
    apply_mappings(wb, mappings)
    return fill_workbook(wb, context, repeat_sources)


def fill_workbook(wb, context, repeat_sources=None, sheet_contexts=None):
    """Fill a loaded template workbook in place and return it.

    `sheet_contexts` maps a sheet title to its own (context, repeat_sources), so one
    workbook can hold one filled sheet per document.
    """
    env = template_env()
    sheet_contexts = sheet_contexts or {}
    plans = []
    for ws in wb.worksheets:
        sheet_context, sheet_sources = sheet_contexts.get(ws.title, (context, repeat_sources))
        sheet_sources = sheet_sources or {}
        base_context = {**template_helpers(), **sheet_sources, **sheet_context}
        plans.append((_SheetPlan(ws, env, sheet_sources), base_context, sheet_sources))
    row_maps = {plan.ws.title: plan.row_map for plan, _context, _sources in plans}

    for plan, _context, _sources in plans:
        plan.rewrite(row_maps)
    _remap_defined_names(wb.defined_names, None, row_maps)

    for plan, base_context, sheet_sources in plans:
        plan.render(base_context, sheet_sources)
    return wb


class TemplateImage:
    """Returned by `image()` in a cell: the picture is placed at that cell."""

    def __init__(self, file_url, width=None, height=None):
        self.file_url, self.width, self.height = file_url, width, height

    def __str__(self):
        return ""


class HideRow:
    """Returned by `hide_row_if()`: hides the row in the exported file when true."""

    def __init__(self, hide):
        self.hide = bool(hide)

    def __str__(self):
        return ""


def template_helpers():
    return {
        "image": lambda file_url, width=None, height=None: TemplateImage(file_url, width, height),
        "hide_row_if": lambda condition: HideRow(condition),
    }


def load_template(content):
    try:
        return load_workbook(BytesIO(content), rich_text=False)
    except Exception:
        frappe.throw(
            _("The template could not be opened. Save it as an Excel Workbook (.xlsx) and upload it again."),
            title=_("Invalid template"),
        )


def apply_mappings(wb, mappings):
    """Write mapped cell contents into the workbook. Returns the cells whose own content was replaced."""
    replaced = []
    for mapping in mappings or []:
        sheet, coordinate = (mapping.get("sheet") or "").strip(), (mapping.get("cell") or "").strip().upper()
        label = html.escape(f"{sheet}!{coordinate}")
        if sheet not in wb.sheetnames:
            frappe.throw(_("Cell mapping {0}: the template has no sheet named {1}.").format(label, html.escape(sheet)))
        ws = wb[sheet]
        try:
            coordinate_from_string(coordinate)
        except Exception:
            frappe.throw(_("Cell mapping {0}: {1} is not a cell address like B5.").format(label, html.escape(coordinate)))
        cell = ws[coordinate]
        if isinstance(cell, MergedCell):
            frappe.throw(_("Cell mapping {0} is inside a merged cell. Map its top-left cell instead.").format(label))
        if isinstance(cell.value, str) and "{{" in cell.value:
            replaced.append(f"{sheet}!{coordinate}")
        cell.value = mapping.get("expression") or None
        if cell.data_type == "f":
            cell.data_type = "s"  # mapped content is text with placeholders, not a formula
    return replaced


def template_env():
    """Frappe's sandboxed Jinja environment, where missing values come out blank."""
    if not getattr(frappe.local, "xf_template_env", None):
        frappe.local.xf_template_env = frappe.get_jenv().overlay(
            undefined=ChainableUndefined, finalize=lambda value: "" if value is None else value
        )
    return frappe.local.xf_template_env


def find_placeholders(ws):
    """Yield (cell, expression or None, text) for every cell with a placeholder.

    `expression` is set when the cell holds a single placeholder and nothing else; such a
    cell gets the expression's real value (number, date...) instead of text.
    """
    for cell in sorted(ws._cells.values(), key=lambda c: (c.row, c.column)):
        value = cell.value
        if isinstance(value, str) and "{{" in value:
            single = SINGLE_PLACEHOLDER.match(value)
            expression = single.group(1).strip() if single and "{{" not in single.group(1) else None
            yield cell, expression, value


def parse_cell(env, expression, text):
    """Parse a placeholder cell and return its Jinja AST. Raises TemplateSyntaxError."""
    return env.parse("{{ " + expression + " }}" if expression is not None else text)


def attribute_lookups(ast):
    """Yield (name, attribute) for every `name.attribute` or `name["attribute"]` in the expression."""
    for node in ast.find_all((nodes.Getattr, nodes.Getitem)):
        if not isinstance(node.node, nodes.Name):
            continue
        if isinstance(node, nodes.Getattr):
            yield node.node.name, node.attr
        elif isinstance(node.arg, nodes.Const) and isinstance(node.arg.value, str):
            yield node.node.name, node.arg.value


def repeat_sources_used(ast, repeat_names):
    """The tables whose rows this cell reads, like `items` in `{{ items.qty }}`.

    Using a table as a whole (`{{ items|length }}`, `{{ items[0].qty }}`) does not make
    the row repeat.
    """
    return {name for name, _attribute in attribute_lookups(ast) if name in repeat_names}


class _RowMap:
    """Where each template row ends up once repeating rows are expanded.

    `blocks` are (first_row, last_row, count): rows first_row..last_row repeat together,
    `count` times, so a two-row item layout stays two rows per item.
    """

    def __init__(self, blocks, max_row):
        self.map = {}
        self.block_of = {}
        starts = {block[0]: block for block in blocks}
        out, row = 1, 1
        while row <= max_row:
            if row in starts:
                first, last, count = starts[row]
                size = last - first + 1
                for offset in range(size):
                    self.map[first + offset] = [out + i * size + offset for i in range(count)]
                    self.block_of[first + offset] = (first, last)
                out += size * count
                row = last + 1
            else:
                self.map[row] = [out]
                out += 1
                row += 1
        self.extra = out - 1 - max_row

    def targets(self, row):
        return self.map.get(row) or [row + self.extra]

    def first(self, row):
        return self.targets(row)[0]

    def last(self, row):
        return self.targets(row)[-1]

    def count(self, row):
        return len(self.targets(row))

    def block_rows(self, row):
        block = self.block_of.get(row)
        return set(range(block[0], block[1] + 1)) if block else set()

    def shifts(self):
        return any(targets != [row] for row, targets in self.map.items())


class _SheetPlan:
    def __init__(self, ws, env, repeat_sources):
        self.ws = ws
        self.cells = []  # (template coordinate, expression or None, text, compiled, source, row)
        self.row_sources = {}
        compiled = {}

        for cell, expression, text in find_placeholders(ws):
            try:
                ast = parse_cell(env, expression, text)
            except TemplateSyntaxError as e:
                frappe.throw(
                    _("{0}: {1}").format(cell_label(ws, cell.coordinate), html.escape(e.message or str(e))),
                    title=_("Template error"),
                )

            sources = repeat_sources_used(ast, repeat_sources)
            if len(sources) > 1:
                frappe.throw(
                    _("{0} uses {1} together. A row can repeat for one table only.").format(
                        cell_label(ws, cell.coordinate), ", ".join(sorted(sources))
                    )
                )
            source = next(iter(sources), None)
            if source:
                other = self.row_sources.setdefault(cell.row, source)
                if other != source:
                    frappe.throw(
                        _("Row {0} on sheet {1} uses both {2} and {3}. A row can repeat for one table only.").format(
                            cell.row, ws.title, other, source
                        )
                    )

            key = (expression, text)
            if key not in compiled:
                compiled[key] = (
                    env.compile_expression(expression, undefined_to_none=True)
                    if expression is not None
                    else env.from_string(text)
                )
            self.cells.append([cell.coordinate, expression, text, compiled[key], source, cell.row])

        # Neighbouring rows that use the same table repeat together as one block. A block is
        # written once per record; with no records it stays as blank rows, so formulas that
        # point at it keep working.
        blocks = []
        for row in sorted(self.row_sources):
            source = self.row_sources[row]
            if blocks and blocks[-1][1] == row - 1 and blocks[-1][2] == source:
                blocks[-1][1] = row
            else:
                blocks.append([row, row, source])
        self.row_map = _RowMap(
            [(first, last, max(len(repeat_sources[source] or []), 1)) for first, last, source in blocks],
            max(ws.max_row, max(self.row_sources, default=0)),
        )

    # Layout

    def rewrite(self, row_maps):
        ws, row_map = self.ws, self.row_map
        moved = {}
        self.copies = {}  # template row -> list of output rows

        for (row, column), cell in sorted(ws._cells.items()):
            original_value, original_link = cell._value, cell.hyperlink
            for index, target_row in enumerate(row_map.targets(row)):
                target = cell if index == 0 else _copy_cell(ws, cell, target_row)
                target.row = target_row
                if original_link:
                    target._hyperlink = copy(original_link) if index else original_link
                    target._hyperlink.ref = target.coordinate
                self._remap_cell_formula(target, original_value, row, index, row_maps)
                moved[(target_row, column)] = target

        ws._cells = moved
        if not row_map.shifts():
            return

        self._remap_merges()
        self._remap_row_heights()
        self._remap_conditional_formatting(row_maps)
        self._remap_data_validations(row_maps)
        self._remap_drawings(row_maps)
        self._remap_print_settings()
        _remap_defined_names(ws.defined_names, ws.title, row_maps)

    def _remap_cell_formula(self, cell, value, template_row, index, row_maps):
        own_rows = self.row_map.block_rows(template_row)
        if isinstance(value, ArrayFormula):
            text = remap_formula(value.text, self.ws.title, row_maps, own_rows, index)
            ref = remap_range(CellRange(value.ref), self.row_map)
            cell.value = ArrayFormula(ref.coord, text)
        elif cell.data_type == "f" and isinstance(value, str):
            cell.value = remap_formula(value, self.ws.title, row_maps, own_rows, index)

    def _remap_merges(self):
        ws, row_map = self.ws, self.row_map
        ranges = []
        for merged in ws.merged_cells.ranges:
            block = row_map.block_of.get(merged.min_row)
            if block and block == row_map.block_of.get(merged.max_row):
                # A merge inside a repeating block is repeated with it.
                for first, last in zip(row_map.targets(merged.min_row), row_map.targets(merged.max_row), strict=True):
                    ranges.append(
                        CellRange(min_col=merged.min_col, max_col=merged.max_col, min_row=first, max_row=last)
                    )
            else:
                ranges.append(remap_range(merged, row_map))
        ws.merged_cells = MultiCellRange()
        for cell_range in ranges:
            ws.merged_cells.add(MergedCellRange(ws, cell_range.coord))

    def _remap_row_heights(self):
        dimensions = self.ws.row_dimensions
        new = {}
        for row, dimension in list(dimensions.items()):
            for target_row in self.row_map.targets(row):
                target = copy(dimension)
                target.index = target_row
                new[target_row] = target
        dimensions.clear()
        dimensions.update(new)

    def _remap_conditional_formatting(self, row_maps):
        old = self.ws.conditional_formatting
        new = ConditionalFormattingList()
        for formatting in old:
            sqref = remap_multi_range(formatting.sqref, self.row_map)
            for rule in formatting.rules:
                if rule.formula:
                    rule.formula = [remap_formula(f, self.ws.title, row_maps) for f in rule.formula]
                new.add(sqref, rule)
        self.ws.conditional_formatting = new

    def _remap_data_validations(self, row_maps):
        for validation in self.ws.data_validations.dataValidation:
            validation.sqref = MultiCellRange(remap_multi_range(validation.sqref, self.row_map))
            for attr in ("formula1", "formula2"):
                formula = getattr(validation, attr)
                if formula:
                    setattr(validation, attr, remap_formula(formula, self.ws.title, row_maps))

    def _remap_drawings(self, row_maps):
        for drawing in [*self.ws._images, *self.ws._charts]:
            _move_anchor(drawing, self.row_map)
        for chart in self.ws._charts:
            _remap_chart_references(chart, self.ws.title, row_maps)

    def _remap_print_settings(self):
        ws, row_map = self.ws, self.row_map
        if ws.freeze_panes:
            column, row = coordinate_from_string(ws.freeze_panes)
            ws.freeze_panes = f"{column}{row_map.first(row)}"
        if ws.auto_filter.ref:
            ws.auto_filter.ref = remap_range(CellRange(ws.auto_filter.ref), row_map).coord
        for table in ws.tables.values():
            table.ref = remap_range(CellRange(table.ref), row_map).coord
            if table.autoFilter is not None:
                table.autoFilter.ref = table.ref
        if ws._print_area:
            ws._print_area = type(ws._print_area)([remap_range(r, row_map).coord for r in ws._print_area.ranges])
        if ws._print_rows:
            ws._print_rows.min_row = row_map.first(ws._print_rows.min_row)
            ws._print_rows.max_row = row_map.last(ws._print_rows.max_row)

    # Values

    def render(self, base_context, repeat_sources):
        ws = self.ws
        for template_coordinate, expression, text, compiled, source, template_row in self.cells:
            records = (repeat_sources.get(source) or [None]) if source else [None]
            column = column_index_from_string(coordinate_from_string(template_coordinate)[0])
            for target_row, record in zip(self.row_map.targets(template_row), records, strict=False):
                context = {**base_context, source: record} if source else base_context
                cell = ws._cells[(target_row, column)]
                try:
                    if source and record is None:
                        value = None  # the blank row left when a table has no records
                    elif expression is not None:
                        value = compiled(context)
                    else:
                        value = compiled.render(context)
                except Exception as e:
                    frappe.throw(
                        _("{0}: {1}").format(
                            cell_label(ws, template_coordinate), html.escape(f"{type(e).__name__}: {e}")
                        ),
                        title=_("Template error"),
                    )
                if isinstance(value, TemplateImage):
                    cell.value = None
                    _place_image(ws, cell, value)
                elif isinstance(value, HideRow):
                    cell.value = None
                    if value.hide:
                        ws.row_dimensions[target_row].hidden = True
                else:
                    _write_value(cell, value)


def _place_image(ws, cell, picture):
    """Put a picture from a File at `cell`, scaled to fit the cell (or its merged range)."""
    from PIL import Image as PILImage
    from openpyxl.drawing.image import Image

    content = _read_image(picture.file_url)
    if not content:
        return
    box_width, box_height = _cell_box(ws, cell)
    with PILImage.open(BytesIO(content)) as source:
        width, height = source.size
    if picture.width or picture.height:
        width, height = picture.width or width * picture.height / height, picture.height or height * picture.width / width
    else:
        scale = min(box_width / width, box_height / height, 1)
        width, height = width * scale, height * scale
    image = Image(BytesIO(content))
    image.width, image.height = int(width), int(height)
    ws.add_image(image, cell.coordinate)


def _read_image(file_url):
    """Bytes of an image File the user may read. Only files stored in this site are used."""
    if not file_url or not isinstance(file_url, str) or not file_url.startswith(("/files/", "/private/files/")):
        return None
    name = frappe.db.get_value("File", {"file_url": file_url}, "name")
    if not name:
        return None
    file_doc = frappe.get_doc("File", name)
    if file_doc.is_private and not file_doc.is_downloadable():
        return None
    try:
        with open(file_doc.get_full_path(), "rb") as f:
            return f.read()
    except OSError:
        return None


def _cell_box(ws, cell):
    """Width and height in pixels of a cell, or of the merged range it starts."""
    from openpyxl.utils import get_column_letter

    min_col = max_col = cell.column
    min_row = max_row = cell.row
    for merged in ws.merged_cells.ranges:
        if merged.min_row == cell.row and merged.min_col == cell.column:
            max_col, max_row = merged.max_col, merged.max_row
    width = sum((ws.column_dimensions[get_column_letter(c)].width or 8.43) * 7 + 5 for c in range(min_col, max_col + 1))
    height = sum((ws.row_dimensions[r].height or 15) * 4 / 3 for r in range(min_row, max_row + 1))
    return width, height


def _write_value(cell, value):
    template_format = cell.number_format
    set_cell_value(cell, value)
    if isinstance(cell.value, datetime.date) and not is_date_format(template_format):
        # The designer left the cell as General: show dates the way the user sees them in Frappe.
        cell.number_format = number_format("Datetime" if isinstance(cell.value, datetime.datetime) else "Date")


def _copy_cell(ws, cell, row):
    if isinstance(cell, MergedCell):
        target = MergedCell(ws, row=row, column=cell.column)
    else:
        target = Cell(ws, row=row, column=cell.column)
        target._value = cell._value
        target.data_type = cell.data_type
    if cell.has_style:
        target._style = copy(cell._style)
    return target


def _move_anchor(drawing, row_map):
    anchor = drawing.anchor
    if isinstance(anchor, str):
        column, row = coordinate_from_string(anchor)
        drawing.anchor = f"{column}{row_map.first(row)}"
        return
    start = getattr(anchor, "_from", None)
    if start is None:
        return  # absolute anchor, placed by position rather than by cell
    shift = row_map.first(start.row + 1) - 1 - start.row
    start.row += shift
    end = getattr(anchor, "to", None)
    if end is not None:
        end.row += shift  # keep the picture's size


def _remap_chart_references(chart, sheet, row_maps):
    for series in getattr(chart, "series", []):
        for attr in ("val", "cat", "xVal", "yVal", "tx"):
            data = getattr(series, attr, None)
            for ref_attr in ("numRef", "strRef"):
                reference = getattr(data, ref_attr, None) if data is not None else None
                if reference is not None and reference.f:
                    reference.f = remap_formula(reference.f, sheet, row_maps)
                    for cache in ("numCache", "strCache"):
                        if hasattr(reference, cache):
                            setattr(reference, cache, None)  # Excel rebuilds it from the cells


def _remap_defined_names(defined_names, sheet, row_maps):
    for defined_name in defined_names.values():
        if defined_name.attr_text and not defined_name.attr_text.startswith("#"):
            defined_name.attr_text = remap_formula(defined_name.attr_text, sheet, row_maps)


# References


def remap_formula(formula, sheet, row_maps, own_rows=(), index=0):
    """Move the row numbers in a formula to where those rows ended up.

    A reference to the formula's own repeating row or block (like `=B5*C5` in row 5) points
    at the same copy of it. Ranges stretch over repeated rows.
    """
    has_equals = formula.startswith("=")
    try:
        tokens = Tokenizer(formula if has_equals else "=" + formula)
    except Exception:
        return formula

    changed = False
    for token in tokens.items:
        if token.type == Token.OPERAND and token.subtype == Token.RANGE:
            new_value = _remap_reference(token.value, sheet, row_maps, own_rows, index)
            if new_value != token.value:
                token.value = new_value
                changed = True
    if not changed:
        return formula
    rendered = tokens.render()
    return rendered if has_equals else rendered[1:]


def _remap_reference(reference, sheet, row_maps, own_rows, index):
    prefix, address = "", reference
    if "!" in reference:
        prefix, address = reference.rsplit("!", 1)
        target_sheet = prefix.strip("'").replace("''", "'")
    else:
        target_sheet = sheet
    row_map = row_maps.get(target_sheet)
    if row_map is None or "[" in address:
        return reference

    parts = address.split(":")
    if len(parts) > 2:
        return reference
    matches = [REF_PART.match(part) for part in parts]
    if not all(matches) or not all(m.group("col") or m.group("row") for m in matches):
        return reference
    if not any(m.group("row") for m in matches):
        return reference  # whole columns such as A:A
    if len(parts) == 1 and not matches[0].group("col"):
        return reference

    own = bool(own_rows) and target_sheet == sheet
    new_parts = []
    for position, match in enumerate(matches):
        row = match.group("row")
        if row:
            row = int(row)
            if own and row in own_rows and not match.group("row_abs"):
                row = row_map.targets(row)[index] if index < row_map.count(row) else row_map.first(row)
            elif position == len(matches) - 1 and len(matches) > 1:
                row = row_map.last(row)
            else:
                row = row_map.first(row)
        new_parts.append(f"{match.group('col') or ''}{match.group('row_abs') or ''}{row or ''}")
    return (prefix + "!" if prefix else "") + ":".join(new_parts)


def remap_range(cell_range, row_map):
    return CellRange(
        min_col=cell_range.min_col,
        max_col=cell_range.max_col,
        min_row=row_map.first(cell_range.min_row),
        max_row=row_map.last(cell_range.max_row),
    )


def remap_multi_range(multi_range, row_map):
    ranges = multi_range.ranges if hasattr(multi_range, "ranges") else MultiCellRange(str(multi_range)).ranges
    return " ".join(remap_range(cell_range, row_map).coord for cell_range in ranges)


def cell_label(ws, coordinate):
    return html.escape(f"{ws.title}!{coordinate}")
