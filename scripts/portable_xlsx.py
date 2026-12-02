"""Write the shared workbook layout on a machine without Artifact Tool."""

import json
from copy import copy
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font, PatternFill, Side
from openpyxl.utils import get_column_letter, range_boundaries


def color(value):
    return value.lstrip("#") if value else None


def write_operation(sheet, operation):
    min_col, min_row, max_col, max_row = range_boundaries(operation["range"])
    if operation.get("merge"):
        sheet.merge_cells(operation["range"])
    for key in ("values", "formulas"):
        for row_offset, row in enumerate(operation.get(key, [])):
            for col_offset, value in enumerate(row):
                if value is None and key == "formulas":
                    continue
                cell = sheet.cell(min_row + row_offset, min_col + col_offset)
                cell.value = value
                if key == "values" and isinstance(value, str):
                    cell.data_type = "s"
    style = operation.get("style") or {}
    for row in sheet.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col):
        for cell in row:
            if style.get("fill"):
                fill = style["fill"]
                cell.fill = PatternFill("solid", fgColor=color(fill if isinstance(fill, str) else fill["color"]))
            if style.get("font"):
                font = copy(cell.font)
                for attr, value in style["font"].items():
                    if attr == "color":
                        value = color(value)
                    setattr(font, {"fontSize": "size"}.get(attr, attr), value)
                cell.font = font
            if any(field in style for field in ("horizontalAlignment", "verticalAlignment", "wrapText")):
                alignment = copy(cell.alignment)
                for attr, key in (("horizontal", "horizontalAlignment"), ("vertical", "verticalAlignment"),
                                  ("wrap_text", "wrapText")):
                    if key in style:
                        value = style[key]
                        setattr(alignment, attr, "center" if value == "middle" else value)
                cell.alignment = alignment
            if style.get("borders"):
                border = copy(cell.border)
                for side, values in style["borders"].items():
                    stroke = {"continuous": "thin", "Continuous": "thin", "medium": "medium"}.get(
                        values.get("style"), values.get("style") or "thin")
                    setattr(border, side, Side(style=stroke, color=color(values.get("color"))))
                cell.border = border
            if operation.get("numberFormat"):
                cell.number_format = operation["numberFormat"]
    if "rowHeight" in style:
        for index in range(min_row, max_row + 1):
            sheet.row_dimensions[index].height = style["rowHeight"]
    if operation.get("pending"):
        anchor = f"{get_column_letter(min_col)}{min_row}"
        rule = FormulaRule(
            formula=[f'OR(ISNUMBER(SEARCH("待补",{anchor})),{anchor}="超标",{anchor}="请核对")'],
            fill=PatternFill("solid", fgColor="FFF1DB"),
            font=Font(color="8B5304"),
        )
        sheet.conditional_formatting.add(operation["range"], rule)


def export_xlsx(spec_path, output):
    spec = json.loads(Path(spec_path).read_text(encoding="utf-8"))
    workbook = Workbook()
    workbook.remove(workbook.active)
    for item in spec["sheets"]:
        sheet = workbook.create_sheet(item["name"])
        sheet.sheet_view.showGridLines = False
        sheet.sheet_format.defaultRowHeight = 15
        for index, width in enumerate(item["widths"], 1):
            sheet.column_dimensions[get_column_letter(index)].width = width
        if item.get("freeze"):
            sheet.freeze_panes = f"A{item['freeze'] + 1}"
        for operation in item["operations"]:
            write_operation(sheet, operation)
    workbook.calculation.calcMode = "auto"
    workbook.calculation.fullCalcOnLoad = True
    workbook.save(output)
