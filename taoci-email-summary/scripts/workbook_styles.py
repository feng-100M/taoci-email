from __future__ import annotations

from copy import copy

from openpyxl.styles import PatternFill


SCHOOL_FILL_PALETTE = [
    "EAF3F8",
    "FCE4D6",
    "E2F0D9",
    "FFF2CC",
    "EDE7F6",
    "DDEBF7",
    "F4CCCC",
    "D9EAD3",
    "FCE5CD",
    "EADCF8",
    "D0E0E3",
    "DAEEF3",
]
RESERVED_FILL_RGBS = {"FFFFFF", "FFD966"}


def fill_rgb(cell) -> str | None:
    fill = cell.fill
    if fill is None or fill.fill_type is None:
        return None
    rgb = fill.fgColor.rgb
    if rgb is None:
        return None
    return rgb[-6:].upper()


def is_school_fill(cell) -> bool:
    rgb = fill_rgb(cell)
    return bool(rgb and rgb not in RESERVED_FILL_RGBS)


def collect_school_fills(sheet, school_column: int = 1) -> dict[str, PatternFill]:
    school_fills: dict[str, PatternFill] = {}
    for row in range(2, sheet.max_row + 1):
        school = str(sheet.cell(row=row, column=school_column).value or "").strip()
        cell = sheet.cell(row=row, column=school_column)
        if school and school not in school_fills and is_school_fill(cell):
            school_fills[school] = copy(cell.fill)
    return school_fills


def next_school_fill(used_rgbs: set[str]) -> PatternFill:
    for rgb in SCHOOL_FILL_PALETTE:
        if rgb not in used_rgbs and rgb not in RESERVED_FILL_RGBS:
            used_rgbs.add(rgb)
            return PatternFill("solid", fgColor=rgb)
    index = len(used_rgbs) % len(SCHOOL_FILL_PALETTE)
    rgb = SCHOOL_FILL_PALETTE[index]
    used_rgbs.add(rgb)
    return PatternFill("solid", fgColor=rgb)


def school_fill_map(
    sheet,
    school_column: int = 1,
    existing_fills: dict[str, PatternFill] | None = None,
) -> dict[str, PatternFill]:
    school_fills = dict(existing_fills or {})
    for school, fill in collect_school_fills(sheet, school_column).items():
        school_fills.setdefault(school, fill)
    used_rgbs = {fill.fgColor.rgb[-6:].upper() for fill in school_fills.values() if fill.fgColor.rgb}

    for row in range(2, sheet.max_row + 1):
        school = str(sheet.cell(row=row, column=school_column).value or "").strip()
        if school and school not in school_fills:
            school_fills[school] = next_school_fill(used_rgbs)
    return school_fills


def apply_school_fills(
    sheet,
    school_column: int = 1,
    existing_fills: dict[str, PatternFill] | None = None,
) -> dict[str, PatternFill]:
    school_fills = school_fill_map(sheet, school_column, existing_fills)
    for row in sheet.iter_rows(min_row=2):
        school = str(row[school_column - 1].value or "").strip()
        fill = school_fills.get(school)
        if fill is None:
            continue
        for cell in row:
            cell.fill = copy(fill)
    return school_fills
