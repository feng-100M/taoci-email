"""Read-only audit of the workbook schema, contact keys, counts and group colors."""
import argparse
from pathlib import Path

from openpyxl import load_workbook

from outreach_workbook import MAIN_HEADERS, MAIN_SHEET, send_count


from workbook_styles import fill_rgb, RESERVED_FILL_RGBS


def audit_workbook(path: Path, sheet_name: str = MAIN_SHEET) -> list[str]:
    workbook = load_workbook(path)
    try:
        if sheet_name not in workbook.sheetnames:
            return [f"缺少工作表 {sheet_name}"]
        sheet = workbook[sheet_name]
        if list(next(sheet.values)) != MAIN_HEADERS:
            return ["主表列名或顺序不符：" + " | ".join(MAIN_HEADERS)]
        errors = []
        colors = {}
        contacts = {}
        for row in sheet.iter_rows(min_row=2):
            if all(cell.value is None for cell in row):
                continue
            pos = row[0].row
            school = row[0].value
            if not school or school == "未识别":
                errors.append(f"第 {pos} 行学校待确认")
            key = str(row[3].value or "").strip().lower() or (school, row[2].value)
            if key in contacts:
                errors.append(f"第 {pos} 行与第 {contacts[key]} 行的联系人重复")
            contacts[key] = pos
            try:
                if row[6].value is None:
                    raise ValueError
                count = send_count(row[6].value)
            except ValueError:
                errors.append(f"第 {pos} 行发送次数无法识别")
                continue
            color = fill_rgb(row[0])
            if not color or color in RESERVED_FILL_RGBS or colors.setdefault(school, color) != color:
                errors.append(f"第 {pos} 行学校配色异常")
            if any(fill_rgb(cell) != color for cell in (*row[:6], row[7])):
                errors.append(f"第 {pos} 行底色不一致")
            expected = "FFD966" if count >= 2 else color
            if fill_rgb(row[6]) != expected:
                errors.append(f"第 {pos} 行发送次数高亮异常")
        return errors
    finally:
        workbook.close()


if __name__ == "__main__":
    from outreach_workbook import selected_workbook

    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("workbook", type=Path, nargs="?")
    parser.add_argument("--sheet", default=MAIN_SHEET)
    args = parser.parse_args()
    try:
        errors = audit_workbook(selected_workbook(args.workbook), args.sheet)
    except (OSError, ValueError) as exc:
        parser.exit(2, f"{exc}\n")
    print("\n".join(errors) if errors else "工作簿校验通过")
    raise SystemExit(bool(errors))
