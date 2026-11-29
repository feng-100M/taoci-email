"""Shared eight-column workbook writer for drafts, screenshots and mailbox records."""
from __future__ import annotations

import argparse
from contextlib import contextmanager
from datetime import datetime
from hashlib import sha256
import json
import os
from pathlib import Path
import re
import shutil
import sys
from tempfile import NamedTemporaryFile

from filelock import FileLock
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from workbook_styles import apply_school_fills

# The paired writing skill owns the per-user settings and first-use workflow.
sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "taoci-email" / "scripts"))
from settings import mark_workbook_created, selected_workbook
MAIN_SHEET = "套磁邮件汇总"
MAIN_HEADERS = ["学校", "学院/部门", "老师姓名", "邮箱/账号", "研究方向", "邮件主题", "发送次数", "备注"]
LEGACY_HEADERS = ["学校", "学院/部门", "老师", "邮箱", "发送时间", "邮件主题", "摘要", "发送次数"]
EVENT_SHEET = "登记凭据"
EVENT_HEADERS = ["联系人", "类型", "邮件标识", "发送时间与主题", "主题", "来源"]
COUNT = re.compile(r"^(\s*)(\d+)(\s*(?:[（(].*[）)])?\s*)$", re.S)


def send_count(value):
    if value is None:
        return 0
    match = COUNT.fullmatch(str(value))
    if not match:
        raise ValueError(f"无法识别发送次数 {value!r}，请核对该单元格。")
    return int(match[2])


def set_count(cell, number):
    if send_count(cell.value) == number and cell.value is not None:
        return
    match = COUNT.fullmatch(str(cell.value))
    cell.value = f"{match[1]}{number}{match[3]}" if match and match[3].strip() else number


def ensure_sheet(book, name, headers):
    sheet = book[name] if name in book.sheetnames else book.create_sheet(name)
    current = list(next(sheet.values, ()))
    if sheet.max_row == 1 and all(value is None for value in current):
        for col, title in enumerate(headers, 1):
            sheet.cell(1, col, title)
    elif current != headers:
        raise ValueError(f"{name}表头与预期不符，请核对列名。")
    return sheet


def prepare_main(book):
    if MAIN_SHEET in book.sheetnames:
        sheet = book[MAIN_SHEET]
        if list(next(sheet.values, ())) == LEGACY_HEADERS:
            # Keep all original values, including times which have no main-table column.
            snapshot = book.copy_worksheet(sheet)
            snapshot.title = "迁移前主表"
            for cells in list(sheet.rows)[1:]:
                try:
                    number = send_count(cells[7].value)
                    # Old email exports store ISO timestamps in E. A direction in E
                    # means the header may have been overwritten without moving data.
                    for stamp in str(cells[4].value or "").splitlines():
                        datetime.fromisoformat(stamp.strip())
                    if cells[7].value is None and any(c.value is not None for c in cells):
                        raise ValueError("缺少旧版发送次数")
                except ValueError as exc:
                    raise ValueError(f"主表第 {cells[0].row} 行疑似列错位，核对备份后再迁移。") from exc
                notes = cells[6].value
                cells[4].value = None
                cells[6].value = cells[7].value if cells[7].value is not None else number
                cells[7].value = notes
            for cell, title in zip(sheet[1], MAIN_HEADERS):
                cell.value = title
    return ensure_sheet(book, MAIN_SHEET, MAIN_HEADERS)


def style_main_sheet(sheet, existing_school_fills=None):
    for cell in sheet[1]:
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    apply_school_fills(sheet, existing_fills=existing_school_fills)
    for row in sheet.iter_rows(min_row=2):
        for cell in row:
            if cell.alignment.wrap_text is None:
                cell.alignment = Alignment(vertical="top", wrap_text=True)
        try:
            count = send_count(row[6].value)
        except ValueError:
            continue  # Preserve unrelated manual entries; the read-only audit reports them.
        if count >= 2:
            row[6].fill = PatternFill("solid", fgColor="FFD966")
            row[6].font = Font(bold=True, color="9C5700")
    if not sheet.freeze_panes:
        sheet.freeze_panes = "A2"
    for index, width in enumerate([20, 24, 14, 28, 36, 56, 10, 34], 1):
        letter = get_column_letter(index)
        if letter not in sheet.column_dimensions:
            sheet.column_dimensions[letter].width = width
    sheet.auto_filter.ref = sheet.dimensions


@contextmanager
def edit_workbook(path, backup_dir=None):
    path = Path(path).resolve()
    path.parent.mkdir(parents=True, exist_ok=True)
    with FileLock(str(path) + ".lock", timeout=10):
        book = load_workbook(path) if path.exists() else Workbook()
        if not path.exists():
            book.active.title = MAIN_SHEET
        try:
            sheet = prepare_main(book)
            yield book, sheet
            style_main_sheet(sheet)
            with NamedTemporaryFile(dir=path.parent, suffix=".xlsx", delete=False) as handle:
                temp = Path(handle.name)
            try:
                book.save(temp)
                if path.exists():
                    backup_dir = Path(backup_dir) if backup_dir else path.parent / "备份"
                    backup_dir.mkdir(exist_ok=True)
                    stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
                    shutil.copy2(path, backup_dir / f"{path.stem}_{stamp}.xlsx")
                os.replace(temp, path)
            finally:
                temp.unlink(missing_ok=True)
        finally:
            book.close()


def add_lines(cell, text):
    if text:
        lines = str(cell.value or "").splitlines() + str(text).splitlines()
        cell.value = "\n".join(dict.fromkeys(lines))


def upsert(sheet, *, school="", department="", name="", contact="", direction="", subject="", note=""):
    contact = contact.strip().lower()
    if not contact and not (school and name):
        raise ValueError("需要联系人账号，或已核验的学校和姓名。")
    rows = list(sheet.iter_rows(min_row=2))
    matches = [r for r in rows if contact and str(r[3].value or "").strip().lower() == contact]
    if not matches and school and name:
        matches = [r for r in rows if (r[0].value, r[2].value) == (school, name)
                   and (not contact or not r[3].value)]
    if len(matches) > 1:
        raise ValueError(f"{contact or name} 对应多行，请先核对联系人。")
    if matches:
        row = matches[0]
    else:
        if not school or school == "未识别":
            raise ValueError("新联系人缺少可核验的学校。")
        sheet.append([school, department, name, contact, direction, subject, 0, note])
        return sheet[sheet.max_row], []
    prior_subjects = str(row[5].value or "").splitlines()
    for cell, value in zip(row, (school, department, name, contact, direction)):
        if value and not cell.value:
            cell.value = value
    add_lines(row[5], subject)
    if note and not row[7].value:
        row[7].value = note
    return row, prior_subjects


def time_key(sent_at, subject):
    if not sent_at or not subject:
        return ""
    stamp = datetime.fromisoformat(str(sent_at))
    if stamp.tzinfo is not None:
        stamp = stamp.astimezone().replace(tzinfo=None)
    return sha256((stamp.isoformat() + "\n" + subject.strip()).encode()).hexdigest()


def record_item(book, sheet, *, kind, contact="", school="", department="", name="",
                direction="", subject="", note="", source="", event_id="", sent_at="",
                previously_counted=None):
    if kind not in {"draft", "sent", "reply"}:
        raise ValueError(f"未知登记类型 {kind!r}")
    if previously_counted is not None and not isinstance(previously_counted, bool):
        raise ValueError("previously_counted 需要布尔值")
    key = time_key(sent_at, subject)
    if kind == "sent" and not (event_id or key):
        label = subject.strip() or source.strip() or "outreach"
        event_id = f"manual:{datetime.now().strftime('%Y-%m-%d')}:{label}"
    row, prior_subjects = upsert(sheet, school=school, department=department, name=name, contact=contact,
                                 direction=direction, subject=subject, note=note)
    events = ensure_sheet(book, EVENT_SHEET, EVENT_HEADERS)
    events.sheet_state = "hidden"
    who = str(row[3].value or f"{row[0].value}|{row[2].value}").strip().lower()
    name_key = f"{row[0].value}|{row[2].value}".lower() if row[2].value else ""
    previous = [r for r in events.iter_rows(min_row=2) if r[0].value in (who, name_key) and r[1].value == kind]
    for entry in previous:
        ids = str(entry[2].value or "").splitlines()
        same_id = event_id and event_id in ids
        # Screenshots and a Message-ID can identify the same item. Two different
        # Message-IDs remain distinct even at the same second with the same subject.
        distinct_mail_ids = event_id.startswith("<") and any(i.startswith("<") for i in ids)
        same_time = key and entry[3].value == key and not distinct_mail_ids
        same_unlinked_manual = (
            kind == "sent"
            and event_id.startswith("<")
            and any(i.startswith("manual:") for i in ids)
            and not any(i.startswith("<") for i in ids)
            and (entry[4].value or "").strip() == subject.strip()
        )
        same_note = kind != "sent" and (entry[4].value or "") == subject and (entry[5].value or "") == source
        if same_id or same_time or same_note or same_unlinked_manual:
            add_lines(entry[2], event_id)
            if key and not entry[3].value:
                entry[3].value = key
            return False
    if kind == "sent":
        current = send_count(row[6].value)
        uncertain = (current > len(previous) and subject in prior_subjects)
        uncertain |= any(entry[4].value == subject and (not key or not entry[3].value) and
                         not (event_id.startswith("<") and any(i.startswith("<") for i in str(entry[2].value or "").splitlines()))
                         for entry in previous)
        if uncertain and previously_counted is None:
            raise ValueError(f"{who} 的同主题历史记录缺少可比标识。请确认是否已计数后传入 previously_counted。")
        if previously_counted and current == 0:
            raise ValueError("当前次数为 0，无法将此邮件标记为已计数。")
        if not previously_counted:
            set_count(row[6], current + 1)
    events.append([who, kind, event_id, key, subject, source])
    return True


def register(path, items):
    with edit_workbook(path) as (book, sheet):
        for item in items:
            record_item(book, sheet, **item)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="从 UTF-8 JSON 列表登记草稿、已发送邮件或回信")
    parser.add_argument("records", help="UTF-8 JSON 文件路径；- 表示标准输入")
    parser.add_argument("--workbook", type=Path, help="本次另选的绝对路径")
    args = parser.parse_args()
    try:
        path = selected_workbook(args.workbook)
        raw = sys.stdin.buffer.read() if args.records == "-" else Path(args.records).read_bytes()
        register(path, json.loads(raw.decode("utf-8-sig")))
        mark_workbook_created(path)
        print(f"已处理登记：{path}")
    except (ValueError, OSError, TypeError) as exc:
        parser.exit(2, f"{exc}\\n")
