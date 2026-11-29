from __future__ import annotations

import argparse
import getpass
import imaplib
import re
import sys
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from email import message_from_bytes
from email.header import decode_header, make_header
from email.message import Message
from email.utils import getaddresses, parseaddr, parsedate_to_datetime
from html import unescape
from pathlib import Path
from typing import Iterable, Sequence

from openpyxl.styles import Alignment, PatternFill
from openpyxl.utils import get_column_letter

from outreach_workbook import mark_workbook_created, selected_workbook, LEGACY_HEADERS, edit_workbook, ensure_sheet, record_item


IMAP_HOST = "imap.163.com"
SUMMARY_SHEET = "套磁邮件汇总"
HISTORY_SHEET = "更新记录"
HISTORY_HEADERS = LEGACY_HEADERS + ["更新日期段", "回信摘要"]


@dataclass(frozen=True)
class EmailMessageRecord:
    folder: str
    subject: str
    sender: str
    recipients: list[tuple[str, str]]
    sent_at: datetime
    body: str
    message_id: str = ""


@dataclass
class TeacherThreadRecord:
    school: str
    department: str
    teacher: str
    email: str
    send_times: str
    subjects: str
    summary: str
    send_count: int
    reply_summary: str = ""
    is_highlighted: bool = False
    sent_messages: list[EmailMessageRecord] = field(default_factory=list)
    replies: list[EmailMessageRecord] = field(default_factory=list)


def parse_user_date(value: str) -> date:
    try:
        return datetime.strptime(value.strip(), "%Y-%m-%d").date()
    except ValueError as exc:
        raise ValueError(f"日期格式应为 YYYY-MM-DD，收到：{value}") from exc


def build_imap_since_before(start_date: str, end_date: str) -> tuple[str, str]:
    start = parse_user_date(start_date)
    end = parse_user_date(end_date)
    if end < start:
        raise ValueError("结束日期不能早于开始日期")
    before = end + timedelta(days=1)
    return start.strftime("%d-%b-%Y"), before.strftime("%d-%b-%Y")


def resolve_end_date(value: str | None, today: date | None = None) -> str:
    if value and value.strip():
        parse_user_date(value)
        return value.strip()
    resolved_today = today or date.today()
    return resolved_today.strftime("%Y-%m-%d")


def normalize_email(value: str) -> str:
    return value.strip().lower()


def decode_mime_header(value: str | None) -> str:
    if not value:
        return ""
    try:
        return str(make_header(decode_header(value))).strip()
    except Exception:
        return value.strip()


def decode_addresses(value: str | None) -> list[tuple[str, str]]:
    decoded = decode_mime_header(value)
    addresses = []
    for name, address in getaddresses([decoded]):
        if address:
            addresses.append((name.strip().strip('"'), normalize_email(address)))
    return addresses


def strip_reply_prefix(subject: str) -> str:
    cleaned = subject.strip()
    pattern = re.compile(r"^\s*((re|fw|fwd|回复|答复)\s*[:：]\s*)+", re.IGNORECASE)
    while True:
        next_cleaned = pattern.sub("", cleaned).strip()
        if next_cleaned == cleaned:
            return cleaned
        cleaned = next_cleaned


def normalize_subject(subject: str) -> str:
    cleaned = strip_reply_prefix(subject)
    cleaned = re.sub(r"\s+", " ", cleaned)
    return cleaned.lower()


def clean_display_name(name: str) -> str:
    cleaned = decode_mime_header(name)
    cleaned = re.sub(r"[\"'<>]", "", cleaned).strip()
    cleaned = re.sub(r"\s+", " ", cleaned)
    return cleaned


def infer_teacher_name(display_name: str, email_address: str, subject: str, body: str) -> str:
    cleaned = clean_display_name(display_name)
    if cleaned and "@" not in cleaned:
        return strip_teacher_suffix(cleaned)

    for source in (subject, body):
        match = re.search(r"([\u4e00-\u9fff]{2,4})\s*老师", source)
        if match:
            return match.group(1)

    return email_address.split("@", 1)[0]


def strip_teacher_suffix(value: str) -> str:
    cleaned = value.strip()
    cleaned = re.sub(r"\s*(老师|教授|副教授|研究员|导师)$", "", cleaned)
    return cleaned or value.strip()


def extract_text_from_html(html: str) -> str:
    text = re.sub(r"(?is)<(script|style).*?>.*?</\1>", " ", html)
    text = re.sub(r"(?i)<br\s*/?>", "\n", text)
    text = re.sub(r"(?i)</p\s*>", "\n", text)
    text = re.sub(r"(?s)<.*?>", " ", text)
    return unescape(text)


def decode_part_payload(part: Message) -> str:
    payload = part.get_payload(decode=True)
    if payload is None:
        return ""
    charset = part.get_content_charset() or "utf-8"
    try:
        return payload.decode(charset, errors="replace")
    except LookupError:
        return payload.decode("utf-8", errors="replace")


def extract_body(message: Message) -> str:
    plain_parts: list[str] = []
    html_parts: list[str] = []
    if message.is_multipart():
        for part in message.walk():
            content_type = part.get_content_type()
            disposition = (part.get("Content-Disposition") or "").lower()
            if "attachment" in disposition:
                continue
            if content_type == "text/plain":
                plain_parts.append(decode_part_payload(part))
            elif content_type == "text/html":
                html_parts.append(extract_text_from_html(decode_part_payload(part)))
    else:
        content_type = message.get_content_type()
        text = decode_part_payload(message)
        if content_type == "text/html":
            html_parts.append(extract_text_from_html(text))
        else:
            plain_parts.append(text)

    body = "\n".join(part for part in plain_parts if part.strip())
    if not body.strip():
        body = "\n".join(part for part in html_parts if part.strip())
    return clean_body_text(body)


def clean_body_text(text: str) -> str:
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    lines = []
    for raw_line in text.split("\n"):
        line = raw_line.strip()
        if not line:
            continue
        if line.startswith(">"):
            continue
        if re.search(r"^(发件人|发送时间|收件人|主题)\s*[:：]", line):
            continue
        if re.search(r"^-+\s*(Original Message|原始邮件)\s*-+$", line, re.I):
            continue
        lines.append(line)
    return "\n".join(lines)


def parse_email_message(raw: bytes, folder: str) -> EmailMessageRecord:
    message = message_from_bytes(raw)
    subject = decode_mime_header(message.get("Subject"))
    sender_name, sender_email = parseaddr(decode_mime_header(message.get("From")))
    sender = f"{clean_display_name(sender_name)} <{normalize_email(sender_email)}>".strip()
    recipients = decode_addresses(message.get("To"))
    cc_recipients = decode_addresses(message.get("Cc"))
    sent_at = parse_message_date(message.get("Date"))
    body = extract_body(message)
    return EmailMessageRecord(
        folder=folder,
        subject=subject,
        sender=sender,
        recipients=recipients + cc_recipients,
        sent_at=sent_at,
        body=body,
        message_id=(message.get("Message-ID") or "").strip(),
    )


def parse_message_date(value: str | None) -> datetime:
    if value:
        try:
            parsed = parsedate_to_datetime(value)
            if parsed.tzinfo is not None:
                parsed = parsed.astimezone().replace(tzinfo=None)
            return parsed
        except Exception:
            pass
    return datetime.min


def summarize_text(subjects: Sequence[str], bodies: Sequence[str], limit: int = 120) -> str:
    snippets = []
    for body in bodies:
        for line in clean_body_text(body).split("\n"):
            line = re.sub(r"\s+", " ", line).strip()
            if line:
                snippets.append(line)
            if len(snippets) >= 2:
                break
        if snippets:
            break
    base = snippets[0] if snippets else "；".join(subjects[:2])
    if len(base) > limit:
        return base[: limit - 1] + "…"
    return base


def extract_school_and_department(text: str) -> tuple[str, str]:
    schools = re.findall(r"([\u4e00-\u9fff]{2,20}(?:大学|学院|研究院))", text)
    school = schools[0] if schools else "未识别"

    department_patterns = [
        r"([\u4e00-\u9fff]{2,24}(?:学院|系|研究所|实验室|中心|课题组))",
        r"([\u4e00-\u9fff]{2,24}(?:科学|工程|技术|信息|计算机|电子|数学|物理|材料|生命|化学)[\u4e00-\u9fff]{0,12}(?:学院|系))",
    ]
    department = "未识别"
    for pattern in department_patterns:
        matches = re.findall(pattern, text)
        filtered = [item for item in matches if item != school]
        if filtered:
            department = filtered[0]
            break
    return school, department


def sender_email_and_name(sender: str) -> tuple[str, str]:
    name, address = parseaddr(sender)
    if not address and "@" in sender:
        address = sender.strip()
    return normalize_email(address), clean_display_name(name)


def build_grouped_records(
    sent_messages: Iterable[EmailMessageRecord],
    inbox_messages: Iterable[EmailMessageRecord],
) -> list[TeacherThreadRecord]:
    groups: dict[str, TeacherThreadRecord] = {}
    subject_to_emails: dict[str, set[str]] = {}

    for message in sorted(sent_messages, key=lambda item: item.sent_at):
        teacher_recipients = [
            (name, email)
            for name, email in message.recipients
            if email and not email.endswith("@163.com")
        ]
        for name, email_address in teacher_recipients:
            email_address = normalize_email(email_address)
            subject_key = normalize_subject(message.subject)
            subject_to_emails.setdefault(subject_key, set()).add(email_address)
            text = "\n".join([message.subject, name, message.body])
            school, department = extract_school_and_department(text)
            teacher = infer_teacher_name(name, email_address, message.subject, message.body)
            if email_address not in groups:
                groups[email_address] = TeacherThreadRecord(
                    school=school,
                    department=department,
                    teacher=teacher,
                    email=email_address,
                    send_times="",
                    subjects="",
                    summary="",
                    send_count=0,
                )
            group = groups[email_address]
            if group.school == "未识别" and school != "未识别":
                group.school = school
            if group.department == "未识别" and department != "未识别":
                group.department = department
            if group.teacher == email_address.split("@", 1)[0] and teacher:
                group.teacher = teacher
            group.sent_messages.append(message)

    for message in sorted(inbox_messages, key=lambda item: item.sent_at):
        sender_email, sender_name = sender_email_and_name(message.sender)
        candidates = set()
        if sender_email in groups:
            candidates.add(sender_email)
        candidates.update(subject_to_emails.get(normalize_subject(message.subject), set()))
        for email_address in candidates:
            group = groups[email_address]
            if group.teacher == email_address.split("@", 1)[0] and sender_name:
                group.teacher = infer_teacher_name(sender_name, email_address, message.subject, message.body)
            group.replies.append(message)

    records = []
    for email_address, group in groups.items():
        sent_sorted = sorted(group.sent_messages, key=lambda item: item.sent_at)
        replies_sorted = sorted(group.replies, key=lambda item: item.sent_at)
        subjects = unique_preserving_order([message.subject for message in sent_sorted])
        group.send_count = len(sent_sorted)
        group.is_highlighted = group.send_count >= 2
        group.send_times = "\n".join(format_dt(message.sent_at) for message in sent_sorted)
        group.subjects = "\n".join(subjects)
        group.summary = summarize_text(subjects, [message.body for message in sent_sorted])
        group.reply_summary = "\n".join(
            f"{format_dt(reply.sent_at)} {summarize_text([reply.subject], [reply.body], limit=90)}"
            for reply in replies_sorted
        )
        records.append(group)

    return sorted(records, key=lambda item: (item.school, item.department, item.teacher, item.email))


def unique_preserving_order(values: Iterable[str]) -> list[str]:
    seen = set()
    result = []
    for value in values:
        if value not in seen:
            seen.add(value)
            result.append(value)
    return result


def format_dt(value: datetime) -> str:
    return value.strftime("%Y-%m-%d %H:%M")


def update_workbook(workbook_path, records, start_date, end_date):
    with edit_workbook(workbook_path) as (book, main):
        history = ensure_sheet(book, HISTORY_SHEET, HISTORY_HEADERS)
        existing = {tuple(str(v or "") for v in row[:8] + row[9:]) for row in list(history.values)[1:]}
        known = {str(r[3].value or "").strip().lower() for r in main.iter_rows(min_row=2)}
        for record in records:
            # Display names inferred from email are kept in source history; only verified
            # names may be promoted to the main sheet.
            contact = dict(contact=record.email, school=record.school,
                           department="" if record.department == "未识别" else record.department)
            if record.send_count and not record.sent_messages:
                raise ValueError("邮箱更新需要逐封发送凭据，汇总次数无法判断重叠日期段。")
            eligible = record.school not in ("", "未识别") or record.email.lower() in known
            for message in record.sent_messages if eligible else []:
                stamp = message.sent_at.isoformat() if message.sent_at != datetime.min else ""
                record_item(book, main, **contact, kind="sent", subject=message.subject,
                            event_id=message.message_id, sent_at=stamp, source="已发送邮件")
            if eligible:
                known.add(record.email.lower())
            values = summary_row_values(record)
            key = tuple(str(v or "") for v in values + [record.reply_summary])
            if key not in existing:
                history.append(values + [f"{start_date} 至 {end_date}", record.reply_summary])
                style_history_row(history, history.max_row, record.is_highlighted)
                existing.add(key)
        format_sheet(history)


def summary_row_values(record: TeacherThreadRecord) -> list[str | int]:
    summary = record.summary
    if record.reply_summary:
        summary = f"{summary}\n\n回信：\n{record.reply_summary}"
    if record.is_highlighted:
        summary = f"[发送次数>=2] {summary}"
    return [
        record.school,
        record.department,
        record.teacher,
        record.email,
        record.send_times,
        record.subjects,
        summary,
        record.send_count,
    ]


def style_history_row(sheet, row_number: int, highlighted: bool) -> None:
    fill = PatternFill("solid", fgColor="FCE4D6") if highlighted else PatternFill(fill_type=None)
    for cell in sheet[row_number]:
        cell.fill = fill
        cell.alignment = Alignment(vertical="top", wrap_text=True)


def format_sheet(sheet) -> None:
    widths = {
        1: 18,
        2: 22,
        3: 14,
        4: 30,
        5: 22,
        6: 34,
        7: 50,
        8: 10,
        9: 22,
        10: 50,
    }
    sheet.freeze_panes = "A2"
    for index, width in widths.items():
        sheet.column_dimensions[get_column_letter(index)].width = width
    for row in sheet.iter_rows():
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)


def list_mailboxes(connection: imaplib.IMAP4_SSL) -> list[str]:
    status, data = connection.list()
    if status != "OK":
        return []
    names = []
    for item in data:
        if not item:
            continue
        line = item.decode("utf-8", errors="replace")
        names.append(line)
    return names


def mailbox_names_from_list_lines(lines: Sequence[str]) -> list[str]:
    names = []
    for line in lines:
        match = re.search(r'(?:"([^"]+)"|([^\s]+))\s*$', line)
        if match:
            names.append(match.group(1) or match.group(2))
    return names


def mailbox_select_arguments(name: str) -> list[str]:
    if name.startswith('"') and name.endswith('"'):
        unquoted = name[1:-1]
    else:
        unquoted = name
    return unique_preserving_order([f'"{unquoted}"', unquoted])


def select_mailbox(connection: imaplib.IMAP4_SSL, candidates: Sequence[str]) -> str:
    available_lines = list_mailboxes(connection)
    server_names = mailbox_names_from_list_lines(available_lines)
    candidate_text = " ".join(candidates)
    wants_sent = any(name in candidate_text for name in ("已发送", "Sent", "Sent Messages", "Sent Items"))
    wants_inbox = any(name.upper() == "INBOX" or name == "收件箱" for name in candidates)
    sent_like_names = [
        name
        for line, name in zip(available_lines, server_names)
        if wants_sent and ("\\Sent" in line or name in {"&XfJT0ZAB-", "Sent", "Sent Messages", "Sent Items"})
    ]
    inbox_like_names = [
        name for name in server_names if wants_inbox and (name.upper() == "INBOX" or "\\Inbox" in name)
    ]

    attempts = []
    candidate_names = unique_preserving_order(
        [
            *(imap_utf7_encode(candidate) for candidate in candidates),
            *candidates,
            *sent_like_names,
            *inbox_like_names,
        ]
    )

    for option in candidate_names:
        for select_arg in mailbox_select_arguments(option):
            for readonly in (True, False):
                try:
                    status, data = connection.select(select_arg, readonly=readonly)
                except UnicodeEncodeError as exc:
                    attempts.append(f"{select_arg} readonly={readonly}: UnicodeEncodeError {exc}")
                    continue
                except imaplib.IMAP4.error as exc:
                    attempts.append(f"{select_arg} readonly={readonly}: IMAP error {exc}")
                    continue
                attempts.append(f"{select_arg} readonly={readonly}: {status} {data}")
                if status == "OK":
                    return option

    raise RuntimeError(
        "找不到邮箱文件夹。请检查 163 文件夹名称。当前邮箱文件夹：\n"
        + "\n".join(available_lines)
        + "\n\n已尝试选择：\n"
        + "\n".join(attempts)
    )


def imap_utf7_encode(value: str) -> str:
    try:
        import imapclient.imap_utf7  # type: ignore

        return imapclient.imap_utf7.encode(value).decode("ascii")
    except Exception:
        return encode_modified_utf7(value)


def encode_modified_utf7(value: str) -> str:
    result = []
    buffer = []

    def flush_buffer() -> None:
        if not buffer:
            return
        raw = "".join(buffer).encode("utf-16-be")
        import base64

        encoded = base64.b64encode(raw).decode("ascii").rstrip("=").replace("/", ",")
        result.append("&" + encoded + "-")
        buffer.clear()

    for char in value:
        code = ord(char)
        if 0x20 <= code <= 0x7E:
            flush_buffer()
            result.append("&-" if char == "&" else char)
        else:
            buffer.append(char)
    flush_buffer()
    return "".join(result)


def fetch_folder_messages(
    connection: imaplib.IMAP4_SSL,
    folder_candidates: Sequence[str],
    folder_label: str,
    start_date: str,
    end_date: str,
) -> list[EmailMessageRecord]:
    select_mailbox(connection, folder_candidates)
    since, before = build_imap_since_before(start_date, end_date)
    status, data = connection.search(None, "SINCE", since, "BEFORE", before)
    if status != "OK":
        raise RuntimeError(f"{folder_label} 邮件搜索失败")

    ids = data[0].split() if data and data[0] else []
    records = []
    for message_id in ids:
        status, fetched = connection.fetch(message_id, "(BODY.PEEK[])")
        if status != "OK":
            continue
        for part in fetched:
            if isinstance(part, tuple):
                records.append(parse_email_message(part[1], folder_label))
                break
    return records


def read_mailbox(
    email_account: str,
    auth_code: str,
    start_date: str,
    end_date: str,
) -> tuple[list[EmailMessageRecord], list[EmailMessageRecord]]:
    with imaplib.IMAP4_SSL(IMAP_HOST) as connection:
        connection.login(email_account, auth_code)
        sent = fetch_folder_messages(
            connection,
            ["已发送", "Sent", "Sent Messages", "Sent Items"],
            "sent",
            start_date,
            end_date,
        )
        inbox = fetch_folder_messages(
            connection,
            ["INBOX", "收件箱"],
            "inbox",
            start_date,
            end_date,
        )
        return sent, inbox


def prompt_date(label: str) -> str:
    while True:
        value = input(f"{label}（YYYY-MM-DD）：").strip()
        try:
            parse_user_date(value)
            return value
        except ValueError as exc:
            print(exc)


def run_cli(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="读取 163 已发送 + 收件箱，更新套磁邮件 Excel 汇总。")
    parser.add_argument("--email", help="163 邮箱账号（示例格式：example_user@163.com）")
    parser.add_argument("--start", help="开始日期，格式 YYYY-MM-DD")
    parser.add_argument("--end", help="结束日期，格式 YYYY-MM-DD；不填则默认今天")
    parser.add_argument("--output", type=Path, help="本次另选的 Excel 绝对路径")
    args = parser.parse_args(argv)

    try:
        workbook_path = selected_workbook(args.output)
    except (ValueError, OSError) as exc:
        parser.exit(2, f"{exc}\\n")
    email_account = args.email or input("163 邮箱账号：").strip()
    auth_code = getpass.getpass("163 客户端授权码（输入不显示）：")
    start_date = args.start or prompt_date("开始日期")
    end_date = resolve_end_date(args.end)
    build_imap_since_before(start_date, end_date)

    print(f"正在连接 163 IMAP，只读取 {start_date} 至 {end_date} 的已发送和收件箱邮件...")
    try:
        sent, inbox = read_mailbox(email_account, auth_code, start_date, end_date)
    except imaplib.IMAP4.error as exc:
        print("登录或读取失败：请确认 163 已开启 IMAP/SMTP，并使用客户端授权码。")
        print(f"错误信息：{exc}")
        return 2
    except Exception as exc:
        print(f"读取失败：{exc}")
        return 2

    records = build_grouped_records(sent, inbox)
    update_workbook(workbook_path, records, start_date, end_date)
    if workbook_path.is_file():
        mark_workbook_created(workbook_path)
    print(f"完成：读取已发送 {len(sent)} 封、收件箱 {len(inbox)} 封，更新 {len(records)} 位老师。")
    print(f"Excel 文件：{workbook_path.resolve()}")
    return 0


if __name__ == "__main__":
    sys.exit(run_cli())
