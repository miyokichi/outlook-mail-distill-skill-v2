#!/usr/bin/env python3
"""
Best-effort PST/OST reader using pypff/libpff Python bindings.

This script is optional because pypff/libpff availability depends on OS and corporate environment.
If Python bindings are not available, use libpff's `pffexport` command and then parse exported EML/TXT files.

Typical usage:
    python scripts/pff_export_jsonl.py --input archive.pst --output output/pff_records.jsonl --subject GDR --from-contains example.com
    python scripts/pff_export_jsonl.py --input cache.ost --output output/ost_records.jsonl --after 2025-01-01 --max-records 500
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from dataclasses import asdict, dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, Iterable, Optional


@dataclass
class MailRecord:
    source_file: str
    subject: str = ""
    sender: str = ""
    recipients: str = ""
    cc: str = ""
    date: str = ""
    body: str = ""
    attachments: list[str] = field(default_factory=list)
    thread_key: str = ""


def normalize_subject(subject: str) -> str:
    subject = subject or ""
    subject = re.sub(r"^\s*(re|fw|fwd)\s*:\s*", "", subject, flags=re.I)
    subject = re.sub(r"\[[^\]]+\]", "", subject)
    subject = re.sub(r"\s+", " ", subject)
    return subject.strip().lower()


def parse_date(value: str | None) -> Optional[datetime]:
    if not value:
        return None
    for fmt in ["%Y-%m-%d", "%Y/%m/%d", "%Y-%m-%d %H:%M", "%Y/%m/%d %H:%M"]:
        try:
            return datetime.strptime(value, fmt)
        except ValueError:
            pass
    raise ValueError(f"Unsupported date format: {value}. Use YYYY-MM-DD.")


def contains_any(text: str, needles: Iterable[str]) -> bool:
    needles = list(needles)
    if not needles:
        return True
    low = (text or "").lower()
    return any(n.lower() in low for n in needles)


def regex_any(text: str, patterns: Iterable[str]) -> bool:
    patterns = list(patterns)
    if not patterns:
        return True
    return any(re.search(p, text or "", flags=re.I) for p in patterns)


def get_attr(obj: Any, names: list[str], default: str = "") -> str:
    for name in names:
        try:
            value = getattr(obj, name)
            if callable(value):
                value = value()
            if value:
                return str(value)
        except Exception:
            pass
    return default


def get_body(message: Any) -> str:
    # pypff APIs differ by build. Try common properties/methods.
    for name in ["plain_text_body", "html_body", "rtf_body"]:
        try:
            value = getattr(message, name)
            if value:
                return str(value)
        except Exception:
            pass
    for name in ["get_plain_text_body", "get_html_body", "get_rtf_body"]:
        try:
            value = getattr(message, name)()
            if isinstance(value, bytes):
                return value.decode("utf-8", errors="replace")
            if value:
                return str(value)
        except Exception:
            pass
    return ""


def message_to_record(message: Any, source: Path, idx: int) -> MailRecord:
    subject = get_attr(message, ["subject", "get_subject"])
    sender = get_attr(message, ["sender_name", "sender_email_address", "get_sender_name", "get_sender_email_address"])
    recipients = get_attr(message, ["transport_headers", "display_to", "get_transport_headers", "get_display_to"])
    cc = get_attr(message, ["display_cc", "get_display_cc"])
    delivery = get_attr(message, ["delivery_time", "client_submit_time", "get_delivery_time", "get_client_submit_time"])
    body = get_body(message)
    attachments: list[str] = []
    try:
        count = message.number_of_attachments
        for i in range(count):
            att = message.get_attachment(i)
            name = get_attr(att, ["name", "long_filename", "filename", "get_name", "get_long_filename", "get_filename"])
            if name:
                attachments.append(name)
    except Exception:
        pass
    return MailRecord(
        source_file=f"{source}#item={idx}",
        subject=subject,
        sender=sender,
        recipients=recipients,
        cc=cc,
        date=delivery,
        body=body,
        attachments=attachments,
        thread_key=normalize_subject(subject),
    )


def matches(record: MailRecord, args: argparse.Namespace) -> bool:
    if not contains_any(record.subject, args.subject or []):
        return False
    if not regex_any(record.subject, args.subject_regex or []):
        return False
    if not contains_any(record.sender, args.from_contains or []):
        return False
    if not contains_any(record.recipients, args.to_contains or []):
        return False
    if not contains_any(record.cc, args.cc_contains or []):
        return False
    if not contains_any(record.body, args.body_contains or []):
        return False
    # pypff date strings vary. Only filter dates when ISO-like prefix exists.
    after = parse_date(args.after)
    before = parse_date(args.before)
    m = re.search(r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})", record.date or "")
    if (after or before) and m:
        d = datetime(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        if after and d < after:
            return False
        if before and d >= before:
            return False
    return True


def walk_folder(folder: Any) -> Iterable[Any]:
    # Yield messages in current folder.
    try:
        count = folder.number_of_sub_messages
        for i in range(count):
            yield folder.get_sub_message(i)
    except Exception:
        pass
    # Recurse into child folders.
    try:
        folder_count = folder.number_of_sub_folders
        for i in range(folder_count):
            yield from walk_folder(folder.get_sub_folder(i))
    except Exception:
        pass


def import_pypff() -> Any:
    for module_name in ["pypff", "libpff"]:
        try:
            return __import__(module_name)
        except ImportError:
            pass
    print(
        "pypff/libpff Python bindings are not installed. "
        "Use Outlook COM route or install approved libpff bindings. "
        "Alternative: run pffexport and parse the exported files.",
        file=sys.stderr,
    )
    raise SystemExit(2)


def main() -> None:
    parser = argparse.ArgumentParser(description="Best-effort PST/OST to JSONL exporter using pypff/libpff.")
    parser.add_argument("--input", type=Path, required=True, help=".pst or .ost file")
    parser.add_argument("--output", type=Path, required=True, help="Output JSONL file")
    parser.add_argument("--subject", action="append", help="Subject contains text. Repeatable.")
    parser.add_argument("--subject-regex", action="append", help="Subject regex. Repeatable.")
    parser.add_argument("--from-contains", action="append", help="Sender contains text. Repeatable.")
    parser.add_argument("--to-contains", action="append", help="Recipient field contains text. Repeatable.")
    parser.add_argument("--cc-contains", action="append", help="CC contains text. Repeatable.")
    parser.add_argument("--body-contains", action="append", help="Body contains text. Repeatable.")
    parser.add_argument("--after", help="Only records on/after YYYY-MM-DD when parseable.")
    parser.add_argument("--before", help="Only records before YYYY-MM-DD when parseable.")
    parser.add_argument("--max-records", type=int, default=0)
    args = parser.parse_args()

    pypff = import_pypff()
    pff_file = pypff.file()
    pff_file.open(str(args.input))
    root = pff_file.get_root_folder()

    args.output.parent.mkdir(parents=True, exist_ok=True)
    inspected = 0
    exported = 0
    with args.output.open("w", encoding="utf-8") as f:
        for message in walk_folder(root):
            inspected += 1
            record = message_to_record(message, args.input, inspected)
            if not matches(record, args):
                continue
            exported += 1
            f.write(json.dumps(asdict(record), ensure_ascii=False) + "\n")
            if args.max_records and exported >= args.max_records:
                break

    try:
        pff_file.close()
    except Exception:
        pass
    print(f"Inspected {inspected} PFF messages; exported {exported} records -> {args.output}")


if __name__ == "__main__":
    main()
