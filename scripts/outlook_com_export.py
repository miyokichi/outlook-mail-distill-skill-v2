#!/usr/bin/env python3
"""
Export mail records from the installed Outlook application via COM.

Windows only. Requires:
    pip install pywin32

Typical usage:
    python scripts/outlook_com_export.py --folder Inbox --config config/filter_config.example.json --output output/outlook_com_records.jsonl
    python scripts/outlook_com_export.py --store "Mailbox - Your Name" --folder "AI蒸留対象" --subject "GDR" --from-contains example.com --output output/filtered.jsonl

Notes:
- This reads whatever Outlook can see: Exchange mailbox, PST mounted in Outlook, and OST-backed cached folders.
- For large mailboxes, filter by folder/date/subject/sender first.
- Output schema is compatible with distill_outlook_mail.py redact/cluster.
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


def load_config(path: Optional[Path]) -> dict[str, Any]:
    if not path:
        return {}
    return json.loads(path.read_text(encoding="utf-8"))


def split_values(values: Optional[list[str] | str]) -> list[str]:
    if values is None:
        return []
    if isinstance(values, str):
        return [values]
    return [v for v in values if v]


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


def item_matches(item: Any, cfg: dict[str, Any]) -> bool:
    subject = str(getattr(item, "Subject", "") or "")
    sender = str(getattr(item, "SenderEmailAddress", "") or getattr(item, "SenderName", "") or "")
    to = str(getattr(item, "To", "") or "")
    cc = str(getattr(item, "CC", "") or "")
    body = str(getattr(item, "Body", "") or "")

    if not contains_any(subject, split_values(cfg.get("subject_contains"))):
        return False
    if not regex_any(subject, split_values(cfg.get("subject_regex"))):
        return False
    if not contains_any(sender, split_values(cfg.get("from_contains"))):
        return False
    if not contains_any(to, split_values(cfg.get("to_contains"))):
        return False
    if not contains_any(cc, split_values(cfg.get("cc_contains"))):
        return False
    if not contains_any(body, split_values(cfg.get("body_contains"))):
        return False

    after = parse_date(cfg.get("after"))
    before = parse_date(cfg.get("before"))
    received = getattr(item, "ReceivedTime", None) or getattr(item, "SentOn", None)
    if received:
        # pywin32 datetime can be timezone-aware; compare as naive local time.
        received_dt = datetime(received.year, received.month, received.day, received.hour, received.minute, received.second)
        if after and received_dt < after:
            return False
        if before and received_dt >= before:
            return False
    return True


def find_store(namespace: Any, store_name: Optional[str]) -> Any:
    if not store_name:
        return namespace.GetDefaultFolder(6).Parent  # 6 = olFolderInbox
    for store in namespace.Folders:
        if store_name.lower() in str(store.Name).lower():
            return store
    names = [str(s.Name) for s in namespace.Folders]
    raise SystemExit(f"Store not found: {store_name}. Available stores: {names}")


def find_folder(root: Any, folder_path: str) -> Any:
    parts = [p for p in re.split(r"[\\/]+", folder_path) if p]
    folder = root
    # Allow specifying root name or not.
    if parts and parts[0].lower() == str(root.Name).lower():
        parts = parts[1:]
    for part in parts:
        next_folder = None
        for child in folder.Folders:
            if str(child.Name).lower() == part.lower():
                next_folder = child
                break
        if next_folder is None:
            children = [str(c.Name) for c in folder.Folders]
            raise SystemExit(f"Folder not found under {folder.Name}: {part}. Children: {children}")
        folder = next_folder
    return folder


def iter_mail_items(folder: Any, recursive: bool) -> Iterable[Any]:
    items = folder.Items
    try:
        items.Sort("[ReceivedTime]", True)
    except Exception:
        pass
    for item in items:
        # 43 = olMail. Skip meetings/tasks/etc.
        if getattr(item, "Class", None) == 43:
            yield item
    if recursive:
        for child in folder.Folders:
            yield from iter_mail_items(child, recursive=True)


def export_attachment_names(item: Any) -> list[str]:
    names: list[str] = []
    try:
        attachments = item.Attachments
        for i in range(1, attachments.Count + 1):
            names.append(str(attachments.Item(i).FileName))
    except Exception:
        pass
    return names


def save_attachments(item: Any, base_dir: Path, record_index: int) -> list[str]:
    saved: list[str] = []
    base_dir.mkdir(parents=True, exist_ok=True)
    try:
        attachments = item.Attachments
        for i in range(1, attachments.Count + 1):
            att = attachments.Item(i)
            safe_name = re.sub(r"[^A-Za-z0-9_.\-一-龥ぁ-んァ-ン]", "_", str(att.FileName))
            out = base_dir / f"{record_index:06d}_{safe_name}"
            att.SaveAsFile(str(out))
            saved.append(str(out))
    except Exception as exc:
        saved.append(f"<ATTACHMENT_SAVE_ERROR: {exc}>")
    return saved


def item_to_record(item: Any, idx: int, cfg: dict[str, Any]) -> MailRecord:
    subject = str(getattr(item, "Subject", "") or "")
    date_value = getattr(item, "ReceivedTime", None) or getattr(item, "SentOn", None)
    attachments = export_attachment_names(item) if cfg.get("include_attachments", False) else []
    if cfg.get("save_attachments", False):
        attachments = save_attachments(item, Path(cfg.get("attachment_dir", "output/attachments")), idx)
    entry_id = str(getattr(item, "EntryID", "") or "")[:32]
    return MailRecord(
        source_file=f"outlook-com:{entry_id or idx}",
        subject=subject,
        sender=str(getattr(item, "SenderEmailAddress", "") or getattr(item, "SenderName", "") or ""),
        recipients=str(getattr(item, "To", "") or ""),
        cc=str(getattr(item, "CC", "") or ""),
        date=str(date_value or ""),
        body=str(getattr(item, "Body", "") or ""),
        attachments=attachments,
        thread_key=normalize_subject(subject),
    )


def main() -> None:
    parser = argparse.ArgumentParser(description="Export Outlook visible mail items to JSONL for skill distillation.")
    parser.add_argument("--store", help="Mailbox/PST root display name. Defaults to the default Inbox store.")
    parser.add_argument("--folder", default="Inbox", help="Folder path under the store, e.g. Inbox or AI蒸留対象 or Inbox/ProjectA")
    parser.add_argument("--recursive", action="store_true", help="Read subfolders recursively.")
    parser.add_argument("--config", type=Path, help="JSON filter config file.")
    parser.add_argument("--output", type=Path, required=True, help="Output JSONL file.")
    parser.add_argument("--subject", action="append", help="Subject must contain this text. Can be repeated.")
    parser.add_argument("--from-contains", action="append", help="Sender name/address must contain this text. Can be repeated.")
    parser.add_argument("--to-contains", action="append", help="To field must contain this text. Can be repeated.")
    parser.add_argument("--cc-contains", action="append", help="CC field must contain this text. Can be repeated.")
    parser.add_argument("--body-contains", action="append", help="Body must contain this text. Can be repeated.")
    parser.add_argument("--after", help="Only items received on/after YYYY-MM-DD.")
    parser.add_argument("--before", help="Only items received before YYYY-MM-DD.")
    parser.add_argument("--max-records", type=int, help="Maximum records to export.")
    args = parser.parse_args()

    cfg = load_config(args.config)
    if args.subject:
        cfg["subject_contains"] = args.subject
    if args.from_contains:
        cfg["from_contains"] = args.from_contains
    if args.to_contains:
        cfg["to_contains"] = args.to_contains
    if args.cc_contains:
        cfg["cc_contains"] = args.cc_contains
    if args.body_contains:
        cfg["body_contains"] = args.body_contains
    if args.after:
        cfg["after"] = args.after
    if args.before:
        cfg["before"] = args.before
    if args.max_records:
        cfg["max_records"] = args.max_records

    try:
        import win32com.client  # type: ignore
    except ImportError:
        print("pywin32 is required. Install with: pip install pywin32", file=sys.stderr)
        raise SystemExit(2)

    outlook = win32com.client.Dispatch("Outlook.Application")
    namespace = outlook.GetNamespace("MAPI")
    root = find_store(namespace, args.store)
    folder = find_folder(root, args.folder)

    args.output.parent.mkdir(parents=True, exist_ok=True)
    count = 0
    inspected = 0
    max_records = int(cfg.get("max_records") or 0)
    with args.output.open("w", encoding="utf-8") as f:
        for item in iter_mail_items(folder, recursive=args.recursive):
            inspected += 1
            if not item_matches(item, cfg):
                continue
            count += 1
            record = item_to_record(item, count, cfg)
            f.write(json.dumps(asdict(record), ensure_ascii=False) + "\n")
            if max_records and count >= max_records:
                break

    print(f"Inspected {inspected} Outlook mail items; exported {count} records -> {args.output}")


if __name__ == "__main__":
    main()
