#!/usr/bin/env python3
"""
Local Outlook mail distillation helper.

This CLI intentionally does not send data to any external service.
It prepares normalized text artifacts that can be reviewed or passed to a local/private LLM.

Supported inputs:
- .eml
- .txt
- .md
- .csv with common mail columns

.msg parsing is not implemented directly because it often requires extra dependencies.
Convert .msg to .eml or .txt first using an approved local tool.
"""

from __future__ import annotations

import argparse
import csv
import email
import json
import re
from collections import defaultdict
from dataclasses import asdict, dataclass, field
from email import policy
from email.message import EmailMessage, Message
from pathlib import Path
from typing import Iterable, List, Optional


@dataclass
class MailRecord:
    source_file: str
    subject: str = ""
    sender: str = ""
    recipients: str = ""
    cc: str = ""
    date: str = ""
    body: str = ""
    attachments: List[str] = field(default_factory=list)
    thread_key: str = ""


def clean_text(text: str) -> str:
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def normalize_subject(subject: str) -> str:
    subject = subject or ""
    subject = re.sub(r"^\s*(re|fw|fwd)\s*:\s*", "", subject, flags=re.I)
    subject = re.sub(r"\[[^\]]+\]", "", subject)
    subject = re.sub(r"\s+", " ", subject)
    return subject.strip().lower()


def extract_body_from_message(msg: Message) -> str:
    if msg.is_multipart():
        parts = []
        for part in msg.walk():
            content_type = part.get_content_type()
            disposition = str(part.get_content_disposition() or "")
            if disposition == "attachment":
                continue
            if content_type == "text/plain":
                try:
                    parts.append(part.get_content())
                except Exception:
                    payload = part.get_payload(decode=True) or b""
                    parts.append(payload.decode(errors="replace"))
        if parts:
            return clean_text("\n\n".join(parts))
    try:
        return clean_text(msg.get_content())
    except Exception:
        payload = msg.get_payload(decode=True) or b""
        return clean_text(payload.decode(errors="replace"))


def parse_eml(path: Path) -> MailRecord:
    with path.open("rb") as f:
        msg = email.message_from_binary_file(f, policy=policy.default)

    attachments: List[str] = []
    if msg.is_multipart():
        for part in msg.walk():
            filename = part.get_filename()
            if filename:
                attachments.append(filename)

    subject = str(msg.get("subject", ""))
    record = MailRecord(
        source_file=str(path),
        subject=subject,
        sender=str(msg.get("from", "")),
        recipients=str(msg.get("to", "")),
        cc=str(msg.get("cc", "")),
        date=str(msg.get("date", "")),
        body=extract_body_from_message(msg),
        attachments=attachments,
        thread_key=normalize_subject(subject),
    )
    return record


def parse_text_mail(path: Path) -> MailRecord:
    text = clean_text(path.read_text(encoding="utf-8", errors="replace"))
    subject = ""
    sender = ""
    recipients = ""
    date = ""

    # Lightweight header extraction for pasted/exported Outlook text.
    header_patterns = {
        "subject": r"^(Subject|件名)\s*[:：]\s*(.+)$",
        "sender": r"^(From|差出人)\s*[:：]\s*(.+)$",
        "recipients": r"^(To|宛先)\s*[:：]\s*(.+)$",
        "date": r"^(Date|Sent|送信日時|日時)\s*[:：]\s*(.+)$",
    }
    for line in text.splitlines()[:80]:
        for key, pattern in header_patterns.items():
            m = re.match(pattern, line, flags=re.I)
            if m:
                if key == "subject":
                    subject = m.group(2).strip()
                elif key == "sender":
                    sender = m.group(2).strip()
                elif key == "recipients":
                    recipients = m.group(2).strip()
                elif key == "date":
                    date = m.group(2).strip()

    if not subject:
        subject = path.stem

    return MailRecord(
        source_file=str(path),
        subject=subject,
        sender=sender,
        recipients=recipients,
        date=date,
        body=text,
        thread_key=normalize_subject(subject),
    )


def parse_csv(path: Path) -> Iterable[MailRecord]:
    with path.open("r", encoding="utf-8-sig", errors="replace", newline="") as f:
        reader = csv.DictReader(f)
        for i, row in enumerate(reader, start=1):
            lower = {k.lower().strip(): v for k, v in row.items() if k}
            subject = lower.get("subject", lower.get("件名", f"{path.stem} row {i}"))
            body = lower.get("body", lower.get("本文", lower.get("content", "")))
            yield MailRecord(
                source_file=f"{path}#row={i}",
                subject=subject,
                sender=lower.get("from", lower.get("差出人", "")),
                recipients=lower.get("to", lower.get("宛先", "")),
                cc=lower.get("cc", ""),
                date=lower.get("date", lower.get("sent", lower.get("日時", ""))),
                body=clean_text(body),
                thread_key=normalize_subject(subject),
            )


def iter_input_files(input_dir: Path) -> Iterable[Path]:
    for path in sorted(input_dir.rglob("*")):
        if path.is_file() and path.suffix.lower() in {".eml", ".txt", ".md", ".csv"}:
            yield path


def parse_command(input_dir: Path, output_jsonl: Path) -> None:
    records: List[MailRecord] = []
    for path in iter_input_files(input_dir):
        suffix = path.suffix.lower()
        if suffix == ".eml":
            records.append(parse_eml(path))
        elif suffix == ".csv":
            records.extend(parse_csv(path))
        else:
            records.append(parse_text_mail(path))

    output_jsonl.parent.mkdir(parents=True, exist_ok=True)
    with output_jsonl.open("w", encoding="utf-8") as f:
        for record in records:
            f.write(json.dumps(asdict(record), ensure_ascii=False) + "\n")

    print(f"Parsed {len(records)} mail records -> {output_jsonl}")


def load_jsonl(path: Path) -> List[MailRecord]:
    records = []
    with path.open("r", encoding="utf-8") as f:
        for line in f:
            if line.strip():
                records.append(MailRecord(**json.loads(line)))
    return records


def keyword_signature(text: str, max_terms: int = 12) -> List[str]:
    text = re.sub(r"https?://\S+", " ", text.lower())
    tokens = re.findall(r"[a-zA-Z0-9_\-]{3,}|[一-龥ぁ-んァ-ン]{2,}", text)
    stop = {
        "the", "and", "for", "with", "from", "this", "that", "you", "are", "was", "were",
        "です", "ます", "する", "した", "して", "こと", "これ", "それ", "ため", "確認", "お願い",
    }
    counts: dict[str, int] = defaultdict(int)
    for token in tokens:
        if token not in stop:
            counts[token] += 1
    return [term for term, _ in sorted(counts.items(), key=lambda kv: (-kv[1], kv[0]))[:max_terms]]


def cluster_command(input_jsonl: Path, output_md: Path) -> None:
    records = load_jsonl(input_jsonl)
    clusters: dict[str, List[MailRecord]] = defaultdict(list)
    for record in records:
        key = record.thread_key or normalize_subject(record.subject) or "uncategorized"
        clusters[key].append(record)

    output_md.parent.mkdir(parents=True, exist_ok=True)
    with output_md.open("w", encoding="utf-8") as f:
        f.write("# Mail clusters\n\n")
        for idx, (key, items) in enumerate(sorted(clusters.items(), key=lambda kv: (-len(kv[1]), kv[0])), start=1):
            combined = "\n".join(item.subject + "\n" + item.body[:1000] for item in items)
            keywords = keyword_signature(combined)
            f.write(f"## Cluster {idx}: {key or 'uncategorized'}\n\n")
            f.write(f"- Mail count: {len(items)}\n")
            f.write(f"- Keywords: {', '.join(keywords)}\n")
            f.write("- Sources:\n")
            for item in items[:20]:
                f.write(f"  - `{item.source_file}` | {item.date} | {item.subject}\n")
            if len(items) > 20:
                f.write(f"  - ... and {len(items) - 20} more\n")
            f.write("\n### Initial interpretation\n\n")
            f.write("Describe the repeated workflow, decision rule, FAQ, or project context represented by this cluster.\n\n")

    print(f"Wrote clusters -> {output_md}")


def redact_command(input_jsonl: Path, output_jsonl: Path) -> None:
    patterns = [
        (r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}", "<EMAIL>"),
        (r"\b\d{2,4}[-/]\d{2,4}[-/]\d{3,4}\b", "<PHONE_OR_ID>"),
        (r"(?i)(password|passwd|token|api[_-]?key|secret)\s*[:=]\s*\S+", r"\1=<REDACTED>"),
    ]
    records = load_jsonl(input_jsonl)
    output_jsonl.parent.mkdir(parents=True, exist_ok=True)
    with output_jsonl.open("w", encoding="utf-8") as f:
        for record in records:
            data = asdict(record)
            for field in ["subject", "sender", "recipients", "cc", "body"]:
                value = data.get(field, "") or ""
                for pattern, repl in patterns:
                    value = re.sub(pattern, repl, value)
                data[field] = value
            f.write(json.dumps(data, ensure_ascii=False) + "\n")
    print(f"Wrote redacted records -> {output_jsonl}")


def main() -> None:
    parser = argparse.ArgumentParser(description="Distill Outlook mail exports into structured AI-skill inputs.")
    sub = parser.add_subparsers(dest="command", required=True)

    p_parse = sub.add_parser("parse", help="Parse mail files into JSONL records")
    p_parse.add_argument("input_dir", type=Path)
    p_parse.add_argument("output_jsonl", type=Path)

    p_cluster = sub.add_parser("cluster", help="Create a rough Markdown cluster report")
    p_cluster.add_argument("input_jsonl", type=Path)
    p_cluster.add_argument("output_md", type=Path)

    p_redact = sub.add_parser("redact", help="Redact common sensitive tokens from JSONL records")
    p_redact.add_argument("input_jsonl", type=Path)
    p_redact.add_argument("output_jsonl", type=Path)

    args = parser.parse_args()
    if args.command == "parse":
        parse_command(args.input_dir, args.output_jsonl)
    elif args.command == "cluster":
        cluster_command(args.input_jsonl, args.output_md)
    elif args.command == "redact":
        redact_command(args.input_jsonl, args.output_jsonl)


if __name__ == "__main__":
    main()
