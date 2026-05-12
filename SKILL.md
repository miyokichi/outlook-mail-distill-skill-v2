# Outlook Mail Distillation Skill

## Purpose

This skill converts Outlook mail into structured, reviewable artifacts that can be distilled into AI skills, operating procedures, FAQ, decision rules, and domain-specific knowledge.

Use this skill when the user wants to:

- Extract useful knowledge from Outlook mail threads.
- Build a `SKILL.md` from historical business emails.
- Filter email by subject, sender, recipient, CC, body keywords, and date.
- Read mail visible in Outlook, including Exchange/OST-backed folders and mounted PST files.
- Best-effort parse PST/OST files directly when approved dependencies are available.
- Redact sensitive data before passing content to an LLM.
- Cluster email threads into candidate knowledge topics.

## Safety and confidentiality rules

- Do not send raw company email to external services unless explicitly approved by the user and their organization.
- Prefer local execution and local/private LLMs.
- Do not ingest an entire mailbox by default. Filter first.
- Do not save attachments unless the user explicitly needs them.
- Treat `redact` output as a first pass, not as a complete security review.
- For corporate mail, prefer a curated Outlook folder such as `AI蒸留対象` over a full Inbox export.

## Ingestion routes

### Route A: Outlook application direct extraction, recommended on Windows

Use `scripts/outlook_com_export.py` when Outlook is installed and the target mailbox/folder/PST/OST is visible in the Outlook UI.

Requirements:

```bash
pip install pywin32
```

Example:

```bash
python scripts/outlook_com_export.py \
  --folder "AI蒸留対象" \
  --subject "GDR" \
  --from-contains "example.com" \
  --after 2025-01-01 \
  --max-records 500 \
  --output output/outlook_records.jsonl
```

Use this route for most Windows corporate environments because it lets Outlook handle Exchange/OST/PST access.

### Route B: PST/OST direct file parsing

Use `scripts/pff_export_jsonl.py` only when libpff/pypff Python bindings are installed and approved.

Example:

```bash
python scripts/pff_export_jsonl.py \
  --input archive.pst \
  --subject "DRC" \
  --from-contains "example.com" \
  --output output/pff_records.jsonl
```

Notes:

- PST support is more realistic than OST support.
- OST can be incomplete, encrypted, tied to a profile, or only partially synchronized.
- If direct OST parsing fails, use Route A through Outlook.

### Route C: pffexport then parse

Use `scripts/pffexport_then_parse.py` when the `pffexport` command from libpff tools is available.

Example:

```bash
python scripts/pffexport_then_parse.py \
  --input archive.pst \
  --export-dir output/pffexported \
  --jsonl output/pffexported_records.jsonl
```

### Route D: Existing EML/TXT/MD/CSV files

Use the original parser:

```bash
python scripts/distill_outlook_mail.py parse input_mails output/mail_records.jsonl
```

## Filter model

The ingestion scripts support these filters:

- `subject_contains`
- `subject_regex`
- `from_contains`
- `to_contains`
- `cc_contains`
- `body_contains`
- `after`
- `before`
- `max_records`

CLI examples:

```bash
python scripts/outlook_com_export.py \
  --folder "Inbox/ProjectA" \
  --subject "不良解析" \
  --to-contains "device-team" \
  --after 2025-04-01 \
  --before 2026-01-01 \
  --output output/filtered.jsonl
```

Config file example:

```json
{
  "subject_contains": ["GDR", "不良解析", "DRC"],
  "from_contains": ["example.com"],
  "to_contains": [],
  "cc_contains": [],
  "body_contains": [],
  "after": "2025-01-01",
  "before": "2026-12-31",
  "max_records": 500,
  "include_attachments": false,
  "save_attachments": false
}
```

## Distillation workflow

1. Create a curated Outlook folder, for example `AI蒸留対象`.
2. Copy only relevant mails into that folder.
3. Export records with Outlook COM or PST/OST parser.
4. Redact records.
5. Cluster records.
6. Review clusters manually.
7. Use `templates/knowledge_extraction_prompt.md` to extract operational knowledge.
8. Use `templates/skill_generation_prompt.md` to generate a final domain-specific `SKILL.md`.

Commands:

```bash
python scripts/outlook_com_export.py --folder "AI蒸留対象" --output output/outlook_records.jsonl
python scripts/distill_outlook_mail.py redact output/outlook_records.jsonl output/outlook_records.redacted.jsonl
python scripts/distill_outlook_mail.py cluster output/outlook_records.redacted.jsonl output/clusters.md
```

## Output schema

All ingestion routes produce JSONL records compatible with the downstream parser:

```json
{
  "source_file": "outlook-com:...",
  "subject": "...",
  "sender": "...",
  "recipients": "...",
  "cc": "...",
  "date": "...",
  "body": "...",
  "attachments": [],
  "thread_key": "..."
}
```

## Failure handling

- If Outlook COM fails, confirm Outlook is installed, logged in, and the folder is visible.
- If folder lookup fails, specify `--store` and exact `--folder` path.
- If pypff/libpff import fails, use Outlook COM or `pffexport`.
- If OST parsing is incomplete, open the mailbox in Outlook, confirm full synchronization, and use Route A.
- If extraction is too slow, narrow by folder/date/subject/sender first.

## Best practice for skill creation

The skill should not summarize every email. It should extract stable, reusable knowledge:

- decision criteria
- required input information
- recurring workflows
- exception handling
- domain terms
- escalation rules
- FAQ
- templates for replies or requests
- known pitfalls and anti-patterns
