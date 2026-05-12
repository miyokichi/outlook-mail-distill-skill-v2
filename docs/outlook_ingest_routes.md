# Outlook ingest routes

This skill supports three ingestion routes.

## Route A: Outlook application via COM, recommended on Windows

Use this when Outlook is installed and the mailbox/PST/OST is visible in Outlook.

Pros:
- Most reliable for corporate Windows environments.
- Can use Outlook's own profile, folders, and cached OST.
- Supports subject/sender/recipient/date filters.

Cons:
- Windows + desktop Outlook required.
- Outlook security/profile state can affect execution.

## Route B: PST/OST file via libpff/pypff

Use this when you have a local `.pst` or `.ost` file and an approved libpff/pypff installation.

Pros:
- Does not require Outlook UI automation.
- Can operate on an exported archive.

Cons:
- libpff/pypff installation may be hard on Windows.
- OST files can be incomplete, encrypted, or tied to a profile.
- Some message fields may be missing depending on file state.

## Route C: PST/OST export using pffexport

Use this when the `pffexport` command is available. It exports items from PST/OST to files, which can then be parsed with the normal `parse` command.

Pros:
- Simple and robust if libpff tools are already installed.

Cons:
- Additional conversion step.
- Output structure varies by pffexport version.
