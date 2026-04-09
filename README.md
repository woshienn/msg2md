# msg2md

Local tool to export Outlook emails into Markdown files.

## Status

Implemented:
- Subject normalization and subject-based grouping
- Group part split (time gap / participant overlap)
- Markdown rendering with per-mail attachment metadata
- Incremental export state store
- Windows local Outlook client (win32com) for mail traversal
- On-demand attachment download by message-id or subject-file

## Requirements

- Python 3.12+
- pytest
- Windows + Outlook (for real export/fetch)
- `pywin32` (for real Outlook COM integration)

## Install (Windows)

```bash
pip install pywin32
```

## Run tests

```bash
python3 -m pytest -q
```

## Export all mails to markdown

```bash
python3 main.py export \
  --output ./exports/md \
  --state ./exports/state/state.json \
  --index ./exports/state/attachment-index.json
```

Export with date range filter (`YYYY-MM-DD`, inclusive):

```bash
python3 main.py export \
  --output ./exports/md \
  --state ./exports/state/state.json \
  --index ./exports/state/attachment-index.json \
  --since 2026-01-01 \
  --until 2026-01-31
```

Export only selected folders:

```bash
python3 main.py export \
  --output ./exports/md \
  --state ./exports/state/state.json \
  --index ./exports/state/attachment-index.json \
  --folders Inbox Archive/2026
```

Date filter behavior:
- `--since` starts at `00:00:00` UTC on the given day.
- `--until` ends at `23:59:59` UTC on the given day (full-day inclusive).
- Both options are optional and can be used independently.

## Fetch attachments on demand

By message id:

```bash
python3 main.py fetch-attachments \
  --output ./exports/attachments \
  --index ./exports/state/attachment-index.json \
  --by message-id \
  --value <MESSAGE_ID>
```

By subject markdown file:

```bash
python3 main.py fetch-attachments \
  --output ./exports/attachments \
  --index ./exports/state/attachment-index.json \
  --by subject-file \
  --value ./exports/md/topic__part1.md
```
