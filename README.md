# msg2md

Local tool to export Outlook emails into Markdown files.

## Status

Implemented:
- Subject normalization and subject-based grouping
- Group part split (time gap / participant overlap)
- Markdown rendering with per-mail attachment metadata and attachment links
- HTML mail body conversion (including HTML tables -> Markdown tables)
- Reply history trimming to avoid duplicate thread content
- Incremental export state store
- Windows local Outlook client (win32com) for mail traversal
- On-demand attachment download by message-id or subject-file
- Export by date folder (`YYYY-MM-DD`) with optional in-export attachment download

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
- Default timezone is local machine timezone (`--timezone local`).
- `--since` starts at `00:00:00` on the given day in selected timezone.
- `--until` ends at `23:59:59` on the given day in selected timezone (full-day inclusive).
- Use `--timezone utc` for UTC-based filtering and rendering.
- Both options are optional and can be used independently.

Output structure:
- Markdown files are exported under date folders:
  - `OUTPUT/YYYY-MM-DD/<group>.md`

Export with explicit timezone mode:

```bash
python3 main.py export \
  --output ./exports/md \
  --state ./exports/state/state.json \
  --index ./exports/state/attachment-index.json \
  --timezone utc
```

Export and download attachments at the same time:

```bash
python3 main.py export \
  --output ./exports/md \
  --state ./exports/state/state.json \
  --index ./exports/state/attachment-index.json \
  --with-attachments
```

When `--with-attachments` is enabled:
- Attachments are placed in the same date folder as markdown:
  - `OUTPUT/YYYY-MM-DD/<group>.attachments/<message_id>/...`
- Markdown attachment list uses relative clickable links to downloaded files.

## Reply History Trimming

The tool automatically removes quoted reply history from email bodies to prevent duplicate content within the same thread. Recognizes:
- "-----Original Message-----" delimiters
- "On ... wrote:" patterns (English and Chinese)
- Reply header blocks (From/Sent/To/Subject/Date)
- Quoted reply headers (> From: ...)

Trimming requires at least 3 canonical headers to avoid false positives.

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
