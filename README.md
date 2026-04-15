# msg2md

Local tool to export Outlook emails into Markdown files.

## Status

Implemented:
- Subject normalization and subject-based grouping
- One subject folder per normalized topic with a single date-range markdown file (`YYYY.MM.DD-YYYY.MM.DD.md`)
- Markdown rendering with per-mail attachment metadata and attachment links
- HTML mail body conversion (including HTML tables -> Markdown tables)
- Reply history trimming + duplicate content trimming within the same thread
- Incremental export state store
- Windows local Outlook client (win32com) for mail traversal
- On-demand attachment download by `message-id` or `subject-file`
- Optional in-export attachment download into per-message `_attachments` directories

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
- Markdown files are exported under subject folders:
  - `OUTPUT/<normalized-subject>/<YYYY.MM.DD-YYYY.MM.DD>.md`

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
- Attachments are placed in each subject folder under `_attachments` with hashed message directories:
  - `OUTPUT/<normalized-subject>/_attachments/m_<message-hash>/...`
- Markdown attachment list uses relative clickable links to downloaded files.

## Reply History Trimming

The tool automatically removes quoted reply history from email bodies to prevent duplicate content within the same thread. It recognizes:
- "-----Original Message-----" delimiters
- "On ... wrote:" / "在 ... 写道：" patterns
- Canonical reply header blocks (`From/Sent/To/Subject/Date`, requires at least 3 header lines with date + sender + recipient/subject)
- Loose history marker lines like `From:` / `收件人：` when they appear in reply-like context (for example quoted lines or after a blank separator)
- Embedded `Message-ID:` lines that match another mail in the same subject group when nearby reply-header context exists

These guards are designed to reduce false positives when normal body text contains words like `From:`.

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
  --value ./exports/md/topic/2026.04.12-2026.05.12.md
```

`--by subject-file` accepts both legacy `<group>.md` style and current `<subject>/<date-range>.md` style paths.
