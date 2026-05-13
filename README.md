# msg2md

Local tool to export Outlook emails into Markdown files.

## Status

Implemented:
- Subject normalization and subject-based grouping
- One subject folder per normalized topic with a single date-range markdown file (`YYYY.MM.DD-YYYY.MM.DD.md`)
- Markdown rendering with explicit per-mail sections (`## Mail N`, `### Attachments`, `### Body`)
- HTML mail body conversion (including HTML tables -> Markdown tables)
- Embedded Outlook history expansion into synthetic `Mail N` sections when a single mail body contains structured historical messages
- Reply history trimming + duplicate content trimming within the same thread
- Embedded-header parsing for English and Chinese Outlook reply headers (`From/To/Cc/Subject/Sent/Date`, `发件人/收件人/抄送/主题/发送时间/日期`)
- Incremental export state store with batched state/index updates per export run
- Windows local Outlook client (win32com) for mail traversal
- On-demand attachment download by `message-id` or `subject-file`
- Optional in-export attachment download beside each subject markdown export with stable hashed filenames
- **Windows GUI** (tkinter) for visual export with real-time progress
- **Streaming batch export** for large mailboxes with controlled memory usage
- **Newest-first Outlook export** in 50-mail streaming batches per folder

## Requirements

- Python 3.12+
- Windows + Outlook (for real export/fetch with `--source outlook`)
- `readpst` from `libpst` (optional, only for offline `.pst` export)

## Install with a clean Python environment

Create and activate a fresh virtual environment first.

### Windows (PowerShell)

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
```

### Windows (cmd)

```bat
py -3.12 -m venv .venv
.\.venv\Scripts\activate.bat
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
```

### macOS / Linux

```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
```

Notes:
- `requirements.txt` contains runtime Python packages only.
- `pywin32` is installed only on Windows.
- If you want to run tests in a fresh environment, install pytest separately:

```bash
python -m pip install pytest
```

Optional PST support requires the `readpst` command from `libpst`:

- Ubuntu/Debian: `sudo apt-get install readpst`
- macOS (Homebrew): `brew install libpst`
- Windows:
  1. install a Windows build that includes `readpst.exe` from https://sourceforge.net/projects/ezwinports/
  2. add the folder containing `readpst.exe` to your system `PATH`
  3. open a new terminal and verify with `readpst -h`

## Run tests

```bash
python3 -m pytest -q
```

## Build EXE (Windows)

To build a standalone executable for Windows, it is recommended to use a virtual environment to keep the package size small.

### 1. Set up a clean environment

```powershell
# Create and activate venv
python -m venv .venv
.\.venv\Scripts\Activate.ps1

# Install required dependencies
pip install --upgrade pip
pip install pyinstaller pywin32 extract-msg
```

### 2. Build using Spec file (Recommended)

If you have a `.spec` file in the `release_bundle` directory:

```powershell
pyinstaller release_bundle/msg2md-gui.spec
```

### 3. Build manually

To build the GUI version from scratch:

```powershell
pyinstaller --onefile --windowed --name msg2md-gui gui_launcher.py
```

To build the CLI version:

```powershell
pyinstaller --onefile --name msg2md main.py
```

Output EXE path:
- `dist\msg2md-gui.exe`
- `dist\msg2md.exe`

Notes:
- Use `--windowed` (or `-w`) for the GUI to avoid a console window appearing.
- Ensure all source files are in the `release_bundle` folder before running PyInstaller if your spec file points there.
- The `dist/` folder will contain your final `.exe`.

Export all mails to markdown using local Outlook:

```bash
python3 main.py export \
  --output ./exports/md \
  --state ./exports/state/state.json \
  --index ./exports/state/attachment-index.json
```

Export Outlook in 50-mail streaming batches, newest first within each folder:

```bash
python3 main.py export \
  --output ./exports/md \
  --state ./exports/state/state.json \
  --index ./exports/state/attachment-index.json \
  --streaming \
  --batch-size 50
```

Export from offline `.msg` files:

```bash
python3 main.py export \
  --source msg \
  --input ./exports/raw-msg \
  --output ./exports/md \
  --state ./exports/state/state.json \
  --index ./exports/state/attachment-index.json
```

Export from offline `.pst` file:

```bash
python3 main.py export \
  --source pst \
  --input ./archive.pst \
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
- Default source is Outlook COM (`--source outlook`).
- For offline sources, use `--source msg --input <file-or-directory>` or `--source pst --input <pst-file>`.
- PST export shells out to `readpst`, extracts the PST into a temporary `.eml` tree, then reads those `.eml` files.
- Large PST files therefore need enough temporary disk space during export.
- Default timezone is local machine timezone (`--timezone local`).
- `--since` starts at `00:00:00` on the given day in selected timezone.
- `--until` ends at `23:59:59` on the given day in selected timezone (full-day inclusive).
- Use `--timezone utc` for UTC-based filtering and rendering.
- Both options are optional and can be used independently.
- `--streaming` is available for all sources (`outlook`, `msg`, `pst`).
- In Outlook source, streaming prefers newer mail first within each matched Outlook folder.
- Stopping or interrupting a streaming export preserves completed batches through the existing state store.

Output structure:
- Markdown files are exported under subject folders:
  - `OUTPUT/<normalized-subject>/<YYYY.MM.DD-YYYY.MM.DD>.md`
- The filename date range is based on the rendered mail range for that export.
  - For normal grouped threads, this is the earliest and latest real message in the group.
  - For a single mail expanded from embedded history, this range also includes parsed embedded-history dates when available.

Example rendered thread:

```md
# Design Review

- Group: design review
- Mail count: 2

## Mail 1
- Message-ID: <2@example.com>
- Subject: RE: Design Review
- From: b@example.com
- To: a@example.com
- Date: 2026-04-22T09:00:00+08:00
- Attachment count: 0

### Body
Latest update

---

## Mail 2
- Message-ID: <1@example.com>
- Subject: Design Review
- From: a@example.com
- To: b@example.com
- Date: 2026-04-21T18:00:00+08:00
- Attachment count: 0

### Body
Original decision
```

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
- Attachments are placed directly in the same subject folder as the exported markdown file.
- Saved filenames are stable and collision-safe: `<original-stem>_<message-hash><suffix>`.
- Markdown attachment list uses relative clickable links to those files.

## Windows auto-start and scheduled run

These commands are supported on Windows only.

Enable auto-start on Windows login:

```powershell
.\dist\msg2md.exe startup enable --exe ".\dist\msg2md.exe"
```

Disable auto-start:

```powershell
.\dist\msg2md.exe startup disable
```

Enable daily scheduled run at 09:30:

```powershell
.\dist\msg2md.exe schedule enable \
  --exe ".\dist\msg2md.exe" \
  --time 09:30 \
  --args "export --output C:\\msg2md\\md --state C:\\msg2md\\state\\state.json --index C:\\msg2md\\state\\attachment-index.json --streaming --batch-size 50"
```

Disable scheduled run:

```powershell
.\dist\msg2md.exe schedule disable
```

Optional customization:
- startup app name: `startup enable --app-name my-msg2md`
- schedule task name: `schedule enable --task-name my-msg2md-daily`

Example with attachments and embedded history expansion:

```md
# Topic

- Group: topic
- Mail count: 2

## Mail 1
- Message-ID: <2@example.com>
- Subject: RE: Topic
- From: b@example.com
- To: a@example.com
- Date: 2026-04-22T01:00:00+00:00
- Attachment count: 1

### Attachments
- [spec.pdf](spec_abcd1234.pdf) (12345 bytes)

### Body
Latest update

---

## Mail 2
- Message-ID: <1@example.com>
- Subject: Topic
- From: a@example.com
- To: b@example.com
- Date: 2026-04-16T09:27:00+00:00
- Attachment count: 0

### Body
Old content
```

## Reply History Trimming

The tool automatically removes quoted reply history from email bodies to prevent duplicate content within the same thread. It recognizes:
- `-----Original Message-----` / `-----原始邮件-----` delimiters
- `On ... wrote:` / `在 ... 写道：` patterns
- Canonical reply header blocks (`From/Sent/To/Cc/Subject/Date`, requires at least 3 structured header lines)
- Loose history marker lines like `From:` / `收件人：` / `Importance:` when they appear in reply-like context
- Embedded `Message-ID:` lines that match another mail in the same subject group when nearby reply-header context exists
- Wrapped embedded header continuation lines, including folded date/time and recipient lines

For single top-level mails, the renderer can also expand structured embedded Outlook history into separate synthetic mail sections. In that mode:
- historical header fields are promoted into the synthetic mail metadata instead of staying in `### Body`
- duplicate historical content is trimmed when the same content already exists elsewhere in the rendered thread
- `### Attachments` is only emitted when attachments exist for that mail section

These guards are designed to reduce false positives when normal body text contains words like `From:`.

## Windows GUI

Launch the GUI from the command line:

```bash
python3 -m gui
```

Or double-click `gui_launcher.py` on Windows.

GUI features:
- Browse for output directory
- Source selection: `outlook`, `msg`, or `pst`
- Input path picker for offline sources (`.msg` file / `.msg` directory / `.pst` file)
- Date range filtering (optional)
- Folder selection (optional, Outlook source only)
- Timezone mode (local / UTC)
- Export attachments toggle
- **Streaming mode** toggle (recommended for 1000+ emails)
- Real-time progress bar and log output
- Start / Stop controls
- **Automation submenu**: open `Actions -> Automation...` to configure Windows startup and daily schedule with structured options (no manual args typing)

GUI source behavior:
- `outlook`: no input path required; folder selection remains available.
- `msg`: input path is required and can be either a single `.msg` file or a directory scanned recursively for `.msg` files.
- `pst`: input path is required and must be a single `.pst` file.
- When using `msg` or `pst`, folder selection is disabled because filtering is handled by the offline source itself.
- PST mode requires `readpst` to be installed and available on `PATH`.

The GUI runs export in a background thread so the interface stays responsive. Stop gracefully halts after the current batch completes.

GUI automation flow (Windows):
- Open `Actions -> Automation...`
- Set EXE path, startup/task name, daily time
- Choose export options: output/source/input/timezone/export mode/streaming/batch size/attachments/date range/folders
- Click one of: `Enable Startup`, `Disable Startup`, `Enable Schedule`, `Disable Schedule`
- The app generates the command arguments automatically from selected options

## Streaming Export (Large Mailboxes)

For mailboxes with thousands of emails, use streaming mode to control memory usage and get incremental progress feedback.

```python
from optimized_export import StreamingExporter
from outlook_client import LocalOutlookClient

exporter = StreamingExporter(batch_size=500)
stats = exporter.export_streaming(
    output_dir=Path("./exports/md"),
    state_path=Path("./exports/state/state.json"),
    index_path=Path("./exports/state/attachment-index.json"),
    source=LocalOutlookClient(),
    progress_callback=lambda total, processed, subject, msg: print(msg),
)
print(f"Exported {stats.total_exported} mails in {stats.total_elapsed_seconds:.1f}s")
```

Streaming mode:
- Processes emails in configurable batches (default 500)
- Delegates each batch to `main.py`'s well-tested `export_all()` for full correctness
- Saves incremental state after each batch
- Supports stop/resume
- Reports real-time progress via callback

## Fetch attachments on demand

By message id using local Outlook:

```bash
python3 main.py fetch-attachments \
  --output ./exports/attachments \
  --index ./exports/state/attachment-index.json \
  --by message-id \
  --value <MESSAGE_ID>
```

By message id from offline `.msg` source:

```bash
python3 main.py fetch-attachments \
  --source msg \
  --input ./exports/raw-msg \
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

Notes for offline sources:
- `--source msg` accepts either a single `.msg` file or a directory that will be scanned recursively for `.msg` files.
- `--source pst` requires a `.pst` file.
- If `extract-msg` is missing for `--source msg`, or `readpst` is missing for `--source pst`, the command fails with a clear dependency error.
- Outlook COM remains the default path when `--source` is omitted.
