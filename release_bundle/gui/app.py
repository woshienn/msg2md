"""Main GUI application for msg2md email export tool.

Built with tkinter for Windows deployment.
"""

from __future__ import annotations

import logging
import os
import platform
import queue
import re
import sys
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk
from typing import Any, Tuple, cast

from tkcalendar import DateEntry

from gui.worker import CompleteMessage, ExportWorker, ProgressMessage, _normalize_source_input
from main import (
    ExportMode,
    _ensure_windows,
    _parse_date_to_ts,
    _windows_delete_startup_cmd,
    _windows_delete_task,
    _windows_upsert_daily_task,
    _windows_write_startup_cmd,
)

logger = logging.getLogger(__name__)


class Msg2mdApp:
    """Main GUI application window."""

    _SECTION_PADX = 12
    _SECTION_PADY = 8
    _INNER_PADY = 6

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("msg2md - Outlook Email Exporter")
        self.root.geometry("800x650")
        self.root.minsize(700, 500)

        self._style = ttk.Style(self.root)
        self._configure_styles()

        self._worker: ExportWorker | None = None
        self._progress_queue: queue.Queue[ProgressMessage] = queue.Queue(maxsize=100)
        self._complete_queue: queue.Queue[CompleteMessage] = queue.Queue(maxsize=1)
        self._scroll_canvas: tk.Canvas | None = None
        self._scroll_content: ttk.Frame | None = None
        self._scroll_window_id: int | None = None
        self._mousewheel_bound = False
        self._progress_popup: tk.Toplevel | None = None
        self._progress_popup_status: tk.StringVar | None = None
        self._progress_popup_bar: ttk.Progressbar | None = None
        self._progress_popup_log: scrolledtext.ScrolledText | None = None
        self._progress_popup_close_button: ttk.Button | None = None
        self._progress_popup_stop_button: ttk.Button | None = None
        self._progress_popup_force_stop_button: ttk.Button | None = None
        self._progress_detail_var = tk.StringVar(value="")
        self._poll_after_id: str | None = None

        self._build_ui()
        self._check_platform()

    def _check_platform(self) -> None:
        if platform.system().lower() != "windows":
            messagebox.showwarning(
                "Platform Warning",
                "This tool requires Windows with Outlook installed.\n"
                "Running on other platforms will fail when starting export.",
            )

    def _configure_styles(self) -> None:
        self._style.configure("Section.TLabelframe.Label", font=("TkDefaultFont", 10, "bold"))
        self._style.configure("Hint.TLabel", foreground="#666666")
        self._style.configure("Status.TLabel", anchor="w", padding=(8, 5))

    def _hint_label(self, parent: tk.Widget, text: str, *, wraplength: int = 320) -> ttk.Label:
        return ttk.Label(parent, text=text, style="Hint.TLabel", wraplength=wraplength, justify="left")

    def _build_ui(self) -> None:
        padding = {"padx": self._SECTION_PADX, "pady": self._SECTION_PADY}

        scroll_frame = ttk.Frame(self.root)
        scroll_frame.pack(fill="both", expand=True)

        self._scroll_canvas = tk.Canvas(scroll_frame, highlightthickness=0)
        scrollbar = ttk.Scrollbar(
            scroll_frame,
            orient="vertical",
            command=self._scroll_canvas.yview,
        )
        self._scroll_canvas.configure(yscrollcommand=scrollbar.set)

        self._scroll_canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        self._scroll_content = ttk.Frame(self._scroll_canvas)
        self._scroll_window_id = self._scroll_canvas.create_window(
            (0, 0),
            window=self._scroll_content,
            anchor="nw",
        )
        self._scroll_content.bind("<Configure>", self._on_scroll_content_configure)
        self._scroll_canvas.bind("<Configure>", self._on_scroll_canvas_configure)

        parent = self._scroll_content
        parent.columnconfigure(0, weight=1)

        header = ttk.Frame(parent)
        header.grid(row=0, column=0, sticky="ew", padx=16, pady=(16, 8))
        header.columnconfigure(0, weight=1)
        ttk.Label(header, text="Export Outlook email to Markdown", font=("TkDefaultFont", 13, "bold")).grid(
            row=0, column=0, sticky="w"
        )
        self._hint_label(
            header,
            "Choose output and source first. Filters are optional.",
            wraplength=720,
        ).grid(row=1, column=0, sticky="ew", pady=(4, 0))

        frame_output = ttk.LabelFrame(parent, text="Output Directory", padding=10, style="Section.TLabelframe")
        frame_output.grid(row=1, column=0, sticky="ew", padx=16, pady=(0, 8))
        frame_output.columnconfigure(0, weight=1)

        self._var_output = tk.StringVar()
        ttk.Entry(frame_output, textvariable=self._var_output).grid(row=0, column=0, sticky="ew")
        ttk.Button(frame_output, text="Browse...", command=self._browse_output, width=12).grid(
            row=0, column=1, padx=(8, 0)
        )

        body = ttk.Frame(parent)
        body.grid(row=2, column=0, sticky="ew", padx=16, pady=(0, 8))
        body.columnconfigure(0, weight=1)
        body.columnconfigure(1, weight=1)

        frame_source = ttk.LabelFrame(body, text="Source", padding=10, style="Section.TLabelframe")
        frame_source.grid(row=0, column=0, sticky="nsew", padx=(0, 8), pady=(0, 8))
        frame_source.columnconfigure(1, weight=1)

        self._var_source = tk.StringVar(value="outlook")
        ttk.Label(frame_source, text="Type").grid(row=0, column=0, sticky="w")
        self._combo_source = ttk.Combobox(
            frame_source,
            textvariable=self._var_source,
            values=("outlook", "msg", "pst"),
            state="readonly",
            width=16,
        )
        self._combo_source.grid(row=0, column=1, sticky="w", padx=(8, 0))
        self._combo_source.bind("<<ComboboxSelected>>", lambda _event: self._update_source_controls())

        ttk.Label(frame_source, text="Path").grid(row=1, column=0, sticky="w", pady=(10, 0))
        self._var_input = tk.StringVar()
        self._entry_input = ttk.Entry(frame_source, textvariable=self._var_input)
        self._entry_input.grid(row=1, column=1, sticky="ew", padx=(8, 8), pady=(10, 0))
        self._btn_input_browse = ttk.Button(frame_source, text="Browse...", command=self._browse_source_input, width=12)
        self._btn_input_browse.grid(row=1, column=2, sticky="w", pady=(10, 0))
        self._hint_label(
            frame_source,
            "MSG accepts a file or directory. PST accepts a single .pst file.",
            wraplength=320,
        ).grid(row=2, column=0, columnspan=3, sticky="ew", pady=(6, 0))

        frame_dates = ttk.LabelFrame(body, text="Date Range (optional)", padding=10, style="Section.TLabelframe")
        frame_dates.grid(row=0, column=1, sticky="nsew", padx=(8, 0), pady=(0, 8))
        frame_dates.columnconfigure(1, weight=1)

        self._var_since = tk.StringVar()
        self._var_until = tk.StringVar()
        ttk.Label(frame_dates, text="Since").grid(row=0, column=0, sticky="w")
        self._entry_since = DateEntry(
            frame_dates,
            textvariable=self._var_since,
            date_pattern="yyyy-mm-dd",
            width=16,
        )
        self._entry_since.grid(row=0, column=1, sticky="ew", padx=(8, 0))
        self._entry_since.delete(0, "end")
        ttk.Label(frame_dates, text="Until").grid(row=1, column=0, sticky="w", pady=(8, 0))
        self._entry_until = DateEntry(
            frame_dates,
            textvariable=self._var_until,
            date_pattern="yyyy-mm-dd",
            width=16,
        )
        self._entry_until.grid(row=1, column=1, sticky="ew", padx=(8, 0), pady=(8, 0))
        self._entry_until.delete(0, "end")
        self._hint_label(frame_dates, "Pick a date or type YYYY-MM-DD. Leave blank to disable the filter.", wraplength=320).grid(
            row=2, column=0, columnspan=2, sticky="ew", pady=(6, 0)
        )

        frame_behavior = ttk.LabelFrame(body, text="Export Behavior", padding=10, style="Section.TLabelframe")
        frame_behavior.grid(row=1, column=0, sticky="nsew", padx=(0, 8), pady=(0, 8))
        frame_behavior.columnconfigure(0, weight=1)

        self._var_with_attachments = tk.BooleanVar(value=True)
        self._var_export_mode = tk.StringVar(value="incremental")
        self._var_use_streaming = tk.BooleanVar(value=True)
        ttk.Radiobutton(
            frame_behavior,
            text="Incremental export (skip processed)",
            variable=self._var_export_mode,
            value="incremental",
        ).grid(row=0, column=0, sticky="w")
        ttk.Radiobutton(
            frame_behavior,
            text="Overwrite export (regenerate matching exports)",
            variable=self._var_export_mode,
            value="overwrite",
        ).grid(row=1, column=0, sticky="w", pady=(6, 0))
        ttk.Checkbutton(
            frame_behavior,
            text="Export attachments",
            variable=self._var_with_attachments,
        ).grid(row=2, column=0, sticky="w", pady=(10, 0))
        ttk.Checkbutton(
            frame_behavior,
            text="Use streaming mode (batch recent Outlook mail first)",
            variable=self._var_use_streaming,
        ).grid(row=3, column=0, sticky="w", pady=(6, 0))

        frame_time = ttk.LabelFrame(body, text="Time Handling", padding=10, style="Section.TLabelframe")
        frame_time.grid(row=1, column=1, sticky="nsew", padx=(8, 0), pady=(0, 8))
        frame_time.columnconfigure(0, weight=1)
        frame_time.columnconfigure(1, weight=1)

        self._var_timezone = tk.StringVar(value="local")
        ttk.Radiobutton(frame_time, text="Local timezone", variable=self._var_timezone, value="local").grid(
            row=0, column=0, sticky="w"
        )
        ttk.Radiobutton(frame_time, text="UTC", variable=self._var_timezone, value="utc").grid(
            row=0, column=1, sticky="w", padx=(12, 0)
        )

        frame_folders = ttk.LabelFrame(body, text="Folder Filter (Outlook only)", padding=10, style="Section.TLabelframe")
        frame_folders.grid(row=2, column=0, sticky="nsew", padx=(0, 8), pady=(0, 8))

        self._text_folders = tk.Text(frame_folders, height=5, wrap="word")
        self._text_folders.pack(fill="both", expand=True)
        self._var_include_subfolders = tk.BooleanVar(value=True)
        self._check_include_subfolders = ttk.Checkbutton(
            frame_folders,
            text="Include subfolders",
            variable=self._var_include_subfolders,
        )
        self._check_include_subfolders.pack(anchor="w", pady=(6, 0))
        self._hint_label(
            frame_folders,
            "Examples: Inbox, Sent Items, Archive/2025",
            wraplength=320,
        ).pack(anchor="w", fill="x", pady=(4, 0))
        self._hint_label(
            frame_folders,
            "MSG and PST ignore folder filtering.",
            wraplength=320,
        ).pack(anchor="w", fill="x", pady=(4, 0))

        frame_actions = ttk.LabelFrame(body, text="Actions", padding=10, style="Section.TLabelframe")
        frame_actions.grid(row=2, column=1, sticky="nsew", padx=(8, 0), pady=(0, 8))
        frame_actions.columnconfigure(0, weight=1)
        frame_actions.columnconfigure(1, weight=1)

        self._btn_start = ttk.Button(frame_actions, text="Start Export", command=self._start_export, width=18)
        self._btn_start.grid(row=0, column=0, sticky="ew")
        self._btn_stop = ttk.Button(frame_actions, text="Stop", command=self._stop_export, state="disabled", width=18)
        self._btn_stop.grid(row=0, column=1, sticky="ew", padx=(10, 0))
        self._btn_force_stop = ttk.Button(
            frame_actions,
            text="Force Stop",
            command=self._force_stop_export,
            state="disabled",
            width=18,
        )
        self._btn_force_stop.grid(row=1, column=1, sticky="ew", padx=(10, 0), pady=(8, 0))
        ttk.Button(frame_actions, text="Automation...", command=self._open_automation_dialog, width=18).grid(
            row=1, column=0, sticky="ew", pady=(8, 0)
        )
        self._var_progress = tk.StringVar(value="Ready")
        ttk.Label(frame_actions, textvariable=self._var_progress, wraplength=320, justify="left").grid(
            row=2, column=0, columnspan=2, sticky="ew", pady=(8, 0)
        )
        self._hint_label(frame_actions, "Detailed progress opens in a separate window during export.", wraplength=320).grid(
            row=3, column=0, columnspan=2, sticky="ew", pady=(6, 0)
        )

        self._var_auto_exe = tk.StringVar(value=str(Path(sys.executable).resolve()))
        self._var_auto_start_time = tk.StringVar(value="09:30")
        self._var_auto_startup_name = tk.StringVar(value="msg2md")
        self._var_auto_task_name = tk.StringVar(value="msg2md-daily")

        for widget in (
            self._scroll_canvas,
            parent,
            body,
            frame_output,
            frame_source,
            frame_dates,
            frame_behavior,
            frame_time,
            frame_folders,
            frame_actions,
        ):
            self._bind_scrollable_widget(widget)

        self._status_bar = ttk.Label(self.root, text="Ready", style="Status.TLabel")
        self._status_bar.pack(fill="x", side="bottom")
        self._update_source_controls()

    def _browse_output(self) -> None:
        directory = filedialog.askdirectory(title="Select Output Directory")
        if directory:
            self._var_output.set(directory)

    def _bind_scrollable_widget(self, widget: tk.Widget) -> None:
        widget.bind("<Enter>", self._on_scrollable_enter, add="+")
        widget.bind("<Leave>", self._on_scrollable_leave, add="+")

    def _on_scrollable_enter(self, _event: tk.Event[Any]) -> None:
        if self._scroll_canvas is None or self._mousewheel_bound:
            return
        self._scroll_canvas.bind_all("<MouseWheel>", self._on_mousewheel)
        self._mousewheel_bound = True

    def _on_scrollable_leave(self, _event: tk.Event[Any]) -> None:
        if self._scroll_canvas is None or not self._mousewheel_bound:
            return
        self._scroll_canvas.unbind_all("<MouseWheel>")
        self._mousewheel_bound = False

    def _on_scroll_content_configure(self, _event: tk.Event[Any]) -> None:
        if self._scroll_canvas is None:
            return
        self._scroll_canvas.configure(scrollregion=self._scroll_canvas.bbox("all"))

    def _on_scroll_canvas_configure(self, event: tk.Event[Any]) -> None:
        if self._scroll_canvas is None or self._scroll_window_id is None:
            return
        self._scroll_canvas.itemconfigure(self._scroll_window_id, width=event.width)

    def _on_mousewheel(self, event: tk.Event[Any]) -> None:
        if self._scroll_canvas is None:
            return
        widget = event.widget
        if isinstance(widget, tk.Text):
            return
        delta = getattr(event, "delta", 0)
        if delta == 0:
            return
        step = -1 if delta > 0 else 1
        self._scroll_canvas.yview_scroll(step, "units")

    def _browse_source_input(self) -> None:
        source_name = self._var_source.get()
        if source_name == "msg":
            path = filedialog.askopenfilename(
                title="Select MSG file",
                filetypes=(("Outlook MSG", "*.msg"), ("All files", "*.*")),
            )
            if not path:
                path = filedialog.askdirectory(title="Or select directory containing MSG files")
        elif source_name == "pst":
            path = filedialog.askopenfilename(
                title="Select PST file",
                filetypes=(("Outlook PST", "*.pst"), ("All files", "*.*")),
            )
        else:
            return

        if path:
            self._var_input.set(path)

    def _update_source_controls(self) -> None:
        source_name = self._var_source.get()
        enabled = "normal" if source_name in {"msg", "pst"} else "disabled"
        if source_name == "outlook":
            self._var_input.set("")
        self._entry_input.configure(state=enabled)
        self._btn_input_browse.configure(state=enabled)
        outlook_enabled = "normal" if source_name == "outlook" else "disabled"
        self._text_folders.configure(state=outlook_enabled)
        self._check_include_subfolders.configure(state=outlook_enabled)

    def _log(self, message: str) -> None:
        if self._progress_popup_log is None:
            return
        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self._progress_popup_log.configure(state="normal")
        self._progress_popup_log.insert("end", f"[{timestamp}] {message}\n")
        self._progress_popup_log.see("end")
        self._progress_popup_log.configure(state="disabled")

    def _show_progress_popup(self) -> None:
        if self._progress_popup is not None and self._progress_popup.winfo_exists():
            self._progress_popup.deiconify()
            self._progress_popup.lift()
            self._progress_popup.focus_force()
            return

        popup = tk.Toplevel(self.root)
        popup.title("Export Progress")
        popup.geometry("640x380")
        popup.minsize(520, 280)
        popup.resizable(True, True)
        popup.transient(self.root)
        popup.protocol("WM_DELETE_WINDOW", self._close_progress_popup)

        frame = ttk.Frame(popup, padding=12)
        frame.pack(fill="both", expand=True)
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(2, weight=1)

        self._progress_popup_status = tk.StringVar(value="Starting export...")
        ttk.Label(frame, textvariable=self._progress_popup_status, wraplength=580, justify="left").grid(
            row=0, column=0, sticky="ew"
        )

        ttk.Label(frame, textvariable=self._progress_detail_var, justify="left").grid(row=1, column=0, sticky="ew", pady=(6, 0))

        self._progress_popup_bar = ttk.Progressbar(frame, mode="determinate", maximum=100)
        self._progress_popup_bar.grid(row=2, column=0, sticky="ew", pady=(8, 0))

        self._progress_popup_log = scrolledtext.ScrolledText(frame, height=10, state="disabled", wrap="word")
        self._progress_popup_log.grid(row=3, column=0, sticky="nsew", pady=(10, 0))

        button_row = ttk.Frame(frame)
        button_row.grid(row=4, column=0, sticky="ew", pady=(10, 0))
        button_row.columnconfigure(0, weight=1)
        button_row.columnconfigure(1, weight=1)
        button_row.columnconfigure(2, weight=1)

        self._progress_popup_stop_button = ttk.Button(button_row, text="Stop", command=self._stop_export, width=14)
        self._progress_popup_stop_button.grid(row=0, column=0, sticky="w")
        self._progress_popup_force_stop_button = ttk.Button(
            button_row,
            text="Force Stop",
            command=self._force_stop_export,
            width=14,
        )
        self._progress_popup_force_stop_button.grid(row=0, column=1)
        self._progress_popup_close_button = ttk.Button(
            button_row,
            text="Close",
            command=self._close_progress_popup,
            state="disabled",
            width=14,
        )
        self._progress_popup_close_button.grid(row=0, column=2, sticky="e")

        self._progress_popup = popup
        self._set_progress_mode("determinate")
        if self._progress_popup_bar is not None:
            self._progress_popup_bar["value"] = 0
        popup.lift()
        popup.focus_force()

    def _close_progress_popup(self) -> None:
        if self._worker is not None:
            messagebox.showwarning("Export Running", "Export is still running. Please stop it before closing the progress window.")
            return
        if self._progress_popup is not None:
            self._progress_popup.destroy()
        self._progress_popup = None
        self._progress_popup_status = None
        self._progress_popup_bar = None
        self._progress_popup_log = None
        self._progress_popup_close_button = None
        self._progress_popup_stop_button = None
        self._progress_popup_force_stop_button = None

    def _set_export_controls_enabled(self, enabled: bool) -> None:
        state = "normal" if enabled else "disabled"
        readonly_state = "readonly" if enabled else "disabled"
        self._combo_source.configure(state=readonly_state)
        self._entry_input.configure(state=state if self._var_source.get() in {"msg", "pst"} else "disabled")
        self._btn_input_browse.configure(state=state if self._var_source.get() in {"msg", "pst"} else "disabled")
        self._check_include_subfolders.configure(state=state if self._var_source.get() == "outlook" else "disabled")
        self._text_folders.configure(state=state if self._var_source.get() == "outlook" else "disabled")

    def _set_progress_mode(self, mode: str) -> None:
        self._progress_mode = mode
        if self._progress_popup_bar is None:
            return
        self._progress_popup_bar.stop()
        self._progress_popup_bar.configure(mode=mode)
        if mode == "indeterminate":
            self._progress_popup_bar.start(10)

    def _format_progress_detail(self, processed: int, total: int, *, determinate: bool) -> str:
        if determinate and total > 0:
            pct = min(100, max(0, (processed / total) * 100))
            return f"Progress: {processed} / {total} ({pct:.0f}%)"
        if processed > 0:
            return f"Processed: {processed}"
        return "Progress: waiting for first update"

    def _validate_inputs(
        self,
    ) -> tuple[Path, Path, Path, str, Path | None, int | None, int | None, tuple[str, ...] | None, bool]:
        output_text = self._var_output.get().strip()
        if not output_text:
            raise ValueError("Output directory is required")
        output_dir = Path(output_text)

        source_name, input_path = _normalize_source_input(self._var_source.get(), self._var_input.get())

        state_path = output_dir / "state" / "state.json"
        index_path = output_dir / "state" / "attachment-index.json"

        since_ts: int | None = None
        until_ts: int | None = None
        timezone_mode = self._var_timezone.get()

        since_text = self._var_since.get().strip()
        if since_text:
            since_ts = _parse_date_to_ts(since_text, timezone_mode=timezone_mode)

        until_text = self._var_until.get().strip()
        if until_text:
            until_ts = _parse_date_to_ts(until_text, end_of_day=True, timezone_mode=timezone_mode)

        if since_ts is not None and until_ts is not None and since_ts > until_ts:
            raise ValueError("Start date must be before or equal to end date")

        folders: tuple[str, ...] | None = None
        include_subfolders = self._var_include_subfolders.get()
        if source_name == "outlook":
            folders_text = self._text_folders.get("1.0", "end").strip()
            if folders_text:
                folders = tuple(line.strip() for line in folders_text.splitlines() if line.strip())
                if not folders:
                    folders = None

        return output_dir, state_path, index_path, source_name, input_path, since_ts, until_ts, folders, include_subfolders

    def _selected_export_mode(self) -> ExportMode:
        value = self._var_export_mode.get()
        if value not in ("incremental", "overwrite"):
            raise ValueError("Export mode must be incremental or overwrite")
        return cast(ExportMode, value)

    def _start_export(self) -> None:
        try:
            output_dir, state_path, index_path, source_name, input_path, since_ts, until_ts, folders, include_subfolders = self._validate_inputs()
            export_mode = self._selected_export_mode()
        except ValueError as exc:
            messagebox.showerror("Validation Error", str(exc))
            return

        self._set_export_controls_enabled(False)
        self._btn_start.configure(state="disabled")
        self._btn_stop.configure(state="normal")
        self._btn_force_stop.configure(state="normal")
        self._show_progress_popup()
        self._set_progress_mode("determinate")
        if self._progress_popup_bar is not None:
            self._progress_popup_bar["value"] = 0
        self._progress_detail_var.set(self._format_progress_detail(0, 0, determinate=False))
        self._var_progress.set("Starting export...")
        if self._progress_popup_status is not None:
            self._progress_popup_status.set("Starting export...")
        self._log("Starting export...")

        self._worker = ExportWorker(
            output_dir=output_dir,
            state_path=state_path,
            index_path=index_path,
            source_name=source_name,
            input_path=input_path,
            since_ts=since_ts,
            until_ts=until_ts,
            folders=folders,
            include_subfolders=include_subfolders,
            timezone_mode=self._var_timezone.get(),
            with_attachments=self._var_with_attachments.get(),
            export_mode=export_mode,
            use_streaming=self._var_use_streaming.get(),
            batch_size=50,
            progress_queue=self._progress_queue,
            complete_queue=self._complete_queue,
        )
        self._worker.start()
        self._poll_progress()

    def _build_automation_export_args(
        self,
        *,
        output_dir: Path,
        state_path: Path,
        index_path: Path,
        source_name: str,
        input_path: Path | None,
        timezone_mode: str,
        export_mode: ExportMode,
        use_streaming: bool,
        with_attachments: bool,
        batch_size: int,
        since_text: str,
        until_text: str,
        folders: tuple[str, ...] | None,
    ) -> str:
        parts: list[str] = [
            "export",
            "--output",
            str(output_dir),
            "--state",
            str(state_path),
            "--index",
            str(index_path),
            "--source",
            source_name,
            "--timezone",
            timezone_mode,
            "--export-mode",
            export_mode,
        ]
        if input_path is not None:
            parts.extend(["--input", str(input_path)])
        if use_streaming:
            parts.extend(["--streaming", "--batch-size", str(batch_size)])
        if with_attachments:
            parts.append("--with-attachments")
        if since_text:
            parts.extend(["--since", since_text])
        if until_text:
            parts.extend(["--until", until_text])
        if folders:
            parts.append("--folders")
            parts.extend(folders)
        return " ".join(parts)

    def _open_automation_dialog(self) -> None:
        dialog = tk.Toplevel(self.root)
        dialog.title("Automation")
        dialog.geometry("760x520")
        dialog.transient(self.root)
        dialog.grab_set()

        frame = ttk.Frame(dialog, padding=12)
        frame.pack(fill="both", expand=True)
        frame.columnconfigure(1, weight=1)
        frame.columnconfigure(2, weight=0)

        var_exe = tk.StringVar(value=self._var_auto_exe.get())
        var_startup_name = tk.StringVar(value=self._var_auto_startup_name.get())
        var_task_name = tk.StringVar(value=self._var_auto_task_name.get())
        var_time = tk.StringVar(value=self._var_auto_start_time.get())
        var_output = tk.StringVar(value=self._var_output.get().strip() or "C:/msg2md/md")
        var_source = tk.StringVar(value=self._var_source.get())
        var_input = tk.StringVar(value=self._var_input.get().strip())
        var_timezone = tk.StringVar(value=self._var_timezone.get())
        var_mode = tk.StringVar(value=self._var_export_mode.get())
        var_streaming = tk.BooleanVar(value=self._var_use_streaming.get())
        var_attachments = tk.BooleanVar(value=self._var_with_attachments.get())
        var_batch_size = tk.StringVar(value="50")
        var_since = tk.StringVar(value=self._var_since.get().strip())
        var_until = tk.StringVar(value=self._var_until.get().strip())
        var_folders = tk.StringVar(value=" ".join(line.strip() for line in self._text_folders.get("1.0", "end").splitlines() if line.strip()))

        ttk.Label(frame, text="EXE Path").grid(row=0, column=0, sticky="w")
        ttk.Entry(frame, textvariable=var_exe).grid(row=0, column=1, sticky="ew", padx=(8, 0))
        ttk.Button(
            frame,
            text="Browse...",
            command=lambda: _browse_exe_path(),
            width=12,
        ).grid(row=0, column=2, sticky="w", padx=(8, 0))

        ttk.Label(frame, text="Startup Name").grid(row=1, column=0, sticky="w", pady=(8, 0))
        ttk.Entry(frame, textvariable=var_startup_name).grid(row=1, column=1, sticky="ew", padx=(8, 0), pady=(8, 0))

        ttk.Label(frame, text="Task Name").grid(row=2, column=0, sticky="w", pady=(8, 0))
        ttk.Entry(frame, textvariable=var_task_name).grid(row=2, column=1, sticky="ew", padx=(8, 0), pady=(8, 0))

        ttk.Label(frame, text="Daily Time (HH:MM)").grid(row=3, column=0, sticky="w", pady=(8, 0))
        ttk.Entry(frame, textvariable=var_time).grid(row=3, column=1, sticky="w", padx=(8, 0), pady=(8, 0))

        ttk.Separator(frame).grid(row=4, column=0, columnspan=2, sticky="ew", pady=10)

        ttk.Label(frame, text="Output").grid(row=5, column=0, sticky="w")
        ttk.Entry(frame, textvariable=var_output).grid(row=5, column=1, sticky="ew", padx=(8, 0))
        ttk.Button(
            frame,
            text="Browse...",
            command=lambda: _browse_output_dir(),
            width=12,
        ).grid(row=5, column=2, sticky="w", padx=(8, 0))

        ttk.Label(frame, text="Source").grid(row=6, column=0, sticky="w", pady=(8, 0))
        ttk.Combobox(frame, textvariable=var_source, values=("outlook", "msg", "pst"), state="readonly", width=16).grid(
            row=6, column=1, sticky="w", padx=(8, 0), pady=(8, 0)
        )

        ttk.Label(frame, text="Input (msg/pst)").grid(row=7, column=0, sticky="w", pady=(8, 0))
        ttk.Entry(frame, textvariable=var_input).grid(row=7, column=1, sticky="ew", padx=(8, 0), pady=(8, 0))
        ttk.Button(
            frame,
            text="Browse...",
            command=lambda: _browse_input_path(),
            width=12,
        ).grid(row=7, column=2, sticky="w", padx=(8, 0), pady=(8, 0))

        opts = ttk.Frame(frame)
        opts.grid(row=8, column=0, columnspan=2, sticky="ew", pady=(8, 0))
        opts.columnconfigure(1, weight=1)
        ttk.Label(opts, text="Timezone").grid(row=0, column=0, sticky="w")
        ttk.Combobox(opts, textvariable=var_timezone, values=("local", "utc"), state="readonly", width=10).grid(row=0, column=1, sticky="w", padx=(8, 0))
        ttk.Label(opts, text="Mode").grid(row=0, column=2, sticky="e")
        ttk.Combobox(opts, textvariable=var_mode, values=("incremental", "overwrite"), state="readonly", width=12).grid(row=0, column=3, sticky="w", padx=(8, 0))

        ttk.Checkbutton(frame, text="Use streaming", variable=var_streaming).grid(row=9, column=0, sticky="w", pady=(8, 0))
        ttk.Checkbutton(frame, text="Export attachments", variable=var_attachments).grid(row=9, column=1, sticky="w", pady=(8, 0))

        extra = ttk.Frame(frame)
        extra.grid(row=10, column=0, columnspan=2, sticky="ew", pady=(8, 0))
        extra.columnconfigure(1, weight=1)
        extra.columnconfigure(3, weight=1)
        ttk.Label(extra, text="Batch size").grid(row=0, column=0, sticky="w")
        ttk.Entry(extra, textvariable=var_batch_size, width=8).grid(row=0, column=1, sticky="w", padx=(8, 12))
        ttk.Label(extra, text="Since").grid(row=0, column=2, sticky="e")
        ttk.Entry(extra, textvariable=var_since).grid(row=0, column=3, sticky="ew", padx=(8, 0))
        ttk.Label(extra, text="Until").grid(row=1, column=2, sticky="e", pady=(8, 0))
        ttk.Entry(extra, textvariable=var_until).grid(row=1, column=3, sticky="ew", padx=(8, 0), pady=(8, 0))

        ttk.Label(frame, text="Folders (space-separated, outlook only)").grid(row=11, column=0, sticky="w", pady=(8, 0))
        ttk.Entry(frame, textvariable=var_folders).grid(row=11, column=1, sticky="ew", padx=(8, 0), pady=(8, 0))

        def _browse_exe_path() -> None:
            selected = filedialog.askopenfilename(
                title="Select EXE file",
                filetypes=(("Executable", "*.exe"), ("All files", "*.*")),
            )
            if selected:
                var_exe.set(selected)

        def _browse_output_dir() -> None:
            selected = filedialog.askdirectory(title="Select output directory")
            if selected:
                var_output.set(selected)

        def _browse_input_path() -> None:
            source_name = var_source.get().strip().lower()
            if source_name == "msg":
                selected = filedialog.askopenfilename(
                    title="Select MSG file",
                    filetypes=(("Outlook MSG", "*.msg"), ("All files", "*.*")),
                )
                if not selected:
                    selected = filedialog.askdirectory(title="Or select directory containing MSG files")
            elif source_name == "pst":
                selected = filedialog.askopenfilename(
                    title="Select PST file",
                    filetypes=(("Outlook PST", "*.pst"), ("All files", "*.*")),
                )
            else:
                selected = ""
            if selected:
                var_input.set(selected)

        def _collect_args() -> tuple[Path, str, str, str, str]:
            _ensure_windows()
            exe_text = var_exe.get().strip()
            if not exe_text:
                raise ValueError("EXE path is required")
            schedule_time = var_time.get().strip()
            if schedule_time and not re.fullmatch(r"(?:[01]\d|2[0-3]):[0-5]\d", schedule_time):
                raise ValueError("Schedule time must be HH:MM in 24-hour format")
            output_dir = Path(var_output.get().strip())
            if not str(output_dir).strip():
                raise ValueError("Output path is required")
            source_name = var_source.get().strip().lower()
            input_path = Path(var_input.get().strip()) if var_input.get().strip() else None
            timezone_mode = var_timezone.get().strip()
            mode_value = var_mode.get().strip()
            if mode_value not in ("incremental", "overwrite"):
                raise ValueError("Export mode must be incremental or overwrite")
            export_mode = cast(ExportMode, mode_value)
            try:
                batch_size = int(var_batch_size.get().strip() or "50")
            except ValueError as exc:
                raise ValueError("Batch size must be an integer") from exc
            if batch_size <= 0:
                raise ValueError("Batch size must be greater than 0")
            folders = tuple(part for part in var_folders.get().split() if part) if source_name == "outlook" else None
            args = self._build_automation_export_args(
                output_dir=output_dir,
                state_path=output_dir / "state" / "state.json",
                index_path=output_dir / "state" / "attachment-index.json",
                source_name=source_name,
                input_path=input_path,
                timezone_mode=timezone_mode,
                export_mode=export_mode,
                use_streaming=var_streaming.get(),
                with_attachments=var_attachments.get(),
                batch_size=batch_size,
                since_text=var_since.get().strip(),
                until_text=var_until.get().strip(),
                folders=folders,
            )
            self._var_auto_exe.set(exe_text)
            self._var_auto_startup_name.set(var_startup_name.get().strip() or "msg2md")
            self._var_auto_task_name.set(var_task_name.get().strip() or "msg2md-daily")
            self._var_auto_start_time.set(schedule_time)
            return Path(exe_text), self._var_auto_startup_name.get(), self._var_auto_task_name.get(), schedule_time, args

        def _enable_startup_from_dialog() -> None:
            try:
                exe_path, startup_name, _task_name, _time, args = _collect_args()
                script_path = _windows_write_startup_cmd(app_name=startup_name, exe_path=exe_path, args=args)
                message = f"Startup enabled: {script_path}"
                self._status_bar.configure(text=message)
                self._log(message)
                messagebox.showinfo("Startup", message)
            except ValueError as exc:
                messagebox.showerror("Startup Error", str(exc))

        def _disable_startup_from_dialog() -> None:
            try:
                _exe_path, startup_name, _task_name, _time, _args = _collect_args()
                _windows_delete_startup_cmd(app_name=startup_name)
                message = "Startup disabled"
                self._status_bar.configure(text=message)
                self._log(message)
                messagebox.showinfo("Startup", message)
            except ValueError as exc:
                messagebox.showerror("Startup Error", str(exc))

        def _enable_schedule_from_dialog() -> None:
            try:
                exe_path, _startup_name, task_name, schedule_time, args = _collect_args()
                if not schedule_time:
                    raise ValueError("Schedule time is required")
                _windows_upsert_daily_task(task_name=task_name, exe_path=exe_path, start_time=schedule_time, args=args)
                message = f"Schedule enabled: {task_name} at {schedule_time}"
                self._status_bar.configure(text=message)
                self._log(message)
                messagebox.showinfo("Schedule", message)
            except ValueError as exc:
                messagebox.showerror("Schedule Error", str(exc))

        def _disable_schedule_from_dialog() -> None:
            try:
                _exe_path, _startup_name, task_name, _time, _args = _collect_args()
                _windows_delete_task(task_name=task_name)
                message = "Schedule disabled"
                self._status_bar.configure(text=message)
                self._log(message)
                messagebox.showinfo("Schedule", message)
            except ValueError as exc:
                messagebox.showerror("Schedule Error", str(exc))

        buttons = ttk.Frame(frame)
        buttons.grid(row=12, column=0, columnspan=2, sticky="ew", pady=(12, 0))
        buttons.columnconfigure(0, weight=1)
        buttons.columnconfigure(1, weight=1)
        buttons.columnconfigure(2, weight=1)
        buttons.columnconfigure(3, weight=1)
        ttk.Button(buttons, text="Enable Startup", command=_enable_startup_from_dialog).grid(row=0, column=0, sticky="ew")
        ttk.Button(buttons, text="Disable Startup", command=_disable_startup_from_dialog).grid(row=0, column=1, sticky="ew", padx=(8, 0))
        ttk.Button(buttons, text="Enable Schedule", command=_enable_schedule_from_dialog).grid(row=0, column=2, sticky="ew", padx=(8, 0))
        ttk.Button(buttons, text="Disable Schedule", command=_disable_schedule_from_dialog).grid(row=0, column=3, sticky="ew", padx=(8, 0))

    def _stop_export(self) -> None:
        if self._worker is not None:
            self._worker.stop()
            self._var_progress.set("Stopping...")
            if self._progress_popup_status is not None:
                self._progress_popup_status.set("Stopping...")
            if self._progress_popup_stop_button is not None:
                self._progress_popup_stop_button.configure(state="disabled")
            self._log("Stop requested, waiting for current batch to complete...")

    def _force_stop_export(self) -> None:
        if self._worker is not None:
            self._worker.force_stop()
            self._btn_stop.configure(state="disabled")
            self._btn_force_stop.configure(state="disabled")
            if self._progress_popup_stop_button is not None:
                self._progress_popup_stop_button.configure(state="disabled")
            if self._progress_popup_force_stop_button is not None:
                self._progress_popup_force_stop_button.configure(state="disabled")
            self._var_progress.set("Force stopping...")
            if self._progress_popup_status is not None:
                self._progress_popup_status.set("Force stopping...")
            self._log("Force stop requested, terminating export immediately...")

    def _poll_progress(self) -> None:
        while True:
            try:
                msg = self._progress_queue.get_nowait()
            except queue.Empty:
                break

            self._var_progress.set(msg.message)
            self._status_bar.configure(text=msg.message)
            if self._progress_popup_status is not None:
                self._progress_popup_status.set(msg.message)
            self._progress_detail_var.set(
                self._format_progress_detail(msg.processed, msg.total, determinate=msg.determinate)
            )
            if msg.determinate and msg.total > 0:
                self._set_progress_mode("determinate")
                pct = min(100, (msg.processed / msg.total) * 100)
                if self._progress_popup_bar is not None:
                    self._progress_popup_bar["value"] = pct
            else:
                self._set_progress_mode("indeterminate")
            self._log(msg.message)

        try:
            complete = self._complete_queue.get_nowait()
        except queue.Empty:
            self._poll_after_id = self.root.after(100, self._poll_progress)
            return

        self._handle_completion(complete)

    def _handle_completion(self, complete: CompleteMessage) -> None:
        self._set_export_controls_enabled(True)
        self._btn_start.configure(state="normal")
        self._btn_stop.configure(state="disabled")
        self._btn_force_stop.configure(state="disabled")
        if self._progress_popup_stop_button is not None:
            self._progress_popup_stop_button.configure(state="disabled")
        if self._progress_popup_force_stop_button is not None:
            self._progress_popup_force_stop_button.configure(state="disabled")
        if self._progress_popup_close_button is not None:
            self._progress_popup_close_button.configure(state="normal")

        if complete.status == "failed" and complete.error is not None:
            self._set_progress_mode("determinate")
            self._var_progress.set("Export failed")
            self._status_bar.configure(text="Export failed")
            if self._progress_popup_status is not None:
                self._progress_popup_status.set("Export failed")
            self._log(f"ERROR: {complete.error}")
            messagebox.showerror("Export Failed", complete.error)
        elif complete.stats is not None:
            self._set_progress_mode("determinate")
            stats = complete.stats
            summary = (
                f"Total mails: {stats.total_mails}\n"
                f"Exported: {stats.total_exported}\n"
                f"Skipped: {stats.total_skipped}\n"
                f"Files written: {stats.total_files_written}\n"
                f"Attachments: {stats.total_attachments_downloaded}\n"
                f"Time: {stats.total_elapsed_seconds:.1f}s"
            )
            if stats.failed_batches:
                summary += f"\n\nWarning: {len(stats.failed_batches)} batch(es) failed"

            if complete.status == "force_stopped":
                self._var_progress.set("Export force-stopped")
                self._status_bar.configure(text="Export force-stopped")
                if self._progress_popup_status is not None:
                    self._progress_popup_status.set("Export force-stopped")
                self._progress_detail_var.set(
                    self._format_progress_detail(stats.total_exported, stats.total_mails, determinate=stats.total_mails > 0)
                )
                self._log(f"Export force-stopped {summary.replace(chr(10), ' ')}")
                messagebox.showwarning("Export Force-Stopped", summary)
            elif complete.status == "stopped":
                self._var_progress.set("Export stopped")
                self._status_bar.configure(text="Export stopped")
                if self._progress_popup_status is not None:
                    self._progress_popup_status.set("Export stopped")
                self._progress_detail_var.set(
                    self._format_progress_detail(stats.total_exported, stats.total_mails, determinate=stats.total_mails > 0)
                )
                self._log(f"Export stopped {summary.replace(chr(10), ' ')}")
                messagebox.showinfo("Export Stopped", summary)
            else:
                self._var_progress.set("Export complete")
                self._status_bar.configure(text="Export complete")
                if self._progress_popup_status is not None:
                    self._progress_popup_status.set("Export complete")
                self._progress_detail_var.set(self._format_progress_detail(stats.total_mails, stats.total_mails, determinate=True))
                self._log(f"Export complete {summary.replace(chr(10), ' ')}")
                if self._progress_popup_bar is not None:
                    self._progress_popup_bar["value"] = 100
        else:
            self._set_progress_mode("determinate")
            self._var_progress.set("Export stopped")
            self._status_bar.configure(text="Export stopped")
            if self._progress_popup_status is not None:
                self._progress_popup_status.set("Export stopped")
            self._log("Export stopped")

        self._worker = None


def run_gui() -> None:
    """Entry point for the GUI application."""
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(name)s: %(message)s",
    )

    root = tk.Tk()
    Msg2mdApp(root)
    root.mainloop()


if __name__ == "__main__":
    run_gui()
