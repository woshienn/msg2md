"""Main GUI application for msg2md email export tool.

Built with tkinter for zero-dependency Windows deployment.
"""

from __future__ import annotations

import logging
import os
import platform
import queue
import sys
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk
from typing import Any, Tuple, cast

from gui.worker import CompleteMessage, ExportWorker, ProgressMessage, _normalize_source_input
from main import ExportMode, _parse_date_to_ts

logger = logging.getLogger(__name__)


class Msg2mdApp:
    """Main GUI application window."""

    _SECTION_PADX = 12
    _SECTION_PADY = 8
    _INNER_PADY = 6

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("msg2md - Outlook Email Exporter")
        self.root.geometry("800x700")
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
        self._progress_mode: str = "determinate"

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
        parent.rowconfigure(6, weight=1)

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
        body.grid(row=2, column=0, sticky="nsew", padx=16, pady=(0, 8))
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
        frame_dates.columnconfigure(3, weight=1)

        self._var_since = tk.StringVar()
        self._var_until = tk.StringVar()
        ttk.Label(frame_dates, text="Since").grid(row=0, column=0, sticky="w")
        ttk.Entry(frame_dates, textvariable=self._var_since).grid(row=0, column=1, sticky="ew", padx=(8, 12))
        ttk.Label(frame_dates, text="Until").grid(row=0, column=2, sticky="w")
        ttk.Entry(frame_dates, textvariable=self._var_until).grid(row=0, column=3, sticky="ew", padx=(8, 0))
        self._hint_label(frame_dates, "Use YYYY-MM-DD format.", wraplength=320).grid(
            row=1, column=0, columnspan=4, sticky="ew", pady=(6, 0)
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
            text="Use streaming mode (recommended for 1000+ emails)",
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
        self._hint_label(
            frame_folders,
            "Examples: Inbox, Sent Items, Archive/2025",
            wraplength=320,
        ).pack(anchor="w", fill="x", pady=(4, 0))

        frame_options = ttk.LabelFrame(body, text="Options", padding=10, style="Section.TLabelframe")
        frame_options.grid(row=2, column=1, sticky="nsew", padx=(8, 0), pady=(0, 8))
        frame_options.columnconfigure(0, weight=1)
        self._hint_label(
            frame_options,
            "Use Outlook folders only when source is Outlook. MSG and PST ignore folder filtering.",
            wraplength=320,
        ).grid(row=0, column=0, sticky="ew")

        frame_progress = ttk.LabelFrame(parent, text="Progress", padding=10, style="Section.TLabelframe")
        frame_progress.grid(row=3, column=0, sticky="ew", padx=16, pady=(0, 8))

        self._var_progress = tk.StringVar(value="Ready")
        ttk.Label(frame_progress, textvariable=self._var_progress, wraplength=720, justify="left").pack(anchor="w", fill="x")
        self._progress_bar = ttk.Progressbar(frame_progress, mode="determinate", maximum=100)
        self._progress_bar.pack(fill="x", pady=(6, 0))
        self._hint_label(frame_progress, "Detailed activity appears in the log below.", wraplength=720).pack(
            anchor="w", fill="x", pady=(6, 0)
        )

        frame_buttons = ttk.Frame(parent)
        frame_buttons.grid(row=4, column=0, sticky="ew", padx=16, pady=(0, 8))
        frame_buttons.columnconfigure(2, weight=1)

        self._btn_start = ttk.Button(frame_buttons, text="Start Export", command=self._start_export, width=16)
        self._btn_start.grid(row=0, column=0, sticky="w")
        self._btn_stop = ttk.Button(frame_buttons, text="Stop", command=self._stop_export, state="disabled", width=12)
        self._btn_stop.grid(row=0, column=1, sticky="w", padx=(8, 0))
        self._hint_label(frame_buttons, "Ready to export", wraplength=320).grid(row=0, column=2, sticky="e")

        frame_log = ttk.LabelFrame(parent, text="Activity Log", padding=10, style="Section.TLabelframe")
        frame_log.grid(row=6, column=0, sticky="nsew", padx=16, pady=(0, 16))

        self._text_log = scrolledtext.ScrolledText(frame_log, height=12, state="disabled", wrap="word")
        self._text_log.pack(fill="both", expand=True)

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
            frame_options,
            frame_progress,
            frame_buttons,
            frame_log,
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
        self._text_folders.configure(state="normal" if source_name == "outlook" else "disabled")

    def _log(self, message: str) -> None:
        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self._text_log.configure(state="normal")
        self._text_log.insert("end", f"[{timestamp}] {message}\n")
        self._text_log.see("end")
        self._text_log.configure(state="disabled")

    def _validate_inputs(self) -> tuple[Path, Path, Path, str, Path | None, int | None, int | None, tuple[str, ...] | None]:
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
        if source_name == "outlook":
            folders_text = self._text_folders.get("1.0", "end").strip()
            if folders_text:
                folders = tuple(line.strip() for line in folders_text.splitlines() if line.strip())
                if not folders:
                    folders = None

        return output_dir, state_path, index_path, source_name, input_path, since_ts, until_ts, folders

    def _selected_export_mode(self) -> ExportMode:
        value = self._var_export_mode.get()
        if value not in ("incremental", "overwrite"):
            raise ValueError("Export mode must be incremental or overwrite")
        return cast(ExportMode, value)

    def _start_export(self) -> None:
        try:
            output_dir, state_path, index_path, source_name, input_path, since_ts, until_ts, folders = self._validate_inputs()
            export_mode = self._selected_export_mode()
        except ValueError as exc:
            messagebox.showerror("Validation Error", str(exc))
            return

        self._btn_start.configure(state="disabled")
        self._btn_stop.configure(state="normal")
        self._set_progress_mode("determinate")
        self._progress_bar["value"] = 0
        self._var_progress.set("Starting export...")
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
            timezone_mode=self._var_timezone.get(),
            with_attachments=self._var_with_attachments.get(),
            export_mode=export_mode,
            use_streaming=self._var_use_streaming.get(),
            batch_size=1000,
            progress_queue=self._progress_queue,
            complete_queue=self._complete_queue,
        )
        self._worker.start()
        self._poll_progress()

    def _set_progress_mode(self, mode: str) -> None:
        if self._progress_mode == mode:
            return
        self._progress_bar.stop()
        self._progress_bar.configure(mode=mode)
        if mode == "indeterminate":
            self._progress_bar.start(10)
        self._progress_mode = mode

    def _stop_export(self) -> None:
        if self._worker is not None:
            self._worker.stop()
            self._var_progress.set("Stopping...")
            self._log("Stop requested, waiting for current batch to complete...")

    def _poll_progress(self) -> None:
        # Drain progress queue
        while True:
            try:
                msg = self._progress_queue.get_nowait()
            except queue.Empty:
                break

            self._var_progress.set(msg.message)
            self._status_bar.configure(text=msg.message)
            if msg.determinate and msg.total > 0:
                self._set_progress_mode("determinate")
                pct = min(100, (msg.processed / msg.total) * 100)
                self._progress_bar["value"] = pct
            else:
                self._set_progress_mode("indeterminate")
            self._log(msg.message)

        # Check for completion
        try:
            complete = self._complete_queue.get_nowait()
        except queue.Empty:
            # Not done yet, schedule next poll
            self._poll_after_id = self.root.after(100, self._poll_progress)
            return

        self._handle_completion(complete)

    def _handle_completion(self, complete: CompleteMessage) -> None:
        self._btn_start.configure(state="normal")
        self._btn_stop.configure(state="disabled")

        if complete.error is not None:
            self._set_progress_mode("determinate")
            self._var_progress.set("Export failed")
            self._status_bar.configure(text="Export failed")
            self._log(f"ERROR: {complete.error}")
            messagebox.showerror("Export Failed", complete.error)
        elif complete.stats is not None:
            self._set_progress_mode("determinate")
            stats = complete.stats
            summary = (
                f"Export complete!\n\n"
                f"Total mails: {stats.total_mails}\n"
                f"Exported: {stats.total_exported}\n"
                f"Skipped: {stats.total_skipped}\n"
                f"Files written: {stats.total_files_written}\n"
                f"Attachments: {stats.total_attachments_downloaded}\n"
                f"Time: {stats.total_elapsed_seconds:.1f}s"
            )
            if stats.failed_batches:
                summary += f"\n\nWarning: {len(stats.failed_batches)} batch(es) failed"

            self._var_progress.set("Export complete")
            self._status_bar.configure(text="Export complete")
            self._log(summary.replace("\n", " "))
            self._progress_bar["value"] = 100
            messagebox.showinfo("Export Complete", summary)
        else:
            self._set_progress_mode("determinate")
            self._var_progress.set("Export stopped")
            self._status_bar.configure(text="Export stopped")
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
