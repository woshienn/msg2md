import json
from datetime import datetime, timezone
from pathlib import Path

import pytest

from attachment_fetcher import FetchStats
from main import ExportStats, main
from offline_sources import MsgFileSource, PstFileSource
from outlook_client import FolderSelectorError


def _ts(day: str, *, end_of_day: bool = False) -> int:
    value = datetime.strptime(day, "%Y-%m-%d")
    if end_of_day:
        value = value.replace(hour=23, minute=59, second=59)
    return int(value.replace(tzinfo=timezone.utc).timestamp())


def test_main_export_command(monkeypatch, capsys, tmp_path: Path):
    called = {}

    def _fake_export_all(
        output_dir,
        state_path,
        index_path,
        source,
        since_ts=None,
        until_ts=None,
        folders=None,
        timezone_mode="local",
        with_attachments=False,
        export_mode="incremental",
        include_subfolders=True,
    ):
        called["output_dir"] = output_dir
        called["state_path"] = state_path
        called["index_path"] = index_path
        called["source"] = source
        called["since_ts"] = since_ts
        called["until_ts"] = until_ts
        called["folders"] = folders
        called["timezone_mode"] = timezone_mode
        called["with_attachments"] = with_attachments
        called["export_mode"] = export_mode
        called["include_subfolders"] = include_subfolders
        return ExportStats(total=3, exported=2, skipped=1, files_written=1, attachments_downloaded=4)

    monkeypatch.setattr("main.export_all", _fake_export_all)

    code = main(
        [
            "export",
            "--output",
            str(tmp_path / "out"),
            "--state",
            str(tmp_path / "state.json"),
            "--index",
            str(tmp_path / "attachment-index.json"),
            "--since",
            "2026-01-01",
            "--until",
            "2026-01-31",
            "--folders",
            "Inbox",
            "Archive/2026",
            "--timezone",
            "utc",
            "--with-attachments",
            "--export-mode",
            "overwrite",
        ]
    )

    out = capsys.readouterr().out
    assert code == 0
    assert "total=3 exported=2 skipped=1 files=1 attachments=4" in out
    assert called["output_dir"] == tmp_path / "out"
    assert called["state_path"] == tmp_path / "state.json"
    assert called["index_path"] == tmp_path / "attachment-index.json"
    assert called["since_ts"] == _ts("2026-01-01")
    assert called["until_ts"] == _ts("2026-01-31", end_of_day=True)
    assert called["folders"] == ("Inbox", "Archive/2026")
    assert called["timezone_mode"] == "utc"
    assert called["with_attachments"] is True
    assert called["export_mode"] == "overwrite"


def test_main_export_command(monkeypatch, capsys, tmp_path: Path):
    called = {}

    def _fake_export_all(
        output_dir,
        state_path,
        index_path,
        source,
        since_ts=None,
        until_ts=None,
        folders=None,
        timezone_mode="local",
        with_attachments=False,
        export_mode="incremental",
        include_subfolders=True,
    ):
        called["output_dir"] = output_dir
        called["state_path"] = state_path
        called["index_path"] = index_path
        called["source"] = source
        called["since_ts"] = since_ts
        called["until_ts"] = until_ts
        called["folders"] = folders
        called["timezone_mode"] = timezone_mode
        called["with_attachments"] = with_attachments
        called["export_mode"] = export_mode
        called["include_subfolders"] = include_subfolders
        return ExportStats(total=3, exported=2, skipped=1, files_written=1, attachments_downloaded=4)

    monkeypatch.setattr("main.export_all", _fake_export_all)

    code = main(
        [
            "export",
            "--output",
            str(tmp_path / "out"),
            "--state",
            str(tmp_path / "state.json"),
            "--index",
            str(tmp_path / "attachment-index.json"),
            "--since",
            "2026-01-01",
            "--until",
            "2026-01-31",
            "--folders",
            "Inbox",
            "Archive/2026",
            "--timezone",
            "utc",
            "--with-attachments",
            "--export-mode",
            "overwrite",
        ]
    )

    out = capsys.readouterr().out
    assert code == 0
    assert "total=3 exported=2 skipped=1 files=1 attachments=4" in out
    assert called["output_dir"] == tmp_path / "out"
    assert called["state_path"] == tmp_path / "state.json"
    assert called["index_path"] == tmp_path / "attachment-index.json"
    assert called["since_ts"] == _ts("2026-01-01")
    assert called["until_ts"] == _ts("2026-01-31", end_of_day=True)
    assert called["folders"] == ("Inbox", "Archive/2026")
    assert called["timezone_mode"] == "utc"
    assert called["with_attachments"] is True
    assert called["export_mode"] == "overwrite"



def test_main_export_streaming_command(monkeypatch, capsys, tmp_path: Path):
    called = {}

    class _FakeExporter:
        def __init__(self, batch_size):
            called["batch_size"] = batch_size

        def export_streaming(self, **kwargs):
            called.update(kwargs)
            return type(
                "_Stats",
                (),
                {
                    "total_mails": 3,
                    "total_exported": 2,
                    "total_skipped": 1,
                    "total_files_written": 1,
                    "total_attachments_downloaded": 4,
                },
            )()

    monkeypatch.setattr("optimized_export.StreamingExporter", _FakeExporter)

    code = main(
        [
            "export",
            "--output",
            str(tmp_path / "out"),
            "--state",
            str(tmp_path / "state.json"),
            "--index",
            str(tmp_path / "attachment-index.json"),
            "--streaming",
            "--batch-size",
            "50",
        ]
    )

    out = capsys.readouterr().out
    assert code == 0
    assert "total=3 exported=2 skipped=1 files=1 attachments=4" in out
    assert called["batch_size"] == 50
    assert called["output_dir"] == tmp_path / "out"
    assert called["state_path"] == tmp_path / "state.json"
    assert called["index_path"] == tmp_path / "attachment-index.json"
    assert called["folders"] is None
    assert called["export_mode"] == "incremental"



def test_main_export_streaming_overwrite_command(monkeypatch, capsys, tmp_path: Path):
    called = {}

    class _FakeExporter:
        def __init__(self, batch_size):
            called["batch_size"] = batch_size

        def export_streaming(self, **kwargs):
            called.update(kwargs)
            return type(
                "_Stats",
                (),
                {
                    "total_mails": 5,
                    "total_exported": 4,
                    "total_skipped": 1,
                    "total_files_written": 2,
                    "total_attachments_downloaded": 0,
                },
            )()

    monkeypatch.setattr("optimized_export.StreamingExporter", _FakeExporter)

    code = main(
        [
            "export",
            "--output",
            str(tmp_path / "out"),
            "--state",
            str(tmp_path / "state.json"),
            "--index",
            str(tmp_path / "attachment-index.json"),
            "--streaming",
            "--batch-size",
            "50",
            "--export-mode",
            "overwrite",
        ]
    )

    out = capsys.readouterr().out
    assert code == 0
    assert "total=5 exported=4 skipped=1 files=2 attachments=0" in out
    assert called["batch_size"] == 50
    assert called["export_mode"] == "overwrite"


def test_main_export_worker_emits_progress_and_completion(monkeypatch, capsys, tmp_path: Path):
    class _FakeSource:
        pass

    def _fake_build_source(source_name, input_path):
        assert source_name == "outlook"
        assert input_path is None
        return _FakeSource()

    def _fake_export_all(**kwargs):
        kwargs["progress_callback"](5, 2, "Topic", "Working")
        return ExportStats(total=5, exported=3, skipped=2, files_written=1, attachments_downloaded=4)

    monkeypatch.setattr("main._build_source", _fake_build_source)
    monkeypatch.setattr("main.export_all", _fake_export_all)

    code = main(
        [
            "export-worker",
            "--output",
            str(tmp_path / "out"),
            "--state",
            str(tmp_path / "state.json"),
            "--index",
            str(tmp_path / "attachment-index.json"),
            "--source",
            "outlook",
        ]
    )

    lines = [json.loads(line) for line in capsys.readouterr().out.strip().splitlines()]
    assert code == 0
    assert lines[0]["type"] == "progress"
    assert lines[0]["message"] == "Working"
    assert lines[1]["type"] == "complete"
    assert lines[1]["status"] == "completed"
    assert lines[1]["stats"]["total_exported"] == 3


def test_streaming_export_reports_scan_progress(monkeypatch, tmp_path: Path):
    from optimized_export import StreamingExportStats, StreamingExporter

    class _FakeMail:
        def __init__(self, message_id: str, subject: str, sent_ts: int):
            self.message_id = message_id
            self.subject = subject
            self.sent_ts = sent_ts

    class _FakeSource:
        def iter_all_mails(self, **kwargs):
            yield _FakeMail("1", "A", 1)
            yield _FakeMail("2", "B", 2)
            yield _FakeMail("3", "C", 3)

        def save_attachments(self, message_id, output_dir):
            return ()

    progress_events = []

    def _progress(total, processed, current_subject, message):
        progress_events.append((total, processed, current_subject, message))

    def _fake_export_all(**kwargs):
        return ExportStats(total=1, exported=1, skipped=0, files_written=1, attachments_downloaded=0)

    monkeypatch.setattr("optimized_export.export_all", _fake_export_all)

    exporter = StreamingExporter(batch_size=2)
    stats = exporter.export_streaming(
        output_dir=tmp_path / "out",
        state_path=tmp_path / "state.json",
        index_path=tmp_path / "attachment-index.json",
        source=_FakeSource(),
        progress_callback=_progress,
    )

    assert isinstance(stats, StreamingExportStats)
    assert any("Scanning Outlook..." in message for _, _, _, message in progress_events)
    assert any(message == "Prepared batch of 2 mails after scanning 2" for _, _, _, message in progress_events)


called = {}


def _fake_export_all(*args, **kwargs):
    called.update(kwargs)
    return ExportStats(total=0, exported=0, skipped=0, files_written=0)

    monkeypatch.setattr("main.export_all", _fake_export_all)

    code = main(
        [
            "export",
            "--output",
            str(tmp_path / "out"),
            "--state",
            str(tmp_path / "state.json"),
            "--index",
            str(tmp_path / "attachment-index.json"),
        ]
    )

    assert code == 0
    assert called["timezone_mode"] == "local"
    assert called["with_attachments"] is False
    assert called["export_mode"] == "incremental"


def test_main_export_help_shows_date_boundary_descriptions(capsys):
    with pytest.raises(SystemExit) as exc:
        main(["export", "--help"])
    assert exc.value.code == 0

    out = capsys.readouterr().out
    assert "--since" in out
    assert "Start date YYYY-MM-DD" in out
    assert "00:00:00 in selected timezone" in out
    assert "--until" in out
    assert "End date YYYY-MM-DD" in out
    assert "23:59:59 in selected timezone" in out
    assert "--timezone" in out
    assert "--with-attachments" in out
    assert "--export-mode" in out
    assert "incremental" in out
    assert "overwrite" in out
    assert "--folders" in out
    assert "--source" in out
    assert "--input" in out


def test_main_export_uses_msg_source(monkeypatch, tmp_path: Path):
    called = {}
    msg_path = tmp_path / "sample.msg"
    msg_path.write_text("x", encoding="utf-8")

    def _fake_export_all(*args, **kwargs):
        called.update(kwargs)
        return ExportStats(total=0, exported=0, skipped=0, files_written=0)

    monkeypatch.setattr("main.export_all", _fake_export_all)

    code = main(
        [
            "export",
            "--output",
            str(tmp_path / "out"),
            "--state",
            str(tmp_path / "state.json"),
            "--index",
            str(tmp_path / "attachment-index.json"),
            "--source",
            "msg",
            "--input",
            str(msg_path),
        ]
    )

    assert code == 0
    assert isinstance(called["source"], MsgFileSource)


def test_main_export_requires_input_for_msg(monkeypatch, tmp_path: Path):
    monkeypatch.setattr("main.export_all", lambda *args, **kwargs: None)

    with pytest.raises(SystemExit) as exc:
        main(
            [
                "export",
                "--output",
                str(tmp_path / "out"),
                "--state",
                str(tmp_path / "state.json"),
                "--index",
                str(tmp_path / "attachment-index.json"),
                "--source",
                "msg",
            ]
        )

    assert exc.value.code == 2


def test_main_export_rejects_invalid_date(monkeypatch, tmp_path: Path):
    monkeypatch.setattr("main.export_all", lambda *args, **kwargs: None)

    with pytest.raises(SystemExit) as exc:
        main(
            [
                "export",
                "--output",
                str(tmp_path / "out"),
                "--state",
                str(tmp_path / "state.json"),
                "--index",
                str(tmp_path / "attachment-index.json"),
                "--since",
                "2026/01/01",
            ]
        )

    assert exc.value.code == 2


def test_main_export_rejects_inverted_range(monkeypatch, tmp_path: Path):
    monkeypatch.setattr("main.export_all", lambda *args, **kwargs: None)

    with pytest.raises(SystemExit) as exc:
        main(
            [
                "export",
                "--output",
                str(tmp_path / "out"),
                "--state",
                str(tmp_path / "state.json"),
                "--index",
                str(tmp_path / "attachment-index.json"),
                "--since",
                "2026-01-02",
                "--until",
                "2026-01-01",
            ]
        )

    assert exc.value.code == 2


def test_main_export_rejects_blank_folder_selectors(monkeypatch, tmp_path: Path):
    monkeypatch.setattr(
        "main.export_all",
        lambda *args, **kwargs: (_ for _ in ()).throw(FolderSelectorError("Folder selectors cannot be blank")),
    )

    with pytest.raises(SystemExit) as exc:
        main(
            [
                "export",
                "--output",
                str(tmp_path / "out"),
                "--state",
                str(tmp_path / "state.json"),
                "--index",
                str(tmp_path / "attachment-index.json"),
                "--folders",
                "   ",
            ]
        )

    assert exc.value.code == 2


def test_main_export_rejects_unmatched_folders(monkeypatch, tmp_path: Path):
    monkeypatch.setattr(
        "main.export_all",
        lambda *args, **kwargs: (_ for _ in ()).throw(FolderSelectorError("No Outlook folders matched selectors: X")),
    )

    with pytest.raises(SystemExit) as exc:
        main(
            [
                "export",
                "--output",
                str(tmp_path / "out"),
                "--state",
                str(tmp_path / "state.json"),
                "--index",
                str(tmp_path / "attachment-index.json"),
                "--folders",
                "X",
            ]
        )
    assert exc.value.code == 2


def test_schedule_enable_writes_wrapper_script(monkeypatch, tmp_path: Path, capsys):
    written = {}
    called = {}

    def _fake_write_task_cmd(*, task_name, exe_path, args=""):
        written["task_name"] = task_name
        written["exe_path"] = exe_path
        written["args"] = args
        return tmp_path / "msg2md-daily.cmd"

    def _fake_run_schtasks(arguments):
        called["arguments"] = arguments
        return type("Result", (), {"returncode": 0, "stderr": "", "stdout": "ok"})()

    monkeypatch.setattr("main._windows_write_task_cmd", _fake_write_task_cmd)
    monkeypatch.setattr("main._run_schtasks", _fake_run_schtasks)
    monkeypatch.setattr("main.os.name", "nt")

    code = main(
        [
            "schedule",
            "enable",
            "--exe",
            str(tmp_path / "msg2md.exe"),
            "--time",
            "16:00",
            "--args",
            "export --output C:/msg2md/md --state C:/msg2md/state/state.json --index C:/msg2md/state/attachment-index.json --streaming --batch-size 50",
        ]
    )

    out = capsys.readouterr().out
    assert code == 0
    assert "schedule_enabled=true" in out
    assert written["task_name"] == "msg2md-daily"
    assert "--streaming --batch-size 50" in written["args"]
    assert called["arguments"][7] == str(tmp_path / "msg2md-daily.cmd")


def test_schedule_disable_deletes_wrapper_script(monkeypatch, tmp_path: Path, capsys):
    deleted = {}

    def _fake_run_schtasks(arguments):
        return type("Result", (), {"returncode": 0, "stderr": "", "stdout": "ok"})()

    def _fake_delete_task_cmd(*, task_name):
        deleted["task_name"] = task_name

    monkeypatch.setattr("main._run_schtasks", _fake_run_schtasks)
    monkeypatch.setattr("main._windows_delete_task_cmd", _fake_delete_task_cmd)
    monkeypatch.setattr("main.os.name", "nt")

    code = main(["schedule", "disable", "--task-name", "my-task"])

    out = capsys.readouterr().out
    assert code == 0
    assert "schedule_disabled=true" in out
    assert deleted["task_name"] == "my-task"


def test_main_fetch_attachments_command(monkeypatch, capsys, tmp_path: Path):
    called = {}

    def _fake_fetch(output_dir, index_path, source, by, value):
        called["output_dir"] = output_dir
        called["index_path"] = index_path
        called["source"] = source
        called["by"] = by
        called["value"] = value
        return FetchStats(requested=2, downloaded=5)

    monkeypatch.setattr("main.fetch_attachments_on_demand", _fake_fetch)

    code = main(
        [
            "fetch-attachments",
            "--output",
            str(tmp_path / "files"),
            "--index",
            str(tmp_path / "attachment-index.json"),
            "--by",
            "message-id",
            "--value",
            "m1",
        ]
    )

    out = capsys.readouterr().out
    assert code == 0
    assert "requested=2 downloaded=5" in out
    assert str(called["output_dir"]) == str(tmp_path / "files")
    assert str(called["index_path"]) == str(tmp_path / "attachment-index.json")
    assert called["by"] == "message-id"
    assert called["value"] == "m1"


def test_main_fetch_attachments_uses_pst_source(monkeypatch, capsys, tmp_path: Path):
    called = {}
    pst_path = tmp_path / "archive.pst"
    pst_path.write_text("pst", encoding="utf-8")

    def _fake_fetch(output_dir, index_path, source, by, value):
        called["source"] = source
        return FetchStats(requested=0, downloaded=0)

    monkeypatch.setattr("main.fetch_attachments_on_demand", _fake_fetch)

    code = main(
        [
            "fetch-attachments",
            "--output",
            str(tmp_path / "files"),
            "--index",
            str(tmp_path / "attachment-index.json"),
            "--by",
            "message-id",
            "--value",
            "m1",
            "--source",
            "pst",
            "--input",
            str(pst_path),
        ]
    )

    capsys.readouterr()
    assert code == 0
    assert isinstance(called["source"], PstFileSource)

