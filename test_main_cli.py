from pathlib import Path

from attachment_fetcher import FetchStats
from main import ExportStats, main


def test_main_export_command(monkeypatch, capsys, tmp_path: Path):
    called = {}

    def _fake_export_all(output_dir, state_path, index_path, source):
        called["output_dir"] = output_dir
        called["state_path"] = state_path
        called["index_path"] = index_path
        called["source"] = source
        return ExportStats(total=3, exported=2, skipped=1, files_written=1)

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

    out = capsys.readouterr().out
    assert code == 0
    assert "total=3 exported=2 skipped=1 files=1" in out
    assert called["output_dir"] == tmp_path / "out"
    assert called["state_path"] == tmp_path / "state.json"
    assert called["index_path"] == tmp_path / "attachment-index.json"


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
    assert called["output_dir"] == tmp_path / "files"
    assert called["index_path"] == tmp_path / "attachment-index.json"
    assert called["by"] == "message-id"
    assert called["value"] == "m1"
