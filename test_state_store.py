import json
from pathlib import Path

from state_store import StateStore


def test_state_store_returns_false_for_unseen_message(tmp_path: Path):
    store = StateStore(tmp_path / "state.json")

    assert store.is_processed("m1") is False


def test_state_store_mark_processed_is_idempotent(tmp_path: Path):
    store = StateStore(tmp_path / "state.json")

    first = store.mark_processed("m1", "topic__part1")
    second = store.mark_processed("m1", "topic__part1")

    assert first is True
    assert second is False
    assert store.is_processed("m1") is True


def test_state_store_persists_and_reloads(tmp_path: Path):
    path = tmp_path / "state.json"
    store = StateStore(path)
    store.mark_processed("m1", "topic__part1")
    store.mark_processed("m2", "topic__part2")

    loaded = StateStore(path)

    assert loaded.is_processed("m1") is True
    assert loaded.is_processed("m2") is True


def test_state_store_mark_processed_many_persists_and_reloads(tmp_path: Path):
    path = tmp_path / "state.json"
    store = StateStore(path)

    written = store.mark_processed_many((("m1", "topic__part1"), ("m2", "topic__part2"), ("m1", "topic__part1")))

    loaded = StateStore(path)

    assert written == 2
    assert loaded.is_processed("m1") is True
    assert loaded.is_processed("m2") is True


def test_state_store_writes_valid_json_shape(tmp_path: Path):
    path = tmp_path / "state.json"
    store = StateStore(path)
    store.mark_processed("m1", "topic__part1")

    content = json.loads(path.read_text(encoding="utf-8"))

    assert sorted(content.keys()) == ["processed", "version"]
    assert content["version"] == 1
    assert content["processed"]["m1"] == "topic__part1"
