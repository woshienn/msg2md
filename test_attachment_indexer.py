from attachment_indexer import AttachmentIndex


def test_attachment_index_add_messages_persists_and_reloads(tmp_path):
    path = tmp_path / "attachment-index.json"
    index = AttachmentIndex(path)

    written = index.add_messages(
        (
            ("m1", "topic", "Topic"),
            ("m2", "topic", "Topic"),
            ("m1", "topic", "Topic"),
        )
    )

    loaded = AttachmentIndex(path)

    assert written == 2
    assert loaded.message_ids_for_group("topic") == ("m1", "m2")
