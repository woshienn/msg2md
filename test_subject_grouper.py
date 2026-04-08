import pytest

from subject_grouper import MailLike, normalize_subject, group_key


def test_normalize_subject_strips_reply_forward_prefixes():
    assert normalize_subject("Re: FW:  Project Update  ") == "project update"


def test_normalize_subject_handles_empty_after_prefixes():
    assert normalize_subject("RE: FW:") == "(no subject)"


def test_group_key_same_subject_same_part_when_close_in_time_and_people():
    base = MailLike(
        message_id="1",
        subject="Re: Design Review",
        sender="a@example.com",
        recipients=("b@example.com",),
        sent_ts=1_700_000_000,
    )
    next_mail = MailLike(
        message_id="2",
        subject="FW: design review",
        sender="b@example.com",
        recipients=("a@example.com",),
        sent_ts=1_700_000_100,
    )

    state = {}
    first = group_key(base, state)
    second = group_key(next_mail, state)

    assert first == "design review__part1"
    assert second == "design review__part1"


def test_group_key_splits_part_when_time_gap_large():
    first_mail = MailLike(
        message_id="1",
        subject="status sync",
        sender="a@example.com",
        recipients=("b@example.com",),
        sent_ts=1_700_000_000,
    )
    much_later = MailLike(
        message_id="2",
        subject="RE: status sync",
        sender="a@example.com",
        recipients=("b@example.com",),
        sent_ts=1_700_000_000 + 31 * 24 * 3600,
    )

    state = {}
    first = group_key(first_mail, state)
    second = group_key(much_later, state)

    assert first == "status sync__part1"
    assert second == "status sync__part2"


def test_group_key_splits_part_when_people_overlap_too_low():
    first_mail = MailLike(
        message_id="1",
        subject="Quarterly Plan",
        sender="a@example.com",
        recipients=("b@example.com",),
        sent_ts=1_700_000_000,
    )
    different_thread = MailLike(
        message_id="2",
        subject="RE: quarterly plan",
        sender="x@example.com",
        recipients=("y@example.com",),
        sent_ts=1_700_000_100,
    )

    state = {}
    first = group_key(first_mail, state)
    second = group_key(different_thread, state)

    assert first == "quarterly plan__part1"
    assert second == "quarterly plan__part2"
