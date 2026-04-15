from subject_grouper import MailLike, group_key, normalize_subject


def test_normalize_subject_strips_reply_forward_prefixes():
    assert normalize_subject("Re: FW:  Project Update  ") == "project update"


def test_normalize_subject_handles_empty_after_prefixes():
    assert normalize_subject("RE: FW:") == "(no subject)"


def test_normalize_subject_strips_external_and_chinese_prefixes():
    assert normalize_subject("[EXTERNAL] 回复： 转发: 进度同步") == "进度同步"


def test_group_key_same_normalized_subject_returns_same_key():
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

    assert first == "design review"
    assert second == "design review"


def test_group_key_keeps_single_group_when_time_gap_large():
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

    assert first == "status sync"
    assert second == "status sync"




def test_normalize_subject_handles_empty_after_external_prefix():
    assert normalize_subject("[EXTERNAL]   ") == "(no subject)"


def test_normalize_subject_strips_repeated_external_prefixes():
    assert normalize_subject("[EXTERNAL] [EXTERNAL] RE: topic") == "topic"
