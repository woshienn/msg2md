from datetime import datetime, timezone

from markdown_renderer import GroupedMail, render_group_markdown
from subject_grouper import AttachmentMeta, MailLike


def _mail(
    mid: str,
    subject: str,
    sender: str,
    recipients: tuple[str, ...],
    ts: int,
    attachments: tuple[AttachmentMeta, ...] = (),
    body_text: str = "",
    body_html: str = "",
) -> MailLike:
    return MailLike(
        message_id=mid,
        subject=subject,
        sender=sender,
        recipients=recipients,
        sent_ts=ts,
        attachments=attachments,
        body_text=body_text,
        body_html=body_html,
    )


def test_render_group_markdown_contains_header_and_count():
    group = GroupedMail(
        group_key="design review__part1",
        subject="Design Review",
        mails=(
            _mail("1", "Design Review", "a@example.com", ("b@example.com",), 1_700_000_000),
            _mail("2", "RE: Design Review", "b@example.com", ("a@example.com",), 1_700_000_100),
        ),
    )

    content = render_group_markdown(group)

    assert "# Design Review" in content
    assert "- Group: design review__part1" in content
    assert "- Mail count: 2" in content


def test_render_group_markdown_orders_by_time_ascending():
    newer = _mail("2", "Topic", "b@example.com", ("a@example.com",), 1_700_000_100)
    older = _mail("1", "Topic", "a@example.com", ("b@example.com",), 1_700_000_000)

    group = GroupedMail(
        group_key="topic__part1",
        subject="Topic",
        mails=(newer, older),
    )

    content = render_group_markdown(group)

    first_pos = content.find("## Mail 1")
    older_id_pos = content.find("- Message-ID: 1")
    newer_id_pos = content.find("- Message-ID: 2")

    assert first_pos != -1
    assert older_id_pos < newer_id_pos


def test_render_group_markdown_includes_mail_fields_utc():
    ts = 1_700_000_000
    group = GroupedMail(
        group_key="topic__part1",
        subject="Topic",
        mails=(
            _mail("1", "Topic", "a@example.com", ("b@example.com", "c@example.com"), ts),
        ),
    )

    content = render_group_markdown(group, timezone_mode="utc")

    iso = datetime.fromtimestamp(ts, tz=timezone.utc).isoformat()
    assert "- From: a@example.com" in content
    assert "- To: b@example.com, c@example.com" in content
    assert f"- Date: {iso}" in content


def test_render_group_markdown_includes_attachment_metadata():
    ts = 1_700_000_000
    group = GroupedMail(
        group_key="topic__part1",
        subject="Topic",
        mails=(
            _mail(
                "1",
                "Topic",
                "a@example.com",
                ("b@example.com",),
                ts,
                attachments=(
                    AttachmentMeta(filename="a.pdf", size_bytes=1024),
                    AttachmentMeta(filename="b.png", size_bytes=2048),
                ),
            ),
        ),
    )

    content = render_group_markdown(group)

    assert "- Attachment count: 2" in content
    assert "### Attachments" in content
    assert "- a.pdf (1024 bytes)" in content
    assert "- b.png (2048 bytes)" in content


def test_render_group_markdown_includes_attachment_links_when_provided():
    group = GroupedMail(
        group_key="topic__part1",
        subject="Topic",
        mails=(
            _mail(
                "1",
                "Topic",
                "a@example.com",
                ("b@example.com",),
                1_700_000_000,
                attachments=(AttachmentMeta(filename="a.pdf", size_bytes=1024),),
            ),
        ),
    )

    content = render_group_markdown(
        group,
        attachment_links_by_message_id={"1": ("topic__part1.attachments/1/a.pdf",)},
    )

    assert "- Attachment count: 1" in content
    assert "- [a.pdf](topic__part1.attachments/1/a.pdf) (1024 bytes)" in content


def test_render_group_markdown_prefers_text_body():
    group = GroupedMail(
        group_key="topic__part1",
        subject="Topic",
        mails=(
            _mail(
                "1",
                "Topic",
                "a@example.com",
                ("b@example.com",),
                1_700_000_000,
                body_text="plain body",
                body_html="<p>html body</p>",
            ),
        ),
    )

    content = render_group_markdown(group)

    assert "### Body" in content
    assert "plain body" in content
    assert "```html" not in content




def test_render_group_markdown_prefers_html_when_table_present():
    group = GroupedMail(
        group_key="topic__part1",
        subject="Topic",
        mails=(
            _mail(
                "1",
                "Topic",
                "a@example.com",
                ("b@example.com",),
                1_700_000_000,
                body_text="plain body without table",
                body_html="<table><tr><th>Name</th><th>Value</th></tr><tr><td>A</td><td>1</td></tr></table>",
            ),
        ),
    )

    content = render_group_markdown(group)

    assert "| Name | Value |" in content
    assert "| A | 1 |" in content


def test_render_group_markdown_compacts_excessive_blank_lines_in_text_body():
    group = GroupedMail(
        group_key="topic__part1",
        subject="Topic",
        mails=(
            _mail(
                "1",
                "Topic",
                "a@example.com",
                ("b@example.com",),
                1_700_000_000,
                body_text="line1\n\n\n\nline2\n\n\nline3\n",
            ),
        ),
    )

    content = render_group_markdown(group)

    assert "line1\n\nline2\n\nline3" in content
    assert "\n\n\n" not in content
