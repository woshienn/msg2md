from datetime import datetime, timezone

from markdown_renderer import GroupedMail, render_group_markdown
from subject_grouper import AttachmentMeta, MailLike


def _mail(
    mid: str,
    subject: str,
    sender: str,
    recipients: tuple[str, ...],
    ts: int,
    cc_recipients: tuple[str, ...] = (),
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
        cc_recipients=cc_recipients,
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


def test_render_group_markdown_orders_by_time_descending():
    newer = _mail("2", "Topic", "b@example.com", ("a@example.com",), 1_700_000_100)
    older = _mail("1", "Topic", "a@example.com", ("b@example.com",), 1_700_000_000)

    group = GroupedMail(
        group_key="topic__part1",
        subject="Topic",
        mails=(newer, older),
    )

    content = render_group_markdown(group)

    first_pos = content.find("## Mail 1")
    newer_id_pos = content.find("- Message-ID: 2")
    older_id_pos = content.find("- Message-ID: 1")

    assert first_pos != -1
    assert newer_id_pos < older_id_pos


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
    assert "- Cc:" not in content


def test_render_group_markdown_includes_cc_when_present():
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
                cc_recipients=("cc1@example.com", "cc2@example.com"),
            ),
        ),
    )

    content = render_group_markdown(group)

    assert "- Cc: cc1@example.com, cc2@example.com" in content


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


def test_render_group_markdown_strips_original_message_for_one_line_reply():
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
                body_text=(
                    "Thanks\n\n"
                    "-----Original Message-----\n"
                    "From: alice@example.com\n"
                    "Sent: Monday\n"
                    "Old content"
                ),
            ),
        ),
    )

    content = render_group_markdown(group)

    assert "Thanks" in content
    assert "-----Original Message-----" in content
    assert "Old content" in content



def test_render_group_markdown_strips_original_message_block_in_text_body():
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
                body_text=(
                    "Latest update\n"
                    "Please review the draft\n\n"
                    "-----Original Message-----\n"
                    "From: alice@example.com\n"
                    "Sent: Monday\n"
                    "Old content"
                ),
            ),
        ),
    )

    content = render_group_markdown(group)

    assert "Latest update" in content
    assert "Please review the draft" in content
    assert "-----Original Message-----" in content
    assert "Old content" in content


def test_render_group_markdown_strips_on_wrote_pattern():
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
                body_text=(
                    "Thanks, done.\n"
                    "Shipped in branch master.\n\n"
                    "On Tue, Apr 14, 2026 at 9:00 AM Bob wrote:\n"
                    "> prior note"
                ),
            ),
        ),
    )

    content = render_group_markdown(group)

    assert "Thanks, done." in content
    assert "Shipped in branch master." in content
    assert "wrote:" in content
    assert "prior note" in content


def test_render_group_markdown_strips_quoted_history_in_html_converted_body():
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
                body_text="",
                body_html=(
                    "<p>New summary</p>"
                    "<p>Action item complete</p>"
                    "<p>&gt; From: old@example.com</p>"
                    "<p>&gt; Sent: Monday</p>"
                    "<p>&gt; Subject: Topic</p>"
                ),
            ),
        ),
    )

    content = render_group_markdown(group)

    assert "New summary" in content
    assert "Action item complete" in content
    assert "> From:" in content
    assert "> Sent:" in content


def test_render_group_markdown_strips_outlook_html_reply_separator():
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
                body_text="",
                body_html=(
                    "<p>Latest update</p>"
                    "<p>Please proceed</p>"
                    "<div style='border:none;border-top:solid #E1E1E1 1.0pt;padding:3.0pt 0in 0in 0in'>"
                    "<p><b>From:</b> alice@example.com</p>"
                    "<p><b>Sent:</b> Monday</p>"
                    "<p>Old content</p>"
                    "</div>"
                ),
            ),
        ),
    )

    content = render_group_markdown(group)

    assert "Latest update" in content
    assert "Please proceed" in content
    assert "From: alice@example.com" in content
    assert "Old content" in content


def test_render_group_markdown_strips_on_single_from_marker_line():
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
                body_text=(
                    "Latest update\n"
                    "Please proceed\n\n"
                    "From: alice@example.com\n"
                    "Old content"
                ),
            ),
        ),
    )

    content = render_group_markdown(group)

    assert "Latest update" in content
    assert "Please proceed" in content
    assert "From: alice@example.com" in content
    assert "Old content" in content


def test_render_group_markdown_strips_on_single_chinese_recipient_marker_line():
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
                body_text=(
                    "已处理，见上文\n\n"
                    "收件人：bob@example.com\n"
                    "历史内容"
                ),
            ),
        ),
    )

    content = render_group_markdown(group)

    assert "已处理，见上文" in content
    assert "收件人：bob@example.com" in content
    assert "历史内容" in content


def test_render_group_markdown_inserts_message_id_at_duplicate_history_split():
    group = GroupedMail(
        group_key="topic",
        subject="Topic",
        mails=(
            _mail(
                "3@example.com",
                "FWD: Topic",
                "c@example.com",
                ("d@example.com",),
                1_700_000_200,
                body_text=(
                    "Forwarding this thread\nPlease review\n\n"
                    "-----Original Message-----\n"
                    "Message-ID: <2@example.com>\n"
                    "From: b@example.com\n"
                    "Sent: Tuesday\n"
                    "Follow-up update\n"
                    "Merged to master\n\n"
                    "-----Original Message-----\n"
                    "Message-ID: <1@example.com>\n"
                    "From: a@example.com\n"
                    "Sent: Monday\n"
                    "Initial decision\n"
                    "Keep option A\n\n"
                    "Extra trailing note"
                ),
            ),
            _mail(
                "2@example.com",
                "RE: Topic",
                "b@example.com",
                ("a@example.com",),
                1_700_000_100,
                body_text=(
                    "Follow-up update\nMerged to master\n\n"
                    "-----Original Message-----\n"
                    "Message-ID: <1@example.com>\n"
                    "From: a@example.com\n"
                    "Sent: Monday\n"
                    "Initial decision\n"
                    "Keep option A"
                ),
            ),
            _mail(
                "1@example.com",
                "Topic",
                "a@example.com",
                ("b@example.com",),
                1_700_000_000,
                body_text="Initial decision\nKeep option A",
            ),
        ),
    )

    content = render_group_markdown(group)

    assert "Forwarding this thread" in content
    assert "Please review" in content
    assert "Extra trailing note" in content
    assert "Message-ID: <2@example.com>" in content
    assert content.count("Initial decision") == 3
    assert content.count("Keep option A") == 3


def test_render_group_markdown_strips_chinese_on_wrote_pattern():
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
                body_text=(
                    "已处理。\n\n"
                    "在 2026年4月15日，Bob 写道：\n"
                    "> 之前的内容"
                ),
            ),
        ),
    )

    content = render_group_markdown(group)

    assert "已处理。" in content
    assert "写道" in content
    assert "之前的内容" in content


def test_render_group_markdown_strips_unquoted_reply_header_block():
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
                body_text=(
                    "Latest status\n"
                    "Done and verified\n\n"
                    "From: alice@example.com\n"
                    "Sent: Monday, April 14, 2026 09:00\n"
                    "To: bob@example.com\n"
                    "Subject: Topic\n"
                    "Initial decision"
                ),
            ),
        ),
    )

    content = render_group_markdown(group)

    assert "Latest status" in content
    assert "Done and verified" in content
    assert "From: alice@example.com" in content
    assert "Initial decision" in content


def test_render_group_markdown_keeps_message_id_line_without_reply_context():
    group = GroupedMail(
        group_key="topic",
        subject="Topic",
        mails=(
            _mail(
                "1@example.com",
                "Topic",
                "a@example.com",
                ("b@example.com",),
                1_700_000_100,
                body_text=(
                    "Investigated delivery issue\n\n"
                    "Message-ID: <2@example.com>\n"
                    "Root cause confirmed"
                ),
            ),
            _mail(
                "2@example.com",
                "RE: Topic",
                "b@example.com",
                ("a@example.com",),
                1_700_000_000,
                body_text="Older context",
            ),
        ),
    )

    content = render_group_markdown(group)

    assert "Message-ID: <2@example.com>" in content
    assert "Root cause confirmed" in content

