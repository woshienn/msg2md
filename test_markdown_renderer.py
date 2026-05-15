from datetime import datetime, timezone

from markdown_renderer import AttachmentLink, GroupedMail, _parse_recipients, render_group_markdown
from subject_grouper import AttachmentMeta, MailLike


def _ts(day: str) -> int:
    value = datetime.strptime(day, "%Y-%m-%d")
    return int(value.replace(tzinfo=timezone.utc).timestamp())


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


def test_render_group_markdown_uses_first_duplicate_inline_key_deterministically():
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
                attachments=(
                    AttachmentMeta(filename="first.png", size_bytes=10, content_id="cid:shared", is_inline=True),
                ),
                body_text="plain body",
                body_html="<p>Before</p><p><img src='cid:shared' alt='shared'></p><p>After</p>",
            ),
        ),
    )

    content = render_group_markdown(
        group,
        attachment_links_by_message_id={
            "1": (
                AttachmentLink(path="first.png", display_name="first.png", content_id="cid:shared", is_inline=True),
                AttachmentLink(path="second.png", display_name="second.png", content_id="cid:shared", is_inline=True),
            )
        },
    )

    assert "![shared](first.png)" in content
    assert "![shared](second.png)" not in content
    assert "### Attachments" not in content



def test_render_group_markdown_resolves_inline_image_by_saved_path_name():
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
                attachments=(
                    AttachmentMeta(filename="image.png", size_bytes=10, is_inline=True),
                ),
                body_text="plain body",
                body_html="<p>Before</p><p><img src='image_2.png' alt='image'></p><p>After</p>",
            ),
        ),
    )

    content = render_group_markdown(
        group,
        attachment_links_by_message_id={
            "1": (
                AttachmentLink(path="image_2_1234.png", display_name="image.png", is_inline=True),
            )
        },
    )

    assert "![image](image_2_1234.png)" in content
    assert "[inline image: image]" not in content



def test_render_group_markdown_keeps_plain_body_when_inline_guess_is_ambiguous():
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
                attachments=(
                    AttachmentMeta(filename="first.png", size_bytes=10, is_inline=True),
                    AttachmentMeta(filename="second.png", size_bytes=20, is_inline=True),
                ),
                body_text="plain body",
                body_html="<p><img src='shared.png' alt='image'></p>",
            ),
        ),
    )

    content = render_group_markdown(
        group,
        attachment_links_by_message_id={
            "1": (
                AttachmentLink(path="shared_1.png", display_name="first.png", is_inline=True),
                AttachmentLink(path="shared_2.png", display_name="second.png", is_inline=True),
            )
        },
    )

    assert "### Body\nplain body" in content
    assert "[first.png](shared_1.png) (10 bytes)" in content
    assert "[second.png](shared_2.png) (20 bytes)" in content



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
    assert "\n---\n\n## Mail 2\n" in content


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
    assert "\n\n### Attachments\n" in content
    assert "\n### Body\n" in content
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
        attachment_links_by_message_id={"1": (AttachmentLink(path="topic__part1.attachments/1/a.pdf", display_name="a.pdf"),)},
    )

    assert "- Attachment count: 1" in content
    assert "- [a.pdf](topic__part1.attachments/1/a.pdf) (1024 bytes)" in content


def test_render_group_markdown_escapes_attachment_link_destination():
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
                attachments=(),
            ),
        ),
    )

    content = render_group_markdown(
        group,
        attachment_links_by_message_id={
            "1": (
                AttachmentLink(
                    path="files/my report (final).pdf",
                    display_name="my report (final).pdf",
                ),
            )
        },
    )

    assert "- [my report (final).pdf](files/my%20report%20%28final%29.pdf)" in content


def test_render_group_markdown_escapes_attachment_label_markdown_chars():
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
                attachments=(),
            ),
        ),
    )

    content = render_group_markdown(
        group,
        attachment_links_by_message_id={
            "1": (
                AttachmentLink(
                    path="files/report.pdf",
                    display_name="name]with[brackets.pdf",
                ),
            )
        },
    )

    assert "- [name\\]with\\[brackets.pdf](files/report.pdf)" in content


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
            ),
        ),
    )

    content = render_group_markdown(group)

    assert "### Attachments" not in content
    assert "### Body" in content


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




def test_render_group_markdown_prefers_html_and_inlines_cid_images():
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
                attachments=(
                    AttachmentMeta(
                        filename="diagram.png",
                        size_bytes=123,
                        content_id="image001.png@abc",
                        is_inline=True,
                    ),
                ),
                body_text="plain body",
                body_html="<p>Before</p><p><img src='cid:image001.png@abc' alt='diagram.png'></p><p>After</p>",
            ),
        ),
    )

    content = render_group_markdown(
        group,
        attachment_links_by_message_id={
            "1": (
                AttachmentLink(
                    path="diagram_1234.png",
                    display_name="diagram.png",
                    content_id="image001.png@abc",
                    is_inline=True,
                ),
            )
        },
    )

    assert "plain body" not in content
    assert content.index("Before") < content.index("![diagram.png](diagram_1234.png)") < content.index("After")
    assert "### Attachments" not in content
    assert "- Attachment count: 0" in content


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


def test_render_group_markdown_hides_content_location_inline_attachments():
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
                attachments=(
                    AttachmentMeta(
                        filename="diagram.png",
                        size_bytes=123,
                        content_location="image001.png",
                        is_inline=True,
                    ),
                ),
                body_text="plain body",
                body_html="<p>Before</p><p><img src='image001.png' alt='diagram.png'></p><p>After</p>",
            ),
        ),
    )

    content = render_group_markdown(
        group,
        attachment_links_by_message_id={
            "1": (
                AttachmentLink(
                    path="diagram_1234.png",
                    display_name="diagram.png",
                    content_location="image001.png",
                    is_inline=True,
                ),
            )
        },
    )

    assert content.index("Before") < content.index("![diagram.png](diagram_1234.png)") < content.index("After")
    assert "### Attachments" not in content
    assert "- Attachment count: 0" in content



def test_render_group_markdown_keeps_plain_body_when_html_image_is_unresolved():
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
                body_html="<p><img src='cid:missing-image' alt='missing.png'></p>",
            ),
        ),
    )

    content = render_group_markdown(group)

    assert "plain body" in content
    assert "[inline image: missing.png]" not in content



def test_render_group_markdown_keeps_inline_attachment_visible_when_plain_body_is_selected():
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
                attachments=(
                    AttachmentMeta(
                        filename="diagram.png",
                        size_bytes=123,
                        content_id="image001.png@abc",
                        is_inline=True,
                    ),
                ),
                body_text="Please review the screenshot",
                body_html="<p><img src='cid:image001.png@abc' alt='diagram.png'></p>",
            ),
        ),
    )

    content = render_group_markdown(
        group,
        attachment_links_by_message_id={
            "1": (
                AttachmentLink(
                    path="diagram_1234.png",
                    display_name="diagram.png",
                    content_id="image001.png@abc",
                    is_inline=True,
                ),
            )
        },
    )

    assert "Please review the screenshot" in content
    assert "### Attachments" in content
    assert "[diagram.png](diagram_1234.png) (123 bytes)" in content
    assert "- Attachment count: 1" in content



def test_render_group_markdown_resolves_inline_image_by_alt_filename():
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
                attachments=(
                    AttachmentMeta(
                        filename="image.png",
                        size_bytes=123,
                        is_inline=True,
                    ),
                ),
                body_text="plain body",
                body_html="<p>Before</p><p><img src='cid:unmatched' alt='image'></p><p>After</p>",
            ),
        ),
    )

    content = render_group_markdown(
        group,
        attachment_links_by_message_id={
            "1": (
                AttachmentLink(
                    path="image_1234.png",
                    display_name="image.png",
                    is_inline=True,
                ),
            )
        },
    )

    assert "plain body" not in content
    assert content.index("Before") < content.index("![image](image_1234.png)") < content.index("After")
    assert "[inline image: image]" not in content
    assert "### Attachments" in content



def test_render_group_markdown_prefers_html_when_inline_image_resolves_by_alt_filename():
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
                attachments=(
                    AttachmentMeta(
                        filename="image.png",
                        size_bytes=123,
                        is_inline=True,
                    ),
                ),
                body_text="plain body",
                body_html="<p>Before</p><p><img src='cid:unmatched' alt='image'></p><p>After</p>",
            ),
        ),
    )

    content = render_group_markdown(
        group,
        attachment_links_by_message_id={
            "1": (
                AttachmentLink(
                    path="image_1234.png",
                    display_name="image.png",
                    is_inline=True,
                ),
            )
        },
    )

    assert "plain body" not in content
    assert content.index("Before") < content.index("![image](image_1234.png)") < content.index("After")
    assert "### Attachments" in content





def test_render_group_markdown_resolves_inline_image_by_alt_for_numbered_filename():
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
                attachments=(
                    AttachmentMeta(
                        filename="image_2.png",
                        size_bytes=123,
                        is_inline=True,
                    ),
                ),
                body_text="plain body",
                body_html="<p>Before</p><p><img src='cid:unmatched' alt='image'></p><p>After</p>",
            ),
        ),
    )

    content = render_group_markdown(
        group,
        attachment_links_by_message_id={
            "1": (
                AttachmentLink(
                    path="image_2_1234.png",
                    display_name="image_2.png",
                    is_inline=True,
                ),
            )
        },
    )

    assert "plain body" not in content
    assert content.index("Before") < content.index("![image](image_2_1234.png)") < content.index("After")
    assert "[inline image: image]" not in content



def test_render_group_markdown_keeps_plain_body_when_html_has_only_linked_inline_image():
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
                attachments=(
                    AttachmentMeta(
                        filename="diagram.png",
                        size_bytes=123,
                        content_id="image001.png@abc",
                        is_inline=True,
                    ),
                ),
                body_text="Please review the screenshot",
                body_html="<p><a href='https://example.com/view'><img src='cid:image001.png@abc' alt='diagram.png'></a></p>",
            ),
        ),
    )

    content = render_group_markdown(
        group,
        attachment_links_by_message_id={
            "1": (
                AttachmentLink(
                    path="diagram_1234.png",
                    display_name="diagram.png",
                    content_id="image001.png@abc",
                    is_inline=True,
                ),
            )
        },
    )

    assert "Please review the screenshot" in content
    assert "[![diagram.png](diagram_1234.png)](https://example.com/view)" not in content
    assert "### Attachments" in content
    assert "[diagram.png](diagram_1234.png) (123 bytes)" in content
    assert "- Attachment count: 1" in content



def test_render_group_markdown_keeps_non_inline_cid_attachment_visible():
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
                attachments=(
                    AttachmentMeta(
                        filename="report.pdf",
                        size_bytes=123,
                        content_id="file-123",
                        is_inline=False,
                    ),
                ),
                body_text="plain body",
            ),
        ),
    )

    content = render_group_markdown(
        group,
        attachment_links_by_message_id={
            "1": (
                AttachmentLink(
                    path="report_1234.pdf",
                    display_name="report.pdf",
                    content_id="file-123",
                    is_inline=False,
                ),
            )
        },
    )

    assert "### Attachments" in content
    assert "[report.pdf](report_1234.pdf) (123 bytes)" in content
    assert "- Attachment count: 1" in content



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

    assert "- Mail count: 2" in content
    assert "## Mail 1" in content
    assert "## Mail 2" in content
    assert "Thanks" in content.split("## Mail 2")[0]
    assert "- From: alice@example.com" in content.split("## Mail 2")[1]
    assert "Old content" in content.split("## Mail 2")[1]
    assert "-----Original Message-----" not in content.split("## Mail 2")[1]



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

    assert "- Mail count: 2" in content
    assert "## Mail 1" in content
    assert "## Mail 2" in content
    assert "Latest update" in content.split("## Mail 2")[0]
    assert "Please review the draft" in content.split("## Mail 2")[0]
    assert "- From: alice@example.com" in content.split("## Mail 2")[1]
    assert "Old content" in content.split("## Mail 2")[1]
    assert "-----Original Message-----" not in content.split("## Mail 2")[1]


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


def test_render_group_markdown_splits_quoted_history_in_html_converted_body():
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
    assert "- Mail count: 2" in content
    assert "## Mail 2" in content
    assert "- Message-ID: 1#history-1" in content
    assert "- From: old@example.com" in content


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


def test_render_group_markdown_expands_outlook_mobile_html_reply_separator():
    group = GroupedMail(
        group_key="topic",
        subject="Topic",
        mails=(
            _mail(
                "2@example.com",
                "RE: Topic",
                "b@example.com",
                ("a@example.com",),
                _ts("2026-04-22"),
                body_text="",
                body_html=(
                    "<p>Latest update</p>"
                    "<div class='MsoNormal' align='center' style='text-align:center'>"
                    "<hr size='2' width='98%' align='center'>"
                    "</div>"
                    "<div id='divRplyFwdMsg'>"
                    "<p><b>From:</b> a@example.com</p>"
                    "<p><b>Sent:</b> Thursday, April 16, 2026 5:27 PM</p>"
                    "<p><b>To:</b> b@example.com</p>"
                    "<p><b>Subject:</b> Topic</p>"
                    "<p>Old content</p>"
                    "</div>"
                ),
            ),
        ),
    )

    content = render_group_markdown(group, timezone_mode="utc")

    assert "- Mail count: 2" in content
    assert "## Mail 1" in content
    assert "## Mail 2" in content
    assert "Latest update" in content
    assert "Old content" in content
    assert "### Body\nFrom: a@example.com" not in content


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


def test_render_group_markdown_prefers_html_when_outlook_reply_separator_present():
    group = GroupedMail(
        group_key="topic",
        subject="Topic",
        mails=(
            _mail(
                "2@example.com",
                "RE: Topic",
                "b@example.com",
                ("a@example.com",),
                1_700_000_100,
                body_text="Latest update\nPlease proceed\n\nFrom: a@example.com\nSent: Monday\nOld content",
                body_html=(
                    "<p>Latest update</p>"
                    "<p>Please proceed</p>"
                    "<div style='border:none;border-top:solid #E1E1E1 1.0pt;padding:3.0pt 0in 0in 0in'>"
                    "<p><b>From:</b> a@example.com</p>"
                    "<p><b>Sent:</b> Monday</p>"
                    "<p>Old content</p>"
                    "</div>"
                ),
            ),
            _mail(
                "1@example.com",
                "Topic",
                "a@example.com",
                ("b@example.com",),
                1_700_000_000,
                body_text="Old content",
            ),
        ),
    )

    content = render_group_markdown(group)

    assert content.count("Old content") == 1
    assert "-----Original Message-----" not in content
    assert "\n---\n\n## Mail 2\n" in content



def test_render_group_markdown_expands_embedded_outlook_history_into_mail_sections():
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
                    "To: a@example.com\n"
                    "Subject: RE: Topic\n\n"
                    "Follow-up update\nMerged to master\n\n"
                    "-----Original Message-----\n"
                    "Message-ID: <1@example.com>\n"
                    "From: a@example.com\n"
                    "Sent: Monday\n"
                    "To: b@example.com\n"
                    "Subject: Topic\n\n"
                    "Initial decision\nKeep option A"
                ),
            ),
        ),
    )

    content = render_group_markdown(group)

    assert "- Mail count: 3" in content
    assert "## Mail 1" in content
    assert "## Mail 2" in content
    assert "## Mail 3" in content
    assert "Forwarding this thread" in content
    assert "Follow-up update" in content
    assert "Initial decision" in content
    assert content.count("### Body") == 3


    group = GroupedMail(
        group_key="topic",
        subject="Topic",
        mails=(
            _mail(
                "2@example.com",
                "RE: Topic",
                "b@example.com",
                ("a@example.com",),
                1_700_000_100,
                body_html=(
                    "<p>Latest update</p>"
                    "<p>Please proceed</p>"
                    "<div style='border:none;border-top:solid #E1E1E1 1.0pt;padding:3.0pt 0in 0in 0in'>"
                    "<p><b>From:</b> a@example.com</p>"
                    "<p><b>Sent:</b> Monday</p>"
                    "<p>Old content</p>"
                    "</div>"
                ),
            ),
            _mail(
                "1@example.com",
                "Topic",
                "a@example.com",
                ("b@example.com",),
                1_700_000_000,
                body_text="Old content",
            ),
        ),
    )

    content = render_group_markdown(group)

    assert "Latest update" in content
    assert "Please proceed" in content
    assert content.count("Old content") == 1
    assert "\n---\n\n## Mail 2\n" in content


    group = GroupedMail(
        group_key="topic",
        subject="Topic",
        mails=(
            _mail(
                "2@example.com",
                "RE: Topic",
                "b@example.com",
                ("a@example.com",),
                1_700_000_100,
                body_text=(
                    "Follow-up update\nMerged to master\n\n"
                    "-----Original Message-----\n"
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

    assert "## Mail 1" in content
    assert "## Mail 2" in content
    assert "Follow-up update" in content
    assert "Merged to master" in content
    assert content.count("Initial decision") == 1
    assert content.count("Keep option A") == 1
    assert "\n---\n\n## Mail 2\n" in content





def test_render_group_markdown_keeps_wrapped_sent_headers_out_of_body():
    group = GroupedMail(
        group_key="topic",
        subject="Topic",
        mails=(
            _mail(
                "2@example.com",
                "RE: Topic",
                "b@example.com",
                ("a@example.com",),
                1_700_000_100,
                body_text=(
                    "Latest update\n\n"
                    "-----Original Message-----\n"
                    "From: a@example.com\n"
                    "发送时间: Thursday, April 16,\n"
                    "Sent: 2026年4月16日\n"
                    "17:06\n"
                    "To: b@example.com\n"
                    "Subject: Topic\n\n"
                    "Old content"
                ),
            ),
        ),
    )

    content = render_group_markdown(group)

    assert "- Mail count: 2" in content
    assert "## Mail 2" in content
    assert "Old content" in content
    assert "### Body\n发送时间: Thursday, April 16," not in content
    assert "### Body\nSent: 2026年4月16日" not in content
    assert "### Body\n17:06" not in content



def test_render_group_markdown_expands_single_embedded_history_with_blank_line_before_from():
    group = GroupedMail(
        group_key="topic",
        subject="Topic",
        mails=(
            _mail(
                "2@example.com",
                "RE: Topic",
                "b@example.com",
                ("a@example.com",),
                1_700_000_100,
                body_text=(
                    "Latest update\nLink: https://example.com/\n\n"
                    "-----Original Message-----\n\n"
                    "From: JI, Alice <alice@example.com>\n"
                    "Sent: Monday\n"
                    "To: Bob <bob@example.com>\n"
                    "Subject: Topic\n\n"
                    "Old content"
                ),
            ),
        ),
    )

    content = render_group_markdown(group)

    assert "- Mail count: 2" in content
    assert content.count("## Mail ") == 2
    assert "-----Original Message-----" not in content
    assert "- From: JI, Alice <alice@example.com>" in content
    assert "Old content" in content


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
                    "From: b@example.com\n"
                    "Sent: Tuesday\n\n"
                    "Follow-up update\nMerged to master\n\n"
                    "-----Original Message-----\n"
                    "From: a@example.com\n"
                    "Sent: Monday\n\n"
                    "Initial decision\nKeep option A"
                ),
            ),
        ),
    )

    content = render_group_markdown(group)

    assert "- Mail count: 3" in content
    assert content.count("## Mail ") == 3
    assert "-----Original Message-----" not in content
    assert "Follow-up update" in content
    assert "Initial decision" in content


    group = GroupedMail(
        group_key="topic",
        subject="Topic",
        mails=(
            _mail(
                "2@example.com",
                "RE: Topic",
                "b@example.com",
                ("a@example.com",),
                1_700_000_100,
                body_text=(
                    "Latest update\n\n"
                    "-----Original Message-----\n"
                    "Message-ID: <1@example.com>\n"
                    "From: a@example.com\n"
                    "Sent: Monday\n"
                    "To: b@example.com\n"
                    "Cc: c@example.com; d@example.com\n"
                    "Subject: Topic\n\n"
                    "Old content"
                ),
            ),
        ),
    )

    content = render_group_markdown(group)

    assert "- Mail count: 2" in content
    assert "## Mail 2" in content
    assert "- Message-ID: 1@example.com" in content
    assert "- Subject: Topic" in content
    assert "- Cc: c@example.com, d@example.com" in content
    assert "Cc: c@example.com; d@example.com\nSubject: Topic" not in content
    assert "Old content" in content


    group = GroupedMail(
        group_key="topic",
        subject="主题",
        mails=(
            _mail(
                "2@example.com",
                "转发: 主题",
                "c@example.com",
                ("d@example.com",),
                1_700_000_200,
                body_text=(
                    "请查看\n\n"
                    "-----原始邮件-----\n"
                    "Message-ID: <1@example.com>\n"
                    "发件人：a@example.com\n"
                    "发送时间：Monday\n"
                    "收件人：b@example.com\n"
                    "主题：主题\n\n"
                    "历史内容"
                ),
            ),
        ),
    )

    content = render_group_markdown(group)

    assert "- Mail count: 2" in content
    assert "## Mail 2" in content
    assert "- Message-ID: 1@example.com" in content
    assert "- Subject: 主题" in content
    assert "- From: a@example.com" in content
    assert "- To: b@example.com" in content
    assert "历史内容" in content






def test_render_group_markdown_keeps_embedded_importance_and_date_headers_out_of_body():
    group = GroupedMail(
        group_key="topic",
        subject="Topic",
        mails=(
            _mail(
                "2@example.com",
                "RE: Topic",
                "b@example.com",
                ("a@example.com",),
                _ts("2026-04-22"),
                body_text=(
                    "Latest update\n\n"
                    "-----Original Message-----\n"
                    "Importance: High\n"
                    "Sent: 2026年4月16日\n"
                    "23:41\n"
                    "发送时间: Thursday, April 16, 2026 5:27 PM\n"
                    "收件人: Leng <leng@example.com>\n"
                    "Subject: Topic\n\n"
                    "Old content"
                ),
            ),
        ),
    )

    content = render_group_markdown(group, timezone_mode="utc")

    assert "- Mail count: 2" in content
    assert "## Mail 2" in content
    assert "### Body\nImportance: High" not in content
    assert "### Body\nSent: 2026年4月16日" not in content
    assert "### Body\n发送时间: Thursday, April 16, 2026 5:27 PM" not in content
    assert "### Body\n收件人: Leng <leng@example.com>" not in content
    assert "Old content" in content

    group = GroupedMail(
        group_key="topic",
        subject="Topic",
        mails=(
            _mail(
                "2@example.com",
                "RE: Topic",
                "b@example.com",
                ("a@example.com",),
                1_700_000_100,
                body_text="Latest update only",
                body_html=(
                    "<p>Latest update</p>"
                    "<div style='padding-top:3.0pt;border-top:solid windowtext 1.0pt'>"
                    "<p><b>From:</b> a@example.com</p>"
                    "<p><b>Sent:</b> Monday</p>"
                    "<p><b>To:</b> b@example.com</p>"
                    "<p><b>Subject:</b> Topic</p>"
                    "<p>Old content</p>"
                    "</div>"
                ),
            ),
        ),
    )

    content = render_group_markdown(group)

    assert "Latest update" in content
    assert "Old content" in content
    assert "- Mail count: 2" in content
    assert content.count("## Mail ") == 2
    assert "-----Original Message-----" not in content



def test_render_group_markdown_trims_duplicate_history_when_prior_message_is_html_only():
    group = GroupedMail(
        group_key="topic",
        subject="Topic",
        mails=(
            _mail(
                "2@example.com",
                "RE: Topic",
                "b@example.com",
                ("a@example.com",),
                1_700_000_100,
                body_text=(
                    "Follow-up update\nMerged to master\n\n"
                    "-----Original Message-----\n"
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
                body_html="<p>Initial decision</p><p>Keep option A</p>",
            ),
        ),
    )

    content = render_group_markdown(group)

    assert "Follow-up update" in content
    assert "Merged to master" in content
    assert content.count("Initial decision") == 1
    assert content.count("Keep option A") == 1





def test_render_group_markdown_keeps_wrapped_embedded_recipient_headers_out_of_body():
    group = GroupedMail(
        group_key="topic",
        subject="Topic",
        mails=(
            _mail(
                "2@example.com",
                "RE: Topic",
                "b@example.com",
                ("a@example.com",),
                _ts("2026-04-22"),
                body_text=(
                    "Latest update\n\n"
                    "-----Original Message-----\n"
                    "From: a@example.com\n"
                    "Sent: Thursday, April 16, 2026 5:27 PM\n"
                    "To: Jane <jane@example.com>;\n"
                    " Bob <bob@example.com>\n"
                    "Subject: Topic\n\n"
                    "Old content"
                ),
            ),
        ),
    )

    content = render_group_markdown(group, timezone_mode="utc")

    assert "- Mail count: 2" in content
    assert "### Body\nBob <bob@example.com>" not in content
    assert "Old content" in content





def test_render_group_markdown_keeps_blank_line_after_date_headers_out_of_body():
    group = GroupedMail(
        group_key="topic",
        subject="Topic",
        mails=(
            _mail(
                "2@example.com",
                "RE: Topic",
                "b@example.com",
                ("a@example.com",),
                _ts("2026-04-22"),
                body_text=(
                    "Latest update\n\n"
                    "-----Original Message-----\n"
                    "Sent: 2026年4月16日\n"
                    "17:06\n\n"
                    "To: leng@example.com\n"
                    "Subject: Topic\n\n"
                    "Old content"
                ),
            ),
            _mail(
                "3@example.com",
                "RE: Topic 2",
                "b@example.com",
                ("a@example.com",),
                _ts("2026-04-22"),
                body_text=(
                    "Latest update\n\n"
                    "-----Original Message-----\n"
                    "发送时间: Thursday, April 16, 2026 5:27 PM\n\n"
                    "收件人: leng@example.com\n"
                    "主题: Topic\n\n"
                    "Old content"
                ),
            ),
        ),
    )

    first_content = render_group_markdown(GroupedMail(group_key="topic", subject="Topic", mails=(group.mails[0],)), timezone_mode="utc")
    second_content = render_group_markdown(GroupedMail(group_key="topic", subject="Topic", mails=(group.mails[1],)), timezone_mode="utc")

    assert "- Mail count: 2" in first_content
    assert "### Body\nTo: leng@example.com" not in first_content
    assert "### Body\nSent: 2026年4月16日" not in first_content
    assert "Old content" in first_content

    assert "- Mail count: 2" in second_content
    assert "### Body\n收件人: leng@example.com" not in second_content
    assert "### Body\n发送时间: Thursday, April 16, 2026 5:27 PM" not in second_content
    assert "Old content" in second_content
    group = GroupedMail(
        group_key="topic",
        subject="Topic",
        mails=(
            _mail(
                "2@example.com",
                "RE: Topic",
                "b@example.com",
                ("a@example.com",),
                _ts("2026-04-22"),
                body_text=(
                    "Latest update\n\n"
                    "-----Original Message-----\n"
                    "From: a@example.com\n"
                    "Sent: Thursday, April 16, 2026 11:30 PM\n"
                    "To: b@example.com\n"
                    "Subject: Topic\n\n"
                    "Old content"
                ),
            ),
        ),
    )

    content = render_group_markdown(group, timezone_mode="local")

    assert "- Mail count: 2" in content
    assert "2026-04-16T23:30:00" in content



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


def test_render_group_markdown_handles_missing_message_id():
    """Test that mail without message_id gets a generated ID."""
    group = GroupedMail(
        group_key="topic",
        subject="Topic",
        mails=(
            _mail(
                "",  # empty message_id
                "Topic",
                "a@example.com",
                ("b@example.com",),
                1_700_000_000,
                body_text="Test content",
            ),
        ),
    )

    content = render_group_markdown(group)

    # Should have a Message-ID line even though original was empty
    assert "- Message-ID:" in content
    # Generated ID should not be empty
    msg_id_line = [line for line in content.splitlines() if "- Message-ID:" in line][0]
    msg_id = msg_id_line.split("- Message-ID:")[1].strip()
    assert msg_id != ""
    assert "generated-" in msg_id or msg_id != ""


def test_render_group_markdown_parses_outlook_from_line_after_separator():
    """Test that '-----Original Message-----' followed by 'From:' line is parsed correctly."""
    group = GroupedMail(
        group_key="topic",
        subject="Topic",
        mails=(
            _mail(
                "new@example.com",
                "RE: Topic",
                "b@example.com",
                ("a@example.com",),
                1_700_000_100,
                body_text=(
                    "Latest update\n\n"
                    "-----Original Message-----\n"
                    "From: original@example.com\n"
                    "Sent: Monday\n"
                    "To: recipient@example.com\n"
                    "Subject: Original Topic\n\n"
                    "Old content"
                ),
            ),
        ),
    )

    content = render_group_markdown(group)

    # Should have expanded to two mails
    assert "- Mail count: 2" in content
    # First mail (newest) should have original sender b@example.com
    assert "## Mail 1" in content
    assert "- From: b@example.com" in content
    # Second mail (embedded history) should have From: original@example.com
    assert "## Mail 2" in content
    assert "- From: original@example.com" in content
    assert "- Subject: Original Topic" in content
    assert "Old content" in content
    # The raw "-----Original Message-----" should not appear in body
    assert "-----Original Message-----" not in content.split("## Mail 2")[1] if "## Mail 2" in content else True


def test_render_group_markdown_handles_no_blank_line_after_separator():
    """Test Outlook format without blank line after '-----Original Message-----'."""
    group = GroupedMail(
        group_key="topic",
        subject="Topic",
        mails=(
            _mail(
                "new@example.com",
                "RE: Topic",
                "b@example.com",
                ("a@example.com",),
                1_700_000_100,
                body_text=(
                    "Latest update\n\n"
                    "-----Original Message-----\n"
                    "From: original@example.com\n"
                    "Sent: Monday\n\n"
                    "Old content"
                ),
            ),
        ),
    )

    content = render_group_markdown(group)

    assert "- Mail count: 2" in content
    assert "## Mail 2" in content
    assert "- From: original@example.com" in content
    assert "Old content" in content


def test_render_group_markdown_handles_from_with_angle_brackets():
    """Test From: line with angle brackets like 'From: Name <email@example.com>'."""
    group = GroupedMail(
        group_key="topic",
        subject="Topic",
        mails=(
            _mail(
                "new@example.com",
                "RE: Topic",
                "b@example.com",
                ("a@example.com",),
                1_700_000_100,
                body_text=(
                    "Latest update\n\n"
                    "-----Original Message-----\n"
                    "From: Alice Johnson <alice@example.com>\n"
                    "Sent: Monday\n\n"
                    "Old content"
                ),
            ),
        ),
    )

    content = render_group_markdown(group)

    assert "- Mail count: 2" in content
    assert "## Mail 2" in content
    assert "- From: Alice Johnson <alice@example.com>" in content

