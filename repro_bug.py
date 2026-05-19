from datetime import datetime, timezone
from markdown_renderer import GroupedMail, render_group_markdown
from subject_grouper import MailLike


def test_bug_report_pattern_with_leading_number():
    # User reported seeing content like "8727 -----Original Message----- From:"
    # This suggests that sometimes there's a leading number (maybe from a list or some artifact)
    # or that the separator isn't on its own line, or it's not being matched because of the number.

    group = GroupedMail(
        group_key="topic",
        subject="Topic",
        mails=(
            MailLike(
                message_id="msg1",
                subject="RE: Topic",
                sender="b@example.com",
                recipients=("a@example.com",),
                sent_ts=1700000100,
                cc_recipients=(),
                attachments=(),
                body_text=(
                    "New content here\n\n"
                    "8727 -----Original Message-----\n"
                    "From: a@example.com\n"
                    "Sent: Monday\n"
                    "Subject: Topic\n\n"
                    "Original content"
                ),
                body_html="",
            ),
        ),
    )

    content = render_group_markdown(group)

    # If the bug exists, Mail count will be 1 because it failed to split.
    # If fixed, it should be 2.
    assert "- Mail count: 2" in content
    assert "## Mail 2" in content
    assert "Original content" in content
    assert "8727" not in content.split("## Mail 2")[1]
    assert "-----Original Message-----" not in content

def test_bug_report_pattern_with_trailing_content():
    # Another possibility: content on the same line after the dashes
    group = GroupedMail(
        group_key="topic",
        subject="Topic",
        mails=(
            MailLike(
                message_id="msg1",
                subject="RE: Topic",
                sender="b@example.com",
                recipients=("a@example.com",),
                sent_ts=1700000100,
                cc_recipients=(),
                attachments=(),
                body_text=(
                    "New content here\n\n"
                    "-----Original Message----- From: a@example.com\n"
                    "Sent: Monday\n"
                    "Subject: Topic\n\n"
                    "Original content"
                ),
                body_html="",
            ),
        ),
    )

    content = render_group_markdown(group)

    assert "- Mail count: 2" in content
    assert "## Mail 2" in content
    assert "Original content" in content
    assert "From: a@example.com" in content.split("## Mail 2")[1]

def test_bug_report_loose_history_with_leading_number():
    # What if it's not a separator line, but a loose history line like "From:" that has a leading number?
    group = GroupedMail(
        group_key="topic",
        subject="Topic",
        mails=(
            MailLike(
                message_id="msg1",
                subject="RE: Topic",
                sender="b@example.com",
                recipients=("a@example.com",),
                sent_ts=1700000100,
                cc_recipients=(),
                attachments=(),
                body_text=(
                    "New content here\n\n"
                    "8727 From: a@example.com\n"
                    "Sent: Monday\n\n"
                    "Original content"
                ),
                body_html="",
            ),
        ),
    )

    content = render_group_markdown(group)

    # In this case it should probably still split if it looks like a header block.
    assert "- Mail count: 2" in content
    assert "## Mail 2" in content


