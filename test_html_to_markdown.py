from html_to_markdown import html_to_markdown


def test_html_to_markdown_strips_basic_tags():
    html = "<p>Hello <b>World</b></p>"
    md = html_to_markdown(html)

    assert "Hello World" in md
    assert "<" not in md


def test_html_to_markdown_handles_links_and_breaks():
    html = '<p>Line1<br>Line2 <a href="https://example.com">Example</a></p>'
    md = html_to_markdown(html)

    assert "Line1" in md
    assert "Line2" in md
    assert "[Example](https://example.com)" in md


def test_html_to_markdown_unescapes_entities():
    html = "<p>A &amp; B &lt; C</p>"
    md = html_to_markdown(html)

    assert "A & B < C" in md


def test_html_to_markdown_renders_table():
    html = """
    <table>
      <tr><th>Name</th><th>Value</th></tr>
      <tr><td>Alpha</td><td>1</td></tr>
      <tr><td>Beta</td><td>2</td></tr>
    </table>
    """

    md = html_to_markdown(html)

    assert "| Name | Value |" in md
    assert "| --- | --- |" in md
    assert "| Alpha | 1 |" in md
    assert "| Beta | 2 |" in md


def test_html_to_markdown_renders_table_with_uneven_columns():
    html = """
    <table>
      <tr><th>Name</th><th>Value</th><th>Note</th></tr>
      <tr><td>OnlyName</td></tr>
    </table>
    """

    md = html_to_markdown(html)

    assert "| Name | Value | Note |" in md
    assert "| --- | --- | --- |" in md
    assert "| OnlyName |  |  |" in md




def test_html_to_markdown_handles_unclosed_anchor():
    html = '<p><a href="https://example.com">Example'

    md = html_to_markdown(html)

    assert "[Example](https://example.com)" in md


def test_html_to_markdown_marks_outlook_reply_separator():
    html = (
        "<p>Latest update</p>"
        "<div style='border:none;border-top:solid #E1E1E1 1.0pt;padding:3.0pt 0in 0in 0in'>"
        "<p><b>From:</b> alice@example.com</p>"
        "<p><b>Sent:</b> Monday</p>"
        "<p>Old content</p>"
        "</div>"
    )

    md = html_to_markdown(html)

    assert "Latest update" in md
    assert "-----Original Message-----" in md
    assert "From: alice@example.com" in md


def test_html_to_markdown_marks_outlook_mobile_reply_separator():
    html = (
        "<p>Latest update</p>"
        "<div class='MsoNormal' align='center' style='text-align:center'>"
        "<hr size='2' width='98%' align='center'>"
        "</div>"
        "<div id='divRplyFwdMsg'>"
        "<p><b>From:</b> alice@example.com</p>"
        "<p><b>Sent:</b> Thursday, April 16, 2026 5:27 PM</p>"
        "<p><b>To:</b> bob@example.com</p>"
        "<p><b>Subject:</b> Topic</p>"
        "<p>Old content</p>"
        "</div>"
    )

    md = html_to_markdown(html)

    assert "Latest update" in md
    assert "-----Original Message-----" in md
    assert "From: alice@example.com" in md
    assert "Subject: Topic" in md
    assert "Old content" in md



