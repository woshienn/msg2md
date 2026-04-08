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
