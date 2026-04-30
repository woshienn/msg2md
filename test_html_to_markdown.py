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




def test_html_to_markdown_renders_inline_cid_image_in_place():
    html = "<p>Before</p><p><img src='cid:image001.png@abc' alt='diagram.png'></p><p>After</p>"

    md = html_to_markdown(
        html,
        image_links_by_source={"image001.png@abc": "files/diagram.png"},
    )

    assert md.index("Before") < md.index("![diagram.png](files/diagram.png)") < md.index("After")



def test_html_to_markdown_keeps_remote_image_links():
    html = "<p>Before</p><img src='https://example.com/a b(test).png' alt='remote'><p>After</p>"

    md = html_to_markdown(html)

    assert "![remote](https://example.com/a%20b%28test%29.png)" in md
    assert md.index("Before") < md.index("![remote](https://example.com/a%20b%28test%29.png)") < md.index("After")



def test_html_to_markdown_keeps_remote_image_links_with_query_and_fragment():
    html = "<img src='https://example.com/image.png?token=a&size=1#preview' alt='remote'>"

    md = html_to_markdown(html)

    assert "![remote](https://example.com/image.png?token=a&size=1#preview)" in md



def test_html_to_markdown_resolves_uppercase_cid_image_sources():
    html = "<p>Before</p><img src='CID:image001.png@abc' alt='diagram'><p>After</p>"

    md = html_to_markdown(html, image_links_by_source={"image001.png@abc": "files/diagram.png"})

    assert md.index("Before") < md.index("![diagram](files/diagram.png)") < md.index("After")



def test_html_to_markdown_resolves_content_location_image_sources():
    html = "<p>Before</p><img src='image001.png' alt='diagram'><p>After</p>"

    md = html_to_markdown(html, image_links_by_source={"image001.png": "files/diagram.png"})

    assert md.index("Before") < md.index("![diagram](files/diagram.png)") < md.index("After")



def test_html_to_markdown_keeps_anchor_destination_for_linked_images():
    html = "<a href='https://example.com/view'><img src='https://example.com/image.png' alt='preview'></a>"

    md = html_to_markdown(html)

    assert "[![preview](https://example.com/image.png)](https://example.com/view)" in md



def test_html_to_markdown_escapes_outer_anchor_href_for_linked_images():
    html = "<a href='https://example.com/a b(test)'><img src='https://example.com/image.png' alt='preview'></a>"

    md = html_to_markdown(html)

    assert "[![preview](https://example.com/image.png)](https://example.com/a%20b%28test%29)" in md





def test_html_to_markdown_resolves_alt_for_numbered_inline_filenames():
    html = "<p>Before</p><img src='cid:missing' alt='image'><p>After</p>"

    md = html_to_markdown(html, image_links_by_source={"missing": "files/image_2_356a192b.png"})

    assert md.index("Before") < md.index("![image](files/image_2_356a192b.png)") < md.index("After")
    assert "[inline image: image]" not in md



