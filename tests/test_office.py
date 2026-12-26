from zipfile import ZipFile

import pytest

from autotype.background import Options, Package
from autotype.hybrid_timing import Personality


def roundtrip(source):
    job = Package(source)
    job.play(Options(typo_rate=.1, personality=Personality()), wait=None)
    dest = source.with_name("out" + source.suffix)
    job.save(dest)
    Package(source).verify(dest)
    return [text for _, text, _ in job.runs]


def test_powerpoint_slide_order_and_notes(tmp_path):
    src = tmp_path / "deck.pptx"
    def slide(text):
        return f"""<slide xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <a:p><a:r><a:t>{text}</a:t></a:r><a:r><a:t>!</a:t></a:r></a:p></slide>"""
    with ZipFile(src, "w") as z:
        z.writestr("ppt/presentation.xml", """<deck xmlns:r="urn:rels"><sldIdLst>
            <sldId r:id="b"/><sldId r:id="a"/></sldIdLst></deck>""")
        z.writestr("ppt/_rels/presentation.xml.rels", """<Relationships>
            <Relationship Id="a" Type="slide" Target="slides/one.xml"/>
            <Relationship Id="b" Type="slide" Target="/ppt/slides/two.xml"/>
            </Relationships>""")
        z.writestr("ppt/slides/one.xml", slide("one"))
        z.writestr("ppt/slides/two.xml", slide("two"))
        z.writestr("ppt/slides/_rels/two.xml.rels", """<Relationships>
            <Relationship Id="n" Type="notesSlide" Target="../notes/message.xml"/>
            </Relationships>""")
        z.writestr("ppt/notes/message.xml", slide("notes"))
        z.writestr("ppt/media/image.png", b"unchanged")
    assert roundtrip(src) == ["two!", "notes!", "one!"]


def test_excel_repeated_strings_formulas_and_inline_text(tmp_path):
    src = tmp_path / "sheet.xlsx"
    with ZipFile(src, "w") as z:
        z.writestr("xl/workbook.xml", """<workbook xmlns:r="urn:rels">
            <sheets><sheet r:id="a"/></sheets></workbook>""")
        z.writestr("xl/_rels/workbook.xml.rels", """<Relationships>
            <Relationship Id="a" Type="worksheet" Target="sheet.xml"/>
            <Relationship Id="b" Type="sharedStrings" Target="strings.xml"/>
            </Relationships>""")
        z.writestr("xl/strings.xml", "<sst><si><r><t>shared</t></r><r><t>!</t></r></si></sst>")
        z.writestr("xl/sheet.xml", """<worksheet><sheetData><row>
            <c t="s"><v>0</v></c><c><v>123.40</v></c><c t="s"><v>0</v></c>
            <c><f>B1*2</f><v>246.8</v></c><c t="inlineStr"><is><t>end</t></is></c>
            </row></sheetData></worksheet>""")
    assert roundtrip(src) == ["shared!", "123.40", "shared!", "B1*2", "end"]
    assert Package(src).locations[-1].endswith("!E1")


def test_group_reading_order():
    from lxml import etree
    from autotype.office_powerpoint import shapes
    slide = etree.fromstring(b"""<sld><cSld><spTree>
    <grpSp><grpSp><sp id="body"/></grpSp></grpSp>
    <sp id="title"><nvSpPr><nvPr><ph type="title"/></nvPr></nvSpPr></sp>
    </spTree></cSld></sld>""")
    assert [s.get("id") for s, _ in shapes(slide)] == ["title", "body"]


def test_compare_detects_single_channel_change():
    image = pytest.importorskip("PIL.Image")
    from autotype.compare import pixel_count
    a = image.new("RGB", (10, 10))
    b = a.copy()
    assert pixel_count(a, b) == 0
    b.putpixel((0, 1), (0, 0, 1))
    assert pixel_count(a, b) == 1
    assert pixel_count(a, b.resize((5, 5))) is None


def test_office_navigation():
    from autotype.background import navigation_delay as delay
    assert delay("Slide 1", "Slide 1", "slide", 1) == 0
    assert delay("Slide 1 notes", "Slide 2", "title", 1) >= 1
    assert delay("A!C1", "A!D1", "cell", 1) < delay("A!C1", "B!D1", "cell", 1)
    assert delay("A!C1", "A!D1", "formula", 1) > delay("A!C1", "A!D1", "cell", 1)


def test_diagram_chart_and_embedded_package(tmp_path):
    from zipfile import ZIP_DEFLATED
    path = tmp_path / "diagram.pptx"
    with ZipFile(path, "w", ZIP_DEFLATED) as z:
        z.writestr("ppt/presentation.xml", '<deck xmlns:r="urn:r"><sldIdLst><sldId r:id="s"/></sldIdLst></deck>')
        z.writestr("ppt/_rels/presentation.xml.rels",
                   '<rels><Relationship Id="s" Type="slide" Target="s.xml"/></rels>')
        z.writestr("ppt/s.xml", "<slide/>")
        z.writestr("ppt/_rels/s.xml.rels", """<rels>
          <Relationship Id="a" Type="diagramData" Target="diagram.xml"/>
          <Relationship Id="b" Type="chart" Target="chart.xml"/>
          <Relationship Id="c" Type="oleObject" Target="object.bin"/>
          <Relationship Id="d" Type="chart" TargetMode="External" Target="https://example.org"/>
          </rels>""")
        z.writestr("ppt/diagram.xml", "<data><p><r><t>Plan</t></r><r><t> ahead</t></r></p></data>")
        z.writestr("ppt/chart.xml", "<chart><tx><v>Visits</v></tx><cache><v>99</v></cache></chart>")
        z.writestr("ppt/object.bin", bytes(range(256)))
    assert Package(path).embedded == {"ppt/object.bin"}
    assert roundtrip(path) == ["Plan ahead", "Visits"]


@pytest.mark.parametrize("suffix,ext", [(".ppt", ".pptx"), (".xls", ".xlsx")])
def test_legacy_output_extension(suffix, ext):
    from autotype.office import adapter_for
    assert adapter_for("file" + suffix.upper()).extension == ext
