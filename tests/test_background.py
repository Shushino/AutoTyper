from zipfile import ZipFile
import pytest
from docx import Document
from docx.oxml import OxmlElement

from autotype.background import Options, Package
from autotype.hybrid_timing import Personality


def fixture(path):
    doc = Document()
    doc.add_paragraph("typing testing corrections " * 40)
    doc.add_paragraph("number", "List Number")
    table = doc.add_table(2, 2)
    table.cell(0, 0).merge(table.cell(0, 1)).text = "Merged"
    table.cell(1, 0).add_table(1, 1).cell(0, 0).text = "Nested"
    doc.add_section().footer.paragraphs[0].text = "footer"
    math = OxmlElement("m:oMath")
    run = OxmlElement("m:r")
    text = OxmlElement("m:t")
    text.text = "x+y"
    run.append(text)
    math.append(run)
    doc.add_paragraph()._p.append(math)
    doc.save(path)
    return path


def test_extraction_limits_and_signature_case(tmp_path, monkeypatch):
    from autotype import storage
    source = fixture(tmp_path / "example.docx")
    job = Package(source)
    with monkeypatch.context() as patch:
        patch.setattr(storage, "MAX_TOTAL", 128)
        with pytest.raises(ValueError, match="budget"):
            Package(source)
        with pytest.raises(ValueError, match="budget"):
            job.verify(source)
    with ZipFile(source, "a") as archive:
        archive.writestr("_XMLSignatures/sig1.xml", "<signature/>")
    with pytest.raises(ValueError, match="Signed"):
        Package(source)


def test_package_roundtrip(tmp_path):
    source = fixture(tmp_path / "source.docx")
    original = source.read_bytes()
    job = Package(source)
    states = []
    opts = Options(typo_rate=.1, personality=Personality())
    result = job.play(opts, wait=None, update=lambda r, t, n: states.append(t))
    assert result.local and result.delayed and "x+y" in states and "Nested" in states
    dest = tmp_path / "output.docx"
    job.save(dest)
    doc = Document(dest)
    assert len(doc.sections) == 2
    assert doc.tables[0].cell(1, 0).tables[0].cell(0, 0).text == "Nested"
    assert source.read_bytes() == original
    with pytest.raises(ValueError):
        job.save(source)
    with pytest.raises(ValueError):
        job.save(dest)


def test_altered_package_refused(tmp_path):
    job = Package(fixture(tmp_path / "source.docx"))
    job.play(Options(), wait=None)
    job.runs[0][0].text = "wrong"
    dest = tmp_path / "out.docx"
    with pytest.raises(ValueError, match="Verification"):
        job.save(dest)
    assert not dest.exists()


def test_strict_and_alternate_text_order(tmp_path):
    source = tmp_path / "strict.docx"
    with ZipFile(source, "w") as archive:
        archive.writestr("word/document.xml", """
        <w:document xmlns:w="http://purl.oclc.org/ooxml/wordprocessingml/main"
          xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
          xmlns:m="http://purl.oclc.org/ooxml/officeDocument/math">
        <w:body><w:p><w:r><w:t>before</w:t>
        <mc:AlternateContent>
            <mc:Choice><w:p><w:r><w:t>box</w:t></w:r></w:p></mc:Choice>
            <mc:Fallback><w:p><w:r><w:t>old box</w:t></w:r></w:p></mc:Fallback>
        </mc:AlternateContent><w:t>after</w:t>
        <mc:AlternateContent><mc:Choice/><mc:Fallback><w:t>fallback</w:t></mc:Fallback>
        </mc:AlternateContent></w:r><m:r><m:t>x</m:t></m:r></w:p></w:body></w:document>""")
    job = Package(source)
    assert [text for _, text, _ in job.runs] == ["before", "box", "after", "fallback", "x"]
    job.play(Options(), wait=None)
    job.save(tmp_path / "copy.docx")


def test_legacy_snapshot_and_source_guard(tmp_path, monkeypatch):
    source = tmp_path / "original.doc"
    source.write_bytes(b"legacy")
    converted = fixture(tmp_path / "converted.docx").read_bytes()
    monkeypatch.setattr("autotype.background._convert_doc", lambda path: converted)
    job = Package(source)
    job.play(Options(), wait=None)
    job.save(tmp_path / "copy.docx")
    assert source.read_bytes() == b"legacy"
    source.write_bytes(b"changed")
    with pytest.raises(ValueError, match="Source changed"):
        job.save(tmp_path / "second.docx")


def test_formatting_does_not_change_timing_or_cross_breaks(tmp_path):
    results = []
    for index, chunks in enumerate([["Version 3.14"], ["Ver", "sion 3.", "14"]]):
        doc = Document()
        p = doc.add_heading("", 1)
        for part in chunks:
            p.add_run(part).bold = part == "14"
        p.add_run().add_break()
        p.add_run("Next")
        path = tmp_path / f"{index}.docx"
        doc.save(path)
        job = Package(path)
        assert [r[1] for r in job.runs] == ["Version 3.14", "Next"]
        assert set(job.contexts.values()) == {"heading"}
        results.append(job.play(Options(personality=Personality()), wait=None))
        job.save(tmp_path / f"{index}-out.docx")
    assert results[0] == results[1]
