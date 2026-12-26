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
