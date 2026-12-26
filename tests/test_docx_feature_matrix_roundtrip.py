"""Content and host-layout regressions from the 19-page feature matrix."""
from pathlib import Path
from zipfile import ZipFile

from docx import Document as WordFile

from jakal_hwpx import Document, HwpxDocument
from jakal_hwpx._hancom_models import AutoNumber, Field, Note, Paragraph, Shape
from jakal_hwpx.namespaces import NS


SOURCE = Path(__file__).resolve().parents[1] / "examples/samples/hwpx/generated_feature_matrix.hwpx"


def controls(model):
    return [(type(block).__name__, block.source_paragraph_index,
             getattr(block, "kind", None), getattr(block, "text", None),
             getattr(block, "display_text", None), getattr(block, "number_type", None),
             getattr(block, "number", None), getattr(block, "script", None),
             getattr(block, "layout", None), getattr(block, "width", None), getattr(block, "height", None),
             getattr(block, "cell_texts", None), getattr(block, "data", None))
            for block in model.sections[0].blocks if not isinstance(block, Paragraph)]


def test_feature_matrix_keeps_controls_hosts_and_native_styles_across_three_cycles(tmp_path):
    original = Document.open(SOURCE)
    expected = controls(original)
    current = original
    for index in range(3):
        middle = current.save(tmp_path / f"middle-{index}.docx")
        word = WordFile(middle)
        assert len(word.element.xpath(".//w:drawing")) == 4
        assert not any(p.text == "5" for p in word.paragraphs)
        returned = Document.open(middle).save(tmp_path / f"returned-{index}.hwpx")
        current = Document.open(returned)
        assert controls(current) == expected
        assert [(story.kind, story.source_paragraph_index) for story in current.sections[0].header_footer_blocks] == [
            (story.kind, story.source_paragraph_index) for story in original.sections[0].header_footer_blocks]
        native = HwpxDocument.open(returned)
        paragraphs = native.sections[0].root_element.xpath("./hp:p", namespaces=NS)
        assert len(paragraphs) == 19
        assert not paragraphs[0].xpath(".//hp:colPr", namespaces=NS)
        for i, paragraph in enumerate(paragraphs):
            definition = native.header.root_element.xpath(".//hh:paraPr[@id=$id]", namespaces=NS, id=paragraph.get("paraPrIDRef"))[0]
            assert definition.find("hh:breakSetting", NS).get("pageBreakBefore") == ("0" if i == 0 else "1")
        styles = native.header.root_element.xpath(".//hh:charPr", namespaces=NS)
        assert [node.get("id") for node in styles] == [str(i) for i in range(len(styles))]
        assert styles[1].get("height") == "1200"
        assert not native.header.root_element.xpath(".//hh:font", namespaces=NS)
        assert native.sections[0].root_element.xpath(".//hp:fieldBegin/@type", namespaces=NS) == [
            "HYPERLINK", "MAILMERGE", "FORMULA", "CROSSREF"]
        assert not native.sections[0].root_element.xpath(".//hp:autoNum/hp:autoNumFormat", namespaces=NS)


def test_native_shape_and_field_edits_use_current_word_content(tmp_path):
    middle = Document.open(SOURCE).save(tmp_path / "middle.docx")
    word = WordFile(middle)
    for text in word.element.xpath(".//w:t"):
        if text.text == "Generated rect":
            text.text = "CURRENT_SHAPE_EDIT_83719"
        if text.text == "Generated Anchor Ref":
            text.text = "CURRENT_FIELD_EDIT_92461"
    word.save(middle)
    returned = Document.open(middle).save(tmp_path / "returned.hwpx")
    model = Document.open(returned)
    assert next(b for b in model.sections[0].blocks if isinstance(b, Shape) and b.kind == "rect").text == "CURRENT_SHAPE_EDIT_83719"
    field = next(b for b in model.sections[0].blocks if isinstance(b, Field) and b.semantic_field_type == "CROSSREF")
    assert field.display_text == "CURRENT_FIELD_EDIT_92461"
    assert field.native_field_type == "CROSSREF"
    with ZipFile(middle) as package:
        properties = package.read("customXml/jakal-hwpx-properties.xml")
        assert b"CURRENT_SHAPE_EDIT_83719" not in properties
        assert b"CURRENT_FIELD_EDIT_92461" not in properties


def test_word_geometry_changes_discard_old_native_shape_properties(tmp_path):
    middle = Document.open(SOURCE).save(tmp_path / "middle.docx")
    word = WordFile(middle)
    drawing = word.element.xpath(".//w:drawing[.//w:txbxContent]")[0]
    extent = drawing.xpath(".//wp:extent")[0]
    extent.set("cx", str(18000 * 127))
    word.save(middle)
    model = Document.open(middle)
    shape = next(b for b in model.sections[0].blocks if isinstance(b, Shape))
    assert shape.width == 18000
    assert next(b for b in model.sections[0].blocks if isinstance(b, AutoNumber) and b.kind == "newNum").number == "5"
    assert all(b.reference_run_properties is None for b in model.sections[0].blocks if isinstance(b, Note))
