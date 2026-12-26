"""Word-normalization regressions, plus an opt-in native Word integration test."""
from io import BytesIO
import os
from pathlib import Path
from zipfile import ZipFile

from docx import Document as WordFile
from docx.oxml import OxmlElement
from lxml import etree
import pytest

from jakal_hwpx import Document, HwpxDocument
from jakal_hwpx._hancom_models import Equation, Field, Paragraph, Shape, Table
from jakal_hwpx.addons.docx.identity import NS as ID_NS, W, story_roots
from jakal_hwpx.namespaces import NS


SOURCE = Path(__file__).resolve().parents[1] / "examples/samples/hwpx/generated_feature_matrix.hwpx"


def word_normalize(source, target):
    """Reproduce observed Word rewrites, without copying old visible content."""
    word = WordFile(source)
    for part, root in story_roots(word):
        for node in root.iter():
            for name in list(node.attrib):
                if etree.QName(name).namespace == ID_NS:
                    node.attrib.pop(name)
        for field in list(root.iter(W + "fldSimple")):
            def run(child):
                result = OxmlElement("w:r")
                result.append(child)
                field.addprevious(result)
            begin = OxmlElement("w:fldChar")
            begin.set(W + "fldCharType", "begin")
            if field.get(W + "fldLock"):
                begin.set(W + "fldLock", field.get(W + "fldLock"))
            run(begin)
            code = OxmlElement("w:instrText")
            code.text = " " + field.get(W + "instr", "") + " "
            run(code)
            separate = OxmlElement("w:fldChar")
            separate.set(W + "fldCharType", "separate")
            run(separate)
            for item in list(field):
                field.addprevious(item)
            end = OxmlElement("w:fldChar")
            end.set(W + "fldCharType", "end")
            run(end)
            field.getparent().remove(field)
        for run in list(root.iter(W + "r")):
            if run.find(W + "t") is not None:
                run.insert(0, OxmlElement("w:lastRenderedPageBreak"))
        for node in root.iter(W + "pStyle"):
            if node.get(W + "val") == "Normal":
                node.set(W + "val", "a1")
        for node in list(root.iter(W + "wordWrap")):
            if node.get(W + "val", "1") in {"1", "true", "on"}:
                node.getparent().remove(node)
        if getattr(part, "element", None) is None:
            part._blob = etree.tostring(root)
    word.styles["Normal"].element.set(W + "styleId", "a1")
    for node in word.styles.element.iter():
        if node.tag in {W + "basedOn", W + "next"} and node.get(W + "val") == "Normal":
            node.set(W + "val", "a1")
    for properties in word.styles.element.iter(W + "rPr"):
        for node in list(properties):
            if node.tag in {W + "b", W + "i", W + "strike"} and node.get(W + "val") == "0":
                properties.remove(node)
            elif node.tag == W + "u" and node.get(W + "val") == "none":
                node.attrib.pop(W + "val")
    buffer = BytesIO()
    word.save(buffer)
    # Word renames custom XML parts independently of their root namespace.
    names = {"customXml/jakal-hwpx-properties.xml": "customXml/item1.xml",
             "customXml/jakal-word-identities.xml": "customXml/item2.xml"}
    with ZipFile(BytesIO(buffer.getvalue())) as original, ZipFile(target, "w") as result:
        for info in original.infolist():
            raw = original.read(info.filename)
            if info.filename.endswith(".rels") or info.filename == "[Content_Types].xml":
                for old, new in names.items():
                    raw = raw.replace(old.encode(), new.encode())
            result.writestr(names.get(info.filename, info.filename), raw)
    return target


def visible_text(model):
    return [b.text for b in model.sections[0].blocks if isinstance(b, Paragraph) and b.text]


def test_normalized_word_resave_keeps_native_controls_and_hosts(tmp_path):
    middle = Document.open(SOURCE).save(tmp_path / "middle.docx")
    saved = word_normalize(middle, tmp_path / "word.docx")
    doc = Document.open(saved)
    assert doc.import_warnings == []
    returned = doc.save(tmp_path / "returned.hwpx")
    native = HwpxDocument.open(returned)
    root = native.sections[0].root_element
    assert len(root.xpath("./hp:p", namespaces=NS)) == 19
    for name in ("rect", "line", "textart", "pic", "equation", "tbl", "newNum", "autoNum", "footNote", "endNote"):
        assert len(root.xpath(".//hp:" + name, namespaces=NS)) == 1
    assert [(story.kind, story.source_paragraph_index) for story in Document.open(returned).sections[0].header_footer_blocks] == [
        ("header", 2), ("footer", 3)]
    assert not native.header.root_element.xpath(".//hh:font", namespaces=NS)
    assert root.xpath(".//hp:textart/@text", namespaces=NS) == ["Generated textart"]
    assert root.xpath(".//hp:newNum/@num", namespaces=NS) == ["5"]
    assert root.xpath(".//hp:fieldBegin/@type", namespaces=NS) == ["HYPERLINK", "MAILMERGE", "FORMULA", "CROSSREF"]


def test_word_resave_uses_edited_text_and_current_object_order(tmp_path):
    middle = Document.open(SOURCE).save(tmp_path / "middle.docx")
    saved = word_normalize(middle, tmp_path / "word.docx")
    word = WordFile(saved)
    inserted = word.add_paragraph("INSERTED CURRENT WORD CONTENT")
    word.paragraphs[1]._p.addprevious(inserted._p)
    word.tables[0].columns[0].width = 400 * 12700
    for node in word.element.xpath(".//w:t"):
        if node.text == "Generated rect":
            node.text = "EDITED CURRENT SHAPE"
        elif node.text == "Generated Anchor Ref":
            node.text = "EDITED CURRENT FIELD"
    for node in word.element.xpath(".//m:t"):
        if node.text == "1":
            node.text = "9"
        elif node.text and "1" in node.text:
            node.text = node.text.replace("1", "9")
    word.save(saved)
    doc = Document.open(saved)
    returned = Document.open(doc.save(tmp_path / "returned.hwpx"))
    assert visible_text(returned)[:3] == ["Generated feature matrix sample", "INSERTED CURRENT WORD CONTENT", "Synthetic corpus fixture"]
    assert next(b for b in returned.sections[0].blocks if isinstance(b, Shape) and b.kind == "rect").text == "EDITED CURRENT SHAPE"
    field = next(b for b in returned.sections[0].blocks if isinstance(b, Field) and b.semantic_field_type == "CROSSREF")
    assert field.display_text == "EDITED CURRENT FIELD"
    equation = next(b for b in returned.sections[0].blocks if isinstance(b, Equation))
    assert "9" in equation.script
    objects = [b for b in returned.sections[0].blocks if not isinstance(b, Paragraph)]
    assert next(i for i,b in enumerate(objects) if isinstance(b, Equation)) < next(i for i,b in enumerate(objects) if isinstance(b, Table))
    cell = HwpxDocument.open(tmp_path / "returned.hwpx").tables()[0].cell(0, 0)
    assert cell.element.find("hp:cellSz", NS).get("width") == "40000"
    assert [(s.kind, s.source_paragraph_index) for s in returned.sections[0].header_footer_blocks] == [("header", 3), ("footer", 4)]


def test_native_textboxes_have_distinct_word_textbox_ids(tmp_path):
    path = Document.open(SOURCE).save(tmp_path / "middle.docx")
    word = WordFile(path)
    values = etree.XPath(".//wps:txbx/@id", namespaces={"wps": "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"})(word.element)
    assert len(values) == len(set(values)) == 3
    assert any("SEQ Page" in s and "\\h" in s for s in word.element.xpath(".//w:fldSimple/@w:instr"))


@pytest.mark.parametrize("placement, expected", [("first", 0), ("inline", 0), ("separate", 1)])
def test_native_table_break_only_precedes_a_separate_host(tmp_path, placement, expected):
    document = Document.open(SOURCE)
    section = document.sections[0]
    table = next(block for block in section.blocks if isinstance(block, Table))
    prefix = next(block for block in section.blocks if isinstance(block, Paragraph) and block.text)
    section.header_footer_blocks.clear()
    if placement == "inline":
        prefix.source_paragraph_index = table.source_paragraph_index
    section.blocks[:] = [table] if placement == "first" else [prefix, table]
    word = WordFile(document.save(tmp_path / "middle.docx"))
    assert len(word.element.xpath(".//w:br[@w:type='page']")) == expected


def test_word_content_added_to_a_structural_break_is_retained(tmp_path):
    middle = Document.open(SOURCE).save(tmp_path / "middle.docx")
    word = WordFile(middle)
    carrier = next(p for p in word.paragraphs if p._p.xpath(".//w:br[@w:type='page']"))
    carrier.add_run("CURRENT WORD BREAK CONTENT")
    word.save(middle)
    saved = word_normalize(middle, tmp_path / "word.docx")
    returned = Document.open(Document.open(saved).save(tmp_path / "returned.hwpx"))
    assert "CURRENT WORD BREAK CONTENT" in visible_text(returned)


def test_native_style_catalog_keeps_unused_ids_and_ordinal_order(tmp_path):
    native = HwpxDocument.blank()
    for index in range(1, 10):
        native.append_character_style(style_id=str(index), height=800 + index * 100)
    native.set_paragraph_text(0, 0, "Final native style")
    native.sections[0].root_element.xpath("./hp:p/hp:run", namespaces=NS)[0].set("charPrIDRef", "9")
    native.sections[0].mark_modified()
    source = native.save(tmp_path / "source.hwpx")
    middle = Document.open(source).save(tmp_path / "middle.docx")
    saved = word_normalize(middle, tmp_path / "word.docx")
    returned = HwpxDocument.open(Document.open(saved).save(tmp_path / "returned.hwpx"))
    styles = returned.header.root_element.xpath(".//hh:charPr", namespaces=NS)
    assert [style.get("id") for style in styles] == [str(i) for i in range(len(styles))]
    assert [style.get("height") for style in styles[:10]] == ["1000"] + [str(800 + i * 100) for i in range(1, 10)]


def test_native_unicode_style_names_and_identity_resources_are_word_safe(tmp_path):
    source = SOURCE.with_name("2026_오르비_보고서_너재밍_완성.hwpx")
    middle = Document.open(source).save(tmp_path / "middle.docx")
    word = WordFile(middle)
    from jakal_hwpx.addons.docx.features import capture_resources
    from jakal_hwpx.addons.docx.identity import _ledger
    resources = capture_resources(word)
    assert str(_ledger(word).partname) not in resources["custom_xml"]
    assert not any("," in style.name for style in word.styles if style.name.startswith("HWPX "))
    assert any(style.name.endswith("본문") for style in word.styles if style.name.startswith("HWPX "))
    saved = word_normalize(middle, tmp_path / "word.docx")
    original_names = [style.name for style in Document.open(source).style_definitions]
    returned = Document.open(Document.open(saved).save(tmp_path / "returned.hwpx"))
    assert [style.name for style in returned.style_definitions][:len(original_names)] == original_names


def test_native_adjacent_tables_are_separated_and_current_content_is_read(tmp_path):
    source = SOURCE.with_name("social_security_application_example.hwpx")
    middle = Document.open(source).save(tmp_path / "middle.docx")
    word = WordFile(middle)
    assert not word.element.xpath(".//w:tbl[preceding-sibling::*[1][self::w:tbl]]")
    assert all(table.autofit is False for table in word.tables)
    saved = word_normalize(middle, tmp_path / "word.docx")
    returned = Document.open(Document.open(saved).save(tmp_path / "returned.hwpx"))
    assert len([block for section in returned.sections for block in section.blocks if isinstance(block, Table)]) == 4
    native = HwpxDocument.open(tmp_path / "returned.hwpx")
    assert [len(section.root_element.xpath("./hp:p", namespaces=NS)) for section in native.sections] == [3, 1]


def test_native_drawing_ids_are_unique_across_body_and_stories(tmp_path):
    middle = Document.open(SOURCE.with_name("spacing_fix.hwpx")).save(tmp_path / "middle.docx")
    word = WordFile(middle)
    from jakal_hwpx.addons.docx.textboxes import NS as DRAW_NS, find
    drawing_ids, textbox_ids = [], []
    for _, root in story_roots(word):
        drawing_ids.extend(find(root, ".//wp:docPr/@id"))
        textbox_ids.extend(find(root, ".//wps:txbx/@id"))
        for node in find(root, ".//wp:positionH"):
            assert node.get("relativeFrom") != "paragraph"
        for node in find(root, ".//wp:positionV"):
            assert node.get("relativeFrom") != "column"
        for node in root.iter("{" + DRAW_NS["wp"] + "}posOffset"):
            assert -2147483648 <= int(node.text) <= 2147483647
    assert len(drawing_ids) == len(set(drawing_ids))
    assert len(textbox_ids) == len(set(textbox_ids))


def test_native_picture_counter_uses_a_real_sequence_field(tmp_path):
    document = Document.open(SOURCE)
    from jakal_hwpx._hancom_models import AutoNumber
    number = next(block for block in document.sections[0].blocks if isinstance(block, AutoNumber) and block.kind == "autoNum")
    number.number_type = "PICTURE"
    path = document.save(tmp_path / "middle.docx")
    assert any(code.startswith("SEQ Figure") for code in WordFile(path).element.xpath(".//w:fldSimple/@w:instr"))
    result = Document.open(path)
    assert next(block for block in result.sections[0].blocks if isinstance(block, AutoNumber) and block.kind == "autoNum").number_type == "PICTURE"


def test_repeated_identical_resets_survive_complex_fields(tmp_path):
    source = SOURCE.with_name("2026_오르비_보고서_수능치는아랴양_완성.hwpx")
    from jakal_hwpx._hancom_models import AutoNumber
    model = Document.open(source)
    # Isolate the resets from this fixture's separately unsupported group.
    model.sections[0].blocks[:] = [block for block in model.sections[0].blocks if isinstance(block, AutoNumber)]
    model.sections[0].header_footer_blocks.clear()
    middle = model.save(tmp_path / "middle.docx")
    saved = word_normalize(middle, tmp_path / "word.docx")
    returned = Document.open(saved)
    numbers = [block for block in returned.sections[0].blocks if isinstance(block, AutoNumber)]
    assert [(block.kind, block.number_type, block.number) for block in numbers] == [("newNum", "PAGE", "1")] * 4
    assert not returned.import_warnings


def test_native_picture_coordinate_dimensions_survive_word_projection(tmp_path):
    source = SOURCE.with_name("2026_오르비_보고서_타치바나미카리_완성.hwpx")
    middle = Document.open(source).save(tmp_path / "middle.docx")
    saved = word_normalize(middle, tmp_path / "word.docx")
    native = HwpxDocument.open(Document.open(saved).save(tmp_path / "returned.hwpx"))
    original = HwpxDocument.open(source)
    assert native.sections[0].root_element.xpath(".//hp:pic/hp:imgDim/@dimwidth", namespaces=NS) == original.sections[0].root_element.xpath(".//hp:pic/hp:imgDim/@dimwidth", namespaces=NS)


@pytest.mark.parametrize("script, base", [("x=t^{3}-t^{2}-t+1", "t"), ("15^2", "15"), ("{a+b}^2", "a+b")])
def test_math_scripts_keep_the_correct_base(script, base):
    from jakal_hwpx.addons.docx.equations import hwp_to_omml, M
    math = hwp_to_omml(script)
    first = math.find("{" + M + "}sSup")
    assert "".join(first.find("{" + M + "}e").itertext("{" + M + "}t")) == base


def test_table_properties_respect_omitted_grid_cells():
    from jakal_hwpx.addons.docx.formatting import table_properties
    word = WordFile()
    table = word.add_table(rows=2, cols=2)
    table.rows[0]._tr.remove(table.rows[0]._tr.tc_lst[0])
    before = OxmlElement("w:gridBefore")
    before.set(W + "val", "1")
    table.rows[0]._tr.get_or_add_trPr().append(before)
    last = table.rows[1].cells[1]
    shade = OxmlElement("w:shd")
    shade.set(W + "fill", "123456")
    last._tc.get_or_add_tcPr().append(shade)
    result = table_properties(table, 1, 1, [])
    assert result["tcPr"].find(W + "shd").get(W + "fill") == "123456"


def test_large_property_records_stay_parseable_and_bounded(monkeypatch):
    from jakal_hwpx.addons.docx import native_properties
    root = etree.Element("properties")
    payload = b"property-data " * 800000
    native_properties.set_record_text(root, payload)
    parsed = etree.fromstring(etree.tostring(root))
    assert parsed.get("encoding") == "zlib-base64"
    assert native_properties.record_text(parsed) == payload
    monkeypatch.setattr(native_properties, "MAX_RECORD_BYTES", 1024)
    with pytest.raises(ValueError, match="compressed"):
        native_properties.record_text(parsed)


def test_large_field_record_has_matching_encoder_decoder_limits(monkeypatch):
    import json
    from jakal_hwpx import _hancom_hwpx_write as fields
    payload = json.dumps({"kind": "parent_table", "properties": {"data": "x" * (1024 * 1024 + 100)}})
    field = Field("JAKAL_WORD_FEATURE", "", parameters={"Record": payload})
    encoded = fields._hwpx_field_kwargs(field)["name"]
    decoded = fields._word_effect_from_field_name(encoded)
    assert decoded["parameters"]["Record"] == payload
    monkeypatch.setattr(fields, "_WORD_EFFECT_RECORD_LIMIT", 2048)
    assert fields._word_effect_from_field_name(encoded) is None
    with pytest.raises(ValueError, match="too large"):
        fields._hwpx_field_kwargs(field)


def test_native_run_boundaries_have_distinct_character_styles(tmp_path):
    native = HwpxDocument.blank()
    native.append_character_style(style_id="1", height=1000)
    native.append_character_style(style_id="2", height=1000)
    native.set_paragraph_text(0, 0, "A")
    paragraph = native.sections[0].root_element.xpath("./hp:p", namespaces=NS)[0]
    runs = paragraph.xpath("./hp:run[hp:t]", namespaces=NS)
    runs[0].set("charPrIDRef", "1")
    run = etree.SubElement(paragraph, "{" + NS["hp"] + "}run", charPrIDRef="2")
    etree.SubElement(run, "{" + NS["hp"] + "}t").text = "B"
    native.sections[0].mark_modified()
    source = native.save(tmp_path / "source.hwpx")
    middle = Document.open(source).save(tmp_path / "middle.docx")
    runs = [run for paragraph in WordFile(middle).paragraphs for run in paragraph.runs if run.text]
    assert [run.text for run in runs] == ["A", "B"]
    assert len({run.style.name for run in runs}) == 2


def test_native_shape_text_keeps_inline_spaces_and_tails(tmp_path):
    native = HwpxDocument.open(SOURCE)
    textart = native.sections[0].root_element.xpath(".//hp:rect//hp:t", namespaces=NS)[0]
    textart.text = "before"
    inline = etree.SubElement(textart, "{" + NS["hp"] + "}fwSpace")
    inline.tail = "after"
    native.sections[0].mark_modified()
    model = Document.open(native.save(tmp_path / "source.hwpx"))
    shape = next(block for block in model.sections[0].blocks if isinstance(block, Shape) and block.kind == "rect")
    assert shape.text == "before\u2007after"


def test_adjacent_math_boundaries_do_not_become_body_text(tmp_path):
    document = Document.blank()
    document.sections[0].blocks[:] = [Equation("(s,f(s))"), Equation("(s>0)"), Equation("x^2")]
    for block in document.sections[0].blocks:
        block.source_paragraph_index = 0
    source = document.save(tmp_path / "source.hwpx")
    middle = Document.open(source).save(tmp_path / "middle.docx")
    word = WordFile(middle)
    assert len(word.element.xpath(".//w:r[w:t='\u2060']")) == 2
    saved = word_normalize(middle, tmp_path / "word.docx")
    result = Document.open(saved)
    assert len([block for block in result.sections[0].blocks if isinstance(block, Equation)]) == 3
    assert not any(block.text for block in result.sections[0].blocks if isinstance(block, Paragraph))
    word = WordFile(saved)
    run = word.element.xpath(".//w:r[w:t='\u2060']")[0]
    run.find(W + "t").text = "CURRENT BOUNDARY EDIT"
    word.save(saved)
    assert "CURRENT BOUNDARY EDIT" in visible_text(Document.open(saved))


def test_word_line_break_moved_into_display_math_is_preserved(tmp_path):
    from jakal_hwpx.addons.docx.equations import hwp_to_omml, M
    word = WordFile()
    paragraph = word.add_paragraph()
    display = OxmlElement("m:oMathPara")
    math = hwp_to_omml("x")
    run = etree.SubElement(math, "{" + M + "}r")
    etree.SubElement(run, W + "br")
    display.append(math)
    paragraph._p.append(display)
    paragraph.add_run("after")
    path = tmp_path / "display.docx"
    word.save(path)
    result = Document.open(path)
    assert next(block for block in result.sections[0].blocks if isinstance(block, Equation)).script == "x"
    assert visible_text(result) == ["\nafter"]


def test_normalization_preserves_empty_glyph_metrics_but_font_edits_discard_them(tmp_path):
    from jakal_hwpx._hancom_text_layout import glyph_runs
    from docx.shared import Pt
    native = HwpxDocument.blank()
    native.append_character_style(style_id="1", height=1800)
    native.append_paragraph("A")
    paragraph = native.sections[0].root_element.xpath("./hp:p", namespaces=NS)[-1]
    run = etree.SubElement(paragraph, "{" + NS["hp"] + "}run", charPrIDRef="1")
    etree.SubElement(run, "{" + NS["hp"] + "}t")
    native.sections[0].mark_modified()
    source = native.save(tmp_path / "source.hwpx")
    middle = Document.open(source).save(tmp_path / "middle.docx")
    saved = word_normalize(middle, tmp_path / "word.docx")
    output = Document.open(saved).save(tmp_path / "returned.hwpx")
    returned = HwpxDocument.open(output)
    runs = glyph_runs(returned.sections[0].root_element.xpath("./hp:p[.//hp:t/text()='A']", namespaces=NS)[0])
    assert runs[-1].get("charPrIDRef") == "1"
    assert not "".join(runs[-1].itertext("{" + NS["hp"] + "}t"))
    word = WordFile(saved)
    next(run for p in word.paragraphs for run in p.runs if run.text).font.size = Pt(20)
    word.save(saved)
    edited = HwpxDocument.open(Document.open(saved).save(tmp_path / "edited.hwpx"))
    runs = glyph_runs(edited.sections[0].root_element.xpath("./hp:p[.//hp:t/text()='A']", namespaces=NS)[0])
    assert not any(not "".join(run.itertext("{" + NS["hp"] + "}t")) and run.get("charPrIDRef") == "1" for run in runs)


@pytest.mark.skipif(os.environ.get("JAKAL_WORD_RESAVE_TEST") != "1", reason="Set JAKAL_WORD_RESAVE_TEST=1 to run installed Microsoft Word.")
def test_real_word_saveas_preserves_feature_matrix(tmp_path):
    from scripts.validate_docx_word_resave import validate
    report = validate(SOURCE, tmp_path, 2)
    assert [(row["word_pages_before"], row["word_pages_after"]) for row in report["cycles"]] == [(19, 19), (19, 19)]
    assert all(row["content_and_order_equal"] and not row["import_warnings"] for row in report["cycles"])


@pytest.mark.skipif(os.environ.get("JAKAL_WORD_RESAVE_TEST") != "1", reason="Set JAKAL_WORD_RESAVE_TEST=1 to run installed Microsoft Word.")
@pytest.mark.parametrize("name", ["2026_오르비_보고서_너재밍_완성.hwpx", "social_security_application_example.hwpx"])
def test_real_word_saveas_preserves_report_and_form(tmp_path, name):
    from scripts.validate_docx_word_resave import validate
    report = validate(SOURCE.with_name(name), tmp_path, 1)
    assert all(row["content_and_order_equal"] and row["native_controls_equal"] and not row["import_warnings"]
               for row in report["cycles"])
