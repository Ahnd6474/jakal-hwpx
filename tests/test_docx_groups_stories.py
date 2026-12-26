"""Group ownership, story transitions, and current Word edits survive import."""
from io import BytesIO
import os
from pathlib import Path
from zipfile import ZipFile

from docx import Document as WordFile
from lxml import etree
import pytest

from jakal_hwpx import Document, HwpxDocument
from jakal_hwpx._hancom_models import HeaderFooter, Paragraph, Shape
from jakal_hwpx.addons.docx.identity import ID, NS as ID_NS, story_roots
from jakal_hwpx.addons.docx.native_properties import find_part, record_data
from jakal_hwpx.namespaces import NS

SAMPLES = Path(__file__).resolve().parents[1] / "examples/samples/hwpx"


def normalized(path, output):
    word = WordFile(path)
    for _, root in story_roots(word):
        for node in root.iter():
            for name in list(node.attrib):
                if etree.QName(name).namespace == ID_NS:
                    node.attrib.pop(name)
    word.save(output)
    return output


def source_with_transitions(tmp_path):
    document = Document.blank()
    section = document.sections[0]
    section.blocks[:] = [Paragraph("A"), Paragraph("B"), Paragraph("C")]
    for index, block in enumerate(section.blocks):
        block.source_paragraph_index = index
    section.header_footer_blocks[:] = [HeaderFooter("header", "HEADER ONE"), HeaderFooter("footer", "FOOTER ONE"),
        HeaderFooter("footer", "FOOTER TWO"), HeaderFooter("header", "HEADER TWO")]
    for block, index in zip(section.header_footer_blocks, (0, 0, 1, 2)):
        block.source_paragraph_index = index
    return document.save(tmp_path / "source.hwpx")


def test_header_footer_transitions_share_parts_and_keep_current_edits(tmp_path):
    source = source_with_transitions(tmp_path)
    middle = Document.open(source).save(tmp_path / "middle.docx")
    word = WordFile(middle)
    assert len(word.sections) == 3
    assert word.sections[1].header.is_linked_to_previous
    assert word.sections[2].footer.is_linked_to_previous
    word.sections[1].header.paragraphs[0].runs[0].text = "CURRENT HEADER"
    word.sections[2].footer.paragraphs[0].runs[0].text = "CURRENT FOOTER"
    word.save(middle)
    returned = Document.open(normalized(middle, tmp_path / "saved.docx"))
    assert len(returned.sections) == 1
    stories = returned.sections[0].header_footer_blocks
    assert [(story.kind, story.text) for story in stories] == [
        ("header", "CURRENT HEADER"), ("footer", "FOOTER ONE"),
        ("footer", "CURRENT FOOTER"), ("header", "HEADER TWO")]
    output = HwpxDocument.open(returned.save(tmp_path / "returned.hwpx"))
    assert len(output.headers()) == 2
    assert len(output.footers()) == 2
    with ZipFile(middle) as package:
        custom = [package.read(name) for name in package.namelist() if name.startswith("customXml/") and name.endswith(".xml")]
    assert all(b"HEADER ONE" not in data and b"FOOTER TWO" not in data for data in custom)


def test_unlinked_story_edit_is_kept_instead_of_discarded_as_inherited(tmp_path):
    source = source_with_transitions(tmp_path)
    middle = Document.open(source).save(tmp_path / "middle.docx")
    word = WordFile(middle)
    word.sections[1].header.is_linked_to_previous = False
    word.sections[1].header.paragraphs[0].text = "CURRENT UNLINKED HEADER"
    word.save(middle)
    result = Document.open(normalized(middle, tmp_path / "saved.docx"))
    assert any("CURRENT UNLINKED HEADER" in story.text for section in result.sections for story in section.header_footer_blocks)
    assert any("inheritance changed" in warning for warning in result.import_warnings)


def test_same_paragraph_story_definitions_are_not_combined(tmp_path):
    source = Document.blank()
    source.sections[0].header_footer_blocks[:] = [HeaderFooter("header", text) for text in ("OLD A", "OLD B", "ACTIVE")]
    for story in source.sections[0].header_footer_blocks:
        story.source_paragraph_index = 0
    path = source.save(tmp_path / "source.hwpx")
    middle = Document.open(path).save(tmp_path / "middle.docx")
    assert len(WordFile(middle).sections) == 3
    result = Document.open(normalized(middle, tmp_path / "saved.docx"))
    assert len(result.sections) == 1
    assert [story.text for story in result.sections[0].header_footer_blocks] == ["OLD A", "OLD B", "ACTIVE"]


def test_header_anchor_inside_table_cell_is_restored(tmp_path):
    native = HwpxDocument.blank()
    table = native.append_table(1, 1, cell_texts=[["CELL"]])
    header = native.append_header("CELL HEADER")
    cell = table.element.find("hp:tr/hp:tc/hp:subList/hp:p", NS)
    control = header.element.getparent()
    run = etree.SubElement(cell, "{" + NS["hp"] + "}run", charPrIDRef="0")
    run.append(control)
    native.sections[0].mark_modified()
    source = native.save(tmp_path / "source.hwpx")
    middle = Document.open(source).save(tmp_path / "middle.docx")
    output = Document.open(normalized(middle, tmp_path / "saved.docx")).save(tmp_path / "returned.hwpx")
    result = HwpxDocument.open(output)
    node = result.headers()[0].element
    assert any(etree.QName(ancestor).localname == "tc" for ancestor in node.iterancestors())
    assert "CELL HEADER" in "".join(node.itertext("{" + NS["hp"] + "}t"))


def test_group_children_are_editable_and_have_no_stale_content_record(tmp_path):
    native = HwpxDocument.blank()
    native.append_shape(kind="container", width=10000, height=5000)
    rect = native.append_shape(kind="rect", text="EDITABLE CHILD", width=3000, height=1000)
    nested = native.append_shape(kind="container", width=4000, height=3000)
    line = native.append_shape(kind="line", width=1000, height=500)
    groups = native.shapes()
    root = next(group for group in groups if group.kind == "container")
    nested.element.append(line.element)
    root.element.extend([rect.element, nested.element])
    native.sections[0].mark_modified()
    source = native.save(tmp_path / "source.hwpx")
    middle = Document.open(source).save(tmp_path / "middle.docx")
    word = WordFile(middle)
    record = record_data(etree.fromstring(find_part(word).blob))
    assert "EDITABLE CHILD" not in repr(record)
    nodes = [node for node in word.element.iter() if etree.QName(node).localname == "cNvPr" and node.get("name", "").startswith("HWPX component ")]
    assert len(nodes) == 3
    text = word.element.xpath(".//w:t[text()='EDITABLE CHILD']")[0]
    text.text = "CURRENT CHILD"
    word.save(middle)
    output = Document.open(normalized(middle, tmp_path / "saved.docx")).save(tmp_path / "returned.hwpx")
    returned = Document.open(output)
    group = next(block for block in returned.sections[0].blocks if isinstance(block, Shape) and block.kind == "container")
    assert len(group.group_children) == 2
    assert group.group_children[0].text == "CURRENT CHILD"
    assert group.group_children[1].group_children[0].kind == "line"
    assert all(node.get(ID) for node in WordFile(middle).element.iter() if etree.QName(node).localname in {"grpSp", "wsp"})
    word = WordFile(middle)
    from jakal_hwpx.addons.docx.textboxes import find
    transform = find(word.element, ".//wps:spPr/a:xfrm")[0]
    transform.find("{http://schemas.openxmlformats.org/drawingml/2006/main}off").set("x", str(123*127))
    word.save(middle)
    moved = Document.open(normalized(middle, tmp_path / "moved.docx")).save(tmp_path / "moved.hwpx")
    root = HwpxDocument.open(moved).sections[0].root_element
    assert root.xpath(".//hp:container/hp:rect/hp:offset/@x", namespaces=NS) == ["123"]


def test_bmp_to_png_changes_encoding_without_changing_content():
    Image = pytest.importorskip("PIL.Image")
    from scripts.validate_docx_word_resave import content_signature
    from jakal_hwpx._hancom_models import Picture
    image = Image.new("RGB", (2, 2), "red")
    models = []
    for encoding in ("BMP", "PNG"):
        stream = BytesIO()
        image.save(stream, encoding)
        model = Document.blank()
        model.sections[0].blocks[:] = [Picture("image." + encoding.lower(), stream.getvalue())]
        models.append(model)
    assert content_signature(models[0]) == content_signature(models[1])


def test_column_transitions_keep_hosts_and_do_not_leave_empty_controls(tmp_path):
    native = HwpxDocument.blank()
    native.append_paragraph("TWO COLUMNS")
    native.append_paragraph("ONE COLUMN")
    paragraphs = native.sections[0].root_element.findall("hp:p", NS)
    for paragraph, count in zip(paragraphs, (1, 2, 1)):
        run = etree.Element("{" + NS["hp"] + "}run", charPrIDRef="0")
        ctrl = etree.SubElement(run, "{" + NS["hp"] + "}ctrl")
        etree.SubElement(ctrl, "{" + NS["hp"] + "}colPr", id="", type="NEWSPAPER", layout="LEFT", colCount=str(count), sameSz="1", sameGap="1000")
        paragraph.insert(0, run)
    native.sections[0].mark_modified()
    source = native.save(tmp_path / "source.hwpx")
    middle = Document.open(source).save(tmp_path / "middle.docx")
    word = WordFile(middle)
    assert [section._sectPr.xpath("./w:cols/@w:num")[0] for section in word.sections] == ["1", "2", "1"]
    output = Document.open(normalized(middle, tmp_path / "saved.docx")).save(tmp_path / "returned.hwpx")
    result = HwpxDocument.open(output)
    root = result.sections[0].root_element
    assert not root.xpath(".//hp:ctrl[not(*)]", namespaces=NS)
    assert root.xpath("./hp:p/hp:run/hp:ctrl/hp:colPr/@colCount", namespaces=NS) == ["1", "2", "1"]


def test_caption_text_and_counter_return_to_the_current_object(tmp_path):
    native = HwpxDocument.blank()
    table = native.append_table(1, 1, cell_texts=[["CELL"]])
    caption = etree.Element("{" + NS["hp"] + "}caption", side="BOTTOM", fullSz="0", width="8504", gap="141", lastWidth="0")
    sublist = etree.SubElement(caption, "{" + NS["hp"] + "}subList", id="", textDirection="HORIZONTAL", lineWrap="BREAK", vertAlign="TOP", linkListIDRef="0", linkListNextIDRef="0", textWidth="0", textHeight="0", hasTextRef="0", hasNumRef="0")
    p = etree.SubElement(sublist, "{" + NS["hp"] + "}p", id="0", paraPrIDRef="0", styleIDRef="0", pageBreak="0", columnBreak="0", merged="0")
    run = etree.SubElement(p, "{" + NS["hp"] + "}run", charPrIDRef="0")
    etree.SubElement(run, "{" + NS["hp"] + "}t").text = "CAPTION "
    ctrl = etree.SubElement(run, "{" + NS["hp"] + "}ctrl")
    number = etree.SubElement(ctrl, "{" + NS["hp"] + "}autoNum", num="2", numType="TABLE")
    etree.SubElement(number, "{" + NS["hp"] + "}autoNumFormat", type="DIGIT", userChar="", prefixChar="", suffixChar="", supscript="0")
    table.element.insert(3, caption)
    native.sections[0].mark_modified()
    source = native.save(tmp_path / "source.hwpx")
    middle = Document.open(source).save(tmp_path / "middle.docx")
    word = WordFile(middle)
    node = word.element.xpath(".//w:t[text()='CAPTION ']")[0]
    node.text = "CURRENT CAPTION "
    word.save(middle)
    output = Document.open(normalized(middle, tmp_path / "saved.docx")).save(tmp_path / "returned.hwpx")
    result = HwpxDocument.open(output)
    root = result.sections[0].root_element
    assert root.xpath(".//hp:tbl/hp:caption/@side", namespaces=NS) == ["BOTTOM"]
    assert root.xpath(".//hp:tbl/hp:caption//hp:autoNum/@num", namespaces=NS) == ["2"]
    assert root.xpath(".//hp:tbl/hp:caption//hp:t/text()", namespaces=NS) == ["CURRENT CAPTION "]
    assert not root.xpath("./hp:p/hp:run/hp:t[text()='CURRENT CAPTION ']", namespaces=NS)


def test_object_hosts_keep_native_empty_glyphs_without_deleting_objects(tmp_path):
    native = HwpxDocument.blank()
    native.append_character_style(style_id="1", height=2300)
    shape = native.append_shape(kind="rect", text="OBJECT", width=2000, height=1000)
    paragraph = next(shape.element.iterancestors("{" + NS["hp"] + "}p"))
    run = etree.SubElement(paragraph, "{" + NS["hp"] + "}run", charPrIDRef="1")
    etree.SubElement(run, "{" + NS["hp"] + "}t")
    native.sections[0].mark_modified()
    source = native.save(tmp_path / "source.hwpx")
    middle = Document.open(source).save(tmp_path / "middle.docx")
    output = Document.open(normalized(middle, tmp_path / "saved.docx")).save(tmp_path / "returned.hwpx")
    root = HwpxDocument.open(output).sections[0].root_element
    assert len(root.xpath(".//hp:rect", namespaces=NS)) == 1
    assert root.xpath("./hp:p/hp:run[@charPrIDRef='1']/hp:t[not(text())]", namespaces=NS)


def test_number_only_textbox_keeps_its_native_paragraph_alignment(tmp_path):
    from jakal_hwpx._hancom_models import AutoNumber
    document = Document.blank()
    style = document.append_paragraph_style(style_id="1", alignment_horizontal="RIGHT")
    shape = Shape("rect", width=3000, height=2000, nested_blocks=[Paragraph("", para_pr_id=style.style_id), AutoNumber("autoNum", 1, "PAGE")])
    document.sections[0].blocks[:] = [shape]
    source = document.save(tmp_path / "source.hwpx")
    middle = Document.open(source).save(tmp_path / "middle.docx")
    output = Document.open(normalized(middle, tmp_path / "saved.docx")).save(tmp_path / "returned.hwpx")
    result = Document.open(output)
    shape = next(block for block in result.sections[0].blocks if isinstance(block, Shape))
    paragraph = next(block for block in shape.nested_blocks if isinstance(block, Paragraph))
    assert next(style for style in result.paragraph_styles if style.style_id == paragraph.para_pr_id).alignment_horizontal == "RIGHT"


def test_empty_paragraph_carrier_keeps_current_native_page_breaks(tmp_path):
    native = HwpxDocument.blank()
    native.append_paragraph("")
    native.append_paragraph("AFTER BREAK")
    native.sections[0].root_element.findall("hp:p", NS)[1].set("pageBreak", "1")
    native.sections[0].mark_modified()
    source = native.save(tmp_path / "source.hwpx")
    for cycle in range(3):
        middle = Document.open(source).save(tmp_path / f"middle-{cycle}.docx")
        saved = normalized(middle, tmp_path / f"saved-{cycle}.docx")
        source = Document.open(saved).save(tmp_path / f"returned-{cycle}.hwpx")
        model = Document.open(source)
        paragraph = next(block for block in model.sections[0].blocks if getattr(block, "source_paragraph_index", None) == 1)
        assert paragraph._hwpx_paragraph_attributes["pageBreak"] == "1"


def test_column_control_keeps_its_font_in_a_host_with_mixed_run_fonts(tmp_path):
    native = HwpxDocument.blank()
    native.append_character_style(style_id="1", height=800)
    native.append_character_style(style_id="2", height=1400)
    shape = native.append_shape(kind="rect", text="OBJECT", width=2000, height=1000)
    header = native.append_header("HEADER")
    header.element.getparent().getparent().set("charPrIDRef", "2")
    paragraph = native.sections[0].root_element.find("hp:p", NS)
    paragraph.find("hp:run", NS).set("charPrIDRef", "1")
    shape.element.getparent().set("charPrIDRef", "1")
    run = etree.SubElement(paragraph, "{" + NS["hp"] + "}run", charPrIDRef="1")
    ctrl = etree.SubElement(run, "{" + NS["hp"] + "}ctrl")
    etree.SubElement(ctrl, "{" + NS["hp"] + "}colPr", id="", type="NEWSPAPER", layout="LEFT", colCount="1", sameSz="1", sameGap="0")
    native.sections[0].mark_modified()
    source = native.save(tmp_path / "source.hwpx")
    for index in range(2):
        middle = Document.open(source).save(tmp_path / f"middle-{index}.docx")
        source = Document.open(normalized(middle, tmp_path / f"saved-{index}.docx")).save(tmp_path / f"returned-{index}.hwpx")
        root = HwpxDocument.open(source).sections[0].root_element
        assert root.xpath("./hp:p/hp:run[hp:ctrl/hp:colPr]/@charPrIDRef", namespaces=NS) == ["1"]


def test_repeated_odd_even_stories_keep_their_original_variant_order(tmp_path):
    source = Document.blank()
    source.sections[0].blocks[:] = [Paragraph("A"), Paragraph("B"), Paragraph("C")]
    for index, block in enumerate(source.sections[0].blocks):
        block.source_paragraph_index = index
    definitions = [("header", "EVEN", "EVEN A", 0), ("header", "ODD", "ODD B", 0),
        ("header", "EVEN", "EVEN C", 1), ("header", "ODD", "ODD D", 2),
        ("footer", "EVEN", "EVEN X", 0), ("footer", "ODD", "ODD Y", 0), ("footer", "EVEN", "EVEN Z", 1)]
    for kind, variant, text, index in definitions:
        story = HeaderFooter(kind, text, variant)
        story.source_paragraph_index = index
        source.sections[0].header_footer_blocks.append(story)
    source = source.save(tmp_path / "source.hwpx")
    middle = Document.open(source).save(tmp_path / "middle.docx")
    output = Document.open(normalized(middle, tmp_path / "saved.docx")).save(tmp_path / "returned.hwpx")
    result = Document.open(output)
    assert [(story.kind, story.apply_page_type, story.text) for story in result.sections[0].header_footer_blocks] == [
        (kind, variant, text) for kind, variant, text, _ in definitions]


def test_master_pages_keep_current_cloned_footer_content_and_native_parts(tmp_path):
    from copy import deepcopy
    source = Document.blank()
    source.sections[0].blocks[:] = [Paragraph("BODY")]
    source.sections[0].header_footer_blocks[:] = [HeaderFooter("header", "ODD HEADER", "ODD")]
    native = HwpxDocument.open(source.save(tmp_path / "body.hwpx"))
    settings = native.section_settings(0).element
    settings.set("masterPageCnt", "2")
    for index in range(2):
        identity = "masterpage" + str(index)
        path = "Contents/" + identity + ".xml"
        root = etree.Element("masterPage", id=identity, type="BOTH" if index == 0 else "OPTIONAL_PAGE", pageNumber="1")
        sublist = etree.SubElement(root, "{" + NS["hp"] + "}subList")
        paragraph = etree.SubElement(sublist, "{" + NS["hp"] + "}p", id="0", paraPrIDRef="0", styleIDRef="0", pageBreak="0", columnBreak="0", merged="0")
        run = etree.SubElement(paragraph, "{" + NS["hp"] + "}run", charPrIDRef="0")
        etree.SubElement(run, "{" + NS["hp"] + "}t").text = "MASTER " + str(index)
        native.add_part(path, etree.tostring(root))
        native.content_hpf.ensure_manifest_item(identity, path, "application/xml")
        etree.SubElement(settings, "{" + NS["hp"] + "}masterPage", idRef=identity)
    native.sections[0].mark_modified()
    path = native.save(tmp_path / "source.hwpx")
    middle = Document.open(path).save(tmp_path / "middle.docx")
    word = WordFile(middle)
    ordinary, even = word.sections[0].footer, word.sections[0].even_page_footer
    children = [deepcopy(child) for child in ordinary._element]
    reference = word.sections[0]._sectPr.xpath("./w:footerReference[@w:type='even']")[0]
    word.sections[0]._sectPr.remove(reference)
    even.is_linked_to_previous = False
    for child in list(even._element):
        even._element.remove(child)
    even._element.extend(children)
    assert ordinary.part is not even.part
    for footer in (ordinary, even):
        footer.paragraphs[0].text = "CURRENT MASTER"
    word.save(middle)
    returned = Document.open(normalized(middle, tmp_path / "saved.docx"))
    masters = [story for story in returned.sections[0].header_footer_blocks if hasattr(story, "_hwpx_master_page")]
    assert [(story.apply_page_type, story.text) for story in masters] == [("BOTH", "CURRENT MASTER"), ("FIRST", "MASTER 1")]
    output = HwpxDocument.open(returned.save(tmp_path / "returned.hwpx"))
    assert output.section_settings(0).element.get("masterPageCnt") == "2"
    assert output.xml_part("Contents/masterpage0.xml").element.xpath(".//hp:t/text()", namespaces=NS) == ["CURRENT MASTER"]
    assert len(output.section_settings(0).element.findall("hp:masterPage", NS)) == 2


def test_page_header_hiding_keeps_its_host_and_control_font(tmp_path):
    native = HwpxDocument.blank()
    native.append_character_style(style_id="1", height=800)
    native.append_header("HEADER")
    native.append_paragraph("COVER")
    paragraph = native.sections[0].root_element.findall("hp:p", NS)[1]
    run = etree.SubElement(paragraph, "{" + NS["hp"] + "}run", charPrIDRef="1")
    ctrl = etree.SubElement(run, "{" + NS["hp"] + "}ctrl")
    attributes = dict(hideHeader="1", hideFooter="0", hideMasterPage="0", hideBorder="0", hideFill="0", hidePageNum="0")
    etree.SubElement(ctrl, "{" + NS["hp"] + "}pageHiding", **attributes)
    native.sections[0].mark_modified()
    path = native.save(tmp_path / "source.hwpx")
    middle = Document.open(path).save(tmp_path / "middle.docx")
    word = WordFile(middle)
    assert word.sections[-1].different_first_page_header_footer
    assert not word.sections[-1].first_page_header.paragraphs[0].text
    output = Document.open(normalized(middle, tmp_path / "saved.docx")).save(tmp_path / "returned.hwpx")
    root = HwpxDocument.open(output).sections[0].root_element
    controls = root.xpath("./hp:p[2]/hp:run/hp:ctrl/hp:pageHiding", namespaces=NS)
    assert len(controls) == 1 and dict(controls[0].attrib) == attributes
    assert controls[0].getparent().getparent().get("charPrIDRef") == "1"


@pytest.mark.skipif(os.environ.get("JAKAL_WORD_RESAVE_TEST") != "1", reason="Set JAKAL_WORD_RESAVE_TEST=1 to run installed Microsoft Word.")
@pytest.mark.parametrize("name", ["2026_오르비_보고서_수능치는아랴양_완성.hwpx", "[양식] 2026_졸업논문연구 양식 (1).hwpx", "AI와_특이점_보고서.hwpx"])
def test_real_word_keeps_group_hierarchy_and_caption_ownership(tmp_path, name):
    from scripts.validate_docx_word_resave import validate
    report = validate(SAMPLES / name, tmp_path, 1)
    assert all(row["content_and_order_equal"] and row["native_controls_equal"] and not row["import_warnings"]
               and not row["export_warnings"] for row in report["cycles"])


@pytest.mark.skipif(os.environ.get("JAKAL_WORD_RESAVE_TEST") != "1", reason="Set JAKAL_WORD_RESAVE_TEST=1 to run installed Microsoft Word.")
def test_real_word_keeps_three_page_header_footer_transitions(tmp_path):
    from scripts.validate_docx_word_resave import validate
    source = source_with_transitions(tmp_path)
    native = HwpxDocument.open(source)
    for paragraph in native.sections[0].root_element.findall("hp:p", NS)[1:]:
        paragraph.set("pageBreak", "1")
    native.sections[0].mark_modified()
    source = native.save(source)
    report = validate(source, tmp_path / "audit", 1)
    assert [(row["word_pages_before"], row["word_pages_after"]) for row in report["cycles"]] == [(3, 3)]
