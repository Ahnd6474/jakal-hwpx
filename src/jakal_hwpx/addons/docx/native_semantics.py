"""Property fingerprints that tolerate Word serialization, but not user edits.

Use the same effective-format reader as conversion. No paragraph text, image
bytes, or math operands are retained in these fingerprints.
"""
from __future__ import annotations

from copy import deepcopy
from dataclasses import asdict
from hashlib import sha256
import json
import re

from lxml import etree


def hash_value(value):
    def canonical(item):
        if isinstance(item, dict):
            return {"map": [[canonical(key), canonical(item[key])] for key in sorted(item, key=repr)]}
        if isinstance(item, (tuple, list)):
            return [canonical(value) for value in item]
        return item
    return sha256(json.dumps(canonical(value), sort_keys=True, ensure_ascii=True).encode()).hexdigest()


def instruction(node):
    from .identity import W
    value = node.get(W + "instr", "")
    words = re.findall(r'"[^"]*"|\S+', value)
    words = [word for i, word in enumerate(words)
             if not (word == "\\*" and i + 1 < len(words) and words[i + 1].upper() == "MERGEFORMAT")
             and not (word.upper() == "MERGEFORMAT" and i and words[i - 1] == "\\*")]
    if words:
        words[0] = words[0].upper()
    return " ".join(words)


class _Unmapped:
    def __getattr__(self, name):
        return lambda *args, **kwargs: None


class Semantics:
    def __init__(self, word):
        from ...hancom_document import Document
        from .reader import _DocxReader
        from docx.oxml import OxmlElement
        from docx.text.parfmt import ParagraphFormat
        self.word = word
        target = Document(sections=[])
        target._word_resources = {}
        target._preserves_word_details = True
        self.reader = _DocxReader(target)
        self.reader.native = _Unmapped()
        defaults = word.styles.element.xpath("./w:docDefaults/w:rPrDefault/w:rPr")
        self.reader.default_run_properties = defaults[0] if defaults else None
        defaults = word.styles.element.xpath("./w:docDefaults/w:pPrDefault/w:pPr")
        if defaults:
            paragraph = OxmlElement("w:p")
            paragraph.append(deepcopy(defaults[0]))
            self.reader.default_paragraph_format = ParagraphFormat(paragraph)
        for rel in word.part.rels.values():
            if rel.reltype.endswith("/theme") and not rel.is_external:
                self.reader.theme = etree.fromstring(rel.target_part.blob)

    def paragraph(self, node):
        from docx.text.paragraph import Paragraph
        if not hasattr(node, "pPr"):
            from docx.oxml import parse_xml
            node = parse_xml(etree.tostring(node))
        return Paragraph(node, self.word)

    def character(self, node):
        from docx.text.run import Run
        from .identity import W
        from .features import character_signature
        paragraph = next(node.iterancestors(W + "p"), None)
        if paragraph is None:
            return None
        if not hasattr(node, "rPr"):
            from docx.oxml import parse_xml
            path, current = [], node
            while current is not paragraph:
                parent = current.getparent()
                path.append(parent.index(current))
                current = parent
            paragraph = parse_xml(etree.tostring(paragraph))
            node = paragraph
            for index in reversed(path):
                node = node[index]
        identifier = self.reader.character_style(self.paragraph(paragraph), Run(node, self.paragraph(paragraph)))
        style = next(item for item in self.reader.target.character_styles if item.style_id == identifier)
        resolved = etree.fromstring(style._word_extra["rPr"])
        mapped = {"rStyle", "rFonts", "b", "i", "sz", "color", "u", "strike", "dstrike", "w", "vertAlign", "shd", "highlight", "lang", "noProof"}
        effects = [(etree.QName(child).localname, sorted(child.attrib.items())) for child in resolved
                   if etree.QName(child).localname not in mapped]
        return [character_signature(style), sorted(effects)]

    def run_style(self, node):
        from docx.enum.style import WD_STYLE_TYPE
        from .identity import W
        reference = node.find(W + "rPr/" + W + "rStyle")
        if reference is not None:
            return self.word.styles.get_by_id(reference.get(W + "val"), WD_STYLE_TYPE.CHARACTER).name
        return None

    def plain_content(self, node):
        """Current plain text/format boundary fingerprint, excluding empty runs."""
        from .identity import W
        from docx.text.run import Run
        values = []
        for child in node:
            if child.tag in {W + "pPr", W + "bookmarkStart", W + "bookmarkEnd"}:
                continue
            if child.tag != W + "r" or any(item.tag not in {W + "rPr", W + "t", W + "tab", W + "br", W + "cr", W + "lastRenderedPageBreak"} for item in child):
                return None
            if any(item.get(W + "type", "textWrapping") != "textWrapping" for item in child if item.tag == W + "br"):
                return None
            if not hasattr(child, "rPr"):
                from docx.oxml import parse_xml
                clone = parse_xml(etree.tostring(node))
                return self.plain_content(clone)
            text = Run(child, self.paragraph(node)).text
            if not text:
                continue
            fingerprint = [hash_value(self.character(child)), self.run_style(child)]
            if values and values[-1][0] == fingerprint:
                values[-1][1] += text
            else:
                values.append([fingerprint, text])
        return values

    def host_content(self, node):
        """Text/format and inline-object boundaries for native empty glyphs."""
        plain = self.plain_content(node)
        if plain is not None:
            return plain
        from .identity import W
        from .projection import paragraph_nodes
        from docx.text.run import Run
        values = []
        for item in paragraph_nodes(node):
            local = etree.QName(item).localname
            if item.tag in {W + "pPr", W + "bookmarkStart", W + "bookmarkEnd"}:
                continue
            if item.tag == W + "r":
                text = Run(item, self.paragraph(node)).text
                if text:
                    fingerprint = [hash_value(self.character(item)), self.run_style(item)]
                    if values and values[-1][0] == fingerprint:
                        values[-1][1] += text
                    else:
                        values.append([fingerprint, text])
                for child in item:
                    if child.tag not in {W + "rPr", W + "t", W + "br", W + "cr", W + "tab", W + "lastRenderedPageBreak"}:
                        values.append(["object", etree.QName(child).localname])
            elif item.tag == W + "fldSimple":
                values.append(["field", instruction(item), "".join(item.itertext(W + "t"))])
            elif local in {"oMath", "oMathPara"}:
                from .equations import expression_semantics
                values.append(["math", hash_value(expression_semantics(item))])
            else:
                return None
        return values

    def snapshot(self, node, kind):
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
        from .identity import W
        if kind in {"shape", "picture"}:
            from .groups import semantics
            from .textboxes import NS, find
            if node.tag != W + "drawing" or find(node, "./wp:inline/a:graphic/a:graphicData/wpg:wgp | ./wp:anchor/a:graphic/a:graphicData/wpg:wgp"):
                return semantics(node, self)
        if kind == "note" and node.tag in {W + "footnoteReference", W + "endnoteReference"}:
            return self.character(node.getparent())
        if kind == "character" or kind == "note":
            return self.character(node)
        if kind == "math_separator":
            hidden = node.find(W + "rPr/" + W + "vanish")
            return {"text": "".join(node.itertext(W + "t")), "style": self.run_style(node),
                    "hidden": hidden is not None and hidden.get(W + "val", "1") not in {"0", "false", "off"},
                    "objects": [etree.QName(child).localname for child in node if child.tag not in {W + "rPr", W + "t", W + "lastRenderedPageBreak"}]}
        if kind == "paragraph":
            from .features import paragraph_projection
            paragraph = self.paragraph(node)
            identifier = self.reader.paragraph_style(paragraph)
            style = next(item for item in self.reader.target.paragraph_styles if item.style_id == identifier)
            result = paragraph_projection(style)
            result.update(name=paragraph.style.name, switches=getattr(style, "_word_extra", {}).get("layout_switches", {}))
            return result
        if kind in {"field", "number"}:
            return {"instruction": instruction(node), "locked": node.get(W + "fldLock", "0") in {"1", "true", "on"}}
        if kind == "section":
            from docx.section import Section
            from .reader import _section_settings
            settings = _section_settings(Section(node, self.word.part))
            return {key: getattr(settings, key) for key in ("page_width", "page_height", "landscape", "margins", "columns")}
        if kind == "table":
            from docx.table import Table
            from .tables import read_table
            block = read_table(self.reader, Table(deepcopy(node), self.word))
            result = {key: value for key, value in asdict(block).items() if key != "cell_texts"}
            from .tables import border_signature
            result["cell_border_styles"] = {key: border_signature(value) for key, value in (block.cell_border_styles or {}).items()}
            return result
        if kind == "shape":
            from .textboxes import read_textbox, geometry, find
            clone = deepcopy(node)
            visible_text = any(item.text for item in clone.iter(W + "t"))
            text_format = []
            for content in find(clone, ".//w:txbxContent"):
                for paragraph in content.iter(W + "p"):
                    runs = []
                    for run in paragraph.iter(W + "r"):
                        if any(item.text for item in run.iter(W + "t")):
                            fingerprint = hash_value(self.character(run))
                            if not runs or runs[-1] != fingerprint:
                                runs.append(fingerprint)
                    text_format.append([self.snapshot(paragraph, "paragraph"), runs])
                # Geometry matching must not read linked pictures/fields or
                # resolve relationships inside textbox contents a second time.
                for child in list(content):
                    content.remove(child)
            block = read_textbox(clone, self.word, self.reader)
            if block is None:
                return None
            result = geometry(block)
            if block.kind == "line":
                result["text_margins"] = {}
                text_format = []
            elif not visible_text:
                text_format = []
            result["text_format"] = text_format
            result["rotation"] = round(float(block.rotation.get("angle", 0)), 6)
            return result
        if kind == "picture":
            # DrawingML image relationships can be renumbered independently of
            # geometry. Their bytes do not participate in a property fallback.
            from .textboxes import find, NS
            extent = find(node, ".//wp:extent")
            if not extent:
                return None
            shape = OxmlElement("w:drawing")
            frame = deepcopy(node[0])
            for child in list(frame):
                if child.tag == qn("a:graphic"):
                    frame.remove(child)
            graph = etree.SubElement(frame, "{" + NS["a"] + "}graphic")
            data = etree.SubElement(graph, "{" + NS["a"] + "}graphicData")
            etree.SubElement(data, "{" + NS["wps"] + "}wsp")
            shape.append(frame)
            geometry = self.snapshot(shape, "shape")
            image = []
            for item in find(node, ".//a:srcRect | .//pic:spPr/a:xfrm"):
                attrs = sorted((key, value) for key, value in item.attrib.items() if value not in {"0", "false"})
                if attrs:
                    image.append((etree.QName(item).localname, attrs))
            geometry["image"] = image
            return geometry
        if kind == "equation":
            # Word introduces ctrlPr/defaults when displaying inline math.
            # Explicit equation fonts/sizes remain an editing boundary.
            math_ns = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
            default = self.word.settings.element.find(math_ns + "mathPr/" + math_ns + "mathFont")
            default_font = default.get(math_ns + "val", "Cambria Math") if default is not None else "Cambria Math"
            result = []
            for item in node.iter():
                if item.tag not in {qn("w:rFonts"), qn("w:sz"), qn("w:color")}:
                    continue
                attrs = sorted((key, value) for key, value in item.attrib.items()
                               if not (item.tag == qn("w:rFonts") and value.casefold() == default_font.casefold()))
                if attrs:
                    result.append((etree.QName(item).localname, attrs))
            return {"default_font": default_font.casefold(), "properties": sorted(result)}
        if kind in {"page_break", "table_separator", "section_separator"}:
            from .identity import internal_name
            return {"breaks": [item.get(qn("w:type")) for item in node.iter(qn("w:br"))],
                    "content": any(item.text for item in node.iter(qn("w:t")))
                    or bool(node.xpath(".//w:drawing | .//w:pict | .//w:object | .//w:fldChar | .//w:fldSimple | .//w:hyperlink | .//w:footnoteReference | .//w:endnoteReference | .//w:sdt | .//m:oMath"))
                    or any(not internal_name(item.get(qn("w:name"))) and item.get(qn("w:name")) != "_GoBack"
                           for item in node.iter(qn("w:bookmarkStart")))}
        return None

    def styles(self, names):
        from docx.oxml import OxmlElement
        from docx.text.run import Run
        from .features import character_signature
        from .identity import W
        result = {}
        for name in names:
            if name not in self.word.styles:
                return None
            style = self.word.styles[name]
            paragraph = OxmlElement("w:p")
            properties = OxmlElement("w:pPr")
            reference = OxmlElement("w:pStyle")
            reference.set(W + "val", style.style_id)
            properties.append(reference)
            paragraph.append(properties)
            run = OxmlElement("w:r")
            paragraph.append(run)
            value = self.snapshot(paragraph, "paragraph")
            identifier = self.reader.character_style(self.paragraph(paragraph), Run(run, self.paragraph(paragraph)))
            character = next(item for item in self.reader.target.character_styles if item.style_id == identifier)
            result[name] = [value, character_signature(character), self.character(run)[1]]
        return result

    def story(self, root):
        from docx.oxml import OxmlElement
        from .identity import W
        paragraphs = []
        for node in root.iter(W + "p"):
            clone = deepcopy(node)
            run = OxmlElement("w:r")
            clone.append(run)
            paragraphs.append([self.snapshot(node, "paragraph"), self.character(run)])
        return {"paragraphs": paragraphs, "text": hash_value("".join(root.itertext(W + "t"))),
                "objects": [etree.QName(node).localname for node in root.iter()
                            if node.tag in {W + name for name in ("tbl", "drawing", "fldChar", "fldSimple", "hyperlink")} ]}

    def story_equivalence(self, root):
        """Compare Word's cloned odd/even stories, including current formats."""
        from .identity import W
        from .textboxes import NS
        clone = deepcopy(root)
        for field in clone.iter(W + "fldSimple"):
            if instruction(field).split(" ")[0] in {"PAGE", "NUMPAGES"}:
                texts = list(field.iter(W + "t"))
                for i, text in enumerate(texts):
                    text.text = "<computed page>" if i == 0 else ""
        paragraphs, tables, drawings = [], [], []
        for node in clone.iter(W + "p"):
            runs = []
            for run in node:
                if run.tag == W + "r" and any(text.text for text in run.iter(W + "t")):
                    item = [hash_value(self.character(run)), "".join(run.itertext(W + "t"))]
                    if runs and runs[-1][0] == item[0]:
                        runs[-1][1] += item[1]
                    else:
                        runs.append(item)
            paragraphs.append([self.snapshot(node, "paragraph"), runs])
        for node in clone.iter(W + "tbl"):
            tables.append(self.snapshot(node, "table"))
        for node in clone.iter(W + "drawing"):
            kind = "picture" if next(node.iter("{" + NS["pic"] + "}pic"), None) is not None else "shape"
            drawings.append(self.snapshot(node, kind))
        part = next((part for part in self.word.part.package.parts if getattr(part, "element", None) is root), None)
        images = []
        for node in root.iter("{" + NS["a"] + "}blip"):
            rid = node.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed")
            if part is not None and rid in part.related_parts:
                images.append(sha256(part.related_parts[rid].blob).hexdigest())
        return {"content": self.story(clone), "paragraphs": paragraphs, "tables": tables, "drawings": drawings, "images": images}
