"""Property-only HWPX records attached to the real, editable Word objects.

No source package, body XML, text, image data or old equation operands are saved.
Formatting is restored only while the projected Word properties still match.
"""
from __future__ import annotations

from dataclasses import fields
from hashlib import sha256
import base64
import json
import zlib

from lxml import etree

from ..._hancom_models import CharacterStyle, ParagraphStyle, Paragraph, StyleDefinition

NS = "urn:jakal-hwpx:native-properties:1"
PART = "/customXml/jakal-hwpx-properties.xml"
MAX_RECORD_BYTES = 64 * 1024 * 1024


def record_text(root):
    payload = (root.text or "{}").encode("utf-8")
    if root.get("encoding") == "zlib-base64":
        try:
            decoder = zlib.decompressobj()
            payload = decoder.decompress(base64.b64decode(payload, validate=True), MAX_RECORD_BYTES + 1)
            if len(payload) > MAX_RECORD_BYTES or decoder.unconsumed_tail or not decoder.eof or decoder.unused_data:
                raise ValueError("Native HWPX property record exceeds its size limit or is incomplete.")
        except (zlib.error, ValueError) as error:
            raise ValueError("Invalid compressed native HWPX property record.") from error
    elif root.get("encoding") is not None:
        raise ValueError("Unsupported native HWPX property record encoding.")
    if len(payload) > MAX_RECORD_BYTES:
        raise ValueError("Native HWPX property record exceeds its size limit.")
    return payload


def set_record_text(root, payload):
    if len(payload) > MAX_RECORD_BYTES:
        raise ValueError("Native HWPX property record exceeds its size limit.")
    root.attrib.pop("encoding", None)
    if len(payload) > 1024 * 1024:
        root.set("encoding", "zlib-base64")
        root.text = base64.b64encode(zlib.compress(payload)).decode("ascii")
    else:
        root.text = payload.decode("utf-8")


def record_data(root):
    return decode(json.loads(record_text(root)))


def find_part(word):
    for part in word.part.package.parts:
        if not str(part.partname).startswith("/customXml/") or not str(part.partname).endswith(".xml"):
            continue
        try:
            root = etree.fromstring(part.blob, parser=etree.XMLParser(resolve_entities=False, no_network=True))
        except etree.XMLSyntaxError:
            if str(part.partname) == PART:
                raise ValueError("Invalid native HWPX property record.") from None
            continue
        if root.tag == "{" + NS + "}properties":
            return part
    return None


def encode(value):
    if isinstance(value, bytes):
        return {"bytes": base64.b64encode(value).decode("ascii")}
    if isinstance(value, dict):
        return {"map": [[encode(k), encode(v)] for k, v in value.items()]}
    if isinstance(value, tuple):
        return {"tuple": [encode(item) for item in value]}
    if isinstance(value, list):
        return [encode(item) for item in value]
    return value


def decode(value):
    if isinstance(value, dict):
        if "tuple" in value:
            return tuple(decode(item) for item in value["tuple"])
        if "bytes" in value:
            return base64.b64decode(value["bytes"], validate=True)
        return {tuple(key) if isinstance(key := decode(k), list) else key: decode(v) for k, v in value["map"]}
    if isinstance(value, list):
        return [decode(item) for item in value]
    return value


def properties(value, *, exclude=()):
    return {item.name: getattr(value, item.name) for item in fields(value) if item.name not in exclude}


def _style_key(value):
    value = {key: item for key, item in value.items() if key != "style_id"}
    if value.get("native_hwpx_xml"):
        node = etree.fromstring(value["native_hwpx_xml"])
        node.attrib.pop("id", None)
        value["native_hwpx_xml"] = etree.tostring(node, method="c14n", exclusive=True)
    return value


def _paragraph_context(node, paragraph):
    from .identity import W
    if paragraph is not None and next(node.iterancestors(W + "p"), None) is None:
        from copy import deepcopy
        from docx.oxml import OxmlElement
        context = OxmlElement("w:p")
        context.attrib.update(paragraph.attrib)
        if paragraph.pPr is not None:
            context.append(deepcopy(paragraph.pPr))
        node = deepcopy(node)
        context.append(node)
    return node


def digest(nodes):
    return sha256(b"".join(etree.tostring(node, method="c14n", exclusive=True) for node in nodes if node is not None)).hexdigest()


def formatting(node):
    """Hash formatting/geometry, never the current visible content."""
    from docx.oxml.ns import qn
    name = etree.QName(node).localname
    if name == "tbl":
        return digest(node.xpath("./w:tblPr | ./w:tblGrid | ./w:tr/w:trPr | ./w:tr/w:tc/w:tcPr"))
    if name == "sectPr":
        return digest([child for child in node if etree.QName(child).localname not in {"headerReference", "footerReference"}])
    if name == "oMath":
        return digest([child for child in node.iter() if etree.QName(child).localname.endswith("Pr")])
    if name == "drawing":
        from copy import deepcopy
        projected = deepcopy(node)
        for content in projected.iter(qn("w:txbxContent")):
            content.clear()
        return digest([projected])
    if name == "fldSimple":
        return sha256(json.dumps(sorted(node.attrib.items())).encode()).hexdigest()
    return digest([node.find(qn("w:" + {"p": "pPr", "r": "rPr"}.get(name, "not-a-property")))])


def paragraph_signature(node):
    """Guard native empty glyph positions against text or inline format edits."""
    from .identity import NS as identity_ns, W, private_ids
    anchors = private_ids(node)

    def value(element):
        if element.tag in {W + "bookmarkStart", W + "bookmarkEnd"} and element.get(W + "id") in anchors:
            return None
        attrs = sorted((key, item) for key, item in element.attrib.items()
                       if etree.QName(key).namespace != identity_ns
                       and etree.QName(key).localname not in {"paraId", "textId"}
                       and not etree.QName(key).localname.startswith("rsid"))
        return [element.tag, attrs, element.text or "", [item for child in element if (item := value(child)) is not None]]

    return sha256(json.dumps(value(node), ensure_ascii=True).encode("utf-8")).hexdigest()


class Capture:
    def __init__(self, source):
        self.source = source
        self.records: dict[str, dict] = {}
        self.style_names: list[str] | None = None
        resources = getattr(source, "_word_resources", {})
        self.enabled = source.source_format == "hwpx" and (not resources or resources.get("native_hwpx_origin", False))

    def named_properties(self, named):
        character = next((item for item in self.source.character_styles if item.style_id == named.char_pr_id), None)
        paragraph = next((item for item in self.source.paragraph_styles if item.style_id == named.para_pr_id), None)
        return {"style": properties(named), "character": properties(character) if character else None,
                "paragraph": properties(paragraph) if paragraph else None}

    def add(self, node, kind, values):
        if self.enabled:
            from .identity import identify
            identifier = identify(node)
            self.records[identifier] = {"kind": kind, "format": formatting(node), "values": values}

    def paragraph(self, node, block, style):
        if self.enabled and style is not None:
            character = next((item for item in self.source.character_styles if item.style_id == block.char_pr_id), None)
            named = next((item for item in self.source.style_definitions if item.style_id == block.style_id), None)
            self.add(node, "paragraph", {"style": properties(style),
                "character": properties(character) if character else None,
                "named": self.named_properties(named) if named else None,
                "attributes": getattr(block, "_hwpx_paragraph_attributes", {}),
                "story_hosts": getattr(block, "_hwpx_story_hosts", getattr(block, "_word_extra", {}).get("native_story_hosts", [])),
                "column_definitions": getattr(block, "_hwpx_column_definitions", getattr(block, "_word_extra", {}).get("native_column_definitions", [])),
                "column_characters": getattr(block, "_hwpx_column_characters", getattr(block, "_word_extra", {}).get("native_column_characters", [])),
                "page_controls": getattr(block, "_hwpx_page_controls", getattr(block, "_word_extra", {}).get("native_page_controls", [])),
                "caption_owner": getattr(block, "_native_caption_owner", None),
                "positions": {key: getattr(block, key) for key in ("source_paragraph_index", "nested_paragraph_index") if hasattr(block, key)}})
            empty = getattr(block, "_hwpx_empty_runs", getattr(block, "_word_extra", {}).get("native_empty_runs"))
            if empty is not None:
                from .identity import ID
                characters = {item.style_id: item for item in self.source.character_styles}
                self.records[node.get(ID)]["values"]["empty_runs"] = {
                    "text_hash": empty["text_hash"],
                    "runs": [dict(item, character=properties(characters[item["character"]])) for item in empty["runs"]],
                }

    def character(self, node, style):
        if self.enabled:
            self.add(node, "character", properties(style))

    def equation(self, node, block):
        if self.enabled:
            character = next((item for item in self.source.character_styles if item.style_id == getattr(block, "_hwpx_char_pr_id", None)), None)
            self.add(node, "equation", {"properties": properties(block, exclude=("script",)),
                "character": properties(character) if character else None,
                "baseline": getattr(block, "_hwpx_equation_baseline", None),
                "content_signature": paragraph_signature(node),
                "content_hash": sha256("".join(node.itertext("{http://schemas.openxmlformats.org/officeDocument/2006/math}t")).encode("utf-8")).hexdigest()})

    def table(self, node, block):
        if not self.enabled:
            return
        anchor = getattr(block, "_hwpx_anchor_paragraph", None)
        para = next((item for item in self.source.paragraph_styles if anchor is not None and item.style_id == anchor.para_pr_id), None)
        char = next((item for item in self.source.character_styles if anchor is not None and item.style_id == anchor.char_pr_id), None)
        named = next((item for item in self.source.style_definitions if anchor is not None and item.style_id == anchor.style_id), None)
        self.add(node, "table", {"properties": properties(block, exclude=("cell_texts",)),
            "anchor": {"paragraph": properties(para) if para else None, "character": properties(char) if char else None,
                       "columns": getattr(anchor, "_hwpx_column_definitions", []),
                       "column_characters": getattr(anchor, "_hwpx_column_characters", []),
                       "page_controls": getattr(anchor, "_hwpx_page_controls", []),
                       "story_hosts": getattr(anchor, "_hwpx_story_hosts", []),
                       "empty_runs": getattr(anchor, "_hwpx_empty_runs", None),
                       "named": self.named_properties(named) if named else None},
            "geometry": getattr(block, "_hwpx_table_properties", {}),
            "cell_positions": getattr(block, "_native_word_cell_positions", {}),
            "positions": {key: getattr(block, key) for key in ("source_paragraph_index", "nested_paragraph_index") if hasattr(block, key)}})
        from .captions import capture
        capture(self, node, block)

    def shape(self, node, block):
        values = properties(block, exclude=("text", "nested_blocks", "group_children"))
        if hasattr(block, "_hwpx_group_geometry"):
            values["_hwpx_group_geometry"] = block._hwpx_group_geometry
        if hasattr(block, "_hwpx_graphic_host_character"):
            values["_hwpx_graphic_host_character"] = block._hwpx_graphic_host_character
        self.add(node, "shape", {"properties": values,
                                 "nested": bool(block.nested_blocks)})
        if self.enabled:
            from .captions import capture
            capture(self, node, block)

    def picture(self, node, block):
        values = properties(block, exclude=("name", "data", "extension"))
        for key in ("_native_picture_image_dim", "_native_picture_flip", "_hwpx_group_geometry", "_hwpx_graphic_host_character"):
            if hasattr(block, key):
                values[key] = getattr(block, key)
        self.add(node, "picture", values)
        if self.enabled:
            from .captions import capture
            capture(self, node, block)

    def field(self, node, block):
        self.add(node, "field", properties(block, exclude=("display_text",)))

    def note(self, node, block):
        from ..._hancom_models import AutoNumber
        self.add(node, "note", {"number": block.number,
            "marker": any(isinstance(item, AutoNumber) and item.number_type in {"FOOTNOTE", "ENDNOTE"} for item in block.nested_blocks),
            "reference": block.reference_run_properties, "marker_properties": block.marker_run_properties})
        if self.enabled and block.reference_run_properties is None:
            from .identity import ID
            character = next((item for item in self.source.character_styles if item.style_id == getattr(block, "_hwpx_char_pr_id", None)), None)
            if character is not None:
                self.records[node.get(ID)]["values"]["character"] = properties(character)

    def number(self, node, block):
        character = next((item for item in self.source.character_styles if item.style_id == getattr(block, "_hwpx_char_pr_id", None)), None)
        self.add(node, "number", {"properties": properties(block), "signature": paragraph_signature(node),
            "formats": getattr(block, "_hwpx_number_formats", None), "character": properties(character) if character else None})

    def section(self, node, settings, *, section=None, source=None):
        if self.enabled:
            from .identity import ID
            node.attrib.pop(ID, None)  # add_section clones the preceding sectPr.
            values = properties(settings)
            values["_hwpx_column_definition_present"] = getattr(settings, "_hwpx_column_definition_present", True)
            if hasattr(settings, "_hwpx_section_attributes"):
                values["_hwpx_section_attributes"] = settings._hwpx_section_attributes
            if hasattr(settings, "_hwpx_section_run_character"):
                values["_hwpx_section_run_character"] = settings._hwpx_section_run_character
            absent = []
            for kind in ("header", "footer"):
                for variant, prefix, types in (("default", "", {"BOTH", "ODD"}), ("even", "even_page_", {"BOTH", "EVEN"}), ("first", "first_page_", {"FIRST"})):
                    if not any(item.kind == kind and item.apply_page_type in types for item in source.header_footer_blocks):
                        story = getattr(section, prefix + kind)
                        absent.append({"kind": kind, "variant": variant, "hash": digest([story._element])})
            values["generated_stories"] = absent
            values["inherited_stories"] = [dict(kind=kind, variant=variant)
                for kind in ("header", "footer")
                for variant, prefix in (("default", ""), ("even", "even_page_"), ("first", "first_page_"))
                if getattr(section, prefix + kind).is_linked_to_previous]
            values["story_positions"] = [dict(kind=item.kind, variant=item.apply_page_type,
                host=getattr(item, "_hwpx_story_key", None),
                native_properties=getattr(item, "_hwpx_story_properties", None),
                master_page=getattr(item, "_hwpx_master_page", None),
                positions={key: getattr(item, key) for key in ("source_paragraph_index", "source_order") if hasattr(item, key)})
                for item in source.header_footer_blocks]
            if hasattr(source, "_native_story_transition"):
                values["story_transition"] = source._native_story_transition
                values["columns"] = source._native_original_columns
                values["visibility"] = source._native_original_visibility
            self.add(node, "section", values)

    def save(self, word):
        if not self.enabled or not self.records:
            return
        from docx.opc.part import Part
        from docx.opc.packuri import PackURI
        from docx.opc.constants import RELATIONSHIP_TYPE as RT
        from .identity import ID, W, stamp, story_roots
        stamp(word, include_runs=True)
        from .native_semantics import Semantics, hash_value
        semantics = Semantics(word)
        for _, element in story_roots(word):
            for node in element.iter():
                record = self.records.get(node.get(ID))
                if record is not None:
                    record["word_semantics"] = hash_value(semantics.snapshot(node, record["kind"]))
                    if record["kind"] == "paragraph" and "empty_runs" in record["values"]:
                        plain = semantics.host_content(node)
                        if plain is not None:
                            record["values"]["empty_semantics"] = hash_value(plain)
                    if record["kind"] in {"character", "number"}:
                        paragraph = next(node.iterancestors(W + "p"), None)
                        record["paragraph"] = paragraph.get(ID) if paragraph is not None else None
                        if record["kind"] == "character":
                            record["text_hash"] = hash_value("".join(node.itertext(W + "t")))
                            record["run_style"] = semantics.run_style(node)
                    if record["kind"] == "equation":
                        from .equations import expression_semantics
                        record["values"]["expression_semantics"] = hash_value(expression_semantics(node))
                    if record["kind"] == "section":
                        section = next(section for section in word.sections if section._sectPr is node)
                        for absent in [*record["values"].get("generated_stories", []), *record["values"].get("inherited_stories", [])]:
                            prefix = {"default": "", "even": "even_page_", "first": "first_page_"}[absent["variant"]]
                            absent["semantic_hash"] = hash_value(semantics.story(getattr(section, prefix + absent["kind"])._element))
        for part in word.part.package.parts:
            element = getattr(part, "element", None)
            if element is not None:
                for paragraph in element.iter(W + "p"):
                    record = self.records.get(paragraph.get(ID), {})
                    if "empty_runs" in record.get("values", {}):
                        record["values"]["empty_signature"] = paragraph_signature(paragraph)
        root = etree.Element("{" + NS + "}properties")
        names = self.style_names if self.style_names is not None else [name for name in {item.name for item in self.source.style_definitions}
                                                                       if name in word.styles and word.styles[name].type == 1]
        payload = json.dumps(encode({"records": self.records, "styles_hash": digest([word.styles.element]),
            "word_styles": semantics.styles(names),
            "native_style_catalog": [properties(item) for collection in (self.source.character_styles, self.source.paragraph_styles)
                                     for item in collection if item.native_hwpx_xml is not None],
            "named_catalog": [self.named_properties(item) for item in self.source.style_definitions],
            "defaults": {kind: properties(next(item for item in collection if item.style_id == "0"))
                         for kind, collection in (("character", self.source.character_styles), ("paragraph", self.source.paragraph_styles), ("named", self.source.style_definitions))
                         if any(item.style_id == "0" for item in collection)},
            "version": getattr(self.source, "_hwpx_version_attributes", {}),
            "application_settings": getattr(self.source, "_hwpx_application_settings", []),
            "resources": getattr(self.source, "_hwpx_ref_resources", [])}), ensure_ascii=True).encode("utf-8")
        set_record_text(root, payload)
        part = Part(PackURI(PART), "application/xml", etree.tostring(root), word.part.package)
        word.part.relate_to(part, RT.CUSTOM_XML)


class Restore:
    def __init__(self, word, target):
        self.target = target
        self.records: dict[str, dict] = {}
        self.styles: dict[tuple[str, str], str] = {}
        self.named_map: dict[str, str] = {}
        self.named_catalog: list[dict] = []
        self.fallback_index: dict[tuple, list[dict]] = {}
        self.fallback_keys: dict[int, str] = {}
        from .native_semantics import Semantics
        self.semantics = Semantics(word)
        native_part = find_part(word)
        for part in word.part.package.parts:
            if part is not native_part:
                continue
            root = etree.fromstring(part.blob, parser=etree.XMLParser(resolve_entities=False, no_network=True))
            if root.tag != "{" + NS + "}properties":
                raise ValueError("Invalid native HWPX property record.")
            data = record_data(root)
            target._hwpx_version_attributes = data.get("version", {})
            target._hwpx_application_settings = data.get("application_settings", [])
            compatible = data.get("word_styles") is not None and data["word_styles"] == self.semantics.styles(data["word_styles"])
            if data.get("styles_hash") == digest([word.styles.element]) or compatible:
                self.records = data["records"]
                for record in self.records.values():
                    if record.get("kind") in {"character", "number"}:
                        self.fallback_index.setdefault((record["kind"], record.get("paragraph"), record.get("word_semantics")), []).append(record)
                self.named_catalog = data.get("named_catalog", [])
                target._hwpx_ref_resources = data.get("resources", [])
                for kind, value in data.get("defaults", {}).items():
                    cls = {"character": CharacterStyle, "paragraph": ParagraphStyle, "named": StyleDefinition}[kind]
                    collection = {"character": target.character_styles, "paragraph": target.paragraph_styles, "named": target.style_definitions}[kind]
                    collection[:] = [item for item in collection if item.style_id != "0"]
                    collection.append(cls(**value))
                    if kind != "named":
                        self.styles[kind, json.dumps(encode(value), sort_keys=True)] = "0"
                    else:
                        self.named_map["0"] = "0"
                # Reserve native IDs before Word's projected template styles
                # can occupy them. Hancom resolves these catalogs by ordinal
                # position as well as ID; later pruning must not leave holes.
                self._reserving_native_ids = True

                def reserve(value):
                    if isinstance(value, dict):
                        if "native_hwpx_xml" in value and "style_id" in value:
                            self.style("character" if "text_color" in value else "paragraph", value)
                        else:
                            for item in value.values():
                                reserve(item)
                    elif isinstance(value, list):
                        for item in value:
                            reserve(item)

                reserve(data.get("native_style_catalog", []))
                reserve(self.named_catalog)
                reserve(self.records)
                for value in self.named_catalog:
                    self.named(value)
                self._reserving_native_ids = False
            else:
                target.import_warnings.append("Word styles changed; native HWPX property fallbacks were discarded to preserve the current Word formatting.")

    def get(self, node, kind):
        if not self.records:
            return None
        from .identity import ID
        record = self.records.get(node.get(ID), {})
        if kind == "math_separator" and record.get("kind") != kind and self.semantics.run_style(node) == "HWPX math boundary":
            from .native_semantics import hash_value
            current = hash_value(self.semantics.snapshot(node, kind))
            if any(value.get("kind") == kind and value.get("word_semantics") == current for value in self.records.values()):
                return {}
        if record.get("kind") != kind and kind in {"character", "number"}:
            # Word merges/splits field-result runs. The paragraph anchor and
            # effective formatting can still identify one native style without
            # depending on the original text or restoring any old content.
            from .identity import W
            from .native_semantics import hash_value
            paragraph = next(node.iterancestors(W + "p"), None)
            anchor = paragraph.get(ID) if paragraph is not None else None
            current = hash_value(self.semantics.snapshot(node, kind))
            candidates = self.fallback_index.get((kind, anchor, current), []) if anchor is not None else []
            if kind == "character":
                run_style = self.semantics.run_style(node)
                styled = [value for value in candidates if run_style is not None and value.get("run_style") == run_style]
                if styled:
                    candidates = styled
            exact = [value for value in candidates if kind == "character" and value.get("text_hash") == hash_value("".join(node.itertext(W + "t")))]
            if exact:
                candidates = exact
            def key(value):
                if id(value) in self.fallback_keys:
                    return self.fallback_keys[id(value)]
                values = value["values"]
                if kind == "character":
                    values = _style_key(values)
                else:
                    values = {key: item for key, item in values.items() if key != "signature"}
                    if values.get("character"):
                        values["character"] = _style_key(values["character"])
                result = json.dumps(encode(values), sort_keys=True)
                self.fallback_keys[id(value)] = result
                return result
            unique = {key(value): value for value in candidates}
            if len(unique) == 1:
                return next(iter(unique.values()))["values"]
        if record.get("kind") == kind:
            from .native_semantics import hash_value
            if record.get("word_semantics") is not None:
                matches = record["word_semantics"] == hash_value(self.semantics.snapshot(node, kind))
            else:
                matches = record.get("format") == formatting(node)
            if matches:
                return record["values"]
        return None

    def style(self, kind, value):
        key = kind, json.dumps(encode(value), sort_keys=True)
        if key not in self.styles:
            collection = self.target.character_styles if kind == "character" else self.target.paragraph_styles
            identifier = str(max([int(item.style_id) for item in collection if str(item.style_id).isdigit()] or [0]) + 1)
            if getattr(self, "_reserving_native_ids", False) and not any(item.style_id == value["style_id"] for item in collection):
                identifier = value["style_id"]
            value = dict(value, style_id=identifier)
            if value.get("native_hwpx_xml"):
                node = etree.fromstring(value["native_hwpx_xml"])
                node.set("id", identifier)
                value["native_hwpx_xml"] = etree.tostring(node)
            collection.append((CharacterStyle if kind == "character" else ParagraphStyle)(**value))
            self.styles[key] = identifier
        return self.styles[key]

    def character(self, node, paragraph=None):
        # Folded complex-field results are detached from their paragraph.
        node = _paragraph_context(node, paragraph)
        value = self.get(node, "character")
        return self.style("character", value) if value is not None else None

    def named(self, value):
        original_id = value["style"]["style_id"]
        if original_id in self.named_map:
            return self.named_map[original_id]
        value = next((item for item in self.named_catalog if item["style"]["style_id"] == original_id), value)
        key = "named", json.dumps(encode(value), sort_keys=True)
        if key not in self.styles:
            collection = self.target.style_definitions
            identifier = str(max([int(item.style_id) for item in collection if str(item.style_id).isdigit()] or [0]) + 1)
            if getattr(self, "_reserving_native_ids", False) and not any(item.style_id == original_id for item in collection):
                identifier = original_id
            record = dict(value["style"], style_id=identifier, next_style_id=identifier,
                para_pr_id=self.style("paragraph", value["paragraph"]) if value.get("paragraph") else None,
                char_pr_id=self.style("character", value["character"]) if value.get("character") else None)
            collection.append(StyleDefinition(**record))
            self.styles[key] = identifier
            self.named_map[original_id] = identifier
        return self.styles[key]

    def finish(self):
        from .stories import merge_sections
        merge_sections(self.target)
        from .captions import attach
        attach(self.target)
        for value in self.named_catalog:
            self.named(value)
        for value in self.named_catalog:
            style = next(item for item in self.target.style_definitions if item.style_id == self.named_map[value["style"]["style_id"]])
            style.para_pr_id = self.style("paragraph", value["paragraph"]) if value.get("paragraph") else None
            style.char_pr_id = self.style("character", value["character"]) if value.get("character") else None
            style.next_style_id = self.named_map.get(value["style"].get("next_style_id"), style.style_id)
        if not self.records:
            return
        # Native group numbers join inline objects split by Word's block model.
        # Order the groups by their current Word positions, including inserted
        # paragraphs and edited tables, rather than sorting by old source IDs.
        from .features import children

        def order(values, attribute):
            previous, rank, native_positions = object(), -1, {}
            for block in values:
                if hasattr(block, "_native_source_group"):
                    key = ("native", block._native_source_group, getattr(block, "_word_segment", 0))
                else:
                    key = ("word", getattr(block, attribute, None), getattr(block, "_docx_source_path", None))
                if key != previous:
                    rank += 1
                    previous = key
                setattr(block, attribute, rank)
                if key[0] == "native":
                    native_positions.setdefault(key[1], rank)
                for nested in children(block):
                    order(nested, "nested_paragraph_index")
            return native_positions

        for section in self.target.sections:
            positions = order(section.blocks, "source_paragraph_index")
            for story in section.header_footer_blocks:
                if hasattr(story, "_native_story_position"):
                    story.source_paragraph_index = positions.get(story._native_story_position, 0)
                order(story.nested_blocks, "nested_paragraph_index")
        # Word's template styles are projected while reading, even when every
        # visible run was restored to a native style. Do not materialize unused
        # theme fonts: ID 0 may intentionally be unresolved in the source.
        used_named = set(self.named_map.values())
        used_characters = {"0"}
        used_paragraphs = {"0"}

        def visit(value):
            if isinstance(value, dict):
                for item in value.values():
                    visit(item)
            elif isinstance(value, (tuple, list)):
                for item in value:
                    visit(item)
            elif hasattr(value, "__dataclass_fields__"):
                if getattr(value, "style_id", None) is not None:
                    used_named.add(value.style_id)
                if getattr(value, "para_pr_id", None) is not None:
                    used_paragraphs.add(value.para_pr_id)
                for key in ("char_pr_id", "_docx_char_pr_id", "_hwpx_char_pr_id"):
                    if getattr(value, key, None) is not None:
                        used_characters.add(getattr(value, key))
                for key, item in vars(value).items():
                    if key == "_docx_runs":
                        used_characters.update(identifier for _, identifier in item)
                    elif key != "_word_extra":
                        visit(item)

        visit(self.target.sections)
        self.target.style_definitions[:] = [item for item in self.target.style_definitions if item.style_id in used_named]
        used_characters.update(item.char_pr_id for item in self.target.style_definitions)
        used_paragraphs.update(item.para_pr_id for item in self.target.style_definitions)
        self.target.character_styles[:] = [item for item in self.target.character_styles
            if item.style_id in used_characters or item.native_hwpx_xml is not None]
        self.target.paragraph_styles[:] = [item for item in self.target.paragraph_styles
            if item.style_id in used_paragraphs or item.native_hwpx_xml is not None]
        # Hancom resolves these lists by ordinal as well as the written ID.
        # Record traversal order differs after Word merges/splits runs.
        for collection in (self.target.character_styles, self.target.paragraph_styles, self.target.style_definitions):
            from copy import deepcopy
            numbered = {int(item.style_id): item for item in collection if str(item.style_id).isdigit()}
            if numbered and max(numbered) < 65536:
                for identifier in range(max(numbered) + 1):
                    if identifier in numbered:
                        continue
                    placeholder = deepcopy(numbered.get(0, next(iter(numbered.values()))))
                    placeholder.style_id = str(identifier)
                    if isinstance(placeholder, StyleDefinition):
                        placeholder.name = "Reserved native style " + str(identifier)
                    collection.append(placeholder)
            collection.sort(key=lambda item: (not str(item.style_id).isdigit(),
                                              int(item.style_id) if str(item.style_id).isdigit() else str(item.style_id)))

    def equation(self, node, block):
        value = self.get(node, "equation")
        if value is not None:
            current = sha256("".join(node.itertext("{http://schemas.openxmlformats.org/officeDocument/2006/math}t")).encode("utf-8")).hexdigest()
            from .native_semantics import hash_value
            from .equations import omml_to_hwp, expression_semantics
            unchanged = (hash_value(expression_semantics(node)) == value["expression_semantics"] if "expression_semantics" in value else
                         hash_value(omml_to_hwp(node)) == value["expression"] if "expression" in value else
                         paragraph_signature(node) == value["content_signature"] if "content_signature" in value
                         else current == value["content_hash"])
            if unchanged and "baseline" in value:
                setattr(block, "_hwpx_equation_baseline", value["baseline"])
            if value.get("character"):
                setattr(block, "_hwpx_char_pr_id", self.style("character", value["character"]))
            for key, item in value["properties"].items():
                if unchanged or key not in {"width", "height", "shape_comment"}:
                    setattr(block, key, item)

    def shape(self, node, block):
        from .captions import restore
        restore(self, node, block)
        value = self.get(node, "shape")
        if value is not None:
            for key, item in value["properties"].items():
                setattr(block, key, item)
            if not value["nested"]:
                block.nested_blocks = []

    def picture(self, node, block):
        from .captions import restore
        restore(self, node, block)
        value = self.get(node, "picture")
        if value is not None:
            for key, item in value.items():
                if key != "caption":
                    setattr(block, key, item)

    def field(self, node, block):
        value = self.get(node, "field")
        if value is not None:
            for key, item in value.items():
                setattr(block, key, item)

    def note(self, node, block):
        from ..._hancom_models import AutoNumber
        value = self.get(node, "note")
        if value is None and node.getparent() is not None:
            # Earlier property records were attached to the reference run.
            value = self.get(node.getparent(), "note")
        if value is not None:
            block.number = value["number"]
            block.reference_run_properties = value["reference"]
            block.marker_run_properties = value["marker_properties"]
            if value.get("character"):
                setattr(block, "_docx_char_pr_id", self.style("character", value["character"]))
            if not value["marker"]:
                block.nested_blocks[:] = [item for item in block.nested_blocks if not isinstance(item, AutoNumber)]

    def number(self, node, paragraph=None):
        from ..._hancom_models import AutoNumber
        from .identity import ID, W
        if not self.records or node.tag != W + "fldSimple" and self.records.get(node.get(ID), {}).get("kind") != "number":
            return None
        node = _paragraph_context(node, paragraph)
        value = self.get(node, "number")
        if value is not None:
            record = self.records.get(node.get(ID), {})
            if record.get("kind") == "number" and "word_semantics" not in record and value["signature"] != paragraph_signature(node):
                return None
            result = AutoNumber(**value["properties"])
            if value.get("formats") is not None:
                setattr(result, "_hwpx_number_formats", value["formats"])
            if value.get("character"):
                setattr(result, "_docx_char_pr_id", self.style("character", value["character"]))
            if result.kind == "autoNum":
                cached = "".join(node.itertext(W + "t")).strip()
                if cached.isdigit():
                    result.number = cached
            return result
        return None

    def paragraph(self, node, blocks):
        from .identity import ID
        record = self.records.get(node.get(ID), {})
        if record.get("kind") == "paragraph":
            for block in blocks:
                if record["values"].get("caption_owner"):
                    block._native_caption_owner = record["values"]["caption_owner"]
                hosts = record["values"].get("story_hosts")
                if hosts:
                    block._hwpx_story_hosts = hosts
                    block._word_extra = dict(getattr(block, "_word_extra", {}), native_story_hosts=hosts)
            positions = record["values"].get("positions", {})
            group = positions.get("nested_paragraph_index", positions.get("source_paragraph_index"))
            if group is not None:
                for block in blocks:
                    setattr(block, "_native_source_group", group)
        value = self.get(node, "paragraph")
        if value is None:
            return
        identifier = self.style("paragraph", value["style"])
        empty = value.get("empty_runs")
        from .native_semantics import hash_value
        valid_empty = (value["empty_semantics"] == hash_value(self.semantics.host_content(node)) if "empty_semantics" in value
                       else value.get("empty_signature") == paragraph_signature(node))
        if empty is not None and valid_empty:
            empty = {"text_hash": empty["text_hash"],
                     "runs": [dict(item, character=self.style("character", item["character"])) for item in empty["runs"]]}
        else:
            empty = None
        for block in blocks:
            if value.get("column_definitions"):
                columns = [raw.decode("utf-8") if isinstance(raw, bytes) else raw for raw in value["column_definitions"]]
                block._hwpx_column_definitions = columns
                block._word_extra = dict(getattr(block, "_word_extra", {}), native_column_definitions=columns)
                if value.get("column_characters"):
                    block._hwpx_column_characters = value["column_characters"]
                    block._word_extra["native_column_characters"] = value["column_characters"]
            if value.get("story_hosts"):
                block._hwpx_story_hosts = value["story_hosts"]
                block._word_extra = dict(getattr(block, "_word_extra", {}), native_story_hosts=value["story_hosts"])
            if value.get("page_controls"):
                block._hwpx_page_controls = value["page_controls"]
                block._word_extra = dict(getattr(block, "_word_extra", {}), native_page_controls=value["page_controls"])
            if hasattr(block, "para_pr_id"):
                block.para_pr_id = identifier
                if value.get("named"):
                    block.style_id = self.named(value["named"])
            if isinstance(block, Paragraph) and not block.text and value.get("character"):
                block.char_pr_id = self.style("character", value["character"])
            for key, item in value["positions"].items():
                setattr(block, key, item)
            setattr(block, "_hwpx_paragraph_attributes", {**value["attributes"], **getattr(block, "_hwpx_paragraph_attributes", {})})
            if isinstance(block, Paragraph) and empty is not None:
                extra = dict(getattr(block, "_word_extra", {}), native_empty_runs=empty)
                setattr(block, "_word_extra", extra)

    def table(self, node, block):
        from .identity import ID
        from .captions import restore
        restore(self, node, block)
        record = self.records.get(node.get(ID), {})
        if record.get("kind") == "table":
            positions = record["values"].get("positions", {})
            group = positions.get("nested_paragraph_index", positions.get("source_paragraph_index"))
            if group is not None:
                setattr(block, "_native_source_group", group)
        value = self.get(node, "table")
        if value is None:
            return
        cells = value.get("cell_positions", {})
        if cells:
            rows, cols = value["properties"]["rows"], value["properties"]["cols"]
            texts = [["" for _ in range(cols)] for _ in range(rows)]
            for (row, col), (native_row, native_col) in cells.items():
                if row < len(block.cell_texts) and col < len(block.cell_texts[row]):
                    texts[native_row][native_col] = block.cell_texts[row][col]
            block.cell_texts = texts
            block._docx_cell_content = {cells.get(key, key): item for key, item in getattr(block, "_docx_cell_content", {}).items()}
        for key, item in value["properties"].items():
            setattr(block, key, item)
        for key, item in value["positions"].items():
            setattr(block, key, item)
        setattr(block, "_hwpx_table_properties", value["geometry"])
        anchor = value.get("anchor", {})
        if anchor.get("paragraph"):
            paragraph = Paragraph("", para_pr_id=self.style("paragraph", anchor["paragraph"]),
                char_pr_id=self.style("character", anchor["character"]) if anchor.get("character") else None)
            if anchor.get("columns"):
                paragraph._hwpx_column_definitions = anchor["columns"]
                paragraph._hwpx_column_characters = anchor.get("column_characters", [])
            if anchor.get("story_hosts"):
                paragraph._hwpx_story_hosts = anchor["story_hosts"]
            if anchor.get("page_controls"):
                paragraph._hwpx_page_controls = anchor["page_controls"]
            if anchor.get("empty_runs") is not None:
                paragraph._hwpx_empty_runs = anchor["empty_runs"]
            if anchor.get("named"):
                named = anchor["named"]
                if "style" not in named:
                    named = {"style": named, "paragraph": anchor["paragraph"], "character": anchor.get("character")}
                paragraph.style_id = self.named(named)
            setattr(block, "_hwpx_anchor_paragraph", paragraph)

    def section(self, node, settings, *, section=None, source=None):
        value = self.get(node, "section")
        if value is not None:
            if value.get("story_transition") is not None:
                from .native_semantics import hash_value
                sections = list(self.semantics.word.sections)
                index = next(index for index, item in enumerate(sections) if item._sectPr is node)
                for record in [*value.get("generated_stories", []), *value.get("inherited_stories", [])]:
                    prefix = {"default": "", "even": "even_page_", "first": "first_page_"}[record["variant"]]
                    story = getattr(source, prefix + record["kind"])
                    if story.is_linked_to_previous:
                        continue
                    previous = next((getattr(item, prefix + record["kind"]) for item in reversed(sections[:index])
                                     if not getattr(item, prefix + record["kind"]).is_linked_to_previous), None)
                    shared = previous is not None and story.part is previous.part
                    if (not shared and record.get("semantic_hash") is not None
                            and hash_value(self.semantics.story(story._element)) != record["semantic_hash"]):
                        self.target.import_warnings.append("Word header/footer inheritance changed; its current section and stories were kept instead of merging the native transition.")
                        return
            for key, item in value.items():
                if key not in {"generated_stories", "inherited_stories", "story_positions", "story_transition"}:
                    setattr(settings, key, item)
            for record in value.get("story_positions", []):
                if record["variant"] == "BOTH":
                    ordinary, even = getattr(source, record["kind"]), getattr(source, "even_page_" + record["kind"])
                    candidates = [story for story in section.header_footer_blocks if story.kind == record["kind"] and story.apply_page_type in {"ODD", "EVEN", "BOTH"}]
                    equivalent = (ordinary.part is even.part or self.semantics.story_equivalence(ordinary._element) == self.semantics.story_equivalence(even._element)) if candidates else False
                    if equivalent:
                        from .features import children
                        def score(block):
                            return int(bool(getattr(block, "_hwpx_table_properties", None) or getattr(block, "_hwpx_group_geometry", None))) + sum(score(item) for nested in children(block) for item in nested)
                        both = max(candidates, key=lambda story: sum(score(item) for item in story.nested_blocks)) if candidates else None
                        if both is not None:
                            both.apply_page_type = "BOTH"
                            section.header_footer_blocks[:] = [story for story in section.header_footer_blocks
                                if story is both or story.kind != record["kind"] or story.apply_page_type not in {"BOTH", "ODD", "EVEN"}]
                for story in section.header_footer_blocks:
                    if story.kind == record["kind"] and story.apply_page_type == record["variant"]:
                        if record.get("host"):
                            story._hwpx_story_key = record["host"]
                        if record.get("native_properties"):
                            story._hwpx_story_properties = record["native_properties"]
                        if record.get("master_page"):
                            story._hwpx_master_page = record["master_page"]
                        for key, item in record["positions"].items():
                            setattr(story, key, item)
                        if "source_paragraph_index" in record["positions"]:
                            setattr(story, "_native_story_position", record["positions"]["source_paragraph_index"])
            transition = value.get("story_transition")
            if transition is not None:
                section._native_story_transition = transition
                own = {(item["kind"], item["variant"]) for item in transition["definitions"]}
                section.header_footer_blocks[:] = [story for story in section.header_footer_blocks if (story.kind, story.apply_page_type) in own]
            for record in value.get("generated_stories", []):
                variant = record["variant"]
                prefix = {"default": "", "even": "even_page_", "first": "first_page_"}[variant]
                from .native_semantics import hash_value
                story = getattr(source, prefix + record["kind"])._element
                unchanged = (hash_value(self.semantics.story(story)) == record["semantic_hash"] if "semantic_hash" in record
                             else digest([story]) == record["hash"])
                if unchanged:
                    types = {"BOTH", "ODD"} if variant == "default" else {"EVEN"} if variant == "even" else {"FIRST"}
                    section.header_footer_blocks[:] = [story for story in section.header_footer_blocks
                        if not (story.kind == record["kind"] and story.apply_page_type in types)]
