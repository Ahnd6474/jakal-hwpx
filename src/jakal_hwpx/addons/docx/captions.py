"""Editable native captions owned by their current table, picture, or shape."""
from __future__ import annotations

from copy import copy
from lxml import etree


def extract(section, node, block):
    from ...namespaces import NS
    from ..._hancom_hwpx_read import _extract_hwpx_nested_paragraph_blocks
    caption = node.find("hp:caption", NS)
    if caption is None:
        return block
    sublist = caption.find("hp:subList", NS)
    block._hwpx_caption_properties = {"attributes": dict(caption.attrib), "sublist": dict(sublist.attrib)}
    block._caption_blocks = [item for index, paragraph in enumerate(sublist.findall("hp:p", NS))
        for item in _extract_hwpx_nested_paragraph_blocks(section, paragraph, index)]
    return block


def capture(capture, node, block):
    from .identity import ID
    block._native_export_identity = node.get(ID)
    if hasattr(block, "_hwpx_caption_properties"):
        capture.records[node.get(ID)]["values"]["caption"] = block._hwpx_caption_properties


def restore(restore, node, block):
    from .identity import ID
    block._native_object_identity = node.get(ID)
    record = restore.records.get(node.get(ID), {})
    if record.get("values", {}).get("caption"):
        block._hwpx_caption_properties = record["values"]["caption"]


def write_word(writer, container, block):
    values = getattr(block, "_caption_blocks", [])
    if not values:
        return
    projected = []
    for value in values:
        item = copy(value)
        item._native_caption_owner = block._native_export_identity
        projected.append(item)
    writer.blocks(container, projected, nested=True)


def attach(target):
    from .features import children
    def visit(values):
        for block in list(values):
            for nested in children(block):
                visit(nested)
        owners = {getattr(block, "_native_object_identity", None): block for block in values}
        for block in list(values):
            owner = owners.get(getattr(block, "_native_caption_owner", None))
            if owner is not None and owner is not block and getattr(block, "_native_caption_owner", None):
                if not hasattr(owner, "_caption_blocks"):
                    owner._caption_blocks = []
                owner._caption_blocks.append(block)
                values.remove(block)
    for section in target.sections:
        visit(section.blocks)
        for story in section.header_footer_blocks:
            visit(story.nested_blocks)


def write_hwpx(document, wrapper, block):
    from ...namespaces import NS, qname
    from ..._hancom_hwpx_write import _build_hwpx_nested_sublist
    values = getattr(block, "_caption_blocks", [])
    if not values:
        return
    properties = getattr(block, "_hwpx_caption_properties", {"attributes": {"side": "BOTTOM", "fullSz": "0", "width": "8504", "gap": "141", "lastWidth": "0"}, "sublist": {}})
    caption = etree.Element(qname("hp", "caption"), **properties["attributes"])
    sublist = _build_hwpx_nested_sublist(document, values, vertical_align="TOP")
    sublist.attrib.update(properties["sublist"])
    caption.append(sublist)
    existing = wrapper.element.find("hp:caption", NS)
    if existing is not None:
        wrapper.element.remove(existing)
    insertion = next((i for i, child in enumerate(wrapper.element) if etree.QName(child).localname in {"inMargin", "tr", "shapeComment"}), len(wrapper.element))
    wrapper.element.insert(insertion, caption)
