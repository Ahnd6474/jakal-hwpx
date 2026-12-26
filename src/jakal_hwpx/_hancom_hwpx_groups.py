"""Native group hierarchy and property-only component geometry.

The property skeleton contains no text paragraphs or image bytes. Children and
text are always rebuilt from the current model, including Word edits.
"""
from __future__ import annotations

from copy import deepcopy
from lxml import etree

from .namespaces import NS, qname

GRAPHICS = {"container", "rect", "line", "ellipse", "arc", "polygon", "curve", "connectLine", "textart", "pic"}
OBJECTS = GRAPHICS | {"ole", "chart", "equation", "tbl"}


def capture_geometry(block, node):
    skeleton = deepcopy(node)
    for child in list(skeleton):
        name = etree.QName(child).localname
        if name in OBJECTS or name in {"caption", "shapeComment"}:
            skeleton.remove(child)
        elif name == "drawText":
            for sublist in child.findall("hp:subList", NS):
                for paragraph in list(sublist):
                    sublist.remove(paragraph)
        elif name == "img":
            child.attrib.pop("binaryItemIDRef", None)
    skeleton.attrib.pop("text", None)
    block._hwpx_group_geometry = etree.tostring(skeleton)
    parent = node.getparent()
    if parent is not None and parent.tag == "{" + NS["hp"] + "}run":
        block._hwpx_graphic_host_character = parent.get("charPrIDRef")


def apply_geometry(wrapper, block):
    raw = getattr(block, "_hwpx_group_geometry", None)
    if raw is None:
        apply_current_transform(wrapper, block)
        return
    node = wrapper.element
    skeleton = etree.fromstring(raw, parser=etree.XMLParser(resolve_entities=False, no_network=True))
    contents = node.findall("hp:drawText/hp:subList/hp:p", NS)
    children = [child for child in node if etree.QName(child).localname in OBJECTS]
    image = node.find("hc:img", NS)
    binary = image.get("binaryItemIDRef") if image is not None else None
    comment = node.find("hp:shapeComment", NS)
    text = node.get("text")
    node.attrib.clear()
    node.attrib.update(skeleton.attrib)
    if text is not None:
        node.set("text", text)
    node[:] = list(skeleton)
    sublist = node.find("hp:drawText/hp:subList", NS)
    if sublist is not None:
        sublist.extend(contents)
    image = node.find("hc:img", NS)
    if image is not None and binary is not None:
        image.set("binaryItemIDRef", binary)
    # HWP requires the children before sz/pos/outMargin, in their paint order.
    insertion = next((i for i, child in enumerate(node) if etree.QName(child).localname in {"sz", "pos", "outMargin"}), len(node))
    for child in children:
        node.insert(insertion, child)
        insertion += 1
    if comment is not None:
        node.append(comment)
    character = getattr(block, "_hwpx_graphic_host_character", None)
    if character is not None and node.getparent().tag == "{" + NS["hp"] + "}run":
        node.getparent().set("charPrIDRef", character)
    wrapper.section.mark_modified()


def apply_current_transform(wrapper, block):
    """A moved/resized Word component uses its current coordinates."""
    raw = getattr(block, "_word_group_transform", None)
    if raw is None:
        return
    transform = etree.fromstring(raw)
    drawing = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    offset = transform.find(drawing + "off")
    extent = transform.find(drawing + "ext")
    if offset is None or extent is None:
        return
    x, y = [round(int(offset.get(key, "0"))/127) for key in ("x", "y")]
    width, height = [round(int(extent.get(key, "0"))/127) for key in ("cx", "cy")]
    node = wrapper.element
    for local, attrs in (("offset", {"x": x, "y": y}), ("orgSz", {"width": width, "height": height}), ("curSz", {"width": width, "height": height})):
        item = node.find("hp:" + local, NS)
        if item is not None:
            item.attrib.update({key: str(value) for key, value in attrs.items()})
    rendering = node.find("hp:renderingInfo", NS)
    if rendering is not None:
        rendering[:] = []
        for local, attrs in (("transMatrix", {"e1": 1, "e2": 0, "e3": x, "e4": 0, "e5": 1, "e6": y}),
                             ("scaMatrix", {"e1": 1, "e2": 0, "e3": 0, "e4": 0, "e5": 1, "e6": 0}),
                             ("rotMatrix", {"e1": 1, "e2": 0, "e3": 0, "e4": 0, "e5": 1, "e6": 0})):
            etree.SubElement(rendering, qname("hc", local), **{key: str(value) for key, value in attrs.items()})
    for local in ("sz", "pos", "outMargin"):
        for item in node.findall("hp:" + local, NS):
            node.remove(item)
    wrapper.section.mark_modified()


def append_children(document, wrapper, block):
    from ._hancom_to_hwpx import _append_non_paragraph_block_to_hwpx
    for item in block.group_children:
        before = set(wrapper.section.readonly_root_element.iter())
        index = len(wrapper.section.paragraphs())
        document.append_paragraph("", section_index=wrapper.section.section_index())
        _append_non_paragraph_block_to_hwpx(document, wrapper.section.section_index(), index, item)
        host = wrapper.section.paragraphs()[index].element
        for run in host.findall("hp:run", NS):
            for node in list(run):
                if etree.QName(node).localname in OBJECTS and node not in before:
                    wrapper.element.append(node)
        wrapper.section.root_element.remove(host)
    apply_geometry(wrapper, block)


def extract_children(shape, block):
    from ._hancom_hwpx_read import _extract_hwpx_run_node
    for node in shape.element:
        if etree.QName(node).localname in OBJECTS:
            child = _extract_hwpx_run_node(shape.section, node)
            if child is not None:
                capture_geometry(child, node)
                block.group_children.append(child)
    capture_geometry(block, shape.element)
