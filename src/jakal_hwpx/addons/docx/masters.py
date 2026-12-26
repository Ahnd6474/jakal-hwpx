"""Native master-page content projected into editable Word footer stories."""
from __future__ import annotations

from lxml import etree


def extract(section):
    from ..._hancom_models import HeaderFooter
    from ..._hancom_hwpx_read import _extract_hwpx_nested_paragraph_blocks
    from ...namespaces import NS
    settings = section.document.section_settings(section.section_index()).element
    output = []
    for index, reference in enumerate(settings.findall("hp:masterPage", NS)):
        identity = reference.get("idRef")
        item = next((item for item in section.document.content_hpf.manifest_items() if item.get("id") == identity), None)
        path = item.get("href") if item is not None else "Contents/" + identity + ".xml"
        root = section.document.xml_part(path).element
        kind = root.get("type", "BOTH")
        if kind == "OPTIONAL_PAGE" and root.get("pageNumber", "1") != "1":
            raise ValueError("A master page on a specific later page has no Word story mapping.")
        variant = {"BOTH": "BOTH", "EVEN": "EVEN", "ODD": "ODD", "OPTIONAL_PAGE": "FIRST"}.get(kind)
        if variant is None:
            raise ValueError("Unsupported native master-page type: " + kind)
        sublist = root.find("hp:subList", NS)
        story = HeaderFooter("footer", "", variant)
        story.nested_blocks = [block for i, paragraph in enumerate(sublist.findall("hp:p", NS))
            for block in _extract_hwpx_nested_paragraph_blocks(section, paragraph, i)]
        story.source_paragraph_index = 0
        story.source_order = -100 + index
        story._hwpx_master_page = {"path": path, "tag": root.tag, "attributes": dict(root.attrib),
            "sublist": dict(sublist.attrib), "reference": dict(reference.attrib)}
        output.append(story)
    return output


def write(document, section_index, stories):
    from ..._hancom_hwpx_write import _build_hwpx_nested_sublist
    from ...namespaces import NS, qname
    settings = document.section_settings(section_index).element
    for node in list(settings.findall("hp:masterPage", NS)):
        settings.remove(node)
    masters = [story for story in stories if hasattr(story, "_hwpx_master_page")]
    settings.set("masterPageCnt", str(len(masters)))
    for story in masters:
        properties = story._hwpx_master_page
        root = etree.Element(properties["tag"], nsmap=NS, **properties["attributes"])
        sublist = _build_hwpx_nested_sublist(document, story.nested_blocks, vertical_align="TOP")
        sublist.attrib.update(properties["sublist"])
        root.append(sublist)
        document.add_part(properties["path"], etree.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True))
        # Keep the attached paragraph instances until empty glyph restoration
        # and technical-carrier detachment have finished.
        part = document.get_part(properties["path"])
        part._root = root
        part.mark_modified()
        document.content_hpf.ensure_manifest_item(properties["attributes"]["id"], properties["path"], "application/xml")
        etree.SubElement(settings, qname("hp", "masterPage"), **properties["reference"])
