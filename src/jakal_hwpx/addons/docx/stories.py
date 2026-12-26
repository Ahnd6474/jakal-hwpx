"""Project native story transitions as real Word sections and join them back.

Only section and anchor properties are recorded. All story text, fields, tables,
and drawings are read from the current Word header/footer parts.
"""
from __future__ import annotations

from copy import copy
from hashlib import sha256
from types import SimpleNamespace


def story_key(node):
    return sha256(node.getroottree().getpath(node).encode()).hexdigest()[:32]


def project_sections(sections, enabled):
    if not enabled:
        return list(sections)
    output = []
    for section_index, source in enumerate(sections):
        masters = [story for story in source.header_footer_blocks if hasattr(story, "_hwpx_master_page")]
        if masters and any(story.kind == "footer" and not hasattr(story, "_hwpx_master_page") for story in source.header_footer_blocks):
            raise ValueError("A native footer and master-page layer cannot share the same Word story yet.")
        stories = sorted(source.header_footer_blocks, key=lambda block: (
            getattr(block, "source_paragraph_index", 0), getattr(block, "source_order", 0)))
        events = []
        defined = set()
        cover_master = any(story.apply_page_type == "FIRST" for story in masters)
        for story in stories:
            position = getattr(story, "source_paragraph_index", 0)
            key = (story.kind, story.apply_page_type)
            variants = {"default", "even"} if story.apply_page_type == "BOTH" else {"even"} if story.apply_page_type == "EVEN" else {"first"} if story.apply_page_type == "FIRST" else {"default"}
            coverage = {(story.kind, variant) for variant in variants}
            preceding_break = any(getattr(block, "source_paragraph_index", 0) <= position
                and getattr(block, "_hwpx_paragraph_attributes", {}).get("pageBreak") == "1"
                for block in source.blocks)
            if not defined.intersection(coverage) and not cover_master and not preceding_break:
                position = 0  # The first native definition applies from page one.
            defined.update(coverage)
            if not events or events[-1][0] != position or key in {(x.kind, x.apply_page_type) for x in events[-1][1]}:
                events.append((position, []))
            events[-1][1].append(story)
        columns = list(getattr(source.settings, "_hwpx_column_transitions", []))
        page_controls = list(getattr(source.settings, "_hwpx_page_controls", []))
        for position, _ in [*columns, *page_controls]:
            if not any(event[0] == position for event in events):
                events.append((position, []))
        events.sort(key=lambda event: event[0])
        if len(events) <= 1 and (not events or events[0][0] == 0) and not page_controls:
            output.append(source)
            continue
        if not events or events[0][0] != 0:
            events.insert(0, (0, []))
        active = {}
        for segment, (position, own) in enumerate(events):
            for story in own:
                active[story.kind, story.apply_page_type] = story
            end = events[segment + 1][0] if segment + 1 < len(events) else float("inf")
            blocks = [block for block in source.blocks if position <= getattr(block, "source_paragraph_index", 0) < end]
            projected = SimpleNamespace(settings=copy(source.settings), blocks=blocks,
                header_footer_blocks=[story for story in active.values() if segment == 0 or story.apply_page_type != "FIRST"])
            projected.settings.visibility = dict(source.settings.visibility)
            if segment:
                projected.settings.visibility.update(hideFirstHeader="0", hideFirstFooter="0")
            for i, attributes in page_controls:
                if i == position:
                    for kind in ("Header", "Footer"):
                        if attributes.get("hide" + kind) == "1":
                            projected.settings.visibility["hideFirst" + kind] = "1"
            applicable = [raw for index, raw in columns if index <= position]
            if applicable:
                from lxml import etree
                from ..._hancom_hwpx_settings import _column_properties
                projected.settings.columns = _column_properties(etree.fromstring(applicable[-1]))
            projected._native_original_columns = source.settings.columns
            projected._native_original_visibility = source.settings.visibility
            projected._native_story_transition = {"section": section_index, "segment": segment,
                "definitions": [{"kind": block.kind, "variant": block.apply_page_type,
                    "positions": {key: getattr(block, key) for key in ("source_paragraph_index", "source_order") if hasattr(block, key)},
                    "host": getattr(block, "_hwpx_story_key", None)} for block in own]}
            projected._native_own_stories = own
            output.append(projected)
    return output


def merge_sections(target):
    result = []
    previous = None
    for section in target.sections:
        transition = getattr(section, "_native_story_transition", None)
        if transition is not None and previous is not None and transition["section"] == previous["section"] and transition["segment"] == previous["segment"] + 1:
            result[-1].blocks.extend(section.blocks)
            result[-1].header_footer_blocks.extend(section.header_footer_blocks)
        else:
            result.append(section)
        previous = transition
    target.sections[:] = result


def register_host(document, paragraph, block):
    keys = getattr(block, "_hwpx_story_hosts", getattr(block, "_word_extra", {}).get("native_story_hosts", []))
    if keys:
        if not hasattr(document, "_hwpx_story_hosts"):
            document._hwpx_story_hosts = {}
        for key in keys:
            document._hwpx_story_hosts[key] = paragraph
    columns = getattr(block, "_hwpx_column_definitions", getattr(block, "_word_extra", {}).get("native_column_definitions", []))
    if columns:
        from lxml import etree
        from ...namespaces import NS, qname
        if not hasattr(document, "_hwpx_column_hosts"):
            document._hwpx_column_hosts = set()
        if paragraph not in document._hwpx_column_hosts:
            for node in paragraph.xpath("./hp:run/hp:ctrl/hp:colPr", namespaces=NS):
                control = node.getparent()
                control.remove(node)
                if not len(control):
                    control.getparent().remove(control)
            characters = getattr(block, "_hwpx_column_characters", getattr(block, "_word_extra", {}).get("native_column_characters", []))
            section_runs = paragraph.xpath("./hp:run[hp:secPr]", namespaces=NS)
            insertion = paragraph.index(section_runs[0]) + 1 if section_runs else 0
            for index, raw in enumerate(columns):
                character = characters[index] if index < len(characters) else getattr(block, "char_pr_id", None) or "0"
                run = etree.Element(qname("hp", "run"), charPrIDRef=character)
                paragraph.insert(insertion, run)
                insertion += 1
                ctrl = etree.SubElement(run, qname("hp", "ctrl"))
                ctrl.append(etree.fromstring(raw))
            document._hwpx_column_hosts.add(paragraph)
    controls = getattr(block, "_hwpx_page_controls", getattr(block, "_word_extra", {}).get("native_page_controls", []))
    if controls:
        from ...namespaces import NS, qname
        from lxml import etree
        if not paragraph.findall("./hp:run/hp:ctrl/hp:pageHiding", NS):
            for control in controls:
                run = etree.Element(qname("hp", "run"), charPrIDRef=control["character"])
                etree.SubElement(etree.SubElement(run, qname("hp", "ctrl")), qname("hp", "pageHiding"), **control["attributes"])
                settings_runs = paragraph.xpath("./hp:run[hp:secPr or hp:ctrl/hp:colPr]", namespaces=NS)
                paragraph.insert(max((paragraph.index(item)+1 for item in settings_runs), default=0), run)


def append_anchored_stories(document, section_index, stories, paragraph_map):
    from ..._hancom_hwpx_write import _append_header_footer_block_to_hwpx
    from ...namespaces import NS
    inserted = {}
    for story in sorted(stories, key=lambda item: (getattr(item, "source_paragraph_index", 0), getattr(item, "source_order", 0))):
        key = getattr(story, "_hwpx_story_key", None)
        host = getattr(document, "_hwpx_story_hosts", {}).get(key)
        if host is None:
            index = paragraph_map.get(getattr(story, "source_paragraph_index", 0), 0)
            host = document._paragraph_element(section_index, index)
        # Use the standard writer on an attached staging paragraph so nested
        # tables and image relationships have the normal package ownership.
        index = len(document.sections[section_index].paragraphs())
        document.append_paragraph("", section_index=section_index)
        temporary = document._paragraph_element(section_index, index)
        _append_header_footer_block_to_hwpx(document, section_index, index, story)
        for run in list(temporary.findall("hp:run", NS)):
            if run.find("hp:ctrl", NS) is not None:
                character = getattr(story, "_hwpx_story_properties", {}).get("character")
                if character is not None:
                    run.set("charPrIDRef", character)
                if host not in inserted:
                    settings = host.xpath("./hp:run[hp:secPr or hp:ctrl/hp:colPr]", namespaces=NS)
                    inserted[host] = max((host.index(item) + 1 for item in settings), default=0)
                host.insert(inserted[host], run)
                inserted[host] += 1
        document.sections[section_index].root_element.remove(temporary)
