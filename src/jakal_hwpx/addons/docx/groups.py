"""Editable DrawingML groups; every child owns its current content and identity."""
from __future__ import annotations

from copy import deepcopy
from types import SimpleNamespace
from lxml import etree

from ..._hancom_models import Shape
from .textboxes import NS, find

NS["wpg"] = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"


def _node(parent, prefix, local, **attrs):
    return etree.SubElement(parent, "{" + NS[prefix] + "}" + local, **{key: str(value) for key, value in attrs.items()})


def drawing(node):
    """Give a group component a standalone view, without moving its XML."""
    from docx.oxml import OxmlElement
    result = OxmlElement("w:drawing")
    frame = _node(result, "wp", "inline")
    transforms = find(node, "./wps:spPr/a:xfrm | ./pic:spPr/a:xfrm | ./wpg:grpSpPr/a:xfrm")
    transform = transforms[0] if transforms else None
    extent = transform.find("{" + NS["a"] + "}ext") if transform is not None else None
    _node(frame, "wp", "extent", **(dict(extent.attrib) if extent is not None else {"cx": 1, "cy": 1}))
    _node(frame, "wp", "docPr", id=1, name="Group component")
    data = _node(_node(frame, "a", "graphic"), "a", "graphicData", uri=NS["wpg"] if node.tag == "{" + NS["wpg"] + "}wgp" else NS["wps"])
    component = deepcopy(node)
    if component.tag == "{" + NS["wpg"] + "}grpSp":
        component.tag = "{" + NS["wpg"] + "}wgp"
    data.append(component)
    return result


def _matrix(block):
    raw = getattr(block, "_hwpx_group_geometry", None)
    if raw is None:
        return (0, 0, block.width, block.height)
    node = etree.fromstring(raw)
    from ...namespaces import NS as HNS
    matrix = [1., 0., 0., 0., 1., 0.]
    for item in node.findall("hp:renderingInfo/*", HNS):
        b = [float(item.get("e" + str(i), "0")) for i in range(1, 7)]
        a = matrix
        matrix = [a[0]*b[0]+a[1]*b[3], a[0]*b[1]+a[1]*b[4], a[0]*b[2]+a[1]*b[5]+a[2],
                  a[3]*b[0]+a[4]*b[3], a[3]*b[1]+a[4]*b[4], a[3]*b[2]+a[4]*b[5]+a[5]]
    original = node.find("hp:orgSz", HNS)
    width = int(original.get("width", str(block.width))) if original is not None else block.width
    height = int(original.get("height", str(block.height))) if original is not None else block.height
    return (round(matrix[2]), round(matrix[5]), max(1, round(abs(matrix[0])*width)), max(1, round(abs(matrix[4])*height)))


def append_group(writer, paragraph, block):
    from docx.oxml import OxmlElement
    from docx.text.paragraph import Paragraph
    from .pictures import _position
    from .identity import ID
    root = OxmlElement("w:drawing")
    frame = _node(root, "wp", "inline")
    _node(frame, "wp", "extent", cx=block.width*127, cy=block.height*127)
    _node(frame, "wp", "docPr", id=paragraph.part.next_id, name="HWPX group")
    data = _node(_node(frame, "a", "graphic"), "a", "graphicData", uri=NS["wpg"])
    group = _node(data, "wpg", "wgp")
    _node(group, "wpg", "cNvGrpSpPr")
    transform = _node(_node(group, "wpg", "grpSpPr"), "a", "xfrm")
    for name, attrs in (("off", dict(x=0, y=0)), ("ext", dict(cx=block.width*127, cy=block.height*127)),
                        ("chOff", dict(x=0, y=0)), ("chExt", dict(cx=block.width*127, cy=block.height*127))):
        _node(transform, "a", name, **attrs)
    for child in block.group_children:
        scratch = Paragraph(OxmlElement("w:p"), paragraph._parent)
        writer.inline(scratch, child)
        holder = scratch._p.find(".//{" + NS["w"] + "}drawing")
        if holder is None:
            raise ValueError("A group child cannot be projected as an editable Word drawing.")
        component = find(holder, "./wp:inline/a:graphic/a:graphicData/* | ./wp:anchor/a:graphic/a:graphicData/*")[0]
        identity = holder.get(ID)
        if identity:
            component.set(ID, identity)
        name = "HWPX component " + (identity or str(len(group)))
        prefix = "wpg" if getattr(child, "kind", None) == "container" else "wps" if isinstance(child, Shape) else "pic"
        if prefix == "wpg":
            component.tag = "{" + NS["wpg"] + "}grpSp"
        nonvisual = find(component, "./wps:cNvPr | ./pic:nvPicPr/pic:cNvPr | ./wpg:cNvPr")
        if nonvisual:
            nonvisual[0].set("name", name)
        else:
            properties = etree.Element("{" + NS[prefix] + "}cNvPr", id="0", name=name)
            component.insert(0, properties)
        transforms = find(component, "./wps:spPr/a:xfrm | ./pic:spPr/a:xfrm | ./wpg:grpSpPr/a:xfrm")
        if transforms:
            transform = transforms[0]
            x, y, width, height = (0, 0, block.width, block.height) if prefix == "wpg" else _matrix(child)
            for local, values in (("off", dict(x=x*127, y=y*127)), ("ext", dict(cx=width*127, cy=height*127))):
                item = transform.find("{" + NS["a"] + "}" + local)
                if item is None:
                    item = _node(transform, "a", local)
                item.attrib.update({key: str(value) for key, value in values.items()})
            if prefix == "wpg":
                transform.find("{" + NS["a"] + "}chExt").attrib.update({"cx": str(width*127), "cy": str(height*127)})
        group.append(component)
    _position(root, block)
    paragraph.add_run()._r.append(root)
    writer.native.shape(root, block)


def read_group(node, source, reader):
    from docx.drawing import Drawing
    from .textboxes import read_textbox
    from .identity import ID
    groups = find(node, "./wp:inline/a:graphic/a:graphicData/wpg:wgp | ./wp:anchor/a:graphic/a:graphicData/wpg:wgp")
    if not groups:
        return None
    # The standalone wrapper carries the outer anchor. The empty shape view
    # reads it without treating all descendant text boxes as a single box.
    view = deepcopy(node)
    data = find(view, ".//a:graphicData")[0]
    data[:] = [etree.Element("{" + NS["wps"] + "}wsp")]
    block = read_textbox(view, source, reader)
    block.kind = "container"
    block.nested_blocks = []
    block.text = ""
    block._word_extra = {}
    for component in groups[0]:
        if component.tag not in {"{" + NS[p] + "}" + n for p, n in (("wpg", "wgp"), ("wpg", "grpSp"), ("wps", "wsp"), ("pic", "pic"))}:
            continue
        child_view = drawing(component)
        if component.get(ID):
            child_view.set(ID, component.get(ID))
        child = read_group(child_view, source, reader)
        if child is None and component.tag == "{" + NS["pic"] + "}pic":
            from .pictures import read_picture
            child = read_picture(Drawing(child_view, SimpleNamespace(part=source.part)), reader.source_path)
            reader.native.picture(component, child)
        elif child is None:
            child = read_textbox(child_view, source, reader)
            reader.native.shape(component, child)
        else:
            reader.native.shape(component, child)
        if child is not None:
            transforms = find(component, "./wps:spPr/a:xfrm | ./pic:spPr/a:xfrm | ./wpg:grpSpPr/a:xfrm")
            if transforms:
                child._word_group_transform = etree.tostring(transforms[0])
            block.group_children.append(child)
    return block


def semantics(node, context):
    """A component geometry fingerprint, excluding child content and rel IDs."""
    view = drawing(node) if node.tag != "{" + NS["w"] + "}drawing" else node
    components = find(view, "./wp:inline/a:graphic/a:graphicData/* | ./wp:anchor/a:graphic/a:graphicData/*")
    if not components:
        return None
    component = components[0]
    transforms = find(component, "./wps:spPr/a:xfrm | ./pic:spPr/a:xfrm | ./wpg:grpSpPr/a:xfrm")
    values = []
    for transform in transforms:
        values.append(sorted((key, value) for key, value in transform.attrib.items() if value not in {"0", "false"}))
        values.extend((etree.QName(child).localname, sorted(child.attrib.items())) for child in transform)
    if component.tag == "{" + NS["wpg"] + "}wgp":
        return {"transform": values}
    result = context.snapshot(view, "picture" if component.tag == "{" + NS["pic"] + "}pic" else "shape")
    return {"transform": values, "geometry": result}
