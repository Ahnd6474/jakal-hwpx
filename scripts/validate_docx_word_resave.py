"""Validate HWPX -> DOCX -> native Word SaveAs -> HWPX on Windows.

Requires python-docx, pywin32, and an installed Microsoft Word. The input is
never modified. Render the resulting HWPX files in Hancom and compare their PDFs
separately; Word's page count is not a native HWPX layout measurement.
"""
from __future__ import annotations

import argparse
from collections import Counter
from difflib import SequenceMatcher
from hashlib import sha256
import json
from pathlib import Path
import sys
import warnings
from zipfile import ZipFile

from lxml import etree

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from jakal_hwpx import Document, HwpxDocument  # noqa: E402
from jakal_hwpx._hancom_models import Paragraph  # noqa: E402
from jakal_hwpx._hancom_conversion_common import _is_owned_text_shadow_paragraph  # noqa: E402


def content_signature(document):
    """Recursive current content/order, independent of run splitting."""
    from jakal_hwpx.addons.docx.equations import hwp_to_omml, expression_semantics

    def blocks_signature(blocks):
        entries = []
        previous_group = object()
        for i, block in enumerate(blocks):
            following = blocks[i + 1] if i + 1 < len(blocks) else None
            group = getattr(block, "nested_paragraph_index", getattr(block, "source_paragraph_index", i))
            if isinstance(block, Paragraph):
                if block.text and not _is_owned_text_shadow_paragraph(block, following):
                    if entries and entries[-1][0] == "text" and group == previous_group:
                        entries[-1][1] += block.text
                    else:
                        entries.append(["text", block.text])
                    previous_group = group
                continue
            values = {key: getattr(block, key, None) for key in
                      ("kind", "text", "display_text", "script", "target", "number", "number_type", "cell_texts")}
            if hasattr(block, "semantic_field_type"):
                values["field_type"] = block.semantic_field_type
            if values["number"] is not None:
                values["number"] = str(values["number"])
            if values["script"] is not None:
                values["script"] = expression_semantics(hwp_to_omml(values["script"]))
            data = getattr(block, "data", None)
            if data is not None:
                # Word losslessly rewrites some BMPs as PNGs, even with image
                # compression disabled. Compare actual pixels in that case.
                from io import BytesIO
                from PIL import Image, UnidentifiedImageError
                try:
                    with Image.open(BytesIO(data)) as image:
                        pixels = image.convert("RGBA")
                        values["image"] = [list(pixels.size), sha256(pixels.tobytes()).hexdigest()]
                except (UnidentifiedImageError, OSError):
                    values["data_hash"] = sha256(data).hexdigest()
            nested = getattr(block, "nested_blocks", None)
            if nested:
                values.pop("text", None)  # The nested blocks own this text.
                values["nested"] = blocks_signature(nested)
            if getattr(block, "group_children", None):
                values["group_children"] = blocks_signature(block.group_children)
            if getattr(block, "_caption_blocks", None):
                values["caption"] = blocks_signature(block._caption_blocks)
            cells = getattr(block, "_docx_cell_content", None)
            if cells:
                values.pop("cell_texts", None)  # Rich cells include nested text boxes, fields, and math.
                values["cells"] = [[list(key), blocks_signature(value[1])] for key, value in sorted(cells.items())]
            entries.append([type(block).__name__, values])
            previous_group = object()
        return entries

    return [{"body": blocks_signature(section.blocks),
             "stories": [[story.kind, story.apply_page_type, blocks_signature(story.nested_blocks)
                          if story.nested_blocks else story.text] for story in section.header_footer_blocks]}
            for section in document.sections]


def hwpx_control_inventory(path):
    """Count even group descendants that the common model cannot yet expose."""
    controls = {"tbl", "pic", "equation", "rect", "line", "ellipse", "arc", "polygon", "curve", "connectLine",
                "container", "textart", "ole", "chart", "newNum", "autoNum", "footNote", "endNote", "header", "footer", "colPr", "caption", "pageHiding"}
    counts = Counter()
    with ZipFile(path) as package:
        for name in package.namelist():
            if name.startswith(("Contents/section", "Contents/masterpage")) and name.endswith(".xml"):
                root = etree.fromstring(package.read(name), parser=etree.XMLParser(resolve_entities=False, no_network=True))
                counts.update(etree.QName(node).localname for node in root.iter()
                              if isinstance(node.tag, str) and etree.QName(node).localname in controls)
    return dict(sorted(counts.items()))


def differences(before, after, limit=20):
    result = []
    def visit(a, b, path):
        if len(result) >= limit:
            return
        if isinstance(a, dict) and isinstance(b, dict):
            for key in sorted(a.keys() | b.keys()):
                visit(a.get(key), b.get(key), path + "/" + str(key))
        elif isinstance(a, list) and isinstance(b, list):
            if len(a) != len(b):
                result.append({"path": path + "/length", "before": len(a), "after": len(b)})
                def keys(values):
                    return [json.dumps(value, ensure_ascii=True, sort_keys=True) for value in values]
                for tag, left, end_left, right, end_right in SequenceMatcher(a=keys(a), b=keys(b), autojunk=False).get_opcodes():
                    if tag != "equal":
                        for index in range(max(end_left - left, end_right - right)):
                            visit(a[left + index] if left + index < end_left else None,
                                  b[right + index] if right + index < end_right else None, path + "/" + str(left + index))
            else:
                for index, (x, y) in enumerate(zip(a, b)):
                    visit(x, y, path + "/" + str(index))
        elif a != b:
            result.append({"path": path, "before": str(a)[:160], "after": str(b)[:160]})
    visit(before, after, "")
    return result


def validate(source: Path, output: Path, cycles: int, *, fail_fast=True):
    import win32com.client

    output.mkdir(parents=True, exist_ok=True)
    original_bytes = source.read_bytes()
    (output / "source.hwpx").write_bytes(original_bytes)
    original = Document.open(source)
    expected = content_signature(original)
    expected_controls = hwpx_control_inventory(source)
    report = {"source": str(source), "source_sha256": sha256(original_bytes).hexdigest(), "cycles": []}
    current = original
    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    word.AutomationSecurity = 3
    report["word_version"] = str(word.Version)
    try:
        for index in range(1, cycles + 1):
            folder = output / f"cycle-{index}"
            folder.mkdir(exist_ok=True)
            with warnings.catch_warnings(record=True) as export_warnings:
                warnings.simplefilter("always", UserWarning)
                middle = current.save(folder / "middle.docx")
            saved = folder / "word-resaved.docx"
            native = word.Documents.Open(str(middle), ReadOnly=False, AddToRecentFiles=False)
            try:
                native.Repaginate()
                before = native.ComputeStatistics(2)
                native.ExportAsFixedFormat(str(folder / "word-before.pdf"), 17)
                native.SaveAs2(str(saved), FileFormat=12, AddToRecentFiles=False)
                native.Repaginate()
                after = native.ComputeStatistics(2)
                native.ExportAsFixedFormat(str(folder / "word-after.pdf"), 17)
            finally:
                native.Close(0)
            converted = Document.open(saved)
            target = converted.save(folder / "returned.hwpx")
            current = Document.open(target)
            equal = content_signature(current) == expected
            native_controls = hwpx_control_inventory(target)
            row = {"cycle": index, "word_pages_before": before, "word_pages_after": after,
                   "content_and_order_equal": equal, "import_warnings": converted.import_warnings,
                   "export_warnings": list(dict.fromkeys(str(item.message) for item in export_warnings)),
                   "content_differences": differences(expected, content_signature(current)),
                   "native_controls_equal": native_controls == expected_controls,
                   "native_controls": native_controls,
                   "expected_native_controls": expected_controls,
                   "controls": dict(Counter(type(b).__name__ for s in current.sections for b in s.blocks if not isinstance(b, Paragraph))),
                   "hwpx_paragraphs": [len(s.paragraphs()) for s in HwpxDocument.open(target).sections]}
            report["cycles"].append(row)
            (output / "report.json").write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
            print(json.dumps(row, ensure_ascii=False), flush=True)
            if fail_fast and (not equal or before != after or native_controls != expected_controls):
                raise ValueError("Native Word resave changed document content/order or page count; see report.json.")
    finally:
        word.Quit()
    if source.read_bytes() != original_bytes:
        raise AssertionError("The input file changed during validation.")
    return report


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path)
    parser.add_argument("--output-dir", type=Path, default=Path("build/word-resave-validation"))
    parser.add_argument("--cycles", type=int, default=3)
    args = parser.parse_args()
    if sys.platform != "win32":
        parser.error("Native Word validation requires Windows.")
    if args.cycles < 1:
        parser.error("--cycles must be positive.")
    validate(args.source.resolve(), args.output_dir.resolve(), args.cycles)


if __name__ == "__main__":
    main()
