from __future__ import annotations

import argparse
from importlib.metadata import version
from pathlib import Path
import sys

from jakal_hwpx import Document, HwpDocument, HwpxDocument
from jakal_hwpx import __all__ as public_api
from jakal_hwpx import __version__


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Run a minimal smoke test against an installed jakal-hwpx distribution."
    )
    parser.add_argument(
        "--sample-path",
        type=Path,
        required=True,
        help="Path to a repository fixture HWPX file used for open/save validation.",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        required=True,
        help="Directory where smoke-test outputs will be written.",
    )
    parser.add_argument("--with-docx", action="store_true", help="Also check the installed DOCX addon and round-trip.")
    parser.add_argument("--expected-version", help="Require this installed package version.")
    return parser.parse_args()


def require_public_exports() -> None:
    required_exports = {
        "__version__",
        "BinaryDataPart",
        "Bookmark",
        "DocumentMetadata",
        "Document",
        "Equation",
        "Field",
        "HeaderFooterBlock",
        "HwpxDocument",
        "HwpDocument",
        "HwpxError",
        "HwpxPart",
        "HwpxValidationError",
        "InvalidHwpxFileError",
        "Note",
        "Picture",
        "SectionSettings",
        "ShapeObject",
        "Table",
        "TableCell",
    }
    missing = sorted(required_exports.difference(public_api))
    if missing:
        raise AssertionError(f"Missing expected public exports: {missing}")


def smoke_open_save(sample_path: Path, output_dir: Path) -> None:
    document = HwpxDocument.open(sample_path)
    assert document.validation_errors() == []

    roundtrip_path = output_dir / "smoke_roundtrip.hwpx"
    document.save(roundtrip_path)

    reopened = HwpxDocument.open(roundtrip_path)
    assert reopened.validation_errors() == []


def smoke_blank_document(output_dir: Path) -> None:
    document = HwpxDocument.blank()
    document.set_metadata(title="Smoke Title", creator="ci-smoke")
    document.append_paragraph("installed package smoke")

    blank_path = output_dir / "smoke_blank.hwpx"
    document.save(blank_path)

    reopened = HwpxDocument.open(blank_path)
    assert reopened.metadata().title == "Smoke Title"
    assert "installed package smoke" in reopened.get_document_text()
    assert reopened.validation_errors() == []


def smoke_hwp_document(output_dir: Path) -> None:
    document = Document.blank()
    document.append_paragraph("installed HWP package smoke")
    path = document.write_to_hwp(output_dir / "smoke_blank.hwp")
    assert "installed HWP package smoke" in HwpDocument.open(path).get_document_text()


def smoke_docx_document(output_dir: Path) -> None:
    from docx import Document as WordFile

    from jakal_hwpx.addons.docx import WordDocument

    document = WordDocument.blank()
    document.append_paragraph("Status: draft")
    document.append_table(rows=2, cols=2, cell_texts=[["Item", "Value"], ["Q1", "120"]])
    with document.edit_word_details() as edit:
        edit.body.paragraph(0).replace_text("draft", "reviewed")
        edit.body.paragraph(0).format_text(bold=True)
        edit.body.table(0).set_cell_text(1, 1, "135")

    source_path = document.save(output_dir / "smoke_word.docx")
    reopened = Document.open(source_path)
    assert isinstance(reopened, WordDocument)
    assert reopened.save(output_dir / "smoke_word_untouched.docx").read_bytes() == source_path.read_bytes()

    hwpx_path = reopened.save(output_dir / "smoke_word.hwpx")
    HwpxDocument.open(hwpx_path).strict_validate()
    restored_path = Document.open(hwpx_path).save(output_dir / "smoke_word_restored.docx")
    for path in (source_path, restored_path):
        word = WordFile(path)
        assert word.paragraphs[0].text == "Status: reviewed"
        assert any(run.bold for run in word.paragraphs[0].runs if run.text)
        assert word.tables[0].cell(1, 1).text == "135"


def main() -> None:
    args = parse_args()
    assert version("jakal-hwpx") == __version__, "Installed distribution and imported module versions differ."
    if args.expected_version:
        assert __version__ == args.expected_version, f"Expected {args.expected_version}, imported {__version__}"
    sample_path = args.sample_path.resolve()
    output_dir = args.output_dir.resolve()

    if not sample_path.exists():
        raise FileNotFoundError(sample_path)

    output_dir.mkdir(parents=True, exist_ok=True)
    require_public_exports()
    smoke_open_save(sample_path, output_dir)
    smoke_blank_document(output_dir)
    smoke_hwp_document(output_dir)
    assert "docx" not in sys.modules, "Core HWPX operations eagerly loaded the optional DOCX backend."
    if args.with_docx:
        smoke_docx_document(output_dir)
    print(f"[ok] installed package smoke passed: {sample_path}")


if __name__ == "__main__":
    main()
