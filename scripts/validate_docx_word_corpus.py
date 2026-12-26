"""Audit repository HWPX samples through installed Word, optionally Hancom/PDF.

Failures remain in the report, including unsupported objects and invalid inputs.
No input files are modified; byte-identical samples are recorded as duplicates.
"""
from __future__ import annotations

import argparse
from hashlib import sha256
import json
from pathlib import Path
import subprocess
import sys
import time
from zipfile import is_zipfile

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from scripts.validate_docx_word_resave import validate  # noqa: E402


def compare_pdfs(reference, candidate, output):
    process = subprocess.run([sys.executable, str(ROOT / "scripts/compare_document_pdfs.py"),
                              str(reference), str(candidate), "--output-dir", str(output), "--dpi", "120"],
                             capture_output=True, text=True, encoding="utf-8")
    if process.returncode:
        raise RuntimeError(process.stderr[-2000:] or process.stdout[-2000:])
    value = json.loads((output / "comparison.json").read_text(encoding="utf-8"))
    return {key: item for key, item in value.items() if key != "page_results"}


def render_hwpx(paths):
    # Hancom can retain master-page state after Clear/Open in one document
    # instance. Each input gets a fresh application, so a missing returned
    # master page cannot be supplied by the previously opened source.
    for path in paths:
        _render_hwpx_file(path)


def _render_hwpx_file(path):
    import win32com.client
    hwp = win32com.client.DispatchEx("HWPFrame.HwpObject")
    try:
        hwp.XHwpWindows.Item(0).Visible = False
        hwp.SetMessageBoxMode(0x00010000)
        if not hwp.RegisterModule("FilePathCheckDLL", "FilePathCheckerModuleExample"):
            raise RuntimeError("The installed Hancom file-path security module is unavailable.")
        try:
            opened = hwp.Open(str(path), "", "")
        except Exception as error:
            raise RuntimeError(f"Hancom could not open {path}: {error}") from error
        if not opened:
            raise RuntimeError(f"Hancom could not open {path}.")
        try:
            if not hwp.SaveAs(str(path.with_suffix(".pdf")), "PDF", ""):
                raise RuntimeError(f"Hancom could not render {path}.")
        finally:
            hwp.Clear(1)
    finally:
        handling_error = sys.exc_info()[0] is not None
        try:
            hwp.Quit()
        except Exception:
            if not handling_error:
                raise


def audit(paths, output, *, cycles=1, render=False):
    output = output.resolve()
    output.mkdir(parents=True, exist_ok=True)
    report = {"cycles": cycles, "render_hwpx": render, "documents": []}
    seen = {}
    for source in paths:
        source = source.resolve()
        digest = sha256(source.read_bytes()).hexdigest()
        row = {"source": str(source), "sha256": digest}
        if digest in seen:
            row.update(status="duplicate", duplicate_of=seen[digest])
        elif not is_zipfile(source):
            with source.open("rb") as stream:
                signature = stream.read(8)
            reason = ("The .hwpx extension contains an OLE compound binary, not a HWPX ZIP package."
                      if signature == bytes.fromhex("d0cf11e0a1b11ae1") else "The .hwpx file is not a ZIP package.")
            row.update(status="invalid_input", error=reason, file_signature=signature.hex())
        else:
            identifier = f"{len(seen) + 1:02d}"
            seen[digest] = identifier
            folder = output / identifier
            row.update(id=identifier, output=str(folder))
            started = time.monotonic()
            print(f"START {identifier} {source.name}", flush=True)
            try:
                result = validate(source, folder, cycles, fail_fast=False)
                row["validation"] = result
                row["status"] = "passed" if all(
                    value["content_and_order_equal"] and value["native_controls_equal"]
                    and value["word_pages_before"] == value["word_pages_after"]
                    for value in result["cycles"]) else "changed"
                if render:
                    targets = [folder / f"cycle-{i}/returned.hwpx" for i in range(1, cycles + 1)]
                    render_hwpx([folder / "source.hwpx", *targets])
                    row["render_comparisons"] = []
                    for index, target in enumerate(targets, start=1):
                        native = compare_pdfs(folder / "source.pdf", target.with_suffix(".pdf"), folder / f"comparison-{index}")
                        word = compare_pdfs(target.parent / "word-before.pdf", target.parent / "word-after.pdf",
                                            folder / f"word-comparison-{index}")
                        row["render_comparisons"].append({"cycle": index, "hwpx": native, "word": word})
                        if not native["pixel_exact"] or not word["pixel_exact"]:
                            row["status"] = "changed"
            except Exception as error:
                row.update(status="failed", error=f"{type(error).__name__}: {error}")
            row["seconds"] = round(time.monotonic() - started, 2)
            print(f"END {identifier} {row['status']}", flush=True)
        if sha256(source.read_bytes()).hexdigest() != digest:
            raise AssertionError(f"Input changed during audit: {source}")
        report["documents"].append(row)
        report["counts"] = {status: sum(item["status"] == status for item in report["documents"])
                            for status in ("passed", "changed", "failed", "invalid_input", "duplicate")}
        (output / "report.json").write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return report


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("sources", nargs="*", type=Path, help="HWPX files or folders; defaults to repository sample folders.")
    parser.add_argument("--output-dir", type=Path, default=Path("build/word-corpus-validation"))
    parser.add_argument("--cycles", type=int, default=1)
    parser.add_argument("--render-hwpx", action="store_true", help="Require Hancom, its security module, and PDF comparison dependencies.")
    args = parser.parse_args()
    if sys.platform != "win32" or args.cycles < 1:
        parser.error("Requires Windows and a positive --cycles value.")
    sources = args.sources or [ROOT / name for name in ("examples/samples/hwpx", "hwpx_collection", "debug sample")]
    paths = sorted({path for source in sources for path in (source.glob("*.hwpx") if source.is_dir() else [source])})
    if not paths:
        parser.error("No HWPX files found.")
    report = audit(paths, args.output_dir, cycles=args.cycles, render=args.render_hwpx)
    print(json.dumps(report["counts"]), flush=True)
    if any(report["counts"][status] for status in ("changed", "failed", "invalid_input")):
        raise SystemExit(1)


if __name__ == "__main__":
    main()
