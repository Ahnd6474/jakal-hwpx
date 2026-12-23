from __future__ import annotations

import importlib.util
import json
from pathlib import Path
import subprocess

import pytest

import jakal_hwpx._release_gate as release_gate
from jakal_hwpx._release_gate import (
    load_release_contract,
    validate_contract_definition,
    validate_corpus_samples,
)


REPO_ROOT = Path(__file__).resolve().parents[1]


def test_release_contract_definition_matches_repo_configuration() -> None:
    contract = load_release_contract(REPO_ROOT)
    errors = validate_contract_definition(contract, REPO_ROOT)
    assert errors == []


def test_release_contract_corpus_samples_are_valid() -> None:
    contract = load_release_contract(REPO_ROOT)
    report = validate_corpus_samples(contract, REPO_ROOT)

    assert report.failure_count == 0
    assert report.missing_categories == []
    assert report.sample_count >= len(contract["required_corpus_categories"])


@pytest.fixture
def release_checker(tmp_path: Path, monkeypatch):
    spec = importlib.util.spec_from_file_location("check_release", REPO_ROOT / "scripts" / "check_release.py")
    assert spec is not None and spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    project_path = tmp_path / "pyproject.toml"
    init_path = tmp_path / "__init__.py"
    project_path.write_text('version = "2.0.0b3"\n', encoding="utf-8")
    init_path.write_text('__version__ = "2.0.0b3"\n', encoding="utf-8")
    monkeypatch.setattr(module, "PYPROJECT", project_path)
    monkeypatch.setattr(module, "INIT_FILE", init_path)
    return module


@pytest.mark.parametrize("expected", [None, "", "2.0.0b3", "v2.0.0b3"])
def test_release_version_accepts_matching_tags_and_optional_expectation(release_checker, expected) -> None:
    assert release_checker.read_versions(expected) == "2.0.0b3"


def test_release_version_rejects_a_different_tag(release_checker) -> None:
    with pytest.raises(RuntimeError, match="does not match package version"):
        release_checker.read_versions("v2.0.0b2")


def test_release_version_rejects_inconsistent_source_metadata(release_checker) -> None:
    release_checker.INIT_FILE.write_text('__version__ = "2.0.0b2"\n', encoding="utf-8")
    with pytest.raises(RuntimeError, match="Version mismatch"):
        release_checker.read_versions("v2.0.0b3")


@pytest.mark.parametrize("scenario, expected_ok", [
    ("valid", True),
    ("single_report", True),
    ("missing_log", False),
    ("missing_path", False),
    ("empty_log", False),
    ("invalid_log_json", False),
    ("invalid_log_shape", False),
    ("invalid_log_entry", False),
    ("dialog", False),
    ("empty_report", False),
    ("invalid_report_json", False),
    ("invalid_report_entry", False),
    ("command_failure", False),
    ("bad_status", False),
])
def test_hancom_smoke_requires_valid_reports_and_run_logs(tmp_path: Path, monkeypatch, scenario, expected_ok) -> None:
    script = tmp_path / "scripts" / "run_hancom_corpus_smoke_validation.ps1"
    script.parent.mkdir()
    script.write_text("exit 0", encoding="utf-8")
    output = tmp_path / "output"
    output.mkdir()
    log_path = output / "events.json"
    events = [{"kind": "open"}, {"kind": "saveas"}]
    if scenario == "empty_log":
        events = []
    elif scenario == "dialog":
        events.append({"kind": "dialog"})
    elif scenario == "invalid_log_shape":
        events = {"kind": "open"}
    elif scenario == "invalid_log_entry":
        events = ["not an event"]
    if scenario != "missing_log":
        log_path.write_text("invalid JSON" if scenario == "invalid_log_json" else json.dumps(events), encoding="utf-8")
    entry = {"Name": "sample.hwpx", "Status": "ok", "LogPath": str(log_path)}
    if scenario == "missing_path":
        entry.pop("LogPath")
    elif scenario == "bad_status":
        entry["Status"] = "error"
    report = [entry]
    if scenario == "single_report":
        report = entry
    elif scenario == "empty_report":
        report = []
    elif scenario == "invalid_report_entry":
        report = [entry, "not a result"]
    (output / "corpus-smoke-report.json").write_text(
        "invalid JSON" if scenario == "invalid_report_json" else json.dumps(report), encoding="utf-8"
    )
    monkeypatch.setattr(release_gate.platform, "system", lambda: "Windows")
    monkeypatch.setattr(release_gate.subprocess, "run", lambda command, **kwargs: subprocess.CompletedProcess(
        command, 1 if scenario == "command_failure" else 0, stdout="", stderr=""
    ))
    result = release_gate.run_hancom_corpus_smoke(output, tmp_path)
    assert result.ok is expected_ok
    assert bool(result.errors) is not expected_ok
    assert result.dialog_count == (1 if scenario == "dialog" else 0)


@pytest.mark.parametrize("smoke_ok, case_count, expected_failure", [(True, 1, False), (False, 1, True), (True, 0, True)])
def test_release_gate_blocks_incomplete_hancom_evidence(release_checker, smoke_ok, case_count, expected_failure) -> None:
    contract = load_release_contract(REPO_ROOT)

    def summary(key):
        count = contract["minimum_case_counts"][key]
        return {"case_count": count, "minimum_case_count": count, "failure_count": 0, "hancom_skip_count": 0}

    failures = release_checker._validate_gate_thresholds(
        contract_errors=[], profile_name="release", profile_config=contract["gate_profiles"]["release"],
        thresholds=contract["thresholds"], corpus_report={"failure_count": 0, "missing_categories": []},
        pytest_report={"returncode": 0}, hwpx_summary=summary("hwpx_stability"),
        hwp_summary=summary("hwp_stability"), bridge_summary=summary("bridge_stability"),
        hancom_corpus_summary={
            "available": True, "ok": smoke_ok, "case_count": case_count, "failure_count": 0,
            "dialog_count": 0, "errors": [] if smoke_ok else ["missing Hancom run log"],
        },
        precondition_errors=[],
    )
    assert bool(failures) is expected_failure
