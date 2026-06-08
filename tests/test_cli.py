from __future__ import annotations

from pathlib import Path

from josaa_csab_pipeline import __version__
from josaa_csab_pipeline.cli import ENV_ROOT, build_parser, main


def test_version_is_defined() -> None:
    assert __version__


def test_parser_exposes_full_pipeline_commands() -> None:
    parser = build_parser()

    josaa = parser.parse_args(["run-josaa", "--years", "2025", "--skip-fetch"])
    csab = parser.parse_args(["run-csab", "--years", "2025", "--skip-fetch"])

    assert josaa.command == "run-josaa"
    assert josaa.years == ["2025"]
    assert csab.command == "run-csab"
    assert csab.years == ["2025"]


def test_stage_command_passes_workdir_and_args(monkeypatch, tmp_path: Path) -> None:
    calls: list[tuple[str, list[str], Path]] = []

    def fake_run(module_name: str, args: list[str], workspace: Path) -> int:
        calls.append((module_name, args, workspace))
        return 0

    monkeypatch.setattr("josaa_csab_pipeline.cli._run_script_module", fake_run)

    exit_code = main(["fetch-josaa", "--workdir", str(tmp_path), "--years", "2025"])

    assert exit_code == 0
    assert calls == [("fetch_josaa", ["--years", "2025"], tmp_path.resolve())]


def test_environment_constant_name() -> None:
    assert ENV_ROOT == "JOSAA_CSAB_PIPELINE_ROOT"
