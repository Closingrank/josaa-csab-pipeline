"""Command-line entry points for the JoSAA and CSAB OR-CR pipelines."""

from __future__ import annotations

import argparse
import importlib
import os
import sys
from collections.abc import Sequence
from pathlib import Path

ENV_ROOT = "JOSAA_CSAB_PIPELINE_ROOT"

STAGE_MODULES = {
    "fetch-josaa": "fetch_josaa",
    "fetch-csab": "fetch_csab",
    "normalize-josaa": "normalize_josaa",
    "normalize-csab": "normalize_csab",
    "build-josaa-excel": "build_excel",
    "build-csab-excel": "build_csab_excel",
    "validate-josaa": "validate_josaa",
    "validate-csab": "validate_csab",
    "audit-josaa": "accuracy_audit",
    "crosscheck-josaa": "external_crosscheck",
}


def _workspace(value: str | None) -> Path:
    return Path(value or os.getcwd()).expanduser().resolve()


def _run_script_module(module_name: str, args: Sequence[str], workspace: Path) -> int:
    """Run one of the legacy script modules with a package-controlled workspace."""
    workspace.mkdir(parents=True, exist_ok=True)
    os.environ[ENV_ROOT] = str(workspace)

    module = importlib.import_module(f"scripts.{module_name}")
    old_argv = sys.argv[:]
    sys.argv = [f"{module_name}.py", *args]
    try:
        return int(module.main() or 0)
    finally:
        sys.argv = old_argv


def _add_common(parser: argparse.ArgumentParser) -> None:
    parser.add_argument(
        "--workdir",
        default=None,
        help="Directory where data/ and output/ will be created (default: current directory).",
    )


def _run_josaa(args: argparse.Namespace) -> int:
    workspace = _workspace(args.workdir)
    fetch_args = ["--years", *args.years, "--workers", str(args.workers)]
    if args.force:
        fetch_args.append("--force")
    if not args.skip_fetch:
        _run_script_module("fetch_josaa", fetch_args, workspace)
    _run_script_module("normalize_josaa", ["--workers", str(args.parse_workers)], workspace)
    _run_script_module("build_excel", [], workspace)
    if not args.skip_validate:
        _run_script_module("validate_josaa", [], workspace)
    return 0


def _run_csab(args: argparse.Namespace) -> int:
    workspace = _workspace(args.workdir)
    fetch_args = ["--years", *args.years, "--workers", str(args.workers)]
    if args.force:
        fetch_args.append("--force")
    if not args.skip_fetch:
        _run_script_module("fetch_csab", fetch_args, workspace)
    _run_script_module("normalize_csab", ["--workers", str(args.parse_workers)], workspace)
    _run_script_module("build_csab_excel", [], workspace)
    if not args.skip_validate:
        _run_script_module("validate_csab", [], workspace)
    return 0


def _stage(module_name: str):
    def runner(args: argparse.Namespace) -> int:
        workspace = _workspace(args.workdir)
        return _run_script_module(module_name, args.stage_args, workspace)

    return runner


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="josaa-csab",
        description="Download, normalize, validate, and export JoSAA/CSAB Special OR-CR data.",
    )
    sub = parser.add_subparsers(dest="command", required=True)

    run_josaa = sub.add_parser("run-josaa", help="Run the full JoSAA pipeline.")
    _add_common(run_josaa)
    run_josaa.add_argument("--years", nargs="+", default=["2016-2025"])
    run_josaa.add_argument("--workers", type=int, default=4)
    run_josaa.add_argument("--parse-workers", type=int, default=1)
    run_josaa.add_argument("--force", action="store_true")
    run_josaa.add_argument("--skip-fetch", action="store_true")
    run_josaa.add_argument("--skip-validate", action="store_true")
    run_josaa.set_defaults(func=_run_josaa)

    run_csab = sub.add_parser("run-csab", help="Run the full CSAB Special pipeline.")
    _add_common(run_csab)
    run_csab.add_argument("--years", nargs="+", default=["2021-2025"])
    run_csab.add_argument("--workers", type=int, default=3)
    run_csab.add_argument("--parse-workers", type=int, default=2)
    run_csab.add_argument("--force", action="store_true")
    run_csab.add_argument("--skip-fetch", action="store_true")
    run_csab.add_argument("--skip-validate", action="store_true")
    run_csab.set_defaults(func=_run_csab)

    for command, module_name in STAGE_MODULES.items():
        stage = sub.add_parser(command, help=f"Run scripts.{module_name}.")
        _add_common(stage)
        stage.add_argument("stage_args", nargs=argparse.REMAINDER)
        stage.set_defaults(func=_stage(module_name))

    return parser


def _run_stage_argv(argv: Sequence[str]) -> int:
    command = argv[0]
    workdir: str | None = None
    stage_args: list[str] = []
    rest = list(argv[1:])
    idx = 0
    while idx < len(rest):
        value = rest[idx]
        if value == "--workdir":
            if idx + 1 >= len(rest):
                raise SystemExit("--workdir requires a value")
            workdir = rest[idx + 1]
            idx += 2
        elif value.startswith("--workdir="):
            workdir = value.split("=", 1)[1]
            idx += 1
        else:
            stage_args = rest[idx:]
            break

    workspace = _workspace(workdir)
    return _run_script_module(STAGE_MODULES[command], stage_args, workspace)


def main(argv: Sequence[str] | None = None) -> int:
    argv = list(sys.argv[1:] if argv is None else argv)
    if argv and argv[0] in STAGE_MODULES and "--help" not in argv and "-h" not in argv:
        return _run_stage_argv(argv)

    parser = build_parser()
    args = parser.parse_args(argv)
    return int(args.func(args) or 0)


if __name__ == "__main__":
    raise SystemExit(main())
