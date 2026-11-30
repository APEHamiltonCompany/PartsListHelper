"""PartsListHelper entry point."""
from __future__ import annotations

import argparse
import sys
from collections import Counter
from pathlib import Path

from app import __version__


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="PartsListHelper",
        description="Enter custom parts into the SharePoint parts list for a project.",
    )
    parser.add_argument("--project-folder", type=Path, default=None, help="Project folder holding .projectdata")
    parser.add_argument("--run-check", action="store_true", help="Run the SO vs CPR check")
    parser.add_argument("--cpr", type=Path, default=None, help="CPR .docx")
    parser.add_argument("--so", type=Path, default=None, help="Sales order .xlsx/.xlsm")
    parser.add_argument("--dump-schema", action="store_true", help="Print the parts list schema")
    parser.add_argument("--dry-run", action="store_true", help="Do not write anything")
    return parser


def _run_check(args: argparse.Namespace) -> int:
    from app import check_runner
    from app.project_context import ContextError, data_dir

    try:
        so_cpr = check_runner.run_check(
            args.project_folder,
            args.cpr,
            args.so,
            app_version=__version__,
        )
    except ContextError as ex:
        print(f"Check failed: {ex}", file=sys.stderr)
        return 1
    rows = (so_cpr.get("check") or {}).get("rows") or []
    counts = Counter(str(row.get("status") or "") for row in rows)
    print(f"CPR parts: {len(so_cpr.get('cpr_parts') or [])}")
    print(f"SO lines: {len(so_cpr.get('so_lines') or [])}")
    print(f"Check rows: {len(rows)}")
    for status, count in sorted(counts.items()):
        print(f"  {status or '(none)'}: {count}")
    print(f"Written: {data_dir(args.project_folder)}")
    return 0


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    if args.dump_schema:
        print("not implemented yet")
        return 2
    if args.run_check:
        if args.cpr is None or args.so is None:
            print("--run-check requires --cpr and --so", file=sys.stderr)
            return 2
        if args.project_folder is None:
            print("--run-check requires --project-folder", file=sys.stderr)
            return 2
        return _run_check(args)
    try:
        from app.ui.wizard import main as ui_main
    except ImportError:
        print("UI not available yet")
        return 1
    return ui_main(args) or 0


if __name__ == "__main__":
    raise SystemExit(main())
