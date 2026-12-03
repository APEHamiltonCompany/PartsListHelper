"""PartsListHelper entry point."""
from __future__ import annotations

import argparse
import os
import sys
from collections import Counter
from pathlib import Path

from app import __version__

CLI_LOG_FILENAME = "cli_output.log"
NO_OPEN_ENV = "PLH_NO_OPEN"


def _redirect_output_when_frozen() -> Path | None:
    """Send prints to ``<user_dir>\\cli_output.log`` in a windowed (frozen) build."""
    if not getattr(sys, "frozen", False) or sys.stdout is not None:
        return None
    from app.settings import user_dir

    try:
        path = user_dir() / CLI_LOG_FILENAME
        handle = path.open("w", encoding="utf-8", buffering=1)
    except OSError:
        return None
    sys.stdout = handle
    sys.stderr = handle
    return path


def _open_log(path: Path | None) -> None:
    """Show the captured CLI output to the user (skipped when PLH_NO_OPEN is set)."""
    if path is None or os.environ.get(NO_OPEN_ENV):
        return
    try:
        sys.stdout.flush()
    except (OSError, ValueError):
        pass
    try:
        os.startfile(str(path))
    except OSError:
        pass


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
    parser.add_argument("--out", type=Path, default=None, help="Also write the dumped schema here")
    parser.add_argument("--auth", action="store_true", help="Sign in to SharePoint")
    parser.add_argument("--sign-out", action="store_true", help="Forget the saved SharePoint session")
    parser.add_argument("--dry-run", action="store_true", help="Do not write anything")
    parser.add_argument(
        "--mode",
        choices=("parts-list", "testing"),
        default="parts-list",
        help="Wizard mode: the parts list or the Parts Required for Testing request",
    )
    parser.add_argument(
        "--compose-email",
        choices=("testing",),
        default=None,
        help="Open the parts request e-mail draft without the wizard",
    )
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
    print(check_runner.note_sync_message(so_cpr.get("note_sync") or {}))
    return 0


def _print_fields(fields: list) -> None:
    headers = ("Title", "InternalName", "Type", "Required", "Choices")
    rows = [
        (
            item.title,
            item.internal_name,
            item.type,
            "yes" if item.required else "no",
            ", ".join(item.choices[:5]),
        )
        for item in fields
    ]
    widths = [len(header) for header in headers]
    for row in rows:
        for index, cell in enumerate(row):
            widths[index] = max(widths[index], len(cell))
    line = "  ".join(header.ljust(widths[index]) for index, header in enumerate(headers))
    print(line)
    print("  ".join("-" * width for width in widths))
    for row in rows:
        print("  ".join(cell.ljust(widths[index]) for index, cell in enumerate(row)))


def _dump_schema(args: argparse.Namespace) -> int:
    from app import schema as schema_module
    from app.field_map import load_field_map
    from app.settings import load_settings
    from app.sharepoint.client import SharePointError
    from app.sharepoint.connect import get_client

    settings = load_settings()
    try:
        client = get_client(settings, interactive=True)
    except Exception as ex:
        print(f"Cannot connect to SharePoint: {ex}", file=sys.stderr)
        return 1
    try:
        raw = client.get_fields(settings.content_type_id)
    except SharePointError as ex:
        if ex.status_code != 404:
            print(f"Cannot read the list fields: {ex}", file=sys.stderr)
            return 1
        raw = client.get_fields()
    fields = schema_module.fields_from_api(raw)
    saved = schema_module.save_schema(fields, schema_module.default_schema_path())
    print(f"Saved {len(fields)} fields to {saved}")
    if args.out is not None:
        print(f"Saved {len(fields)} fields to {schema_module.save_schema(fields, args.out)}")
    _print_fields(fields)
    unmatched = load_field_map(settings.field_map_path).unmatched_titles(fields)
    if unmatched:
        print("Unmatched field_map titles: " + ", ".join(unmatched))
    return 0


def _compose_email(args: argparse.Namespace) -> int:
    from app import outlook, parts_request
    from app.ui.controller import WizardController

    if args.project_folder is None:
        print("--compose-email requires --project-folder", file=sys.stderr)
        return 2
    if not parts_request.load_request(args.project_folder):
        print("No saved parts request in this project folder", file=sys.stderr)
        return 2
    controller = WizardController(
        project_folder=args.project_folder,
        dry_run=bool(args.dry_run),
    )
    fields = controller.email_draft_fields()
    result = outlook.open_draft(
        fields["to"], fields["cc"], fields["subject"], fields["html_body"]
    )
    print(f"Opened a {result} draft: {fields['subject']}")
    return 0


def main(argv: list[str] | None = None) -> int:
    log_path = _redirect_output_when_frozen()
    args = build_parser().parse_args(argv)
    if args.auth:
        from app.settings import load_settings
        from app.sharepoint.webview_auth import run_auth_window

        return run_auth_window(load_settings())
    if args.sign_out:
        from app.sharepoint import session_store

        session_store.clear()
        print("Signed out")
        return 0
    if args.dump_schema:
        code = _dump_schema(args)
        _open_log(log_path)
        return code
    if args.run_check:
        if args.cpr is None or args.so is None:
            print("--run-check requires --cpr and --so", file=sys.stderr)
            _open_log(log_path)
            return 2
        if args.project_folder is None:
            print("--run-check requires --project-folder", file=sys.stderr)
            _open_log(log_path)
            return 2
        code = _run_check(args)
        _open_log(log_path)
        return code
    if args.compose_email:
        code = _compose_email(args)
        if code != 0:
            _open_log(log_path)
        return code
    try:
        from app.ui.wizard import main as ui_main
    except ImportError:
        print("UI not available yet")
        return 1
    return ui_main(args) or 0


if __name__ == "__main__":
    raise SystemExit(main())
