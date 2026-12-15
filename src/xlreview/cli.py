"""Command line interface.

Exit codes for ``xlreview diff``: 0 when nothing matches ``--fail-on``, 1 when something
does, 2 when a file cannot be read.
"""

from __future__ import annotations

import argparse
import json
import os
import sys

from . import __version__, render, show
from .review import review
from .workbook import WorkbookError, load

FAIL_ON = ("risk", "warning", "change", "never")


def _missing(path: str) -> bool:
    return path in ("/dev/null", "nul", "NUL")


def failed(result, fail_on: str) -> bool:
    if fail_on == "risk":
        return result.risk_count > 0
    if fail_on == "warning":
        return bool(result.risks)
    if fail_on == "change":
        return bool(result.changes) or bool(result.risks)
    return False


def cmd_diff(args: argparse.Namespace) -> int:
    old = None if _missing(args.old) else args.old
    new = None if _missing(args.new) else args.new
    result = review(old, new)
    if args.format == "json":
        out = render.as_json(result)
    elif args.format == "markdown":
        out = render.markdown(result, limit=args.limit)
    else:
        color = render.use_color(sys.stdout) if args.color is None else args.color
        out = render.text(result, color=color, limit=args.limit)
    sys.stdout.write(out)
    return 1 if failed(result, args.fail_on) else 0


def cmd_show(args: argparse.Namespace) -> int:
    book = load(args.file)
    if args.cells:
        items = show.cells(book, args.cells)
        if args.format == "json":
            sys.stdout.write(json.dumps(items, indent=2, ensure_ascii=False) + "\n")
        else:
            sys.stdout.write(show.cells_text(items))
        return 0
    if args.format == "json":
        sys.stdout.write(json.dumps(show.book_map(book), indent=2, ensure_ascii=False) + "\n")
    else:
        sys.stdout.write(show.text(book))
    return 0


def cmd_textconv(args: argparse.Namespace) -> int:
    sys.stdout.write(show.textconv(load(args.file)))
    return 0


def cmd_gitdiff(args: argparse.Namespace) -> int:
    """Called by git as: path old-file old-hex old-mode new-file new-hex new-mode."""
    old = None if _missing(args.old_file) else args.old_file
    new = None if _missing(args.new_file) else args.new_file
    try:
        result = review(old, new)
    except WorkbookError as exc:
        sys.stdout.write(f"xlreview: {args.path}: {exc}\n")
        return 0
    result.old_path = f"a/{args.path}" if old else "/dev/null"
    result.new_path = f"b/{args.path}" if new else "/dev/null"
    color = render.use_color(sys.stdout) or os.environ.get("GIT_PAGER_IN_USE") == "true"
    sys.stdout.write(f"diff --xlreview a/{args.path} b/{args.path}\n")
    sys.stdout.write(render.text(result, color=color, limit=args.limit))
    return 0


def cmd_git_setup(args: argparse.Namespace) -> int:
    from . import gitdriver

    try:
        done = gitdriver.setup(global_=args.global_)
    except Exception as exc:
        print(f"xlreview: git setup failed: {exc}", file=sys.stderr)
        return 2
    for line in done:
        print(line)
    print("Now `git diff` shows xlreview's report for .xlsx and .xlsm files.")
    return 0


def cmd_mcp(args: argparse.Namespace) -> int:
    from . import mcp

    mcp.serve()
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="xlreview",
        description="Review what changed in an Excel workbook like a code review.",
    )
    parser.add_argument("--version", action="version", version=f"xlreview {__version__}")
    sub = parser.add_subparsers(dest="command")

    diff = sub.add_parser("diff", help="compare two versions of a workbook")
    diff.add_argument("old", help="the workbook before the edit (.xlsx or .xlsm)")
    diff.add_argument("new", help="the workbook after the edit")
    diff.add_argument("--format", choices=("text", "markdown", "json"), default="text")
    diff.add_argument(
        "--fail-on",
        choices=FAIL_ON,
        default="risk",
        help="exit with 1 when the review finds this (default: risk)",
    )
    diff.add_argument("--limit", type=int, default=20, help="most changes to list (default: 20)")
    color = diff.add_mutually_exclusive_group()
    color.add_argument("--color", dest="color", action="store_true", default=None)
    color.add_argument("--no-color", dest="color", action="store_false")
    diff.set_defaults(func=cmd_diff)

    show_cmd = sub.add_parser("show", help="a short map of one workbook, or the cells of a range")
    show_cmd.add_argument("file")
    show_cmd.add_argument("--cells", metavar="RANGE", help="list the cells of a range, like Sales!B2:D9")
    show_cmd.add_argument("--format", choices=("text", "json"), default="text")
    show_cmd.set_defaults(func=cmd_show)

    conv = sub.add_parser("textconv", help="one line per row, for git's textconv")
    conv.add_argument("file")
    conv.set_defaults(func=cmd_textconv)

    gitdiff = sub.add_parser("gitdiff", help="external diff program for git (see git-setup)")
    for name in ("path", "old_file", "old_hex", "old_mode", "new_file", "new_hex", "new_mode"):
        gitdiff.add_argument(name)
    gitdiff.add_argument("--limit", type=int, default=40)
    gitdiff.set_defaults(func=cmd_gitdiff)

    setup = sub.add_parser("git-setup", help="make git diff use xlreview for .xlsx files")
    setup.add_argument("--global", dest="global_", action="store_true", help="for every repository")
    setup.set_defaults(func=cmd_git_setup)

    server = sub.add_parser("mcp", help="run the MCP server (stdio) for AI agents")
    server.set_defaults(func=cmd_mcp)
    return parser


def main(argv: list[str] | None = None) -> int:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(errors="replace")
    parser = build_parser()
    args = parser.parse_args(argv)
    if not getattr(args, "func", None):
        parser.print_help()
        return 0
    try:
        return args.func(args)
    except (WorkbookError, ValueError) as exc:
        print(f"xlreview: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
