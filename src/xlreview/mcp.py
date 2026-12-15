"""A Model Context Protocol server (stdio), so an agent can review its own spreadsheet edits.

Tools:

* ``describe_workbook``: a map of a workbook (sheets, headers, formula blocks, inputs) to
  plan an edit without dumping every cell.
* ``read_cells``: the formulas and values of a range.
* ``diff_workbooks``: xlreview's review of a copy saved before the edit against the file
  after it, with the risks to fix.

Run it with ``xlreview mcp``. No dependencies beyond xlreview itself.
"""

from __future__ import annotations

import json
import sys
from collections.abc import Callable
from pathlib import Path
from typing import IO, Any

from . import __version__, render, show
from .review import review_books
from .workbook import Workbook, WorkbookError, load

PROTOCOL_VERSIONS = ("2025-06-18", "2025-03-26", "2024-11-05")

INSTRUCTIONS = (
    "Before you edit an Excel workbook, save a copy of it and call describe_workbook to see its "
    "formula blocks and inputs. After the edit, call diff_workbooks with the copy and the edited "
    "file, fix every risk it reports, and tell the user about the warnings you leave."
)

TOOLS = [
    {
        "name": "describe_workbook",
        "description": "Map of an .xlsx workbook: sheets, header rows, blocks of cells that share a "
        "formula, input cells and defined names. Use it before editing.",
        "inputSchema": {
            "type": "object",
            "properties": {"path": {"type": "string", "description": "Path to the .xlsx or .xlsm file"}},
            "required": ["path"],
        },
    },
    {
        "name": "read_cells",
        "description": "Formulas and cached values of a range such as Sales!B2:D9 (500 cells at most).",
        "inputSchema": {
            "type": "object",
            "properties": {
                "path": {"type": "string"},
                "range": {"type": "string", "description": "Like Sales!B2:D9, or B2:D9 for the first sheet"},
            },
            "required": ["path", "range"],
        },
    },
    {
        "name": "diff_workbooks",
        "description": "Review what changed between two versions of a workbook: formula changes "
        "grouped by pattern, inserted and deleted rows, and risks such as a number typed over a "
        "formula or a SUM that misses an inserted row.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "old_path": {"type": "string", "description": "The copy saved before the edit"},
                "new_path": {"type": "string", "description": "The edited workbook"},
                "limit": {"type": "integer", "minimum": 1, "maximum": 200, "default": 50},
            },
            "required": ["old_path", "new_path"],
        },
    },
]


class ToolError(Exception):
    pass


def _book(path: str) -> Workbook:
    file = Path(path).expanduser()
    if not file.is_file():
        raise ToolError(f"workbook not found: {path}")
    try:
        return load(file)
    except WorkbookError as exc:
        raise ToolError(str(exc)) from exc


def describe_workbook(args: dict) -> tuple[str, dict]:
    book = _book(args["path"])
    return show.text(book), show.book_map(book)


def read_cells(args: dict) -> tuple[str, dict]:
    book = _book(args["path"])
    items = show.cells(book, args["range"])
    return show.cells_text(items), {"cells": items}


def diff_workbooks(args: dict) -> tuple[str, dict]:
    old = _book(args["old_path"])
    new = _book(args["new_path"])
    result = review_books(old, new)
    return render.markdown(result, limit=int(args.get("limit", 50))), result.to_dict()


HANDLERS: dict[str, Callable[[dict], tuple[str, dict]]] = {
    "describe_workbook": describe_workbook,
    "read_cells": read_cells,
    "diff_workbooks": diff_workbooks,
}


def handle(message: dict) -> dict | None:
    """Answer one JSON-RPC message; notifications get no answer."""
    method = message.get("method")
    ident = message.get("id")
    if ident is None:
        return None
    params = message.get("params") or {}

    def ok(result: Any) -> dict:
        return {"jsonrpc": "2.0", "id": ident, "result": result}

    if method == "initialize":
        asked = params.get("protocolVersion")
        version = asked if asked in PROTOCOL_VERSIONS else PROTOCOL_VERSIONS[0]
        return ok(
            {
                "protocolVersion": version,
                "capabilities": {"tools": {}},
                "serverInfo": {"name": "xlreview", "version": __version__},
                "instructions": INSTRUCTIONS,
            }
        )
    if method == "ping":
        return ok({})
    if method == "tools/list":
        return ok({"tools": TOOLS})
    if method == "tools/call":
        name = params.get("name")
        handler = HANDLERS.get(name)
        if handler is None:
            return {
                "jsonrpc": "2.0",
                "id": ident,
                "error": {"code": -32602, "message": f"unknown tool {name}"},
            }
        try:
            text, data = handler(params.get("arguments") or {})
        except (ToolError, KeyError, ValueError, TypeError) as exc:
            detail = f"missing argument {exc}" if isinstance(exc, KeyError) else str(exc)
            return ok({"content": [{"type": "text", "text": detail}], "isError": True})
        return ok({"content": [{"type": "text", "text": text}], "structuredContent": data, "isError": False})
    return {"jsonrpc": "2.0", "id": ident, "error": {"code": -32601, "message": f"unknown method {method}"}}


def serve(stdin: IO[str] | None = None, stdout: IO[str] | None = None) -> None:
    """Read one JSON-RPC message per line and write one answer per line."""
    source = stdin or sys.stdin
    sink = stdout or sys.stdout
    for line in source:
        if not line.strip():
            continue
        try:
            message = json.loads(line)
        except json.JSONDecodeError:
            answer: dict | None = {
                "jsonrpc": "2.0",
                "id": None,
                "error": {"code": -32700, "message": "parse error"},
            }
        else:
            answer = handle(message) if isinstance(message, dict) else None
        if answer is not None:
            sink.write(json.dumps(answer, ensure_ascii=False, default=str) + "\n")
            sink.flush()
