import io
import json
import subprocess
import sys

from xlreview import mcp

from .test_diff import ROWS, table


def call(name, arguments):
    message = {
        "jsonrpc": "2.0",
        "id": 1,
        "method": "tools/call",
        "params": {"name": name, "arguments": arguments},
    }
    return mcp.handle(message)["result"]


def test_initialize_and_list():
    answer = mcp.handle(
        {"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {"protocolVersion": "2024-11-05"}}
    )
    assert answer["result"]["protocolVersion"] == "2024-11-05"
    assert "diff_workbooks" in answer["result"]["instructions"]
    tools = mcp.handle({"jsonrpc": "2.0", "id": 2, "method": "tools/list"})["result"]["tools"]
    assert [t["name"] for t in tools] == ["describe_workbook", "read_cells", "diff_workbooks"]


def test_notification_gets_no_answer():
    assert mcp.handle({"jsonrpc": "2.0", "method": "notifications/initialized"}) is None


def test_diff_workbooks_reports_risks(make):
    a = make("a.xlsx", {"S": table(ROWS)})
    b = make("b.xlsx", {"S": table(ROWS) | {"D3": 45}})
    result = call("diff_workbooks", {"old_path": str(a), "new_path": str(b)})
    assert result["isError"] is False
    assert "hardcoded-over-formula" in result["content"][0]["text"]
    assert result["structuredContent"]["summary"]["risks"] == 1


def test_describe_and_read(make):
    path = make("a.xlsx", {"S": table(ROWS)})
    described = call("describe_workbook", {"path": str(path)})
    assert "same formula" in described["content"][0]["text"]
    read = call("read_cells", {"path": str(path), "range": "S!D2:D3"})
    assert [c["formula"] for c in read["structuredContent"]["cells"]] == ["=B2*C2", "=B3*C3"]


def test_errors_are_tool_errors(tmp_path):
    missing = call("describe_workbook", {"path": str(tmp_path / "nope.xlsx")})
    assert missing["isError"] is True and "not found" in missing["content"][0]["text"]
    assert call("read_cells", {"path": "x"})["isError"] is True
    unknown = mcp.handle({"jsonrpc": "2.0", "id": 3, "method": "tools/call", "params": {"name": "nope"}})
    assert unknown["error"]["code"] == -32602


def test_serve_reads_lines():
    source = io.StringIO('{"jsonrpc":"2.0","id":1,"method":"ping"}\nnot json\n\n')
    sink = io.StringIO()
    mcp.serve(source, sink)
    answers = [json.loads(line) for line in sink.getvalue().splitlines()]
    assert answers[0]["result"] == {}
    assert answers[1]["error"]["code"] == -32700


def test_stdio_subprocess():
    message = json.dumps({"jsonrpc": "2.0", "id": 7, "method": "tools/list"}) + "\n"
    out = subprocess.run(
        [sys.executable, "-m", "xlreview", "mcp"], input=message, capture_output=True, text=True, timeout=60
    ).stdout
    assert json.loads(out)["id"] == 7
