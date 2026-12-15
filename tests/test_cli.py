import json

from xlreview import __version__
from xlreview.cli import main

from .test_diff import ROWS, table


def pair(make):
    a = make("a.xlsx", {"S": table(ROWS)})
    b = make("b.xlsx", {"S": table(ROWS) | {"D3": 45}})
    return str(a), str(b)


def test_version(capsys):
    try:
        main(["--version"])
    except SystemExit as exc:
        assert exc.code == 0
    assert __version__ in capsys.readouterr().out


def test_diff_fails_on_risks_by_default(make, capsys):
    a, b = pair(make)
    assert main(["diff", a, b, "--no-color"]) == 1
    out = capsys.readouterr().out
    assert "hardcoded-over-formula" in out and "\033[" not in out


def test_fail_on_never_and_change(make):
    a, b = pair(make)
    assert main(["diff", a, b, "--fail-on", "never"]) == 0
    assert main(["diff", a, a, "--fail-on", "change"]) == 0
    assert main(["diff", a, b, "--fail-on", "change"]) == 1


def test_json_and_markdown_formats(make, capsys):
    a, b = pair(make)
    main(["diff", a, b, "--format", "json"])
    assert json.loads(capsys.readouterr().out)["summary"]["risks"] == 1
    main(["diff", a, b, "--format", "markdown"])
    assert capsys.readouterr().out.startswith("### xlreview:")


def test_a_new_file_against_dev_null(make, capsys):
    _, b = pair(make)
    assert main(["diff", "/dev/null", b, "--fail-on", "never"]) == 0
    assert "sheet added" in capsys.readouterr().out


def test_show_map_cells_and_json(make, capsys):
    _, b = pair(make)
    assert main(["show", b]) == 0
    assert "formulas:" in capsys.readouterr().out
    assert main(["show", b, "--cells", "S!D3"]) == 0
    assert capsys.readouterr().out == "S!D3  45\n"
    main(["show", b, "--format", "json"])
    assert json.loads(capsys.readouterr().out)["sheets"][0]["name"] == "S"


def test_unreadable_files_exit_with_2(tmp_path, capsys):
    assert main(["diff", str(tmp_path / "x.xlsx"), str(tmp_path / "y.xlsx")]) == 2
    assert "file not found" in capsys.readouterr().err


def test_no_command_prints_help(capsys):
    assert main([]) == 0
    assert "usage: xlreview" in capsys.readouterr().out
