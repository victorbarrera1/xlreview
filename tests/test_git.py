import shutil
import subprocess
import sys
from pathlib import Path

import pytest

from xlreview import gitdriver
from xlreview.cli import main

from .test_diff import ROWS, table

needs_git = pytest.mark.skipif(shutil.which("git") is None, reason="git is not installed")


def test_textconv(make, capsys):
    path = make("a.xlsx", {"S": table(ROWS)})
    assert main(["textconv", str(path)]) == 0
    assert "2: A2=Ant | B2=1 | C2=10 | D2==B2*C2" in capsys.readouterr().out


def test_gitdiff_takes_gits_seven_arguments(make, capsys):
    a = make("a.xlsx", {"S": table(ROWS)})
    b = make("b.xlsx", {"S": table(ROWS, "=B{r}*C{r}*2")})
    args = ["gitdiff", "book.xlsx", str(a), "abc", "100644", str(b), "def", "100644"]
    assert main(args) == 0
    out = capsys.readouterr().out
    assert out.startswith("diff --xlreview a/book.xlsx b/book.xlsx\nxlreview  book.xlsx -> book.xlsx")
    assert "formula changed (4 cells)" in out


def test_gitdiff_never_fails_so_git_keeps_going(tmp_path, capsys):
    bad = tmp_path / "bad.xlsx"
    bad.write_text("not a workbook")
    assert main(["gitdiff", "bad.xlsx", "/dev/null", ".", ".", str(bad), ".", "100644"]) == 0
    assert "could not read" in capsys.readouterr().out


def test_attributes_are_added_once(tmp_path):
    path = tmp_path / ".gitattributes"
    path.write_text("*.png binary\n")
    assert gitdriver.add_attributes(path) == ["*.xlsx diff=xlreview", "*.xlsm diff=xlreview"]
    assert gitdriver.add_attributes(path) == []
    assert path.read_text() == "*.png binary\n*.xlsx diff=xlreview\n*.xlsm diff=xlreview\n"


@needs_git
def test_git_diff_uses_xlreview(make, tmp_path):
    repo = tmp_path / "repo"
    repo.mkdir()

    def git(*args):
        return subprocess.run(["git", *args], cwd=repo, check=True, capture_output=True, text=True).stdout

    git("init", "-q")
    git("config", "user.email", "test@example.com")
    git("config", "user.name", "Test")
    assert gitdriver.setup(cwd=str(repo))[-1].endswith("*.xlsx diff=xlreview, *.xlsm diff=xlreview")
    # Point git at this Python, since the test environment may not have xlreview on PATH.
    command = f'"{Path(sys.executable).as_posix()}" -m xlreview gitdiff'
    git("config", "diff.xlreview.command", command)
    shutil.copy(make("v1.xlsx", {"S": table(ROWS)}), repo / "book.xlsx")
    git("add", ".")
    git("commit", "-qm", "v1")
    shutil.copy(make("v2.xlsx", {"S": table(ROWS) | {"D3": 45}}), repo / "book.xlsx")
    out = git("diff")
    assert "diff --xlreview a/book.xlsx b/book.xlsx" in out
    assert "hardcoded-over-formula" in out
