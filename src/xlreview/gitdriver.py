"""Make ``git diff`` show xlreview's report for .xlsx files.

Git can hand a file type to an external diff program (``diff.<driver>.command``) and can
turn it into text for ``git log -p`` and other commands (``diff.<driver>.textconv``). Both
are wired by ``xlreview git-setup``, which only writes git configuration and a
``.gitattributes`` file.
"""

from __future__ import annotations

import os
import subprocess
from pathlib import Path

PATTERNS = ("*.xlsx", "*.xlsm")
ATTRIBUTE = "diff=xlreview"


def config_commands(global_: bool) -> list[list[str]]:
    scope = ["--global"] if global_ else []
    return [
        ["git", "config", *scope, "diff.xlreview.command", "xlreview gitdiff"],
        ["git", "config", *scope, "diff.xlreview.textconv", "xlreview textconv"],
        ["git", "config", *scope, "diff.xlreview.binary", "true"],
    ]


def global_attributes() -> Path:
    try:
        out = subprocess.run(
            ["git", "config", "--global", "core.attributesFile"], capture_output=True, text=True, check=False
        ).stdout.strip()
    except OSError:
        out = ""
    if out:
        return Path(os.path.expanduser(out))
    base = os.environ.get("XDG_CONFIG_HOME") or os.path.join(os.path.expanduser("~"), ".config")
    return Path(base) / "git" / "attributes"


def add_attributes(path: Path) -> list[str]:
    """Add the xlreview lines to an attributes file. Returns the lines it added."""
    existing = path.read_text(encoding="utf-8").splitlines() if path.exists() else []
    added = [f"{p} {ATTRIBUTE}" for p in PATTERNS if f"{p} {ATTRIBUTE}" not in existing]
    if added:
        path.parent.mkdir(parents=True, exist_ok=True)
        text = "\n".join(existing + added) + "\n"
        path.write_text(text, encoding="utf-8")
    return added


def setup(global_: bool = False, cwd: str | None = None) -> list[str]:
    """Configure git. Returns what was done, one line each."""
    done = []
    for command in config_commands(global_):
        subprocess.run(command, check=True, cwd=cwd, capture_output=True)
        done.append(" ".join(command[:-1]) + f' "{command[-1]}"')
    if global_:
        path = global_attributes()
    else:
        top = subprocess.run(
            ["git", "rev-parse", "--show-toplevel"], check=True, cwd=cwd, capture_output=True, text=True
        ).stdout.strip()
        path = Path(top) / ".gitattributes"
    added = add_attributes(path)
    done.append(f"{path}: " + (", ".join(added) if added else "already set"))
    return done
