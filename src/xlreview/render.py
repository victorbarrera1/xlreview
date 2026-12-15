"""Reports: plain text for the terminal, Markdown for pull requests, JSON for programs.

The text report uses ASCII only, so it prints the same on any Windows console.
"""

from __future__ import annotations

import json
import os
from pathlib import Path

from .diff import Change, Item, Review

RED, GREEN, YELLOW, CYAN, GRAY, BOLD, RESET = "31", "32", "33", "36", "90", "1", "0"

TITLES = {
    "sheet_added": ("+", "sheet added"),
    "sheet_removed": ("-", "sheet removed"),
    "sheet_renamed": ("~", "sheet renamed"),
    "rows_inserted": ("+", "inserted"),
    "rows_deleted": ("-", "deleted"),
    "hardcoded": ("!", "number over formula"),
    "formula_changed": ("~", "formula changed"),
    "formula_added": ("~", "formula replaces value"),
    "formula_cleared": ("-", "formula deleted"),
    "cell_added": ("+", "added"),
    "cell_cleared": ("-", "cleared"),
    "input_changed": ("~", "input changed"),
    "name_changed": ("~", "name changed"),
}


def use_color(stream) -> bool:
    if os.environ.get("NO_COLOR"):
        return False
    if os.environ.get("FORCE_COLOR"):
        return True
    return hasattr(stream, "isatty") and stream.isatty()


class Painter:
    def __init__(self, color: bool):
        self.color = color

    def __call__(self, text: str, code: str) -> str:
        return f"\033[{code}m{text}\033[0m" if self.color and text else text


def _plural(n: int, word: str) -> str:
    return f"{n} {word}" if n == 1 else f"{n} {word}s"


def headline(review: Review) -> str:
    parts = []
    if review.risk_count or review.warning_count:
        parts.append(f"{_plural(review.risk_count, 'risk')}, {_plural(review.warning_count, 'warning')}")
    else:
        parts.append("no risks")
    edits = [c for c in review.changes if c.kind != "value_changed"]
    cells = sum(
        c.count for c in edits if c.kind not in ("rows_inserted", "rows_deleted") and "sheet" not in c.kind
    )
    parts.append(f"{_plural(len(edits), 'change')} ({_plural(cells, 'cell')})")
    for kind, word in (("rows_inserted", "row inserted"), ("rows_deleted", "row deleted")):
        n = review.count(kind)
        if n:
            parts.append(_plural(n, word.split()[0]) + " " + word.split()[1])
    return " | ".join(parts)


def _where(change: Change) -> str:
    if change.kind in ("rows_inserted", "rows_deleted"):
        word = "row" if change.count == 1 else "rows"
        return f"{word} {change.where}"
    if change.kind.startswith("sheet") or change.kind == "name_changed":
        return change.where
    return change.where


def _arrow(old: str | None, new: str | None) -> str:
    if old is None:
        return new or ""
    if new is None:
        return old
    return f"{old} -> {new}"


def _change_line(change: Change, paint: Painter) -> str:
    mark, title = TITLES[change.kind]
    color = {"+": GREEN, "-": RED, "~": CYAN, "!": RED}[mark]
    if change.count > 1 and change.kind not in ("rows_inserted", "rows_deleted"):
        title += f" ({change.count} cells)"
    elif change.kind in ("rows_inserted", "rows_deleted") and change.count > 1:
        title += f" ({change.count})"
    if change.kind == "sheet_renamed":
        detail = f"{change.old} -> {change.new}"
    elif change.kind in ("rows_inserted", "rows_deleted"):
        detail = change.new if change.kind == "rows_inserted" else change.old
    else:
        detail = _arrow(change.old, change.new)
    label = paint(f"  [{change.label}]", GRAY) if change.label else ""
    return f"  {paint(mark, color)} {_where(change):<12} {paint(title, color)}  {detail}{label}"


def _item_line(item: Item, paint: Painter) -> str:
    label = paint(f"  [{item.label}]", GRAY) if item.label else ""
    return f"      {item.where:<10} {_arrow(item.old, item.new)}{label}"


def text(review: Review, color: bool = False, limit: int = 20) -> str:
    paint = Painter(color)
    lines = [
        paint("xlreview", BOLD) + f"  {Path(review.old_path).name} -> {Path(review.new_path).name}",
        headline(review),
    ]
    if review.risks:
        lines += ["", paint("RISKS", BOLD)]
        for risk in review.risks:
            color_code = RED if risk.severity == "risk" else YELLOW
            where = f"{review_ref(risk.sheet, risk.where)}" if risk.sheet else "workbook"
            lines.append(f"  {paint(f'{risk.severity.upper():<7}', color_code)} {where}  {risk.message}")
            lines.append(f"          {paint(risk.rule, GRAY)}")
    edits = [c for c in review.changes if c.kind != "value_changed"]
    if edits:
        lines += ["", paint("CHANGES", BOLD)]
        current = None
        shown = 0
        for change in edits:
            if shown >= limit:
                lines.append(paint(f"  ... and {len(edits) - shown} more changes (use --limit)", GRAY))
                break
            sheet = change.sheet or "(workbook)"
            if sheet != current:
                lines.append(paint(sheet, BOLD))
                current = sheet
            lines.append(_change_line(change, paint))
            shown += 1
            if change.count > 1 and change.kind in (
                "input_changed",
                "rows_inserted",
                "rows_deleted",
                "hardcoded",
            ):
                for item in change.items[:5]:
                    lines.append(_item_line(item, paint))
                if len(change.items) > 5:
                    lines.append(paint(f"      ... {len(change.items) - 5} more", GRAY))
    impact = impact_items(review)
    if impact:
        lines += ["", paint("IMPACT", BOLD) + paint("  saved values that changed", GRAY)]
        for sheet, item in impact[:limit]:
            label = paint(f"  [{item.label}]", GRAY) if item.label else ""
            lines.append(f"  {review_ref(sheet, item.where):<16} {_arrow(item.old, item.new)}{label}")
        if len(impact) > limit:
            lines.append(paint(f"  ... and {len(impact) - limit} more", GRAY))
    if not review.changes:
        lines += ["", "The workbooks have the same formulas and values."]
    return "\n".join(lines) + "\n"


def review_ref(sheet: str | None, where: str | None) -> str:
    if not sheet:
        return where or ""
    if where is None:
        return sheet
    from .refs import quote

    return f"{quote(sheet)}!{where}"


def impact_items(review: Review) -> list[tuple[str, Item]]:
    """Formulas whose saved value changed, final results (read by no other formula) first."""
    items = [(c.sheet, i) for c in review.changes if c.kind == "value_changed" for i in c.items]
    return sorted(items, key=lambda pair: not pair[1].final)


def _md(text: str | None) -> str:
    return "" if text is None else "`" + text.replace("`", "'") + "`"


def markdown(review: Review, limit: int = 50) -> str:
    out = [f"### xlreview: {_md(Path(review.old_path).name)} -> {_md(Path(review.new_path).name)}", ""]
    out.append(f"**{headline(review)}**")
    if review.risks:
        out += ["", "#### Risks", ""]
        for risk in review.risks:
            where = review_ref(risk.sheet, risk.where) if risk.sheet else "workbook"
            badge = "**RISK**" if risk.severity == "risk" else "warning"
            out.append(f"- {badge} {_md(where)}: {risk.message} ({risk.rule})")
    edits = [c for c in review.changes if c.kind != "value_changed"]
    if edits:
        out += [
            "",
            "#### Changes",
            "",
            "| Sheet | Where | Change | Before | After |",
            "|---|---|---|---|---|",
        ]
        for change in edits[:limit]:
            title = TITLES[change.kind][1]
            if change.count > 1:
                title += f" ({change.count})"
            old, new = change.old, change.new
            if change.kind == "rows_inserted":
                old = None
            cells = [change.sheet, _where(change), title, _md(old), _md(new)]
            out.append("| " + " | ".join(c.replace("|", "\\|") for c in cells) + " |")
        if len(edits) > limit:
            out.append(f"\n... and {len(edits) - limit} more changes.")
    impact = impact_items(review)
    if impact:
        out += ["", "#### Impact (saved values)", ""]
        for sheet, item in impact[:limit]:
            label = f" ({item.label})" if item.label else ""
            out.append(f"- {_md(review_ref(sheet, item.where))}{label}: {item.old} -> {item.new}")
    return "\n".join(out) + "\n"


def as_json(review: Review) -> str:
    return json.dumps(review.to_dict(), indent=2, ensure_ascii=False) + "\n"
