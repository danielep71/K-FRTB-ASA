"""Compare another implementation's results with a benchmark case (#444, #445).

Both files have the columns of the case's results.csv (docs/benchmark.md):
level, risk_class, component, scenario, bucket, name, measure, value, note.
A row is keyed by everything but value and note. Two values match when they
differ by at most max(0.01, 1e-6 * |mine|). Text values (SBM_SCENARIO) match
when equal.

    python3 tools/compare_benchmark.py CASE_DIR THEIR_RESULTS [--out DIFF_CSV]

It prints, per level, the rows compared, matched and different, the rows only
one side has, and every difference. The exit code is 0 when every shared row
matches, 1 otherwise; rows only one side has are reported, not failed, since
scope differences are classified by hand.
"""

from __future__ import annotations

import argparse
import csv
from collections.abc import Sequence
from dataclasses import dataclass
from pathlib import Path

KEY_COLUMNS = ("level", "risk_class", "component", "scenario", "bucket", "name", "measure")
LEVELS = ("risk_class", "bucket", "drc_obligor", "drc_bucket", "summary")
ABSOLUTE_TOLERANCE = 0.01
RELATIVE_TOLERANCE = 1e-6

Key = tuple[str, ...]


@dataclass(frozen=True)
class Difference:
    key: Key
    mine: str
    theirs: str
    note_mine: str
    note_theirs: str

    @property
    def gap(self) -> float | None:
        try:
            return float(self.theirs) - float(self.mine)
        except ValueError:
            return None


@dataclass
class Comparison:
    compared: dict[str, int]
    matched: dict[str, int]
    differences: list[Difference]
    only_mine: list[Key]
    only_theirs: list[Key]


def read_results(path: Path) -> dict[Key, tuple[str, str]]:
    with path.open(newline="", encoding="utf-8") as handle:
        rows = list(csv.DictReader(handle))
    results: dict[Key, tuple[str, str]] = {}
    for row in rows:
        key = tuple(row[column] for column in KEY_COLUMNS)
        if key in results:
            raise ValueError(f"{path}: duplicate row {key}")
        results[key] = (row["value"], row["note"])
    return results


def values_match(mine: str, theirs: str) -> bool:
    try:
        a, b = float(mine), float(theirs)
    except ValueError:
        return mine == theirs
    return abs(a - b) <= max(ABSOLUTE_TOLERANCE, RELATIVE_TOLERANCE * abs(a))


def compare(mine: dict[Key, tuple[str, str]], theirs: dict[Key, tuple[str, str]]) -> Comparison:
    compared = dict.fromkeys(LEVELS, 0)
    matched = dict.fromkeys(LEVELS, 0)
    differences = []
    for key in sorted(mine.keys() & theirs.keys()):
        level = key[0]
        compared[level] = compared.get(level, 0) + 1
        if values_match(mine[key][0], theirs[key][0]):
            matched[level] = matched.get(level, 0) + 1
        else:
            differences.append(Difference(key, mine[key][0], theirs[key][0], mine[key][1], theirs[key][1]))
    return Comparison(compared, matched, differences, sorted(mine.keys() - theirs.keys()),
                      sorted(theirs.keys() - mine.keys()))


def _label(key: Key) -> str:
    return " ".join(part for part in key if part)


def report(result: Comparison) -> str:
    lines = ["| Level | Compared | Matched | Different |", "| --- | ---: | ---: | ---: |"]
    for level in result.compared:
        different = result.compared[level] - result.matched[level]
        lines.append(f"| {level} | {result.compared[level]} | {result.matched[level]} | {different} |")
    lines += ["", f"Only in my results: {len(result.only_mine)}",
              *[f"- {_label(key)}" for key in result.only_mine],
              f"Only in theirs: {len(result.only_theirs)}",
              *[f"- {_label(key)}" for key in result.only_theirs],
              "", f"Differences beyond the tolerance: {len(result.differences)}"]
    for item in result.differences:
        gap = item.gap
        shown = f"{gap:+.6g}" if gap is not None else "text"
        lines.append(f"- {_label(item.key)}: mine {item.mine}, theirs {item.theirs} ({shown})")
    return "\n".join(lines)


def write_differences(path: Path, result: Comparison) -> None:
    with path.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle, lineterminator="\n")
        writer.writerow([*KEY_COLUMNS, "mine", "theirs", "gap", "note_mine", "note_theirs"])
        for item in result.differences:
            gap = item.gap
            writer.writerow([*item.key, item.mine, item.theirs, "" if gap is None else repr(gap),
                             item.note_mine, item.note_theirs])


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0] if __doc__ else None)
    parser.add_argument("case_dir", type=Path, help="folder written by tools/export_benchmark_case.py")
    parser.add_argument("theirs", type=Path, help="the other implementation's results.csv")
    parser.add_argument("--out", type=Path, help="write the differences as CSV")
    args = parser.parse_args(argv)
    result = compare(read_results(args.case_dir / "results.csv"), read_results(args.theirs))
    print(report(result))
    if args.out:
        write_differences(args.out, result)
    return 0 if not result.differences else 1


if __name__ == "__main__":
    raise SystemExit(main())
