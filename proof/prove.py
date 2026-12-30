"""Proves that `solstice read` loses nothing: reads each file on its own and compares it with the JSON."""

import argparse
import gc
import os
import re
import sys
import traceback
from collections import Counter
from typing import Callable, Iterator, List, NamedTuple, Optional, Set

import compare_word
from output import NotCompared, Piece, SolsticeRefused, follow, full_path, run, saved
from package import Budget, Package, Refused, TooLarge
from word import STORIES

EXTENSIONS = (".docx", ".docm", ".dotx", ".dotm")
LIST = os.path.join(os.path.dirname(os.path.abspath(__file__)), "not_read_yet.txt")
OUTCOMES = ("same", "different", "not compared", "refused by both")


class Result(NamedTuple):
    outcome: str
    lines: List[str]
    aside: int = 0


def read_list(path: str) -> Set[str]:
    """The kinds that a reader still only names. A line that no longer means anything is an error."""
    kinds = set()
    with open(path, encoding="utf-8") as lines:
        for number, line in enumerate(lines, 1):
            line = line.strip()
            if not line or line.startswith("#"):
                continue
            found = re.fullmatch(r"(\S+) #[1-9][0-9]*", line)
            if not found or not compare_word.is_known_kind(found.group(1)):
                raise ValueError(f"{os.path.basename(path)}:{number}: this is not `<kind> #<issue>` with a kind that the proof knows: {line}")
            kinds.add(found.group(1))
    return kinds | {root for root, kind in STORIES.items() if f"part:{kind}" in kinds}


def files_in(paths: List[str]) -> Iterator[str]:
    for path in paths:
        if os.path.isdir(path):
            for folder, folders, names in os.walk(path):
                folders.sort()
                yield from (os.path.join(folder, name) for name in sorted(names) if name.casefold().endswith(EXTENSIONS))
        else:
            yield path


def check(path: str, read: Callable[[str, Budget], Piece], is_saved: bool, unread: Set[str]) -> Result:
    """Reads the file twice, once with Solstice and once here, and compares."""
    budget = Budget()
    first: Optional[Piece] = None
    package: Optional[Package] = None
    solstice_refusal = ""
    try:
        try:
            first = read("", budget)
        except SolsticeRefused as refusal:
            solstice_refusal = str(refusal)
        try:
            package = Package(path, budget)
            if first is None:
                compare_word.read_alone(package)
                return Result("not compared", [f"only {solstice_refusal[:1].upper()}{solstice_refusal[1:]}. The proof can read it"])
            piece = first
            done = compare_word.compare(package, piece, lambda is_place: follow(piece, None if is_saved else lambda place: read(place, budget), is_place), unread)
        except Refused as refusal:
            if solstice_refusal:
                return Result("refused by both", [f"refused by both: {refusal}"])
            return Result("not compared", [f"only the proof refused the file: {refusal}"])
        lines = [f"{finding.place}: {finding.message}" for finding in done.findings]
        if done.more:
            lines.append(f"and {done.more} more")
        return Result("different" if lines else "same", lines, done.aside)
    except (NotCompared, TooLarge) as reason:
        return Result("not compared", [str(reason)])
    except MemoryError:
        return Result("not compared", ["too large to compare: there is no memory left"])
    except Exception as error:
        where = traceback.extract_tb(error.__traceback__)[-1]
        return Result("not compared", [f"the proof itself failed: {type(error).__name__}: {error} at {os.path.basename(where.filename)}:{where.lineno}"])
    finally:
        if package:
            package.close()
        if first:
            first.close()


def show(text: str) -> None:
    clean = "".join(char if char.isprintable() else char.encode("unicode_escape", "surrogatepass").decode() for char in text)
    print(clean.encode(sys.stdout.encoding or "utf-8", "backslashreplace").decode(sys.stdout.encoding or "utf-8"), flush=True)


def main(arguments: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="Compares Word files with what `solstice read --json` prints for them.")
    parser.add_argument("--solstice", default="./solstice", metavar="PATH", help="the program to check (default: ./solstice)")
    parser.add_argument("--limit", type=int, metavar="N", help="passed on to `solstice read`; cuts are followed")
    parser.add_argument("--json", metavar="FILE.json", help="compare one Word file with output that was saved before")
    parser.add_argument("--not-read-yet", default=LIST, metavar="FILE", help="the kinds that `read` still only names (default: the list beside this script)")
    parser.add_argument("paths", nargs="+", metavar="FILE_OR_FOLDER")
    options = parser.parse_args(arguments)
    missing = [path for path in [*options.paths, *([options.json] if options.json else [])] if not os.path.exists(path)]
    if missing:
        parser.error(f"there is no file {missing[0]}")
    if options.json and (len(options.paths) != 1 or os.path.isdir(options.paths[0])):
        parser.error("--json needs exactly one Word file")
    try:
        unread = read_list(options.not_read_yet)
    except (OSError, ValueError) as error:
        parser.error(str(error))

    # Nothing here makes garbage in cycles until a file is done.
    gc.disable()
    counts: Counter = Counter()
    aside = 0
    for path in files_in(options.paths):
        def read(place: str, budget: Budget, path: str = path) -> Piece:
            if options.json:
                return saved(options.json, budget, "word")
            return run(options.solstice, full_path(path), options.limit, place, budget, "word")

        result = check(path, read, bool(options.json), unread)
        gc.collect()
        counts[result.outcome] += 1
        aside += result.aside
        for line in result.lines:
            show(f"{path}: {'not compared: ' if result.outcome == 'not compared' else ''}{line}")
    show(f"set aside: {aside} characters in document properties, custom data and copies of diagrams")
    show(", ".join(f"{counts[outcome]} {outcome}" for outcome in OUTCOMES))
    return 0 if counts["same"] and not counts["different"] and not counts["not compared"] else 1


if __name__ == "__main__":
    sys.exit(main())
