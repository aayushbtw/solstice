"""Runs `solstice read --json`, follows its cuts and gives its blocks one at a time."""

import json
import os
import resource
import subprocess
import tempfile
from typing import IO, Any, Callable, Dict, Iterator, List, Optional, Tuple

from package import MIB, Budget

TIMEOUT = 120
MAX_OUTPUT = 512 * MIB
MAX_LINE = 160 * MIB
MAX_DIGITS = 18

BLOCKS = b'"blocks": ['

# A shape is a type, a list with the shape of its items, or a dict with the shape of each field.
SHAPES: Dict[str, Any] = {
    "at": str, "type": str, "text": str, "edit": bool, "level": int, "label": str, "links": [{"text": str, "to": str}], "notes": [str],
    "pictures": [{"alt": str, "part": str}], "looks": [{"kind": str, "text": str, "with": str}], "fields": [{"code": str, "text": str}],
    "mark": str, "on": str, "author": str, "date": str, "about": str, "about_cut": bool, "remark": str, "replies": [{"author": str, "date": str, "text": str}], "resolved": bool,
    "kind": str, "before": str, "paragraph_end": bool, "joined_with": str, "to": str, "from": str, "rows": int, "columns": int, "merged": [str], "pages": str, "shown": bool,
    "alt": str, "part": str, "title": str, "cells": dict,
}
OF_EVERY_BLOCK = "at type text edit"
OF_PARAGRAPH = "level label links notes pictures looks fields"
FIELDS = {
    name: frozenset(f"{OF_EVERY_BLOCK} {fields}".split())
    for name, fields in {
        "heading": OF_PARAGRAPH, "paragraph": OF_PARAGRAPH, "list_item": OF_PARAGRAPH, "footnote": OF_PARAGRAPH + " mark on remark", "endnote": OF_PARAGRAPH + " mark on remark",
        "comment": "on author date about about_cut replies resolved", "change": "on kind author date before paragraph_end joined_with to from", "table": "rows columns merged",
        "text_box": "on", "header": "pages shown", "footer": "pages shown", "picture": "on alt part", "chart": "on kind title part", "diagram": "on part", "equation": "on part",
    }.items()
}
OF_ROW = frozenset(("at", "cells"))
OF_REPORT = {"schema": int, "file": str, "exit": int, "format": str, "places": [str], "shown": [str], "next": str, "holds": dict, "blocks": list, "problems": list, "not_checked": list}
OF_ENTRY = {"part": str, "element": str, "count": int, "characters": int, "reason": str}


class NotCompared(Exception):
    """The output cannot be compared. The message is the reason."""


class SolsticeRefused(NotCompared):
    """Solstice says that it cannot read the file."""


def misfits(value: Any, shape: Any, name: str) -> List[str]:
    """What in a value does not fit its shape."""
    if isinstance(shape, type):
        return [] if type(value) is shape else [f"`{name}` is not of the right type"]
    if isinstance(shape, list):
        if type(value) is not list:
            return [f"`{name}` is not a list"]
        return [fault for item in value for fault in misfits(item, shape[0], name)]
    if type(value) is not dict:
        return [f"`{name}` is not an object"]
    faults = [f"`{name}` has a field `{key}` that the design does not have" for key in value if key not in shape]
    return faults + [fault for key in value if key in shape for fault in misfits(value[key], shape[key], f"{name}.{key}")]


def block_faults(block: Dict[str, Any], is_in_cell: bool) -> List[str]:
    """Types and fields that the design does not have."""
    kind = block.get("type")
    if "cells" in block:
        allowed, kind = OF_ROW, "table row"
    elif kind is None and is_in_cell:
        allowed = FIELDS["paragraph"]
    elif not isinstance(kind, str) or kind not in FIELDS:
        return [f"the block type {kind!r} is not in the design"]
    else:
        allowed = FIELDS[kind]
    faults = [f"a {kind or 'paragraph'} block has the field `{key}` that the design does not have" for key in block if key not in allowed]
    return faults + [fault for key in block if key in allowed for fault in misfits(block[key], SHAPES[key], key)]


def _no_repeats(pairs: List[Tuple[str, Any]]) -> Dict[str, Any]:
    made = dict(pairs)
    if len(made) != len(pairs):
        raise ValueError("a key is there twice")
    return made


def _no_constant(name: str) -> None:
    raise ValueError(f"{name} is not JSON")


def _number(digits: str) -> int:
    if len(digits) > MAX_DIGITS:
        raise ValueError("a number is too long")
    return int(digits)


def _size(line: bytes) -> int:
    """About how much memory the JSON takes once it is read."""
    return 4 * len(line) + 240 * line.count(b"{") + 90 * line.count(b"[") + 50 * line.count(b'"') + 50 * line.count(b",")


def _load(line: bytes, budget: Budget) -> Any:
    budget.check(_size(line))
    try:
        return json.loads(line.decode("utf-8"), object_pairs_hook=_no_repeats, parse_constant=_no_constant, parse_int=_number)
    except (ValueError, RecursionError) as error:
        raise NotCompared(f"bad JSON: {error}")


class Piece:
    """The output of one run. The head and the tail are read at once, the blocks when asked for."""

    def __init__(self, stream: IO[bytes], budget: Budget):
        self.stream = stream
        self.budget = budget
        self.first = self.last = 0
        around: List[bytes] = []
        size = 0
        is_inside = False
        for line in self._lines():
            word = line.strip()
            is_inside = is_inside and word != b"],"
            if is_inside:
                self.last = stream.tell()
                continue
            around.append(line)
            size += 100 + 2 * len(line)
            budget.check(size)
            if word == BLOCKS and not self.first:
                is_inside = True
                self.first = self.last = stream.tell()
        if is_inside:
            raise NotCompared("bad JSON: the list of blocks does not end")
        head = b"".join(around)
        report = _load(head, budget)
        if not isinstance(report, dict):
            raise NotCompared("bad JSON: it is not an object")
        if report.get("blocks"):
            raise NotCompared("bad JSON: the blocks are not on lines of their own")
        self.size = _size(head)
        self.report: Dict[str, Any] = report

    def _lines(self) -> Iterator[bytes]:
        while True:
            line = self.stream.readline(MAX_LINE)
            if not line:
                return
            if len(line) == MAX_LINE:
                raise NotCompared("too large to compare: a line of the output is too long")
            yield line

    def blocks(self) -> Iterator[Dict[str, Any]]:
        self.stream.seek(self.first)
        has_comma = True
        while self.stream.tell() < self.last:
            line = next(self._lines()).strip()
            if not has_comma:
                raise NotCompared("bad JSON: there is no comma between two blocks")
            has_comma = line.endswith(b",")
            block = _load(line[:-1] if has_comma else line, self.budget)
            if not isinstance(block, dict):
                raise NotCompared("bad JSON: a block is not an object")
            self.budget.check_time()
            yield block
        if has_comma and self.last > self.first:
            raise NotCompared("bad JSON: there is a comma after the last block")

    def close(self) -> None:
        self.stream.close()


def check_report(report: Dict[str, Any], kind: str) -> None:
    """Refuses a report that says the file was not read, or that is not one."""
    if report.get("exit") == 2:
        raise SolsticeRefused(f"Solstice refused the file: {_first_problem(report)}")
    faults = misfits(report, OF_REPORT, "the report") + [f"`{name}` is missing" for name in OF_REPORT if name not in report and name != "places"]
    if faults:
        raise NotCompared(f"bad JSON: {faults[0]}")
    if report["exit"] != 0 or report["problems"]:
        raise NotCompared(f"Solstice reports a problem, exit {report['exit']}: {_first_problem(report)}")
    if report["schema"] != 1 or report["format"] != kind:
        raise NotCompared(f"the output has schema {report['schema']} and format {report['format']!r}, not 1 and {kind!r}")


def _first_problem(report: Dict[str, Any]) -> str:
    problems = report.get("problems")
    first = problems[0] if isinstance(problems, list) and problems else {}
    return str(first.get("message", ""))[:300] if isinstance(first, dict) else ""


def _limit_output() -> None:
    resource.setrlimit(resource.RLIMIT_FSIZE, (MAX_OUTPUT, MAX_OUTPUT))


def run(solstice: str, path: str, limit: Optional[int], start: str, budget: Budget, kind: str) -> Piece:
    command = [solstice, "read", "--json"]
    if limit is not None:
        command += ["--limit", str(limit)]
    if start:
        command += ["--from", start]
    out, errors = tempfile.TemporaryFile(), tempfile.TemporaryFile()
    try:
        try:
            status = subprocess.run(command + [path], stdin=subprocess.DEVNULL, stdout=out, stderr=errors, timeout=TIMEOUT, preexec_fn=_limit_output).returncode
        except subprocess.TimeoutExpired:
            raise NotCompared(f"timeout: Solstice ran for over {TIMEOUT} seconds")
        except OSError as error:
            raise NotCompared(f"Solstice cannot be started: {error}")
        errors.seek(0)
        said = " ".join(errors.read(2_000).decode("utf-8", "replace").split())[:300]
        if status == 2 and not start:
            raise SolsticeRefused(f"Solstice refused the file: {said}")
        if status != 0:
            raise NotCompared(f"Solstice ended with exit {status}: {said}")
        out.seek(0)
        piece = Piece(out, budget)
        check_report(piece.report, kind)
        return piece
    except BaseException:
        out.close()
        raise
    finally:
        errors.close()


def saved(path: str, budget: Budget, kind: str) -> Piece:
    """Output of `read --json` that was saved before."""
    stream = open(path, "rb")
    try:
        piece = Piece(stream, budget)
        check_report(piece.report, kind)
        return piece
    except BaseException:
        stream.close()
        raise


def follow(first: Piece, more: Optional[Callable[[str], Piece]], is_place: Callable[[str], bool]) -> Iterator[Piece]:
    """The first piece and all after it. A file has a limited number of places, so this ends."""
    piece = first
    seen = set()
    while True:
        try:
            yield piece
            following = piece.report["next"]
        finally:
            piece.close()
        if not following:
            return
        if more is None:
            raise NotCompared("the saved output is only a part of the file")
        if following in seen:
            raise NotCompared(f"`next` repeats: {following}")
        if not is_place(following):
            raise NotCompared(f"`next` is not a place of the file: {following}")
        seen.add(following)
        piece = more(following)


def full_path(path: str) -> str:
    """A path that a program cannot take for an option."""
    return os.path.abspath(path)
