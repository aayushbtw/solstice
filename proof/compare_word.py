"""Compares what a Word file holds with the blocks of `solstice read --json`."""

import hashlib
import itertools
import json
import re
from collections import Counter
from typing import Any, Callable, Dict, Iterable, Iterator, List, NamedTuple, Optional, Sequence, Set, Tuple

from output import OF_ENTRY, NotCompared, Piece, block_faults, misfits
from package import Budget, Name, Names, Package, Refused, attributes_of
from word import (
    ALWAYS, CODE, DATA_PARTS, DRAWING_PREFIXES, FITS, MARKS, NO_CONTENT_PARTS, OTHER_KINDS, PART_KINDS, REMARKS, SET_ASIDE_PARTS, SPECIAL, STANDARD, STORIES, Cell, Contents, Deleted,
    Equation, Group, Holder, Link, Paragraph, Part, Picture, Reading, RowChange, Spot, Story, Table, Walk, bare, first_reading, letters, link_of, matches,
)

PLACE = re.compile(r"(?:(.+)\.)?([pt])([1-9][0-9]{0,8})(?:!([A-Z]{0,8})([1-9][0-9]{0,8}))?")
QUOTED = re.compile(r"(#?)'((?:[^']|'')+)'(?=\.[pt][1-9])")
MAX_FINDINGS = 200


class Finding(NamedTuple):
    place: str
    message: str


class Place(NamedTuple):
    spot: Spot
    column: str
    row: int


def short(text: str) -> str:
    return json.dumps(text if len(text) <= 60 else text[:60] + "...", ensure_ascii=False)


def unquoted(value: Any, name: str = "at") -> Any:
    """A block, or a place, with the bare names of parts: `'hdr1'.p1` is `hdr1.p1`."""
    if isinstance(value, dict):
        return {key: unquoted(item, key) for key, item in value.items()}
    if isinstance(value, list):
        return [unquoted(item, name) for item in value]
    found = QUOTED.match(value) if isinstance(value, str) and name in ("at", "on", "notes", "to") else None
    return found.group(1) + found.group(2).replace("''", "'") + value[found.end():] if found and bool(found.group(1)) == (name == "to") else value


def differ(file_text: str, output_text: str) -> str:
    """Both texts around the first character that is not the same."""
    at = 0
    step = 1 << 12
    while file_text[at:at + step] == output_text[at:at + step] and at < len(file_text):
        at += step
    while at < min(len(file_text), len(output_text)) and file_text[at] == output_text[at]:
        at += 1
    start = max(0, at - 20)
    lead = "..." if start else ""
    return f"the file has {short(lead + file_text[start:start + 80])}, the output has {short(lead + output_text[start:start + 80])}"


def date_fits(date: str, dates: Set[str]) -> bool:
    return date in dates or len(date) >= 10 and any(known.startswith(date) for known in dates)


def in_order(said: Sequence[Any], known: Sequence[Any], fits: Callable[[Any, Any], bool], is_required: Callable[[Any], bool], budget: Budget) -> bool:
    """Whether the output has all that is required, in the order of the file, and nothing else."""
    places = {0}
    for item in said:
        after = set()
        is_open = False
        last = max(places, default=0)
        for place in range(min(places, default=len(known)), len(known)):
            budget.work(3)
            is_open = is_open or place in places
            if not is_open and place > last:
                break
            if is_open and fits(item, known[place]):
                after.add(place + 1)
            is_open = is_open and not is_required(known[place])
        places = after
    return bool(places) and not any(map(is_required, known[max(places):]))


def is_known_kind(name: str) -> bool:
    return name in STANDARD or name in ALWAYS or name in OTHER_KINDS or name.startswith("part:") and name[5:] in PART_KINDS


class Told:
    """The changes that the output lists for one place, kind and author."""

    __slots__ = ("texts", "dates", "has_end")

    def __init__(self) -> None:
        self.texts: List[str] = []
        self.dates: Set[str] = set()
        self.has_end = False


class Pictures(NamedTuple):
    """The pictures of one paragraph in the file, and in the output: with the paragraph and as blocks."""

    known: List[Picture]
    listed: List[Tuple[str, str]]
    blocks: List[Tuple[str, str]]


class Comparison:
    def __init__(self, package: Package, report: Dict[str, Any], unread: Set[str]):
        self.package, self.report, self.unread, self.budget = package, report, unread, package.budget
        self.findings: List[Finding] = []
        self.more = self.aside = 0
        self.named: Dict[str, Dict[str, Tuple[int, int]]] = {}
        self.entries: List[Dict[str, Any]] = []
        self.named_parts: Set[str] = set()
        self.read_entries()
        self.contents = Contents(package, unread, self.named_parts)
        self.walks: Dict[str, Walk] = {}
        self.reached: Set[str] = set()
        self.custom: Set[str] = set()
        self.side: Set[str] = set()
        self.stories: Dict[str, Story] = {}
        self.changes: Dict[Tuple[str, str, str], Told] = {}
        self.box_texts: Dict[str, List[str]] = {}
        self.equations: Dict[str, List[str]] = {}
        self.pictures: Dict[int, Pictures] = {}
        self.said_boxes: Counter = Counter()
        self.repeated_boxes: Counter = Counter()
        self.last_line = b""
        """The last line of a header, a footer or a text box."""
        self.said_sections: Counter = Counter()
        self.orders: Dict[Tuple[str, int, int, int], int] = {}
        self.section = ""
        self.note_line: Optional[Dict[str, Any]] = None
        """The block with the mark of a note that holds only tables. The first of them has to follow."""
        self.hosts: Set[int] = set()

    def find_fault(self, place: str, message: str) -> None:
        if len(self.findings) < MAX_FINDINGS:
            self.findings.append(Finding(place, message))
        else:
            self.more += 1

    # The file

    def read_entries(self) -> None:
        """What `not_checked` names, by part. The walk needs it to know which content is excused."""
        seen: Set[Tuple[str, str]] = set()
        for entry in self.report.get("not_checked", []):
            faults = misfits(entry, OF_ENTRY, "not_checked")
            part = entry.get("part") if isinstance(entry, dict) else None
            if faults or not part:
                self.find_fault("not_checked", faults[0] if faults else "an entry names no part")
                continue
            name = entry.get("element", "")
            self.budget.keep(500)
            if (part, name) in seen:
                self.find_fault("not_checked", f"{part} {name} is there twice")
            elif part not in self.package.entries:
                self.find_fault("not_checked", f"the file has no part {part}")
            elif name:
                self.named.setdefault(part, {})[name] = entry.get("count", 0), entry.get("characters", 0)
                self.entries.append(entry)
            else:
                self.named_parts.add(part)
                self.entries.append(entry)
            seen.add((part, name))

    def read_file(self) -> None:
        package = self.package
        main = next((relation.part for relation in package.relations("").values() if relation.kind == "officeDocument" and relation.part), None)
        if not main:
            raise Refused("it has no main document")
        glossaries: Set[str] = set()
        chunks: Set[str] = set()
        for part in package.entries:
            for relation in package.relations(part).values() if not part.endswith(".rels") else ():
                group = {"glossaryDocument": glossaries, "aFChunk": chunks, "customXml": self.custom, "customXmlProps": self.custom}.get(relation.kind)
                if group is not None and relation.part:
                    group.add(relation.part)
        self.reached = package.reachable("", glossaries)
        for glossary in glossaries:
            self.side |= package.reachable(glossary) - self.reached - {glossary}
        for part in sorted(package.entries, key=lambda name: (name != main, name)):
            if not package.is_xml(part) or part in chunks or self.is_image(part):
                continue
            roots = {"w:document"} if part == main else set() if part in self.side else set(STORIES) - {"w:document"}
            walk = self.walks[part] = Walk(self.contents, part, self.named.get(part, {}), roots, part in self.named_parts).run()
            if part == main and not walk.story:
                raise Refused("its main part is not a Word document")
        for story in self.contents.stories.values():
            if story.prefix in self.stories:
                raise NotCompared(f"two parts have the name {story.prefix[:-1]}, so a place can mean either")
            self.stories[story.prefix] = story

    def is_image(self, part: str) -> bool:
        return self.package.types.get(part, "").startswith("image/")

    def find(self, text: str) -> Optional[Place]:
        """The paragraph or table with this place, or None when the file does not have it."""
        found = PLACE.fullmatch(unquoted(text))
        story = self.stories.get((found.group(1) + "." if found.group(1) else "") if found else "?")
        if not found or not story:
            return None
        spots: List[Any] = story.paragraphs if found.group(2) == "p" else story.tables
        number, column, row = int(found.group(3)), found.group(4) or "", int(found.group(5) or 0)
        if number > len(spots) or row and (found.group(2) == "p" or row > len(spots[number - 1].rows)):
            return None
        return Place(spots[number - 1], column, row)

    def is_place(self, text: str) -> bool:
        return self.find(text) is not None

    # The blocks

    def add_pieces(self, pieces: Iterable[Piece]) -> None:
        for number, piece in enumerate(pieces):
            self.budget.check_time()
            for name in ("file", "places", "holds", "not_checked"):
                if piece.report.get(name) != self.report.get(name):
                    self.find_fault(name, "it is not the same in every piece of the output")
            blocks = map(unquoted, piece.blocks())
            for block in self.without_repeats(blocks) if number else blocks:
                self.add_block(block, None)

    def without_repeats(self, blocks: Iterator[Dict[str, Any]]) -> Iterator[Dict[str, Any]]:
        """After a cut in a table, its line and its first row are printed again, and maybe the line of the header or text box that it is in."""
        block = next(blocks, None)
        if block and self.last_line == digest(block):
            if block["type"] == "text_box":
                self.repeated_boxes[block["on"]] += 1
            block = next(blocks, None)
        found = self.find(block["at"]) if block and block.get("type") == "table" and isinstance(block.get("at"), str) else None
        if block and found and isinstance(found.spot, Table) and found.spot.line == digest(block):
            table = found.spot
            block = next(blocks, None)
            if block and table.head == digest(block):
                block = next(blocks, None)
        if block:
            yield block
            yield from blocks

    def add_block(self, block: Any, cell: Optional[Cell]) -> None:
        if not isinstance(block, dict):
            return self.find_fault(cell.place() if cell else "blocks", "a block is not an object")
        faults = block_faults(block, cell is not None)
        place = str(block.get("at") or block.get("on") or "blocks")
        for fault in faults:
            self.find_fault(place, fault)
        kind = "row" if "cells" in block else block.get("type", "paragraph")
        if faults:
            return
        if kind in ("table", "picture", "header", "footer") and block.get("text"):
            self.find_fault(place, f"the {kind} block has the text {short(block['text'])}, which is not a text of the file there")
        if kind in ("comment", "change", "picture", "equation", "text_box", "header", "footer") and block.get("at") and not self.find(block["at"]):
            self.find_fault(place, "the file has no such place")
        if kind in ("chart", "diagram"):
            raise NotCompared(f"the proof cannot compare a block of the type {kind} yet")
        line, self.note_line = self.note_line, None
        if kind in ("footnote", "endnote") and "at" not in block:
            self.note_line = block
        else:
            BLOCKS[kind](self, block, cell)
        self.check_note_line(line, block)

    def check_note_line(self, line: Optional[Dict[str, Any]], block: Dict[str, Any]) -> None:
        """A note without a paragraph of its own has a block with its mark, right before its first table."""
        found = self.find(block.get("at", "")) if block.get("type") == "table" else None
        table = found.spot if found and isinstance(found.spot, Table) else None
        holder = table.holder if table and table.holder and table.holder.table is table and table.holder.kind != "comment" and table.holder.has_only_tables() else None
        if holder and table and not line:
            self.find_fault(table.place(), f"the {holder.kind} holds only tables, and no block with its mark comes before them")
        elif line and (not holder or line["type"] != holder.kind or not line.get("mark") or line.get("text")):
            self.find_fault(line.get("on") or "blocks", f"a {line['type']} block without a place has to have a mark and no text, and to stand before the first table of a note that holds only tables")
        elif line and holder and table:
            self.check_note(holder, line, table.place(), True)

    def is_in_place(self, spot: Spot, cell: Optional[Cell]) -> bool:
        """What belongs in a cell is in that cell. A text box may follow its table."""
        if spot.cell is cell:
            return True
        if cell is None and spot.cell:
            table = spot.cell.table
            return table.is_excused and not table.is_printed
        while spot.box and not spot.cell:
            spot = spot.box
        return spot.cell is cell

    def check_position(self, spot: Spot, block: Dict[str, Any], cell: Optional[Cell]) -> None:
        place = block["at"]
        if not self.is_in_place(spot, cell):
            self.find_fault(place, f"it is printed {'in ' + cell.place() if cell else 'outside its table'}, the file has it {'in ' + spot.cell.place() if spot.cell else 'outside'}")
        if spot.is_copy and not spot.is_needed if isinstance(spot, Paragraph) else spot.is_skipped and not self.holds_needed(spot):
            self.find_fault(place, "it is a second copy for older programs, so its text is printed twice")
        if spot.box and not spot.cell and not spot.is_skipped:
            if id(spot.box) not in self.hosts:
                self.find_fault(place, f"it is in a text box on {spot.box.place()}, but no `text_box` block says so before it")
        elif not spot.box and not spot.holder:
            self.hosts.clear()
        if not (spot.box and spot.is_skipped):
            key = self.order_key(spot, cell)
            if spot.order < self.orders.get(key, 0):
                self.find_fault(place, "it is out of order")
            self.budget.keep(0 if key in self.orders else 250)
            self.orders[key] = max(spot.order, self.orders.get(key, 0))
        kind = spot.story.kind
        if kind in ("header", "footer") and cell is None and self.section != kind:
            self.find_fault(place, f"it is in a page {kind}, but no `{kind}` block says so before it")

    def order_key(self, spot: Spot, cell: Optional[Cell]) -> Tuple[str, int, int, int]:
        """What has to be in the order of the file: a part, but each note, cell and text box by itself."""
        return spot.story.part, id(cell), id(spot.box), id(spot.holder)

    def holds_needed(self, table: Table) -> bool:
        self.budget.work(len(table.story.paragraphs))
        return any(paragraph.is_needed and paragraph.cell and paragraph.cell.table is table for paragraph in table.story.paragraphs)

    def add_paragraph(self, block: Dict[str, Any], cell: Optional[Cell]) -> None:
        place = block.get("at", "")
        found = self.find(place)
        if not found or not isinstance(found.spot, Paragraph):
            return self.find_fault(place or "blocks", f"the file has no such paragraph. The output has {short(block.get('text', ''))}")
        paragraph = found.spot
        if paragraph.is_printed:
            return self.find_fault(place, "the paragraph is printed twice")
        paragraph.is_printed = True
        self.check_position(paragraph, block, cell)
        kind, story = block.get("type"), paragraph.story
        if kind is not None and kind not in FITS[story.kind] or story.kind == "comments":
            self.find_fault(place, f"a paragraph of {story.part} is printed as {kind}")
        if kind in ("footnote", "endnote"):
            if paragraph.holder:
                self.check_note(paragraph.holder, block, place, paragraph.holder.paragraphs[0] is paragraph)
        for fault in [*self.text_faults(paragraph, block), *self.belonging_faults(paragraph, block)]:
            self.find_fault(place, fault)

    def check_note(self, holder: Holder, block: Dict[str, Any], place: str, is_first: bool) -> None:
        """A note is on the paragraph that refers to it. A mark refers to the first note with its id."""
        key = holder.kind, holder.id
        homes = self.contents.references.get(key, []) if self.contents.notes.get(key) is holder else []
        on = block.get("on", "")
        if on and not self.is_around(on, homes):
            self.find_fault(place, f"the {holder.kind} is on {on}, the file has it on {', '.join(home.place() for home in homes[:3]) or 'no paragraph'}")
        elif not on and homes and is_first:
            self.find_fault(place, f"the {holder.kind} does not say that it is on {homes[0].place()}")

    def is_around(self, on: str, homes: Sequence[Spot]) -> bool:
        self.budget.work(len(homes))
        return any(on in self.spots_around(home) for home in homes)

    def spots_around(self, spot: Spot) -> Set[str]:
        """The place itself, and the cells, rows and tables around it."""
        places, cell = {spot.place()}, spot.cell
        while cell:
            places |= {cell.place(), cell.table.place(), f"{cell.table.place()}!{cell.row}"}
            cell = cell.table.cell
        return places

    def text_faults(self, paragraph: Paragraph, block: Dict[str, Any]) -> List[str]:
        text, parts = block.get("text", ""), paragraph.words.parts
        names_code = paragraph.story.names_code
        if matches(parts, text, self.budget, names_code=names_code):
            return []
        if any(isinstance(part, Equation) for part in parts) and matches(parts, text, self.budget, False, names_code):
            paragraph.needs_equation = True
            return []
        return [f"the text is different: {differ(first_reading(parts), text)}"]

    def belonging_faults(self, paragraph: Paragraph, block: Dict[str, Any]) -> List[str]:
        """Notes, links, looks and fields. Pictures can come later, so only the ones here are taken off."""
        faults = [*self.note_faults(paragraph, block), *self.link_faults(paragraph, block), *self.look_faults(paragraph, block), *self.field_faults(paragraph, block)]
        return faults + [fault for picture in block.get("pictures", []) for fault in self.picture_faults(paragraph, picture, False)]

    def note_faults(self, paragraph: Paragraph, block: Dict[str, Any]) -> List[str]:
        said, at, faults = block.get("notes", []), 0, []
        for key, is_required in paragraph.notes:
            note = self.contents.notes.get(key)
            place = note.paragraphs[0].place() if note and note.paragraphs else ""
            if place and at < len(said) and said[at] == place:
                at += 1
            elif place and is_required and note and not (note.is_excused or note.is_special):
                faults.append(f"it does not list the {key[0]} {place} in its place")
        return faults + [f"it lists the note {place}, which is not there in the file" for place in said[at:]]

    def link_fits(self, link: Link, to: str) -> bool:
        if not link.address and not link.anchor:
            return True
        anchors = set(link.anchor)
        for address in link.address:
            if address.startswith("#"):
                anchors.add(address[1:])
            elif to == address or any(to == f"{address}#{anchor}" for anchor in link.anchor):
                return True
        if any(not address.startswith("#") for address in link.address):
            return False
        if to == "#p1" and "_top" in map(str.casefold, anchors) and "_top" not in self.contents.bookmarks:
            return True
        for anchor in anchors:
            spots = self.contents.bookmarks.get(anchor.casefold())
            self.budget.work(len(spots or ()))
            if any(to == "#" + spot.place() for spot in spots) if spots else to == "#" + anchor:
                return True
        return False

    def link_faults(self, paragraph: Paragraph, block: Dict[str, Any]) -> List[str]:
        def has_text(link: Link, text: str) -> bool:
            if link.parts is None:
                return text in block.get("text", "")
            parts = paragraph.words.parts[slice(*link.parts)]
            return matches(parts, text, self.budget) or matches(parts, text, self.budget, has_equations=False)

        faults, left = [], sorted(paragraph.links, key=lambda link: link.parts is None)
        if block.get("links"):
            left += [link_of(field, None, self.budget) for field in paragraph.fields if field.name == "HYPERLINK" and not field.is_short]
        for said in block.get("links", []):
            text, to = said.get("text", ""), said.get("to", "")
            self.budget.work(10 + 10 * len(left))
            same = [link for link in left if has_text(link, text)]
            link = next((link for link in same if self.link_fits(link, to)), None)
            if link:
                left.remove(link)
                if link.field:
                    link.field.is_told = link.field.is_linked = True
                early = next((one for one in same if text and one.is_required and one.parts and link.parts and one.parts[1] <= link.parts[0] and one is not link), None)
                if early:
                    faults.append(f"the link {short(text)} to {short(to)} comes before the one to {short(address_of(early))}, the file has them the other way round")
            elif same:
                faults.append(f"the link {short(text)} goes to {short(to)}, the file has {short(address_of(same[0]))}")
                left.remove(same[0])
            else:
                faults.append(f"the file has no link {short(text)} to {short(to)}")
        for link in left:
            parts = paragraph.words.parts[slice(*link.parts)] if link.parts else []
            if link.is_required and not matches(parts, "", self.budget) and not self.has_no_place(paragraph, link):
                faults.append(f"the link {short(first_reading(parts))} to {short(address_of(link))} is lost")
        return faults

    def has_no_place(self, paragraph: Paragraph, link: Link) -> bool:
        """The link goes to a bookmark that the file does not have, and the output says so."""
        anchors = {anchor.casefold() for anchor in link.anchor} | {address[1:].casefold() for address in link.address}
        if any(not address.startswith("#") for address in link.address) or any(anchor == "_top" or anchor in self.contents.bookmarks for anchor in anchors):
            return False
        return link.field.is_named if link.field else "w:hyperlink" in self.walks[paragraph.story.part].named

    def look_faults(self, paragraph: Paragraph, block: Dict[str, Any]) -> List[str]:
        text, faults = block.get("text", ""), self.symbol_faults(paragraph, [look for look in block.get("looks", []) if look.get("kind") == "symbol"])
        readings, wordart, said_readings, wrong = list(paragraph.readings), list(paragraph.wordart), [], []
        for look in block.get("looks", []):
            words = [look[name] for name in ("text", "with") if look.get(name)]
            self.budget.work(1 + len(readings) + len(wordart))
            if look.get("kind") == "symbol":
                continue
            same = [reading for reading in readings if reading.text in words]
            told = next((reading for reading in same if self.reading_fits(paragraph, look, reading)), same[0] if same else None)
            if told:
                readings.remove(told)
                said_readings.append(look)
                if not self.reading_fits(paragraph, look, told):
                    wrong.append(f"the reading {short(told.text)} is over other words than in the file")
            known_words = {told.text if told else ""} | {item[0] for item in wordart}
            art = next((item for item in wordart if item[0] in words), None)
            if art:
                wordart.remove(art)
            for name in ("text", "with"):
                value = look.get(name, "")
                is_font = name == "with" and look.get("kind") == "symbol_font"
                if value not in text and not is_font and value not in known_words:
                    faults.append(f"a look has the {name} {short(value)}, which is not in the paragraph")
        paragraph.wordart = wordart
        wrong += [f"the reading {short(reading.text)} is lost" for reading in readings if reading.is_required]
        if not wrong and not in_order(said_readings, paragraph.readings, lambda look, reading: self.reading_fits(paragraph, look, reading), lambda reading: reading.is_required, self.budget):
            wrong.append("the readings are in another order than in the file")
        return faults + wrong

    def reading_fits(self, paragraph: Paragraph, look: Dict[str, str], reading: Reading) -> bool:
        """One field of the look is the reading. The other is empty or the words under it."""
        words, base = (look.get("text", ""), look.get("with", "")), paragraph.words.parts[slice(*reading.base)]
        return any(one == reading.text and (not other or matches(base, other, self.budget)) for one, other in (words, words[::-1]))

    def symbol_faults(self, paragraph: Paragraph, looks: List[Dict[str, str]]) -> List[str]:
        said, known = [look.get("with", "").casefold() for look in looks], [(name.casefold(), is_required) for name, is_required in paragraph.symbols]
        if in_order(said, known, lambda name, symbol: name == symbol[0], lambda symbol: symbol[1], self.budget):
            return []
        there, required = Counter(name for name, _ in known), Counter(name for name, is_required in known if is_required)
        faults = [f"the file has no symbol {short(name)} here" for name in Counter(said) - there]
        faults += [f"the symbol {short(name)} is lost" for name in required - Counter(said)]
        return faults or ["the symbols are in another order than in the file"]

    def field_faults(self, paragraph: Paragraph, block: Dict[str, Any]) -> List[str]:
        faults, left = [], list(paragraph.fields)
        for said in block.get("fields", []):
            code = said.get("code", "").strip()
            self.budget.work(1 + len(left))
            same = [field for field in left if code and (field.name == code.upper() or field.codes[0] == code)]
            if not same:
                faults.append(f"the file has no field {short(code)} here")
                continue
            field = next((field for field in same if not field.is_told), same[0])
            field.is_told = field.is_told or field.is_plain or field.codes[0] == code
            left.remove(field)
            if said.get("text", "") not in block.get("text", ""):
                faults.append(f"the field {short(code)} has the text {short(said['text'])}, which is not in the paragraph")
        return faults

    def picture_faults(self, paragraph: Paragraph, said: Dict[str, Any], is_block: bool) -> List[str]:
        """Takes a picture of the output off the list of the file."""
        part, alt = said.get("part", ""), said.get("alt", "")
        self.budget.work(1 + len(paragraph.pictures))
        pictures = self.pictures.get(id(paragraph))
        if not pictures:
            self.budget.keep(500 + 8 * len(paragraph.pictures))
            pictures = self.pictures[id(paragraph)] = Pictures(list(paragraph.pictures), [], [])
        self.budget.keep_text(part + alt)
        self.budget.keep(100)
        (pictures.blocks if is_block else pictures.listed).append((part, alt))
        same = [picture for picture in paragraph.pictures if part in picture.targets]
        if not same:
            return [f"the file has no picture {short(part)} here, or it is printed twice"]
        fitting = next((picture for picture in sorted(same, key=lambda picture: not picture.is_required) if alt in picture.alts), None)
        paragraph.pictures.remove(fitting or same[0])
        return [] if fitting else [f"the picture {part} has the alt text {short(alt)}, the file has {short(min(same[0].alts))}"]

    def has_pictures_in_order(self, pictures: Pictures) -> bool:
        """Between the pictures with the paragraph and those in blocks of their own, no order is known."""
        def fits(said: Tuple[str, str], picture: Picture) -> bool:
            return said[0] in picture.targets and said[1] in picture.alts

        lists = [said for said in (pictures.listed, pictures.blocks) if said]
        return all(in_order(said, pictures.known, fits, lambda picture: picture.is_required and len(lists) == 1, self.budget) for said in lists)

    def add_table(self, block: Dict[str, Any], cell: Optional[Cell]) -> None:
        place = block.get("at", "")
        found = self.find(place)
        if not found or not isinstance(found.spot, Table) or found.row:
            return self.find_fault(place or "blocks", "the file has no such table")
        table = found.spot
        if table.is_printed:
            return self.find_fault(place, "the table is printed twice")
        table.is_printed, table.line = True, digest(block)
        self.check_position(table, block, cell)
        if block.get("rows", 0) != len(table.rows):
            self.find_fault(place, f"the output says {block.get('rows', 0)} rows, the file has {len(table.rows)}")
        columns = {max(width, table.widths[0]) for width in (table.grid, *table.widths)}
        if block.get("columns", 0) not in columns:
            self.find_fault(place, f"the output says {block.get('columns', 0)} columns, the file has {' or '.join(map(str, sorted(columns)))}")
        said, merged = Counter(block.get("merged", [])), Counter(set(table.ranges()))
        for name, verb in (((said - merged), "the output has"), ((merged - said), "the output does not have")):
            if name:
                self.find_fault(place, f"wrong merged cells: {verb} {', '.join(sorted(name)[:5])}")

    def add_row(self, block: Dict[str, Any], cell: Optional[Cell]) -> None:
        place = block.get("at", "")
        found = self.find(place)
        if not found or not isinstance(found.spot, Table) or not found.row or found.column:
            return self.find_fault(place or "blocks", "the file has no such row")
        table, row = found.spot, found.row
        if not table.is_printed:
            self.find_fault(place, "the row comes before the line of its table")
        if row in table.printed:
            return self.find_fault(place, "the row is printed twice")
        if row < table.last_row:
            self.find_fault(place, "the row is out of order")
        if not self.is_in_place(table, cell) or self.orders.get(self.order_key(table, cell), 0) > table.order:
            self.find_fault(place, "the row is in another place than its table")
        table.printed.add(row)
        table.last_row = row
        if row == 1:
            table.head = digest(block)
        cells = {letters(known.first): known for known in table.rows[row - 1]}
        for name, blocks in block["cells"].items():
            if name not in cells or not isinstance(blocks, list):
                self.find_fault(place, f"the file has no cell that starts in column {name}" if name not in cells else f"the cell {name} is not a list")
                continue
            for inner in blocks:
                self.add_block(inner, cells[name])

    def add_change(self, block: Dict[str, Any], _: Optional[Cell]) -> None:
        on, kind = block.get("on", ""), block.get("kind", "")
        if kind not in ("insertion", "deletion", "move", "formatting"):
            return self.find_fault(on or "blocks", f"the kind of change {short(kind)} is not in the design")
        self.check_change_links(block)
        key = on, kind, block.get("author", "")
        self.budget.keep(100 if key in self.changes else 900)
        for name in ("text", "date", "author", "on"):
            self.budget.keep_text(block.get(name, ""))
        told = self.changes.setdefault(key, Told())
        told.texts.append(block.get("text", ""))
        told.dates.add(block.get("date", ""))
        told.has_end = told.has_end or block.get("paragraph_end", False)
        found, before, words = self.find(on), block.get("before", ""), block.get("text", "") if kind == "formatting" else ""
        if kind == "formatting" and (before or block.get("paragraph_end")):
            self.find_fault(on or "blocks", "a change of formatting has `before` or `paragraph_end`")
        elif before or words:
            text = first_reading(found.spot.words.parts) if found and isinstance(found.spot, Paragraph) else ""
            self.budget.work(len(text) // 4)
            if bare(before or words) not in bare(text):
                self.find_fault(on or "blocks", f"a change is {'before' if before else 'on'} {short(before or words)}, which is not in the paragraph")

    def check_change_links(self, block: Dict[str, Any]) -> None:
        """The other paragraph of a deleted paragraph mark or of a move."""
        on, home = block.get("on", ""), self.find(block.get("on", ""))
        for name in ("joined_with", "to", "from"):
            if name not in block:
                continue
            found = self.find(block[name])
            if not found or not isinstance(found.spot, Paragraph):
                self.find_fault(on or "blocks", f"a change has `{name}` {short(block[name])}, and the file has no such paragraph")
            elif name != "joined_with":
                if block["kind"] != "move":
                    self.find_fault(on or "blocks", f"a change that is no move has `{name}`")
            elif block["kind"] != "deletion" or not block.get("paragraph_end"):
                self.find_fault(on or "blocks", "a change that does not delete the paragraph mark has `joined_with`")
            elif not home or not isinstance(home.spot, Paragraph) or found.spot.story is not home.spot.story or found.spot.number <= home.spot.number:
                self.find_fault(on or "blocks", f"the output joins it with {short(block[name])}, which is no later paragraph of its part")

    def add_picture(self, block: Dict[str, Any], _: Optional[Cell]) -> None:
        found = self.find(block.get("on", ""))
        if not found or not isinstance(found.spot, Paragraph):
            return self.find_fault(block.get("on") or "blocks", "a picture is on a paragraph that the file does not have")
        for fault in self.picture_faults(found.spot, block, True):
            self.find_fault(block["on"], fault)

    def add_equation(self, block: Dict[str, Any], _: Optional[Cell]) -> None:
        on, part, found = block.get("on", ""), block.get("part", ""), self.find(block.get("on", ""))
        if not found or not isinstance(found.spot, Paragraph):
            return self.find_fault(on or "blocks", "an equation is on a paragraph that the file does not have")
        if part and part != found.spot.story.part:
            self.find_fault(on, f"an equation has the part {short(part)}, the file has it in {found.spot.story.part}")
        self.budget.keep(300)
        self.budget.keep_text(block.get("text", ""))
        self.equations.setdefault(on, []).append(block.get("text", ""))

    def add_text_box(self, block: Dict[str, Any], cell: Optional[Cell]) -> None:
        on = block.get("on", "")
        found = self.find(on)
        if not found or not isinstance(found.spot, Paragraph):
            return self.find_fault(on or "blocks", "a text box is on a paragraph that the file does not have")
        self.budget.keep(200)
        self.hosts.add(id(found.spot))
        if block.get("text"):
            self.budget.keep_text(block["text"])
            self.box_texts.setdefault(on, []).append(block["text"])
            return
        self.said_boxes[on] += 1
        if cell is None:
            self.last_line = digest(block)

    def add_section(self, block: Dict[str, Any], _: Optional[Cell]) -> None:
        self.section = block["type"]
        self.said_sections[self.section] += 1
        self.last_line = digest(block)

    # What is left after the last block

    def finish(self) -> None:
        for story in self.contents.stories.values():
            for paragraph in story.paragraphs:
                self.finish_paragraph(paragraph)
            for table in story.tables if story.kind != "comments" else ():
                self.finish_table(table)
        self.finish_changes()
        for on, texts in self.equations.items():
            if "".join(texts):
                self.find_fault(on or "blocks", f"the file has no equation {short(''.join(texts))} here, or it is printed twice")
        for on, texts in self.box_texts.items():
            for text in texts:
                self.find_fault(on, f"the file has no WordArt with the text {short(text)} here")
        for on, count in self.said_boxes.items():
            found = self.find(on)
            if found and isinstance(found.spot, Paragraph) and count > found.spot.boxes:
                self.find_fault(on, f"the output has {count} text boxes here, the file has {found.spot.boxes}")
        for kind, count in self.said_sections.items():
            if count > sum(story.kind == kind for story in self.contents.stories.values()):
                self.find_fault(kind, f"the output has {count} `{kind}` blocks, which is more than the file has")
        if self.note_line:
            self.check_note_line(self.note_line, {})
        self.check_places()
        self.check_holds()
        self.account()

    def finish_paragraph(self, paragraph: Paragraph) -> None:
        place = paragraph.place()
        if paragraph.is_skipped:
            if paragraph.is_needed and not paragraph.is_printed:
                self.find_fault(place, f"text that only the copy for older programs has is neither printed nor named: {short(first_reading(paragraph.words.parts))}")
            return
        if not paragraph.is_printed and paragraph.story.kind != "comments" and not paragraph.is_excused:
            faults = [*self.text_faults(paragraph, {}), *self.belonging_faults(paragraph, {})]
            if faults:
                where = f" in {paragraph.cell.place()}" if paragraph.cell else ""
                self.find_fault(place, f"the paragraph{where} is missing: {short(first_reading(paragraph.words.parts))}. {faults[0] if not first_reading(paragraph.words.parts) else ''}".rstrip())
                return
        if paragraph.needs_equation:
            equation = "".join(part for part in paragraph.words.parts if isinstance(part, Equation))
            said = "".join(self.equations.pop(place, []))
            if said != equation and (said or not paragraph.names_equation):
                self.find_fault(place, f"the text of an equation is lost: {differ(equation, said)}")
        texts = self.box_texts.get(place, [])
        for text, is_required in paragraph.wordart:
            if text in texts:
                texts.remove(text)
            elif is_required and paragraph.story.kind != "comments":
                self.find_fault(place, f"the WordArt {short(text)} is neither printed nor named")
        if paragraph.story.kind == "comments":
            return
        lost = [picture for picture in paragraph.pictures if picture.is_required]
        for picture in lost:
            self.find_fault(place, f"the picture {short(min(picture.targets))} is lost")
        pictures = self.pictures.get(id(paragraph))
        if pictures and not lost and not self.has_pictures_in_order(pictures):
            self.find_fault(place, "the pictures are in another order than in the file")
        boxes = self.said_boxes[place] + self.repeated_boxes[place]
        if boxes < paragraph.full_boxes:
            self.find_fault(place, f"the output has {boxes} text boxes here, the file has {paragraph.full_boxes} with text")

    def finish_table(self, table: Table) -> None:
        if table.is_skipped or table.is_excused and not table.is_printed:
            return
        if not table.is_printed:
            return self.find_fault(table.place(), f"the table with {len(table.rows)} rows is missing")
        missing = [row for row in range(1, len(table.rows) + 1) if row not in table.printed]
        for row in missing[:5]:
            self.find_fault(f"{table.place()}!{row}", "the row is missing")
        self.more += len(missing[5:])

    def finish_changes(self) -> None:
        """Every change of the file is told, and nothing else is."""
        moves: Dict[str, Counter] = {"move from": Counter(), "move to": Counter()}
        unsaid: List[Tuple[Paragraph, str, Group]] = []
        in_rows: Set[Tuple[int, int, str, str]] = set()
        formatted = any("formatting" in name and type(count) is int and count > 0 for name, count in self.report["holds"].items())
        for story in self.contents.stories.values():
            for paragraph in story.paragraphs:
                if paragraph.is_skipped:
                    continue
                place = paragraph.place()
                if paragraph.formatting:
                    told = [(author, self.changes.pop((place, "formatting", author))) for author in [*paragraph.formatting, ""] if (place, "formatting", author) in self.changes]
                    for author, one in told:
                        self.check_dates(place, one, paragraph.formatting.get(author, {""}) | {""})
                    if paragraph.needs_formatting and not told and not formatted:
                        self.find_fault(place, "the change of formatting is neither printed nor counted")
                for (kind, author), group in paragraph.changes.items():
                    if kind in moves:
                        continue
                    told_here = self.changes.pop((place, kind, author), None)
                    if told_here or group.is_required or group.needs_end:
                        in_rows.update(self.rows_around(paragraph, kind, author))
                    self.check_change(place, kind, author, group, told_here)
                for author in {author for kind, author in paragraph.changes if kind in moves}:
                    groups = [(kind, paragraph.changes[(kind, author)]) for kind in moves if (kind, author) in paragraph.changes]
                    told_move = self.changes.pop((place, "move", author), None)
                    text = "".join(told_move.texts) if told_move else ""
                    hits = [(kind, group) for kind, group in groups if told_move and matches(group.words.parts, text, self.budget)]
                    both = [[part for _, group in order for part in group.words.parts] for order in (groups, groups[::-1])]
                    if told_move and not hits and any(matches(parts, text, self.budget) for parts in both):
                        hits = groups
                    if told_move and not hits:
                        self.find_fault(place, f"the moved text is different: {differ(first_reading(groups[0][1].words.parts), text)}")
                        hits = groups
                    if told_move:
                        self.check_dates(place, told_move, {date for _, group in groups for date in group.dates})
                    for kind, group in groups:
                        if any(group is hit for _, hit in hits):
                            moves[kind][bare(first_reading(group.words.parts))] += 1
                        elif group.is_required:
                            unsaid.append((paragraph, kind, group))
        for paragraph, kind, group in unsaid:
            text = first_reading(group.words.parts)
            other = moves["move to" if kind == "move from" else "move from"]
            if other[bare(text)] > 0:
                other[bare(text)] -= 1
            elif not (kind == "move to" and group.move and group.move in self.contents.moves_from):
                self.find_fault(paragraph.place(), f"the move of {short(text)} is lost")
        self.finish_row_changes(in_rows)

    def check_change(self, place: str, kind: str, author: str, group: Group, told: Optional[Told]) -> None:
        text = first_reading(group.words.parts)
        if not told:
            if group.is_required or group.needs_end:
                self.find_fault(place, f"the {kind} by {author or 'nobody'} of {short(text) if group.is_required else 'the paragraph mark'} is lost")
            return
        said = "".join(told.texts)
        if not matches(group.words.parts, said, self.budget):
            self.find_fault(place, f"the {kind} by {author or 'nobody'} is different: {differ(text, said)}")
        if group.needs_end and not told.has_end:
            self.find_fault(place, "the deleted paragraph mark is lost")
        if told.has_end and not group.has_end:
            self.find_fault(place, f"the output has a {kind} of the paragraph mark, the file has none")
        self.check_dates(place, told, group.dates)

    def rows_around(self, paragraph: Paragraph, kind: str, author: str) -> Dict[Tuple[int, int, str, str], RowChange]:
        """The changes of rows that a change on the paragraph can tell."""
        rows, cell = {}, paragraph.cell
        while cell:
            self.budget.work(1)
            change = cell.table.row_changes.get((cell.row, kind, author))
            if change:
                self.budget.keep(200)
                rows[(id(cell.table), cell.row, kind, author)] = change
            cell = cell.table.cell
        return rows

    def check_dates(self, place: str, told: Told, dates: Set[str]) -> None:
        self.budget.work(len(told.dates) * len(dates))
        for date in told.dates:
            if not date_fits(date, dates):
                self.find_fault(place, f"a change has the date {short(date)}, the file has {short(min(dates))}")

    def finish_row_changes(self, said: Set[Tuple[int, int, str, str]]) -> None:
        """A row or cell that was inserted or deleted is told on it, or by a change on a paragraph in it."""
        tables = [table for story in self.contents.stories.values() for table in story.tables]
        has_formatting = any(table.has_formatting for table in tables) or any(one.formatting for story in self.contents.stories.values() for one in story.paragraphs)
        for (on, kind, author), told in self.changes.items():
            found = self.find(on)
            table = found.spot if found and isinstance(found.spot, Table) else None
            rows: Dict[Tuple[int, int, str, str], RowChange] = {}
            if table and found and (found.row, kind, author) in table.row_changes:
                rows = {(id(table), found.row, kind, author): table.row_changes[(found.row, kind, author)]}
            elif found and isinstance(found.spot, Paragraph):
                rows = self.rows_around(found.spot, kind, author)
            is_formatting = table is not None and kind == "formatting" and table.has_formatting
            if (rows or is_formatting) and not "".join(told.texts) and not told.has_end:
                said.update(rows)
                self.check_dates(on, told, {date for change in rows.values() for date in change.dates} or {""})
            elif kind != "formatting" or on or not has_formatting:
                self.find_fault(on or "blocks", f"the file has no {kind} by {author or 'nobody'} here. The output has {short(''.join(told.texts))}")
        for table in tables:
            for (row, kind, author), change in table.row_changes.items():
                if row and change.is_required and not table.is_skipped and not {(id(table), row, kind, author), (id(table), 0, kind, author)} & said:
                    self.find_fault(f"{table.place()}!{row}", f"the {kind} of the row or a cell in it by {author or 'nobody'} is lost")

    # Comments

    def comment_parts(self, comment: Holder) -> List[Part]:
        parts: List[Part] = []
        before: Optional[List[Part]] = None
        for paragraph in comment.paragraphs:
            if before is not None:
                parts.append("\n" if before and paragraph.words.parts else ("\n", ""))
            before = paragraph.words.parts
            parts.extend(before)
        return parts

    def read_parents(self) -> Dict[str, str]:
        """Which comment a reply answers, by the id of its last paragraph."""
        parents: Dict[str, str] = {}
        names = Names()

        def start(element: Name, raw: Dict[str, str]) -> None:
            if element.usual == "w15:commentEx":
                attributes = attributes_of(names, raw)
                self.budget.keep(300)
                parents[attributes.get("w15:paraId", "").casefold()] = attributes.get("w15:paraIdParent", "").casefold()

        for part, walk in self.walks.items():
            if walk.root == "w15:commentsEx":
                self.package.parse(part, start)
        return parents

    def index_comments(self) -> None:
        self.parents = self.read_parents()
        self.known_comments = {comment.id for comment in self.contents.comments}
        self.comment_ids = {comment.last_id for comment in self.contents.comments if comment.last_id}
        self.by_text: Dict[str, List[Tuple[Holder, List[Part]]]] = {}
        for comment in self.contents.comments:
            parts = self.comment_parts(comment)
            self.budget.keep(400 + 8 * len(parts))
            for key in {bare(first_reading(parts)), bare(first_reading([part for part in parts if not isinstance(part, Equation)]))}:
                self.budget.keep_text(key)
                self.by_text.setdefault(key, []).append((comment, parts))

    def add_comment(self, block: Dict[str, Any], _: Optional[Cell]) -> None:
        comment = self.take_comment(block, None)
        for reply in block.get("replies", []):
            self.take_comment(reply, comment or Holder("comment", {}))

    def take_comment(self, said: Dict[str, Any], parent: Optional[Holder]) -> Optional[Holder]:
        """Finds the comment of the file that the output means, and takes it off."""
        text, place = said.get("text", ""), str(said.get("on") or "comments")
        known = self.by_text.get(bare(text), [])
        best: Optional[Tuple[List[str], Holder]] = None
        for comment, parts in known:
            self.budget.work(1)
            if not comment.is_printed:
                faults = self.comment_faults(comment, parts, said, parent)
                if best is None or len(faults) < len(best[0]):
                    best = faults, comment
                if not faults:
                    break
        if not best:
            self.find_fault(place, f"the comment {short(text)} by {said.get('author', 'nobody')} is not in the file, or it is printed twice")
            return None
        best[1].is_printed = True
        for fault in best[0]:
            self.find_fault(place, f"the comment {short(text)}: {fault}")
        return best[1]

    def comment_faults(self, comment: Holder, parts: List[Part], said: Dict[str, Any], parent: Optional[Holder]) -> List[str]:
        faults = []
        text, author, date, on = said.get("text", ""), said.get("author", ""), said.get("date", ""), said.get("on", "")
        if author != comment.author:
            faults.append(f"the output has the author {short(author)}, the file has {short(comment.author)}")
        if not date_fits(date, {comment.date}):
            faults.append(f"the output has the date {short(date)}, the file has {short(comment.date)}")
        may_lack_equations = any(paragraph.names_equation for paragraph in comment.paragraphs)
        if not matches(parts, text, self.budget) and not (may_lack_equations and matches(parts, text, self.budget, has_equations=False)):
            faults.append(f"the text is different: {differ(first_reading(parts), text)}")
        if parent:
            if not comment.last_id or self.thread_of(comment) != self.thread_of(parent):
                faults.append("the file does not have it as a reply to this comment")
            return faults
        if self.is_reply(comment):
            faults.append("it is a reply, and the output has it as a comment of its own")
        found = self.contents.ranges.get(comment.id)
        homes = found.places if found else []
        if homes and not self.is_around(on, homes) or on and not homes:
            faults.append(f"the output has it on {on or 'no paragraph'}, the file on {homes[0].place() if homes else 'no paragraph'}")
        return faults + self.about_faults(comment, bare(said.get("about", "")), bool(said.get("about_cut")))

    def thread_of(self, comment: Holder) -> str:
        name, seen = comment.last_id, set()
        while self.parents.get(name) and name not in seen:
            self.budget.work(1)
            seen.add(name)
            name = self.parents[name]
        return name

    def is_reply(self, comment: Holder) -> bool:
        thread = self.thread_of(comment)
        return thread != comment.last_id and thread in self.comment_ids

    def about_faults(self, comment: Holder, about: str, is_cut: bool) -> List[str]:
        """`about` is the words that the comment is on, or their start when it is cut."""
        found = self.contents.ranges.get(comment.id)
        end = max(found.end, found.reference) if found and found.end < 0 else found.end if found else 0
        words = found.flow.stream[found.start:end] if found and found.flow and end >= found.start else []
        self.budget.work(1 + len(words) + sum(map(len, words)) // 4)
        plain = bare("".join(word for word in words if type(word) is str))
        ways = (plain, bare("".join(word for word in words if not isinstance(word, Deleted))), bare("".join(words)))
        if about and not any(way.startswith(about) if is_cut else about == way for way in ways) or plain and not about:
            return [f"the output says it is about {short(about)}, the file has {short(plain or ways[2])}"]
        return []

    def finish_comments(self) -> None:
        for comment in self.contents.comments:
            if not comment.is_printed and not comment.is_excused:
                found = self.contents.ranges.get(comment.id)
                place = found.places[0].place() if found and found.places else "comments"
                self.find_fault(place, f"the comment {short(first_reading(self.comment_parts(comment)))} by {comment.author or 'nobody'} is lost")

    # The accounts

    def check_places(self) -> None:
        for places in self.report.get("places", []):
            if not all(map(self.is_place, places.split(":"))):
                self.find_fault("places", f"the file has no {short(places)}")
        main = self.stories[""].paragraphs
        if "places" in self.report and main and f"p1:p{len(main)}" not in self.report["places"] and not (len(main) == 1 and "p1" in self.report["places"]):
            self.find_fault("places", f"the output does not list p1:p{len(main)}")

    def check_holds(self) -> None:
        replies = sum(map(self.is_reply, self.contents.comments))
        notes = {kind: [note for note in self.contents.notes.values() if note.kind == kind] for kind in ("footnote", "endnote")}
        tables = [table for story in self.contents.stories.values() for table in story.tables]
        counts = {
            "tables": {len(tables), sum(not table.is_skipped for table in tables), sum(not (table.is_skipped or table.cell) for table in tables)},
            "comments": {len(self.contents.comments) - replies},
            "replies": {replies},
            **{kind + "s": {len(known), sum(not note.is_special for note in known), sum(note.is_normal for note in known)} for kind, known in notes.items()},
        }
        for name, allowed in counts.items():
            said = self.report["holds"].get(name)
            if said is not None and said not in allowed:
                self.find_fault("holds", f"the output counts {said} {name}, the file has {max(allowed)}")

    def account(self) -> None:
        """All that is not printed is named, with the right numbers, and only what may be named is."""
        for part, walk in self.walks.items():
            self.lose_codes(walk)
            for name in walk.marks:
                if name not in walk.named and min(self.lost_marks(walk, name)):
                    self.find_fault(part, f"a {name} refers to a note that the file does not have, and it is not named")
        for entry in self.entries:
            if "element" in entry:
                self.check_entry(entry)
        for part in self.package.entries:
            self.check_part(part, self.walks.get(part))

    def lost_marks(self, walk: Walk, name: str) -> Set[int]:
        """How many marks refer to nothing that can be printed, with and without the marks that are not printed themselves."""
        kind = name[2:].replace("Reference", "")
        lost = [kinds for number, kinds in walk.marks.get(name, []) if not self.has_note(kind, number)]
        return {sum(all(may or not is_so for may, is_so in zip(allowed, kinds)) for kinds in lost) for allowed in itertools.product((True, False), repeat=3)}

    def has_note(self, kind: str, number: str) -> bool:
        if kind == "comment":
            return number in self.known_comments
        note = self.contents.notes.get((kind, number))
        return bool(note and note.is_normal and note.paragraphs)

    def lose_codes(self, walk: Walk) -> None:
        for field in walk.fields:
            if field.codes[0] and not (field.is_told or field.is_named or field.is_skipped or field.is_excused):
                self.find_fault(field.first.place(), f"the field code {short(field.codes[0])} is neither printed nor named")

    def check_entry(self, entry: Dict[str, Any]) -> None:
        part, name = entry["part"], entry["element"]
        walk = self.walks.get(part)
        name = walk.renamed.get(name, name) if walk else name
        said = entry.get("count", 0), entry.get("characters", 0)
        ways = walk.tallies[name].ways() if walk and name in walk.tallies else set()
        if walk and name in ("w:footnote", "w:endnote"):
            ways = walk.stray_ways(name[2:])
        elif walk and name in MARKS:
            ways = {(count, 0) for count in self.lost_marks(walk, name) if count}
        elif walk and name == "w:t":
            ways = set().union(*walk.text_ways())
        elif walk and name in ("mc:Fallback", "mc:Choice", "mc:AlternateContent") and ways:
            ways |= {(count, characters) for count in {way[0] for way in ways} for _, characters in walk.stray_ways("copy", "other copy")}
        elif walk and name in CODE:
            ways |= self.untold_codes(walk, name)
        # Without characters it says that the label of a list item is not certain.
        is_label = name == "w:p" and not said[1]
        fault = "" if is_label or walk and name == walk.root and not walk.story and name not in DATA_PARTS else self.permission_fault(name, any(characters for _, characters in ways))
        if walk and any(characters for _, characters in walk.stray_ways(name)):
            pass
        elif name in ("w:fldSimple", "w:ins", "w:moveTo"):
            ways |= {(count, 0) for count, _ in ways}
        elif name in REMARKS and ways:
            ways = {(min(said[0], max(ways)[0]) or 1, 0)}
        elif walk and name == walk.root in SET_ASIDE_PARTS and ways:
            ways.add(said)
        if walk and name not in ALWAYS and name not in SPECIAL and said in walk.stray_ways(name):
            return
        if fault and ways:
            self.find_fault(part, fault)
        elif said not in ways:
            known = " or ".join(f"{count} with {characters} characters" for count, characters in sorted(ways)[:4]) or "none that needs a name"
            self.find_fault(part, f"not_checked names {said[0]} {name} with {said[1]} characters, the file has {known}")

    def permission_fault(self, name: str, has_text: bool) -> str:
        if name in DATA_PARTS and f"part:{DATA_PARTS[name]}" not in self.unread:
            return f"not_checked names {name}, which `read` must read. A line `part:{DATA_PARTS[name]} #<issue>` in not_read_yet.txt would permit it"
        if name in self.unread or name in ALWAYS or name in SPECIAL:
            return ""
        if name in STANDARD or name.split(":")[0] in DRAWING_PREFIXES and has_text:
            return f"not_checked names {name}, which `read` must read. A line `{name} #<issue>` in not_read_yet.txt would permit it"
        return ""

    def untold_codes(self, walk: Walk, name: str) -> Set[Tuple[int, int]]:
        """Field codes without the fields that `fields` and `links` tell."""
        ways = set()
        for has_copies, has_inner, has_fields in itertools.product((True, False), repeat=3):
            sizes = [
                field.sizes[name] for field in walk.fields
                if name in field.sizes and not (field.is_linked if has_fields else field.is_told) and (has_copies or not field.is_skipped) and (has_inner or field.is_outer)
            ]
            if sizes:
                ways.add((sum(size[0] for size in sizes), sum(size[1] for size in sizes)))
        return ways

    def check_part(self, part: str, walk: Optional[Walk]) -> None:
        is_named = part in self.named_parts
        if not walk:
            kind = self.package.types.get(part, "")
            is_known = self.is_image(part) or part in self.contents.picture_parts or "font" in kind or part.casefold().endswith((".odttf", ".fntdata"))
            if not is_known and not is_named:
                self.find_fault(part, "the part is neither read nor named")
            return
        kind = STORIES.get(walk.root, "") if walk.story else DATA_PARTS.get(walk.root, "")
        is_reached = part in self.reached
        if is_named and kind and is_reached and f"part:{kind}" not in self.unread:
            self.find_fault(part, f"not_checked names the part, which `read` must read. A line `part:{kind} #<issue>` in not_read_yet.txt would permit it")
        entry = next((entry for entry in self.entries if entry["part"] == part and "element" not in entry), {}) if is_named else {}
        is_aside = walk.root in SET_ASIDE_PARTS or part in self.custom
        if entry and (not is_aside or "characters" in entry) and entry.get("characters", 0) not in (walk.sizes[0], walk.sizes[0] - walk.sizes[1], walk.sizes[2], walk.sizes[2] - walk.sizes[3]):
            self.find_fault(part, f"not_checked says {entry.get('characters', 0)} characters, the file has {walk.sizes[0]}")
        if is_named or walk.root in self.named.get(part, {}):
            return
        if is_aside or part in self.side and not walk.sizes[0]:
            self.aside += walk.sizes[0]
        elif walk.story or walk.root in NO_CONTENT_PARTS and part not in self.side:
            for name, (count, characters, place) in walk.untold.items():
                self.find_fault(place, f"{name} ({count} times, {characters} characters) is neither printed nor named")
        else:
            self.find_fault(part, "the part is neither read nor named")


def address_of(link: Link) -> str:
    return "#".join(min(names, key=len) for names in (link.address, link.anchor) if names) if link.address else "#" + min(link.anchor, default="")


def digest(block: Dict[str, Any]) -> bytes:
    return hashlib.sha256(json.dumps(block, sort_keys=True).encode()).digest()


BLOCKS: Dict[str, Callable[[Comparison, Dict[str, Any], Optional[Cell]], None]] = {
    **dict.fromkeys(("paragraph", "heading", "list_item", "footnote", "endnote"), Comparison.add_paragraph), "table": Comparison.add_table, "row": Comparison.add_row,
    "comment": Comparison.add_comment, "change": Comparison.add_change, "picture": Comparison.add_picture, "equation": Comparison.add_equation,
    "text_box": Comparison.add_text_box, "header": Comparison.add_section, "footer": Comparison.add_section,
}


def compare(package: Package, first: Piece, follow: Callable[[Callable[[str], bool]], Iterable[Piece]], unread: Set[str]) -> Comparison:
    """Compares a file with the first piece of the output and all that `follow` gives."""
    package.budget.keep(first.size)
    comparison = Comparison(package, first.report, unread)
    comparison.read_file()
    comparison.index_comments()
    comparison.add_pieces(follow(comparison.is_place))
    comparison.finish_comments()
    comparison.finish()
    return comparison


def read_alone(package: Package) -> None:
    """Reads a file only to see whether it can be read."""
    Comparison(package, {}, set()).read_file()
