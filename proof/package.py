"""Opens an Office file on its own: the zip, its XML parts and its relationships."""

import io
import posixpath
import sys
import time
import zipfile
import zlib
from typing import Callable, Dict, Iterable, List, NamedTuple, Optional, Set
from urllib.parse import unquote
from xml.parsers import expat

MIB = 1 << 20
MAX_ARCHIVE = 256 * MIB
MAX_PARTS = 10_000
MAX_UNPACKED = 512 * MIB
MAX_XML_PART = 64 * MIB
MAX_DEPTH = 1_000

MAX_DIRECTORY = 8 * MIB
MAX_TAG = 8 * MIB
MAX_NAMES = 50_000
CHUNK = MIB
ENCODINGS = {"utf-8", "utf8", "utf-16", "utf-16le", "utf-16be", "iso-8859-1", "us-ascii", "ascii", "windows-1250", "windows-1251", "windows-1252"}

# No XML file can hold this character, so it is safe between a namespace and a name.
MARK = "\x01"
SPACE_KEY = MARK.join(("http://www.w3.org/XML/1998/namespace", "space", "xml"))


class Refused(Exception):
    """The file cannot be read, whoever reads it."""


class TooLarge(Exception):
    """The file may be fine, but comparing it would take too much memory or time."""


class Budget:
    """One limit for everything that is kept in memory, and one for the time."""

    def __init__(self, memory: int = 300 * MIB, steps: int = 200_000_000, seconds: float = 300):
        self.memory = memory
        self.used = 0
        self.steps = steps
        self.deadline = time.monotonic() + seconds

    def keep(self, size: int) -> None:
        self.used += size
        if self.used > self.memory:
            raise TooLarge("too large to compare: it needs too much memory")

    def keep_text(self, text: str) -> None:
        self.keep(sys.getsizeof(text) + 16)

    def check(self, size: int) -> None:
        if self.used + size > self.memory:
            raise TooLarge("too large to compare: it needs too much memory")

    def work(self, steps: int) -> None:
        before = self.steps
        self.steps -= steps
        if self.steps < 0:
            raise TooLarge("too large to compare: it needs too many steps")
        if before >> 20 != self.steps >> 20:
            self.check_time()

    def check_time(self) -> None:
        if time.monotonic() > self.deadline:
            raise TooLarge("too large to compare: it takes too long")


def _namespaces() -> Dict[str, str]:
    office = "http://schemas.openxmlformats.org/"
    strict = "http://purl.oclc.org/ooxml/"
    microsoft = "http://schemas.microsoft.com/office/"
    both = {
        "w": "wordprocessingml/main", "m": "officeDocument/math", "a": "drawingml/main", "wp": "drawingml/wordprocessingDrawing", "pic": "drawingml/picture",
        "c": "drawingml/chart", "dgm": "drawingml/diagram", "cdr": "drawingml/chartDrawing", "lc": "drawingml/lockedCanvas", "r": "officeDocument/relationships",
        "ep": "officeDocument/extendedProperties", "op": "officeDocument/customProperties", "ds": "officeDocument/customXml", "b": "officeDocument/bibliography",
        "sl": "schemaLibrary/main", "p": "presentationml/main", "x": "spreadsheetml/main",
    }
    hyphenated = {"ep": "extended-properties", "op": "custom-properties"}
    table = {}
    for prefix, path in both.items():
        table[strict + path] = prefix
        folder, name = path.split("/")
        table[f"{office}{folder}/2006/{hyphenated.get(prefix, name)}"] = prefix
    table.update({
        office + "markup-compatibility/2006": "mc", office + "package/2006/content-types": "ct", office + "package/2006/relationships": "rel",
        office + "package/2006/metadata/core-properties": "cp", "urn:schemas-microsoft-com:vml": "v", "urn:schemas-microsoft-com:office:office": "o",
        "urn:schemas-microsoft-com:office:word": "w10", "urn:schemas-microsoft-com:office:excel": "xvml", "http://www.w3.org/XML/1998/namespace": "xml",
    })
    word = microsoft + "word/"
    table.update({
        word + "2006/wordml": "wne", word + "2010/wordml": "w14", word + "2012/wordml": "w15", word + "2015/wordml/symex": "w16se", word + "2016/wordml/cid": "w16cid",
        word + "2018/wordml/cex": "w16cex", word + "2018/wordml": "w16", word + "2010/wordprocessingShape": "wps", word + "2010/wordprocessingGroup": "wpg",
        word + "2010/wordprocessingCanvas": "wpc", word + "2010/wordprocessingDrawing": "wp14", word + "2012/wordprocessingDrawing": "wp15",
        microsoft + "drawing/2010/main": "a14", microsoft + "drawing/2008/diagram": "dsp", microsoft + "drawing/2012/chartStyle": "cs",
        microsoft + "drawing/2014/chartex": "cx", microsoft + "drawing/2016/SVG/main": "asvg",
    })
    return table


PREFIXES = _namespaces()
OFFICE_NAMESPACES = (
    "http://schemas.openxmlformats.org/", "http://purl.oclc.org/ooxml/", "http://schemas.microsoft.com/", "urn:schemas-microsoft-com:", "http://www.w3.org/",
    "http://purl.org/dc/",
)


class Name(NamedTuple):
    usual: str
    """The local name with the prefix that Office uses, or the prefix in the file for a namespace that is not in the table."""
    local: str
    written: str
    """The name with the prefix of the file."""
    is_office: bool
    """The namespace is of the standard, of Microsoft Office or of the W3C."""


def name_of(raw: str) -> Name:
    fields = raw.split(MARK)
    if len(fields) == 1:
        return Name(raw, raw, raw, False)
    space, local = fields[0], fields[1]
    own = fields[2] if len(fields) > 2 else ""
    prefix = PREFIXES.get(space) or own
    return Name(f"{prefix}:{local}" if prefix else local, local, f"{own}:{local}" if own else local, space in PREFIXES or space.startswith(OFFICE_NAMESPACES))


class Names(Dict[str, Name]):
    def __missing__(self, raw: str) -> Name:
        self[raw] = name = name_of(raw)
        return name


def number_of(text: Optional[str], default: int) -> int:
    """A number in the file, without trusting its length."""
    text = (text or "").strip()
    digits = text.lstrip("+-")
    if not (digits.isascii() and digits.isdigit()) or len(text) > 11:
        return default
    return int(text) if len(text) - len(digits) <= 1 else default


class Relation(NamedTuple):
    kind: str
    target: str
    part: Optional[str]
    """The part in the package, or None for an address outside it."""


class _DirectoryGuard(io.FileIO):
    """`zipfile` reads the whole directory of the zip at once, however large the file says it is."""

    def read(self, size: Optional[int] = -1) -> bytes:
        if size is None or size < 0:
            size = MAX_DIRECTORY
        if size > MAX_DIRECTORY:
            raise Refused("the list of files in the zip is too large")
        return super().read(size)


class Package:
    def __init__(self, path: str, budget: Budget):
        self.budget = budget
        self._relations: Dict[str, Dict[str, Relation]] = {}
        self._file = _DirectoryGuard(path)
        try:
            self._open()
        except BaseException:
            self._file.close()
            raise

    def _open(self) -> None:
        if self._file.seek(0, io.SEEK_END) > MAX_ARCHIVE:
            raise Refused("the file is over 256 MiB")
        try:
            self._zip = zipfile.ZipFile(self._file)
        except (zipfile.BadZipFile, ValueError, OSError, EOFError, NotImplementedError, UnicodeDecodeError) as error:
            raise Refused(f"it is not a zip file that can be read: {error}")
        entries = self._zip.infolist()
        if len(entries) > MAX_PARTS:
            raise Refused("the zip holds over 10,000 parts")
        # `zipfile` never hands out more than the claimed size, so a false claim fails its checksum.
        if sum(entry.file_size for entry in entries) > MAX_UNPACKED:
            raise Refused("the parts are over 512 MiB in all")
        self.entries: Dict[str, zipfile.ZipInfo] = {}
        self._by_folded: Dict[str, str] = {}
        for entry in entries:
            name = entry.filename.lstrip("/")
            if entry.flag_bits & 1:
                raise Refused(f"the part {name} is encrypted")
            if entry.compress_type not in (zipfile.ZIP_STORED, zipfile.ZIP_DEFLATED):
                raise Refused(f"the part {name} is packed in a way that Office does not use")
            if name.casefold() in self._by_folded:
                raise Refused(f"the zip holds the part {name} twice")
            self._by_folded[name.casefold()] = name
            if not name.endswith("/"):
                self.entries[name] = entry
        self.budget.keep(1_000 * len(entries))
        self.types = self._content_types()

    def close(self) -> None:
        self._zip.close()
        self._file.close()

    def find(self, name: str) -> Optional[str]:
        found = self._by_folded.get(name.casefold()) or self._by_folded.get(unquote(name).casefold())
        return found if found in self.entries else None

    def _content_types(self) -> Dict[str, str]:
        name = self.find("[Content_Types].xml")
        if not name:
            raise Refused("it has no [Content_Types].xml")
        defaults: Dict[str, str] = {}
        overrides: Dict[str, str] = {}

        def start(element: Name, raw: Dict[str, str]) -> None:
            kind = raw.get("ContentType", "")
            self.budget.keep(300)
            if element.local == "Default":
                defaults[raw.get("Extension", "").casefold()] = kind
            elif element.local == "Override":
                overrides[raw.get("PartName", "").lstrip("/").casefold()] = kind

        self.parse(name, start)
        return {
            part: overrides.get(part.casefold()) or defaults.get(part.rsplit(".", 1)[-1].casefold(), "")
            for part in self.entries
        }

    def is_xml(self, part: str) -> bool:
        return part.casefold().endswith((".xml", ".rels", ".vml")) or self.types.get(part, "").endswith("xml")

    def relations(self, part: str) -> Dict[str, Relation]:
        """The relationships of a part by id. The package itself is the part with an empty name."""
        if part in self._relations:
            return self._relations[part]
        found: Dict[str, Relation] = {}
        folder, name = posixpath.split(part)
        source = self.find(posixpath.join(folder, "_rels", name + ".rels"))

        def start(element: Name, raw: Dict[str, str]) -> None:
            if element.usual != "rel:Relationship":
                return
            target = raw.get("Target", "")
            self.budget.keep(400 + sys.getsizeof(target))
            inside = None
            if raw.get("TargetMode") != "External":
                path = target.split("#")[0]
                inside = self.find(posixpath.normpath(posixpath.join("/", folder, path)).lstrip("/")) if path else None
            found[raw.get("Id", "")] = Relation(raw.get("Type", "").rsplit("/", 1)[-1], target, inside)

        if source:
            self.parse(source, start)
        self._relations[part] = found
        return found

    def reachable(self, start: str, without: Iterable[str] = ()) -> Set[str]:
        """The parts that relationships lead to from a part."""
        seen: Set[str] = {start}
        todo: List[str] = [start]
        barred = set(without)
        while todo:
            for relation in self.relations(todo.pop()).values():
                if relation.part and relation.part not in seen and relation.part not in barred:
                    seen.add(relation.part)
                    todo.append(relation.part)
        return seen

    def _chunks(self, part: str) -> Iterable[bytes]:
        size = 0
        try:
            with self._zip.open(self.entries[part]) as stream:
                while True:
                    chunk = stream.read(CHUNK)
                    if not chunk:
                        return
                    size += len(chunk)
                    if size > MAX_XML_PART:
                        raise Refused(f"the part {part} is over 64 MiB")
                    yield chunk
        except (zipfile.BadZipFile, zlib.error, EOFError, OSError, ValueError, NotImplementedError, RuntimeError) as error:
            raise Refused(f"the part {part} cannot be unpacked: {error}")

    def parse(
        self, part: str, start: Callable[[Name, Dict[str, str]], None], end: Optional[Callable[[], None]] = None, text: Optional[Callable[[str], None]] = None,
    ) -> None:
        """Reads the XML of a part once. `text` gets each text node whole."""
        names = Names()
        distinct: Set[str] = set()
        depth = 0
        node: List[str] = []
        node_size = 0

        def flush() -> None:
            nonlocal node_size
            whole = node[0] if len(node) == 1 else "".join(node)
            node.clear()
            node_size = 0
            if text:
                text(whole)

        def on_start(raw: str, attributes: Dict[str, str]) -> None:
            nonlocal depth
            if node:
                flush()
            depth += 1
            if depth > MAX_DEPTH:
                raise Refused(f"the part {part} has over 1,000 nested elements")
            if raw not in distinct or not distinct.issuperset(attributes):
                new = {raw, *attributes} - distinct
                if len(distinct) + len(new) > MAX_NAMES:
                    raise TooLarge("too large to compare: it has too many different names of elements")
                self.budget.keep(sum(300 + 4 * sys.getsizeof(name) for name in new))
                distinct.update(new)
            start(names[raw], attributes)

        def on_end(_: str) -> None:
            nonlocal depth
            if node:
                flush()
            depth -= 1
            if end:
                end()

        def on_text(piece: str) -> None:
            nonlocal node_size
            node.append(piece)
            node_size += len(piece)
            if node_size > MIB:
                self.budget.check(4 * node_size)

        def on_doctype(*_: object) -> None:
            raise Refused(f"the part {part} has a DOCTYPE")

        def on_declaration(_: str, encoding: Optional[str], __: int) -> None:
            if encoding and encoding.casefold() not in ENCODINGS:
                raise Refused(f"the part {part} has the encoding {encoding}")

        parser = expat.ParserCreate(None, MARK, None)
        parser.namespace_prefixes = True
        parser.buffer_text = True
        parser.buffer_size = 1 << 16
        parser.StartDoctypeDeclHandler = on_doctype
        parser.XmlDeclHandler = on_declaration
        parser.StartElementHandler = on_start
        parser.EndElementHandler = on_end
        parser.CharacterDataHandler = on_text
        fed = 0
        try:
            for chunk in self._chunks(part):
                parser.Parse(chunk, False)
                fed += len(chunk)
                if fed - max(parser.CurrentByteIndex, 0) > MAX_TAG:
                    raise TooLarge(f"too large to compare: the part {part} has a tag over 8 MiB")
                self.budget.check_time()
            parser.Parse(b"", True)
        except expat.ExpatError as error:
            raise Refused(f"the part {part} is not XML that can be read: {error}")


def attributes_of(names: Names, raw: Dict[str, str]) -> Dict[str, str]:
    """Attributes by their usual name, such as `w:val`. One without a prefix keeps its bare name."""
    return {names[key].usual: value for key, value in raw.items()}



