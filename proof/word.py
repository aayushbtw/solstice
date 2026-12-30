"""What a Word file holds, read from its XML in one walk. `compare_word.py` holds it against the output."""

import posixpath
import re
from collections import Counter
from typing import Any, Callable, Dict, FrozenSet, List, NamedTuple, Optional, Set, Tuple, Union

from package import SPACE_KEY, Budget, Name, Names, Package, TooLarge, attributes_of, number_of

# The names of WordprocessingML in ECMA-376, parts 1 and 4.
TEXT = frozenset("t delText instrText delInstrText tab ptab br cr noBreakHyphen softHyphen sym".split())
CONTAINERS = frozenset("""
    body comment comments customXml del dir bdo document drawing endnote endnotes fldSimple footnote footnotes ftr glossaryDocument docParts docPart docPartBody
    hdr hyperlink ins moveFrom moveTo object p pict r rt ruby rubyBase sdt sdtContent smartTag tbl tc tr txbxContent
""".split())
ALWAYS_NAMED = {
    "field codes": "w:instrText w:delInstrText w:fldSimple w:fldData", "equations": "m:oMath m:oMathPara", "old form fields": "w:ffData", "controls": "w:control",
    "embedded and imported files": "w:altChunk w:subDoc w:objectEmbed w:objectLink o:OLEObject", "ink": "w:contentPart w14:contentPart",
    "audio and video": "w:movie a:audioFile a:videoFile a:wavAudioFile a:quickTimeFile a:audioCd wp15:webVideoPr",
}
NO_CONTENT = frozenset("""
    abstractNum abstractNumId active activeRecord activeWritingStyle addressFieldName adjustLineHeightInTable adjustRightInd alias aliases alignBordersAndEdges
    alignTablesRowByRow allowPNG allowSpaceOfSameStyleInTable altChunkPr altName alwaysMergeEmptyNamespace alwaysShowPlaceholderText annotationRef applyBreakingRules
    attachedSchema attachedTemplate attr autoCaption autoCaptions autoFormatOverride autoHyphenation autoRedefine autofitToFirstFixedWidthCell autoSpaceDE autoSpaceDN
    autoSpaceLikeWord95 b background balanceSingleByteDoubleByteWidth bar basedOn bCs bdr behavior behaviors between bibliography bidi bidiVisual blockQuote bodyDiv
    bookFoldPrinting bookFoldPrintingSheets bookFoldRevPrinting bookmarkEnd bookmarkStart bordersDoNotSurroundFooter bordersDoNotSurroundHeader bottom
    cachedColBalance calcOnExit calendar cantSplit caps caption captions category cellDel cellIns cellMerge characterSpacingControl charset checkBox checked checkErrors
    citation clickAndTypeStyle clrSchemeMapping cnfStyle col colDelim color cols column comboBox commentRangeEnd commentRangeStart commentReference compat compatSetting
    connectString consecutiveHyphenLimit contextualSpacing continuationSeparator convMailMergeEsc cs customXmlDelRangeEnd customXmlDelRangeStart customXmlInsRangeEnd
    customXmlInsRangeStart customXmlMoveFromRangeEnd customXmlMoveFromRangeStart customXmlMoveToRangeEnd customXmlMoveToRangeStart customXmlPr
    dataBinding dataSource dataType date dateFormat dayLong dayShort ddList decimalSymbol default defaultTableStyle defaultTabStop description destination dirty
    displayBackgroundShape displayHangulFixedWidth displayHorizontalDrawingGridEvery displayVerticalDrawingGridEvery div divBdr divId divs divsChild docDefaults docGrid
    docPartCategory docPartGallery docPartList docPartObj docPartPr docPartUnique documentProtection documentType docVar docVars doNotAutoCompressPictures
    doNotAutofitConstrainedTables doNotBreakConstrainedForcedTable doNotBreakWrappedTables doNotDemarcateInvalidXml doNotDisplayPageBoundaries doNotEmbedSmartTags
    doNotExpandShiftReturn doNotHyphenateCaps doNotIncludeSubdocsInStats doNotLeaveBackslashAlone doNotOrganizeInFolder doNotRelyOnCSS doNotSaveAsSingleFile
    doNotShadeFormData doNotSnapToGridInCell doNotSuppressBlankLines doNotSuppressIndentation doNotSuppressParagraphBorders doNotTrackFormatting doNotTrackMoves
    doNotUseEastAsianBreakRules doNotUseHTMLParagraphAutoSpacing doNotUseIndentAsNumberingTabStop doNotUseLongFileNames doNotUseMarginsForDrawingGridOrigin
    doNotValidateAgainstSchema doNotVertAlignCellWithSp doNotVertAlignInTxbx doNotWrapTextWithPunct drawingGridHorizontalOrigin drawingGridHorizontalSpacing
    drawingGridVerticalOrigin drawingGridVerticalSpacing dropDownList dstrike dynamicAddress eastAsianLayout effect em embedBold embedBoldItalic embedItalic embedRegular
    embedSystemFonts embedTrueTypeFonts emboss enabled encoding end endnotePr endnoteRef endnoteReference entryMacro equation evenAndOddHeaders exitMacro family fHdr
    fieldMapData fitText flatBorders fldChar font fonts footerReference footnoteLayoutLikeWW8 footnotePr footnoteRef footnoteReference forceUpgrade
    forgetLastTabAlignment format formProt formsDesign frame frameLayout framePr frameset framesetSplitbar gallery gridAfter gridBefore gridCol gridSpan group growAutofit guid
    gutterAtTop hdrShapeDefaults header headerReference headers headerSource helpText hidden hideGrammaticalErrors hideMark hideSpellingErrors highlight hMerge hps hpsBaseText
    hpsRaise hyphenationZone i iCs id ignoreMixedContent ilvl imprint ind insideH insideV isLgl jc keepLines keepNext kern kinsoku label lang lastRenderedPageBreak
    latentStyles layoutRawTableWidth layoutTableRowsApart left legacy lid lineWrapLikeWord6 link linkedToFile linkStyles linkToQuery listEntry listItem listSeparator
    lnNumType lock locked longDesc lsdException lvl lvlJc lvlOverride lvlPicBulletId lvlRestart lvlText mailAsAttachment mailMerge mailSubject mainDocumentType
    mappedName marBottom marH marLeft marRight marTop marW matchSrc maxLength mirrorIndents mirrorMargins monthLong monthShort moveFromRangeEnd moveFromRangeStart
    moveToRangeEnd moveToRangeStart multiLevelType mwSmallCaps name next noBorder noColumnBalance noEndnote noExtraLineSpacing noLeading noLineBreaksAfter
    noLineBreaksBefore noProof noPunctuationKerning noResizeAllowed noSpaceRaiseLower noTabHangInd notTrueType noWrap nsid num numbering numberingChange numFmt numId
    numIdMacAtCleanup numPicBullet numPr numRestart numStart numStyleLink oMath odso optimizeForBrowser outline outlineLvl overflowPunct pageBreakBefore panose1
    paperSrc pBdr permEnd permStart personal personalCompose personalReply pgBorders pgMar pgNum pgNumType pgSz picture pitch pixelsPerInch placeholder pos position pPr
    pPrChange pPrDefault printBodyTextBeforeHeader printColBlack printerSettings printFormsData printFractionalCharacterWidth printPostScriptOverText printTwoOnOne
    proofErr proofState pStyle qFormat query readModeInkLockDown recipientData recipients relyOnVML removeDateAndTime removePersonalInformation result revisionView
    rFonts richText right rPr rPrChange rPrDefault rsid rsidRoot rsids rStyle rtl rtlGutter rubyAlign rubyPr saveFormsData saveInvalidXml savePreviewPicture
    saveSmartTagsAsXml saveSubsetFonts saveThroughXslt saveXmlDataOnly scrollbar sdtEndPr sdtPr sectPr sectPrChange selectFldWithFirstOrLastChar semiHidden separator
    settings shadow shapeDefaults shapeLayoutLikeWW8 shd showBreaksInFrames showEnvelope showingPlcHdr showXMLTags sig size sizeAuto smallCaps smartTagPr smartTagType
    snapToGrid sourceFileName spaceForUL spacing spacingInWholePoints specVanish splitPgBreakAndParaMark src start startOverride statusText storeMappedDataAs
    strictFirstAndLastChars strike style styleLink styleLockQFSet styleLockTheme stylePaneFormatFilter stylePaneSortMethod styles subFontBySize suff summaryLength
    suppressAutoHyphens suppressBottomSpacing suppressLineNumbers suppressOverlap suppressSpacingAtTopOfPage suppressSpBfAfterPgBrk suppressTopSpacing
    suppressTopSpacingWP swapBordersFacingPages sz szCs tabIndex table tabs tag targetScreenSz tblBorders tblCaption tblCellMar tblCellSpacing tblDescription tblGrid
    tblGridChange tblHeader tblInd tblLayout tblLook tblOverlap tblpPr tblPr tblPrChange tblPrEx tblPrExChange tblStyle tblStyleColBandSize tblStylePr
    tblStyleRowBandSize tblW tcBorders tcFitText tcMar tcPr tcPrChange tcW temporary text textAlignment textboxTightWrap textDirection textInput themeFontLang title titlePg
    tl2br tmpl top topLinePunct tr2bl trackRevisions trHeight trPr trPrChange truncateFontHeightsLikeWP6 type types u udl uiCompat97To2003 uiPriority ulTrailSpace
    underlineTabInNumList unhideWhenUsed uniqueTag updateFields useAltKinsokuLineBreakRules useAnsiKerningPairs useFELayout useNormalStyleForList usePrinterMetrics
    useSingleBorderforContiguousCells useWord2002TableStyleRules useWord97LineBreakRules useXSLTWhenSaving vAlign vanish vertAlign view viewMergedData vMerge w
    wAfter wBefore webHidden webSettings widowControl wordWrap wpJustification wpSpaceWidth wrapTrailSpaces writeProtection yearLong yearShort zoom
""".split())

ALWAYS = frozenset(name for names in ALWAYS_NAMED.values() for name in names.split())
STANDARD = frozenset(f"w:{name}" for name in TEXT | CONTAINERS | NO_CONTENT) | frozenset(name for name in ALWAYS if name.startswith("w:"))
CODE = frozenset(("w:instrText", "w:delInstrText", "w:fldSimple"))
# These have content without text. The last two are symbols that newer versions of Word write.
NEEDS_NAME = ALWAYS - CODE - {"w:fldData", "m:oMathPara"} | {"w16se:sym", "w16se:symEx"}
# An element of another namespace that stands here among the text may be content, so it needs a name too.
AMONG_TEXT = frozenset(f"w:{name}" for name in CONTAINERS - {"drawing", "pict", "object"})
# Lists of choices are form controls, but the choice that was made is ordinary text.
MAY_BE_NAMED = frozenset(("w:comboBox", "w:dropDownList"))
# An entry of these says something about text that is printed. It never excuses text that is missing.
REMARKS = frozenset("w:ins w:moveTo w:p w:r w:rFonts w:numPr w:hyperlink w:style".split())
MARKS = frozenset(("w:footnoteReference", "w:endnoteReference", "w:commentReference"))
SPECIAL = MAY_BE_NAMED | frozenset("w:hyperlink w:t w:rt w:style w:footnote w:endnote v:textpath mc:AlternateContent mc:Choice mc:Fallback".split()) | MARKS
DRAWING_PREFIXES = frozenset("wp wps wpg wpc pic v mc".split())
OTHER_KINDS = frozenset("""
    equation-text m:t m:r v:shape v:shapetype v:rect v:roundrect v:oval v:line v:polyline v:curve v:arc v:group v:image v:imagedata v:textbox v:textpath v:background
    v:fill wp:inline wp:anchor wps:wsp wps:txbx wps:linkedTxbx wpg:wgp wpg:grpSp wpc:wpc pic:pic mc:AlternateContent mc:Choice mc:Fallback a:blip a:graphic a:graphicData
    c:chart cx:chart dgm:relIds
""".split())

# Text of these is content even when it is only white space.
KEEPS_SPACE = frozenset("w:t w:delText w:instrText w:delInstrText m:t a:t".split())
LAYOUT_NUMBERS = frozenset("wp:posOffset wp:align wp14:pctWidth wp14:pctHeight wp14:pctPosHOffset wp14:pctPosVOffset".split())
SIZE_IN_ATTRIBUTE = {"w:fldSimple": "w:instr", "v:textpath": "string"}

STORIES = {"w:document": "document", "w:hdr": "header", "w:ftr": "footer", "w:footnotes": "footnotes", "w:endnotes": "endnotes", "w:comments": "comments"}
NO_CONTENT_PARTS = frozenset("""
    ct:Types rel:Relationships w:styles w:settings w:webSettings w:fonts w:numbering a:theme a:themeOverride cs:chartStyle cs:colorStyle dgm:layoutDef dgm:layoutDefHdrLst
    dgm:styleDef dgm:styleDefHdrLst dgm:colorsDef dgm:colorsDefHdrLst w15:commentsEx w16cid:commentsIds w16cex:commentsExtensible w15:people
""".split())
SET_ASIDE_PARTS = frozenset("cp:coreProperties ep:Properties op:Properties ds:datastoreItem dsp:drawing".split())
DATA_PARTS = {"c:chartSpace": "chart", "cx:chartSpace": "chart", "dgm:dataModel": "diagram"}
PART_KINDS = frozenset(STORIES.values()) - {"document"} | frozenset(DATA_PARTS.values())

FITS = {
    "document": frozenset(("heading", "paragraph", "list_item")), "header": frozenset(("heading", "paragraph", "list_item")), "footer": frozenset(("heading", "paragraph", "list_item")),
    "footnotes": frozenset(("heading", "paragraph", "list_item", "footnote")), "endnotes": frozenset(("heading", "paragraph", "list_item", "endnote")), "comments": frozenset(),
}

SPACE = " \t\r\n"
GONE = "\ufffd"
BLANKS = {code: None for code in range(0x3001) if chr(code).isspace()}
BLANKS[ord(GONE)] = None

# After the name of a field: switches, each with an argument that cannot be taken for other words of the code.
SWITCHES = re.compile(r'(?:\s*\\(?:[*@#](?:\s*(?:"[^"]*"|\u201c[^\u201d]*\u201d|[^\s"\\]+))?|[^\s\\"*@#](?:\s*(?:"[^"]*"|[\d-]+))?))*')
MAX_CODE = 1 << 16


class Equation(str):
    """Text of an equation. The output may have it in the paragraph or in an `equation` block."""


class Deleted(str):
    """Text that a tracked change took away."""


class Unsaid(Tuple[str, ...]):
    """Text before the separator of a field. It may be named as `w:t` in place of printed."""


Part = Union[str, Tuple[str, ...]]
"""A piece of text: exact, or one of several."""


class Words:
    """Text as a list of parts. Neighbours that are exact are one part."""

    __slots__ = ("parts", "run")

    def __init__(self) -> None:
        self.parts: List[Part] = []
        self.run: List[str] = []

    def seal(self) -> int:
        if self.run:
            self.parts.append("".join(self.run))
            self.run = []
        return len(self.parts)

    def add(self, options: Tuple[str, ...]) -> None:
        if len(options) == 1 and not isinstance(options, Unsaid):
            self.run.append(options[0])
        else:
            self.seal()
            self.parts.append(options)

    def add_equation(self, text: str) -> None:
        self.seal()
        self.parts.append(Equation(text))


def first_reading(parts: List[Part]) -> str:
    return "".join(part if isinstance(part, str) else part[0] for part in parts)


def matches(parts: List[Part], text: str, budget: Budget, has_equations: bool = True, names_code: bool = True) -> bool:
    """Whether the text is one of the readings of the parts."""
    if len(parts) == 1 and type(parts[0]) is str:
        return parts[0] == text
    places = {0}
    for part in parts:
        if isinstance(part, str):
            options: Tuple[str, ...] = (part if has_equations or not isinstance(part, Equation) else "",)
        else:
            options = (*part, "") if names_code and isinstance(part, Unsaid) else part
        budget.work(4 * len(places) * (len(options) + sum(map(len, options)) // 256))
        places = {place + len(option) for place in places for option in options if text.startswith(option, place)}
        if not places:
            return False
    return len(text) in places


def bare(text: str) -> str:
    """Text without white space and symbols, to find what belongs together."""
    return text.translate(BLANKS)


def readings_of(node: str, is_preserved: bool) -> List[Tuple[str, ...]]:
    """Word trims a text without `xml:space="preserve"`, and shows a line break or a tab in it as a space."""
    core = node if is_preserved else node.strip(SPACE)
    if len(core) == len(node) and "\n" not in node and "\t" not in node and "\r" not in node:
        return [(node,)]
    start = node.index(core) if core else len(node)
    found: List[Tuple[str, ...]] = [(node[:start], "")] if start else []
    for piece in re.split("([\t\r\n])", core):
        if piece:
            found.append((piece, " ") if piece in SPACE and piece != " " else (piece,))
    end = node[start + len(core):]
    return found + ([(end, "")] if end else [])


class Group:
    """All that one author inserted, deleted or moved in one paragraph."""

    __slots__ = ("words", "dates", "is_required", "has_end", "needs_end", "move")

    def __init__(self) -> None:
        self.words = Words()
        self.dates: Set[str] = set()
        self.is_required = self.has_end = self.needs_end = False
        self.move = ""


class Link(NamedTuple):
    address: FrozenSet[str]
    """The ways to write the address. Without an address and an anchor, the file does not say it plainly."""
    anchor: FrozenSet[str]
    parts: Optional[Tuple[int, int]]
    """The parts of the paragraph that are its text, or None when it goes on in another paragraph."""
    is_required: bool
    """Only when it has text too."""
    field: Optional["Field"]


class Reading(NamedTuple):
    text: str
    is_required: bool
    base: Tuple[int, int]
    """The parts of the paragraph that it is over."""


class Picture(NamedTuple):
    targets: Set[str]
    alts: Set[str]
    is_required: bool


class Field:
    __slots__ = ("codes", "sizes", "first", "start", "name", "is_plain", "is_code", "is_short", "is_told", "is_linked", "is_named", "is_live", "is_skipped", "is_outer", "is_excused", "has_inner")

    def __init__(self, first: "Paragraph", start: int):
        self.codes: List[str] = []
        self.sizes: Dict[str, List[int]] = {}
        """The number of elements with code, and the characters in them, by the name of the element."""
        self.first, self.start, self.name = first, start, ""
        self.is_code = self.is_named = self.is_live = self.is_outer = True
        self.is_plain = self.is_short = self.is_told = self.is_linked = self.is_skipped = self.is_excused = self.has_inner = False


class Flow:
    """Text that runs on by itself: a part, a note, a comment or a text box."""

    __slots__ = ("host", "fields", "open_codes", "stream", "is_full")

    def __init__(self, host: Optional["Paragraph"] = None):
        self.host = host
        self.fields: List[Field] = []
        self.open_codes = 0
        self.stream: List[str] = []
        self.is_full = False


class Cell:
    __slots__ = ("table", "row", "first", "last", "span", "vertical", "horizontal")

    def __init__(self, table: "Table", row: int, first: int):
        self.table, self.row, self.first, self.last, self.span = table, row, first, first, 1
        self.vertical = self.horizontal = ""

    def place(self) -> str:
        return f"{self.table.place()}!{letters(self.first)}{self.row}"


class Table:
    __slots__ = ("story", "number", "order", "cell", "box", "holder", "is_skipped", "is_excused", "rows", "next", "after", "grid", "widths", "open", "merged", "row_changes", "has_formatting", "printed", "is_printed", "last_row", "line", "head")

    def __init__(self, story: "Story", number: int, order: int, context: "Context"):
        self.story, self.number, self.order, self.cell, self.box, self.holder = story, number, order, context.cell, context.flow.host, context.holder
        self.is_skipped, self.is_excused = context.skip is not None, context.excused
        self.rows: List[List[Cell]] = []
        self.next = 1
        self.after = self.grid = self.last_row = 0
        self.widths = [0, 0, 0]
        self.open: Dict[Tuple[int, int], List[int]] = {}
        self.merged: List[List[int]] = []
        self.row_changes: Dict[Tuple[int, str, str], RowChange] = {}
        """By row, kind and author. The row 0 stands for all rows."""
        self.has_formatting = self.is_printed = False
        self.printed: Set[int] = set()
        self.line: Any = None
        self.head: Any = None

    def place(self) -> str:
        return f"{self.story.prefix}t{self.number}"

    def end_row(self) -> None:
        """Finds merged cells. A cell that continues one above it counts only when both have the same columns."""
        areas: List[Tuple[int, int, Cell]] = []
        row = len(self.rows)
        before = ""
        for cell in self.rows[-1]:
            if cell.horizontal == "continue" and before:
                first, _, start = areas[-1]
                areas[-1] = (first, cell.last, start)
            else:
                areas.append((cell.first, cell.last, cell))
            before = cell.horizontal
        still: Dict[Tuple[int, int], List[int]] = {}
        for first, last, cell in areas:
            above = self.open.get((first, last)) if cell.vertical == "continue" else None
            if above:
                above[3] = row
                if above[2] + 1 == row and first == last:
                    self.merged.append(above)
            else:
                above = [first, last, row, row]
                if last > first:
                    self.merged.append(above)
            if cell.vertical:
                still[(first, last)] = above
        self.open = still
        used = max((cell.last for cell in self.rows[-1]), default=0)
        for index, width in enumerate((used, self.next - 1, self.next - 1 + self.after)):
            self.widths[index] = max(self.widths[index], width)

    def ranges(self) -> List[str]:
        return [f"{letters(first)}{top}:{letters(last)}{bottom}" for first, last, top, bottom in self.merged]


class Paragraph:
    __slots__ = (
        "story", "number", "order", "cell", "box", "holder", "is_skipped", "is_copy", "is_needed", "is_excused", "is_printed", "words", "changes", "links", "notes", "pictures", "symbols",
        "readings", "wordart", "fields", "boxes", "full_boxes", "formatting", "needs_equation", "names_equation", "needs_formatting",
    )

    def __init__(self, story: "Story", number: int, order: int, context: "Context"):
        self.story, self.number, self.order, self.cell, self.box, self.holder = story, number, order, context.cell, context.flow.host, context.holder
        self.is_skipped, self.is_excused = context.skip is not None, context.excused
        self.is_copy = self.is_needed = self.is_printed = self.needs_equation = self.names_equation = self.needs_formatting = False
        self.words = Words()
        self.changes: Dict[Tuple[str, str], Group] = {}
        self.links: List[Link] = []
        self.notes: List[Tuple[Tuple[str, str], bool]] = []
        self.pictures: List[Picture] = []
        self.symbols: List[Tuple[str, bool]] = []
        self.readings: List[Reading] = []
        self.wordart: List[Tuple[str, bool]] = []
        self.fields: List[Field] = []
        self.boxes = self.full_boxes = 0
        self.formatting: Dict[str, Set[str]] = {}

    def place(self) -> str:
        return f"{self.story.prefix}p{self.number}"

    def group(self, change: "Change", budget: Budget) -> Group:
        kind, author, date = change
        group = self.changes.get((kind, author))
        if not group:
            budget.keep(700)
            group = self.changes[(kind, author)] = Group()
        group.dates.add(date)
        return group


class Holder:
    """A note or a comment."""

    __slots__ = ("kind", "id", "is_normal", "is_special", "author", "date", "paragraphs", "table", "last_id", "is_printed", "is_excused")

    def __init__(self, kind: str, attributes: Dict[str, str]):
        self.kind, self.id = kind, attributes.get("w:id", "")
        self.is_special = self.is_excused = False
        self.is_normal = attributes.get("w:type", "normal") == "normal"
        self.author, self.date, self.last_id, self.is_printed = attributes.get("w:author", ""), attributes.get("w:date", ""), "", False
        self.paragraphs: List[Paragraph] = []
        self.table: Optional[Table] = None
        """The first one that is not named."""

    def has_only_tables(self) -> bool:
        return self.table is not None and all(one.cell or one.box or one.is_excused for one in self.paragraphs)


class Range:
    """The words that a comment is about, and where it is."""

    __slots__ = ("places", "flow", "start", "end", "reference")

    def __init__(self) -> None:
        self.places: List[Spot] = []
        self.flow: Optional[Flow] = None
        self.start = 0
        self.end = self.reference = -1


Spot = Union[Paragraph, Table]
Change = Tuple[str, str, str]
"""Kind, author and date."""


class RowChange:
    """A change of a whole row, or of cells in it."""

    __slots__ = ("dates", "is_required")

    def __init__(self) -> None:
        self.dates: Set[str] = set()
        self.is_required = False


class Copy:
    """Text of one paragraph in a copy that is not read."""

    __slots__ = ("texts", "paragraph", "count", "size", "is_told", "is_plain")

    def __init__(self, paragraph: Optional[Paragraph]):
        self.texts: List[str] = []
        self.paragraph = paragraph
        self.count = self.size = 0
        self.is_told = self.is_plain = True
        """`is_plain`: all of it is in `w:t`, so naming `w:t` tells it."""


class Alternate:
    """One `mc:AlternateContent`: the copy that is read, and the text of the other copies."""

    __slots__ = ("branches", "is_named", "read", "skipped")

    def __init__(self) -> None:
        self.branches = 0
        self.is_named = False
        self.read: Dict[Tuple[int, str], List[str]] = {}
        """By paragraph and by what the text is: `text`, `deleted` or `code`."""
        self.skipped: Dict[Tuple[bool, int, str], Copy] = {}


class Context:
    """What holds for everything inside an element."""

    __slots__ = (
        "paragraph", "cell", "table", "flow", "holder", "change", "inserts", "excused", "covered", "skip", "is_inner", "alternate", "alternates", "is_preserved", "alts", "is_old", "reading", "around_reading",
    )

    def __init__(self) -> None:
        self.paragraph: Optional[Paragraph] = None
        self.cell: Optional[Cell] = None
        self.table: Optional[Table] = None
        self.flow = Flow()
        self.holder: Optional[Holder] = None
        self.change: Optional[Change] = None
        self.inserts: Tuple[Change, ...] = ()
        self.excused = self.covered = self.is_inner = self.is_preserved = self.is_old = False
        """`excused` holds for everything inside, `covered` not for a text box inside."""
        self.skip: Optional[Alternate] = None
        self.alternate: Optional[Alternate] = None
        self.alternates: Tuple[Alternate, ...] = ()
        self.alts: List[str] = []
        self.reading: Optional[List[str]] = None
        self.around_reading = 0
        """How many of the insertions are around the whole reading aid."""

    def but(self, **changes: Any) -> "Context":
        new = Context.__new__(Context)
        for name in Context.__slots__:
            setattr(new, name, changes[name] if name in changes else getattr(self, name))
        return new


class Story:
    __slots__ = ("part", "kind", "prefix", "paragraphs", "tables", "names_code")

    def __init__(self, part: str, kind: str):
        name = posixpath.basename(part)
        self.part, self.kind = part, kind
        self.prefix = "" if kind == "document" else (name[:-4] if name.casefold().endswith(".xml") else name) + "."
        self.paragraphs: List[Paragraph] = []
        self.tables: List[Table] = []
        self.names_code = False


class Tally:
    """How often an element is there and how much text is inside, in the ways that a reader may count."""

    __slots__ = ("counts", "open")

    def __init__(self) -> None:
        self.counts: Dict[Tuple[str, bool], List[int]] = {}
        self.open = 0

    def add(self, way: str, is_skipped: bool, sizes: List[int]) -> None:
        for has_copies in (True,) if is_skipped else (True, False):
            count = self.counts.setdefault((way, has_copies), [0, 0, 0])
            count[0] += 1
            count[1] += sizes[0 if has_copies else 2]
            count[2] += sizes[1 if has_copies else 3]

    def ways(self) -> Set[Tuple[int, int]]:
        found = set()
        for (way, has_copies), (count, text, layout) in self.counts.items():
            found |= {(count, text), (count, text - layout)}
            if way == "all" and ("union", has_copies) in self.counts:
                _, text, layout = self.counts[("union", has_copies)]
                found |= {(count, text), (count, text - layout)}
        return found


class Kind(NamedTuple):
    """What is known of an element name in one part."""

    name: str
    entry: Optional[str]
    """The name that `not_checked` has for it."""
    excuses: bool
    is_open: bool
    """Naming it tells what is inside too, apart from paragraphs of their own."""
    is_needed: bool
    """The output has to name it, also when it has no text."""
    is_foreign: bool
    handler: Optional["Handler"]


Closer = Optional[Callable[[], None]]
Handler = Callable[["Walk", Dict[str, str]], Closer]
HANDLERS: Dict[str, Handler] = {}


def handles(names: str) -> Callable[[Handler], Handler]:
    def register(function: Handler) -> Handler:
        HANDLERS.update(dict.fromkeys(names.split(), function))
        return function
    return register


def letters(column: int) -> str:
    text = ""
    while column > 0:
        column, digit = divmod(column - 1, 26)
        text = chr(65 + digit) + text
    return text


class Contents:
    """Everything the file holds, over all its parts."""

    def __init__(self, package: Package, unread: Set[str], named_parts: Set[str]):
        self.package, self.unread, self.named_parts, self.budget = package, unread, named_parts, package.budget
        self.stories: Dict[str, Story] = {}
        self.references: Dict[Tuple[str, str], List[Spot]] = {}
        self.notes: Dict[Tuple[str, str], Holder] = {}
        self.comments: List[Holder] = []
        self.ranges: Dict[str, Range] = {}
        self.bookmarks: Dict[str, List[Spot]] = {}
        self.moves_from: Set[str] = set()
        self.picture_parts: Set[str] = set()


class Walk:
    """Goes through the XML of one part once and writes down what it holds."""

    def __init__(self, contents: Contents, part: str, named: Dict[str, Tuple[int, int]], roots: Set[str], is_excused: bool = False):
        self.contents, self.part, self.named, self.roots, self.budget = contents, part, named, roots, contents.budget
        self.root = ""
        self.renamed: Dict[str, str] = {}
        """The usual names of elements that `not_checked` names with the prefix of the file."""
        self.story: Optional[Story] = None
        self.context = Context()
        self.context.excused = self.context.covered = is_excused
        self.stack: List[Tuple[Kind, Context, Closer, Optional[Tuple[List[int], bool, int]]]] = []
        self.kind = self.parent = Kind("", None, False, False, False, False, None)
        self.names = Names()
        self.kinds: Dict[Name, Kind] = {}
        self.tallies: Dict[str, Tally] = {}
        self.sizes = [0, 0, 0, 0]
        self.order = 0
        self.waiting: List[List[Spot]] = []
        self.waiting_inside: List[List[Spot]] = []
        """Marks that have the next table already, and wait for its first paragraph."""
        self.fields: List[Field] = []
        self.move_to = ""
        self.untold: Dict[str, List[Any]] = {}
        self.strays: Dict[str, Dict[Tuple[bool, bool], List[int]]] = {}
        """Text that only some elements of a name have to be named for. The key says whether it is in a copy or named content, and whether it is blank."""
        self.only_copies: List[Tuple[Copy, str, str]] = []
        self.marks: Dict[str, List[Tuple[str, Tuple[bool, bool, bool]]]] = {}
        """The ids that note and comment marks refer to, and whether each mark is deleted, in named content or in a second copy."""

    def run(self) -> "Walk":
        self.contents.package.parse(self.part, self.start, self.end, self.text)
        for field in self.fields:
            name_field(field)
        for places in self.waiting:
            if self.story and self.story.paragraphs:
                places.append(self.story.paragraphs[-1])
        if self.story:
            self.settle_texts(self.story)
        return self

    def text_ways(self) -> List[Set[Tuple[int, int]]]:
        """What `w:t` may be named for: field code and copies, one of them, or neither."""
        return [self.stray_ways("w:t", *groups) for groups in (("code", "copy"), ("code",), ("copy",), ())]

    def settle_texts(self, story: Story) -> None:
        """Naming `w:t` tells only the texts that it counts."""
        said = self.named.get("w:t")
        both, code, copies, _ = self.text_ways()
        story.names_code = said is not None and (said in both or said in code)
        names_copies = said is not None and (said in both or said in copies and not story.names_code)
        for copy, group, place in self.only_copies:
            paragraph = copy.paragraph
            if group == "text" and copy.is_plain and names_copies:
                continue
            if not paragraph or not paragraph.is_skipped or group == "deleted":
                self.lose("mc:Fallback", copy.size, place)
            elif group == "text":
                paragraph.is_needed = True
            else:
                for field in paragraph.fields:
                    field.is_skipped = False

    def kind_of(self, element: Name) -> Kind:
        name = element.usual
        is_unknown = not element.is_office or name.startswith("w:") and name not in STANDARD
        if element.is_office and name not in self.named and element.written in self.named and all(known.entry != element.written for known in self.kinds.values()):
            self.renamed[element.written] = name
            self.named[name] = self.named.pop(element.written)
        entry = name if name in self.named else element.local if not element.is_office and element.local in self.named else None
        unread = self.contents.unread
        excuses = entry is not None and name not in REMARKS and (
            is_unknown or name in unread or name in ("w:rt", "v:textpath") or name in ("m:oMath", "m:oMathPara") and "equation-text" in unread
        )
        handler = HANDLERS.get(name) or (on_shape if name.startswith("v:") else on_alt_text if element.local == "cNvPr" else None)
        is_other = name not in STANDARD and name.split(":")[0] not in DRAWING_PREFIXES
        is_open = excuses or entry is not None and name not in CODE and (name in ALWAYS or is_other)
        made = self.kinds[element] = Kind(name, entry, excuses, is_open, entry is None and (is_unknown or name in NEEDS_NAME), entry is None and not name.startswith(("w:", "mc:", "m:")) and name not in CHANGES, handler)
        return made

    def start(self, element: Name, raw: Dict[str, str]) -> None:
        kind = self.kinds.get(element) or self.kind_of(element)
        if self.stack:
            self.parent = self.stack[-1][0]
        else:
            self.root = kind.name
            if kind.name in self.roots:
                self.story = self.contents.stories[self.part] = Story(self.part, STORIES[kind.name])
        before, closer, snapshot = self.context, None, None
        if raw and SPACE_KEY in raw:
            self.context = self.context.but(is_preserved=raw[SPACE_KEY] == "preserve")
        if kind.excuses and not self.context.excused:
            self.context = self.context.but(excused=True)
        is_needed = kind.is_needed or kind.is_foreign and self.parent.name in AMONG_TEXT
        attributes = attributes_of(self.names, raw) if raw and (kind.handler or kind.entry or is_needed) else {}
        if self.story and is_needed and not self.context.covered and not self.context.excused and not self.context.skip and not self.is_told_by_part(attributes):
            self.lose(kind.name, 0)
        if self.story and kind.handler and not self.context.is_old:
            self.kind = kind
            closer = kind.handler(self, attributes)
        if kind.entry:
            own = SIZE_IN_ATTRIBUTE.get(kind.name)
            snapshot = (list(self.sizes), not before.covered, len(attributes.get(own, "")) if own else -1)
            self.tallies.setdefault(kind.entry, Tally()).open += 1
            if kind.is_open and not self.context.covered:
                self.context = self.context.but(covered=True)
        self.stack.append((kind, before, closer, snapshot))

    def end(self) -> None:
        kind, before, closer, snapshot = self.stack.pop()
        if closer:
            closer()
        if snapshot and kind.entry:
            sizes, is_outer, own = snapshot
            sizes = [now - then for now, then in zip(self.sizes, sizes)] if own < 0 else [own, 0, own, 0]
            if kind.name == "v:textpath":
                sizes = [own + now - then if index % 2 == 0 else now - then for index, (now, then) in enumerate(zip(self.sizes, snapshot[0]))]
            tally = self.tallies[kind.entry]
            tally.open -= 1
            is_skipped = self.context.skip is not None
            tally.add("all", is_skipped, sizes)
            if tally.open == 0 and own < 0:
                tally.add("union", is_skipped, sizes)
            if is_outer:
                tally.add("outer", is_skipped, sizes)
        self.context = before

    def is_told_by_part(self, attributes: Dict[str, str]) -> bool:
        """An embedded file is named once, by its part or by the element that holds it."""
        relations = self.contents.package.relations(self.part)
        targets = [relations[value].part for key, value in attributes.items() if key.startswith("r:") and value in relations]
        return any(target in self.contents.named_parts for target in targets)

    def lose(self, name: str, size: int, place: str = "") -> None:
        """Writes down content that the output has to name, and does not."""
        lost = self.untold.get(name)
        if not lost:
            self.budget.keep(500)
            lost = self.untold[name] = [0, 0, place or self.place()]
        lost[0] += 1
        lost[1] += size

    def place(self) -> str:
        paragraph = self.context.paragraph or self.context.flow.host
        return paragraph.place() if paragraph else self.part

    def stray(self, group: str, size: int, count: int = 1, is_blank: bool = False) -> None:
        known = self.strays.setdefault(group, {}).setdefault((self.context.skip is not None or self.context.excused, is_blank), [0, 0])
        known[0] += count
        known[1] += size

    def stray_ways(self, *groups: str) -> Set[Tuple[int, int]]:
        """The numbers of these groups together, with and without copies and blank texts."""
        ways = set()
        for hidden, blank in ((True, True), (True, False), (False, True), (False, False)):
            chosen = [numbers for group in groups for key, numbers in self.strays.get(group, {}).items() if key[0] <= hidden and key[1] <= blank]
            if chosen:
                ways.add((sum(numbers[0] for numbers in chosen), sum(numbers[1] for numbers in chosen)))
        return ways

    def text(self, node: str) -> None:
        kind, context, paragraph = self.stack[-1][0], self.context, self.context.paragraph
        name = kind.name
        if name not in KEEPS_SPACE and not node.strip(SPACE):
            return
        size, layout = len(node), len(node) if name in LAYOUT_NUMBERS else 0
        self.sizes[0] += size
        self.sizes[1] += layout
        if not context.skip:
            self.sizes[2] += size
            self.sizes[3] += layout
        if self.story and name in ("w:instrText", "w:delInstrText"):
            self.add_code(kind, node)
        elif self.story and name in ("w:t", "w:delText", "m:t") and paragraph:
            is_deleted = name == "w:delText" or context.change is not None
            if name == "w:delText" and kind.entry and not context.change:
                self.note_copy(node, "deleted", kind)
                self.stray(name, size)
            elif not is_deleted and context.reading is not None:
                self.note_copy(node, "text", kind)
                self.budget.keep_text(node)
                context.reading.append(node)
                self.add_to_insertions(readings_of(node, context.is_preserved))
            elif not is_deleted and name == "m:t":
                self.say([(node,)], node, kind)
            else:
                if not is_deleted and context.flow.open_codes > 0:
                    self.stray("code", size, is_blank=not node.strip(SPACE))
                self.budget.check(400 * sum(map(node.count, "\t\r\n")))
                self.say(readings_of(node, context.is_preserved), node, kind, is_deleted)
        elif not layout:
            if self.story:
                self.note_copy(node, "text", kind)
            if context.skip or context.excused:
                return
            if kind.entry:
                self.stray(name, size)
            elif not context.covered:
                self.lose(name, size)

    def note_copy(self, text: str, group: str, kind: Optional[Kind]) -> None:
        """Keeps text inside `mc:AlternateContent`, to see later whether each copy has the same. A tab or a symbol has no kind."""
        context = self.context
        key = id(context.paragraph), group
        if context.skip:
            self.budget.keep_text(text)
            copy = context.skip.skipped.get((context.is_inner, *key))
            if not copy:
                self.budget.keep(500)
                copy = context.skip.skipped[(context.is_inner, *key)] = Copy(context.paragraph)
            copy.texts.append(text)
            if kind:
                copy.is_told = copy.is_told and bool(context.excused or context.covered or context.skip.is_named or kind.entry and kind.name != "w:t")
                copy.is_plain = copy.is_plain and kind.name == "w:t"
                if kind.name not in SIZE_IN_ATTRIBUTE:
                    copy.count += 1
                    copy.size += len(text)
        for alternate in () if context.skip else context.alternates:
            self.budget.keep_text(text)
            alternate.read.setdefault(key, []).append(text)

    def is_loose(self) -> bool:
        """Outside a paragraph, or inside a second copy but in a paragraph that is read."""
        context = self.context
        return not context.paragraph or context.skip is not None and not context.paragraph.is_skipped

    def is_live(self) -> bool:
        """The output must show this: it is not deleted, not a second copy and not named."""
        return not (self.context.change or self.context.excused or self.context.skip)

    def add_mark(self, attributes: Dict[str, str]) -> None:
        context = self.context
        self.marks.setdefault(self.kind.name, []).append((attributes.get("w:id", ""), (context.change is not None, context.excused, context.skip is not None)))

    def say(self, readings: List[Tuple[str, ...]], text: str, kind: Optional[Kind], is_deleted: bool = False) -> None:
        """Adds text to the paragraph, to its changes and to the words that a comment may be about."""
        context, paragraph = self.context, self.context.paragraph
        self.note_copy(text, "deleted" if is_deleted else "text", kind)
        if self.is_loose() or not paragraph:
            return
        for _ in range(1 + len(context.inserts)):
            self.budget.keep_text(text)
            self.budget.keep(60 * len(readings))
        is_equation = kind is not None and kind.name == "m:t"
        change = context.change or (("deletion", "", "") if is_deleted else None)
        in_code = change is None and context.flow.open_codes > 0
        may_be_absent = context.excused or in_code and text in SPACE
        if may_be_absent:
            readings = [(*options, "") for options in readings]
        elif in_code:
            readings = [Unsaid(options) for options in readings]
        elif not change and text.strip():
            context.flow.is_full = True
        if change:
            self.add_change(change, readings, not context.excused)
        else:
            for options in readings:
                if is_equation:
                    paragraph.words.add_equation(options[0])
                    paragraph.names_equation = paragraph.names_equation or may_be_absent
                else:
                    paragraph.words.add(options)
        if not in_code:
            context.flow.stream.append(Deleted(text) if change else Equation(text) if is_equation else text)
        for insert in context.inserts:
            self.add_change(insert, [(*options, "") for options in readings] if change or is_equation else readings, change is None and not context.excused)

    def add_change(self, change: Change, readings: List[Tuple[str, ...]], is_required: bool) -> None:
        paragraph = self.context.paragraph
        if self.is_loose() or not paragraph:
            return
        group = paragraph.group(change, self.budget)
        group.is_required = group.is_required or is_required
        if change[0] == "move to":
            group.move = self.move_to
        for options in readings:
            group.words.add(options)

    def add_to_insertions(self, readings: List[Tuple[str, ...]]) -> None:
        """The text of a reading aid is not in the paragraph, but an insertion in it is a change of the paragraph."""
        for insert in self.context.inserts[self.context.around_reading:]:
            self.budget.keep(60 * len(readings))
            self.budget.keep_text("".join(options[0] for options in readings))
            self.add_change(insert, readings, not self.context.excused)

    def add_object(self) -> None:
        """A picture, a mark, an equation or a field code in a tracked change makes the change count, also without text."""
        for change in (*self.context.inserts, *((self.context.change,) if self.context.change else ())):
            self.add_change(change, [], not self.context.excused)

    def add_code(self, kind: Kind, node: str) -> None:
        self.note_copy(node, "code", kind)
        fields = self.context.flow.fields
        if fields and fields[-1].is_code:
            self.budget.keep_text(node)
            fields[-1].codes.append(node)
            fields[-1].sizes[kind.name][1] += len(node)
        elif not (kind.entry or self.context.covered or self.context.excused or self.context.skip) and node.strip():
            self.lose(kind.name, len(node))


def leave_loose(walk: Walk) -> Callable[[], None]:
    """A paragraph or table outside every note of its part is only named."""
    name, before = walk.kind.name, walk.sizes[0]
    if not walk.story or walk.story.kind not in ("footnotes", "endnotes", "comments") or walk.context.holder or walk.context.excused or not walk.kind.entry:
        return lambda: None
    walk.context = walk.context.but(excused=True)
    return lambda: walk.stray(name, walk.sizes[0] - before)


@handles("w:p")
def on_paragraph(walk: Walk, attributes: Dict[str, str]) -> Closer:
    end_loose = leave_loose(walk)
    context, story = walk.context, walk.story
    assert story
    walk.budget.keep(1_100)
    walk.order += 1
    paragraph = Paragraph(story, len(story.paragraphs) + 1, walk.order, context)
    story.paragraphs.append(paragraph)
    flow = context.flow
    if flow.fields:
        walk.budget.keep(8 * len(flow.fields))
        paragraph.fields.extend(flow.fields)
    if not context.skip:
        for places in (*walk.waiting, *walk.waiting_inside):
            places.append(paragraph)
        walk.waiting, walk.waiting_inside = [], []
        if context.holder:
            context.holder.paragraphs.append(paragraph)
            context.holder.last_id = attributes.get("w14:paraId", "").casefold()
    for change in (*context.inserts, *((context.change,) if context.change else ())):
        paragraph.group(change, walk.budget)
    walk.context = context.but(paragraph=paragraph)

    def close() -> None:
        end_loose()
        paragraph.words.seal()
        for group in paragraph.changes.values():
            group.words.seal()
    return close


def mark_place(walk: Walk, places: List[Spot]) -> None:
    """A mark is in a paragraph, or belongs to the next one and to a table before it."""
    if walk.context.paragraph:
        places.append(walk.context.paragraph)
    else:
        if walk.context.cell:
            places.append(walk.context.cell.table)
        walk.waiting.append(places)


@handles("w:tbl")
def on_table(walk: Walk, attributes: Dict[str, str]) -> Closer:
    end_loose = leave_loose(walk)
    context, story = walk.context, walk.story
    assert story
    walk.budget.keep(1_300)
    walk.order += 1
    table = Table(story, len(story.tables) + 1, walk.order, context)
    story.tables.append(table)
    if not context.skip:
        for places in walk.waiting:
            places.append(table)
        walk.waiting_inside += walk.waiting
        walk.waiting = []
        context.flow.is_full = context.flow.is_full or walk.is_live()
        if context.holder and not context.excused:
            context.holder.table = context.holder.table or table
    walk.context = context.but(table=table, cell=None, paragraph=None)
    return end_loose


def own_table(walk: Walk) -> Optional[Table]:
    """The table around, unless this is a second copy inside a table that is read."""
    table = walk.context.table
    return None if table and walk.context.skip and not table.is_skipped else table


@handles("w:tr")
def on_row(walk: Walk, attributes: Dict[str, str]) -> Closer:
    table = own_table(walk)
    if not table:
        return None
    walk.budget.keep(200)
    table.rows.append([])
    table.next, table.after = 1, 0
    return table.end_row


@handles("w:tc")
def on_cell(walk: Walk, attributes: Dict[str, str]) -> Closer:
    table = own_table(walk)
    if not table or not table.rows:
        return None
    walk.budget.keep(300)
    cell = Cell(table, len(table.rows), table.next)
    table.rows[-1].append(cell)
    walk.context = walk.context.but(cell=cell, paragraph=None)

    def close() -> None:
        cell.last = cell.first + cell.span - 1
        table.next = cell.last + 1
    return close


@handles("w:gridSpan w:vMerge w:hMerge w:gridBefore w:gridAfter w:gridCol")
def on_grid(walk: Walk, attributes: Dict[str, str]) -> Closer:
    table, cell, name, parent = own_table(walk), walk.context.cell, walk.kind.name, walk.parent.name
    value = attributes.get("w:val")
    if cell and table and parent == "w:tcPr":
        if name == "w:gridSpan":
            cell.span = max(1, number_of(value, 1))
        else:
            setattr(cell, "vertical" if name == "w:vMerge" else "horizontal", value or "continue")
    elif table and parent == "w:trPr" and name == "w:gridBefore":
        table.next += max(0, number_of(value, 0))
    elif table and parent == "w:trPr":
        table.after = max(0, number_of(value, 0))
    elif table and parent == "w:tblGrid":
        table.grid += 1
    return None


CHARACTERS = {
    "w:tab": ("\t",), "w:ptab": ("\t",), "w:br": ("\n",), "w:cr": ("\n",), "w:noBreakHyphen": ("\u2011",), "w:softHyphen": ("\u00ad",), "w:sym": (GONE,),
}


@handles(" ".join(CHARACTERS))
def on_character(walk: Walk, attributes: Dict[str, str]) -> Closer:
    name, context = walk.kind.name, walk.context
    if walk.parent.name == "w:tabs" or not context.paragraph:
        return None
    if context.reading is not None and not context.change:
        walk.add_to_insertions([CHARACTERS[name]])
        return None
    if context.flow.open_codes:
        walk.stray(name, 0)
    options: Tuple[str, ...] = CHARACTERS[name]
    if name == "w:br" and attributes.get("w:type") in ("page", "column"):
        options = ("\n", "")
    if name == "w:sym" and not walk.is_loose():
        walk.budget.keep(200)
        context.paragraph.symbols.append((f"{attributes.get('w:font', '')} {attributes.get('w:char', '')}".strip(), walk.is_live()))
        walk.add_object()
    walk.say([options], options[0], None, context.change is not None)
    return None


CHANGES = {"w:ins": "insertion", "w:del": "deletion", "w:moveFrom": "move from", "w:moveTo": "move to", "w:cellIns": "insertion", "w:cellDel": "deletion", "w14:conflictIns": "insertion", "w14:conflictDel": "deletion"}


@handles(" ".join(CHANGES))
def on_change(walk: Walk, attributes: Dict[str, str]) -> Closer:
    context, parent = walk.context, walk.parent.name
    change = (CHANGES[walk.kind.name], attributes.get("w:author", ""), attributes.get("w:date", ""))
    table = own_table(walk)
    if parent in ("w:trPr", "w:tcPr"):
        if table and table.rows:
            for row in (len(table.rows), 0):
                walk.budget.keep(500)
                known = table.row_changes.setdefault((row, *change[:2]), RowChange())
                known.dates.add(change[2])
                known.is_required = known.is_required or not (context.excused or walk.kind.entry)
    elif parent == "w:rPr":
        if len(walk.stack) > 1 and walk.stack[-2][0].name == "w:pPr" and context.paragraph and not walk.is_loose():
            group = context.paragraph.group(change, walk.budget)
            group.has_end = True
            group.needs_end = change[0] == "deletion" and not context.excused
    elif not parent.endswith("Pr"):
        if change[0] in ("deletion", "move from"):
            walk.context = context.but(change=change, inserts=context.inserts + ((context.change,) if context.change else ()))
        elif not walk.kind.entry:
            walk.context = context.but(inserts=(*context.inserts, change))
        walk.budget.keep(8 * len(walk.context.inserts))
        if context.paragraph:
            walk.add_object()
    return None


@handles("w:moveFromRangeStart w:moveToRangeStart w:moveToRangeEnd")
def on_move_range(walk: Walk, attributes: Dict[str, str]) -> Closer:
    if walk.kind.name == "w:moveFromRangeStart":
        walk.budget.keep(200)
        walk.contents.moves_from.add(attributes.get("w:name", ""))
    else:
        walk.move_to = attributes.get("w:name", "")
    return None


@handles("w:rPrChange w:pPrChange w:sectPrChange w:tblPrChange w:tblPrExChange w:trPrChange w:tcPrChange w:tblGridChange w:numberingChange w:cellMerge")
def on_formatting(walk: Walk, attributes: Dict[str, str]) -> Closer:
    """The old look is inside, so nothing in it counts."""
    context = walk.context
    author, date = attributes.get("w:author", ""), attributes.get("w:date", "")
    if context.paragraph and not walk.is_loose():
        is_needed = walk.kind.name in ("w:rPrChange", "w:pPrChange") and walk.is_live() and not walk.kind.entry
        walk.budget.keep(100)
        dates = context.paragraph.formatting.setdefault(author, set())
        dates.add(date)
        context.paragraph.needs_formatting = context.paragraph.needs_formatting or is_needed
    elif context.table:
        context.table.has_formatting = True
    walk.context = context.but(is_old=True)
    return None


def new_field(walk: Walk, paragraph: Paragraph) -> Field:
    walk.budget.keep(900)
    context = walk.context
    field = Field(paragraph, paragraph.words.seal())
    field.is_live, field.is_skipped, field.is_outer, field.is_excused = walk.is_live(), context.skip is not None, not context.covered, context.excused
    walk.fields.append(field)
    if not walk.is_loose():
        paragraph.fields.append(field)
    return field


@handles("w:fldChar")
def on_field_mark(walk: Walk, attributes: Dict[str, str]) -> Closer:
    paragraph, flow, mark = walk.context.paragraph, walk.context.flow, attributes.get("w:fldCharType")
    if not paragraph:
        return None
    if mark == "begin":
        if flow.fields and flow.fields[-1].is_code:
            flow.fields[-1].has_inner = True
        flow.fields.append(new_field(walk, paragraph))
        flow.open_codes += 1
    elif flow.fields and mark in ("separate", "end"):
        field = flow.fields[-1]
        flow.open_codes -= field.is_code
        field.is_code = False
        if mark == "end":
            flow.fields.pop()
            end_field(walk, field, paragraph)
    return None


@handles("w:instrText w:delInstrText")
def on_code(walk: Walk, attributes: Dict[str, str]) -> Closer:
    fields = walk.context.flow.fields
    walk.add_object()
    if fields and fields[-1].is_code:
        fields[-1].sizes.setdefault(walk.kind.name, [0, 0])[0] += 1
        fields[-1].is_named = fields[-1].is_named and bool(walk.kind.entry or walk.context.covered)
    return None


@handles("w:fldSimple")
def on_simple_field(walk: Walk, attributes: Dict[str, str]) -> Closer:
    paragraph, code = walk.context.paragraph, attributes.get("w:instr", "")
    walk.note_copy(code, "code", walk.kind)
    if not paragraph:
        return None
    field = new_field(walk, paragraph)
    walk.budget.keep_text(code)
    field.codes, field.is_code, field.is_named = [code], False, bool(walk.kind.entry or walk.context.covered)
    field.sizes[walk.kind.name] = [1, len(code)]
    return lambda: end_field(walk, field, paragraph)


def name_field(field: Field) -> None:
    code = "".join(field.codes).strip()
    field.codes = [code]
    found = re.match(r'=|[^\s\\"]{1,100}', code)
    field.name = found.group().upper() if found else ""
    field.is_plain = found is not None and field.name != "HYPERLINK" and len(code) < 1_000 and SWITCHES.fullmatch(code, found.end()) is not None


def end_field(walk: Walk, field: Field, paragraph: Paragraph) -> None:
    name_field(field)
    if field.name == "HYPERLINK" and not walk.is_loose() and field.first is paragraph:
        walk.budget.keep(900)
        field.is_short = True
        paragraph.links.append(link_of(field, (field.start, paragraph.words.seal()), walk.budget))


def link_of(field: Field, parts: Optional[Tuple[int, int]], budget: Budget) -> Link:
    """The link of a `HYPERLINK` field. A field inside its code can be a part of the address, so then nothing is sure."""
    address, anchor = hyperlink_of(field.codes[0], budget)
    is_vague = field.has_inner
    return Link(frozenset() if is_vague else address, anchor, parts, field.is_live and not is_vague and parts is not None and bool(address or anchor), field)


def hyperlink_of(code: str, budget: Budget) -> Tuple[FrozenSet[str], FrozenSet[str]]:
    """The address and the anchor of a `HYPERLINK` field, as written and without the doubled backslashes."""
    if len(code) > MAX_CODE:
        raise TooLarge("too large to compare: a field code is too long")
    budget.work(len(code) * (1 + code.count('"') + code.count("\u201c")))
    words = [quoted or curly or bare_word for quoted, curly, bare_word in re.findall(r'"((?:[^"\\]|\\.)*)"|\u201c([^\u201d]*)\u201d|(\S+)', code)][1:]
    found: Dict[str, str] = {}
    switch = ""
    for word in words:
        if re.fullmatch(r"\\[a-zA-Z]", word):
            switch = word.lower()
            if switch in ("\\n", "\\m", "\\h"):
                switch = ""
        else:
            found.setdefault(switch, word)
            switch = ""
    return tuple(frozenset((found[key], re.sub(r"\\(.)", r"\1", found[key]))) - {""} if key in found else frozenset() for key in ("", "\\l"))  # type: ignore


@handles("w:hyperlink")
def on_hyperlink(walk: Walk, attributes: Dict[str, str]) -> Closer:
    paragraph = walk.context.paragraph
    relation = walk.contents.package.relations(walk.part).get(attributes.get("r:id", ""))
    address, anchor, location = relation.target if relation else "", attributes.get("w:anchor", ""), attributes.get("w:docLocation", "")
    if attributes.get("r:id") and not relation and not anchor and walk.is_live() and not walk.kind.entry:
        walk.lose("w:hyperlink", 0)
    if not paragraph or walk.is_loose() or not (address or anchor or location):
        return None
    start, is_required = paragraph.words.seal(), walk.is_live() and bool(address or anchor) and not (attributes.get("r:id") and not relation and walk.kind.entry)
    addresses = frozenset((address, f"{address}#{location}" if location else "")) - {""}
    walk.budget.keep(900 + 4 * len(location))

    def close() -> None:
        assert paragraph
        paragraph.links.append(Link(addresses, frozenset((anchor,)) - {""}, (start, paragraph.words.seal()), is_required, None))
    return close


def allow_link(walk: Walk, address: str) -> None:
    """A link on a picture or a shape. The output may have it."""
    paragraph = walk.context.paragraph
    if address and paragraph and not walk.is_loose():
        walk.budget.keep(900)
        paragraph.links.append(Link(frozenset((address,)), frozenset(), None, False, None))


@handles("a:hlinkClick a:hlinkHover a:hlinkMouseOver")
def on_picture_link(walk: Walk, attributes: Dict[str, str]) -> Closer:
    relation = walk.contents.package.relations(walk.part).get(attributes.get("r:id", ""))
    allow_link(walk, relation.target if relation else "")
    return None


@handles("w:footnoteReference w:endnoteReference")
def on_note_reference(walk: Walk, attributes: Dict[str, str]) -> Closer:
    """A mark says where its note belongs, also where the mark itself is not printed."""
    paragraph = walk.context.paragraph
    walk.budget.keep(300)
    key = walk.kind.name[2:].replace("Reference", ""), attributes.get("w:id", "")
    mark_place(walk, walk.contents.references.setdefault(key, []))
    if paragraph and not walk.is_loose():
        paragraph.notes.append((key, walk.is_live()))
        walk.add_mark(attributes)
        walk.add_object()
    return None


@handles("w:footnote w:endnote w:comment")
def on_holder(walk: Walk, attributes: Dict[str, str]) -> Closer:
    contents, kind = walk.contents, walk.kind.name[2:]
    assert walk.story
    if walk.story.kind != kind + "s":
        return None
    walk.budget.keep(600)
    key = kind, attributes.get("w:id", "")
    holder = Holder(kind, attributes)
    holder.is_special = is_special = kind != "comment" and not holder.is_normal
    holder.is_excused = is_excused = walk.context.excused or is_special and bool(walk.kind.entry)
    if kind == "comment":
        contents.comments.append(holder)
    elif key not in contents.notes or contents.notes[key].is_special or not contents.notes[key].paragraphs:
        contents.notes[key] = holder
    walk.context = walk.context.but(flow=Flow(), holder=holder, excused=is_excused)
    before = walk.sizes[0]

    def close() -> None:
        size = walk.sizes[0] - before
        is_blank = not size and not any(paragraph.words.parts or paragraph.pictures for paragraph in holder.paragraphs)
        walk.stray(kind if is_special else "normal " + kind, size, is_blank=is_blank)
    return close


@handles("w:commentRangeStart w:commentRangeEnd w:commentReference")
def on_comment_mark(walk: Walk, attributes: Dict[str, str]) -> Closer:
    context, name = walk.context, walk.kind.name
    if name == "w:commentReference" and context.paragraph:
        walk.add_mark(attributes)
    if context.skip:
        return None
    walk.budget.keep(500)
    found = walk.contents.ranges.setdefault(attributes.get("w:id", ""), Range())
    if name == "w:commentRangeEnd":
        found.end = len(context.flow.stream) if context.flow is found.flow else -1
        return None
    mark_place(walk, found.places)
    if name == "w:commentRangeStart":
        found.flow, found.start = context.flow, len(context.flow.stream)
    elif context.flow is found.flow:
        found.reference = len(context.flow.stream)
    return None


@handles("w:bookmarkStart")
def on_bookmark(walk: Walk, attributes: Dict[str, str]) -> Closer:
    walk.budget.keep(300)
    mark_place(walk, walk.contents.bookmarks.setdefault(attributes.get("w:name", "").casefold(), []))
    return None


@handles("w:rt")
def on_reading(walk: Walk, attributes: Dict[str, str]) -> Closer:
    paragraph, is_live, is_loose = walk.context.paragraph, walk.is_live(), walk.is_loose()
    text: List[str] = []
    walk.context = walk.context.but(reading=text, around_reading=len(walk.context.inserts))

    def close() -> None:
        if paragraph and not is_loose and text:
            walk.budget.keep(300)
            paragraph.readings.append(Reading("".join(text), is_live, (0, 0)))
    return close


@handles("w:ruby")
def on_ruby(walk: Walk, attributes: Dict[str, str]) -> Closer:
    """The words under the readings are the only text of it in the paragraph."""
    paragraph = walk.context.paragraph
    if not paragraph or walk.is_loose():
        return None
    start, known = paragraph.words.seal(), len(paragraph.readings)

    def close() -> None:
        assert paragraph
        base = start, paragraph.words.seal()
        paragraph.readings[known:] = [reading._replace(base=base) for reading in paragraph.readings[known:]]
    return close


@handles("w:txbxContent wne:txbxContent")
def on_text_box(walk: Walk, attributes: Dict[str, str]) -> Closer:
    context, paragraph, flow = walk.context, walk.context.paragraph, Flow(walk.context.paragraph)
    is_loose = walk.is_loose()
    walk.context = context.but(flow=flow, paragraph=None, cell=None, table=None, inserts=(), reading=None, covered=context.excused)

    def close() -> None:
        if paragraph and not is_loose:
            paragraph.boxes += 1
            paragraph.full_boxes += flow.is_full
    return close


@handles("mc:AlternateContent")
def on_alternate(walk: Walk, attributes: Dict[str, str]) -> Closer:
    context, alternate = walk.context, Alternate()
    walk.budget.keep(500)
    walk.context = context.but(alternate=alternate)
    return lambda: compare_copies(walk, alternate)


@handles("mc:Choice mc:Fallback")
def on_branch(walk: Walk, attributes: Dict[str, str]) -> Closer:
    """The first branch is read."""
    context, alternate = walk.context, walk.context.alternate
    if not alternate:
        return None
    alternate.branches += 1
    if context.skip:
        walk.context = context.but(is_inner=context.is_inner or alternate.branches > 1)
    elif alternate.branches == 1:
        walk.context = context.but(alternates=(*context.alternates, alternate))
        walk.budget.keep(8 * len(context.alternates))
    else:
        alternate.is_named = bool(walk.kind.entry) or "mc:AlternateContent" in walk.named
        walk.context = context.but(skip=alternate, flow=Flow(context.flow.host))
    return None


def compare_copies(walk: Walk, alternate: Alternate) -> None:
    """Finds text that only a copy has that is not read. It must be told in another way."""
    read = Counter((group, bare("".join(texts))) for (_, group), texts in alternate.read.items())
    known = set(read)
    for (is_inner, _, group), copy in sorted(alternate.skipped.items(), key=lambda item: item[0][0]):
        text = bare("".join(copy.texts))
        if not text:
            continue
        paragraph, key = copy.paragraph, (group, text)
        if read[key] > 0 or is_inner and key in known:
            read[key] -= 1
            if paragraph and paragraph.is_skipped and group != "code":
                paragraph.is_copy = True
            continue
        known.add(key)
        walk.stray("copy" if copy.is_plain else "other copy", copy.size, copy.count)
        if not copy.is_told:
            walk.budget.keep(200)
            walk.only_copies.append((copy, group, walk.place()))


def on_shape(walk: Walk, attributes: Dict[str, str]) -> Closer:
    if attributes.get("alt"):
        walk.context = walk.context.but(alts=[*walk.context.alts[-8:], attributes["alt"]])
    allow_link(walk, attributes.get("href", ""))
    return None


@handles("w:drawing w:pict w:object wp:inline wp:anchor pic:pic m:oMath")
def on_drawing(walk: Walk, attributes: Dict[str, str]) -> Closer:
    walk.add_object()
    walk.context = walk.context.but(alts=list(walk.context.alts) if walk.kind.name == "pic:pic" else [])
    return None


@handles("wp:docPr")
def on_alt_text(walk: Walk, attributes: Dict[str, str]) -> Closer:
    if attributes.get("descr") and (walk.kind.name == "wp:docPr" or walk.parent.name == "pic:nvPicPr"):
        walk.context.alts.append(attributes["descr"])
        del walk.context.alts[:-8]
    return None


@handles("a:blip v:imagedata")
def on_picture(walk: Walk, attributes: Dict[str, str]) -> Closer:
    paragraph, relations = walk.context.paragraph, walk.contents.package.relations(walk.part)
    targets = set()
    for name in ("r:embed", "r:link", "r:id", "r:href", "o:href", "o:relid"):
        relation = relations.get(attributes.get(name, ""))
        if relation:
            targets.add(relation.part or relation.target)
            walk.contents.picture_parts.add(relation.part or relation.target)
    if paragraph and targets:
        walk.budget.keep(900 + sum(4 * len(alt) for alt in walk.context.alts))
        paragraph.pictures.append(Picture(targets, set(walk.context.alts) or {""}, walk.is_live()))
        walk.context.flow.is_full = walk.context.flow.is_full or walk.is_live()
    return None


@handles("v:textpath")
def on_wordart(walk: Walk, attributes: Dict[str, str]) -> Closer:
    text, paragraph = attributes.get("string", ""), walk.context.paragraph
    walk.budget.keep_text(text)
    if text.strip():
        walk.note_copy(text, "text", walk.kind)
        if paragraph and not walk.is_loose():
            paragraph.wordart.append((text, walk.is_live()))
        elif not walk.context.skip and not walk.context.excused:
            walk.lose("v:textpath", len(text))
    return None
