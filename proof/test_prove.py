"""Shows that the proof passes a right output and fails on each kind of mistake. All content is invented."""

import contextlib
import copy
import io
import json
import os
import subprocess
import sys
import tempfile
import unittest
import zipfile
from types import SimpleNamespace
from typing import Any, Callable, Dict, List, Optional, Tuple
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import package  # noqa: E402
import prove  # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
OFFICE = "http://schemas.openxmlformats.org/"
RELATIONS = OFFICE + "officeDocument/2006/relationships"
SPACES = " ".join(f'xmlns:{prefix}="{space}"' for prefix, space in {
    "w": OFFICE + "wordprocessingml/2006/main", "r": RELATIONS, "m": OFFICE + "officeDocument/2006/math", "a": OFFICE + "drawingml/2006/main",
    "wp": OFFICE + "drawingml/2006/wordprocessingDrawing", "pic": OFFICE + "drawingml/2006/picture", "mc": OFFICE + "markup-compatibility/2006",
    "wps": "http://schemas.microsoft.com/office/word/2010/wordprocessingShape", "w14": "http://schemas.microsoft.com/office/word/2010/wordml",
    "w15": "http://schemas.microsoft.com/office/word/2012/wordml", "v": "urn:schemas-microsoft-com:vml", "o": "urn:schemas-microsoft-com:office:office",
    "x": "urn:invented:more",
}.items())

Files = Dict[str, str]
Block = Dict[str, Any]


def t(text: str) -> str:
    return f'<w:t xml:space="preserve">{text}</w:t>'


def r(text: str) -> str:
    return f"<w:r>{t(text)}</w:r>"


def p(content: str = "") -> str:
    return f"<w:p>{content}</w:p>"


def tc(content: str, properties: str = "") -> str:
    return f"<w:tc><w:tcPr>{properties}</w:tcPr>{content}</w:tc>"


def tr(*cells: str) -> str:
    return f"<w:tr>{''.join(cells)}</w:tr>"


def tbl(columns: int, *rows: str) -> str:
    return f"<w:tbl><w:tblGrid>{'<w:gridCol/>' * columns}</w:tblGrid>{''.join(rows)}</w:tbl>"


def mark(kind: str) -> str:
    return f'<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>'


def field(code: str, result: str) -> str:
    return f'{mark("begin")}<w:r><w:instrText xml:space="preserve">{code}</w:instrText></w:r>{mark("separate")}{result}{mark("end")}'


def code(text: str) -> str:
    return f'{mark("begin")}<w:r><w:instrText xml:space="preserve">{text}</w:instrText></w:r>'


def symbol(number: str) -> str:
    return f'<w:r><w:sym w:font="Wingdings" w:char="{number}"/></w:r>'


def picture(name: str, link: str = "") -> str:
    return (
        f'<w:r><w:drawing><wp:inline><wp:docPr id="1" name="n">{link}</wp:docPr><a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="{name}"/></pic:blipFill></pic:pic>'
        "</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"
    )


def box(*paragraphs: str) -> str:
    return f'<w:r><w:pict><v:shape><v:textbox><w:txbxContent>{"".join(paragraphs)}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>'


def second_copy(content: str, read: str = "") -> str:
    return f'<mc:AlternateContent><mc:Choice Requires="wps">{read}</mc:Choice><mc:Fallback>{content}</mc:Fallback></mc:AlternateContent>'


def changed(kind: str, author: str, content: str) -> str:
    return f'<w:{kind} w:id="9" w:author="{author}" w:date="2026-05-02T10:00:00Z">{content}</w:{kind}>'


def root(name: str, content: str) -> str:
    return f"<w:{name} {SPACES}>{content}</w:{name}>"


def relations(*entries: Tuple[str, str, str]) -> str:
    lines = "".join(
        f'<Relationship Id="{name}" Type="{RELATIONS}/{kind}" Target="{target}"{" TargetMode=" + chr(34) + "External" + chr(34) if "://" in target else ""}/>'
        for name, kind, target in entries
    )
    return f'<Relationships xmlns="{OFFICE}package/2006/relationships">{lines}</Relationships>'


def word_file(body: str, links: Tuple[Tuple[str, str, str], ...] = (), more: Optional[Files] = None) -> Files:
    types = f'<Types xmlns="{OFFICE}package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/></Types>'
    return {
        "[Content_Types].xml": types, "_rels/.rels": relations(("rId1", "officeDocument", "word/document.xml")),
        "word/document.xml": root("document", f"<w:body>{body}</w:body>"), "word/_rels/document.xml.rels": relations(*links), **(more or {}),
    }


def output(blocks: List[Block], not_checked: Optional[List[Block]] = None, **report: Any) -> str:
    head = {"schema": 1, "file": "a.docx", "exit": 0, "format": "word", "shown": [], "next": "", "holds": {}, **report}
    tail = {"problems": head.pop("problems", []), "not_checked": not_checked or []}
    lines = "\n" + ",\n".join(json.dumps(block) for block in blocks) + "\n" if blocks else ""
    return f'{json.dumps(head)[:-1]},\n"blocks": [{lines}],\n{json.dumps(tail)[1:]}\n'


def para(at: str, text: str = "", **more: Any) -> Block:
    return {"at": at, "type": "paragraph", **({"text": text} if text else {}), **more}


def inner(at: str, text: str = "") -> Block:
    return {"at": at, "text": text} if text else {"at": at}


def told(on: str, kind: str, author: str, text: str = "", **more: Any) -> Block:
    return {"type": "change", "on": on, "kind": kind, "author": author, "date": "2026-05-02", **({"text": text} if text else {}), **more}


def table(at: str, rows: int, columns: int = 1) -> Block:
    return {"at": at, "type": "table", "rows": rows, "columns": columns}


def named(element: str, count: int, characters: int = 0, part: str = "word/document.xml") -> Block:
    return {"part": part, "element": element, "count": count, **({"characters": characters} if characters else {}), "reason": "Invented."}


PICTURE = """
    <w:r><w:drawing><wp:inline><wp:docPr id="1" name="n" descr="A quay"/><a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="rId3"/></pic:blipFill></pic:pic>
    </a:graphicData></a:graphic></wp:inline></w:drawing></w:r>
"""
BOX = f"""
    <w:r><mc:AlternateContent>
    <mc:Choice Requires="wps"><w:drawing><wp:anchor><wp:positionH><wp:posOffset>1200</wp:posOffset></wp:positionH><wps:wsp><wps:txbx><w:txbxContent>{p(r("Boxed words"))}</w:txbxContent>
    </wps:txbx></wps:wsp></wp:anchor></w:drawing></mc:Choice>
    <mc:Fallback><w:pict><v:shape><v:textbox><w:txbxContent>{p(r("Boxed ") + r("words"))}</w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback>
    </mc:AlternateContent></w:r>
"""

BODY = "".join((
    p('<w:bookmarkStart w:id="5" w:name="Top"/>' + r("Harbour survey")),
    p(
        r("The north ") + changed("del", "Ben", "<w:r><w:delText xml:space=\"preserve\">probably </w:delText></w:r>") + r("wall ") + '<w:commentRangeStart w:id="0"/>' + r("is ")
        + r("unsafe") + '<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>' + r(". See the ") + f'<w:hyperlink r:id="rId1">{r("standard")}</w:hyperlink>'
        + r(".") + '<w:r><w:footnoteReference w:id="2"/></w:r>'
    ),
    p(r("Width ") + "<m:oMath><m:r><m:t>x=2</m:t></m:r></m:oMath>" + changed("ins", "Ana", r(" metres"))),
    p(r("Page ") + field(" PAGE ", r("3")) + '<w:r><w:tab/><w:sym w:font="Wingdings" w:char="F0FC"/></w:r>' + PICTURE),
    p(r("Beside") + BOX),
    tbl(
        3, tr(tc(p(r("Wall")), '<w:gridSpan w:val="2"/>'), tc(p(r("Length")))),
        tr(tc(p(r("North")), '<w:vMerge w:val="restart"/>'), tc(p(r("120"))), tc(tbl(1, tr(tc(p(r("deep"))))) + p())),
        tr(tc(p(), "<w:vMerge/>"), tc(p(r("80"))), tc(p(r("95")))),
    ),
    p(changed("moveFrom", "Ben", r("moved words"))),
    p(changed("moveTo", "Ben", r("moved words"))),
    p("<w:r><w:ruby><w:rubyPr/><w:rt><w:r><w:t>higashi</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>東</w:t></w:r></w:rubyBase></w:ruby></w:r>"),
    p(field(' HYPERLINK "https://example.com/a" \\l "part" ', r("one")) + r(" and ") + f'<w:hyperlink w:anchor="top">{r("up")}</w:hyperlink>'),
    p("<w:r><w:br/><w:noBreakHyphen/><w:softHyphen/></w:r>"),
    '<w:sectPr><w:headerReference w:type="default" r:id="rId4"/></w:sectPr>',
))
SURVEY = word_file(
    BODY,
    (("rId1", "hyperlink", "https://example.com"), ("rId2", "footnotes", "footnotes.xml"), ("rId3", "image", "media/image1.png"), ("rId4", "header", "header1.xml"),
     ("rId5", "comments", "comments.xml"), ("rId6", "commentsExtended", "commentsExtended.xml")),
    {
        "word/media/image1.png": "not really a picture",
        "word/header1.xml": root("hdr", p(r("Harbour"))),
        "word/footnotes.xml": root("footnotes", f'<w:footnote w:type="separator" w:id="-1">{p("<w:r><w:separator/></w:r>")}</w:footnote><w:footnote w:id="2">{p(r("Low tide."))}</w:footnote>'),
        "word/comments.xml": root("comments", "".join(
            f'<w:comment w:id="{number}" w:author="{author}" w:date="2026-05-02T10:00:00Z"><w:p w14:paraId="{number}A">{r(text)}</w:p></w:comment>'
            for number, author, text in ((0, "Ana", "Who says so?"), (1, "Ben", "I do."))
        )),
        "word/commentsExtended.xml": f'<w15:commentsEx {SPACES}><w15:commentEx w15:paraId="0a"/><w15:commentEx w15:paraId="1A" w15:paraIdParent="0a"/></w15:commentsEx>',
    },
)
BLOCKS: List[Block] = [
    {"at": "p1", "type": "heading", "level": 1, "text": "Harbour survey"},
    para("p2", "The north wall is unsafe. See the standard.", links=[{"text": "standard", "to": "https://example.com"}], notes=["footnotes.p2"]),
    {"at": "footnotes.p2", "type": "footnote", "on": "p2", "mark": "1", "text": "Low tide."},
    {"type": "comment", "on": "p2", "author": "Ana", "date": "2026-05-02", "about": "is unsafe", "text": "Who says so?", "replies": [{"author": "Ben", "date": "2026-05-02", "text": "I do."}], "edit": False},
    {"type": "change", "on": "p2", "kind": "deletion", "author": "Ben", "date": "2026-05-02", "text": "probably ", "before": "wall", "edit": False},
    para("p3", "Width x=2 metres"),
    {"type": "change", "on": "p3", "kind": "insertion", "author": "Ana", "date": "2026-05-02", "text": " metres"},
    para("p4", "Page 3\t\ufffd", fields=[{"code": "PAGE", "text": "3"}], looks=[{"kind": "symbol", "with": "Wingdings F0FC"}], pictures=[{"alt": "A quay", "part": "word/media/image1.png"}]),
    para("p5", "Beside"),
    {"type": "text_box", "on": "p5"},
    para("p6", "Boxed words"),
    {"at": "t1", "type": "table", "rows": 3, "columns": 3, "merged": ["A1:B1", "A2:A3"]},
    {"at": "t1!1", "cells": {"A": [inner("p8", "Wall")], "C": [inner("p9", "Length")]}},
    {"at": "t1!2", "cells": {
        "A": [inner("p10", "North")], "B": [inner("p11", "120")],
        "C": [{"at": "t2", "type": "table", "rows": 1, "columns": 1}, {"at": "t2!1", "cells": {"A": [inner("p12", "deep")]}}, inner("p13")],
    }},
    {"at": "t1!3", "cells": {"B": [inner("p15", "80")], "C": [inner("p16", "95")]}},
    {"type": "change", "on": "p17", "kind": "move", "author": "Ben", "date": "2026-05-02", "text": "moved words"},
    para("p18", "moved words"),
    para("p19", "東", looks=[{"kind": "reading", "text": "東", "with": "higashi"}]),
    para("p20", "one and up", links=[{"text": "one", "to": "https://example.com/a"}, {"text": "up", "to": "#p1"}]),
    para("p21", "\n\u2011\u00ad"),
    {"type": "header", "pages": "all pages"},
    para("header1.p1", "Harbour"),
]
NAMED = [named("m:oMath", 1, 3)]


def at(blocks: List[Block], place: str) -> Block:
    return next(block for block in blocks if block.get("at") == place)


def of(blocks: List[Block], kind: str, on: str = "") -> Block:
    return next(block for block in blocks if block.get("type") == kind and (not on or block.get("on") == on))


def setting(place: str, **values: Any) -> Callable[[List[Block]], None]:
    return lambda blocks: at(blocks, place).update(values)


def without(place: str, *names: str) -> Callable[[List[Block]], None]:
    """Takes a block away, or some of its fields."""
    def change(blocks: List[Block]) -> None:
        block = at(blocks, place)
        if not names:
            blocks.remove(block)
        for name in names:
            del block[name]
    return change


def swap_cells(blocks: List[Block]) -> None:
    cells = at(blocks, "t1!3")["cells"]
    cells["B"], cells["C"] = cells["C"], cells["B"]


# The mistake, how to plant it, and what the proof has to say.
MISTAKES: List[Tuple[str, Callable[[List[Block]], Any], str]] = [
    ("word missing", setting("p1", text="Harbour"), 'p1: the text is different: the file has "Harbour survey"'),
    ("word twice", setting("p1", text="Harbour survey survey"), "p1: the text is different"),
    ("words in the wrong order", setting("p1", text="survey Harbour"), "p1: the text is different"),
    ("space missing", setting("p2", text="The northwall is unsafe. See the standard."), "p2: the text is different"),
    ("tab as a space", setting("p4", text="Page 3 \ufffd"), "p4: the text is different"),
    ("plain hyphen", setting("p21", text="\n-\u00ad"), "p21: the text is different"),
    ("paragraph missing", without("p1"), 'p1: the paragraph is missing: "Harbour survey"'),
    ("paragraph twice", lambda blocks: blocks.insert(1, blocks[0]), "p1: the paragraph is printed twice"),
    ("invented paragraph", lambda blocks: blocks.append(para("p99", "Nothing")), "p99: the file has no such paragraph"),
    ("texts of two paragraphs swapped", lambda blocks: (setting("p1", text="Beside")(blocks), setting("p5", text="Harbour survey")(blocks)), "p5: the text is different"),
    ("wrong order", lambda blocks: blocks.insert(0, blocks.pop(7)), "out of order"),
    ("table missing", lambda blocks: [blocks.remove(at(blocks, place)) for place in ("t1", "t1!1", "t1!2", "t1!3")], "t1: the table with 3 rows is missing"),
    ("table twice", lambda blocks: blocks.insert(12, at(blocks, "t1")), "t1: the table is printed twice"),
    ("table line missing", without("t1"), "t1!1: the row comes before the line of its table"),
    ("row missing", without("t1!3"), "t1!3: the row is missing"),
    ("row twice", lambda blocks: blocks.insert(14, at(blocks, "t1!3")), "t1!3: the row is printed twice"),
    ("rows in the wrong order", lambda blocks: blocks.insert(12, blocks.pop(14)), "t1!1: the row is out of order"),
    ("cell missing", lambda blocks: at(blocks, "t1!3")["cells"].pop("C"), "p16: the paragraph in t1!C3 is missing"),
    ("words of a cell missing", lambda blocks: at(blocks, "t1!3")["cells"].update(C=[]), "p16: the paragraph in t1!C3 is missing"),
    ("two cells swapped", swap_cells, "p16: it is printed in t1!B3, the file has it in t1!C3"),
    ("invented cell", lambda blocks: at(blocks, "t1!3")["cells"].update(D=[]), "t1!3: the file has no cell that starts in column D"),
    ("wrong merged cells", setting("t1", merged=["A1:B1", "B2:B3"]), "t1: wrong merged cells: the output has B2:B3"),
    ("merged cells missing", setting("t1", merged=["A1:B1"]), "t1: wrong merged cells: the output does not have A2:A3"),
    ("wrong number of rows", setting("t1", rows=4), "t1: the output says 4 rows, the file has 3"),
    ("wrong number of columns", setting("t1", columns=2), "t1: the output says 2 columns, the file has 3"),
    ("inner table lost", lambda blocks: at(blocks, "t1!2")["cells"].update(C=[inner("p12", "deep"), inner("p13")]), "t2: the table with 1 rows is missing"),
    ("inner table outside", lambda blocks: blocks.extend(at(blocks, "t1!2")["cells"].update(C=[inner("p13")]) or [
        {"at": "t2", "type": "table", "rows": 1, "columns": 1}, {"at": "t2!1", "cells": {"A": [inner("p12", "deep")]}}]), "t2: it is printed outside its table, the file has it in t1!C2"),
    ("deleted words lost", lambda blocks: blocks.remove(of(blocks, "change", "p2")), 'p2: the deletion by Ben of "probably " is lost'),
    ("deleted words wrong", lambda blocks: of(blocks, "change", "p2").update(text="surely "), "p2: the deletion by Ben is different"),
    ("deletion by somebody else", lambda blocks: of(blocks, "change", "p2").update(author="Eve"), "p2: the file has no deletion by Eve here"),
    ("wrong date of a change", lambda blocks: of(blocks, "change", "p2").update(date="2026-05-03"), 'p2: a change has the date "2026-05-03"'),
    ("insertion lost", lambda blocks: blocks.remove(of(blocks, "change", "p3")), "p3: the insertion by Ana"),
    ("move lost", lambda blocks: blocks.remove(of(blocks, "change", "p17")), 'p17: the move of "moved words" is lost'),
    ("invented change", lambda blocks: blocks.append({"type": "change", "on": "p1", "kind": "deletion", "text": "old"}), "p1: the file has no deletion by nobody here"),
    ("comment lost", lambda blocks: blocks.remove(of(blocks, "comment")), 'p2: the comment "Who says so?" by Ana is lost'),
    ("reply lost", lambda blocks: of(blocks, "comment").pop("replies"), 'the comment "I do." by Ben is lost'),
    ("comment twice", lambda blocks: blocks.append(of(blocks, "comment")), "p2: the comment \"Who says so?\" by Ana is not in the file, or it is printed twice"),
    ("comment on another paragraph", lambda blocks: of(blocks, "comment").update(on="p3"), "p3: the comment \"Who says so?\": the output has it on p3, the file on p2"),
    ("comment about other words", lambda blocks: of(blocks, "comment").update(about="north"), 'the output says it is about "north", the file has "isunsafe"'),
    ("comment about nothing", lambda blocks: of(blocks, "comment").pop("about"), 'the output says it is about ""'),
    ("comment by somebody else", lambda blocks: of(blocks, "comment").update(author="Eve"), 'the output has the author "Eve", the file has "Ana"'),
    ("footnote lost", without("footnotes.p2"), "footnotes.p2: the paragraph is missing"),
    ("footnote on another paragraph", setting("footnotes.p2", on="p3"), "footnotes.p2: the footnote is on p3, the file has it on p2"),
    ("note mark lost", without("p2", "notes"), "p2: it does not list the footnote footnotes.p2"),
    ("header lost", without("header1.p1"), 'header1.p1: the paragraph is missing: "Harbour"'),
    ("header as a footer", lambda blocks: of(blocks, "header").update(type="footer"), "header1.p1: it is in a page header, but no `header` block says so"),
    ("text box twice", lambda blocks: blocks.insert(11, para("p7", "Boxed words")), "p7: it is a second copy"),
    ("text box lost", lambda blocks: (blocks.remove(at(blocks, "p6")), blocks.remove(of(blocks, "text_box"))), "p6: the paragraph is missing"),
    ("text box on another paragraph", lambda blocks: of(blocks, "text_box").update(on="p4"), "p6: it is in a text box on p5"),
    ("wrong address", setting("p2", links=[{"text": "standard", "to": "https://example.org"}]), 'p2: the link "standard" goes to "https://example.org"'),
    ("longer address", setting("p2", links=[{"text": "standard", "to": "https://example.com/x"}]), 'p2: the link "standard" goes to "https://example.com/x"'),
    ("link lost", without("p2", "links"), 'p2: the link "standard" to "https://example.com" is lost'),
    ("link of a field to the wrong place", setting("p20", links=[{"text": "one", "to": "https://example.com/a"}, {"text": "up", "to": "#p2"}]), 'p20: the link "up" goes to "#p2"'),
    ("addresses swapped", setting("p20", links=[{"text": "one", "to": "#p1"}, {"text": "up", "to": "https://example.com/a"}]), 'p20: the link "one" goes to "#p1"'),
    ("invented link", setting("p1", links=[{"text": "Harbour", "to": "https://example.com"}]), 'p1: the file has no link "Harbour"'),
    ("picture lost", without("p4", "pictures"), 'p4: the picture "word/media/image1.png" is lost'),
    ("wrong alt text", setting("p4", pictures=[{"alt": "A boat", "part": "word/media/image1.png"}]), 'p4: the picture word/media/image1.png has the alt text "A boat"'),
    ("symbol lost", without("p4", "looks"), 'p4: the symbol "wingdings f0fc" is lost'),
    ("wrong symbol", setting("p4", looks=[{"kind": "symbol", "with": "Wingdings F0FD"}]), 'p4: the file has no symbol "wingdings f0fd"'),
    ("equation text lost", setting("p3", text="Width  metres"), "p3: the text of an equation is lost"),
    ("reading lost", without("p19", "looks"), 'p19: the reading "higashi" is lost'),
    ("reading twice", lambda blocks: at(blocks, "p19")["looks"].append(at(blocks, "p19")["looks"][0]), 'p19: a look has the with "higashi"'),
    ("row away from its table", lambda blocks: blocks.insert(17, blocks.pop(14)), "t1!3: the row is in another place than its table"),
    ("invented look", setting("p1", looks=[{"kind": "struck", "text": "old"}]), 'p1: a look has the text "old", which is not in the paragraph'),
    ("field code lost", without("p4", "fields"), 'p4: the field code "PAGE" is neither printed nor named'),
    ("invented field code", setting("p1", fields=[{"code": "DATE"}]), 'p1: the file has no field "DATE"'),
    ("invented field", setting("p1", colour="red"), "p1: a heading block has the field `colour`"),
    ("invented type", lambda blocks: blocks.append({"at": "p1", "type": "poem"}), "p1: the block type 'poem' is not in the design"),
    ("invented table", lambda blocks: blocks.append(table("t9", 1)), "t9: the file has no such table"),
    ("invented row", lambda blocks: blocks.insert(15, {"at": "t1!9", "cells": {}}), "t1!9: the file has no such row"),
    ("invented picture", setting("p1", pictures=[{"part": "word/media/image1.png"}]), 'p1: the file has no picture "word/media/image1.png" here'),
    ("picture block on no paragraph", lambda blocks: blocks.append({"type": "picture", "on": "p99", "part": "word/media/image1.png"}), "p99: a picture is on a paragraph that the file does not have"),
    ("wrong date of a comment", lambda blocks: of(blocks, "comment").update(date="2026-05-03"), 'the output has the date "2026-05-03"'),
    ("wrong text of a comment", lambda blocks: of(blocks, "comment").update(text="Who says that?"), 'the comment "Who says that?" by Ana is not in the file'),
    ("reply as a comment of its own", lambda blocks: blocks.append({"type": "comment", "on": "p2", **of(blocks, "comment").pop("replies")[0]}), 'the comment "I do.": it is a reply'),
    ("table with a text", setting("t1", text="old"), 't1: the table block has the text "old"'),
    ("change at no place", lambda blocks: of(blocks, "change", "p2").update(at="p99"), "p99: the file has no such place"),
    ("change before other words", lambda blocks: of(blocks, "change", "p2").update(before="quay"), 'p2: a change is before "quay", which is not in the paragraph'),
    ("equation on no paragraph", lambda blocks: blocks.append({"type": "equation", "on": "p99", "text": "x=2"}), "p99: an equation is on a paragraph that the file does not have"),
    ("text box on no paragraph", lambda blocks: blocks.append({"type": "text_box", "on": "p99"}), "p99: a text box is on a paragraph that the file does not have"),
    ("invented kind of change", lambda blocks: of(blocks, "change", "p2").update(kind="edit"), 'the kind of change "edit" is not in the design'),
    ("invented end of a paragraph", lambda blocks: of(blocks, "change", "p2").update(paragraph_end=True), "p2: the output has a deletion of the paragraph mark, the file has none"),
    ("moved words wrong", lambda blocks: of(blocks, "change", "p17").update(text="other words"), "p17: the move"),
    ("wrong text of a field", setting("p4", fields=[{"code": "PAGE", "text": "4"}]), 'p4: the field "PAGE" has the text "4", which is not in the paragraph'),
    ("footnote as an endnote", setting("footnotes.p2", type="endnote"), "footnotes.p2: a paragraph of word/footnotes.xml is printed as"),
    ("footnote on nothing", without("footnotes.p2", "on"), "footnotes.p2: the footnote does not say that it is on p2"),
    ("links are a text", setting("p1", links="none"), "`links` is not a list"),
    ("level is a text", setting("p1", level="1"), "p1: `level` is not of the right type"),
]


class Case(unittest.TestCase):
    def setUp(self) -> None:
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.folder = folder.name

    def path(self, name: str, content: Optional[str] = None) -> str:
        path = os.path.join(self.folder, name)
        if content is not None:
            with open(path, "w", encoding="utf-8") as stream:
                stream.write(content)
        return path

    def zip(self, files: Files, name: str = "a.docx") -> str:
        path = self.path(name)
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
            for part, content in files.items():
                archive.writestr(part, content)
        return path

    def run_proof(self, *arguments: str, unread: str = "") -> Tuple[int, str]:
        said = io.StringIO()
        with contextlib.redirect_stdout(said), contextlib.redirect_stderr(said):
            try:
                status = prove.main(["--not-read-yet", self.path("list.txt", unread), *arguments])
            except SystemExit as stop:
                status = int(stop.code or 0)
        return status, said.getvalue()

    def compare(self, files: Files, text: str, unread: str = "") -> Tuple[int, str]:
        return self.run_proof("--json", self.path("a.json", text), self.zip(files), unread=unread)

    def assert_same(self, files: Files, text: str, unread: str = "") -> None:
        status, said = self.compare(files, text, unread)
        self.assertIn("1 same, 0 different, 0 not compared, 0 refused by both", said)
        self.assertEqual(status, 0, said)

    def assert_different(self, files: Files, text: str, want: str, unread: str = "") -> None:
        status, said = self.compare(files, text, unread)
        self.assertIn(want, said)
        self.assertIn("0 same, 1 different, 0 not compared", said)
        self.assertEqual(status, 1)

    def assert_not_compared(self, files: Files, text: str, want: str) -> None:
        status, said = self.compare(files, text)
        self.assertIn(want, said)
        self.assertIn("0 same, 0 different, 1 not compared", said)
        self.assertEqual(status, 1)


class Mistakes(Case):
    def test_right_output_is_the_same(self) -> None:
        self.assert_same(SURVEY, output(BLOCKS, NAMED, holds={"tables": 2, "footnotes": 1, "comments": 1, "replies": 1}))
        for holds, want in (({"comments": 2}, "counts 2 comments, the file has 1"), ({"replies": 2}, "counts 2 replies, the file has 1")):
            self.assert_different(SURVEY, output(BLOCKS, NAMED, holds=holds), want)

    def test_each_mistake_is_found(self) -> None:
        for name, plant, want in MISTAKES:
            with self.subTest(name):
                blocks = copy.deepcopy(BLOCKS)
                plant(blocks)
                self.assert_different(SURVEY, output(blocks, NAMED), want)

    def test_not_checked_and_holds(self) -> None:
        cases = [
            ("wrong count", [named("m:oMath", 2, 3)], "names 2 m:oMath with 3 characters, the file has 1 with 3"),
            ("wrong characters", [named("m:oMath", 1, 4)], "names 1 m:oMath with 4 characters, the file has 1 with 3"),
            ("entry missing", [], "p3: m:oMath (1 times, 0 characters) is neither printed nor named"),
            ("entry twice", NAMED * 2, "not_checked: word/document.xml m:oMath is there twice"),
            ("invented element", [*NAMED, named("w:altChunk", 1)], "names 1 w:altChunk with 0 characters, the file has none"),
            ("invented part", [*NAMED, {"part": "word/more.xml", "reason": "R"}], "the file has no part word/more.xml"),
            ("kind that is not permitted", [*NAMED, named("w:tbl", 1, 26)], "A line `w:tbl #<issue>` in not_read_yet.txt would permit it"),
            ("part that is not permitted", [*NAMED, {"part": "word/header1.xml", "reason": "R"}], "A line `part:header #<issue>`"),
            ("invented field", [{**NAMED[0], "colour": "red"}], "`not_checked` has a field `colour`"),
        ]
        for name, entries, want in cases:
            with self.subTest(name):
                self.assert_different(SURVEY, output(BLOCKS, entries), want)
        self.assert_different(SURVEY, output(BLOCKS, NAMED, holds={"tables": 3}), "holds: the output counts 3 tables, the file has 2")


class Words(Case):
    """Smaller files, each for one rule."""

    def test_equation_in_a_block_or_only_named(self) -> None:
        files = word_file(p(r("Width ") + "<m:oMath><m:r><m:t>x=2</m:t></m:r></m:oMath>"))
        block = {"type": "equation", "on": "p1", "text": "x=2", "edit": False}
        self.assert_same(files, output([para("p1", "Width "), block], NAMED))
        self.assert_different(files, output([para("p1", "Width "), {**block, "text": "x=3"}], NAMED), "p1: the text of an equation is lost")
        self.assert_different(files, output([para("p1", "Width x=2"), block], NAMED), 'p1: the file has no equation "x=2" here, or it is printed twice')
        self.assert_same(files, output([para("p1", "Width ")], NAMED), "equation-text #56")

    def test_spaces_that_word_trims(self) -> None:
        files = word_file(p("<w:r><w:t> a\nb </w:t></w:r>"))
        for text in (" a\nb ", "a b", "a\nb"):
            self.assert_same(files, output([para("p1", text)]))
        self.assert_different(files, output([para("p1", "ab")]), "p1: the text is different")
        self.assert_same(word_file('<w:p xml:space="preserve"><w:r><w:t> a</w:t></w:r></w:p>'), output([para("p1", " a")]))
        self.assert_different(word_file('<w:p xml:space="preserve"><w:r><w:t> a</w:t></w:r></w:p>'), output([para("p1", "a")]), "p1: the text is different")

    def test_named_code_excuses_only_itself(self) -> None:
        def simple(content: str) -> Files:
            return word_file(p(f'<w:fldSimple w:instr="PAGE">{r("1")}{content}</w:fldSimple>'))
        page = named("w:fldSimple", 1, 4)
        self.assert_different(simple("<w:r><x:thing>odd</x:thing></w:r>"), output([para("p1", "1")], [page]), "p1: x:thing")
        self.assert_same(simple("<w:r><x:thing>odd</x:thing></w:r>"), output([para("p1", "1")], [page, named("x:thing", 1, 3)]))
        self.assert_different(simple("<w:r><w:drawing><a:t>odd</a:t></w:drawing></w:r>"), output([para("p1", "1")], [page]), "p1: a:t (1 times, 3 characters)")
        self.assert_different(simple("<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>"), output([para("p1", "1x")], [page]), "p1: m:oMath")
        inner_code = simple(code("QUOTE a") + mark("separate") + r("a") + mark("end"))
        self.assert_different(inner_code, output([para("p1", "1a")], [page]), 'p1: the field code "QUOTE a" is neither printed nor named')
        self.assert_same(inner_code, output([para("p1", "1a")], [page, named("w:instrText", 1, 7)]))
        self.assert_different(simple('<w:fldSimple w:instr="QUOTE a"/>'), output([para("p1", "1")], [page]), "names 1 w:fldSimple with 4 characters")

    def test_named_copy_does_not_excuse_what_is_read(self) -> None:
        files = word_file(p(f'<w:r>{second_copy("<w:t>old</w:t>", "<x:thing/>")}</w:r>'))
        self.assert_different(files, output([para("p1")], [named("mc:AlternateContent", 1, 3)]), "p1: x:thing")

    def test_text_is_named_for_one_reason_only(self) -> None:
        files = word_file(p(code("IF 1") + r("odd") + mark("separate") + mark("end") + f'<w:r>{second_copy(box(p(r("Only here")))[5:-6])}</w:r>'))
        codes, all_of_it = named("w:instrText", 1, 4), named("w:t", 2, 12)
        self.assert_same(files, output([para("p1")], [codes, all_of_it]))
        self.assert_same(files, output([para("p1", "odd")], [codes, named("w:t", 1, 9)]))
        self.assert_same(files, output([para("p1")], [codes, named("w:t", 1, 3), named("mc:Fallback", 1, 9)]))
        self.assert_different(files, output([para("p1")], [codes, named("w:t", 1, 3)]), "p2: text that only the copy for older programs has")
        self.assert_different(files, output([para("p1")], [codes, named("w:t", 1, 9)]), "p1: the text is different")

    def test_code_that_only_the_second_copy_has(self) -> None:
        files = word_file(p(r("a") + second_copy(code("QUOTE a") + mark("end"))))
        self.assert_different(files, output([para("p1", "a")]), "p1: mc:Fallback (1 times, 7 characters)")
        self.assert_same(files, output([para("p1", "a")], [named("w:instrText", 1, 7)]))

    def test_part_that_nothing_knows(self) -> None:
        for name, content in (("odd.xml", "<x:odd xmlns:x='urn:x'>lost?</x:odd>"), ("odd.bin", "lost?")):
            files = word_file(p(r("a")), (("rId1", "odd", name),), {f"word/{name}": content})
            self.assert_different(files, output([para("p1", "a")]), f"word/{name}: the part is neither read nor named")
            self.assert_same(files, output([para("p1", "a")], [{"part": f"word/{name}", "characters": 5 if name == "odd.xml" else 0, "reason": "R"}]))

    def test_layout_numbers_in_the_second_copy(self) -> None:
        position = "<w:drawing><wp:anchor><wp:positionH>{}</wp:positionH></wp:anchor></w:drawing>"
        files = word_file(p(r("a") + second_copy(f"<w:r>{position.format('<wp:posOffset>914400</wp:posOffset>')}</w:r>", f"<w:r>{position.format('<wp:align>left</wp:align>')}</w:r>")))
        self.assert_same(files, output([para("p1", "a")]))

    def test_loose_text_in_an_element_that_holds_none(self) -> None:
        files = word_file(p(f"<w:r>loose{t('a')}</w:r>") + p(r("b")))
        blocks = [para("p1", "a"), para("p2", "b")]
        self.assert_different(files, output(blocks), "p1: w:r (1 times, 5 characters) is neither printed nor named")
        self.assert_same(files, output(blocks, [named("w:r", 1, 5)]))
        self.assert_different(files, output(blocks, [named("w:r", 2, 7)]), "names w:r, which `read` must read")

    def test_names_of_the_standard(self) -> None:
        for name in "hidden dirty label title fHdr framesetSplitbar numStyleLink startOverride saveInvalidXml uiCompat97To2003".split():
            self.assert_same(word_file(p(r("a") + f"<w:r><w:{name}/></w:r>")), output([para("p1", "a")]))
        for name in ("numPicBulletId", "saveIfXMLInvalid"):
            self.assert_different(word_file(p(r("a") + f"<w:r><w:{name}/></w:r>")), output([para("p1", "a")]), f"w:{name} (1 times")

    def test_simple_field(self) -> None:
        files = word_file(p(f'<w:fldSimple w:instr=" AUTHOR ">{r("Ana")}</w:fldSimple>'))
        self.assert_same(files, output([para("p1", "Ana", fields=[{"code": "AUTHOR", "text": "Ana"}])]))
        self.assert_same(files, output([para("p1", "Ana")], [named("w:fldSimple", 1, 8)]))
        self.assert_different(files, output([para("p1")], [named("w:fldSimple", 1, 8)]), "p1: the text is different")
        self.assert_different(files, output([], [named("w:fldSimple", 1, 8)]), 'p1: the paragraph is missing: "Ana"')
        self.assert_different(files, output([para("p1", "Ana")], [named("w:fldSimple", 1, 3)]), "names 1 w:fldSimple with 3 characters")

    def test_named_code_does_not_excuse_a_lost_link(self) -> None:
        code = ' HYPERLINK "https://example.com/a" '
        files = word_file(p(field(code, r("one"))))
        codes = named("w:instrText", 1, len(code))
        self.assert_same(files, output([para("p1", "one", links=[{"text": "one", "to": "https://example.com/a"}])], [codes]))
        self.assert_different(files, output([para("p1", "one")], [codes]), 'p1: the link "one" to "https://example.com/a" is lost')

    def test_fields_told_by_their_name(self) -> None:
        for instruction, name in (("PAGE", "PAGE"), ("page \\* MERGEFORMAT", "PAGE"), ('DATE \\@ "d MMMM yyyy" \\h', "DATE"), ('TOC \\o "1-3" \\h \\z', "TOC")):
            files = word_file(p(field(instruction, r("1"))))
            self.assert_same(files, output([para("p1", "1", fields=[{"code": name, "text": "1"}])]))
        for instruction in ("MACROBUTTON Run Click here", "REF _Ref1 \\h", "PAGE \\h hidden", "=1+2"):
            files = word_file(p(field(instruction, r("1"))))
            name = "=" if instruction[0] == "=" else instruction.split()[0]
            by_name = para("p1", "1", fields=[{"code": name, "text": "1"}])
            self.assert_different(files, output([by_name]), "is neither printed nor named")
            self.assert_same(files, output([by_name], [named("w:instrText", 1, len(instruction))]))
            self.assert_same(files, output([para("p1", "1", fields=[{"code": instruction, "text": "1"}])]))

    def test_codes_without_the_links_or_without_all_that_is_told(self) -> None:
        files = word_file(p(field("PAGE", r("3")) + field("QUOTE a", r("a")) + field('HYPERLINK "https://example.com"', r("b"))))
        block = para("p1", "3ab", fields=[{"code": "PAGE"}], links=[{"text": "b", "to": "https://example.com"}])
        for count, characters in ((1, 7), (2, 11), (3, 42)):
            self.assert_same(files, output([block], [named("w:instrText", count, characters)]))

    def test_link_over_several_paragraphs(self) -> None:
        instruction = 'HYPERLINK "https://example.com/a"'
        files = word_file(p(code(instruction) + mark("separate") + r("one")) + p(r("two")) + p(r("three") + mark("end")))
        blocks = [para("p1", "one"), para("p2", "two"), para("p3", "three")]
        self.assert_different(files, output([{**blocks[0], "fields": [{"code": "HYPERLINK"}]}, *blocks[1:]]), "is neither printed nor named")
        self.assert_same(files, output(blocks, [named("w:instrText", 1, len(instruction))]))
        for number, text in enumerate(("one", "two", "three")):
            linked = copy.deepcopy(blocks)
            linked[number]["links"] = [{"text": text, "to": "https://example.com/a"}]
            self.assert_same(files, output(linked))
            linked[number]["links"][0]["to"] = "https://example.org"
            self.assert_different(files, output(linked), 'goes to "https://example.org"')

    def test_link_without_text(self) -> None:
        instruction = "HYPERLINK https://example.com"
        files = word_file(p(r("a") + '<w:hyperlink r:id="rId1"/>' + field(instruction, "")), (("rId1", "hyperlink", "https://example.com"),))
        self.assert_same(files, output([para("p1", "a")], [named("w:instrText", 1, len(instruction))]))
        self.assert_different(files, output([para("p1", "a")]), "is neither printed nor named")

    def test_links_that_are_not_checked_may_be_there(self) -> None:
        files = word_file(
            p(picture("rId3", '<a:hlinkClick r:id="rId1"/>') + f'<w:hyperlink r:id="rId1" w:docLocation="Part2">{r("a")}</w:hyperlink>'),
            (("rId1", "hyperlink", "https://example.com"), ("rId3", "image", "media/image1.png")), {"word/media/image1.png": "x"},
        )
        shown, link = [{"part": "word/media/image1.png"}], {"text": "a", "to": "https://example.com"}
        self.assert_same(files, output([para("p1", "a", pictures=shown, links=[link])]))
        self.assert_same(files, output([para("p1", "a", pictures=shown, links=[{"to": "https://example.com"}, {**link, "to": "https://example.com#Part2"}])]))
        self.assert_different(files, output([para("p1", "a", pictures=shown, links=[{"text": "a", "to": "https://example.org"}])]), 'goes to "https://example.org"')

    def test_order_in_a_paragraph(self) -> None:
        def looks(kind: str, *pairs: Tuple[str, str]) -> List[Block]:
            return [{"kind": kind, **({"text": text} if text else {}), "with": other} for text, other in pairs]
        ruby = "<w:r><w:ruby><w:rt>{}</w:rt><w:rubyBase>{}</w:rubyBase></w:ruby></w:r>"
        links = (("rId1", "hyperlink", "https://example.com/1"), ("rId2", "hyperlink", "https://example.com/2"), ("rId3", "image", "media/1.png"), ("rId4", "image", "media/2.png"))
        media = {"word/media/1.png": "x", "word/media/2.png": "y"}
        here = [{"text": "here", "to": f"https://example.com/{number}"} for number in (1, 2)]
        cases: List[Tuple[str, str, str, List[Block], str]] = [
            (symbol("F0FE") + symbol("F0A8"), "\ufffd\ufffd", "looks", looks("symbol", ("", "Wingdings F0FE"), ("", "Wingdings F0A8")), "the symbols are in another order"),
            ("".join(f'<w:hyperlink r:id="rId{number}">{r("here")}</w:hyperlink>' for number in (1, 2)), "herehere", "links", here, "the file has them the other way round"),
            (picture("rId3") + picture("rId4"), "", "pictures", [{"part": f"word/media/{number}.png"} for number in (1, 2)], "the pictures are in another order"),
            (ruby.format(r("one"), r("A")) + ruby.format(r("two"), r("B")), "AB", "looks", looks("reading", ("A", "one"), ("B", "two")), "the readings are in another order"),
        ]
        for content, text, name, items, want in cases:
            files = word_file(p(content), links, media)
            self.assert_same(files, output([para("p1", text, **{name: items})]))
            self.assert_different(files, output([para("p1", text, **{name: items[::-1]})]), want)
        wrong = looks("reading", ("B", "one"), ("A", "two"))
        self.assert_different(files, output([para("p1", "AB", looks=wrong)]), 'the reading "one" is over other words')
        blocks = [{"type": "picture", "on": "p1", **item} for item in cases[2][3]]
        files = word_file(p(cases[2][0]), links, media)
        self.assert_same(files, output([para("p1"), *blocks]))
        self.assert_different(files, output([para("p1"), *blocks[::-1]]), "the pictures are in another order")

    def test_deleted_symbol_before_the_same_one(self) -> None:
        files = word_file(p(changed("del", "Ben", symbol("F0FC")) + symbol("F0A8") + symbol("F0FC")))
        looks = [{"kind": "symbol", "with": f"Wingdings {number}"} for number in ("F0A8", "F0FC")]
        self.assert_same(files, output([para("p1", "\ufffd\ufffd", looks=looks), told("p1", "deletion", "Ben", "\ufffd")]))
        self.assert_different(files, output([para("p1", "\ufffd\ufffd", looks=looks[::-1]), told("p1", "deletion", "Ben", "\ufffd")]), "the symbols are in another order")

    def test_equation_in_a_comment(self) -> None:
        math = "<m:oMath><m:r><m:t>x=2</m:t></m:r></m:oMath>"
        comments = {"word/comments.xml": root("comments", f'<w:comment w:id="0" w:author="Ana">{p(r("See ") + math)}</w:comment>')}
        files = word_file(p(r("a") + '<w:r><w:commentReference w:id="0"/></w:r>'), (("rId1", "comments", "comments.xml"),), comments)
        entry, comment = named("m:oMath", 1, 3, "word/comments.xml"), {"type": "comment", "on": "p1", "author": "Ana", "text": "See "}
        self.assert_same(files, output([para("p1", "a"), {**comment, "text": "See x=2"}], [entry]))
        self.assert_different(files, output([para("p1", "a"), comment], [entry]), 'the comment "See ": the text is different')
        self.assert_same(files, output([para("p1", "a"), comment], [entry]), "equation-text #56")

    def test_text_boxes_of_one_paragraph(self) -> None:
        files = word_file(p(r("a") + box(p(r("one")), p(r("two"))) + box(p(r("three"))) + box(p())))
        start = {"type": "text_box", "on": "p1"}
        one, two, three = para("p2", "one"), para("p3", "two"), para("p4", "three")
        self.assert_same(files, output([para("p1", "a"), start, one, two, start, three]))
        self.assert_same(files, output([para("p1", "a"), start, one, two, start, three, start]))
        self.assert_different(files, output([para("p1", "a"), start, one, two, three]), "p1: the output has 1 text boxes here, the file has 2 with text")
        self.assert_different(files, output([para("p1", "a"), *[start] * 4, one, two, three]), "p1: the output has 4 text boxes here, the file has 3")
        self.assert_different(files, output([para("p1", "a"), start, two, one, start, three]), "p2: it is out of order")

    def test_note_and_comment_inside_a_text_box(self) -> None:
        more = {"word/footnotes.xml": root("footnotes", f'<w:footnote w:id="1">{p(r("note"))}</w:footnote>')}
        files = word_file(p(r("a") + box(p(r("b") + '<w:r><w:footnoteReference w:id="1"/></w:r>'), p(r("c")))), (("rId1", "footnotes", "footnotes.xml"),), more)
        note = {"at": "footnotes.p1", "type": "footnote", "on": "p2", "text": "note"}
        self.assert_same(files, output([para("p1", "a"), {"type": "text_box", "on": "p1"}, para("p2", "b", notes=["footnotes.p1"]), note, para("p3", "c")]))

    def test_order_of_notes(self) -> None:
        def refer(number: int) -> str:
            return f'<w:r><w:footnoteReference w:id="{number}"/></w:r>'
        notes = f'<w:footnote w:id="1">{p(r("one"))}</w:footnote><w:footnote w:id="2">{p(r("two"))}{p(r("more"))}</w:footnote>'
        files = word_file(p(r("a") + refer(2)) + p(r("b") + refer(1)), (("rId1", "footnotes", "footnotes.xml"),), {"word/footnotes.xml": root("footnotes", notes)})
        first, second = para("p1", "a", notes=["footnotes.p2"]), para("p2", "b", notes=["footnotes.p1"])
        one, two, more = ({"at": f"footnotes.p{number}", "type": "footnote", "on": on, "text": text} for number, on, text in ((1, "p2", "one"), (2, "p1", "two"), (3, "p1", "more")))
        self.assert_same(files, output([first, two, more, second, one]))
        self.assert_different(files, output([first, more, two, second, one]), "footnotes.p2: it is out of order")

    def test_marks_before_a_table(self) -> None:
        start = '<w:bookmarkStart w:id="1" w:name="Here"/>'
        files = word_file(start + tbl(1, tr(tc(p(r("a"))))) + tbl(1, tr(tc(p(r("b"))))) + p(f'<w:hyperlink w:anchor="Here">{r("c")}</w:hyperlink>'))
        blocks = [table("t1", 1), {"at": "t1!1", "cells": {"A": [inner("p1", "a")]}}, table("t2", 1), {"at": "t2!1", "cells": {"A": [inner("p2", "b")]}}]
        for place in ("#t1", "#p1"):
            self.assert_same(files, output([*blocks, para("p3", "c", links=[{"text": "c", "to": place}])]))
        self.assert_different(files, output([*blocks, para("p3", "c", links=[{"text": "c", "to": "#t2"}])]), 'goes to "#t2"')

    def test_empty_cell_may_be_left_out(self) -> None:
        files = word_file(tbl(3, tr(tc(p(r("a"))), tc(p()), tc(p(r("c"))))))
        row = {"at": "t1!1", "cells": {"A": [inner("p1", "a")], "C": [inner("p3", "c")]}}
        self.assert_same(files, output([table("t1", 1, 3), row]))
        del row["cells"]["C"]  # type: ignore
        self.assert_different(files, output([table("t1", 1, 3), row]), "p3: the paragraph in t1!C1 is missing")

    def test_header_that_a_picture_relationship_leads_to(self) -> None:
        for kind in ("image", "customXml"):
            files = word_file(p(r("a")), (("rId1", kind, "header1.xml"),), {"word/header1.xml": root("hdr", p(r("lost?")))})
            self.assert_different(files, output([para("p1", "a")]), 'header1.p1: the paragraph is missing: "lost?"')

    def test_fields_that_say_more_than_the_file(self) -> None:
        look = f'<w:rPr>{changed("rPrChange", "Ben", "<w:rPr/>")}</w:rPr>'
        files = word_file(p(f"<w:r>{look}{t('ab')}</w:r><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>"))
        entry, equation = named("m:oMath", 1, 1), {"type": "equation", "on": "p1", "text": "x"}
        self.assert_same(files, output([para("p1", "ab"), {**equation, "part": "word/document.xml"}, told("p1", "formatting", "Ben", "b")], [entry]))
        for block, want in (
            ({**equation, "part": "word/other.xml"}, 'p1: an equation has the part "word/other.xml"'), (told("p1", "formatting", "Ben", "odd"), 'p1: a change is on "odd", which is not in the paragraph'),
            (told("p1", "formatting", "Ben", before="b"), "p1: a change of formatting has `before`"), (told("p1", "formatting", "Ben", paragraph_end=True), "p1: a change of formatting has `before`"),
        ):
            others = [equation, told("p1", "formatting", "Ben")]
            others[block["type"] == "change"] = block
            self.assert_different(files, output([para("p1", "ab"), *others], [entry]), want)

    def test_text_between_the_marks_of_a_field(self) -> None:
        files = word_file(p(mark("begin") + "<w:r><w:instrText>IF </w:instrText></w:r>" + r("lost?") + mark("separate") + r("yes") + mark("end")))
        codes = named("w:instrText", 1, 3)
        self.assert_same(files, output([para("p1", "lost?yes")], [codes]))
        self.assert_same(files, output([para("p1", "yes")], [codes, named("w:t", 1, 5)]))
        self.assert_different(files, output([para("p1", "yes")], [codes]), "p1: the text is different")
        self.assert_different(files, output([para("p1", "yes")], [codes, named("w:t", 1, 4)]), "names 1 w:t with 4 characters")

    def test_field_that_never_ends(self) -> None:
        files = word_file(p(mark("begin") + r("one")) + p(r("two")))
        self.assert_same(files, output([para("p1", "one"), para("p2", "two")]))
        self.assert_different(files, output([para("p1", "one")]), 'p2: the paragraph is missing: "two"')

    def test_codes_that_are_not_told_are_named(self) -> None:
        files = word_file(p(field("PAGE", r("3")) + field("QUOTE a", r("a"))))
        told = para("p1", "3a", fields=[{"code": "PAGE", "text": "3"}])
        self.assert_same(files, output([told], [named("w:instrText", 1, 7)]))
        self.assert_same(files, output([told], [named("w:instrText", 2, 11)]))
        self.assert_different(files, output([told], [named("w:instrText", 1, 4)]), "names 1 w:instrText with 4 characters")
        self.assert_different(files, output([told]), 'p1: the field code "QUOTE a" is neither printed nor named')

    def test_content_control_with_a_gallery(self) -> None:
        control = f"<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery/></w:docPartObj></w:sdtPr><w:sdtContent>{p(r('Contents'))}</w:sdtContent></w:sdt>"
        self.assert_same(word_file(control), output([para("p1", "Contents")]))
        self.assert_different(word_file(control), output([], []), 'p1: the paragraph is missing: "Contents"')
        self.assert_different(word_file(control), output([], [named("w:docPartObj", 1)]), "p1: the paragraph is missing")
        self.assert_different(word_file(control), output([], [named("w:sdt", 1, 8)]), "names w:sdt, which `read` must read")

    def test_unknown_elements(self) -> None:
        for content, entry in (("<x:thing/>", named("x:thing", 1)), (f"<x:thing>{r('odd')}</x:thing>", named("thing", 1, 3)), ("<w:shiny>odd</w:shiny>", named("w:shiny", 1, 3))):
            files = word_file(p(r("a") + content))
            blocks = [para("p1", "a")]
            self.assert_same(files, output(blocks, [entry]))
            self.assert_different(files, output(blocks), "is neither printed nor named" if "w:t" not in content else "p1: the text is different")
        self.assert_same(word_file(p(f"<x:thing>{r('odd')}</x:thing>")), output([para("p1", "odd")], [named("x:thing", 1, 3)]))
        self.assert_different(word_file(p("<x:thing/>")), output([para("p1")]), "p1: x:thing (1 times, 0 characters) is neither printed nor named")

    def test_elements_with_content_but_no_text(self) -> None:
        cases = [("w:ffData", mark("begin").replace("/></w:r>", "><w:ffData/></w:fldChar></w:r>")), ("w:altChunk", ""), ("w:control", "<w:r><w:object><w:control/></w:object></w:r>"),
                 ("w14:novelty", "<w:r><w14:novelty/></w:r>")]
        for name, content in cases:
            files = word_file(p(r("a") + content) + ("" if content else "<w:altChunk/>"))
            self.assert_same(files, output([para("p1", "a")], [named(name, 1)]))
            self.assert_different(files, output([para("p1", "a")]), f"{name} (1 times, 0 characters) is neither printed nor named")

    def test_text_that_only_the_second_copy_has(self) -> None:
        def box(text: str) -> str:
            return f"<w:pict><v:textbox><w:txbxContent>{p(r(text))}</w:txbxContent></v:textbox></w:pict>"
        both = f'<w:r><mc:AlternateContent><mc:Choice Requires="wps">{box("new")}</mc:Choice><mc:Fallback>{box("old one")}</mc:Fallback></mc:AlternateContent></w:r>'
        files = word_file(p(both))
        blocks = [para("p1"), {"type": "text_box", "on": "p1"}, para("p2", "new")]
        self.assert_different(files, output(blocks), 'p3: text that only the copy for older programs has is neither printed nor named: "old one"')
        self.assert_same(files, output(blocks, [named("mc:Fallback", 1, 7)]))
        self.assert_same(files, output([*blocks, para("p3", "old one")]))
        loose = '<mc:AlternateContent><mc:Choice Requires="wps"><w:t>new</w:t></mc:Choice><mc:Fallback><w:t>older</w:t></mc:Fallback></mc:AlternateContent>'
        self.assert_different(word_file(p(f"<w:r>{loose}</w:r>")), output([para("p1", "new")]), "p1: mc:Fallback (1 times, 5 characters)")

    def test_wordart(self) -> None:
        files = word_file(p(r("a") + '<w:r><w:pict><v:shape><v:textpath string="Big words"/></v:shape></w:pict></w:r>'))
        self.assert_same(files, output([para("p1", "a"), {"type": "text_box", "on": "p1", "text": "Big words"}]))
        self.assert_same(files, output([para("p1", "a")], [named("v:textpath", 1, 9)]))
        self.assert_different(files, output([para("p1", "a")]), 'p1: the WordArt "Big words" is neither printed nor named')
        self.assert_different(files, output([para("p1", "a"), {"type": "text_box", "on": "p1", "text": "Big"}]), 'p1: the file has no WordArt with the text "Big" here')

    def test_changes_of_marks_rows_and_looks(self) -> None:
        end = p(f'<w:pPr><w:rPr>{changed("del", "Ben", "")}</w:rPr></w:pPr>' + r("a"))
        change = {"type": "change", "on": "p1", "kind": "deletion", "author": "Ben", "date": "2026-05-02T10:00:00Z", "paragraph_end": True}
        self.assert_same(word_file(end), output([para("p1", "a"), change]))
        self.assert_different(word_file(end), output([para("p1", "a")]), "p1: the deletion by Ben of the paragraph mark is lost")
        look = word_file(p(f'<w:r><w:rPr>{changed("rPrChange", "Ben", "<w:rPr><w:b/></w:rPr>")}</w:rPr>{t("a")}</w:r>'))
        self.assert_same(look, output([para("p1", "a"), {"type": "change", "on": "p1", "kind": "formatting", "author": "Ben", "date": "2026-05-02"}]))
        self.assert_same(look, output([para("p1", "a")], holds={"formatting_changes": 1}))
        for holds in ({}, {"formatting_changes": 0}):
            self.assert_different(look, output([para("p1", "a")], holds=holds), "p1: the change of formatting is neither printed nor counted")
        row = word_file(tbl(1, f'<w:tr><w:trPr>{changed("del", "Ben", "")}</w:trPr>{tc(p(r("a")))}</w:tr>'))
        blocks: List[Block] = [{"at": "t1", "type": "table", "rows": 1, "columns": 1}, {"at": "t1!1", "cells": {"A": [inner("p1", "a")]}}]
        self.assert_same(row, output([*blocks, {"type": "change", "on": "t1!1", "kind": "deletion", "author": "Ben", "date": "2026-05-02"}]))
        self.assert_different(row, output(blocks), "t1!1: the deletion of the row or a cell in it by Ben is lost")

    def test_other_paragraph_of_a_change(self) -> None:
        end = f'<w:pPr><w:rPr>{changed("del", "Ben", "")}</w:rPr></w:pPr>'
        files = word_file(p(r("a")) + p(end + r("b")) + p(r("c")) + p(changed("moveFrom", "Ben", r("d"))) + p(changed("moveTo", "Ben", r("d"))), (("rId1", "header", "header1.xml"),), {"word/header1.xml": root("hdr", p() * 4)})
        blocks = [para("p1", "a"), para("p2", "b"), para("p3", "c"), para("p5", "d")]

        def tell(joined: Block, moved: Block, back: Block) -> str:
            return output([*blocks, told("p2", "deletion", "Ben", **{"paragraph_end": True, **joined}), told("p4", "move", "Ben", "d", **moved), told("p5", "move", "Ben", "d", **back)])

        self.assert_same(files, tell({}, {}, {}))
        self.assert_same(files, tell({"joined_with": "p3"}, {"to": "p5"}, {"from": "p4"}))
        for joined, moved, back, want in (
            ({"joined_with": "p9"}, {}, {}, 'p2: a change has `joined_with` "p9", and the file has no such paragraph'), ({"joined_with": "t1"}, {}, {}, "p2: a change has `joined_with`"),
            ({"joined_with": "p1"}, {}, {}, 'p2: the output joins it with "p1", which is no later paragraph of its part'), ({"joined_with": "p2"}, {}, {}, 'p2: the output joins it with "p2"'),
            ({"joined_with": "header1.p3"}, {}, {}, 'p2: the output joins it with "header1.p3"'), ({"to": "p3"}, {}, {}, "p2: a change that is no move has `to`"),
            ({}, {"to": "p9"}, {}, 'p4: a change has `to` "p9"'), ({}, {}, {"from": "p9"}, 'p5: a change has `from` "p9"'),
            ({}, {"joined_with": "p5"}, {}, "p4: a change that does not delete the paragraph mark has `joined_with`"), ({"joined_with": 3}, {}, {}, "p2: `joined_with` is not of the right type"),
        ):
            self.assert_different(files, tell(joined, moved, back), want)

    def test_row_told_by_a_paragraph_in_it(self) -> None:
        deleted_mark = p(f'<w:pPr><w:rPr>{changed("del", "Ben", "")}</w:rPr></w:pPr>')
        inner_table = tbl(1, tr(tc(p(changed("del", "Ben", '<w:r><w:delText>old</w:delText></w:r>')))))
        end, words = told("p1", "deletion", "Ben", paragraph_end=True), told("p1", "deletion", "Ben", "old")
        row: List[Block] = [table("t1", 1), {"at": "t1!1", "cells": {"A": [inner("p1")]}}]
        deep: List[Block] = [table("t1", 1), {"at": "t1!1", "cells": {"A": [table("t2", 1), {"at": "t2!1", "cells": {"A": [inner("p1")]}}, inner("p2")]}}]
        lost = "t1!1: the deletion of the row or a cell in it by Ben is lost"
        for content, blocks, want in (
            (deleted_mark, [*row, end], "p1: the deletion by Ben of the paragraph mark is lost"), (inner_table + p(), [*deep, words], 'p1: the deletion by Ben of "old" is lost'), (p(), [*row, told("p1", "deletion", "Ben")], lost),
        ):
            files = word_file(tbl(1, f'<w:tr><w:trPr>{changed("del", "Ben", "")}</w:trPr>{tc(content)}</w:tr>'))
            self.assert_same(files, output(blocks))
            self.assert_different(files, output(blocks[:-1]), want)

    def test_deletion_in_an_insertion(self) -> None:
        files = word_file(p(changed("ins", "Ana", r("new ") + changed("del", "Ben", "<w:r><w:delText>old</w:delText></w:r>"))))
        deletion = {"type": "change", "on": "p1", "kind": "deletion", "author": "Ben", "date": "2026-05-02", "text": "old"}
        insertion = {"type": "change", "on": "p1", "kind": "insertion", "author": "Ana", "date": "2026-05-02", "text": "new "}
        self.assert_same(files, output([para("p1", "new "), insertion, deletion]))
        self.assert_same(files, output([para("p1", "new "), {**insertion, "text": "new old"}, deletion]))
        self.assert_different(files, output([para("p1", "new "), insertion]), 'p1: the deletion by Ben of "old" is lost')

    def test_changes_in_unusual_places(self) -> None:
        gone = '<w:r><w:delText>old</w:delText></w:r>'
        stray = word_file(p(r("a") + gone))
        self.assert_same(stray, output([para("p1", "a")], [named("w:delText", 1, 3)]))
        self.assert_different(stray, output([para("p1", "a")]), '"old"')
        for kind, content, name in (("conflictIns", r("b"), "insertion"), ("conflictDel", gone, "deletion")):
            words = {"insertion": "b", "deletion": "old"}[name]
            files = word_file(p(r("a") + changed(kind, "Ben", content).replace(f"w:{kind}", f"w14:{kind}")))
            text = para("p1", "ab" if name == "insertion" else "a")
            self.assert_same(files, output([text, told("p1", name, "Ben", words)]))
            self.assert_different(files, output([text]), f'p1: the {name} by Ben of "{words}" is lost')
        around = word_file(changed("ins", "Ana", p() + p(r("b"))))
        blocks = [para("p1"), para("p2", "b"), told("p2", "insertion", "Ana", "b")]
        self.assert_same(around, output(blocks))
        self.assert_same(around, output([*blocks, told("p1", "insertion", "Ana")]))
        aid = word_file(p(f'<w:r><w:ruby><w:rt>{r("u")}{changed("ins", "Ana", r("mi"))}</w:rt><w:rubyBase>{r("x")}</w:rubyBase></w:ruby></w:r>'))
        text = para("p1", "x", looks=[{"kind": "reading", "text": "x", "with": "umi"}])
        self.assert_same(aid, output([text, told("p1", "insertion", "Ana", "mi")]))
        self.assert_different(aid, output([text]), 'p1: the insertion by Ana of "mi" is lost')
        page = word_file(p(changed("ins", "Ana", code("PAGE") + mark("separate")) + r("3") + mark("end")))
        self.assert_same(page, output([para("p1", "3", fields=[{"code": "PAGE", "text": "3"}]), told("p1", "insertion", "Ana")]))
        empty = word_file(p(r("a") + changed("del", "Ben", "<w:r><w:lastRenderedPageBreak/></w:r>")))
        self.assert_same(empty, output([para("p1", "a"), told("p1", "deletion", "Ben")]))
        self.assert_different(empty, output([para("p1", "a")]), 'p1: the deletion by Ben of "" is lost')
        for content in (changed("moveFrom", "Ana", r("c")) + changed("moveTo", "Ana", r("b")), changed("moveTo", "Ana", r("b")) + changed("moveFrom", "Ana", r("c"))):
            for words in ("bc", "cb"):
                self.assert_same(word_file(p(content)), output([para("p1", "b"), told("p1", "move", "Ana", words)]))

    def test_notes_that_nobody_refers_to(self) -> None:
        notes = f'<w:footnote w:type="separator" w:id="0">{p(r("abc"))}</w:footnote><w:footnote w:id="7">{p(r("lonely"))}</w:footnote>'
        files = word_file(p(r("a")), (("rId1", "footnotes", "footnotes.xml"),), {"word/footnotes.xml": root("footnotes", notes)})
        one = para("p1", "a")
        line, lonely = named("w:footnote", 1, 3, "word/footnotes.xml"), {"at": "footnotes.p2", "type": "footnote", "mark": "1", "remark": "nothing refers to it", "text": "lonely"}
        self.assert_same(files, output([one, {"at": "footnotes.p1", "type": "footnote", "text": "abc"}, lonely]))
        self.assert_same(files, output([one, lonely], [line]))
        self.assert_different(files, output([one, lonely]), 'footnotes.p1: the paragraph is missing: "abc"')
        self.assert_different(files, output([one], [line]), 'footnotes.p2: the paragraph is missing: "lonely"')
        self.assert_different(files, output([one, lonely], [named("w:footnote", 2, 9, "word/footnotes.xml")]), "names 2 w:footnote with 9 characters")

    def test_break_in_a_field_code(self) -> None:
        def mark(kind: str) -> str:
            return f'<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>'
        code = '<w:r><w:instrText>PAGE</w:instrText><w:br/></w:r>'
        files = word_file(p(mark("begin") + code + mark("separate") + r("3") + mark("end") + "<w:r><w:br/></w:r>" + r("a")))
        block = para("p1", "3\na", fields=[{"code": "PAGE", "text": "3"}])
        self.assert_same(files, output([block]))
        self.assert_same(files, output([block], [named("w:br", 1)]))
        self.assert_different(files, output([block], [named("w:br", 2)]), "not_checked names w:br, which `read` must read")

    def test_marks_that_refer_to_nothing(self) -> None:
        def mark(kind: str, number: int) -> str:
            return f'<w:r><w:{kind}Reference w:id="{number}"/></w:r>'
        notes = f'<w:footnote w:type="separator" w:id="0">{p()}</w:footnote><w:footnote w:id="1">{p(r("one"))}</w:footnote>'
        body = p(r("a") + mark("footnote", 0) + mark("footnote", 1) + mark("footnote", 2) + mark("comment", 3) + changed("del", "Ben", mark("footnote", 4)))
        files = word_file(body, (("rId1", "footnotes", "footnotes.xml"),), {"word/footnotes.xml": root("footnotes", notes)})
        blocks = [para("p1", "a", notes=["footnotes.p2"]), {"at": "footnotes.p2", "type": "footnote", "on": "p1", "text": "one"}, told("p1", "deletion", "Ben")]
        comment = named("w:commentReference", 1)
        for count in (2, 3):
            self.assert_same(files, output(blocks, [named("w:footnoteReference", count), comment]))
        self.assert_different(files, output(blocks, [named("w:footnoteReference", 1), comment]), "names 1 w:footnoteReference with 0 characters, the file has 2")
        self.assert_different(files, output(blocks, [named("w:footnoteReference", 4), comment]), "names 4 w:footnoteReference")
        self.assert_different(files, output(blocks, [comment]), "word/document.xml: a w:footnoteReference refers to a note that the file does not have")
        self.assert_different(files, output(blocks, [named("w:footnoteReference", 2)]), "word/document.xml: a w:commentReference refers to a note")

    def test_places_in_quotes(self) -> None:
        body = p(r("a")) + '<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr>'
        note = '<w:r><w:footnoteReference w:id="1"/></w:r>'
        files = word_file(body, (("rId1", "header", "hdr1.xml"), ("rId2", "footnotes", "fn2.xml")), {
            "word/hdr1.xml": root("hdr", p('<w:bookmarkStart w:id="5" w:name="top"/>' + r("b") + note) + p(f'<w:hyperlink w:anchor="top">{r("up")}</w:hyperlink>')),
            "word/fn2.xml": root("footnotes", f'<w:footnote w:id="1">{p(r("one"))}</w:footnote>'),
        })
        def blocks(header: str, notes: str) -> List[Block]:
            return [
                para("p1", "a"), {"type": "header", "pages": "all pages"}, para(f"{header}.p1", "b", notes=[f"{notes}.p1"]), {"at": f"{notes}.p1", "type": "footnote", "on": f"{header}.p1", "text": "one"},
                para(f"{header}.p2", "up", links=[{"text": "up", "to": f"#{header}.p1"}]),
            ]
        self.assert_same(files, output(blocks("hdr1", "fn2")))
        self.assert_same(files, output(blocks("'hdr1'", "'fn2'")))
        self.assert_different(files, output(blocks("'hdr2'", "'fn2'")), "the file has no such paragraph")

    def test_note_that_holds_only_a_table(self) -> None:
        low = tbl(1, tr(tc(p(r("low")))))
        reference = '<w:r><w:footnoteReference w:id="1"/></w:r>'
        def survey(note: str) -> Files:
            return word_file(p(r("a") + reference), (("rId1", "footnotes", "footnotes.xml"),), {"word/footnotes.xml": root("footnotes", f'<w:footnote w:id="1">{note}</w:footnote>')})
        one, rows = para("p1", "a", notes=["footnotes.p1"]), [table("footnotes.t1", 1), {"at": "footnotes.t1!1", "cells": {"A": [inner("footnotes.p1", "low")]}}]
        line = {"type": "footnote", "on": "p1", "mark": "1"}
        self.assert_same(survey(low), output([one, line, *rows]))
        wrong = "a footnote block without a place has to have a mark and no text"
        for blocks, want in (
            ([one, *rows], "footnotes.t1: the footnote holds only tables, and no block with its mark comes before them"), ([one, *rows, line], wrong), ([line, one, *rows], wrong), ([one, line, line, *rows], wrong),
            ([one, {**line, "text": "low"}, *rows], wrong), ([one, {"type": "footnote", "on": "p1"}, *rows], wrong), ([one, {**line, "type": "endnote"}, *rows], "a endnote block without a place"),
            ([one, {**line, "on": "p2"}, *rows], "footnotes.t1: the footnote is on p2"), ([one, {"type": "footnote", "mark": "1"}, *rows], "footnotes.t1: the footnote does not say that it is on p1"),
        ):
            self.assert_different(survey(low), output(blocks), want)
        self.assert_different(survey(low + p()), output([one, line, *rows]), wrong)

    def test_text_beside_the_notes(self) -> None:
        for kind in ("footnote", "endnote", "comment"):
            part = f"word/{kind}s.xml"
            files = word_file(p(r("a")), (("rId1", kind + "s", kind + "s.xml"),), {part: root(kind + "s", p(r("tide")) + tbl(1, tr(tc(p(r("low")))), tr(tc(p(r("high"))))))})
            loose = [named("w:p", 1, 4, part), named("w:tbl", 1, 7, part)]
            self.assert_same(files, output([para("p1", "a")], loose))
            self.assert_different(files, output([para("p1", "a")], [named("w:p", 1, 3, part), loose[1]]), "not_checked names w:p, which `read` must read")
            if kind != "comment":
                self.assert_different(files, output([para("p1", "a")], loose[1:]), f'{kind}s.p1: the paragraph is missing: "tide"')
        body = word_file(p(r("a")) + p(r("tide")))
        self.assert_different(body, output([para("p1", "a")], [named("w:p", 1, 4)]), 'p2: the paragraph is missing: "tide"')

    def test_marks_in_odd_places(self) -> None:
        def mark(number: int) -> str:
            return f'<w:r><w:footnoteReference w:id="{number}"/></w:r>'
        copies = f"<mc:AlternateContent><mc:Choice Requires=\"wps\">{r('in')}</mc:Choice><mc:Fallback>{r('in')}{mark(1)}</mc:Fallback></mc:AlternateContent>"
        ids = (1, 2, 3, 3)
        notes = "".join(f'<w:footnote w:id="{number}">{p(r("n"))}</w:footnote>' for number in ids)
        files = word_file(p(copies) + mark(2) + p(r("a")) + mark(3), (("rId1", "footnotes", "footnotes.xml"),), {"word/footnotes.xml": root("footnotes", notes)})
        def blocks(*homes: str) -> List[Block]:
            return [para("p1", "in"), para("p2", "a"), *({"at": f"footnotes.p{place}", "type": "footnote", **({"on": on} if on else {}), "text": "n"} for place, on in enumerate(homes, 1))]
        self.assert_same(files, output(blocks("p1", "p2", "p2", "")))
        self.assert_different(files, output(blocks("p2", "p2", "p2", "")), "footnotes.p1: the footnote is on p2, the file has it on p1")
        self.assert_different(files, output(blocks("p1", "", "p2", "")), "footnotes.p2: the footnote does not say that it is on p2")
        self.assert_different(files, output(blocks("p1", "p2", "p2", "p2")), "footnotes.p4: the footnote is on p2, the file has it on no paragraph")

    def test_about_that_is_cut(self) -> None:
        body = p('<w:commentRangeStart w:id="1"/>' + r("low tide") + '<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>')
        files = word_file(body, (("rId1", "comments", "comments.xml"),), {"word/comments.xml": root("comments", f'<w:comment w:id="1" w:author="Ana">{p(r("why"))}</w:comment>')})
        comment = {"type": "comment", "on": "p1", "author": "Ana", "text": "why"}
        self.assert_same(files, output([para("p1", "low tide"), {**comment, "about": "low tide"}]))
        self.assert_same(files, output([para("p1", "low tide"), {**comment, "about": "low", "about_cut": True}]))
        self.assert_different(files, output([para("p1", "low tide"), {**comment, "about": "low"}]), 'the output says it is about "low"')
        self.assert_different(files, output([para("p1", "low tide"), {**comment, "about": "tide", "about_cut": True}]), 'the output says it is about "tide"')

    def test_columns_and_merged_cells(self) -> None:
        wide = "<w:tr><w:trPr><w:gridBefore w:val=\"1\"/></w:trPr>" + tc(p(r("a")), "<w:hMerge w:val=\"restart\"/>") + tc(p(), "<w:hMerge/>") + "</w:tr>"
        short = tr(tc(p(r("b")), "<w:vMerge w:val=\"restart\"/>"), tc(p(r("c"))))
        other = tr(tc(p(r("d")), '<w:gridSpan w:val="2"/><w:vMerge/>'))
        files = word_file(tbl(3, wide, short, other))
        blocks: List[Block] = [
            {"at": "t1", "type": "table", "rows": 3, "columns": 3, "merged": ["B1:C1", "A3:B3"]}, {"at": "t1!1", "cells": {"B": [inner("p1", "a")]}},
            {"at": "t1!2", "cells": {"A": [inner("p3", "b")], "B": [inner("p4", "c")]}}, {"at": "t1!3", "cells": {"A": [inner("p5", "d")]}},
        ]
        self.assert_same(files, output(blocks))
        blocks[1] = {"at": "t1!1", "cells": {"A": [inner("p1", "a")]}}
        self.assert_different(files, output(blocks), "t1!1: the file has no cell that starts in column A")

    def test_strict_namespace_and_unusual_prefix(self) -> None:
        strict = {name: text.replace(OFFICE + "wordprocessingml/2006/main", "http://purl.oclc.org/ooxml/wordprocessingml/main").replace(
            RELATIONS, "http://purl.oclc.org/ooxml/officeDocument/relationships") for name, text in SURVEY.items()}
        self.assert_same(strict, output(BLOCKS, NAMED))
        renamed = {name: text.replace("<w:", "<office:").replace("</w:", "</office:").replace(" w:", " office:").replace("xmlns:w=", "xmlns:office=") for name, text in SURVEY.items()}
        self.assert_same(renamed, output(BLOCKS, NAMED))
        self.assert_different(renamed, output(BLOCKS[1:], NAMED), 'p1: the paragraph is missing: "Harbour survey"')

    def test_parts_must_be_known_or_named(self) -> None:
        files = word_file(p(r("a")), (("rId1", "package", "embeddings/plan.xlsx"),), {"word/embeddings/plan.xlsx": "data", "docProps/custom.xml": "<own>Ana</own>"})
        self.assert_different(files, output([para("p1", "a")], [{"part": "docProps/custom.xml", "reason": "R"}]), "word/embeddings/plan.xlsx: the part is neither read nor named")
        plan = {"part": "word/embeddings/plan.xlsx", "reason": "R"}
        self.assert_same(files, output([para("p1", "a")], [plan, {"part": "docProps/custom.xml", "characters": 3, "reason": "R"}]))
        self.assert_different(files, output([para("p1", "a")], [plan, {"part": "docProps/custom.xml", "reason": "R"}]), "docProps/custom.xml: not_checked says 0 characters, the file has 3")

    def test_list_of_kinds_that_are_not_read_yet(self) -> None:
        files = word_file(tbl(1, tr(tc(p(r("a"))))) + p(r("b")))
        text = output([para("p2", "b")], [named("w:tbl", 1, 1)])
        self.assert_same(files, text, "# Tables\nw:tbl #52\n")
        self.assert_different(files, text, "A line `w:tbl #<issue>` in not_read_yet.txt would permit it")
        for line in ("w:tbl", "w:tabel #52", "tables #52", "part:poems #1"):
            status, said = self.compare(files, text, line)
            self.assertEqual(status, 2)
            self.assertIn(line, said)

    def test_places_of_the_file(self) -> None:
        files = word_file(p(r("a")) + p(r("b")))
        blocks = [para("p1", "a"), para("p2", "b")]
        self.assert_same(files, output(blocks, places=["p1:p2"]))
        self.assert_different(files, output(blocks, places=["p1:p3"]), "places: the file has no \"p1:p3\"")
        self.assert_different(files, output(blocks, places=["p1"]), "places: the output does not list p1:p2")

    def test_named_insertion_does_not_excuse_its_words(self) -> None:
        files = word_file(p(r("The ") + f'<w:ins w:author="Ana">{r("red")}</w:ins>' + r(" gate")))
        entry = [named("w:ins", 1)]
        self.assert_same(files, output([para("p1", "The red gate")], entry), "w:ins #55")
        self.assert_different(files, output([para("p1", "The  gate")], entry), "p1: the text is different", "w:ins #55")
        self.assert_different(files, output([para("p1", "The red gate")], [named("w:ins", 2)]), "names 2 w:ins", "w:ins #55")

    def test_named_paragraphs_and_runs_do_not_excuse_words(self) -> None:
        files = word_file(p(r("one")) + p(r("two")))
        for name in ("w:p", "w:r"):
            self.assert_same(files, output([para("p1", "one"), para("p2", "two")], [named(name, 1)]), f"{name} #53")
            self.assert_different(files, output([para("p1", "one")], [named(name, 1)]), 'p2: the paragraph is missing: "two"', f"{name} #53")
            self.assert_different(files, output([para("p1", "one"), para("p2", "two")], [named(name, 3)]), f"names 3 {name}", f"{name} #53")
        blocks = [para("p1", "one"), para("p2", "two")]
        self.assert_same(files, output(blocks, [named("w:p", 1)]))
        self.assert_different(files, output(blocks, [named("w:p", 1, 3)]), "A line `w:p #<issue>` in not_read_yet.txt would permit it")

    def test_link_to_a_place_that_is_not_there(self) -> None:
        files = word_file(p(f'<w:bookmarkStart w:id="1" w:name="shore"/><w:hyperlink w:anchor="shore">{r("up")}</w:hyperlink><w:hyperlink w:anchor="quay">{r("away")}</w:hyperlink>'))
        up = {"text": "up", "to": "#p1"}
        self.assert_same(files, output([para("p1", "upaway", links=[up])], [named("w:hyperlink", 1)]))
        self.assert_different(files, output([para("p1", "upaway", links=[up])]), 'the link "away" to "#quay" is lost')
        self.assert_different(files, output([para("p1", "upaway")], [named("w:hyperlink", 2)]), 'the link "up" to "#shore" is lost')

    def test_remarks_do_not_excuse_loose_text(self) -> None:
        files = word_file(p(f"<w:r>{t('a')}LOST</w:r>"))
        self.assert_same(files, output([para("p1", "a")], [named("w:r", 1, 4)]), "w:r #55")
        self.assert_different(files, output([para("p1", "a")], [named("w:r", 1)]), "not_checked names 1 w:r with 0 characters", "w:r #55")

    def test_wordart_does_not_excuse_what_is_inside(self) -> None:
        files = word_file(p(f'<w:r><w:pict><v:shape><v:textpath string="Fete"><v:textbox><w:txbxContent>{p(r("LOST"))}</w:txbxContent></v:textbox></v:textpath></v:shape></w:pict></w:r>'))
        self.assert_same(files, output([], [named("v:textpath", 1, 8)]))
        for characters in (0, 4):
            self.assert_different(files, output([], [named("v:textpath", 1, characters)]), f"names 1 v:textpath with {characters} characters")

    def test_one_name_for_two_elements(self) -> None:
        space = OFFICE + "wordprocessingml/2006/main"
        body = f'<x:tbl xmlns:x="urn:invented:z">LOST</x:tbl><x:tbl xmlns:x="{space}">{tr(tc(p(r("four"))))}</x:tbl>'
        self.assert_different(word_file(body), output([], [named("x:tbl", 1, 4)]), "t1: the table with 1 rows is missing", "w:tbl #52")

    def test_chart_named_by_its_root(self) -> None:
        chart = f'<c:chartSpace xmlns:c="{OFFICE}drawingml/2006/chart"><c:v>four</c:v></c:chartSpace>'
        files = word_file(p(r("a")), (("rId1", "chart", "charts/chart1.xml"),), {"word/charts/chart1.xml": chart})
        text = output([para("p1", "a")], [named("c:chartSpace", 1, 4, "word/charts/chart1.xml")])
        self.assert_same(files, text, "part:chart #63")
        self.assert_different(files, text, "A line `part:chart #<issue>`")

    def test_links_without_a_relationship_and_to_the_top(self) -> None:
        lost = word_file(p(f'<w:hyperlink r:id="rId9">{r("away")}</w:hyperlink>'))
        self.assert_same(lost, output([para("p1", "away")], [named("w:hyperlink", 1)]))
        self.assert_different(lost, output([para("p1", "away")]), "p1: w:hyperlink (1 times, 0 characters) is neither printed nor named")
        link = f'<w:hyperlink w:anchor="_top">{r("up")}</w:hyperlink>'
        top = para("p1", "up", links=[{"text": "up", "to": "#p1"}])
        self.assert_same(word_file(p(link)), output([top]))
        self.assert_different(word_file(p(link)), output([para("p1", "up")], [named("w:hyperlink", 1)]), 'the link "up" to "#_top" is lost')
        moved = word_file(p(link) + p('<w:bookmarkStart w:id="1" w:name="_top"/>' + r("b")))
        self.assert_different(moved, output([top, para("p2", "b")]), 'the link "up" goes to "#p1"')

    def test_right_forms_of_odd_links(self) -> None:
        away = [para("p1", "away")], [named("w:hyperlink", 1)]
        gone = word_file(p(f'<w:hyperlink r:id="rId6">{r("away")}</w:hyperlink>'), (("rId6", "hyperlink", "#gone"),))
        self.assert_same(gone, output(*away))
        self.assert_different(gone, output(away[0]), 'the link "away" to "#gone" is lost')
        self.assert_same(word_file(p(f'<w:hyperlink r:id="rId9" w:anchor="_top">{r("away")}</w:hyperlink>')), output(*away))
        odd = word_file(p('<w:bookmarkStart w:id="1" w:name="#quay"/>' + f'<w:hyperlink w:anchor="#quay">{r("away")}</w:hyperlink>'))
        self.assert_different(odd, output(*away), 'the link "away" to "##quay" is lost')
        self.assert_same(word_file(p(f'<w:hyperlink w:anchor="_TOP">{r("away")}</w:hyperlink>')), output([para("p1", "away", links=[{"text": "away", "to": "#p1"}])]))

    def test_names_with_the_prefix_of_the_file(self) -> None:
        files = {name: text.replace("<w:", "<x1:").replace("</w:", "</x1:").replace(" w:", " x1:").replace("xmlns:w=", "xmlns:x1=") for name, text in word_file(tbl(1, tr(tc(p(r("a"))))) + p(r("b"))).items()}
        self.assert_same(files, output([para("p2", "b")], [named("x1:tbl", 1, 1)]), "w:tbl #52")
        self.assert_different(files, output([para("p2", "b")], [named("x1:tbl", 1, 1)]), "not_checked names w:tbl, which `read` must read")

    def test_part_named_by_its_root(self) -> None:
        files = word_file(p(r("a")), (("rId1", "header", "header1.xml"),), {"word/header1.xml": root("hdr", p(r("tide")))})
        text = output([para("p1", "a")], [named("w:hdr", 1, 4, "word/header1.xml")])
        self.assert_same(files, text, "part:header #54")
        self.assert_different(files, text, "word/header1.xml: not_checked names w:hdr")

    def test_notes_that_are_only_named(self) -> None:
        notes = f'<w:footnote w:type="separator" w:id="0">{p()}</w:footnote><w:footnote w:id="7">{p(r("tide"))}</w:footnote>'
        files = word_file(p(r("a") + '<w:r><w:footnoteReference w:id="7"/></w:r>'), (("rId1", "footnotes", "footnotes.xml"),), {"word/footnotes.xml": root("footnotes", notes)})
        entry = {"part": "word/footnotes.xml", "characters": 4, "reason": "Invented."}
        self.assert_same(files, output([para("p1", "a")], [entry]), "part:footnotes #54")
        self.assert_different(files, output([para("p1", "a")], [entry]), "A line `part:footnotes")

    def test_list_in_the_repository_is_right(self) -> None:
        self.assertIn("part:chart", prove.read_list(prove.LIST))


class Runs(Case):
    """Runs a small program in place of Solstice, which prints what the test wrote."""

    def solstice(self, pieces: Dict[str, str], status: int = 0) -> str:
        """Prints the piece for the place after `--from`. `*` stands for all other places."""
        table = self.path("pieces.json", json.dumps(pieces))
        path = self.path("solstice", f"""#!{sys.executable}
import json, sys
start = sys.argv[sys.argv.index("--from") + 1] if "--from" in sys.argv else ""
pieces = json.load(open({table!r}))
print(pieces.get(start, pieces.get("*", "")), end="")
sys.exit({status})
""")
        os.chmod(path, 0o755)
        return path

    def pieces(self, *cuts: Tuple[str, List[Block]]) -> Dict[str, str]:
        places = [place for place, _ in cuts[1:]] + [""]
        return {place: output(blocks, next=after) for (place, blocks), after in zip(cuts, places)}

    TABLE = word_file(p(r("a")) + tbl(1, tr(tc(p(r("head")))), tr(tc(p(r("one")))), tr(tc(p(r("two"))))))
    LINE = {"at": "t1", "type": "table", "rows": 3, "columns": 1}
    ROWS = [{"at": f"t1!{number}", "cells": {"A": [inner(f"p{number + 1}", text)]}} for number, text in enumerate(("head", "one", "two"), 1)]

    def prove_pieces(self, pieces: Dict[str, str], *more: str, status: int = 0) -> Tuple[int, str]:
        return self.run_proof("--solstice", self.solstice(pieces, status), *more, self.zip(self.TABLE))

    def test_cuts_are_joined(self) -> None:
        cut = self.pieces(("", [para("p1", "a"), self.LINE, *self.ROWS[:2]]), ("t1!3", [self.LINE, self.ROWS[0], self.ROWS[2]]))
        self.assertEqual(self.prove_pieces(cut, "--limit", "9")[0], 0)
        self.assertEqual(self.prove_pieces(self.pieces(("", [para("p1", "a")]), ("t1", [self.LINE, *self.ROWS])))[0], 0)

    def test_a_cut_that_loses_or_repeats(self) -> None:
        lost = self.pieces(("", [para("p1", "a"), self.LINE, self.ROWS[0]]), ("t1!3", [self.LINE, self.ROWS[0], self.ROWS[2]]))
        self.assertIn("t1!2: the row is missing", self.prove_pieces(lost)[1])
        again = self.pieces(("", [para("p1", "a"), self.LINE, *self.ROWS[:2]]), ("t1!3", [self.LINE, self.ROWS[0], *self.ROWS[1:]]))
        self.assertIn("t1!2: the row is printed twice", self.prove_pieces(again)[1])
        other = self.pieces(("", [para("p1", "a"), self.LINE, *self.ROWS[:2]]), ("t1!3", [{**self.LINE, "rows": 2}, self.ROWS[2]]))
        self.assertIn("t1: the table is printed twice", self.prove_pieces(other)[1])

    def test_line_of_the_box_or_header_again_after_a_cut(self) -> None:
        inside = p(r("one")) + tbl(1, tr(tc(p(r("head")))), tr(tc(p(r("two")))))
        rows = [table("t1", 2), {"at": "t1!1", "cells": {"A": [inner("p3", "head")]}}, {"at": "t1!2", "cells": {"A": [inner("p4", "two")]}}]
        start = {"type": "text_box", "on": "p1"}
        for again, status in (([start], 0), ([], 0), ([start, start], 1)):
            cut = self.pieces(("", [para("p1", "a"), start, para("p2", "one"), *rows[:2]]), ("t1!2", [*again, *rows]))
            self.assertEqual(self.run_proof("--solstice", self.solstice(cut), self.zip(word_file(p(r("a") + box(inside)))))[0], status)
        files = word_file(p(r("a")), (("rId1", "header", "header1.xml"),), {"word/header1.xml": root("hdr", p(r("b")) + p(r("c")))})
        line = {"type": "header", "pages": "all pages"}
        for again_line, want in ((line, "1 same"), ({**line, "pages": "page 2"}, "header: the output has 2 `header` blocks")):
            cut = self.pieces(("", [para("p1", "a"), line, para("header1.p1", "b")]), ("header1.p2", [again_line, para("header1.p2", "c")]))
            self.assertIn(want, self.run_proof("--solstice", self.solstice(cut), self.zip(files))[1])

    def test_pieces_that_differ(self) -> None:
        cut = self.pieces(("", [para("p1", "a")]), ("t1", [self.LINE, *self.ROWS]))
        for name, other in (("holds", {"tables": 1}), ("file", "b.docx")):
            report = {"next": "", name: other}
            self.assertIn(f"{name}: it is not the same in every piece", self.prove_pieces({**cut, "t1": output([self.LINE, *self.ROWS], **report)})[1])

    def test_time_is_checked_for_each_piece(self) -> None:
        clock = [0]

        def slow(*arguments: Any) -> Any:
            clock[0] += 200
            return run(*arguments)

        run = prove.run
        with mock.patch.object(package, "time", SimpleNamespace(monotonic=lambda: clock[0])), mock.patch.object(prove, "run", slow):
            said = self.prove_pieces({"": output([], next="p1"), "p1": output([])})[1]
        self.assertIn("it takes too long", said)

    def test_next_that_never_ends(self) -> None:
        for following, want in (("p1", "`next` repeats: p1"), ("p99", "`next` is not a place of the file: p99")):
            status, said = self.prove_pieces({"*": output([], next=following)})
            self.assertIn(want, said)
            self.assertIn("1 not compared", said)
            self.assertEqual(status, 1)
        self.assert_not_compared(self.TABLE, output([], next="p1"), "the saved output is only a part of the file")

    def test_who_refuses(self) -> None:
        good, bad = self.zip(self.TABLE), self.path("b.docx", "not a zip")
        right = output([para("p1", "a"), self.LINE, *self.ROWS])
        refusing = self.solstice({"*": ""}, 2)
        status, said = self.run_proof("--solstice", refusing, bad)
        self.assertIn("0 same, 0 different, 0 not compared, 1 refused by both", said)
        self.assertEqual(status, 1)
        status, said = self.run_proof("--solstice", refusing, good)
        self.assertIn("not compared: only Solstice refused the file", said)
        self.assertEqual(status, 1)
        reading = self.solstice({"*": right})
        status, said = self.run_proof("--solstice", reading, bad)
        self.assertIn("not compared: only the proof refused the file", said)
        self.assertEqual(status, 1)
        with open(reading, encoding="utf-8") as stream:
            script = stream.read()
        self.path("solstice", script.replace("sys.exit(0)", "sys.exit(2 if sys.argv[-1].endswith('b.docx') else 0)"))
        status, said = self.run_proof("--solstice", reading, self.folder)
        self.assertIn("1 same, 0 different, 0 not compared, 1 refused by both", said)
        self.assertEqual(status, 0)

    def test_output_that_cannot_be_compared(self) -> None:
        right = [para("p1", "a"), self.LINE, *self.ROWS]
        cases = [
            ("exit 1", output(right, exit=1), "Solstice reports a problem, exit 1"),
            ("problem", output(right, problems=[{"message": "Oh."}]), "Solstice reports a problem, exit 0: Oh."),
            ("schema", output(right, schema=2), "the output has schema 2"),
            ("format", output(right, format="excel"), "format 'excel'"),
            ("not JSON", "hello", "bad JSON"),
            ("cut short", output(right)[:-200], "bad JSON"),
            ("all on one line", output(right).replace("\n", " "), "the blocks are not on lines of their own"),
            ("very long number", output(right).replace('"rows": 3', '"rows": ' + "7" * 100_000), "bad JSON: a number is too long"),
            ("key twice", output(right).replace('"at": "p1"', '"at": "p1", "at": "p1"'), "bad JSON: a key is there twice"),
            ("chart", output([*right, {"type": "chart", "on": "p1"}]), "the proof cannot compare a block of the type chart yet"),
        ]
        for name, text, want in cases:
            with self.subTest(name):
                self.assert_not_compared(self.TABLE, text, want)
        self.assertIn("Solstice ended with exit 3", self.prove_pieces({"*": output(right)}, status=3)[1])

    def test_nothing_compared_fails(self) -> None:
        folder = self.path("empty")
        os.mkdir(folder)
        self.assertEqual(self.run_proof(folder), (1, "set aside: 0 characters in document properties, custom data and copies of diagrams\n0 same, 0 different, 0 not compared, 0 refused by both\n"))
        self.assertEqual(self.run_proof(self.path("nowhere"))[0], 2)

    def test_two_parts_with_one_name(self) -> None:
        header = root("hdr", p(r("x")))
        files = word_file(p(r("a")), (("rId1", "header", "one/header1.xml"), ("rId2", "header", "two/header1.xml")), {"word/one/header1.xml": header, "word/two/header1.xml": header})
        self.assert_not_compared(files, output([para("p1", "a")]), "two parts have the name header1")


class Limits(Case):
    """Each limit, made so low that a small file reaches it."""

    def refuse(self, path: str, want: str, **limits: int) -> None:
        with mock.patch.multiple(package, **limits) if limits else contextlib.nullcontext():
            status, said = self.run_proof("--json", self.path("a.json", output([para("p1", "a")])), path)
            self.assertIn("only the proof refused the file: " + want, said)
            self.assertEqual(status, 1)
            both = self.run_proof("--json", self.path("a.json", '{"schema": 1, "file": "a.docx", "exit": 2}'), path)[1]
            self.assertIn("1 refused by both", both)

    def test_sizes(self) -> None:
        path = self.zip(word_file(p(r("a"))))
        self.assert_same(word_file(p(r("a"))), output([para("p1", "a")]))
        self.refuse(path, "the file is over 256 MiB", MAX_ARCHIVE=100)
        self.refuse(path, "the zip holds over 10,000 parts", MAX_PARTS=3)
        self.refuse(path, "the parts are over 512 MiB in all", MAX_UNPACKED=1_000)
        self.refuse(path, "the part [Content_Types].xml is over 64 MiB", MAX_XML_PART=100)
        self.refuse(path, "the part word/document.xml has over 1,000 nested elements", MAX_DEPTH=4)
        self.refuse(path, "the list of files in the zip is too large", MAX_DIRECTORY=30)

    def test_parts_that_are_not_read(self) -> None:
        files = word_file(p(r("a")))
        files["word/document.xml"] = '<!DOCTYPE w [<!ENTITY a "aaaa">]>' + files["word/document.xml"]
        self.refuse(self.zip(files), "the part word/document.xml has a DOCTYPE")
        path = self.zip(word_file(p(r("a"))))
        with zipfile.ZipFile(path) as archive:
            start = archive.getinfo("word/document.xml").header_offset + 60
        with open(path, "rb") as stream:
            whole = stream.read()
        with open(path, "wb") as stream:
            stream.write(whole[:start] + b"\xff\xff\xff\xff" + whole[start + 4:])
        self.refuse(path, "the part word/document.xml cannot be unpacked")
        listed = whole.rindex(b"PK\x01\x02")
        with open(path, "wb") as stream:
            stream.write(whole[:listed + 8] + b"\x01" + whole[listed + 9:])
        self.refuse(path, "the part word/_rels/document.xml.rels is encrypted")
        path = self.zip(word_file(p(r("a"))))
        with zipfile.ZipFile(path, "a") as archive, self.assertWarns(UserWarning):
            archive.writestr("word/document.xml", "<other/>")
        self.refuse(path, "the zip holds the part word/document.xml twice")

    def test_memory_steps_and_time(self) -> None:
        right = output([para("p1", "a" * 40_000), told("p1", "deletion", "Ben", "x", before="a")])
        files = word_file(p(r("a" * 40_000) + changed("del", "Ben", '<w:r><w:delText>x</w:delText></w:r>')))
        self.assert_same(files, right)
        for limits, want in (((50_000,), "it needs too much memory"), ((1 << 28, 5_000), "it needs too many steps"), ((1 << 28, 1 << 28, -1.0), "it takes too long")):
            with mock.patch.object(prove, "Budget", lambda limits=limits: package.Budget(*limits)):
                self.assert_not_compared(files, right, want)
        breaks = word_file(p("<w:r><w:br w:type='page'/></w:r>" * 1_000))
        with mock.patch.object(prove, "Budget", lambda: package.Budget(1 << 28, 400_000)):
            self.assert_not_compared(breaks, output([para("p1", "\n" * 500)]), "it needs too many steps")


class Hostile(Case):
    """Each file runs in a process of its own, to measure its memory."""

    def measure(self, files: Files, want: str, blocks: Optional[List[Block]] = None) -> None:
        script = (
            f"import sys, resource; sys.path.insert(0, {HERE!r}); import prove; status = prove.main(sys.argv[1:]); "
            "print('peak', resource.getrusage(resource.RUSAGE_SELF).ru_maxrss * (1 if sys.platform == 'darwin' else 1024) >> 20)"
        )
        report = self.path("a.json", output([para("p1", "a")] if blocks is None else blocks))
        run = subprocess.run([sys.executable, "-B", "-c", script, "--json", report, self.zip(files)], stdout=subprocess.PIPE, stderr=subprocess.STDOUT, universal_newlines=True, timeout=60)
        self.assertLess(int(run.stdout.rsplit("peak ", 1)[1]), 1_024, run.stdout)
        self.assertIn(want, run.stdout)

    def test_files(self) -> None:
        memory = "too large to compare: it needs too much memory"
        mark_start = '<w:bookmarkStart w:id="1" w:name="a"/>'
        cases = {
            "zip bomb": (word_file(p(r("a")), (), {"word/more.xml": "<a>" + " " * (70 << 20) + "</a>"}), "the part word/more.xml is over 64 MiB"),
            "nesting": (word_file("<w:sdt>" * 100_000 + "</w:sdt>" * 100_000), "over 1,000 nested elements"),
            "paragraphs": (word_file("<w:p/>" * 400_000), memory),
            "texts": (word_file(p(f"<w:r>{'<w:t>ab</w:t><w:tab/>' * 500_000}</w:r>")), "p1: the text is different"),
            "line breaks in a text": (word_file(p(f"<w:r><w:t>{chr(10).join('a' * 2_000_000)}</w:t></w:r>")), memory),
            "changes": (word_file(p("".join(changed("del", str(number), "<w:r><w:tab/></w:r>") for number in range(40_000)))), "p1: the text is different"),
            "names": (word_file("".join(f"<x:n{number}/>" for number in range(60_000))), "too many different names"),
            "long names": (word_file(p(r("a")), (), {f"word/{part}.xml": "<r>" + "".join(f"<e {'A' * (7 << 20)}{number}='1'/>" for number in range(4)) + "</r>" for part in range(3)}), "too large to compare: "),
            "one tag": (word_file(f"<w:p {' '.join(f'a{number}=' + chr(39) * 2 for number in range(1_000_000))}/>"), "a tag over 8 MiB"),
            "one long text": (word_file(p(r("\u00e9" * (16 << 20) + "\U0001f600"))), "p1: the text is different"),
            "cells": (word_file(tbl(1, tr("<w:tc/>" * 200_000))), "t1: the table with 1 rows is missing"),
            "marks and tables": (word_file(mark_start * 14_000 + "<w:tbl/>" * 14_000), "t1: the table with 0 rows is missing"),
            "wide cell": (word_file(tbl(1, tr(tc(p(r("a")), '<w:gridSpan w:val="2000000000"/>')))), "t1: the table with 1 rows is missing"),
            "long code": (word_file(p(field("HYPERLINK " + "&quot;a" * 60_000, ""))), "a field code is too long"),
        }
        for name, (files, want) in cases.items():
            with self.subTest(name):
                self.measure(files, want)

    def test_outputs(self) -> None:
        row = f'<w:tr><w:trPr>{changed("ins", "Ana", "")}</w:trPr><w:tc/></w:tr>'
        long = "x" * (30 << 20)
        cases: Dict[str, Tuple[Files, List[Block], str]] = {
            "row changes": (word_file(tbl(1, row * 10_000)), [table("t1", 10_000), *(told("t1", "insertion", str(number)) for number in range(10_000))], "1 different"),
            "text boxes": (word_file(p(r("a"))), [{"type": "text_box", "on": "p1", "text": long}] * 12, "too much memory"),
            "equations": (word_file(p(r("a"))), [{"type": "equation", "on": "p1", "text": long}] * 12, "too much memory"),
            "changes": (word_file(p(r("a"))), [told("p1", "deletion", str(number), long) for number in range(12)], "too much memory"),
        }
        for name, (files, blocks, want) in cases.items():
            with self.subTest(name):
                self.measure(files, want, blocks)


if __name__ == "__main__":
    unittest.main()
