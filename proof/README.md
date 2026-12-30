# Proof that `read` loses nothing

`prove.py` reads the XML of a Word file on its own and compares it with the output of `solstice read --json`. It shares no code with Solstice, so both would have to make the same mistake for one to stay hidden. It needs Python 3.9 or later and no other packages.

## Run it

Build `./solstice` first. Then run this command from the root of the repository:

```sh
python3 proof/prove.py FILE_OR_FOLDER...
```

- `--solstice PATH` names another program to check.
- `--limit N` goes to `solstice read`. The script always follows the cuts and joins the pieces.
- `--json FILE.json` compares one Word file with output that you saved before.
- `--not-read-yet FILE` replaces the list in `not_read_yet.txt`.

To test the script itself, run `python3 -m unittest discover -s proof -p 'test_*.py'`.

## Outcomes

Each file has one of four outcomes. The last line counts them.

| Outcome | Meaning |
|---|---|
| same | The output holds everything that the file holds, and nothing else. |
| different | At least one thing is lost, repeated, changed or invented. Each has a line with its place. |
| not compared | The line gives the reason, such as a timeout or a file that only one side can read. |
| refused by both | Neither side can read the file. |

The exit status is `0` when at least one file is the same, none is different and every file was compared. A file that both sides refuse does not change the status. Any other result exits `1`, and wrong arguments exit `2`.

## What counts

- Paragraphs, tables, rows, cells, merged cells, notes, comments, tracked changes, links, pictures and symbols have to be in the output once, at their own place.
- All other text has to be inside an element or a part that `not_checked` names, with the right count and number of characters.
- Only some kinds may be named: what the design always names, paragraphs whose list label is not certain, elements that no standard has, and the lines of `not_read_yet.txt`. An issue that teaches `read` a kind removes its lines.
- An entry without characters can say something about text that is printed, such as `w:ins` or `w:numPr`. It never excuses text that is missing.
- The element of an entry has its usual prefix, or the prefix that the file uses.
- Numbers of characters are code points. White space between elements does not count.

## Where the script accepts more than one answer

- White space at the ends of a `w:t` without `xml:space="preserve"`, and a line break inside a `w:t` as a space
- A page or column break as a line break or as nothing
- The text of an equation in its paragraph or in an `equation` block
- Text between the start of a field and its separator, printed or named as `w:t`
- A move at the paragraph that the text left or at the one it came to
- The texts of two moves by one author in one paragraph, in either order
- A change around an empty paragraph, told or not
- An address of a link with or without the anchor in the target
- An empty paragraph or an empty cell that is left out
- A count of elements with or without nested ones, and with or without the second copy in `mc:Fallback`
- A field whose code is only a name and switches, given in `fields` by that name. Any other code has to be there whole or in `not_checked`.
- The address of a field link over several paragraphs in `links` of one of them, or its code in `not_checked`
- A link without text that is left out
- A break or tab inside a field code, left out or named
- A link to a bookmark that the file does not have, as plain text, when `w:hyperlink` or its field code is named
- Parts that hold no content, such as settings, named or not
- Only the start of the words in `about`, when `about_cut` is true
- After a cut, the last `header`, `footer` or `text_box` line once more
- A deleted or inserted row told by a change on a paragraph in that row

## What the script does not check

- Whether a block is a heading, a list item or a paragraph, also in a note, heading levels, list labels, the numbers of note marks, `remark`, `pages`, `shown` and `resolved`
- The number of `header` and `footer` lines, and the order of WordArt blocks
- Attributes that no standard has
- Places in `places` besides those of the main part, and a report without `places`
- The exact count of `w:p`, `w:r`, `w:rFonts`, `w:numPr`, `w:hyperlink` and `w:style` in `not_checked`. It cannot be more than the file has.
- Names of content controls, items of drop-down lists, the state of check boxes, and tips of links
- Titles and alt text of shapes that are not pictures, pictures that only the second copy has, and pictures, links, readings, WordArt, symbols and tables in comments
- Links on pictures and shapes, the place in a document that `w:docLocation` names, and picture fills
- Alt text of deleted pictures, the font of deleted symbols, symbols that only the second copy has, and symbols inside readings
- Whether text is struck, raised or hidden. A look of these kinds only has to name words of its paragraph.
- The order of `fields` in a paragraph, of links with different texts, and of the replies to a comment
- Switches of a field that `fields` tells, and its text, which only has to be in the paragraph
- An inserted paragraph mark, the words of an insertion that someone else deleted again, and changes of the formatting of tables and sections
- The date of a change of formatting, how often a change without words is there, and which of two changes by one author has which date or `before`
- Whether `joined_with`, `to` and `from` of a change name the right paragraph. They have to name one of the file, and `joined_with` a later one of the same part.
- Entries of `holds` other than `tables`, `footnotes`, `endnotes`, `comments` and `replies`. One for formatting changes excuses them when it is over 0.
- Addresses in relationships that no element of the text uses, such as the template of a document
- Charts and diagrams. A file with such a block is "not compared" until #67.
- Text in document properties, custom data and copies of diagrams. The script prints how much it set aside.
