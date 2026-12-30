# CLI reference

Every command accepts `--json` for machine-readable output. What a command skips is listed under `not_checked`, except what that command's section says is not listed.

## `check`

```sh
./solstice check FILE.docx [--json]
```

Runs two checks on `.docx` files:

- `opens` catches broken zip archives, missing required parts, malformed XML, and oversized or deeply nested content.
- `leftovers` checks for review leftovers, hidden content, and identifying metadata.
  - Solstice catches tracked changes, comments, hidden text, author names, company names, attached template paths, and mail merge source paths across the body, headers, footers, footnotes, endnotes, comments, styles, numbering, building blocks, settings parts, document properties, and the list of people who once made changes or comments, including unlinked parts. Author names include Outlook's `_AuthorEmail` and `_AuthorEmailDisplayName` custom properties. For an embedded Office file, such as the Excel workbook behind a chart, only the names in its document properties are checked, including those two Outlook properties, not its other properties or its content. In any settings part, a link to an attached template is reported as `template_path`, and a link to a mail merge data source or header source is reported as `mail_merge_source`. Both are reported only when the target is more than a bare file name, because it can hold a user or server name. When a file stores the same content twice for older programs, Solstice reports only the first copy.
  - `not_checked` names the part when a later copy of duplicated content holds more tracked changes, comments, or hidden text than the first. It names every embedded file in an `embeddings` folder, because its content is not checked, and says whether its properties were read. Other entries are `w:altChunk` imports, table styles that hide text, building blocks outside a `glossary` folder, and building blocks such as cover pages, whose ordinary text is not reported. `not_checked` also names thumbnail pictures, which can show an older version of the first page, as well as other custom document properties and document variables that have a value. For those properties and variables, Solstice lists up to five names each and never their values. When a settings part has mail merge settings or links, `not_checked` names that part for the unchecked settings, such as the connection, query, and list of recipients. Those settings can repeat the source path or hold a name or password, and Solstice never prints their values.
  - When the file can be read, the last `not_checked` entry is always the same and has no `part`. It says Solstice does not look at anything else in the file. Examples are other document properties such as the title, a template or mail merge source without a folder, field codes, alt text, link addresses, paths of other linked files, pictures, charts, diagrams, embedded files outside an `embeddings` folder, custom XML data, macros, digital signatures, and printer settings. A clean file has this entry and still exits `0`.

Exit codes:

- `0` means no problems were found.
- `1` means problems were found.
- `2` means the file could not be read or the arguments were wrong.

JSON fields:

- `schema`, `file`, `exit`: format version (`1`), input path, and exit status.
- `checks`: checks that ran. A clean result says nothing about checks not listed here.
- `problems`: items with `check`, `kind`, `detail`, `severity`, `message`, `fix`, and optional `part` and `paragraph`. `severity` is `warning` for author names, company names, template paths, and mail merge sources, and `error` for everything else. See [../testdata/README.md](../testdata/README.md) for kinds and paragraph counting.
- `not_checked`: checks or parts Solstice did not look at (`check`, optional `part`, `reason`). These do not change the exit status.

## `read`

```sh
./solstice read FILE [--only PLACE]... [--slide N] [--from PLACE] [--outline] [--limit N] [--json]
```

`read` prints the text, tables, headers, footers, notes, comments, and tracked changes of Word files, the cells, formulas, comments, pictures, text boxes, and lists of Excel files, and the text, tables, notes, comments, and pictures of PowerPoint files. For every format, it reports how much the file holds and names what Solstice did not read.

It accepts `.docx`, `.xlsx`, `.pptx`, and their macro and template kinds, such as `.xlsm` and `.dotx`. Solstice detects the format from the content of `FILE`, not from its name.

Solstice writes its own lines as HTML comments, followed by the text of the file as Markdown:

```markdown
<!-- solstice read plan.docx: Word document, all of p1 to p16 -->
<!-- the file holds: 2 tables -->
<!-- not checked: word/document.xml: w:instrText, 1 time, 4 characters: Solstice prints the name and the stored result of a field, not its whole code. -->
# Harbour plan <!-- p1 -->
See [the summary](#p1) on page 2. <!-- p2, field PAGE "2" -->
<!-- table t1, all 3 rows, merged: B1:C1, A2:A3 -->
| Pier | Plan | |
| --- | --- | --- |
| North | Tides <!-- table t2 --><br> | Paint the rail<br>Check the lamp |
| | Ferry | |
<!-- table t2, all 2 rows -->
| Low | 06:10 |
| --- | --- |
| High | 12:25 |
```

The first line says what is shown, such as `all of p1 to p16`, `Costs!B2:D9 of 2 sheets`, or `none of p1 to p6` when nothing is shown. It names at most 5 places, then says how many more there are. The second line counts what the whole file holds, and is absent when all counts are zero. One `not checked` line then follows for each entry in `not_checked`.

Today, the second line counts tables, footnotes, endnotes, comments, replies, headers, footers, tracked changes, formatting changes, and hidden texts in Word files, formulas, hidden sheets, hidden rows, hidden columns, comments, and replies in Excel files, and tables, slides with notes, comments, replies, and hidden slides in PowerPoint files. Tables in PowerPoint notes count too. What building blocks hold is not counted. A note in an Excel file counts as a comment. Nothing else is counted yet, so an absent count does not mean the file has none of the rest.

For Word files, `read` prints:

- Paragraphs and headings. The heading level comes from the outline level of the paragraph or its styles, and the Title style is level 1.
- Links with their address, or a place in the document such as `#p33`. An address of more than 4,096 bytes is named under `not_checked` instead.
- The stored result of fields, with the field named in the paragraph's comment.
- Tables, with each cell in its own column.
- The labels of lists and numbered headings, such as `2.1` or `(b)`, as `label` in the comment, because Word computes them and they are not text in the file. Solstice computes Arabic, letter, and roman numbers. The lists of the body count on their own. So do those of each header, each footer, all footnotes, and all endnotes.
- List items keep their level. A list item without a label has a bullet, a deleted paragraph mark, or a label that Solstice does not print. In the last case, `not_checked` names the paragraph as `w:p`. Examples are a kind of number that Solstice does not compute, or a list that Word can count in more than one way.
- Tabs, `<br>` for any break, no-break and soft characters, and readings over East Asian text. No-break characters, soft hyphens, and readings are also named in the comment.
- Headers and footers, once each, after the body.
- Footnotes, endnotes, and comments, once each, after the paragraph or table that refers to them.
- Tracked changes, after the notes and comments of their paragraph or table.

Every paragraph outside tables ends with its place, such as `<!-- p1 -->`, including empty paragraphs. A paragraph in a table has its place only in the JSON.

For headers and footers of Word files:

- The comment above the text says which pages it is for, such as `<!-- page header, all pages but the first -->`. A file with several sections names them when they differ, as in `first page of section 2`. A section without a header of its own keeps the one of the section before.
- `not shown` means that Word does not show it, because the first page or even pages are not set to have their own, or because no section uses it (`no section`).
- Places start with the file name of the part, such as `header1.p1` and `header1.t1`.

For footnotes, endnotes, and comments of Word files:

- The marks `[^1]` for footnotes and `[^e1]` for endnotes count through the whole file, so each one is unique. When Word shows other numbers, a remark says how, such as `Word restarts the numbers on each page` or `Word shows i, ii, iii`. A mark that the author typed is the label of the note. When that mark is a symbol without text, the remark is `Word shows a mark of its own`. Such a note takes a number here but not in Word, so the numbers after it can differ.
- A note starts with its mark, as in `[^1]: Measured at low tide. <!-- footnotes.p3 -->`. Every paragraph of the note starts with the same mark. A note that holds only tables starts with a line that has the mark and no place.
- A comment gives the place it is on, its author and date, and the words it is about, as in `<!-- comment on p12 by Ana, 2026-05-02, on "low tide": Which day? -->`. When these words are cut after 200 characters, it says `on text that starts with`. Replies follow their comment, and `resolved` means that the comment is marked as done.
- When several paragraphs refer to one note, it prints after the first. A note or comment that belongs to another one follows that one.
- Notes and comments that nothing refers to print at the end of the file. The note says so. A note also says when its mark is in deleted text.
- The text of a comment is plain. The addresses of its links, its field codes, and its lists and looks, such as headings and readings, are named under `not_checked`.
- A mark without a note is named under `not_checked`. So is text in the same part that is outside every note and comment, and the text of the lines that Word puts between the body and its notes, when they hold any.

For looks of text in Word files that change its meaning:

- Hidden, struck-through, raised, and lowered text, and text in a symbol font, are printed and named in the comment, also when a style or the defaults of the document give that look. An example is `<!-- p3, hidden "key under the mat" -->`. The second line of the output counts the hidden texts.
- Text that is raised or lowered names the word before it, as in `raised "2" after "m"`. A paragraph that is all raised or all lowered is not marked.
- Characters that only a symbol font has are always named, with `unknown` when the file gives no font for them.

For tracked changes in Word files:

- The text reads as if all changes were accepted.
- Each insertion, deletion, and move prints after the notes and comments of its paragraph, or of its table in Markdown and its row in JSON. It gives the author, the date as the file stores it, the words, and the word after it as `before`. An example is `<!-- change in p3 by Pat Example, 2024-05-04T09:30:00Z: deleted "ten" before "nine." -->`. In a table, Markdown also names the cell, such as `change in p6 in t1!B1`.
- A move names the other paragraph at both places, such as `to p11` and `here from p4`, unless the file does not say which paragraphs belong together, such as when one paragraph came from two.
- When the end of a paragraph is deleted, both paragraphs print, and the comment says which ones Word joins.
- A changed row or cell is named by its place, such as `t1!3` or `t1!B3`. A deleted row still prints, and it is empty when its words are deleted too.
- Changes of formatting are counted only in the second line. This count includes changed list numbering, merged cells, and content controls.
- Text that one person inserted and another deleted prints as both.
- Changed content without text, such as a picture, prints without words.

In tables of Word files:

- The comment above a table has its place, such as `t1`, its number of rows, and its merged ranges, such as `A2:A3`. Columns have letters and rows have numbers, as in Excel.
- A table inside a cell is printed after the outer table. The cell names it, as in `<!-- table t2 -->`.
- Table numbers can skip, because tables that are not printed count too, such as those in text boxes.
- Text in a cell that a merged cell covers is printed in its own column.
- When the columns of a row add up to more than 16,384, each cell of that row takes one column.

For Word files, `read` does not read these items yet and names them under `not_checked`:

- The title and description of a table, which are its alt text.
- Building blocks, with their headers and footers.
- Text that a table style hides, strikes, raises, or lowers, or gives a symbol font. It is still printed, and only the styles part is named.
- Pictures, text boxes, symbols, equations, and form fields.
- Field codes, second copies stored for older programs, and any element that Solstice does not know.

Parts that hold no content for a reader are not listed under `not_checked`. Examples are themes, font lists, Word styles, and printer settings. An XML part of that kind is listed when it does hold text. `[Content_Types].xml` and the `.rels` parts, which link the parts of the package, are not listed either.

`characters` counts all text in a part or skipped element, and also any second copy stored for older programs. It leaves out white space that only lays out the XML.

Options:

- `--only PLACE` prints only this place. Give it several times to print several places. They print in the order of the file, each block once.
- `--slide N` is the same as `--only slideN`.
- `--from PLACE` starts at this place. With `--only`, it says where to start in what `--only` chooses.
- `--outline` prints one line for each heading, stretch of text, table, sheet, or slide, with its place and character count. Using it with `--only` or `--slide` exits `2`.
- `--limit N` stops after `N` characters. The default is 20,000, and `0` means no limit.

Exit codes:

- `0` means the file was read, even when the output was cut or `not_checked` has entries.
- `1` means the file does not have a place that you asked for. No blocks print, and `problems` lists the places that the file has.
- `2` means the file could not be read or the arguments were wrong. A text that is not a place is a wrong argument.

Solstice finds some missing places only when it has read the whole file. After a cut, it does not report them yet.

JSON fields:

- `schema`, `file`, `exit`: format version (`1`), input path, and exit status.
- `format`: `word`, `excel`, or `powerpoint` (absent when Solstice cannot detect the format).
- `places`: the paragraphs of the main part of a Word file, such as `["p1:p13"]`, all sheets, such as `["Costs", "'Old prices'"]`, or all slides, such as `["slide1:slide5"]`. Paragraphs in headers, footers, notes, and comments are not among them. It is `[]` when the file has none or could not be read.
- `shown`: the places that were printed, such as `["p1:p212"]`, `["Costs", "'Old prices'!1:40"]`, or `["slide1:slide3"]`. It has an area such as `Costs!A5:F5` when columns are left out. It is `[]` when the file has no blocks.
- `next`: the place for `--from` after a cut, without quotes for a shell. It is `""` when nothing was cut.
- `blocks`: the blocks printed for the file. For Word, each block of text except a table row has `at` and `type` (`paragraph`, `heading`, `list_item`, or `table`), plus `level` for headings and list items, `label` for a computed list label, and `text` when non-empty. A `header` or `footer` block has `pages`, no `at`, and `"shown": false` when Word or Excel does not show it. Its text follows as blocks of their own. Word files can also have `footnote`, `endnote`, `comment`, and `change`. For PowerPoint, each slide is a block with `type` `slide`, `number`, and optional `hidden` and `section`, and text blocks add `list_item` with `level` and `label`. PowerPoint files can also have `table`, `picture`, `equation`, `slide_notes`, and `comment`. For Excel, each sheet is a block with `type` `sheet`, `name`, and optional `range` and `hidden`. Excel files can also have `header`, `footer`, `comment`, `picture`, `text_box`, and the lists below. A text block can also have `links` (`text`, `to`), `fields` (`code`, `text`), `looks` (such as readings over East Asian text), and `"edit": false` when `edit --replace` does not find its text. A block of the type `columns_left_out` has the row in `on` and the place for `--only` in `only`.
  - A paragraph has the places of its footnotes and endnotes in `notes`. A `footnote` or `endnote` has `mark`, `on` with the paragraph or cell that refers to it, and optional `label` and `remark`. The block before a note that holds only tables has no `at` and no `text`.
  - A `table` has `rows` and `columns`, which are counts, and `merged`, a list of ranges, when it has merged cells. Its rows follow as blocks.
  - A row has `at`, such as `t1!2` or `Costs!2`, and `cells`. In Word and PowerPoint files, `cells` has a list of blocks for each column letter, and in Excel files a value. A blank cell is left out. A sheet row without values has `"cells": {}` when a comment or a list belongs to it. In a cell, a paragraph has no `type`, and an inner table is followed by its rows.
  - A `picture` has `on`, `alt`, and `part`. A `text_box` has `on`, and its paragraphs follow. An `equation` has `on`, `part`, and `text`.
  - `slide_notes` has the slide in `on`, and the blocks of the notes follow.
  - A `comment` has `on`, `author`, `date`, `text`, `replies` (`author`, `date`, `text`), and `resolved` when it is done. In a Word file, `about` has the words that it is about, and `"about_cut": true` means that `about` is only the start of the words. A comment in a Word file has `at` when nothing refers to it.
  - A `change` has `on`, `kind` (`insertion`, `deletion`, or `move`), and optional `author`, `date`, `text`, `before`, `paragraph_end`, `joined_with`, `to`, and `from`.
  - A list of a sheet has `on` with the sheet and `items`. Its `type` is `number_formats`, `merged`, `hidden`, `names`, `tables`, or `links`. An item has `range`, such as `B2:B9`, `5:9`, or `C:D`, and optional `name` and `value`. `value` is a number format or the address of a link. A `names` block without `on` belongs to the workbook. Its items have `name` and `value`, and no `range`.
  - With `--outline`, each block is an outline entry with `type` `heading`, `text`, `table`, `sheet`, or `slide`, and `characters`, plus `"characters_over": true` when measuring stopped. `at` can be a range, such as `p3:p19`. Entries can also have `starts_with`, `title` on a slide, or `tables` on a sheet. Table and sheet rows do not follow.
- `holds`: counts of what the whole file holds (`tables`, `footnotes`, `endnotes`, `headers`, `footers`, `tracked_changes`, `formatting_changes`, `formulas`, `slides_with_notes`, `comments`, `replies`, `hidden_texts`, `hidden_sheets`, `hidden_rows`, `hidden_columns`, or `hidden_slides`), or `{}` when those counts are zero. An array or a data table counts as one formula.
- `problems`: same fields as `check`, with the `opens` kinds, `unreadable`, `unknown_format`, or `unknown_place`.
- `not_checked`: items with `part`, `reason`, and optional `element`, `count`, and `characters`.

A row whose shared texts and formulas take more than 64 MiB exits `2` with the kind `too_large`. In a Word file, so does a table that takes more than 64 MiB with its texts, link addresses, field names and inner tables. So does a part of footnotes, endnotes, or comments that takes more than 64 MiB. In an Excel file, so does a sheet whose comments, drawings, and links repeat more than 64 MiB of names and link addresses. So do defined names that repeat more than 64 MiB of sheet names. So does a single block that is over the 64 MiB of one run.

### Places

`read` prints places in this notation, and `--only` and `--from` take it:

| Place | Means |
| --- | --- |
| `p12`, `p12:p40` | A paragraph or a range of paragraphs in the main part of a Word file. |
| `t3`, `t3!5`, `t3!5:20`, `t3!B2`, `t3!A5:D20` | A table, a row, rows, a cell, or a range of cells. |
| `header1`, `header1.p2`, `footnotes.p3` | Another part of a Word file, or a paragraph in it. |
| `slide3`, `slide3:slide7`, `slide3.p5`, `slide3.t1`, `slide3.notes.p1` | Slides, or a paragraph, a table, or a paragraph of the notes of a slide. |
| `Costs`, `Costs!201`, `Costs!201:400`, `Costs!B2`, `'Old prices'!A5:D20` | A sheet, a row, rows, a cell, or a range of cells. |

- A sheet name works with or without its quotes, and in capitals or small letters.
- `--only` prints a block with everything that belongs to it, such as its notes and comments. A paragraph in a table prints with its whole row.
- In an Excel file, a comment, a picture, or a text box belongs to its cell, also when that cell is blank. `--only Costs!C50` prints a comment on C50 even when the data ends at row 9. It also lists the merged cells, links, names, tables, and hidden rows and columns that the cell is in.
- In an Excel file, a cell that is blank and that nothing belongs to is not an error. `--only` then prints only the line of its sheet.
- When every `--only` for a table or sheet names cells, only the columns from the leftmost to the rightmost of these cells print.
- `--from` takes one place, not a range. For a cell, it starts at the row of that cell.
- When `--from` names a paragraph that is not printed, such as one in a text box that Solstice does not read yet, printing starts at the next higher one. In footnotes, endnotes, and comments, this counts only those that print at the end of the file.
- A range can end after the last place of the file. Only its start must exist.

When a table or sheet starts at a later row, its comment and column letters print again. A table in a Word or PowerPoint file also has its first row again as the header. The comment says which rows follow, such as `rows 5 to 20 of 300`.

### The outline

`--outline` lists the parts of a file with their places and sizes:

```markdown
<!-- solstice read survey.docx: Word document, outline of all of p1 to p20 -->
<!-- p1:p2, 49 characters, starts with "Prepared for the board" -->
# Harbour survey <!-- p3:p19, 447 characters -->
## Repairs <!-- p5:p18, 358 characters, label "2.1" -->
<!-- table t1, 4 rows, 2 columns, 86 characters -->
<!-- footer1.p1, 59 characters, starts with "Page 1" -->
```

Each line gives a place for `--only` and the number of characters that `--only PLACE --limit 0` prints in Markdown, without the lines before the blocks. JSON reports the same number. Output with `--json` is larger than that count.

- In Word files, a heading covers its whole section, including lower headings, up to the next heading of the same or a higher level. Sizes of nested lines do not add up. A document title with the Title style counts as level 1, so its range ends at the next level 1 heading.
- In Word files, tables get their own line with row and column counts. Text before the first heading and text after 4,000 characters without a heading each get a line with their first words, at most 80 characters. Headers, footers, and notes that nothing refers to get lines too.
- A Word heading without text counts as ordinary text. Headings in table cells and tables inside tables have no line. A heading over 200 characters prints its first words in the comment instead of as a Markdown heading.
- In Excel files, each sheet line shows its used range, whether it is hidden, and its tables as places. Chart sheets have no line and appear under `not_checked`.
- In PowerPoint files, each slide line shows the title, or the first words when there is no title, and whether the slide is hidden. The character count includes notes and comments. Tables on slides have no line.
- Measuring stops at 64 MiB for one line. That line says `over` before the count.
- `--limit` cuts the outline between lines. Continue with `--from` and `--outline`. Passing `--from` with a place inside a line starts at the next line.

### The limit

The limit counts the characters of the blocks, in Markdown and in JSON. It does not count the lines before them. Solstice cuts only between blocks or between rows of a table. It names a cut in the first line, in the last line, and on stderr, also with `--json`:

```markdown
<!-- cut: Costs!1:212 of 2 sheets are shown. Continue with --from 'Costs!213' -->
```

The text after `Continue with` is quoted for a shell. When it ends with `and the same --only`, give the same `--only` and `--slide` again.

- The formulas, comments, and lists of a sheet count towards the limit. Each output lists only what belongs to the rows and columns that it shows.
- The names of an Excel workbook that print at the end of the file stay in one block. A long list of them can pass the limit.
- A single paragraph, cell, or row of a Word or PowerPoint table that is over the limit prints whole.
- A sheet row that is over the limit prints with the columns that fit, but at least one. A comment below it gives the `--only` that prints the other cells: `<!-- row 5: columns F to Z are not shown. Show them with --only 'Costs!F5:Z5' -->`. `--from` does not reach these cells, so run that `--only` too.
- A row whose number is not above all earlier rows of its sheet stays in one output with the row before it.
- A block without a place of its own stays in one output with the block before it. This holds for each row of a chart, so a long chart can pass the limit.
- One run prints at most 64 MiB, also with `--limit 0`. More than that is a cut too.

### Excel cells

Each worksheet is one table with its real column letters and row numbers. Hidden sheets are printed too:

```markdown
<!-- sheet 'Old prices', A1:D3, hidden -->
| | A | B | D |
| --- | --- | --- | --- |
| 1 | Item | Price | Sold |
| 3 | '007 | 1234.5 | TRUE |
```

- Empty rows and columns are left out. A row without values still counts as shown when a comment or a list belongs to it, but Markdown has no line for it in the table. A cell or row without a reference is counted from the one before it.
- Markdown shows a number with at most 15 significant digits. JSON has the digits of the file.
- In Markdown, text has a `'` in front when `edit --set` would refuse it or read it as another type, and when it starts with `'` or `=`. JSON has the exact text.
- A cell with a formula shows the last stored value. Without one, it shows `<!-- not computed -->`. Empty text is a value and shows as `'`.
- A date prints as `2026-01-05`, a date with a time as `2026-01-05 10:30:00`, a time as `10:30:00`, and a duration as `37:30:00`. A date has a time when its cell format shows only a time or when its number has a fraction.
- Times are rounded to whole seconds. JSON has the exact number of the file in `stored`.
- A date or time prints as its number when Excel has no real date for it, such as a negative number or a day after 9999-12-31. In a workbook that counts days from 1900, so do 0 in a date format and 60 (Excel's false 1900-02-29). In one that counts from 1904, 0 is 1904-01-01 and 60 is a date.
- A number also prints as it is when Solstice cannot tell whether the cell format shows a date. Examples are a format with a condition, or with number digits next to date letters, such as `0 days`. `not_checked` then says when the days count from 1904.
- An error prints as itself, such as `#N/A`. A picture in a cell or another rich value prints as `<!-- rich value -->`, because Excel stores it as an error.
- Text that does not fit the type of its cell prints as it is stored.

After the rows of a sheet, Markdown has one comment with the formulas of the cells that it shows:

```markdown
<!-- formulas: C2:C9 =A2*B2; B10 =SUM(B2:B9); array E12:F13 =A2:B3*2; data table B15:D19 =TABLE(B1,B2) -->
```

- `C2:C9 =A2*B2` is the formula of `C2`, filled over the range, so `C3` has `=A3*B3`. Cells share an entry when they touch and their formulas are filled copies.
- `array` and `data table` name the whole range that one formula gives values to. `edit --set` refuses these cells. `TABLE` lists the row input cell and the column input cell. When the first cell of the range is not shown, the entry has no formula.
- Formulas use the form that `edit --set` takes, without the `_xlfn.` and `_xlpm.` prefixes that Excel stores. `edit --set` still refuses some formulas that a file can hold. `ANCHORARRAY(A1)` stands for `A1#`, and `SINGLE(A1)` stands for `@A1`. JSON has the exact text. In the Markdown comment, an entry with `; ` in its formula has quotes, `-->` prints as `--\>`, and a line break prints as a space.
- In JSON, each cell with a formula is an object such as `{"value": 20, "formula": "=A3*$B3"}` with its own formula worked out. A date, time, duration, error, or rich value keeps its key beside `formula`. Without `value` or another value key, the file holds no result. Each cell of an array or a data table also has `"array": "E12:F13"` or `"data_table": "B15:D19"`. Only the first cell has `formula`. JSON has no separate block for formulas.

### Excel comments, drawings, and lists

What belongs to a sheet besides its cells follows its rows and formulas:

```markdown
<!-- sheet Costs, A1:C3 -->
| | A | B | C |
| --- | --- | --- | --- |
| 1 | Item | Price | Share |
| 2 | Rope | 12.5 | 0.2 |
| 3 | Lamp | 40 | 0.3 |
<!-- page footer, left, all pages -->
Costs
<!-- page footer, right, all pages -->
Page  <!-- field PAGE -->
<!-- comment on Costs!B2 by Mira, 2026-05-01T10:00:00.00, resolved: Is this right? -->
<!-- reply by Mira, 2026-05-02T09:30:00.00: Yes. -->
![a rope](xl/media/image1.png) <!-- picture on Costs!E2 -->
<!-- text box on Costs!E3 -->
Ask first <!-- Costs!E3 -->
<!-- comment on Costs!C50 by Tom Reed: Add the tax here -->
<!-- number formats: B2:B3 0.00" EUR"; C2:C3 0% -->
<!-- merged: A5:C5 -->
<!-- hidden: D:E; 3:3 -->
<!-- names: Rate C2 -->
<!-- tables: Prices A1:C3 -->
<!-- links: A2 https://example.com/rope -->
<!-- names: Tax =0.2 -->
```

In JSON, page headers and footers follow the block of the sheet, and comments, pictures, and text boxes follow their row. The lists come after the rows in both.

Page headers and footers:

- Each of the left, the center, and the right part prints on its own when it has content. The comment above the text names the pages, such as `odd pages` or `all pages but the first`. `not shown` means that Excel does not use it.
- The number, the page count, the date, the time, the file, the folder, the sheet name, and a picture are fields without text: `PAGE`, `PAGES`, `DATE`, `TIME`, `FILE`, `PATH`, `SHEET`, and `PICTURE`. Fonts, sizes, and colours are left out. A font code without its closing quote prints as text.

Comments:

- Notes and threaded comments both print as comments. A thread has its replies below it, the dates that the file gives, and `resolved` when it is done. A note has no date.
- Excel stores each thread again as a note for older programs. That copy prints only when the file does not have the thread.
- A reply whose first comment is not in the file prints as a comment.
- Excel often puts the name of the author at the start of a note, so the name can print twice.

Pictures and text boxes:

- A picture or a text box belongs to the cell under its top left corner. One without a cell belongs to the whole sheet, as in `<!-- text box on Costs -->`, and its paragraphs have the place of the sheet. Groups are opened.
- A picture prints its alt text and its part, or the address of a linked picture. Its title stands in for a missing description.
- Any shape with text prints as a text box. Blank paragraphs are left out. Text that comes from a cell prints as the file stores it.

Lists:

- `number formats` has the format of cells that show a number, a date, or a time, and of formulas without a stored value. It leaves out the General format. A format without a code in the file has the code of the English version of Excel, or a number such as `built-in 27`. A custom format without a code prints as a number such as `unknown 300`. Blank cells and text between two such cells can be inside a range.
- `merged` has merged cells. Text in a cell that a merged cell covers is printed in its own column.
- `hidden` has hidden rows and columns, also those with a height or width of 0. Their cells are printed.
- `names` has the defined names that are one range of the sheet. All other names print at the end of the file with their formula, such as `Tax =0.2`. A name that belongs to one sheet has that sheet in front, such as `Costs!Rate`.
- `tables` has the name and the range of each table.
- `links` has the address of each link, or a place in the file such as `#Costs!B2`. A `HYPERLINK` formula is listed when its address is a plain text. An address of more than 4,096 bytes is named under `not_checked` instead.
- An item that covers several rows is listed with any of its rows, also when `--only` or `--from` asks for rows of it that hold nothing. When the ranges of a sheet would take too long to list, some are listed only at their first row, and `not_checked` says so.

Two things are not printed and not named. The first is the display text that a link stores besides the text of its cell. The second is the column names that a table stores besides its header cells.

### What `not_checked` names in Excel files

In the parts that Solstice reads, `not_checked` names each kind of element that Solstice leaves out, with its count. It names:

- Formulas whose text the file does not hold, cells whose date or time prints as a number, and cells whose place or value is not valid.
- Stored values that can be old when the file asks for a new calculation, such as after `edit --set`.
- Rules for data validation, conditional formats, filters, sparklines, embedded objects, form controls, and scenarios.
- A sheet that hides all rows that do not say otherwise. Its rows are printed, but not listed as hidden.
- Tips of links, links without an address, `HYPERLINK` formulas that work out their address, and number formats of more than 1,024 bytes.
- Comments on defined names and tables, the texts of defined names for the menu, the help, and the status bar, the formulas that a table stores for its columns, and the column names of a table without a header row.
- Comments whose author or cell is not valid, authors without a printed comment, two comments or persons with the same id, the accounts behind mentions, and the addresses of links in comments.
- Charts, diagrams, slicers, timelines, ink, and equations in drawings.
- Links and alt text on shapes, which shapes are hidden, the cell that the text of a shape comes from, bullets and numbers in shapes, and pictures that fill shapes. The text of these shapes is printed.
- Pictures that the file does not have. The part of a printed picture is named too, because Solstice does not read text in pictures.
- Text that is struck through, raised, or lowered inside a cell, a note, or a shape. The text is printed, but not its look. A look that the style of a whole cell gives is not named.
- Shared texts that no printed cell uses, with the number of their characters. They can be left over from deleted cells.
- Reading aids over East Asian text, copies for older programs, and any element that Solstice does not know.

Chart sheets, dialog sheets, and macro sheets are named and not printed. Charts, pivot tables, styles, and VML drawings are parts of their own, and `not_checked` names each part. Excel stores the boxes of notes as VML, and the text of the notes comes from another part. Comments and drawings of a sheet that is not printed are named too. When several sheets have the same comments, drawing, or table part, it prints at the first of them and is named once.

### PowerPoint slides

Each slide starts with a comment. Hidden slides are printed and marked, and the section name appears in the comment:

```markdown
<!-- slide1 -->
# Low tide <!-- slide1.p8 -->
- Close the gate <!-- slide1.p1, label "1." -->
See [the harbour](https://example.com/tide), page 3 <!-- slide1.p2, field slidenum "3" -->
![a boat](ppt/media/image1.png) <!-- picture on slide1 -->
<!-- table slide1.t1, all 2 rows, merged: A1:B1 -->
| Tides | |
| --- | --- |
| Low | 06:10 |
<!-- notes of slide1 -->
Speak slowly. <!-- slide1.notes.p1 -->
<!-- comment on slide1 by Mira Holt, 2026-05-01T10:00:00.000: Is this right? -->
<!-- reply by Tom Reed, 2026-05-02T09:30:00.000: Yes. -->
<!-- slide2, hidden, section "Storage" -->
```

- `slide3` is the third slide in the presentation, the same slide that `edit --slide 3` changes. When the presentation lists a slide twice, its text is printed at the first place, and `not_checked` names the slide.
- The title prints first, then the other shapes in file order, with groups opened. The notes and the comments of the slide follow. Paragraph numbers can be out of order or skip, because every paragraph in the slide XML counts, including paragraphs in tables.
- List items keep their level. Whether a paragraph has a bullet or a number comes from the slide, its layout, its master, or the presentation.
- A number such as `1.`, `b)`, or `(iv)` appears as `label` in the comment, because it is not text in the file. Solstice computes Arabic, letter, and roman numbers, and names other kinds under `not_checked`.
- Links show their address. A link to a slide uses `#slide3`, and an action such as "next slide" uses its `ppaction://` address. An address of more than 4,096 bytes is named under `not_checked` instead.
- Struck-through, raised, and lowered text, and text in a symbol font, are printed and named in the comment, also when a layout or master gives that look. A paragraph that is all raised or all lowered is not marked.
- Empty placeholders are left out. Other empty paragraphs are printed.
- A table prints one row for each row in the file, and its first line names the merged cells. Blank cells are left out in JSON. Text that a merged cell hides is printed in its own column.
- A picture prints its alt text and its part, or the address of a linked picture. Its title stands in for a missing description.
- An equation prints only its text, without its structure, after the paragraph that holds it. In Markdown, one in a table prints after the last row.
- Notes have places of their own, such as `slide3.notes.p1`. The header, footer, date, and page number of a notes page are left out. `not_checked` names text that someone typed there. Notes and comments that several slides share print at the first of these slides.
- A comment prints its author, its date as the file gives it, its text, and its replies. A reply to a reply is in the same list. A reply whose first comment is not in the file prints as a comment.
- `edit --replace` does not search notes, comments, equations, or the text of fields. It finds no text across a field, a `<br>`, an element between two pieces of text that is named under `not_checked`, such as an equation, or the edge of content that the file stores twice.
- In JSON, a paragraph has `"edit": false` when all its text is in fields, or when it has other text that `edit` does not search.

For PowerPoint files, `not_checked` names what Solstice does not print yet:

- Charts, diagrams, and the structure of equations.
- Sound, video, embedded files, controls, and ink. Their part is named with the slides that use it, or the slide names the address or the missing file.
- Pictures that fill shapes, backgrounds, or bullets, and the text in pictures.
- The words or shape that a comment is about, addresses of links in comments, reactions, tasks, comments without an author, and authors without a printed comment.
- Tables inside a paragraph or another table.
- Pictures that only a copy for older programs has, such as the preview of an embedded file.
- Links and alt text on shapes, links that open on mouse over, and tips of links.
- Custom shows, sections without slides, slides that the presentation does not list with their notes and comments, and any element that Solstice does not know.
- Which shapes are hidden. Their text is printed.
- Links without text or without an address, actions of links whose address is printed, and second copies stored for older programs when they have other text.

Text of layouts and masters is named under `not_checked` only when it is outside their placeholders. Placeholder prompts are left out.

## `edit`

```sh
./solstice edit IN -o OUT (--replace OLD NEW | --set KEY VALUE)... [--slide N] [--json]
```

`--replace` is for Word and PowerPoint files, `--set` is for Excel files, and `--slide` is for PowerPoint files. Solstice detects the format from the contents of `IN`, not from its filename. Values after an option are taken verbatim, so a value can be empty or start with `-`. Every argument must be valid UTF-8.

`OUT` cannot be the same file as `IN`. Solstice replaces an existing `OUT` only when every edit succeeds. It refuses digitally signed files because any edit invalidates the signature. Saved files keep unchanged parts byte-identical, except every zip entry gets the fixed date `1980-01-01` from Blood's `zip` package.

Exit codes:

- `0` means every edit succeeded and `OUT` was written.
- `1` means an edit was refused, found nothing, or would have broken the file (`OUT` was not written).
- `2` means `IN` could not be read, `OUT` could not be written, or the arguments were wrong.

JSON fields:

- `schema`, `file`, `out`, `exit`: format version (`1`), input path, output path, and exit status.
- `format`: `word`, `excel`, or `powerpoint` (absent when Solstice cannot detect the format).
- `written`: whether `OUT` was written.
- `edits`: one item per edit in input order with `edit` (`replace` or `set`), `target`, `value`, `count`, and `parts`. Each item of `parts` has a `part` and its `count`, and for PowerPoint the `slide` number. For Excel, `wrote` describes how Solstice parsed the value (such as `number 5` or `date 2026-01-05, stored as 46027`), and is absent when refused.
- `problems`: same fields as `check`, plus optional 1-based `edit`. Unreadable files use the `opens` kinds, `unreadable`, or `unknown_format`. Other kinds are `wrong_option`, `bad_value`, `not_supported`, `signed`, `not_found`, `unknown_slide`, `broken_edit`, `not_writable`, and the Excel kinds below. [When a phrase is not found](#when-a-phrase-is-not-found) explains `not_found`.
- `not_checked`: content Solstice did not search, stored results that may be out of date (`recalculation`), or a new Excel formula that Solstice cannot fully check (`index_of_zero`, `circular_reference`).

### Word (`--replace`)

```sh
./solstice edit testdata/word/fonts/embedded.docx -o out.docx --replace "red gate" "blue gate"
```

Searches the body, headers, footers, footnotes, endnotes, tables, links, content controls, and text boxes. Matching is exact and case-sensitive.

- Only the characters that differ between `OLD` and `NEW` change, keeping surrounding formatting intact. New text takes the formatting of the first replaced character. Inserted text takes the formatting of the character before it, or the character after it at the start of a match.
- A match can cross formatting changes and tracked deletions. It cannot cross a paragraph end, tab, line break, field edge, footnote or endnote mark, picture, symbol, equation, reading aid over East Asian text, or a hyphen that Word stores as an element.
- When a text box is stored twice, Solstice edits both copies and counts it once. A part where only the fallback copy matched is listed in `parts` with a `count` of 0. The edit is refused when no part has a match outside a fallback copy.
- Field results (such as a table of contents) are edited, though Word may recompute them. Deleted tracked text stays in the file, and edits are not recorded as tracked changes.
- `bad_value` means `OLD` or `NEW` contains a tab or line break, or `NEW` contains a character XML does not allow.
- Comments, charts, diagrams, equations, WordArt, non-textbox drawings, field codes, tracked deletions, embedded or imported files, subdocuments, building blocks, and data-bound content controls are not searched and are listed under `not_checked` when present.
- Document properties, alt text, link URLs, and list labels are not searched and are not listed under `not_checked`.

### PowerPoint (`--replace`)

```sh
./solstice edit deck.pptx -o out.pptx --slide 2 --replace "Q1" "Q2"
```

Searches the slides that the presentation lists, in shapes, groups, tables, placeholders, and links. Matching is exact and case-sensitive, and formatting follows the same rule as in Word.

- `--slide N` counts slides from 1 in presentation order, including hidden slides. File names in the archive and a custom first slide number do not matter. Without `--slide`, all listed slides are searched.
- A match can cross formatting changes. It cannot cross a paragraph end, line break, field, or equation. A tab is ordinary text, so `OLD` must have a tab where the file has one.
- An edit that removes all text of a run leaves the empty run in place.
- When content is stored twice, Solstice edits both copies and counts it once. A slide where only the fallback copy matched is listed in `parts` with a `count` of 0. The edit is refused when no slide has a match outside a fallback copy.
- `bad_value` means `OLD` or `NEW` contains a line break, or `NEW` contains a character XML does not allow. `unknown_slide` means the presentation has no slide `N`, or lists one that the file does not hold.
- Fields (such as slide numbers and dates), equations, notes, comments, charts, diagrams, embedded files, controls, and VML drawings are not searched and are listed under `not_checked` when present. Without `--slide`, so are slides the presentation does not list. Layouts and masters are listed when they hold text outside their placeholders.
- Document properties, alt text, link URLs, bullet characters, and placeholder prompts in layouts are not searched and are not listed under `not_checked`.

### When a phrase is not found

When `OLD` has no match in a Word or PowerPoint file, Solstice searches again for text that looks the same. This second search never replaces anything. The exit status stays `1`, and the kind stays `not_found`. The message and the fix give the reason, and `part` names the part that has the text.

- **Other characters.** The file has a no-break space, a no-break hyphen, a soft hyphen, a tab, a line break inside a piece of text, or a different number of spaces where `OLD` does not, or the other way round. The message names the character and its code. The fix gives the text to use, as `$'north\xc2\xa0wall'` for bash or zsh when it has a character that you cannot see. When the text has a line break, or a tab in Word, the fix asks for a shorter phrase, because `OLD` cannot hold those.
- **Marks from `read`.** `OLD` has a `\` or a note mark such as `[^1]` that `read` added. The fix gives the text without it. Leave it out of `NEW` too, because `edit` writes `NEW` as it is.
- **Something in between.** The phrase crosses a tab, line break, note mark, picture, symbol, field, or another element that a match cannot cross. Edit the text on each side on its own. `OLD` may leave a symbol out or have `�` for it.
- **Text that is not searched.** The phrase, or a part of it, is in a PowerPoint field, an equation, or a data-bound content control.

When several places look the same, the message describes one and counts the others. It prefers a place that differs only in its characters.

When the second search finds nothing either, `part` is absent. If `OLD` has a `<br>` or a `\` that `read` could have added, the fix says what it stands for.

### Excel (`--set`)

```sh
./solstice edit plan.xlsx -o new.xlsx --set "'My sheet'!B2" 12.5 --set "'My sheet'!B3" 2026-01-05
```

`KEY` names one cell, such as `Sheet1!B2` or `'It''s'!B2`. The sheet name can be omitted when the workbook has only one sheet. When two edits name the same cell, only the last value is checked and written.

How `VALUE` is stored:

- Empty string clears the cell while keeping its format.
- `TRUE` or `FALSE` is stored as a boolean.
- A plain number such as `-12.5` or `1e6` (up to 15 significant digits) is stored as a number.
- `YYYY-MM-DD` is stored as a date. A General-formatted cell gets a date format. Cells with a non-date format (such as time or percentage) are refused.
- `'` followed by text is stored as literal text without the leading `'` (for example, `'007`).
- Other text is stored as a string, except values that look like ambiguous numbers, dates, times, or errors (`007`, `1,000`, `5%`, `10:30`, `5-Jan-2026`, `nan`, `#N/A`) are refused.
- `=` followed by a formula is stored as a formula.

Write a formula as in the English version of Excel, with commas between arguments. Solstice adds the prefixes that the file format needs, so `=LET(x, 2, x+1)` is stored as `_xlfn.LET(_xlpm.x, 2, _xlpm.x+1)`, and `wrote` shows that text. Solstice refuses:

- Formulas that can give more than one value, such as `=A1:A3*2`, or that use `FILTER`, `UNIQUE`, `SORT`, `TRANSPOSE`, or another function that returns an array. `SUMPRODUCT` and `INDEX` can calculate over a range, also with functions such as `LEN` or `MONTH`, but not with `IF`.
- `INDIRECT` where one value is needed, unless its text is one fixed cell.
- References to other workbooks or to several sheets at once, such as `Data!A1:Main!B2`, the space that intersects ranges, `(A1,B1)`, `A1#`, and `@`. For the current row of a table, write `Table1[[#This Row],[Price]]`.
- Functions from macros or add-ins, cube functions, and any other function that is not in [excel/functions.blood](../excel/functions.blood).
- Defined names that stand for anything but one cell, a range, or a constant number, text, or boolean.

Solstice does not calculate, so it cannot rule out two mistakes. It writes the formula and names its cell under `not_checked`:

- `index_of_zero` means that an `INDEX` has a calculated row or column, and that a 0 there would stand for a whole row or column. Excel would show one value instead. A row or column that is one call of `MATCH`, `XMATCH`, `ROW`, `ROWS`, `COLUMN`, or `COLUMNS` is never 0, so it is not listed. An `INDEX` that is a whole argument of a function such as `SUM` is not listed either, because `SUM` can take a whole row or column.
- `circular_reference` means that the formula reads a cell that holds another formula, so it could depend on itself through other cells. The other formula can be in the workbook already or come from the same command. Solstice does not follow the formulas further, so most cells that are listed are correct. It also lists formulas whose cells depend on a calculation. Examples are `OFFSET`, `INDIRECT`, a range such as `A1:INDEX(A:A,B1)`, and a `SUMIF` whose sum range has another size than its first range.

A formula that names its own cell is refused, and so is an `INDEX` with a fixed 0 where one value is needed.

Excel refusal kinds:

| Kind | Reason |
| --- | --- |
| `bad_reference`, `sheet_needed`, `unknown_sheet`, `not_a_worksheet` | `KEY` does not name one cell of one worksheet, or a formula names a sheet that does not exist. |
| `bad_value` | `VALUE` is ambiguous or cannot be stored by Excel. |
| `number_format` | A date would not display as a date in that cell. |
| `bad_formula`, `unknown_name`, `unknown_function` | Excel could not read the formula, or would show `#NAME?`. |
| `circular_reference` | The formula refers to its own cell. |
| `not_supported` | Solstice does not write that kind of formula yet. |
| `array_formula` | The formula needs an array formula, or the cell is part of one. |
| `shared_formula`, `data_table` | Other cells depend on the formula in that cell. |
| `merged_cell` | The cell is covered by a merged cell. |
| `table_header`, `table_totals`, `pivot_table` | The cell belongs to a table header, totals row, or pivot table. |
| `unsupported_sheet`, `unsupported_part` | A row or cell has no reference or is out of order, or a part is not UTF-8 or UTF-16. `unsupported_part` also means that the calculation chain has to go, but `[Content_Types].xml` or a `.rels` part that names it is UTF-16. |

Solstice does not evaluate formulas yet, so a new formula has no value until Excel or another program calculates the workbook. When a workbook has formulas, it marks the workbook for full recalculation on next open and lists `recalculation` (plus charts and pivot tables) under `not_checked`.

## `build`

```sh
./solstice build IN.json -o OUT.docx [--json]
./solstice build --help
```

Builds a new `.docx` file from a UTF-8 JSON description. `--help` prints the whole format with a complete example and exits `0`, whatever the other arguments are.

`OUT` must end in `.docx` (case-insensitive) and cannot be the same file as `IN` or an existing non-regular file. Solstice replaces an existing `OUT` only after a successful build, and gives `OUT` the read and write permissions of `IN`. You can always read and write `OUT` yourself.

Example description:

```json
{
  "format": "word/1",
  "title": "Harbour survey",
  "subtitle": "North pier, May 2026",
  "language": "en-GB",
  "theme": "clean",
  "footer": {"left": "Harbour survey", "right": ["Page ", {"field": "page_number"}, " of ", {"field": "page_count"}]},
  "content": [
    {"type": "heading", "level": 1, "id": "findings", "text": "Findings"},
    {"type": "paragraph", "text": [
      "The north wall is ",
      {"text": "dry", "bold": true},
      ".",
      {"footnote": "Measured at low tide."},
      " See ",
      {"text": "the standard", "link": "https://example.com"},
      "."
    ]},
    {"type": "table", "header": ["Wall", "Length (m)"], "rows": [["North", "120"], ["East", "85.50"]]}
  ]
}
```

Document fields:

| Field | Required | Value |
| --- | --- | --- |
| `format` | Yes | `"word/1"`. |
| `title` | Yes | Plain string without spans or line breaks. Shown in the Title style when `show_title` is `true` and stored in document properties. |
| `show_title` | No | Boolean. Defaults to `true`. Must be `true` when `subtitle` is set. |
| `subtitle` | No | String or list of spans without line breaks. Shown under the title in the Subtitle style. |
| `language` | Yes | BCP 47 tag for a left-to-right language and script, such as `"en-GB"` or `"de"`, of at most 84 characters. |
| `theme` | No | `"clean"` (default) or `"classic"`. |
| `accent` | No | `#RRGGBB` hex colour with a contrast ratio of at least 4.5 on `#F2F2F2`. |
| `page` | No | Object with optional `size` (`"A4"` default, `"Letter"`), `orientation` (`"portrait"` default, `"landscape"`), and `margins` (`"normal"` default, `"narrow"`, `"wide"`). |
| `header`, `footer` | No | Object with optional `left`, `center`, and `right`. At least one is required. Each is a string or list of strings, spans, and page fields without line breaks, links, or footnotes. Shown on every page, including the title page, in Word's Header and Footer styles. |
| `content` | Yes | Non-empty list of blocks. |

Blocks supported today:

| Block | Fields | Notes |
| --- | --- | --- |
| `heading` | `type`, `level`, `text`, optional `id` | `level` is `1` to `4`. The first heading must be level `1`, and levels cannot skip a step. `text` is a string or list of spans without line breaks, links, or footnotes. `id` is a unique string of letters, digits, `-`, and `_`. Repeated ids are refused. |
| `paragraph` | `type`, `text` | `text` is a string or list of spans and footnotes. Single `\n` line breaks are allowed. Empty lines are refused. |
| `quote` | `type`, `text` | `text` is a string or list of spans and footnotes, with the same rules for line breaks as `paragraph`. To name a source, write it in `text` on a new line after the words. |
| `code` | `type`, `text` | `text` is one plain string. Spaces, tabs, empty lines, and Markdown marks print as written. `\r\n` becomes `\n`. Other control characters are refused. |
| `list` | `type`, `style`, `items`, optional `start` | `style` is `"bullet"` or `"number"`. `start` is `1` to `32767`, for `"number"` lists only, and defaults to `1`. |
| `page_break` | `type` | Starts the next block on a new page. Refused at the start of an empty page, after another `page_break`, or at the end of `content`. `content` may start with one only when the title is shown. |
| `table` | `type`, `header`, `rows`, optional `caption`, optional `columns` | `header` lists one non-empty string or list of spans and footnotes per column. `rows` holds at least one row with as many cells as `header`. Each cell is a string or list of spans and footnotes. Header cells and body cells allow `\n` line breaks. Use `""` for an empty cell, and put numbers in quotes so `95.50` keeps its trailing zero. `caption` is a single-line string or list of spans without links or footnotes, printed above the table and kept with it. |
| `image` | `type`, `path`, `alt`, optional `caption`, optional `width_percent`, optional `align` | `path` names a PNG or JPEG file. `alt` is a non-empty plain string without spans or line breaks that says what the image shows, for people who cannot see it. `caption` is a single-line string or list of spans without links or footnotes, printed below the image and kept with it. `width_percent` is a whole number from `1` to `100`. `align` is `"left"` (default), `"center"`, or `"right"`, and also places the caption. |
| `contents` | `type`, `title`, optional `levels` | Writes a Word table of contents. `title` is a plain non-empty string without spans or line breaks. It prints as written above the entries and is not itself an entry. `levels` is a whole number from `1` to `4`, defaults to `3`, and sets the deepest heading level listed. A second `contents` block is refused, and so is one in a document with no headings. |

Each entry in `items` is a string, a list of strings, spans, and footnotes, or an object with `text` and `items` for an inner list. That object also accepts optional `style` and `start`, and `style` defaults to the style of the list around it. Lists nest up to 3 levels, and each `"number"` list starts again at `1` or at `start`. Single `\n` line breaks are allowed in an item. Empty lines, empty items, and empty lists are refused.

```json
{
  "type": "list",
  "style": "number",
  "items": [
    "Close the gate",
    {"text": "Check the quay", "style": "bullet", "items": [
      ["Lock the ", {"text": "hatch", "bold": true}],
      "Check the seal"
    ]}
  ]
}
```

In a `table`, `columns` holds one object per column with optional `align` (`"left"`, `"center"`, or `"right"`) and `width_percent` (a whole number from `1` to `100`). Set `width_percent` on every column or on none, and make the values add up to `100`. `{}` changes nothing. Without `width_percent`, columns share the text width by their longest line, each at least 1 cm wide. Any column narrower than 1 cm is refused, and the fix states how many columns fit and which `page` settings fit. Word may widen a column whose longest word does not fit. A column aligns right, with its header, when it has at least one filled cell and every filled cell is a number. Numbers can include a sign or parentheses, a currency symbol or three-letter code, a percent sign, and digit groups. `-`, `–`, `—`, and `n/a` count as empty, and a code with a leading zero, such as `0123`, is not a number. Any three capital letters count as a code, so a column of names such as `ISO 9001` needs `align`. `align` overrides automatic alignment. The table fills the text width, the header row repeats on each page, and rows do not split across pages. `accent` colours the top, bottom, and header lines.

```json
{"type": "image", "path": "photos/wall.png", "alt": "Crack across the north wall", "caption": "The north wall in May", "align": "center"}
```

In an `image`, a relative `path` starts at the folder of `IN`, and an absolute path is used as it is. Web addresses, `data:` and `file:` addresses, paths that start with `~/`, and control characters are refused. Solstice tells the kind of an image by its content, not its name, and refuses files that are not PNG or JPEG, damaged images, JPEG files with more than 64 scans or 4,096 segments, and images that rely on a rotation tag in EXIF data or in XMP data. In XMP data, it finds only a `tiff:Orientation` with that prefix, and not in compressed text of a PNG. It also refuses an image that is the same file as `OUT`. An image keeps its shape. Without `width_percent`, its width is its pixels at 96 per inch, reduced to fit the text width and 85% of the text height, and never enlarged. With `width_percent`, its width is that share of the text width, which can enlarge it. A `width_percent` that makes the image taller than 85% of the text height is refused, and the fix gives the largest one that fits. Files with equal content are stored once. One image may have at most 67,108,864 pixels. All images together may have at most 256 MiB, and Solstice refuses a file that is over the rest of that limit before it reads it.

A `contents` block lists every heading in the document down to `levels`, including headings before the block. Each entry keeps its heading's text styles and links to that heading. Word's own TOC Heading and TOC 1 to TOC 4 styles set the appearance. The table has no page numbers until you update it in Word. Click the table, choose **Update Table**, and choose **Update entire table**. The file does not ask Word to update when it opens, because Word would show a prompt.

```json
{"type": "contents", "title": "Contents", "levels": 2}
```

Block kinds and fields not listed here are refused, and so is a field written twice. Names and values are case-sensitive, apart from `language`. There is no line or spacer, because the theme sets the space between blocks.

Where spans are allowed (`subtitle`, `header` and `footer` positions, `heading.text`, `paragraph.text`, `quote.text`, list item `text`, image captions, table captions, header cells, cells, and footnotes), the value accepts a string or a list of strings and span objects. A single span, footnote, or page field also needs `[ ]` around it. The items of a list are joined without spaces, so two plain strings next to each other are refused when they would print as one word, such as `["wet", "wall"]`. Each span requires `text` and accepts optional boolean flags `bold`, `italic`, `strike`, `code`, `superscript`, and `subscript` (set to `true`). A span cannot set both `superscript` and `subscript`. Plain strings with Markdown syntax, such as `**bold**`, `` `code` ``, or `[text](https://example.com)`, are refused, and the fix shows the span. Stars that can mark bold words or be part of the text, as in `f(**a,**b)` or `src/**parts/**`, are refused too, and the fix shows both. So is such a link with spaces around its address or with a title. A Markdown image, such as `![Crack](photos/wall.png)`, is refused too, and the fix shows an `image` block. An `image`, `table`, `list`, `quote`, or `contents` block among text is refused with a fix that shows it as a block of its own in `content`, and so is a `code` block with several lines. A paragraph or item line that starts with a mark such as `- ` or `# ` is refused, also when a bullet mark is indented. So are an item that starts with a typed number such as `1. ` or `1) `, a `quote` line that starts with `> `, and a paragraph, item, or `quote` with a line of three backticks, where the fix shows a `code` block. Write a span object `{"text": "..."}` to print those characters literally. `title`, `alt`, and the `title` of `contents` take no spans, so inline Markdown marks cannot be printed there. Apart from `""` for an empty cell, text cannot be empty, and an empty string in a list is refused. `null`, tabs, control characters, empty lines, and a `\n` at the start or end of text are refused.

In paragraphs, quotes, list items, header cells, cells, and footnotes, a span may also have `link`. Its value is an `http`, `https`, or `mailto` address, or `#id` for a heading before or after it. Other schemes, spaces, badly formed addresses, addresses over 2,083 characters, and links to missing heading ids are refused. When an address can be corrected, the fix shows the corrected address, such as `https://www.example.com` for `www.example.com`. Neighbouring spans with the same link become one link.

In paragraphs, quotes, list items, header cells, and cells, `{"footnote": ...}` is an item in the list at the place of its mark, right after the words it belongs to. It holds a string or a list of strings and spans, with links and single `\n` line breaks, but no footnotes. Text that holds only a footnote is refused. A number with a footnote after it still counts as a number when a table column is aligned. Word numbers the notes. Titles, subtitles, headers, footers, headings, table captions, and image captions take neither links nor footnotes.

In `header` and `footer`, `left`, `center`, and `right` line up with the page margins. When `center` is used with `left` or `right`, each position gets a third of the text width and long text wraps in it. With `left` and `right` only, they share one line. Page fields are items of their own in the list: `{"field": "page_number"}` and `{"field": "page_count"}`. Word fills in the numbers. A field cannot have styles and is refused outside `header` and `footer`. Typed page numbers in a plain string are refused, such as `Page 1 of 3`, `Page X`, `{page}`, `1 / 3`, or a position that holds only a number of one or two digits. The fix shows the same text with fields. Write a span object such as `{"text": "Page 1"}` to print those words literally. Page numbers typed in other languages, such as `Seite 1 von 3`, are not caught.

Exit codes:

- `0` means `OUT` was written.
- `1` means the description had mistakes or the finished file would be too large (`OUT` was not written).
- `2` means `IN` could not be read or parsed as JSON, `IN` was too large or nested too deeply, `OUT` could not be written, the build would have made a broken file, or the arguments were wrong.

JSON fields:

- `schema`, `file`, `output`, `exit`: format version (`1`), input path, output path, and exit status.
- `built`: counts of what was written (`page_size`, `orientation`, `headings`, `paragraphs`, `lists`, `tables`, `quotes`, `code_blocks`, `images`, `links`, `footnotes`, excluding the title, subtitle, headers, and footers). `lists` counts `list` blocks, not inner lists, and `images` counts `image` blocks, not files. `links` includes links in footnotes, not `contents` entries. `built` has no count for `contents`. Absent when nothing was written.
- `problems`: items with `kind`, `at` (path in the description such as `content[0].text`, or `""` for the whole file), optional 1-based `line`, `message`, and `fix`.
- `more_problems`: count of mistakes omitted after the first 1,000 in the order of the file. Absent when all mistakes are listed.
- `help`: the command that prints the format, `solstice build --help`. Absent after a successful build. The text report names it on its last line.
- `not_checked`: items with `check` and `reason`. On a successful build, lists `layout` (Word lays out pages, so page breaks and page count are unknown), `fonts` (names the fonts used and states that none are embedded), `contents` when the document has a `contents` block (the table has no page numbers until you update it in Word), and `links` when the file has a web or mail address (Solstice does not visit them). With images, it also lists `alt_text` (Solstice checks that it is there, not that it fits the picture) and `image_metadata` (images are copied as they are, with any location, camera, or author data inside them).

Problem kinds from reading the description are `not_json`, `unknown_field`, `repeated_field`, `missing_field`, `wrong_type`, `bad_value`, `bad_text`, `markdown`, `heading_order`, `bad_link`, `bad_image`, and `too_large`. `bad_image` means that an image file is missing or cannot be used. Build-only kinds are `unreadable`, `not_writable`, and `broken_build`. `too_large` exits `2` when the description exceeds 16 MiB (above 256 MiB the kind is `unreadable`) or nests deeper than 100 levels, and exits `1` when an image is too large or the finished file would be too large to read back.

## `diff`

```sh
./solstice diff BEFORE AFTER [--json]
```

Compares two `.docx`, `.xlsx`, or `.pptx` files without writing anything. Lists lost shapes, text boxes, charts, pictures, sparklines, conditional formats, data validations, slicers, timelines, chart styles, macros, comments, threaded comments, pivot tables, form controls, printer settings, and any other lost part.

When a file stores the same content twice for older programs, `diff` reads only the first copy. An item replaced by another with the same id or name counts as still present. Text, cell values, formulas, formatting, external links, content controls, item ranges/settings, VML parts, and unlinked parts are not compared and are listed under `not_checked` (with a separate entry for any changed VML part).

Exit codes:

- `0` means nothing was lost.
- `1` means something was lost.
- `2` means a file could not be read, the files are different types, or the arguments were wrong.

JSON fields:

- `schema`, `before`, `after`, `exit`: format version (`1`), input paths, and exit status.
- `lost`: items with `kind`, `part`, and optional `id` and `name`. `kind` is one of `shape`, `text_box`, `chart`, `picture`, `sparkline`, `conditional_format`, `data_validation`, `slicer`, `timeline`, `chart_style`, `macros`, `comment`, `threaded_comment`, `pivot_table`, `form_control`, `printer_settings`, or `part` (where `name` holds the relationship kind).
- `not_checked`: what Solstice did not compare, or why the files could not be compared (`check`, optional `part`, `reason`). A missing calculation chain appears here because Excel rebuilds it.
