# Solstice

Solstice is a command-line tool for Office (Word, Excel, PowerPoint) and PDF files. It is built to leave untouched parts of a file byte-identical.

Today, Solstice checks `.docx` files for tracked changes, comments, hidden text, and author names. It reports where each problem is and how to fix it. The `diff` command lists what was lost between two versions of a Word, Excel, or PowerPoint file. The `edit` command replaces text in `.docx` files and sets cell values in `.xlsx` and `.xlsm` files. It refuses formulas and every edit of a PowerPoint file. Those come next.

> **Experimental.** Only the `opens` and `leftovers` checks and text replacement for `.docx` files, the cell values of Excel files, and `diff` work today, and the output may change. Solstice is written in Blood, which is pre-alpha and not meant for production use.

```sh
./solstice check testdata/word/leftovers/comment_no_relationship.docx
```

```text
error word/comments.xml: Comment that nothing refers to, so Word does not show it: "The old price was too high.". Fix: In the XML, remove the w:comment element with w:id "0" from word/comments.xml.
testdata/word/leftovers/comment_no_relationship.docx: 1 problem. Checked: opens, leftovers.
```

## What works

Solstice runs two checks on `.docx` files:

- `opens`: broken zip archive, missing required part, malformed XML, or oversized or deeply nested content.
- `leftovers`: tracked changes, comments, hidden text, and author names.

`leftovers` reads the body, headers, footers, footnotes, endnotes, comments, styles, numbering, and core properties, including unlinked parts. When a file stores the same content twice for older programs, it reads only the first copy. It does not look at embedded files, building blocks, `w:altChunk` imports, hidden table rows, or table styles that hide text. Solstice lists those under `not_checked`.

Solstice also replaces text in `.docx` files with `edit --replace`:

```sh
./solstice edit testdata/word/fonts/embedded.docx -o out.docx --replace "red gate" "blue gate"
```

`edit --replace` searches the body, headers, footers, footnotes, endnotes, tables, links, content controls, and text boxes. Matching is exact and case-sensitive.

- Only the characters that differ between `OLD` and `NEW` change, so formatting around them stays. New text takes the formatting of the first replaced character. Inserted text takes the formatting of the character before it, or of the character after it at the start of a match.
- A match can cross formatting changes and tracked deletions. It cannot cross a paragraph end, tab, line break, field edge, footnote mark, or picture.
- When a text box is stored twice, Solstice edits both copies and counts it once.
- Solstice edits the result of a field, such as a table of contents, but Word may compute it again. Deleted tracked text stays in the file, and Solstice does not record edits as tracked changes.
- Solstice does not search comments, charts, diagrams, equations, WordArt, text in drawings other than text boxes, field codes, tracked deletions, embedded or imported files, subdocuments, building blocks, or content controls whose text Word loads from another part. It lists those under `not_checked` when the file has them.
- Solstice does not search document properties, alternative text, link addresses, or list labels, and does not list them under `not_checked`.

`diff` compares two `.docx`, `.xlsx`, or `.pptx` files and never writes a file. It lists lost shapes, text boxes, charts, pictures, sparklines, conditional formats, data validations, slicers, timelines, chart styles, macros, comments, threaded comments, pivot tables, form controls, printer settings, and any other lost part. When a file stores the same content twice for older programs, it reads only the first copy. It does not compare text, cell values, formulas, formatting, external links, content controls, the ranges and settings of items still there, VML parts, or parts nothing links to. Solstice names those under `not_checked`, with a separate entry for any changed VML part. An item replaced by another with the same id or name counts as still there.

## Next: editing

The [Edit Office files](https://github.com/aayushbtw/solstice/milestone/2) milestone covers lossless editing for Word, Excel, and PowerPoint files (see the [roadmap and decisions](https://github.com/aayushbtw/solstice/issues/15) issue for later milestones):

- Lossless package writing and XML byte-span patching ([#8](https://github.com/aayushbtw/solstice/issues/8), [#9](https://github.com/aayushbtw/solstice/issues/9)).
- PowerPoint text replacement and Excel formulas for the `edit` command ([#10](https://github.com/aayushbtw/solstice/issues/10), [#12](https://github.com/aayushbtw/solstice/issues/12), [#13](https://github.com/aayushbtw/solstice/issues/13)).
- Verification against real Microsoft Word, Excel, and PowerPoint ([#6](https://github.com/aayushbtw/solstice/issues/6)).

Files that Solstice saves keep unchanged parts byte for byte, but every zip entry gets the fixed date 1980-01-01, because Blood's `zip` package writes that date.

## Build and test

Requires Clang 16 or later and Blood 0.0.26 (`package.blood`). See the [Blood repository](https://github.com/anomalyco/blood) to install Blood.

```sh
blood test
blood build solstice.main -o ./solstice
```

## Output and exit statuses

### `check`

Usage: `./solstice check FILE.docx [--json]`

- `0`: no problems found.
- `1`: problems found.
- `2`: the file could not be read, or the arguments were wrong.

With `--json`, the output has these fields:

- `schema`, `file`, `exit`: format version (`1`), input path, and exit status.
- `checks`: checks that ran. A clean result says nothing about checks not listed here.
- `problems`: items with `check`, `kind`, `detail`, `severity`, `message`, `fix`, and optional `part` and `paragraph`. `severity` is `warning` for author names and `error` for everything else. See [testdata/README.md](testdata/README.md) for kinds and paragraph counting.
- `not_checked`: checks or parts Solstice did not look at (`check`, optional `part`, `reason`). These do not change the exit status.

### `edit`

Usage: `./solstice edit IN -o OUT (--replace OLD NEW | --set KEY VALUE)... [--slide N] [--json]`

`--replace` is for Word and PowerPoint files, `--set` is for Excel files, and `--slide` is for PowerPoint files. Solstice reads the format from the content of IN, not from its name. It takes the words after an option as they are, so a value can be empty or start with `-`. Every word must be valid UTF-8.

OUT cannot be the same file as IN. Solstice replaces an existing OUT only when every edit worked. It refuses a file with a digital signature, because an edit makes the signature invalid.

- `0`: every edit was made and OUT was written.
- `1`: an edit was refused, found nothing, or would have broken the file. OUT was not written.
- `2`: IN could not be read, OUT could not be written, or the arguments were wrong.

With `--json`, the output has these fields:

- `schema`, `file`, `out`, `exit`: format version (`1`), input path, output path, and exit status.
- `format`: `word`, `excel`, or `powerpoint`. It is absent when Solstice cannot tell.
- `written`: whether OUT was written.
- `edits`: one item for each edit, in the order given, with `edit` (`replace` or `set`), `target`, `value`, `count`, and `parts`. `count` is the number of matches or cells, and `parts` lists the `count` for each `part`. For Excel, `wrote` says how Solstice read the value, such as `number 5` or `date 2026-01-05, stored as 46027`. It is absent when an edit was refused.
- `problems`: the same fields as for `check`, with an optional `edit`, the number of the edit counting from 1. A file that cannot be read has the `opens` kinds, `unreadable`, or `unknown_format`. The other kinds are `wrong_option`, `bad_value`, `not_supported`, `signed`, `not_found`, `broken_edit`, and `not_writable`, and the Excel kinds below. For `--replace`, `bad_value` means that OLD or NEW holds a tab or line break, or NEW holds a character that XML does not allow.
- `not_checked`: content that Solstice did not search, or stored results that may be out of date (`recalculation`).

#### Excel cells

```sh
./solstice edit plan.xlsx -o new.xlsx --set "'My sheet'!B2" 12.5 --set "'My sheet'!B3" 2026-01-05
```

KEY is one cell, such as `Sheet1!B2` or `'It''s'!B2`. The sheet name can be left out when the workbook has only one sheet.

VALUE decides what the cell holds:

- An empty value clears the cell and keeps its format.
- `TRUE` or `FALSE` is a boolean.
- A plain number, such as `-12.5` or `1e6`, is a number. It can have up to 15 significant digits.
- `YYYY-MM-DD` is a date. A cell with the General format gets a date format. Solstice refuses a cell with any other format that does not show a date, such as a time or a percentage.
- `'` followed by text is stored as that text, without the `'`. Use it for text such as `'007`.
- Any other value is text. Solstice refuses a value that looks like a number, date, time, or error in another form, such as `007`, `1,000`, `5%`, `10:30`, `5-Jan-2026`, `nan`, and `#N/A`.
- A value that starts with `=` is refused, because Solstice cannot write formulas yet.

When two edits name the same cell, the last one counts.

| Kind | Why Solstice refuses |
| --- | --- |
| `bad_reference`, `sheet_needed`, `unknown_sheet`, `not_a_worksheet` | KEY does not name one cell of one worksheet. |
| `bad_value` | VALUE is not clear, or Excel cannot store it. |
| `number_format` | A date would not show as a date in that cell. |
| `shared_formula`, `array_formula`, `data_table` | Other cells depend on the formula in the cell. |
| `merged_cell` | The cell is hidden by a merged cell. |
| `table_header`, `table_totals`, `pivot_table` | The cell belongs to a table header, a totals row, or a pivot table. |
| `unsupported_sheet`, `unsupported_part` | A row or cell has no reference or is out of order, or a part has an encoding other than UTF-8 or UTF-16. |

Solstice does not calculate formulas. When a workbook has formulas, it tells the next program that opens the file to recalculate all of them. Until then, stored formula results may be out of date. `not_checked` says so, and it also names charts and pivot tables, whose stored values may be out of date.

### `diff`

Usage: `./solstice diff BEFORE AFTER [--json]`

- `0`: nothing lost.
- `1`: something lost.
- `2`: a file could not be read, the two files are not the same type, or the arguments were wrong.

With `--json`, the output has these fields:

- `schema`, `before`, `after`, `exit`: format version (`1`), input paths, and exit status.
- `lost`: items with `kind`, `part`, and optional `id` and `name`. `kind` is one of `shape`, `text_box`, `chart`, `picture`, `sparkline`, `conditional_format`, `data_validation`, `slicer`, `timeline`, `chart_style`, `macros`, `comment`, `threaded_comment`, `pivot_table`, `form_control`, `printer_settings`, or `part`. For `part`, `name` holds the relationship kind.
- `not_checked`: what Solstice did not compare, or why the files could not be compared (`check`, optional `part`, `reason`). A missing calculation chain appears here because Excel rebuilds it.

## License

[MIT](LICENSE)
