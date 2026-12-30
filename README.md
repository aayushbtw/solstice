# Solstice

A CLI for creating, reading, editing, and checking Word, Excel, PowerPoint, and PDF files from an AI agent sandbox.

If you build an agent that needs to make or edit Office docs, you usually end up writing a pile of custom Python scripts around `python-docx`, `openpyxl`, `python-pptx`, and PDF libraries, plus glue code to keep them from breaking existing files. Solstice is meant to replace that with one binary you can drop into the sandbox.

> Early experimental. Building `.docx` files from headings, paragraphs, lists, tables, and images, reading Word text and tables, Excel sheets, and PowerPoint files, editing Word and PowerPoint text, setting Excel cell values and formulas, `diff`, and `check` on `.docx` files work right now, and the CLI output may still change. Written in Blood, which is pre-alpha and not for production use.

## What works right now

- `build` creates new `.docx` files from a JSON description with headings, paragraphs, lists, tables, quotes, code blocks, images, tables of contents, inline text styles, themes, headers and footers with page numbers, page breaks, and links and footnotes in paragraphs, quotes, lists, and tables.
- `read` prints the text, list labels, tables, headers, footers, notes, and comments of Word files, the cells, formulas, comments, pictures, text boxes, links, names, number formats, and merged and hidden ranges of Excel files, and the text, tables, notes, comments, and pictures of PowerPoint files, or an outline with `--outline`, as Markdown or JSON, and names what it leaves out.
- `edit` replaces text in `.docx`, `.pptx`, and `.pptm` files while keeping surrounding formatting and untouched parts intact, and sets cell values (text, numbers, booleans, dates, blanks) and formulas in `.xlsx` and `.xlsm` files.
- `diff` compares two `.docx`, `.xlsx`, or `.pptx` files and lists any shapes, charts, pictures, comments, macros, pivot tables, or other parts that got dropped.
- `check` inspects `.docx` files for broken archives or XML (`opens`) and leftover tracked changes, comments, hidden text, and author names (`leftovers`).

```sh
./solstice build testdata/build/spans.json -o out.docx
./solstice edit report.docx -o out.docx --replace "old title" "new title"
./solstice edit deck.pptx -o out.pptx --slide 2 --replace "Q1" "Q2"
./solstice edit plan.xlsx -o out.xlsx --set "Sheet1!B2" 12.5 --set "Sheet1!B3" 2026-01-05 --set "Sheet1!B4" "=SUM(B1:B2)"
./solstice diff before.xlsx after.xlsx
./solstice check testdata/word/leftovers/comment_no_relationship.docx
```

All commands accept `--json` and exit `0` when clean or done, `1` when problems are found or an edit is refused, and `2` on unreadable files or bad arguments. See [docs/cli.md](docs/cli.md) for the full flag, JSON, and edge-case reference, and [testdata/README.md](testdata/README.md) for the test corpus.

### Creating Word files

`solstice build --help` prints the whole description format with a complete example, so an agent needs nothing else to write a document. `build` leaves out merged cells, blocks inside a cell or list item, pages of different sizes in one file, text boxes, charts, equations, comments, tracked changes, existing `.docx` templates, and right-to-left languages.

After each build, `not_checked` lists what to check yourself: the page layout, the fonts, and, if the document has them, table of contents page numbers, web and mail links, alt texts, and data inside the images such as their location. Solstice names fonts and does not embed them.

## What comes next

- Open edited files in real Word, Excel, and PowerPoint to confirm that no repair prompt appears ([edit milestone](https://github.com/aayushbtw/solstice/milestone/2)).
- A check of built files in real Word, followed by `build` for Excel workbooks, PowerPoint decks, and PDFs ([word build milestone](https://github.com/aayushbtw/solstice/milestone/3)).
- `read` for the charts and diagrams of PowerPoint and Excel files, and for PDF files.
- PDF pages, forms, checks, and direct rendering.

The full plan is in the [roadmap](https://github.com/aayushbtw/solstice/issues/15).

## Build and test

Needs Clang 16 or later and Blood 0.0.26 (`package.blood`). See the [Blood repo](https://github.com/anomalyco/blood) to install Blood.

```sh
blood test
blood build solstice.main -o ./solstice
```

## License

[MIT](LICENSE)
