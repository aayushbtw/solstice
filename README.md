# Solstice

Solstice is a command-line tool that checks Word documents and says what is wrong with them, whichever program or AI agent made them. Each problem comes with its place in the file and a way to fix it.

> **Experimental.** Two checks work, and the output may still change. Solstice is written in [Blood](https://blood-lang.org), which is pre-alpha and not meant for production use.

## Check a document

```sh
./solstice check testdata/word/leftovers/deletion_in_header.docx
```

```text
error word/header1.xml paragraph 1: Tracked deletion of " draft two". Fix: In Word, accept or reject it on the Review tab. In the XML, accept it by removing the w:del element and its content, or reject it by replacing the w:del element with its content and renaming w:delText to w:t.
testdata/word/leftovers/deletion_in_header.docx: 1 problem. Checked: opens, leftovers.
```

To get the same facts as JSON, add `--json`. The exit status is one of these:

- `0`: no problems found.
- `1`: problems found.
- `2`: the file could not be read, or the arguments were wrong.

## What works now

| Check | Problem it finds |
|---|---|
| `opens` | Broken zip, missing document part, bad XML, content that is too large or nested too deeply |
| `leftovers` | Tracked changes, comments, hidden text, author names |

`leftovers` reads the body, headers, footers, footnotes, endnotes, comments, styles, numbering and core properties. It also reads such parts when nothing in the document links to them. Where a document stores the same content twice for older programs, it reads only the first copy.

The JSON output has these fields:

- `checks` names the checks that ran. A clean result says nothing about a check that is not in this list.
- `problems` lists each problem with its `check`, `kind`, `part`, `paragraph`, `detail`, `severity`, `message` and `fix`. The [test file guide](testdata/README.md) explains the kinds and how paragraphs are counted.
- `severity` is `warning` for author names, which may be there on purpose, and `error` for everything else.
- `not_checked` names a check or a part that Solstice could not look at, with the reason. Embedded files, building blocks, content imported with `w:altChunk`, hidden table rows, and table styles that hide text are listed here. They do not change the exit status.

## Planned

These checks for Word files come next. The [test files](testdata/README.md) already hold right answers for them.

| Check | Problem it finds |
|---|---|
| Fake headings | Short bold body lines used in place of a heading style |
| Heading order | Skipped levels, empty headings |
| Contrast | Text color too close to its background |
| Broken links | Relationships, images or bookmarks that point nowhere |
| Fonts | Fonts that are named but not embedded |

Excel, PowerPoint and PDF come later. Solstice does not edit documents.

## Build

You need Clang 16 or later and Blood 0.0.26, the version pinned in `package.blood`. The [Blood repository](https://github.com/anomalyco/blood) has install steps.

```sh
blood test
blood build solstice.main -o ./solstice
```

## License

[MIT](LICENSE)
