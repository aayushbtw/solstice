# Solstice

Word files often hold tracked changes, comments, hidden text, and author names that senders do not know are still inside. Solstice is a command-line tool that checks `.docx` files from people, programs, or AI agents. It reports where each problem is and how to fix it.

> **Experimental.** Two checks work (`opens` and `leftovers`), and the output may change. Solstice is written in Blood, which is pre-alpha and not meant for production use.

```sh
./solstice check testdata/word/leftovers/comment_no_relationship.docx
```

```text
error word/comments.xml: Comment that nothing refers to, so Word does not show it: "The old price was too high.". Fix: In the XML, remove the w:comment element with w:id "0" from word/comments.xml.
testdata/word/leftovers/comment_no_relationship.docx: 1 problem. Checked: opens, leftovers.
```

## What works

- `opens`: broken zip archive, missing required part, malformed XML, or oversized or deeply nested content.
- `leftovers`: tracked changes, comments, hidden text, and author names.

`leftovers` reads the body, headers, footers, footnotes, endnotes, comments, styles, numbering, and core properties, including unlinked parts. When a file stores the same content twice for older programs, it reads only the first copy. It does not look at embedded files, building blocks, `w:altChunk` imports, hidden table rows, or table styles that hide text. Solstice lists those under `not_checked`.

## Planned

Five more Word checks are tracked in the [issues](https://github.com/aayushbtw/solstice/issues), with test cases in [testdata/README.md](testdata/README.md):

- [Fake headings](https://github.com/aayushbtw/solstice/issues/2): short bold body lines used instead of a heading style.
- [Heading order](https://github.com/aayushbtw/solstice/issues/1): skipped levels and empty headings.
- [Contrast](https://github.com/aayushbtw/solstice/issues/4): text color too close to its background.
- [Broken links](https://github.com/aayushbtw/solstice/issues/3): relationships, images, or bookmarks that point nowhere.
- [Fonts](https://github.com/aayushbtw/solstice/issues/5): named fonts that are not embedded.

Excel, PowerPoint, and PDF come later. Solstice does not edit documents.

## Build and test

Requires Clang 16 or later and Blood 0.0.26 (`package.blood`). See the [Blood repository](https://github.com/anomalyco/blood) to install Blood.

```sh
blood test
blood build solstice.main -o ./solstice
```

## Output and exit statuses

Usage: `./solstice check FILE.docx [--json]`

- `0`: no problems found.
- `1`: problems found.
- `2`: the file could not be read, or the arguments were wrong.

With `--json`, the output has these fields:

- `schema`, `file`, `exit`: format version (`1`), input path, and exit status.
- `checks`: checks that ran. A clean result says nothing about checks not listed here.
- `problems`: items with `check`, `kind`, `detail`, `severity`, `message`, `fix`, and optional `part` and `paragraph`. `severity` is `warning` for author names and `error` for everything else. See [testdata/README.md](testdata/README.md) for kinds and paragraph counting.
- `not_checked`: checks or parts Solstice did not look at (`check`, optional `part`, `reason`). These do not change the exit status.

## License

[MIT](LICENSE)
