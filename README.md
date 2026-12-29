# Solstice

Solstice is a command-line tool for Office (Word, Excel, PowerPoint) and PDF files. It is built to leave untouched parts of a file byte-identical.

Today, Solstice checks `.docx` files for tracked changes, comments, hidden text, and author names. It reports where each problem is and how to fix it. Solstice cannot edit files yet. Lossless editing of Word, Excel, and PowerPoint files is next.

> **Experimental.** Only the `opens` and `leftovers` checks for `.docx` files work today, and the output may change. Solstice is written in Blood, which is pre-alpha and not meant for production use.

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

## Next: editing

The [Edit Office files](https://github.com/aayushbtw/solstice/milestone/2) milestone covers lossless editing for Word, Excel, and PowerPoint files (see the [roadmap and decisions](https://github.com/aayushbtw/solstice/issues/15) issue for later milestones):

- Lossless package writing and XML byte-span patching ([#8](https://github.com/aayushbtw/solstice/issues/8), [#9](https://github.com/aayushbtw/solstice/issues/9)).
- `edit` command for Word and PowerPoint text replacement and Excel cell and formula updates ([#10](https://github.com/aayushbtw/solstice/issues/10), [#11](https://github.com/aayushbtw/solstice/issues/11), [#12](https://github.com/aayushbtw/solstice/issues/12), [#13](https://github.com/aayushbtw/solstice/issues/13)).
- `diff` command to report structural content dropped between two Office files ([#14](https://github.com/aayushbtw/solstice/issues/14)).
- Verification against real Microsoft Word, Excel, and PowerPoint ([#6](https://github.com/aayushbtw/solstice/issues/6)).

Files that Solstice saves will keep unchanged parts byte for byte, but every zip entry will get the fixed date 1980-01-01, because Blood's `zip` package writes that date.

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
