# Solstice

Solstice is a command-line tool that will check office documents and say what is wrong with them, whichever program or AI agent made them.

> **Experimental.** Solstice has no working checks yet. It is written in [Blood](https://blood-lang.org), which is pre-alpha and not meant for production use.

## Planned

Word files come first:

| Check | Problem it finds |
|---|---|
| Opens | Broken zip, missing parts, bad XML |
| Leftovers | Tracked changes, comments, hidden text, author names |
| Fake headings | Short bold body lines used in place of a heading style |
| Heading order | Skipped levels, empty headings |
| Contrast | Text color too close to its background |
| Broken links | Relationships, images or bookmarks that point nowhere |
| Fonts | Fonts that are named but not embedded |

Excel, PowerPoint and PDF come later. Solstice does not edit documents.

[Test Word files](testdata/README.md) with known right answers are ready for each planned check.

`solstice check FILE` will exit with one of these statuses:

- `0`: no problems found.
- `1`: problems found.
- `2`: the check could not run. Until the first check exists, every run ends this way.

## Build

You need Clang 16 or later and Blood 0.0.26, the version pinned in `package.blood`. The [Blood repository](https://github.com/anomalyco/blood) has install steps.

```sh
blood test
blood build solstice.main -o ./solstice
```

## License

[MIT](LICENSE)
