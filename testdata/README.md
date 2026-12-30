# Test Word files

These are small, made-up Word files with known right answers. Use them to test a Solstice check or to compare other tools. All text, names, and fonts in them are invented.

Each file is `word/<check>/<name>.docx`, and its right answer is `<name>.expected.json` beside it. Some files are traps: they look wrong but have no problems. The files in `word/read` are for `read`.

## Expected answers

```json
{
	"schema": 1,
	"why": "The body is clean and the tracked deletion is in the page header.",
	"exit": 1,
	"problems": [
		{
			"check": "leftovers",
			"kind": "tracked_deletion",
			"part": "word/header1.xml",
			"paragraph": 1,
			"detail": " draft two"
		}
	]
}
```

- `why` says what makes the file tricky.
- `exit` is `0` for a clean file, `1` for a file with problems, and `2` for a file that cannot be read.
- `problems` lists every problem in the file, for all checks and not only for the check that names the folder. The order has no meaning.
- `part` is the path inside the zip. For a name in the properties of an embedded file, it is the path of that file. It is absent for `bad_zip`.
- `paragraph` counts every `w:p` element in the part from 1, in document order, including those in tables. It is absent when the problem is not in a paragraph, and for a comment that nothing refers to.
- `mc:AlternateContent` stores one text box twice, in `mc:Choice` and in `mc:Fallback`. A problem in it is listed once, at its place in the `mc:Choice` copy. `paragraph` still counts every `w:p` element, including those in `mc:Fallback`.
- `detail` is the text, name, or target at fault, with its spaces kept. It is empty for `empty_heading` and for every kind under `opens`.

## Kinds

| Check | Kind | Counted once per | `detail` |
|---|---|---|---|
| `leftovers` | `tracked_insertion` | `w:ins`, `w:cellIns` or `w:customXmlInsRangeStart` element | Inserted text |
| `leftovers` | `tracked_deletion` | `w:del`, `w:cellDel` or `w:customXmlDelRangeStart` element | Deleted text |
| `leftovers` | `tracked_move` | Move, at the paragraph the text left | Moved text |
| `leftovers` | `tracked_formatting` | `w:rPrChange`, `w:pPrChange` or other `w:...Change` element, or `w:cellMerge` | Text of the run or paragraph, or empty for other elements |
| `leftovers` | `comment` | `w:comment` element, at the paragraph that refers to it, or in the comments part if none does | Comment text |
| `leftovers` | `hidden_text` | Hidden run that has text | Text of the run |
| `leftovers` | `author_name` | Filled-in `dc:creator`, `cp:lastModifiedBy`, `Manager`, `_AuthorEmail`, or `_AuthorEmailDisplayName` property of the document or an embedded Office file, or name in the people part that no tracked change or comment still has | Name or email |
| `leftovers` | `company_name` | Filled-in `Company` property of the document or an embedded Office file | Name |
| `leftovers` | `template_path` | Link from a settings part to a template that is more than a bare file name | Target as written |
| `leftovers` | `mail_merge_source` | Distinct target in each settings part for a mail merge data source or header source that is more than a bare file name | Target as written |
| `opens` | `bad_zip` | File | Empty |
| `opens` | `missing_part` | File | Empty |
| `opens` | `bad_xml` | File | Empty |
| `opens` | `too_large` | File | Empty |
| `opens` | `too_deep` | File | Empty |
| `fake_headings` | `fake_heading` | Short paragraph with all its text in bold and no heading style | Text of the paragraph |
| `heading_order` | `skipped_level` | Heading more than one level below the heading before it | Text of the heading |
| `heading_order` | `empty_heading` | Heading with no text or only spaces | Empty |
| `contrast` | `low_contrast` | Run that has text | Text of the run |
| `broken_links` | `missing_relationship` | Element that uses an undefined relationship id | Relationship id |
| `broken_links` | `missing_target` | Element that uses a relationship to an absent part | Target as written |
| `broken_links` | `missing_bookmark` | Link to an absent bookmark | Bookmark name |
| `fonts` | `font_not_embedded` | Font name in each part, at the first `w:rFonts` that names it | Font name |

- A tracked change to a paragraph mark, a table row, a table cell or a content control holds no text, so its `detail` is empty.
- The name on a tracked change or comment belongs to that change or comment. It is not also an `author_name` problem, even when the people part lists it. `Author` in the people part is not a name, because Word writes it when it removes one.
- A file that cannot be read has one problem and no others.
- Contrast answers do not depend on an exact limit. Each problem is below 2:1, and all other text is above 7:1.
- The page is white. Automatic color is black on a light background and white on a dark one.
- A link to `_top` needs no bookmark, because Word defines that name.
- Some programs can open the `too_large` and `too_deep` files. They have 80 MB of XML in one part and 100,000 nested elements, far more than a real document. A tool should refuse them, but these files do not set the exact limit.
- No file covers a common system font that is not embedded. That answer is not decided yet.

## Change the files

The cases are a table in [`src/testdata/generate.blood`](../src/testdata/generate.blood). Do not edit the files in `word` by hand.

1. Edit the table.
2. Run this command from the root of the repository:

	```sh
	blood run solstice.testdata.main
	```

3. Run `blood test`. It fails if a file in `word` is missing, changed, or not in the table.

## Prove `read` on a folder of files

[`proof/`](../proof/README.md) compares the JSON of `solstice read` with the XML of each Word file. Run it from the root of the repository, on these files or on any folder:

```sh
blood build solstice.main -o ./solstice
python3 proof/prove.py testdata/word
```

## Built files

`build` holds one description per file, `<name>.json`, and the `<name>.docx` that `solstice build` makes from it. Both must have the same name. To add or change one, edit the `.json` file and run the command above. `blood test` fails if a `.docx` is missing or differs from what `build` makes, or if it does not pass every file check.
