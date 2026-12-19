# ListLineBreaks for InDesign

Lists line breaks that sit inside sentences, so you can fix them before an InDesign file goes to translation. The script only reads the document. It writes a CSV report and shows a summary.

## What it lists

| Check | GREP | Listed in the CSV |
|---|---|---|
| Forced line break inside a sentence (Latin) | `(?<=[[:lower:],;])\n(?=[[:lower:]])` | yes |
| Paragraph return inside a sentence (Latin) | `(?<=[[:lower:],;])\r(?=[[:lower:]])` | yes |
| Forced line break after Japanese text | `(?<=[\x{3040}-\x{30FF}\x{4E00}-\x{9FFF}])\n` | yes |
| Paragraph return after Japanese text, no full stop | `(?<=[\x{3040}-\x{30FF}\x{4E00}-\x{9FFF}])\r` | yes |
| Any forced line break | `\n` | count only |
| Discretionary line break | `~k` | count only |

Each row has the page name (`overset` or `pasteboard` when the text is not on a page) and up to 40 characters on each side of the break.

The search includes footnotes, table cells, locked objects and layers, locked stories, hidden layers, parent pages, overset text and the pasteboard. When the script ends, it tries to restore your include options, the Find what text and Find Format, and tells you if something did not come back. A paragraph or character style in Find Format is the exception it cannot check: InDesign gives it back only by name, so a style inside a style group can come back as another style with the same name, and your next Find/Change would search for that style. If a style is set there, the script warns you before it starts.

The patterns are guesses. The Latin checks skip a break before a capital letter or a number, so they miss a break before a proper noun. They can match a break you wanted, for example in a list that continues in lowercase. The Japanese checks also match address lines and paragraphs that end without a full stop. The summary counts every forced line break, so missed forced breaks show up there. Paragraph returns the patterns miss are not counted; search for `\r` alone to check them. Read the list before you change anything.

The CSV is UTF-8 with a BOM, so Excel opens it with the right characters. If a report with the same name exists, the script adds -2, -3 and so on instead of overwriting it. A cell that starts with `=`, `+`, `-` or `@` gets a leading apostrophe so a spreadsheet does not read it as a formula. If the document came from someone else, import the CSV as text instead of opening it directly.

It works on the active document only, not on a book. On a long document the six searches can take a while. If the text around a break cannot be read, that cell is left blank. If the report cannot be saved, or saving stops partway, the summary says so.

## Use

1. Copy `ListLineBreaks.jsx` to the Scripts panel's User folder (Scripts panel menu > Reveal in Explorer).
2. Open the document and double-click the script in the Scripts panel.
3. The CSV is saved next to the document (on the desktop if the document has not been saved).

## Tested

InDesign 2027 (22.0) on Windows, with a test document that has a forced line break on a page, in a footnote, in a table cell, in a locked frame, on a hidden layer, on a parent page, in overset text and on the pasteboard. The test also checks that the document is not changed and that the five include options, the Find what text, a point size (13 pt) and a font style (Bold) in Find Format are put back. With a grouped paragraph style in Find Format and No as the answer, nothing is searched or changed. The test also checks that an existing report is not overwritten, and that the settings are put back and no report is written when a search fails. Not tested: locked layers (only a locked frame), InCopy stories, macOS, older versions, large documents.

## Running the tests

The tests need InDesign 2027 on Windows and Python with pywin32 (`pip install pywin32`).

- `python test/harness.py` creates a hidden test document, runs the script on it three times (a normal run, a run with a search that fails on purpose, and a run with a grouped paragraph style in Find Format where the warning is answered No), prints the results, and closes the document without saving. It writes its CSV files to `test/out/`. It stops before it starts if a paragraph or character style is set in your Find Format, because it could not put that back exactly.
- `python test/probe_style.py` shows that a paragraph style in Find Format comes back only by name.
- `python test/list_docs.py` lists open documents. With `--close` it closes only the hidden test document if a test was interrupted.

## License

MIT
