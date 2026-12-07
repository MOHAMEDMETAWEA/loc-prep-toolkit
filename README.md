# loc-prep-toolkit

An Excel VBA toolkit for the boring half of localization prep: finding the strings that still need work, handing them to a translator as a clean UTF-8 CSV, and getting the finished translations back into the sheet without losing rows.

Built for the workflow in a localization support / localization engineering role: one worksheet of source strings in, one checked worksheet and one translator file out.

## What it does

1. **Scan** the `Strings` sheet and give every row a status:

   | Status | Meaning |
   | --- | --- |
   | `OK` | has a target that passes the checks |
   | `EMPTY_TARGET` | not translated yet |
   | `SAME_AS_SOURCE` | target is identical to the source, so probably not translated |
   | `PLACEHOLDER_MISMATCH` | `{0}`, `%s`, `%d` or an inline tag such as `<b>` differs between source and target |
   | `WHITESPACE_MISMATCH` | leading or trailing space does not match the source |
   | `MISSING_SOURCE` | source cell is empty |
   | `MISSING_ID` | ID cell is empty, so the row cannot be matched back |
   | `DUPLICATE_ID` | the same ID appears twice |

2. **Export** every row that still needs work to a UTF-8 CSV (`ID, Source, Target, Issue, Context, Row`) for the translator.
3. **Import** the finished CSV back, matched on `ID`, and fill the `Target` column. Rows with an unknown ID, an empty target, or no change are counted and skipped instead of overwriting anything.
4. **Report**: a `LocPrep_Report` sheet with the counts per status and a line per problem row, plus an import summary after each import.

The sheet is backed up to a timestamped copy before an import writes to it.

## Files

| File | What is in it |
| --- | --- |
| `modLocPrep.bas` | The three entry points (`CreateSampleSheet`, `ScanAndExport`, `ImportTranslations`), the scanner, the export builder and the report writers |
| `modCsv.bas` | CSV escaping and parsing (quotes, commas, line breaks inside fields), UTF-8 read/write through ADODB |
| `modSelfTest.bas` | `RunSelfTests`: checks on the string logic, no workbook data needed |
| `sample_translations.csv` | A finished translation file for the demo sheet, including one ID that is deliberately not on the sheet |

## Sheet layout

The `Strings` sheet, row 1 = headers:

| A | B | C | D | E |
| --- | --- | --- | --- | --- |
| ID | Context | Source | Target | Issue |

`Context` and `Issue` are optional as input; `Issue` is written by the macro. If your sheet is laid out differently, change the `COL_*` constants at the top of `modLocPrep.bas`.

## How to run it

1. Open a workbook in Excel on Windows and press `Alt+F11`.
2. **File > Import File...** and import `modLocPrep.bas`, `modCsv.bas`, `modSelfTest.bas` (in that order, so the calls resolve).
3. Run `RunSelfTests` first if you want a quick check: it should report 20 self checks passed.
4. Run `CreateSampleSheet` to build a demo `Strings` sheet with a realistic mix of clean and broken rows.
5. Run `ScanAndExport`, choose where to save the CSV, then look at the new `LocPrep_Report` sheet.
6. Edit the CSV (or import `sample_translations.csv` as it is) and run `ImportTranslations`.
7. Run `ScanAndExport` again to see the counts change.

Put `ScanAndExport` on a button on the sheet if you use it often: **Developer > Insert > Button**, then assign the macro.

## Notes on the details

- **UTF-8 with a BOM.** The export is written as UTF-8 with a byte order mark on purpose: Excel only detects UTF-8 in a `.csv` when the BOM is there, so a translator who double-clicks the file sees Vietnamese or Arabic text instead of mojibake. CAT tools accept the BOM too.
- **CSV parsing is done in the macro, not by Excel.** Translators' exports contain commas inside strings, quotes inside strings, and line breaks inside strings; all three are handled.
- **Placeholder check** compares the *set and the count* of tokens, not their order, so `{0} of {1}` and `{1} of {0}` count as a match but a translation that drops `{0}` is flagged. `50%` is not treated as a placeholder; `%s` and `%d` are. `<b>` is treated as a tag; `a < b` is not.
- **Duplicate IDs** are flagged on the sheet but only the first occurrence is used on import, so a translation can never land on two rows.

## What it does not do

- It is not a CAT tool. No translation memory, no glossary, no TMX/XLIFF, no machine translation, no API calls. It moves strings in and out of Excel and checks them.
- It does not translate anything or talk to any service; it is offline.
- It handles one worksheet layout per workbook (the constants at the top of `modLocPrep.bas`).
- Windows Excel only: it uses ADODB for UTF-8 and `Scripting.Dictionary` for the ID lookup. Both ship with Windows; no VBA reference has to be added because everything is late bound.
- No progress bar and no undo beyond the automatic backup sheet. A 50,000-row sheet will take a few seconds.

## Status

First release. The string logic (CSV escaping and parsing, placeholder signatures, trimming) is covered by `RunSelfTests`. The sheet flows are written for Excel 2016+ on Windows and have not yet been run against a live project workbook, so treat them as beta and expect small fixes.

MIT licensed.
