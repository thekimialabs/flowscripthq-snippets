# Snippets — Apps Script: Split a Google Sheet Into Multiple Sheets by Column Value

Tutorial: https://flowscripthq.blogspot.com/2026/12/apps-script-split-google-sheet-into.html

The full script is in [Code.gs](Code.gs). It groups rows by one column (for example Region) and writes one tab per distinct value, header included.

## Setup

1. Source tab named `Data` (or change `SOURCE_SHEET`), headers in row 1, split column header `Region` (or change `SPLIT_COLUMN_HEADER`).
2. **Extensions > Apps Script**, delete the placeholder, paste [Code.gs](Code.gs), save, run `splitSheetByColumn`, authorise.
3. The `@OnlyCurrentDoc` comment limits authorisation to this spreadsheet. Removing it makes Google ask for access to all spreadsheets.

## Behaviour to know

- Reruns rebuild the tabs the script created; rows never duplicate and moved/deleted rows do not remain.
- The script refuses to overwrite any tab it did not create, even an empty one. Rename that tab or set `TAB_PREFIX`.
- Blank split values group under a `(blank)` tab. Values are trimmed and compared case-insensitively, so `North` and `north` share a tab.
- Tab names are cleaned (`/` and other invalid characters become `-`, 100 character cap) and collisions get a numbered suffix.
- Values are copied, not formulas. Number formats are copied, and text starting with `=`, `+`, `-` or `@` is escaped so it cannot become a live formula.
- Set `DELETE_STALE_TABS = true` to delete script-made tabs whose value has disappeared.
- Live alternative without a script: `=FILTER(Data!A2:D, Data!C2:C = "North")` in A2 under a typed header, or `=QUERY(Data!A1:D, "select * where C = 'North'", 1)` in A1.

Tested live 21 December 2026: 6 source rows across 4 values produced North (3 rows), South (1), (blank) (1) and North-East (1); a rerun was identical.
