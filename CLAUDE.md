# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

A single self-contained script, `make_compound_report.py`, that turns an AK-Score2/AK-Dock docking
+ ADME results table (`.xlsx` or tab-separated `.tsv`/`.txt`) into a standalone, filterable HTML
compound report: a sortable data table, a 2D structure grid (rendered via RDKit), and a filter
panel — all in one file with no external dependencies (no CDN, no server).

It was originally built for the FLT3 project's `GNSS_DOCK` docking-output tables (see
`.../006_FLT3_Prof.Shin/001_Type_II/New_Designs/GNSS_DOCK/`), but is column-name-driven and
auto-detects structure, so it works on any AK-Dock/ADME-style table, not just that one project's
files.

## Usage

```bash
python3 make_compound_report.py <input.xlsx|.tsv> [output.html]
```

Output defaults to the input's basename + `.html` next to the input file.

## How column handling works

- **SMILES column**: first case-insensitive match of `CANON_SMILES`, `SMILES`, `canonical_smiles`,
  `smiles` (`SMILES_COL_CANDIDATES`). Errors out if none found.
- **ID column** (used for search/labels/grid captions): first match of `TID`, `UID`, `CMPD_ID`,
  `INCHIKEY`, `Name`, `ID` (`ID_COL_CANDIDATES`); falls back to a generated row-index column
  (`ROW`) if none match.
- **Score column** (shown under each structure-grid thumbnail): first match of `AK_E`,
  `BINDING_E`, `CLUSTER_E`, `RTM_E` (`SCORE_COL_PREFERENCE`), else the first numeric column.
- **Numeric filters**: every numeric column gets a min/max range filter, auto-computed from that
  column's own observed min/max in the file — no hardcoded field list, so it adapts to whatever
  columns a given run's ADME merge actually produced.
- **Filter categories**: `COLUMN_CATEGORY` groups known column names into labeled filter-panel
  boxes (Docking / Physicochemical / ADMET / Structural Alerts); anything not in that map falls
  into an "Other" bucket. Extend `COLUMN_CATEGORY` when a new pipeline column should be grouped
  rather than dumped into "Other".
- **Property glossary**: `COLUMN_GLOSSARY` provides the plain-English descriptions shown in the
  report's bottom "Property Definitions" section, again only for columns actually present in the
  file; unrecognized columns are listed by name instead of silently dropped. Extend this dict
  alongside `COLUMN_CATEGORY` when adding support for a new column.

## Report features

- Sortable columns, text search (ID/SMILES), and per-column numeric range filters.
- Active-filter chips with individual clear buttons, plus a global Reset.
- "Download filtered as TSV" — exports only the currently-visible (post-filter) rows, all
  original columns, raw (unrounded) values.
- Filter-state persistence:
  - Auto-saved to `localStorage` per report file (keyed by source filename) and restored on
    reopen; Reset also clears the saved state.
  - "Copy/Paste filter code" — portable across machines: serializes the current filters into a
    base64 string (copied to the clipboard, with an `execCommand` fallback since `file://` pages
    aren't always a Clipboard-API "secure context") that can be pasted back into any copy of the
    report to reproduce the same filtered view.
- Floating horizontal scrollbar pinned to the bottom of the viewport while the table is in view,
  synced two-way with the table's own scroll position — resynced on every filter change so a
  filtered-out wide row doesn't leave a stale scroll range.

## Dependencies

`pandas`, `openpyxl` (for `.xlsx` input), `rdkit` (2D structure rendering via
`rdMolDraw2D.MolDraw2DCairo`, 2x supersampled then CSS-downscaled for sharper thumbnails).

## Working on this script

- It's one file by design — keep it that way unless it grows enough to need splitting.
- All HTML/CSS/JS is emitted from a single Python f-string (`build_html`): any literal backslash
  meant for the JS/regex side (`\t`, `\n`, `\.`, etc.) must be doubled (`\\t`, `\\n`, `\\.`) or
  Python will either warn (invalid escape) or silently emit a raw control character instead of the
  two-character JS escape sequence — the latter has previously caused a real bug (an unescaped
  `\n` inside a JS string literal broke the whole embedded script). After any edit, sanity-check
  with `python3 -W error::SyntaxWarning -c "import make_compound_report"` and a brace/paren balance
  count on the emitted `<script>` block; there's no browser in this environment, so interactive
  behavior (filtering, sorting, scrollbar drag) still needs a manual check in an actual browser
  before trusting it.
