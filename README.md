# GNSS_DOCK Compound Selection

A single self-contained script, `make_compound_report.py`, that turns an AK-Score2/AK-Dock docking
+ ADME results table (`.xlsx` or tab-separated `.tsv`/`.txt`) into a standalone, filterable HTML
compound report: a sortable data table, a 2D structure grid (rendered via RDKit), and a filter
panel — all in one file with no external dependencies (no CDN, no server, works from `file://`).

It was originally built for the FLT3 project's `GNSS_DOCK` docking-output tables, but it's
column-name-driven and auto-detects structure, so it works on any AK-Dock/ADME-style table, not
just that one project's files.

## Requirements

- Python 3
- [`pandas`](https://pandas.pydata.org/)
- [`openpyxl`](https://openpyxl.readthedocs.io/) (only needed for `.xlsx` input)
- [`rdkit`](https://www.rdkit.org/) (for 2D structure rendering)

```bash
pip install pandas openpyxl rdkit
```

## Usage

```bash
python3 make_compound_report.py <input.xlsx|.tsv> [output.html]
```

If `output.html` is omitted, it defaults to the input file's basename + `.html`, written next to
the input file. Open the resulting HTML file directly in a browser — no server required.

## Column handling

The script auto-detects the relevant columns by name, so it adapts to whatever a given run's
docking/ADME merge actually produced:

- **SMILES column**: first case-insensitive match of `CANON_SMILES`, `SMILES`, `canonical_smiles`,
  `smiles`. The script errors out if none is found.
- **ID column** (used for search/labels/grid captions): first match of `TID`, `UID`, `CMPD_ID`,
  `INCHIKEY`, `Name`, `ID`; falls back to a generated row-index column (`ROW`) if none match.
- **Score column** (shown under each structure-grid thumbnail): first match of `AK_E`,
  `BINDING_E`, `CLUSTER_E`, `RTM_E`, else the first numeric column.
- **Numeric filters**: every numeric column automatically gets a min/max range filter, computed
  from that column's own observed min/max in the file.
- **Filter categories**: known columns are grouped into labeled filter-panel boxes (Docking /
  Physicochemical / ADMET / Structural Alerts); anything unrecognized falls into an "Other"
  bucket.
- **Property glossary**: a "Property Definitions" section at the bottom of the report gives
  plain-English descriptions for known columns present in the file; unrecognized columns are
  listed by name instead of being dropped.

## Report features

- Sortable columns, text search (ID/SMILES), and per-column numeric range filters.
- Active-filter chips with individual clear buttons, plus a global Reset.
- "Download filtered as TSV" — exports only the currently-visible (post-filter) rows, all
  original columns, raw (unrounded) values.
- Filter-state persistence:
  - Auto-saved to `localStorage` per report file (keyed by source filename) and restored on
    reopen; Reset also clears the saved state.
  - "Copy/Paste filter code" — a portable base64-encoded filter state that can be pasted into any
    copy of the report (e.g. on another machine) to reproduce the same filtered view.
- Floating horizontal scrollbar pinned to the bottom of the viewport while the table is in view,
  synced two-way with the table's own scroll position.
