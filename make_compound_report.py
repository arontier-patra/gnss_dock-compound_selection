#!/usr/bin/env python3
"""Generate a self-contained HTML compound report (data table + structure grid)
from an AK-Dock/ADME xlsx or tsv file, such as the ones under GNSS_DOCK/.

Usage:
    python3 make_compound_report.py <input.xlsx|.tsv> [output.html]

If output.html is omitted, it defaults to the input file's basename + ".html",
written next to the input file.
"""
import base64
import html
import io
import json
import sys
from pathlib import Path

import pandas as pd
from rdkit import Chem
from rdkit.Chem.Draw import rdMolDraw2D

SMILES_COL_CANDIDATES = ["CANON_SMILES", "SMILES", "canonical_smiles", "smiles"]
ID_COL_CANDIDATES = ["TID", "UID", "CMPD_ID", "INCHIKEY", "Name", "ID"]
SCORE_COL_PREFERENCE = ["AK_E", "BINDING_E", "CLUSTER_E", "RTM_E"]
THUMB_DISPLAY_SIZE = (180, 140)  # CSS-rendered size
THUMB_RENDER_SCALE = 2  # supersample factor for crisper lines/text

# Known column meanings, shown in the "Property Definitions" section for whichever
# of these columns are actually present in the input file.
COLUMN_GLOSSARY = {
    "UID": "Unique identifier for this specific docked pose (compound InChIKey plus an isomer suffix).",
    "TID": "Internal label for this candidate/pose within the current run (e.g. \"Ligand_18\").",
    "CMPD_ID": "Compound-level identifier: connectivity-only InChIKey, ignoring stereochemistry.",
    "INCHIKEY": "Full stereochemistry-aware InChIKey for this specific 3D isomer.",
    "CANON_SMILES": "RDKit-canonicalized SMILES structure.",
    "DOCK_SDF": "Relative path to this pose's docked-structure SDF file.",
    "N_CLUSTERS": "Number of distinct pose clusters found for this compound.",
    "N_STRUCTS": "Total number of docked structures/poses generated for this compound.",
    "BINDING_E": "AutoDock-derived binding free energy estimate (kcal/mol; more negative = stronger predicted binding).",
    "BINDING_E_RANK": "Rank of the selected pose by BINDING_E among all poses for this compound.",
    "BINDING_E_MODEL": "Index of the docking model/pose selected by BINDING_E.",
    "CLUSTER_E": "Binding energy of the representative pose from the best/largest pose cluster (kcal/mol).",
    "CLUSTER_E_RANK": "Rank of the selected pose by CLUSTER_E among all poses for this compound.",
    "CLUSTER_E_MODEL": "Index of the docking model/pose selected by CLUSTER_E.",
    "AK_E": "AK-Score2 GNN-rescored binding energy estimate (kcal/mol; more negative = stronger predicted binding).",
    "AK_E_RANK": "Rank of the selected pose by AK_E among all poses for this compound.",
    "AK_E_MODEL": "Index of the docking model/pose selected by AK_E.",
    "RTM_E": "Additional AK-Dock pose-ranking/rescoring metric.",
    "RTM_E_RANK": "Rank of the selected pose by RTM_E among all poses for this compound.",
    "RTM_E_MODEL": "Index of the docking model/pose selected by RTM_E.",
    "MW": "Molecular weight (Da).",
    "LOGP": "Calculated octanol/water partition coefficient (lipophilicity).",
    "TPSA": "Topological polar surface area (Å²); lower generally favors membrane/CNS permeability.",
    "HBA": "Count of hydrogen-bond acceptors.",
    "HBD": "Count of hydrogen-bond donors.",
    "QED": "Quantitative Estimate of Drug-likeness (0–1; higher = more drug-like).",
    "SASCORE": "Synthetic accessibility score (~1 = easy to make, ~10 = hard).",
    "SYBA": "Synthetic Bayesian classifier score; higher = more likely easily synthesizable.",
    "RASCORE": "Model-predicted retrosynthetic accessibility score.",
    "ESOL": "Predicted aqueous solubility (log mol/L; higher = more soluble).",
    "CYP1A2": "Predicted probability of CYP1A2 inhibition (0–1; lower = lower drug-drug-interaction liability).",
    "CYP2C9": "Predicted probability of CYP2C9 inhibition (0–1; lower = lower drug-drug-interaction liability).",
    "CYP2C19": "Predicted probability of CYP2C19 inhibition (0–1; lower = lower drug-drug-interaction liability).",
    "CYP2D6": "Predicted probability of CYP2D6 inhibition (0–1; lower = lower drug-drug-interaction liability).",
    "CYP3A4": "Predicted probability of CYP3A4 inhibition (0–1; lower = lower drug-drug-interaction liability).",
    "HERG_J": "Predicted probability of hERG channel inhibition (cardiotoxicity liability; lower is safer).",
    "DILI_J": "Predicted probability of drug-induced liver injury.",
    "BBB_J": "Predicted probability of blood-brain barrier penetration.",
    "AGONIST_J": "Predicted probability of androgen receptor agonist activity.",
    "NEURO_J": "Predicted probability of neurotoxicity liability.",
    "HLM": "Predicted human liver microsomal metabolic stability (0–1; higher = more stable/better).",
    "HPS": "Predicted human plasma stability (0–1; higher = more stable/better).",
    "BMS": "Structural-alert flag from the BMS filter set (1 = flagged, 0 = clean).",
    "DUNDEE": "Structural-alert flag from the Dundee filter set (1 = flagged, 0 = clean).",
    "GLAXO": "Structural-alert flag from the Glaxo filter set (1 = flagged, 0 = clean).",
    "INPHARMATICA": "Structural-alert flag from the Inpharmatica filter set (1 = flagged, 0 = clean).",
    "LINT": "Structural-alert flag from the LINT filter set (1 = flagged, 0 = clean).",
    "MCF": "Structural-alert flag for medicinal chemistry-unfriendly (MCF) substructures (1 = flagged, 0 = clean).",
    "MLSMR": "Structural-alert flag from the NIH MLSMR filter set (1 = flagged, 0 = clean).",
    "PAINS": "Structural-alert flag for Pan-Assay Interference (PAINS) substructures (1 = flagged, 0 = clean).",
    "SURECHEMBL": "Structural-alert flag from the SureChEMBL filter set (1 = flagged, 0 = clean).",
}

# Groups the numeric-filter section into labeled boxes (Docking / Physicochemical /
# ADMET / Structural Alerts), matching the category layout used in the SARM1 DoM
# report. Columns not listed here fall into an "Other" bucket, shown last.
CATEGORY_ORDER = ["Docking", "Physicochemical", "ADMET", "Structural Alerts", "Other"]
COLUMN_CATEGORY = {
    "N_CLUSTERS": "Docking", "N_STRUCTS": "Docking",
    "BINDING_E": "Docking", "BINDING_E_RANK": "Docking", "BINDING_E_MODEL": "Docking",
    "CLUSTER_E": "Docking", "CLUSTER_E_RANK": "Docking", "CLUSTER_E_MODEL": "Docking",
    "AK_E": "Docking", "AK_E_RANK": "Docking", "AK_E_MODEL": "Docking",
    "RTM_E": "Docking", "RTM_E_RANK": "Docking", "RTM_E_MODEL": "Docking",
    "MW": "Physicochemical", "LOGP": "Physicochemical", "TPSA": "Physicochemical",
    "HBA": "Physicochemical", "HBD": "Physicochemical", "QED": "Physicochemical",
    "SASCORE": "Physicochemical", "SYBA": "Physicochemical", "RASCORE": "Physicochemical",
    "ESOL": "Physicochemical",
    "CYP1A2": "ADMET", "CYP2C9": "ADMET", "CYP2C19": "ADMET", "CYP2D6": "ADMET", "CYP3A4": "ADMET",
    "HERG_J": "ADMET", "DILI_J": "ADMET", "BBB_J": "ADMET", "AGONIST_J": "ADMET",
    "NEURO_J": "ADMET", "HLM": "ADMET", "HPS": "ADMET",
    "BMS": "Structural Alerts", "DUNDEE": "Structural Alerts", "GLAXO": "Structural Alerts",
    "INPHARMATICA": "Structural Alerts", "LINT": "Structural Alerts", "MCF": "Structural Alerts",
    "MLSMR": "Structural Alerts", "PAINS": "Structural Alerts", "SURECHEMBL": "Structural Alerts",
}


def load_table(path: Path) -> pd.DataFrame:
    if path.suffix.lower() in (".xlsx", ".xls"):
        return pd.read_excel(path)
    return pd.read_csv(path, sep="\t")


def find_column(columns, candidates):
    lower_map = {c.lower(): c for c in columns}
    for cand in candidates:
        if cand.lower() in lower_map:
            return lower_map[cand.lower()]
    return None


def render_thumbnail(smiles: str) -> str | None:
    if not smiles or not isinstance(smiles, str):
        return None
    mol = Chem.MolFromSmiles(smiles)
    if mol is None:
        return None
    w = THUMB_DISPLAY_SIZE[0] * THUMB_RENDER_SCALE
    h = THUMB_DISPLAY_SIZE[1] * THUMB_RENDER_SCALE
    drawer = rdMolDraw2D.MolDraw2DCairo(w, h)
    opts = drawer.drawOptions()
    opts.bondLineWidth = 2 * THUMB_RENDER_SCALE
    opts.minFontSize = 10 * THUMB_RENDER_SCALE
    opts.maxFontSize = 16 * THUMB_RENDER_SCALE
    opts.clearBackground = True
    rdMolDraw2D.PrepareAndDrawMolecule(drawer, mol)
    drawer.FinishDrawing()
    b64 = base64.b64encode(drawer.GetDrawingText()).decode("ascii")
    return f"data:image/png;base64,{b64}"


def safe_json(obj) -> str:
    return json.dumps(obj, default=str).replace("</", "<\\/")


def format_cell(value, is_float: bool) -> str:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return "—"
    if is_float:
        return f"{value:.3f}"
    return html.escape(str(value))


def build_html(df: pd.DataFrame, smiles_col: str, id_col: str, source_name: str) -> str:
    columns = list(df.columns)
    numeric_cols = [c for c in df.select_dtypes(include="number").columns]
    float_cols = set(df.select_dtypes(include="float").columns)

    score_col = next((c for c in SCORE_COL_PREFERENCE if c in numeric_cols), None)
    if score_col is None and numeric_cols:
        score_col = numeric_cols[0]

    # Row records with NaN -> None for clean JSON.
    clean_df = df.where(pd.notnull(df), None)
    records = clean_df.to_dict(orient="records")

    img_map = {}
    for i, smiles in enumerate(df[smiles_col].tolist()):
        thumb = render_thumbnail(smiles)
        if thumb:
            img_map[str(i)] = thumb

    numeric_ranges = {}
    for c in numeric_cols:
        series = df[c].dropna()
        if series.empty:
            continue
        numeric_ranges[c] = [float(series.min()), float(series.max())]

    # Build static table rows/header.
    header_cells = "".join(
        f'<th data-col="{i}" onclick="sortTable({i})">'
        f'<span>{col}</span><span class="sort-ind">⇕</span></th>'
        for i, col in enumerate(columns)
    )
    body_rows = []
    for i, rec in enumerate(records):
        cells = "".join(
            f"<td>{format_cell(rec[col], col in float_cols)}</td>" for col in columns
        )
        body_rows.append(f'<tr data-idx="{i}">{cells}</tr>')
    body_html = "".join(body_rows)

    category_items = {cat: [] for cat in CATEGORY_ORDER}
    for c in numeric_cols:
        if c not in numeric_ranges:
            continue
        category = COLUMN_CATEGORY.get(c, "Other")
        lo, hi = numeric_ranges[c]
        item = f"""
          <div class="filt-item">
            <div class="filt-lbl">{c} <span class="obs">(obs: {lo:.3g} – {hi:.3g})</span></div>
            <div class="filt-row">
              <label>min <input type="number" step="any" data-numf="{c}" data-bound="min" oninput="applyFilters()"></label>
              <label>max <input type="number" step="any" data-numf="{c}" data-bound="max" oninput="applyFilters()"></label>
            </div>
          </div>"""
        category_items[category].append(item)

    filter_groups = []
    for category in CATEGORY_ORDER:
        items = category_items[category]
        if not items:
            continue
        filter_groups.append(f"""
        <div class="fgrp">
          <div class="fgrp-lbl">{category}</div>
          <div class="fgrp-row">{"".join(items)}
          </div>
        </div>""")
    filters_html = "".join(filter_groups)

    glossary_rows = "".join(
        f"<tr><td>{html.escape(col)}</td><td>{html.escape(COLUMN_GLOSSARY[col])}</td></tr>"
        for col in columns if col in COLUMN_GLOSSARY
    )
    other_cols = [col for col in columns if col not in COLUMN_GLOSSARY]
    other_cols_html = (
        f'<p class="glossary-other">Other columns in this file (no built-in definition): '
        f'{html.escape(", ".join(other_cols))}</p>'
        if other_cols else ""
    )

    tbl_data_json = safe_json(records)
    img_map_json = safe_json(img_map)
    columns_json = safe_json(columns)
    numeric_cols_json = safe_json(numeric_cols)

    return f"""<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Compound Report — {source_name}</title>
<style>
  :root {{ color-scheme: light dark; }}
  body {{ font-family: -apple-system, Segoe UI, Roboto, Arial, sans-serif; margin: 0; padding: 24px;
         background: #f7f8fa; color: #1a202c; }}
  h1 {{ font-size: 1.3rem; margin: 0 0 4px; }}
  .sub {{ color: #718096; font-size: .85rem; margin-bottom: 18px; }}
  .card {{ background: #fff; border: 1px solid #e2e8f0; border-radius: 8px; padding: 14px; margin-bottom: 20px; }}
  .filters-header {{ display: flex; justify-content: space-between; align-items: center; cursor: pointer; }}
  .filters-header h2 {{ font-size: 1rem; margin: 0; }}
  #filters-body {{ margin-top: 12px; }}
  .search-row {{ margin-bottom: 12px; }}
  .search-row input {{ width: 260px; padding: 5px 8px; border: 1px solid #cbd5e0; border-radius: 4px; }}
  .fgrid {{ display: flex; flex-wrap: wrap; gap: 10px; align-items: flex-start; }}
  .fgrp {{ border: 1px solid #e2e8f0; border-radius: 6px; padding: 8px 10px; background: #f7fafc; }}
  .fgrp-lbl {{ font-size: .68rem; font-weight: 700; color: #a0aec0; text-transform: uppercase;
               letter-spacing: .5px; margin-bottom: 6px; }}
  .fgrp-row {{ display: flex; flex-wrap: wrap; gap: 10px; align-items: flex-start; }}
  .filt-item {{ display: flex; flex-direction: column; gap: 3px; font-size: .78rem; }}
  .filt-lbl {{ font-weight: 600; white-space: nowrap; }}
  .obs {{ font-weight: 400; color: #a0aec0; }}
  .filt-row {{ display: flex; gap: 6px; }}
  .filt-row input[type="number"] {{ width: 70px; padding: 3px 4px; border: 1px solid #cbd5e0; border-radius: 4px; }}
  button.reset {{ font-size: .78rem; padding: 4px 10px; border: 1px solid #cbd5e0; border-radius: 5px;
                  background: #fff; cursor: pointer; }}
  .filters-header > div {{ display: flex; gap: 6px; }}
  .tbl-toolbar {{ display: flex; justify-content: space-between; align-items: center; margin-bottom: 10px; }}
  .count {{ font-size: .85rem; color: #4a5568; }}
  button.download {{ font-size: .78rem; padding: 5px 12px; border: 1px solid #2b6cb0; border-radius: 5px;
                      background: #ebf8ff; color: #2b6cb0; cursor: pointer; font-weight: 600; }}
  button.download:hover {{ background: #bee3f8; }}
  .active-filters {{ display: flex; flex-wrap: wrap; gap: 6px; margin-bottom: 10px; }}
  .chip {{ display: inline-flex; align-items: center; gap: 5px; background: #edf2f7; border: 1px solid #cbd5e0;
           border-radius: 12px; padding: 2px 6px 2px 10px; font-size: .72rem; color: #2d3748; }}
  .chip button {{ border: none; background: none; cursor: pointer; color: #718096; font-size: .9rem;
                  line-height: 1; padding: 0 2px; }}
  .chip button:hover {{ color: #e53e3e; }}
  table {{ border-collapse: collapse; width: 100%; font-size: .78rem; white-space: nowrap; }}
  thead th {{ position: sticky; top: 0; background: #f1f5f9; cursor: pointer; user-select: none;
              padding: 6px 8px; text-align: left; border-bottom: 2px solid #e2e8f0; }}
  .sort-ind {{ color: #a0aec0; margin-left: 3px; }}
  tbody td {{ padding: 5px 8px; border-bottom: 1px solid #edf2f7; }}
  tbody tr.hidden {{ display: none; }}
  tbody tr:hover {{ background: #f9fafb; }}
  #tbl-wrap {{ overflow: auto; max-height: 70vh; }}
  #sgrid {{ display: grid; grid-template-columns: repeat(auto-fill, minmax(190px, 1fr)); gap: 12px; }}
  .gcell {{ border: 1px solid #e2e8f0; border-radius: 6px; padding: 8px; text-align: center; font-size: .75rem; }}
  .gcell.hidden {{ display: none; }}
  .gcell img {{ max-width: 100%; }}
  .g-id {{ font-weight: 600; margin-top: 4px; word-break: break-all; }}
  .g-score {{ color: #4a5568; }}
  .glossary-tbl {{ width: 100%; border-collapse: collapse; font-size: .82rem; white-space: normal; }}
  .glossary-tbl td {{ padding: 6px 10px 6px 0; border-bottom: 1px solid #edf2f7; vertical-align: top; }}
  .glossary-tbl td:first-child {{ font-weight: 600; white-space: nowrap; color: #2d3748; }}
  .glossary-tbl td:last-child {{ color: #4a5568; }}
  .glossary-other {{ font-size: .78rem; color: #a0aec0; margin: 10px 0 0; }}
  #tbl-scrollbar-proxy {{ position: fixed; bottom: 0; height: 16px; overflow-x: auto; overflow-y: hidden;
                          background: #fff; border-top: 1px solid #e2e8f0; z-index: 50; display: none; }}
  #tbl-scrollbar-spacer {{ height: 1px; }}
</style>
</head>
<body>
<h1>Compound Report</h1>
<div class="sub">Source: {source_name} — {len(records)} compounds — ID column: {id_col} — SMILES column: {smiles_col}</div>

<div class="card">
  <div class="filters-header" onclick="toggleFilters()">
    <h2>Filters</h2>
    <div>
      <button type="button" class="reset" onclick="event.stopPropagation(); copyFilterCode();">Copy filter code</button>
      <button type="button" class="reset" onclick="event.stopPropagation(); pasteFilterCode();">Paste filter code</button>
      <button type="button" class="reset" onclick="event.stopPropagation(); resetFilters();">Reset</button>
    </div>
  </div>
  <div id="filters-body">
    <div class="search-row">
      <label>Search (ID / SMILES) <input type="text" id="f-search" oninput="applyFilters()" placeholder="search…"></label>
    </div>
    <div class="fgrid">{filters_html}</div>
  </div>
</div>

<div class="card">
  <div class="tbl-toolbar">
    <div class="count" id="row-count"></div>
    <button type="button" class="download" onclick="downloadFilteredTSV()">⬇ Download filtered as TSV</button>
  </div>
  <div class="active-filters" id="active-filters"></div>
  <div id="tbl-wrap">
    <table id="main-tbl">
      <thead><tr>{header_cells}</tr></thead>
      <tbody>{body_html}</tbody>
    </table>
  </div>
</div>
<div id="tbl-scrollbar-proxy"><div id="tbl-scrollbar-spacer"></div></div>

<div class="card">
  <h2>Structure Grid</h2>
  <div id="sgrid"></div>
</div>

<div class="card">
  <h2>Property Definitions</h2>
  <table class="glossary-tbl"><tbody>{glossary_rows}</tbody></table>
  {other_cols_html}
</div>

<script>
const ID_COL = {safe_json(id_col)};
const SMILES_COL = {safe_json(smiles_col)};
const SCORE_COL = {safe_json(score_col)};
const SOURCE_NAME = {safe_json(source_name)};
const COLUMNS = {columns_json};
const NUMERIC_COLS = {numeric_cols_json};
const TBL_DATA = {tbl_data_json};
const IMG_MAP = {img_map_json};

let sortState = {{ col: null, asc: true }};

function escapeHtml(s) {{
  return String(s).replace(/[&<>"']/g, c => ({{
    '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
  }})[c]);
}}

function buildGrid() {{
  const grid = document.getElementById('sgrid');
  grid.innerHTML = TBL_DATA.map((d, i) => {{
    const src = IMG_MAP[String(i)];
    const idTxt = escapeHtml(d[ID_COL]);
    const img = src
      ? `<img src="${{src}}" alt="${{idTxt}}">`
      : `<div style="width:180px;height:140px;background:#f0f2f5;margin:0 auto;border-radius:4px;display:flex;align-items:center;justify-content:center;color:#a0aec0">No image</div>`;
    const scoreVal = SCORE_COL ? d[SCORE_COL] : null;
    const scoreTxt = (scoreVal === null || scoreVal === undefined) ? '' :
      `<div class="g-score">${{escapeHtml(SCORE_COL)}}: ${{(typeof scoreVal === 'number') ? scoreVal.toFixed(3) : escapeHtml(scoreVal)}}</div>`;
    return `<div class="gcell" data-idx="${{i}}">${{img}}<div class="g-id">${{idTxt}}</div>${{scoreTxt}}</div>`;
  }}).join('');
}}

function toggleFilters() {{
  const b = document.getElementById('filters-body');
  b.style.display = (b.style.display === 'none') ? '' : 'none';
}}

const FILTER_STORAGE_KEY = 'gnss_filters_' + SOURCE_NAME;

function getFilterState() {{
  const rawSearch = document.getElementById('f-search').value.trim();
  const bounds = {{}};
  document.querySelectorAll('[data-numf]').forEach(inp => {{
    const col = inp.dataset.numf;
    const bound = inp.dataset.bound;
    if (inp.value === '') return;
    bounds[col] = bounds[col] || {{}};
    bounds[col][bound] = parseFloat(inp.value);
  }});
  return {{ search: rawSearch, bounds: bounds }};
}}

function setFilterState(state) {{
  document.getElementById('f-search').value = (state && state.search) || '';
  document.querySelectorAll('[data-numf]').forEach(inp => inp.value = '');
  const bounds = (state && state.bounds) || {{}};
  for (const col in bounds) {{
    const b = bounds[col];
    if (b.min !== undefined) {{
      const inp = document.querySelector(`[data-numf="${{col}}"][data-bound="min"]`);
      if (inp) inp.value = b.min;
    }}
    if (b.max !== undefined) {{
      const inp = document.querySelector(`[data-numf="${{col}}"][data-bound="max"]`);
      if (inp) inp.value = b.max;
    }}
  }}
}}

function saveFilterState(state) {{
  try {{ localStorage.setItem(FILTER_STORAGE_KEY, JSON.stringify(state)); }} catch (e) {{}}
}}

function loadSavedFilterState() {{
  try {{
    const raw = localStorage.getItem(FILTER_STORAGE_KEY);
    return raw ? JSON.parse(raw) : null;
  }} catch (e) {{ return null; }}
}}

function clearSavedFilterState() {{
  try {{ localStorage.removeItem(FILTER_STORAGE_KEY); }} catch (e) {{}}
}}

function copyTextToClipboard(text) {{
  if (navigator.clipboard && navigator.clipboard.writeText) {{
    navigator.clipboard.writeText(text).catch(() => {{}});
  }}
  // Also try the legacy synchronous fallback: navigator.clipboard can silently
  // fail on file:// pages that aren't a "secure context", so don't rely on it alone.
  try {{
    const ta = document.createElement('textarea');
    ta.value = text;
    ta.style.position = 'fixed';
    ta.style.left = '-9999px';
    document.body.appendChild(ta);
    ta.focus();
    ta.select();
    const ok = document.execCommand('copy');
    document.body.removeChild(ta);
    return ok;
  }} catch (e) {{
    return false;
  }}
}}

function copyFilterCode() {{
  const code = btoa(unescape(encodeURIComponent(JSON.stringify(getFilterState()))));
  if (copyTextToClipboard(code)) {{
    alert('Filter code copied to clipboard! Paste it with "Paste filter code" on any computer:\\n\\n' + code);
  }} else {{
    window.prompt('Clipboard copy failed — select this text and copy it manually (Ctrl/Cmd+C):', code);
  }}
}}

function pasteFilterCode() {{
  const code = window.prompt('Paste a filter code:');
  if (!code) return;
  try {{
    const state = JSON.parse(decodeURIComponent(escape(atob(code.trim()))));
    setFilterState(state);
    applyFilters();
  }} catch (e) {{
    alert('That does not look like a valid filter code.');
  }}
}}

function resetFilters() {{
  document.getElementById('f-search').value = '';
  document.querySelectorAll('[data-numf]').forEach(inp => inp.value = '');
  clearSavedFilterState();
  applyFilters();
}}

function clearSearch() {{
  document.getElementById('f-search').value = '';
  applyFilters();
}}

function clearNumericFilter(col, bound) {{
  const inp = document.querySelector(`[data-numf="${{col}}"][data-bound="${{bound}}"]`);
  if (inp) inp.value = '';
  applyFilters();
}}

function renderActiveFilters(rawSearch, bounds) {{
  const chips = [];
  if (rawSearch) {{
    chips.push(`<span class="chip">Search: "${{escapeHtml(rawSearch)}}"<button data-clear-search title="Remove filter">×</button></span>`);
  }}
  for (const col in bounds) {{
    const b = bounds[col];
    const colTxt = escapeHtml(col);
    if (b.min !== undefined) {{
      chips.push(`<span class="chip">${{colTxt}} ≥ ${{b.min}}<button data-clear-col="${{colTxt}}" data-clear-bound="min" title="Remove filter">×</button></span>`);
    }}
    if (b.max !== undefined) {{
      chips.push(`<span class="chip">${{colTxt}} ≤ ${{b.max}}<button data-clear-col="${{colTxt}}" data-clear-bound="max" title="Remove filter">×</button></span>`);
    }}
  }}
  document.getElementById('active-filters').innerHTML = chips.join('');
}}

function applyFilters() {{
  const state = getFilterState();
  const rawSearch = state.search;
  const search = rawSearch.toLowerCase();
  const bounds = state.bounds;
  renderActiveFilters(rawSearch, bounds);
  saveFilterState(state);

  let shown = 0;
  const rows = document.querySelectorAll('#main-tbl tbody tr');
  rows.forEach(tr => {{
    const d = TBL_DATA[parseInt(tr.dataset.idx, 10)];
    let ok = true;

    if (search) {{
      const hay = `${{d[ID_COL] ?? ''}} ${{d[SMILES_COL] ?? ''}}`.toLowerCase();
      if (!hay.includes(search)) ok = false;
    }}

    if (ok) {{
      for (const col in bounds) {{
        const v = d[col];
        if (v === null || v === undefined) {{ ok = false; break; }}
        const b = bounds[col];
        if (b.min !== undefined && v < b.min) {{ ok = false; break; }}
        if (b.max !== undefined && v > b.max) {{ ok = false; break; }}
      }}
    }}

    tr.classList.toggle('hidden', !ok);
    const cell = document.querySelector(`.gcell[data-idx="${{tr.dataset.idx}}"]`);
    if (cell) cell.classList.toggle('hidden', !ok);
    if (ok) shown++;
  }});
  document.getElementById('row-count').textContent = `Showing ${{shown}} / ${{TBL_DATA.length}} compounds`;
  updateScrollbarProxy();
}}

function downloadFilteredTSV() {{
  const rows = Array.from(document.querySelectorAll('#main-tbl tbody tr'))
    .filter(tr => !tr.classList.contains('hidden'));

  const escapeTsv = v => {{
    if (v === null || v === undefined) return '';
    return String(v).replace(/[\\t\\r\\n]/g, ' ');
  }};

  const lines = [COLUMNS.map(escapeTsv).join('\\t')];
  rows.forEach(tr => {{
    const d = TBL_DATA[parseInt(tr.dataset.idx, 10)];
    lines.push(COLUMNS.map(col => escapeTsv(d[col])).join('\\t'));
  }});

  const blob = new Blob([lines.join('\\n')], {{ type: 'text/tab-separated-values;charset=utf-8' }});
  const url = URL.createObjectURL(blob);
  const base = SOURCE_NAME.replace(/\\.[^/.]+$/, '');
  const a = document.createElement('a');
  a.href = url;
  a.download = `${{base}}_filtered.tsv`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}}

function sortTable(colIdx) {{
  const col = COLUMNS[colIdx];
  const isNumeric = NUMERIC_COLS.includes(col);
  sortState.asc = (sortState.col === colIdx) ? !sortState.asc : true;
  sortState.col = colIdx;

  const tbody = document.querySelector('#main-tbl tbody');
  const rows = Array.from(tbody.querySelectorAll('tr'));
  rows.sort((ra, rb) => {{
    const da = TBL_DATA[parseInt(ra.dataset.idx, 10)][col];
    const db = TBL_DATA[parseInt(rb.dataset.idx, 10)][col];
    if (da === null || da === undefined) return 1;
    if (db === null || db === undefined) return -1;
    let cmp;
    if (isNumeric) cmp = da - db;
    else cmp = String(da).localeCompare(String(db));
    return sortState.asc ? cmp : -cmp;
  }});
  rows.forEach(r => tbody.appendChild(r));
}}

document.getElementById('active-filters').addEventListener('click', e => {{
  const btn = e.target.closest('button');
  if (!btn) return;
  if (btn.dataset.clearSearch !== undefined) {{ clearSearch(); return; }}
  if (btn.dataset.clearCol !== undefined) {{ clearNumericFilter(btn.dataset.clearCol, btn.dataset.clearBound); }}
}});

function updateScrollbarProxy() {{
  const wrap = document.getElementById('tbl-wrap');
  const table = document.getElementById('main-tbl');
  const proxy = document.getElementById('tbl-scrollbar-proxy');
  const spacer = document.getElementById('tbl-scrollbar-spacer');
  const rect = wrap.getBoundingClientRect();
  const needsScroll = table.scrollWidth > wrap.clientWidth + 1;
  const wrapInView = rect.top < window.innerHeight && rect.bottom > 0;
  proxy.style.display = (needsScroll && wrapInView) ? 'block' : 'none';
  if (proxy.style.display === 'block') {{
    proxy.style.left = rect.left + 'px';
    proxy.style.width = rect.width + 'px';
    spacer.style.width = table.scrollWidth + 'px';
  }}
}}

function setupFloatingScrollbar() {{
  const wrap = document.getElementById('tbl-wrap');
  const proxy = document.getElementById('tbl-scrollbar-proxy');
  let syncing = false;

  wrap.addEventListener('scroll', () => {{
    if (syncing) return;
    syncing = true;
    proxy.scrollLeft = wrap.scrollLeft;
    syncing = false;
  }});
  proxy.addEventListener('scroll', () => {{
    if (syncing) return;
    syncing = true;
    wrap.scrollLeft = proxy.scrollLeft;
    syncing = false;
  }});

  window.addEventListener('scroll', updateScrollbarProxy, {{ passive: true }});
  window.addEventListener('resize', updateScrollbarProxy);
  updateScrollbarProxy();
}}

const _savedFilterState = loadSavedFilterState();
if (_savedFilterState) setFilterState(_savedFilterState);

buildGrid();
applyFilters();
setupFloatingScrollbar();
</script>
</body>
</html>
"""


def main():
    if len(sys.argv) < 2 or sys.argv[1] in ("-h", "--help"):
        print(__doc__)
        sys.exit(0 if len(sys.argv) > 1 else 1)

    in_path = Path(sys.argv[1])
    if not in_path.exists():
        print(f"Input file not found: {in_path}", file=sys.stderr)
        sys.exit(1)

    out_path = Path(sys.argv[2]) if len(sys.argv) > 2 else in_path.with_suffix(".html")

    df = load_table(in_path)

    smiles_col = find_column(df.columns, SMILES_COL_CANDIDATES)
    if smiles_col is None:
        print(f"No SMILES column found (looked for {SMILES_COL_CANDIDATES}); "
              f"available columns: {list(df.columns)}", file=sys.stderr)
        sys.exit(1)

    id_col = find_column(df.columns, ID_COL_CANDIDATES)
    if id_col is None:
        df = df.reset_index().rename(columns={"index": "ROW"})
        id_col = "ROW"

    html = build_html(df, smiles_col, id_col, in_path.name)
    out_path.write_text(html, encoding="utf-8")
    print(f"Wrote {out_path} ({len(df)} compounds)")


if __name__ == "__main__":
    main()
