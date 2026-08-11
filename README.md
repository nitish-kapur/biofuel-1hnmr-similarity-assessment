# NMR Similarity Analysis Toolkit

A Python toolkit for comparing ¹H NMR spectra of bio-oil specimens against a set of
reference fuels, using peak-region binning, cosine/Euclidean/weighted similarity
metrics, and PCA — with automated report (.docx), spreadsheet (.xlsx), and
interactive dashboard (Plotly) output.

Built for comparing waste-plastic/biomass co-pyrolysis oils against petroleum
reference fuels, but the similarity pipeline itself is dataset-agnostic (see
[Adapting this toolkit to a different dataset](#adapting-this-toolkit-to-a-different-dataset)
below).

## What it does

1. **`nmr_core.py`** — the shared engine. Parses ¹H NMR peak-list XML exports,
   bins peaks into eight chemical-shift regions (aromatic, olefinic, aliphatic,
   etc.), reads specimen metadata (solvent, CH₂/CH₃ ratio, elemental CHNS) from
   an Excel workbook, and computes Euclidean/cosine/weighted similarity plus PCA
   against a configurable set of reference specimens. Not run directly — imported
   by the other two scripts.

2. **`nmr_comparison.py`** — generates a full static report: a Word document
   summarising every specimen, Excel exports of all computed values, and a set
   of matplotlib figures (radar charts, heatmaps, clustered heatmaps, similarity
   bar charts, PCA score/loading plots).

3. **`nmr_visualiser.py`** — an interactive Plotly dashboard with a console
   menu, for exploring the same data (heatmaps, PCA plots, similarity bars)
   without regenerating static files.

Both `nmr_comparison.py` and `nmr_visualiser.py` are standalone, GUI-driven
scripts: running either one opens file-picker dialogs to select your inputs,
no command-line arguments needed.

## Requirements

- Python 3.9 or later
- Tkinter (used for the file-picker dialogs). This ships with the standard
  Windows and macOS Python installers. On Linux, install it separately if
  it's missing, e.g. `sudo apt install python3-tk` on Debian/Ubuntu.
- The packages in `requirements.txt`

Install the Python dependencies with:

```bash
pip install -r requirements.txt
```

## Input file formats

**¹H NMR peak lists (XML).** One file per specimen, in the standard
`Peak1D`-element export format used by MNova/TopSpin peak-picking
(`<Peak1D F1="..." intensity="..." />` elements, chemical shift in ppm as `F1`).
The filename (minus extension) is used as the specimen name throughout the
outputs, so name your files accordingly (e.g. `Diesel.xml`, `CPR.25 -- D WIN.xml`).

**Specimen metadata (Excel, optional but recommended).** A single workbook with
up to three sheets, matched by name:

| Sheet name | Purpose | Required columns |
|---|---|---|
| `Solvent` | Which solvent each specimen was run in (affects peak exclusion windows) | A specimen/sample name column, and a solvent column (column names just need to *contain* "spec"/"sample" and "solv" respectively — case-insensitive) |
| `CH2CH3` | CH₂/CH₃ ratio per specimen | A specimen/sample name column, and a ratio column (name containing "ch" plus a digit, "/", or subscript 2/3) |
| `CHNS` | Elemental composition | A specimen/sample name column, plus `C`, `H`, `N`, `S` columns |

If no Excel file is provided, CDCl3 is assumed as the solvent for every
specimen and elemental/CH₂CH3 data is left blank. Missing sheets are handled
individually — you don't need all three.

## Running it

From the folder containing all three `.py` files:

```bash
python nmr_comparison.py     # full static report (Word + Excel + charts)
```

or

```bash
python nmr_visualiser.py     # interactive Plotly dashboard
```

Each script will prompt you, in order, to:

1. Select one or more NMR peak-list XML files (your specimens, including
   whichever ones are your reference fuels).
2. Select the metadata Excel workbook (optional — you can cancel this dialog
   if you don't have one).
3. Select an output folder. `nmr_comparison.py` creates a timestamped
   subfolder there (`NMR Comparison YYYY-MM-DD HH-MM-SS/`) containing all
   generated files.

`nmr_visualiser.py` then opens its dashboard in a browser tab; use the printed
console menu to select which chart to view.

## Adapting this toolkit to a different dataset

The reference-fuel set is controlled by one variable, `FOSSIL_FUELS`, near the
top of `nmr_core.py`:

```python
FOSSIL_FUELS = ['Diesel', 'Kerosene', 'E20 Petrol']
```

Change this list (and the matching entries in `FOSSIL_COLOURS` just below it)
to use a different reference set — the similarity/PCA pipeline itself doesn't
otherwise reference these names and will work with any list.

**One part of the toolkit is more specific to this study and worth knowing
about before reuse.** The colouring of specimen *categories* in the clustered
heatmaps (as opposed to the reference fuels themselves) was written around this
study's specimen-naming convention — suffixes like `-- D WIN` / `-- WL`, and
codes such as `C.25`, `R.25`, `W.25`, `P.25 -- WL` for single-feedstock
pyrolysates. This is now centralised in one place, `SPECIMEN_CATEGORY_RULES`
and `ENABLE_CATEGORY_COLOURING` in `nmr_core.py`, so it can be edited or turned
off entirely (`ENABLE_CATEGORY_COLOURING = False`) without hunting through the
other files. With the rules left as-is on a differently-named dataset, nothing
will error — specimens that don't match any rule simply render in a single
default colour rather than being split out by category. Separately, the
interactive dashboard menu in `nmr_visualiser.py` still has a handful of chart
entries built specifically around three named reference fuels; these run
without error on a different-sized reference set but won't automatically
add or remove menu entries to match — adapting that part means editing the
menu list directly.

## Output

`nmr_comparison.py` produces, inside its timestamped output folder:

- `NMR Comparison.docx` — the full written report
- `NMR Comparison.xlsx`, `Deviations.xlsx` — root-level spreadsheet exports
- Per-method subfolders (Euclidean / Cosine / Weighted) with radar charts,
  heatmaps, clustered heatmaps, similarity bar charts, and a `Data.xlsx` export
- A fossil-fuel reference subfolder with inter-fuel comparison charts
- A PCA subfolder with scree plots and score/loading plots for each
  component pair, plus an Excel export

## Citation

If you use this toolkit, please cite it — see [`CITATION.cff`](CITATION.cff)
for machine-readable citation metadata (also used by GitHub's "Cite this
repository" button). Fill in the archived-version DOI once you've created a
Zenodo release (see the Zenodo/GitHub linking steps in the project notes).

## License

Released under the MIT License — see [`LICENSE`](LICENSE) for the full text.
