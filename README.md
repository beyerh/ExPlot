# ExPlot

A desktop app for scientific graphs and statistics, made for biologists. Open an Excel, CSV or TSV
file, choose the columns, and get a publication-ready graph at its real print size, with the
statistics, curve fits and a methods text to go with it. Runs on macOS, Windows and Linux.

ExPlot 1.0 is a complete rewrite of ExPlot 0.8 with a new interface (Qt / PySide6). Projects from
0.8 open in 1.0, and both versions can be installed side by side (see
[Upgrading from ExPlot 0.8](#upgrading-from-explot-08)).

No warranty is given or implied. Check your results, and use ExPlot at your own risk. ExPlot was
developed with AI coding assistants (Claude, and earlier GPT and Windsurf models).

![ExPlot](img/ExPlot.png)

## Contents

- [Installation](#installation)
- [Getting started](#getting-started)
- [How to lay out your data](#how-to-lay-out-your-data)
- [Features](#features)
- [Upgrading from ExPlot 0.8](#upgrading-from-explot-08)
- [Running from source](#running-from-source)
- [Citing ExPlot](#citing-explot)

## Installation

Download the app for your system from the [releases](https://github.com/beyerh/ExPlot/releases) page.
Versions 1.0 marked **Pre-release** are test versions; the release marked **Latest** is the current
stable version (0.8 until 1.0 is final).

### macOS

1. Download the DMG for your Mac (Apple Silicon or Intel).
2. Open the DMG and drag `ExPlot.app` to the **Applications** folder, then eject the DMG. ExPlot 0.8
   is also called `ExPlot.app`: to keep it, rename it first (e.g. to `ExPlot 0.8`), or put 1.0 into
   another folder.
3. **First launch (once):** ExPlot is not notarised by Apple, so macOS blocks it the first time and
   shows *"ExPlot" Not Opened*. Open **System Settings › Privacy & Security**, scroll down and click
   **Open Anyway**.

### Windows

Download the Windows ZIP file, unpack it (keep the `ExPlot` folder together) and start
`ExPlot\ExPlot.exe`. If Windows SmartScreen warns
about an unknown app, click **More info › Run anyway**.

### Linux

Download `ExPlot_v<version>_Linux_x86_64.AppImage`, make it executable and start it:

```bash
chmod +x ExPlot_v*_Linux_x86_64.AppImage
./ExPlot_v*_Linux_x86_64.AppImage
```

It runs on x86_64 distributions with glibc 2.35 or newer (e.g. Ubuntu 22.04+, Debian 12+,
Fedora 36+) and needs no installation. To add it to the application menu, use a tool such as
Gear Lever or AppImageLauncher.

## Getting started

The **[tutorial](docs/tutorial/README.md)** walks through ExPlot with pictures, using the example data: a
first graph, graph types, statistics and the Test wizard, replicates, curve fitting, plate reader data and
figures.

1. **Open** a data file (`.xlsx`, `.xls`, `.csv`, `.tsv`, `.txt`), or drag it onto the window. To try
   ExPlot first, click **Example data**: it has a sheet for every kind of graph, and four example
   plates (SEAP, dual luciferase, NanoLuc, light-induced SEAP) on the Plates tab. Or click **New
   table** and type your data, or paste cells copied in Excel, Prism or Numbers (Ctrl+V): the first
   row becomes the column names when it holds text, and decimal commas are read. File › New sheet
   from clipboard (Ctrl+Shift+V) does both in one step.
2. The **Project** panel (left) lists your **graphs**, your **figures** and the **data sheets**; the
   number next to a sheet is how many graphs you made from it.
   - Click a **sheet** for its **preview**: a first guess of columns and graph type, or a copy of the
     sheet's latest graph. Changes to the preview never touch your graphs; **Keep as graph** adds it
     as a new graph. Each sheet remembers its preview as you left it (also in the saved project; the
     sheet is marked "preview changed"); **Reset** starts it over.
   - Click a **graph** to edit it: its changes are kept. Right-click it to rename, duplicate or
     delete it, to make the same graph for another sheet, or to add it to a figure; drag it onto a
     figure, or up and down to order the list.
   - Right-click a sheet to rename or delete it.
3. Above the graph, switch between **Graph** (Ctrl+1), **Table** (Ctrl+2) and **Gallery** (Ctrl+3):
   - **Table** shows the sheet's data, and you can edit it: type into a cell (Enter moves down and
     adds a row at the end), Ctrl+V pastes a block from Excel (one value pastes into every selected
     cell), Delete clears, Ctrl+Z undoes. Right-click for rows and columns; double-click a column
     name to rename it (the graphs that use it follow). Graphs redraw with the changed data; a
     column with text in it is left out of the values until it holds only numbers again.
     **Copy table** (or Ctrl+C for the selected cells) copies it for Excel or Prism.
   - **Gallery** shows all graphs side by side as thumbnails; click one to edit it.
4. In the **Format** panel (right), choose the columns and the graph type and adjust it:
   - **Data:** X / categories, the value columns, group and replicate columns, transform and
     normalise
   - **Graph:** type, centre and error bars, plot size, category order and names
   - **Axes:** labels (with superscript, subscript and Greek letters), ranges, ticks, log scales,
     axis breaks, a second Y axis, shaded ranges
   - **Style:** style preset, colours and palettes, legend, points and lines, font
   - **Statistics** and **Curve fit:** tests and models for the current graph
   You can also **click the graph**: a click on the title, an axis, the legend, the bars or points,
   the significance marks or a fitted curve opens its settings, and the legend can be dragged to
   any place.
5. The **Results** panel (bottom) opens on a **Summary**: the main result in one line with its
   p-value, the tests used, warnings, and the comparisons as a table. Click a comparison to outline
   its bracket on the graph. **Comparisons**, **Descriptives** and **Curve fit** show full tables;
   **Full report** has the complete text for a methods section. **Copy** copies what you see (tables
   paste into Excel or Prism as cells); **Export…** saves everything to Excel or CSV.
6. **Export graph** saves PDF, SVG (editable text), PNG or TIFF (300 dpi; change it under
   Preferences › Image resolution: 150, 300, 600 or 1200 dpi). **Copy graph** asks for a
   format and puts the graph on the clipboard: on macOS **PDF** (vector: Keynote, PowerPoint, Word,
   Illustrator), **SVG** (vector: Illustrator, Figma, Inkscape) or **PNG** (any app); on
   Windows and Linux SVG or PNG. Ctrl+Shift+C copies again in the format used last.
7. **Save project** keeps the data, every graph and every figure in one `.explot` file.

The graph is drawn at its real print size. The width × height you set is the size of the plot area
(the axes): labels and legend add space around it, so the plot itself never changes size.

### Saving and recovery

The window title shows a dot (macOS) or `*` when the project has unsaved changes; closing the window
or opening another file asks whether to save them. While there are unsaved changes, ExPlot keeps a
copy every minute in its recovery folder. If it does not close normally (crash, power loss), it
offers that work the next time it starts.

## How to lay out your data

Put one data set per sheet (Excel) or per file (CSV / TSV), with column names in the first row.

**One value column and a group column** (long format):

| Category | Value | Group   |
| -------- | ----- | ------- |
| A        | 1     | Treated |
| A        | 2     | Treated |
| A        | 8     | Control |
| A        | 6     | Control |
| B        | 14    | Treated |
| B        | 15    | Treated |
| B        | 21    | Control |
| B        | 22    | Control |

**Several value columns** (wide format): tick all of them under *Values*. Each column becomes a group.

| Category | Treated | Control |
| -------- | ------- | ------- |
| A        | 1       | 8       |
| A        | 2       | 6       |
| B        | 14      | 21      |
| B        | 15      | 22      |

Rows with the same category are summarised (mean or median with an error bar) and can be shown as
individual points.

**Replicates:** add a column that says which experiment, animal or donor each value comes from
(e.g. *Experiment*: 1, 2, 3) and choose it under *Replicate*. ExPlot then draws a SuperPlot and runs
the statistics on the replicate means, so n is the number of experiments, not of cells.

**Other graph types** read their columns as follows:

| Graph type  | X           | Values                            | Group by |
| ----------- | ----------- | --------------------------------- | -------- |
| Contingency | condition   | optional count column             | outcome  |
| Survival    | time        | event: 1 = event, 0 = censored    | group    |
| Estimation  | categories  | values (first category = control) | –        |
| XY          | numeric X   | one or more Y columns             | group    |

The example data contains a sheet for each of these layouts.

## Features

**Graph types:** bar, box, violin, scatter dot (SuperPlot), XY, XY with two Y axes, histogram,
heatmap, contingency table, Kaplan–Meier survival and estimation plots.

**Statistics:**
- t-tests (Student, Welch, paired), Mann-Whitney U and Wilcoxon signed-rank
- ANOVA (one-way, Welch, repeated measures with Greenhouse-Geisser), Kruskal-Wallis and Friedman
- Post-hoc tests: Tukey, Games-Howell, Tamhane's T2, Scheffé, Dunn, Conover, Nemenyi; Dunnett for
  each vs control
- Comparisons: all pairs, each vs control, or only the pairs you choose
- Grouped data: separate tests per category, each category on its own (default), corrected across
  categories for the family-wise error (Holm-Šídák: any single hit is the claim) or for the false
  discovery rate (Benjamini-Hochberg q-values: a list of hits, as in a screen), or two-way ANOVA with
  Šídák; the Test wizard helps choose by the conclusion you draw
- Technical replicates: with a Replicate column, the bars, error bars and tests use the replicate means
  (n = biological replicates); the points still show every value
- Log scale for values that change by factors (concentrations, reporter activities, expression, counts):
  every test of means runs on the logarithms and reports fold changes (ratios of geometric means with
  CIs); ExPlot suggests it when the SD grows with the mean, and checks what is left after the transform
- The **test wizard** asks a few questions about your experiment (independent or paired, which
  comparisons, grouped data, means or ranks), shows what it sees in your data, and sets the tests.
  A sketch of your own graph shows what each answer means: which values are replicates, which
  values are paired, which comparisons are corrected together, and what a two-way ANOVA pools. It
  also marks where to pay attention, such as unequal SDs or the chance of a false positive across
  many categories. The statistics guide with every test explained is one click away
- Hints in the results when something in the data speaks against the chosen test, for example
  unequal spread with an equal-variance test, a rank test that cannot reach significance with so
  few values, or grouped data where a two-way ANOVA would reach other conclusions; one click
  applies the suggestion (Undo takes it back)
- Significance brackets or stars on the graph (`*` ≤ 0.05, `**` ≤ 0.01, `***` ≤ 0.001,
  `****` ≤ 0.0001), with the full report (statistics, df, differences with 95% CI, effect sizes)
  in the results
- Contingency tables: Fisher's exact test with odds ratio and relative risk, chi-square with
  Cramér's V, pairwise tests, goodness of fit to an expected ratio (e.g. 3:1)
- Survival: Kaplan–Meier curves with censoring, number at risk, median survival, log-rank or
  Gehan-Breslow-Wilcoxon test, hazard ratios
- Estimation plots: mean or median difference or Hedges' g with confidence intervals (t and noncentral t,
  BCa bootstrap for medians) and the matching test, Cumming or Gardner–Altman layout, paired data
- Normality tests (histogram) and correlation matrices (heatmap)
- A **statistics guide** (Help menu) to help choose a test

**Curve fitting** (XY graphs):
- 33 built-in models (dose-response, binding, enzyme kinetics, exponential, growth, …) and your own
  models with a formula editor
- Start values estimated from the data, parameters that can be fixed or shared between groups
- Global fits with an extra sum-of-squares F test: do the groups differ, e.g. in EC50?
- Confidence or prediction bands, interpolation of unknowns (e.g. ELISA standard curves)
- Straight lines: slope test, Pearson and Spearman correlation, comparison of slopes and elevations

**Data:**
- Transform Y (log, square root, reciprocal) and normalise to % of control, fold change, difference
  from control or 0–100 %, also within each replicate
- Error values from your own columns (e.g. SD from another program), one per Y column

**Look:**
- Size in cm or inches (one switch for the whole app) with presets; the ExPlot style and others (Classic, Offset axes, Boxed, Grid, Minimal)
- Colour palettes including colour-blind-safe ones (Okabe-Ito, Tol); your own palettes and a colour
  per group or category
- Axis labels with superscript, subscript, Greek letters, symbols and line breaks; long titles wrap at
  the axis length; category and group names in italic or bold, or formatted one by one, also in part (*At*Phy:
  double-click the name)
- Tick numbers plain, with thousands separators, scientific (1×10⁵), as powers of 10 or with a common
  factor (1, 2, 3 and ×10⁵ at the axis), with a chosen number of decimals
- Y-axis breaks, log axes (base 10, 2 or e), minor ticks, custom axis marks with reference lines
  (style, width and colour; click a line to edit it), shaded ranges and tolerance bands
- Ten point symbols; pictures of the symbols, lines, caps and fills in the Style choices; *Restore defaults* on each
  Format tab

**Plate reader data:** the **Plates** tab (*File › Import plate reader data…*) reads plate reader
exports (BMG CLARIOstar / MARS, Berthold CENTRO / MikroWin including old .xls files, Tecan tables and
plate views, and other readers' Excel, CSV or text exports; several reads or a kinetic run per file,
partly filled plates; OVER values and readings at the detector's limit left out with a note) and shows
the plate. You can drop files onto the tab:
- When a file leaves doubt (a read without a name, cycle numbers instead of times, few wells), an import
  check shows what was found: untick reads, rename them, set the minutes per cycle (*More › Import with
  preview…* always shows it). The reader's own blank correction tells which wells are blanks.
- Files from a dual-reporter assay saved one per reporter (FLuc1 / RLuc1, NLuc1 / SEAP1) are offered
  to be combined into one plate with both reads, ready for their ratio
- Label the wells: drag across wells, click a row letter or column number, then give them a sample,
  a treatment and a replicate (the independent experiment); Blank, Standard, Control or Empty wells;
  number samples or replicates across or down; copy wells (Ctrl+C or right-click) and paste them
  elsewhere with their labels, then rename; paste a block of names copied from Excel; save a layout and
  use it on the next plate
- Endpoint reads (e.g. fluorescence) or kinetic reads (absorbance, luminescence): the slope over the
  linear range of each well (found automatically after any lag and before the slowing, the whole run for
  low or background wells, never across a jump of one reading; or dragged on the curves), the steepest
  slope, the area under the curve or the last reading; blanks subtracted
- Ratios of two reads on the same plate or on another plate, matched by well or by sample
- **SEAP:** activity in U/L from the slope of A405 with Lambert–Beer (ε, path length, well and sample
  volume, pre-dilution)
- The result is an ordinary data sheet (Sample, Treatment, Replicate, value; technical replicates
  averaged if you like) that stays linked: change the layout or the analysis and its graphs follow

**Figures:** the **Figure** tab arranges several graphs on one page with panel letters (A, a, A), …),
lines up the plot areas and checks the width against common journal column widths. Panels stay
linked to their graph: change the graph, and the figure follows.

**Methods text:** *Help › Methods and citation text* writes a paragraph describing the current graph
and its statistics, with the software versions, ready to paste into a manuscript.

**App:** a project navigator with all graphs and figures; a gallery of all graphs; an editable data
table with paste from Excel; click a part of the graph to edit it, drag the legend; several graphs
per sheet; a warning before unsaved changes are lost and automatic recovery after a crash; an update
check; light, dark and graphite appearance (or follow the system), undo / redo, a saved default
style, preferences for the start-up graph type and interface size.

## Upgrading from ExPlot 0.8

- **Projects:** open 0.8 projects (`.explt`) with **Open**. The data and the graph, statistics and
  fit settings are carried over. Save them again as 1.0 projects (`.explot`).
- **Colours and fit models:** your own colours and palettes from 0.8 are imported on the first start.
  Your own fit models can be imported in *Curve fit › Models… › Import* (from 0.8's
  `fitting_models.json`).
- **Side by side:** ExPlot 1.0 keeps its settings apart from 0.8, so you can keep both installed and
  switch whenever you like.
- **ExPlot 0.8** stays available: download it from the
  [releases](https://github.com/beyerh/ExPlot/releases) page (version 0.8.2); its code is on the
  `main` branch (tag `v0.8.2`).
- **Updates:** ExPlot checks for a new version when it starts (*Preferences › Check for updates on
  startup*, on by default; *Help › Check for updates* any time). A test version is told about newer
  test versions and final releases; a final version only about final releases.

## Running from source

Python 3.12 is recommended.

```bash
python3.12 -m venv .venv
source .venv/bin/activate          # Windows: .venv\Scripts\activate
pip install -r requirements.txt
python run.py                      # optionally followed by a data or project file
```

Run the tests with `python tests/test_app.py` (and the other `tests/test_*.py`), and check the whole
app with `python run.py --self-test`. How the code is organised is described in
[docs/DEVELOPMENT.md](docs/DEVELOPMENT.md).

## Citing ExPlot

*Help › Methods and citation text* gives a citation with the versions of the libraries ExPlot uses.
Please also name the statistical tests you used (e.g. Welch's ANOVA with Tamhane's T2 comparisons).

ExPlot is built on NumPy, SciPy, pandas, matplotlib, seaborn, statsmodels, scikit-posthocs and
PySide6.
