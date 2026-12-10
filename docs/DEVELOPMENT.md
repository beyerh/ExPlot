# ExPlot 1.0: development notes

How the code is organised and what each part does in detail. The user documentation is
`README.md`; ideas, open points and the comparison with ExPlot 0.8 are in `NOTES.md`.

## Run from source

```bash
python3.12 -m venv .venv
.venv/bin/pip install -r requirements.txt
.venv/bin/python run.py [data.xlsx|csv|tsv|txt|explot]
```

## What it does

**Data** (left): file, sheet, X / categories, value columns (tick several for wide
data), group, and replicate (for SuperPlots). Columns, graph type and replicate
columns ("Experiment", "Donor", "Mouse", …) are guessed when a sheet opens. Each
sheet keeps its own graph settings.

**Transform and normalise** (Format › Data): log10/log2/ln/√/reciprocal of Y; normalise to
% of control, fold change or difference from a control (an X category or a group, taken
within the same category/group and, if chosen, within each replicate experiment); or
0–100% per curve for dose-response data. Applies to the graph, statistics and fits; the
results list what was done. After per-replicate normalisation in a SuperPlot the
control is exactly 100%, so each condition is tested against 100% (one-sample t-tests,
Holm-Šídák). Normalisation is kept per sheet and never carried over to another sheet.

**Graph types**: Bar, Box, Violin, Scatter dot, XY, XY with two Y axes, Histogram,
Heatmap. The graph is drawn at its real print size (cm), with zoom.

**Size and look as in ExPlot**: width × height set the *plot area* (the axes), default
3.8 × 3.8 cm (1.5 in). Tick labels, axis titles, legend, brackets and colour bar add space
around it, so changing the legend never changes the plot, and 3.8 × 3.8 cm gives axes of
equal length. The default style "ExPlot" copies ExPlot 0.8: inward ticks, no ticks under
bars, vertical category labels, legend in one row above the plot, black points
(55 % opaque), black upward error bars, no bar outlines, circles without edges on XY
graphs. Other styles (Classic, Offset axes, Boxed, Grid, Minimal) remain available.

**Format › Graph**: centre (mean/median), error bars (SD, SEM, 95% CI, range, IQR; upward only on bars),
labels with math ($\mu$M), axis ranges and tick spacing, log axes, styles (Classic,
Offset axes, Boxed, Grid, Minimal), colour-blind-safe palettes (Okabe-Ito, Tol) and a
colour per group, filled/light/hollow bars, point and line size, legend position,
font, plot-area size presets, X label angle (vertical, horizontal, angled, auto). Histogram: bins, count /
percent / density, outline, density curve, cumulative. Heatmap: mean per X × group
or a Pearson/Spearman correlation matrix, z-score rows/columns, clustering, values
in cells when they fit.

**Format › Statistics** (Bar, Box, Violin, Scatter dot): t-tests, ANOVA
(ordinary, Welch, repeated measures, Kruskal-Wallis, Friedman), post-hoc tests,
grouped data (separate tests or two-way ANOVA), and the multiple comparisons
**All pairs**, **Each vs control** (Dunnett after one-way ANOVA) or **Selected
pairs**, corrected only for the comparisons made. Brackets or stars above groups.

**SuperPlots** (Lord et al. 2020, J Cell Biol): Scatter dot + a replicate column
shows every value coloured by replicate, replicate means as large symbols, and runs
the statistics on the replicate means (n = experiments, not cells). Paired tests match
conditions by replicate. Example: sheet `SuperPlot_Replicates`.

**Format › Curve fit** (XY): 33 built-in models plus your own (model editor,
formula check, import of ExPlot `fitting_models.json`). Per parameter: start value,
fixed, shared. Shared parameters give a global fit and the extra sum-of-squares F test
"do the groups differ?" (as in Prism). Confidence/prediction bands (ambiguous fits
get no band and a note), curves over the data or the whole axis, group-coloured or
black curves (line styles in the legend), interpolation of unknowns (Y → X, e.g.
ELISA standard curves).

**Figure** tab: several graphs on one page with panel letters (A, a, (A), (a)), columns
and spacing, one font and text size for all panels. Each graph keeps its plot-area size (nothing
is scaled) and the plot areas line up by row and column; the figure is checked against a
journal width (8.5 / 11.4 / 17.8 cm).
Add the current graph, reorder, Edit (opens the panel's graph) and Update. Export as
PDF/SVG/PNG/TIFF or copy. Figures are saved in the project.

**Results** (bottom, `ui/results_view.py`): views Summary, Comparisons, Descriptives, Curve fit
and Full report, built from `StatsResult` and `FitReport` (not from their text). Graph types that
only write a text report (histogram, heatmap, survival, contingency …) show that text. Brackets
carry `explot_comparison` (index into `StatsResult.comparisons`), so a table row can outline its
bracket (`GraphCanvas.mark_comparison`). Copy gives tab-separated tables, Export Excel/CSV.

**Files**: projects (`.explot`, a zip with the data and every sheet's settings,
no code is executed on opening), recent files, undo/redo, copy the graph (300 dpi
image + SVG) for PowerPoint/Word/Illustrator, export PDF / SVG (editable text) /
PNG / TIFF at 300 dpi. Light and dark mode, drag and drop. The mouse wheel scrolls the
panels and changes a list or number only after you clicked it.

## Structure

- `explot/plotting.py`: GUI-free plotting engine (`PlotSpec` → `render(df, spec, fig)`).
- `explot/state.py`: saved graph settings → `PlotSpec` (used by the window, projects and figures).
- `explot/transform.py`: Y transforms and normalisation. `layout.py`: multi-panel figures.
- `explot/curvefit.py`: fitting of several data sets, global fits, F test, interpolation.
- `explot/models.py`: built-in + user model library. `project.py`: project files.
- `explot/core/`: stats, fitting, dataio, models.json (from ExPlot 0.8.2, stats extended).
- `explot/ui/`: main window, panels (graph, statistics, curve fit), model editor, theme.
- `tests/`: `.venv/bin/python tests/test_app.py` (and test_stats / test_fitting / test_dataio /
  test_guess / test_results_view / test_editing / test_updates). `python run.py --self-test` opens
  the example data, draws every sheet, saves and reopens a project and exports a graph.
- `explot/updates.py`: the update check (GitHub releases; test versions also see pre-releases).
- Releases: `.github/workflows/release.yml` builds with `packaging/ExPlot.spec` (PyInstaller) when a
  tag like `v1.0.0-beta.1` is pushed; a tag with a suffix becomes a pre-release, so the repository
  page and ExPlot 0.8's update check stay on 0.8. Settings live in the `ExPlot1` folder (apart from
  0.8's `ExPlot`); preferences under QSettings ("ExPlot", "ExPlot1").
- Data editing: `ui/table_model.py` (`DataFrameModel.change` runs every edit as one undoable step and
  emits `edited`; `MainWindow._data_edited` stores the frame in the book, makes renamed columns
  follow in graphs, previews and figure panels, and redraws). `core/dataio.frame_from_text` reads
  pasted tables. `MainWindow.data_revs` counts edits per sheet (in the gallery's thumbnail key).
- Unsaved changes: `MainWindow.mark_dirty` (edits of a graph or preview, graphs added, renamed,
  moved or deleted, figure edits, data edits); `maybe_save` asks before close and open.
  `autosave` writes `recovery/autosave-<pid>.explot` (+ `.json` meta) under the app-data folder
  every minute while dirty; `offer_recovery` at start opens autosaves of processes that no longer run.

See `NOTES.md` for ideas taken from other software and what is still missing.

**Clipboard** (`ui/clipboard.py`): the formats offered depend on the platform. On macOS Qt only puts
private types on the pasteboard, so the data is written with NSPasteboard through `osascript -l
JavaScript` (com.adobe.pdf, public.svg-image, public.png). Elsewhere Qt's clipboard: SVG as
`image/svg+xml` plus a PNG. EMF (Windows Office vector) is not possible with matplotlib.
