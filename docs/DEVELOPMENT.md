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
Bar outlines (bars and contingency bars) are drawn inside the bar, clipped to it at twice the line
width (`plotting.inside_edges`), so the outer edge is exactly the value and the width; checked
against Prism 9.5, which does the same (bars of 50 with 6 / 3 pt borders and none: outer tops all at
50.0, white borders inside too, shortening the bar to 47.9). A centred edge made bars half a line
width too tall. There is no white outline: it could only make the bar look shorter; gaps come from
the bar width (projects from before 1.0 with a white outline open without one). Box and violin
edges stay centred: they are read as lines, like the median. Error bands have no outline.
Axis titles (`_wrap_titles`): a typed `\n` breaks the line, and a title longer than 1.15× its axis
wraps at the axis length (never inside `$math$`). `_content_bbox` adds the full extent of the titles
to the figure size: matplotlib's tight bbox leaves out their long direction, which cut long titles.
Tick numbers: `number_formatter` (NUMBER_FORMATS, decimals); "Common factor" is matplotlib's
ScalarFormatter with the power always taken out. New data (an opened or pasted sheet without graphs)
keep the look of the graph on screen but start with the `settings.DATA_KEYS` (titles, ranges, steps,
marks, breaks, shaded ranges) and the curve fit off. A failing fit never stops the graph: the error
goes to the fit results (a parameter CI that overflowed, e.g. an EC50 the data do not determine, used
to raise and leave the graph empty).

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
conditions by replicate. Example: sheet `Cells from 4 experiments`.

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
- `explot/plates/`: plate reader data without Qt. `model.py` (`Plate`: reads and the well layout;
  `Read`: a DataFrame time × wells, one row for endpoint reads), `readers.py` (finds wells listed down or
  across, split Well Row / Col, plate grids, kinetic time or cycle rows, MARS contents; old BIFF2 .xls
  through xlrd (Berthold); blanks inferred from the reader's blank correction; detector ceilings masked;
  duplicate sheets dropped; `load(path)`, `from_frame(df)`, `doubts(plate)` for the import check,
  `pairs` / `combine` for reporter files saved apart), `analysis.py` (`linear_range`: quadratic fits of all windows, the longest window whose
  rate is within `max_change` of a cautious reference rate and whose scatter matches the reader's noise;
  the whole run for low wells; no window across a one-reading jump; a plateau is flagged;
  `compute(plates, spec)` → sheet, per-well details, notes; SEAP U/L = slope / (ε·path) · 10⁶ · well
  volume / sample volume · dilution). `ui/plates_page.py`: the Plates tab (view 4); its state is
  `project_state()["plates"]` (plates as JSON and one analysis spec per plate id). The sheet it makes is
  replaced through `MainWindow.put_sheet`, so the sheet's graphs keep their settings.
- `tests/`: `.venv/bin/python tests/test_app.py` (and test_stats / test_fitting / test_dataio /
  test_guess / test_results_view / test_editing / test_updates / test_plates / test_advice / test_settings).
  `test_drawing` checks every drawn value (bars, error bars, quartiles, whiskers, bands, survival steps) against
  an independent computation; `test_guidance` checks that the methods text names what ran and that one-click
  hints change the analysis and stay applied; `test_robustness` runs every graph type and test option on messy
  sheets (text, infinities, constant groups, n = 1, log axes with zeros, 50 categories, 20,000 rows). `python run.py --self-test` opens
  the example data, draws every sheet, saves and reopens a project and exports a graph.
- `explot/provenance.py`: which package function computes each test (shown in Statistical Details, the
  exported tables, the methods text and the reports of contingency, survival and fits) and the package
  versions (also stored in saved projects). A new test name needs a rule there:
  `test_every_test_names_how_it_was_computed` fails otherwise.
- `tests/reference_r/round2/`: 73 more data sets in many designs (2-6 groups, n 3-30, unequal spreads,
  skewed and tied data, paired and repeated measures, two-way and split-plot designs, ...). The differences
  left there are listed in `test_reference_r.py` with their cause (R's ptukey at df < 3, pmvt/qmvt simulation,
  Grubbs' P above 1). Rank tests: exact P without ties (n < 50), exact P of the tied ranks with ties (as
  R 4.6). Zero differences: dropped first (Wilcoxon's method, Prism's and SciPy's default) or ranked
  (Pratt, R 4.6's method), as chosen under "Zero differences".
- Simulation round (data sets with known truth, n = 3-6 and up; false-positive rates against ±3 binomial SE,
  interval coverage): the t-tests, ANOVAs, Tukey, Dunnett, Dunnett's T3, Games-Howell, two-way ANOVA with
  one family per graph, curve-fit parameters, bands and F test, contingency and FDR hold their nominal
  rates; p-values do not change when the data are scaled or shifted. Fixed after it:
  - CIs of two-group tests and post-hoc tests now follow the significance level (were always 95 %) and are
    labelled with it ("99% CI").
  - Spearman p: exact (all orderings) up to 9 pairs; the t approximation gave 8.5 % false positives at n = 4-5.
  - Estimation plots: the mean difference uses the Welch (or paired) t interval with the t-test p, Hedges' g
    of independent groups the noncentral t interval; the BCa bootstrap covered only 82-88 % at n = 3-6.
    The median difference keeps BCa and says so when there are fewer than 10 values per group.
  - Two-way RM comparisons use the error of each X category alone (df = subjects − groups); the pooled
    within-cell error gave family-wise error 0.08-0.12 when the scatter grows over X.
  - Hazard ratio: Cox model (Efron ties, = R coxph) instead of the log-rank one-step estimate, which is biased
    away from 1 (CI coverage 0.89 at HR 4).
  - EC50, Km, Ki, KD (and the 4PL/5PL C): CI on the log scale, asymmetric and above 0 (the symmetric CI
    reached below 0 in about half of noisy fits).
  - AUC of the mean curve: Welch-Satterthwaite df (Prism's Σ(n − 1) covered 93.5 %).
  - One-sample tests: a one-sided test gets a one-sided bound; notes say that CIs next to Holm-Šídák p-values
    are per test. A missing p stays missing after Šídák (was shown as 1). Paired differences are rounded to
    decimal places (no 1.9000000000008 in the output).
  Expected, not changed: pooled-variance tests are liberal when the smallest group has the largest SD (use
  Welch-type tests instead); Welch-type tests run a little above 5 % at n = 3; exact rank tests cannot reach
  p < 0.05 with 3 vs 3; Kaplan-Meier median CIs undercover at n = 5; per-category families raise the
  graph-wide error by design.
- Stress test before beta.4: 10 biology-like data sets (qPCR Ct with Undetermined, skewed counts with zeros,
  % of control, tumour volumes over days with a dropout, dose-response with dose 0, a constant group,
  ragged wide columns, values near 1e9 and 1e-9, survival, contingency) in 5 text dialects × 4 encodings,
  pasted, and as xlsx; every test, ANOVA, post-hoc, grouped option, both families, alpha 0.05 / 0.01 and a
  one-sided alternative (1 800 analyses), every graph type with log axes and statistics. Checked: no
  crash, p in [0, 1], adjusted p ≥ raw p, CI around its estimate, a missing p always explained. It found
  the UTF-16, missing-marker and semicolon-paste import gaps and an unexplained missing p (two-way RM at a
  category without scatter), all fixed.
- GraphPad Prism 9.5 as a black box (data sets run through Prism scripts, its result sheets compared):
  - Mann-Whitney (34 sets, 3-130 per group, tied and untied): P, Hodges-Lehmann estimate and CI and the CI's
    reported level agree to 10 digits. As Prism: exact P (tied ranks included) when the smaller group has
    at most 100 values; the two-sided P counts rank sums at least as far from the mean as observed
    (StatXact's definition; R doubles the smaller tail, which is the same only without ties); the
    Hodges-Lehmann CI is the narrowest with at least 95 %, its exact level is reported, and when 95 % cannot
    be reached the CI is the smallest to largest difference.
  - One-way (11 sets, 3-6 groups, 435 comparisons): Tamhane T2 and Dunn agree to 10 digits. Tukey, Dunnett
    and Games-Howell differ by Prism's precision only (up to 1e-5 relative for Tukey; Prism's Dunnett P has
    about 5 correct digits, R's pmvt at 1e-10 matches ExPlot; Prism's studentized range, like R's ptukey,
    is off below 3 df, ExPlot matches a 20-digit integration). Dunnett's T3 differs by design: Prism rounds
    the Welch df to a whole number (as Dunnett's 1980 tables), ExPlot uses the Welch df itself; with small
    groups this changes P (e.g. df 2.57: Prism 0.0010, ExPlot 0.0023).
  - Wilcoxon matched pairs (30 sets, 3-199 pairs, with ties and zero differences, both zero rules): P agrees
    to 10 digits. This found a bug: b − a of decimal data carries floating-point noise that split equal
    differences into different ranks; `paired_differences` now snaps them to 12 significant digits of the
    data's scale (paired and one-sample Wilcoxon). Prism's CI under "Median of differences" is the sign-test
    (binomial) CI of the plain median; ExPlot reports the Hodges-Lehmann median of the differences with the
    signed-rank CI, the estimate that belongs to the test.
  - Two-way ANOVA, groups compared within each category (4 sets, 2-4 categories, 2-4 groups, unequal n):
    Tukey per category and Šídák over all comparisons agree to Prism's precision (P to 2e-5 relative, CI
    to 1e-9). Dunnett per category: ExPlot agrees with R mvtnorm's exact integral to 1e-8; Prism's P is up
    to 4 % off with unequal n (it does not use the exact correlation of the comparisons). "One family for
    the graph" differs by design: for all pairs or each vs control, Prism switches to Šídák over every
    comparison; ExPlot keeps Tukey/Dunnett within a category and Šídák-adjusts over the categories, which
    also holds the family-wise error (the categories share only the residual MS) and has more power. With
    two groups per category Prism's ClearTable/Import resets the comparison options of these sheets, so
    those sets were not compared.
  - Repeated measures one-way, Greenhouse-Geisser (7 sets, 3-5 groups, 4-15 subjects): paired t-tests with
    Šídák agree with Prism (P to 3e-6 relative, CI to 4e-9); Prism also uses each pair's own SE and df.
  - Friedman + Dunn (7 sets): Prism's Dunn uses the Friedman rank sums (z = ΔR / √(n k (k+1)/6),
    Bonferroni). ExPlot ran the unblocked Kruskal-Wallis Dunn here (with a warning); "Dunn's test" after a
    Friedman test is now the blocked version and agrees with Prism to 1e-6.
  - Missing values in repeated measures (7 one-way, 5 split-plot sets with ~10 % of the cells removed):
    Prism switches to a REML mixed model ("It depends"). ExPlot now does the same (`explot/core/mixed.py`:
    random intercept per subject, Satterthwaite df, type III contrasts as lmerTest anova()) instead of
    dropping the subjects with gaps. F, variance components and df agree with R lmerTest to 1e-6, and the
    emmeans contrasts of the split-plot model to 1e-6; F agrees with Prism. Prism's df differ by design:
    it uses the whole-number residual df, and in one-way designs a Greenhouse-Geisser epsilon estimated from
    the incomplete data (e.g. 0.029 for one set), for which there is no accepted method. The comparisons
    keep ExPlot's rules with complete data: one-way, paired t-tests on the subjects measured in both
    groups (df as Prism; Prism mixes the means of all values with the paired SE, so its P differs where a
    pair has a gap); split-plot, the error of each X category from the subjects measured there.
    Friedman tests and paired two-group tests still need complete subjects; the notes now say how many
    were left out (before, the one-way paths dropped them silently).
- Log scale (`log_scale`): `calculate_statistics` takes the natural log of the values before any test and
  `_back_from_log` turns location differences and their CIs back into ratios (group 1 / group 2) and gives
  the descriptives of the original values with geometric mean and SD. Rank differences are left alone (a
  log does not change ranks); the ratio paired t-test is not logged twice. Checked against R on SEAP
  reporter data (4 constructs × 3 light conditions, n = 3): `lm(log(v) ~ c*g)` type III F and emmeans
  Tukey ratios per construct agree to 1e-6, Welch `t.test(log(v) ~ g)` to 1e-8. `advice.spread` relates
  log SD to log mean over all cells (slope 0.6–1.4, r ≥ 0.7, means spanning ≥ 3-fold, all values > 0:
  multiplicative, suggest the log scale; slope < 0.3: additive, question a log scale that is on). With the
  log scale on, the SD-based hints use the log SDs and name the cell with the largest one: in the SEAP data
  the construct at the assay background (CV 14–26 % against 6–15 %) still spreads 4.7-fold on the log
  scale.
  - Split-plot with complete data: F and P agree with Prism (sphericity assumed) and R.
- Instrument exports (`dataio.locate_table`, `read_excel_sheet`): files with metadata above the table
  (QuantStudio, Gen5, Tecan, CFX), `[Results]` sections, summary rows (Mean, SD …) below the data,
  row-number columns (ImageJ) and 96/384-well plate grids (turned into Row, Column, Well, Value) are read
  as their table; plain tables read exactly as before (all sample sheets compared). Open/Import say what
  was detected.
- `tests/reference_r/`: the same data analysed by R 4.6 (`r_side.R`, results in `r_results.json`);
  `tests/test_reference_r.py` compares ExPlot with them without needing R. Prefer a SciPy, statsmodels or
  scikit-posthocs function over own code where one exists and agrees with R; scikit-posthocs 0.11's
  Tamhane T2 does not (P values too small for 4+ groups), so ExPlot keeps its own.
- `explot/updates.py`: the update check (GitHub releases; test versions also see pre-releases).
- Releases: `.github/workflows/release.yml` builds with `packaging/ExPlot.spec` (PyInstaller) when a
  tag like `v1.0.0-beta.1` is pushed; a tag with a suffix becomes a pre-release, so the repository
  page and ExPlot 0.8's update check stay on 0.8. Settings live in the `ExPlot1` folder (apart from
  0.8's `ExPlot`); preferences under QSettings ("ExPlot", "ExPlot1").
- Data editing: `ui/table_model.py` (`DataFrameModel.change` runs every edit as one undoable step and
  emits `edited`; `MainWindow._data_edited` stores the frame in the book, makes renamed columns
  follow in graphs, previews and figure panels, and redraws). `core/dataio.frame_from_text` reads
  pasted tables (tab, comma or semicolon separated). Files and pastes: UTF-8, cp1252 or UTF-16 (Excel
  "Unicode text"); cells such as "n.d.", "NA", "Undetermined" (qPCR) or "#DIV/0!" in a column of numbers
  become empty (`dataio.MISSING_MARKERS`, also applied to Excel sheets), so the column stays numeric.
  `MainWindow.data_revs` counts edits per sheet (in the gallery's thumbnail key).
- Unsaved changes: `MainWindow.mark_dirty` (edits of a graph or preview, graphs added, renamed,
  moved or deleted, figure edits, data edits); `maybe_save` asks before close and open.
  `autosave` writes `recovery/autosave-<pid>.explot` (+ `.json` meta) under the app-data folder
  every minute while dirty; `offer_recovery` at start opens autosaves of processes that no longer run.

See `NOTES.md` for ideas taken from other software and what is still missing.

**Clipboard** (`ui/clipboard.py`): the formats offered depend on the platform. On macOS Qt only puts
private types on the pasteboard, so the data is written with NSPasteboard through `osascript -l
JavaScript` (com.adobe.pdf, public.svg-image, public.png). Elsewhere Qt's clipboard: SVG as
`image/svg+xml` plus a PNG. EMF (Windows Office vector) is not possible with matplotlib.

## Example data and tutorial

- `sample_data/make_example_data.py` rebuilds `example_data.xlsx` (fixed seeds: the same file every run).
- `sample_data/make_example_plates.py` rebuilds the simulated plate reader exports in `sample_data/plates/`
  and `layouts.json`, the layout and analysis ExPlot applies when it opens them (Example data, or Plates ›
  Open example plates). They are simulated; never put real lab data there.
- `docs/tutorial/README.md` is the tutorial (Help › Tutorial opens it on GitHub). Its pictures are made by
  `.venv/bin/python docs/tutorial/make_screenshots.py` (optionally with chapter names: `statistics plates`)
  from the example data with Qt's test settings; rerun it before a release when the interface changed.

