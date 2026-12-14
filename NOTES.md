# Notes: ideas from other software, open items

## Taken from other tools (done)

| Idea | From | In ExPlot |
|---|---|---|
| Each vs control (Dunnett), selected pairs with fewer corrections | GraphPad Prism | Statistics › Multiple comparisons |
| Stars above groups instead of brackets | Prism | Statistics › On the graph |
| Global fit with shared parameters, extra sum-of-squares F test | Prism | Curve fit › Shared |
| Fix parameters, start values, "ambiguous" fits without band | Prism | Curve fit › Parameters |
| Interpolate unknowns from a standard curve | Prism | Curve fit › Interpolate |
| SuperPlots (replicate-aware plots and statistics) | Lord et al. 2020; SuperPlotsOfData | Data › Replicate |
| Median + IQR, 95% CI error bars, all points shown | PlotsOfData, estimation-statistics practice | Graph › Centre / Error bars |
| Normality tests with the frequency distribution | Prism | Histogram results |
| Clustered, z-scored heatmaps | R pheatmap / Morpheus | Heatmap options |
| Journal column widths, real print size, editable SVG text | Journal guidelines (Nature, Cell, Science) | Graph › Text and size |
| Colour-blind-safe palettes | Okabe & Ito; Paul Tol | Graph › Colours |
| Projects with data + settings per sheet | Prism project files | File › Save project |
| Transform / normalise (% of control, fold change, 0–100%) | Prism Transform, Normalize | Data › Transform and normalise |
| Each experiment normalised to its own control, then tested against 100% | common practice in cell biology | SuperPlot + normalise |
| Multi-panel figures with panel letters, one font | Prism layouts; journal figure guidelines | Figure tab |

## Worth adding next

Done since this list was first written: estimation plots, survival curves, contingency tables,
linear regression / correlation on XY graphs, methods text, the editable data table with paste
from the clipboard, unsaved-changes warning and autosave.

- **Two-way ANOVA options**: repeated measures (mixed model), Tukey within rows/columns,
  interaction plots.
- **Weighting** (1/Y²) and parameter bounds in curve fitting; residual plot; AIC model comparison.
- **Figure layouts, next steps**: free placement and size per panel (drag in the preview), text and
  image panels (e.g. a microscopy image or a scheme), undo for figure edits.
- **Normalise, next steps**: baseline subtraction (time 0), normalising to a value column (e.g. GAPDH
  for Western blots), and ΔΔCt for qPCR.
- Secondary tick labels; category order and labels by drag and drop.
- **Data table, next steps**: fill down / series, sort, a column formula (e.g. log of another column),
  and undo of data edits in the window's history (it is kept per table today).
- **Packaging** of ExPlot: macOS/Windows/Linux builds (PyInstaller works well with PySide6),
  tested on Windows and Linux (copy formats, recovery folder, shortcuts).

## ExPlot 0.8 features (parity)

Now in ExPlot: Y-axis break; horizontal graphs; shaded X / Y ranges and the tolerance band;
error bars from a column; category order, hiding and renaming; legend columns and inside / bottom
positions; bar width, cap width, outline, error-bar colour; point colour, opacity, jitter; marker
shapes per group on XY; heatmap colour range, number format, inverted colours; saved default style
(Edit › Save current style as default); opening ExPlot `.explt` project files (settings, embedded
data, categories, statistics, fit, palette and colour); rich axis labels (`$...$` with an editor:
super/subscript, bold, italic, Greek, symbols, units); ExPlot's colours (Black without groups,
Viridis with groups, all ExPlot palettes) and your own palettes and colours, kept in
`palettes.json`. ExPlot 0.8's own palettes and colours (custom_*.json) are taken over the first time.
Significance stars default to 120 % of the font size (ExPlot 0.8 drew them at a fixed 12 pt).

Dragging the legend with the mouse is back (and clicking any part of the graph opens its settings).
Still missing: secondary-Y options from ExPlot (marker per axis),
heatmap colour-bar width.

## New graph types (beyond ExPlot 0.8)

- Contingency tables (`kinds/contingency.py`): stacked / grouped bars of counts or percentages; Fisher's
  exact test with odds ratio and relative risk (2 × 2), chi-square with Cramér's V (Monte Carlo p when
  expected counts are small), pairwise tests with Holm-Šídák, goodness of fit to an expected ratio.
- Survival (`kinds/survival.py`): Kaplan–Meier curves, censor marks, log-log confidence bands, median
  survival, number at risk, log-rank or Gehan-Breslow-Wilcoxon, Cox hazard ratio (Efron ties), pairwise
  tests. Checked against Gehan's leukaemia data (log-rank χ² 16.79).
- Estimation plots (`kinds/estimation.py`): Cumming and Gardner–Altman layouts, mean / median
  difference or Hedges' g; t / noncentral t intervals with the t-test p (BCa bootstrap and permutation p for
  medians), paired by the Replicate column.
- Straight-line fits: slope test, Pearson and Spearman correlation, ANCOVA comparison of slopes and
  elevations (matches statsmodels).
- Sample sheets: Embryo phenotypes, Genetic cross (counts), Fly lifespan, Paired animals.

## Second parity round (old settings audit)

- Format panel split into Graph / Axes / Style tabs (plus Statistics and Curve fit).
- Y-axis break: gap size, share of the upper part, marks (Connected / Diagonal / None).
- Minor ticks per axis; custom axis marks (value, own label, optional dashed line).
- XY: symbol (circles / squares / triangles / diamonds / different shapes), open symbols, line style,
  lines in black, error as bars, shaded band or both.
- XY two Y axes: any number of series, chosen series on the right, own label / range / step / minor /
  log, symbols, axis colouring.  Old projects with a secondary axis open as this type.
- Rest of the audit, done: log base (10 / 2 / e), frame and grid switches, point symbol and free point
  colour, violin inner (quartiles / box / none), grey and white bar outlines, tolerance band X range and
  mean text, one error column per Y column, stacked histograms and opacity, heatmap cell value (mean /
  median / sum / count), number size and colour bar width, fit band colour, Preferences (graph type and
  zoom at start, maximised window, interface size), statistics guide, methods and citation text.
- Check for updates: at start (preference, on by default) and in Help; test versions also see pre-releases.

## Bug fixed in the old ExPlot (uncommitted in the ExPlot repository)

- XY graph with "Use statistics" switched on (for example kept on from a bar graph): significance
  brackets were drawn across the log X axis and the exported image became about 91 000 pixels wide.
  Fixed in explot.py: brackets only on bar, box and violin graphs (export now 647 px wide).

## Structure (1.0)

- `explot/settings.py`: every graph setting described once (key, default, widget, conversion,
  style). The panels, the drawing code, the default style and the project files read it;
  `tests/test_settings.py` checks them against it. A new setting: add a row there, a widget in
  `ui/panels.py` with the same name, and a PlotSpec field.
- Project files (`project.py`) carry a format version (2: several named graphs per sheet, figure
  panels linked to a graph by id) and the app version. Older files are upgraded when opened
  (`upgrade_state`); files from a newer version are refused with a clear message.
- The navigator (`ui/navigator.py`) shows the project; the window owns it (`graphs`, `graph_order`,
  `draft`). Clicking a sheet shows its preview (`draft`, `_enter_draft()`: a copy of the sheet's
  latest graph, or a first guess); it never writes into a graph and joins the project only with Keep
  as graph. Clicking a graph edits that graph. A changed preview is remembered per sheet
  (`previews`, saved in the project) when the user goes elsewhere; Reset drops it.
- The gallery (`ui/gallery.py`, click the Graphs heading) draws thumbnails one at a time and keeps
  them until the graph changes. Figures are created, renamed and deleted in the navigator only.
- Still worth doing: splitting `plotting.py` and `ui/panels.py` by graph type; deriving the
  greying-out rules (which option applies to which graph type) from the settings table.
