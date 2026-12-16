# ExPlot tutorial

Every picture comes from ExPlot with its built-in example data, so you can follow along: start ExPlot and
click **Example data**. The 36 example sheets open in the navigator on the left, four example plates
open on the Plates tab, and an example run opens on the qPCR tab.

1. [Your first graph](#1-your-first-graph)
2. [Graph types and style](#2-graph-types-and-style)
3. [Statistics](#3-statistics)
4. [Replicates and SuperPlots](#4-replicates-and-superplots)
5. [Curve fitting](#5-curve-fitting)
6. [Plate reader data](#6-plate-reader-data)
7. [qPCR](#7-qpcr)
8. [Figures and export](#8-figures-and-export)

---

## 1. Your first graph

![Start window](img/01_welcome.png)

Open an Excel, CSV or text file (**Open**, or drag it onto the window), or paste cells from Excel with
**File › New sheet from clipboard**. Each sheet of the file becomes a data sheet in the navigator.

![Preview of a sheet](img/01_preview.png)

Click a sheet: ExPlot guesses a graph from the layout of the data and shows a **preview**. The status bar
says what it guessed and why. The **Results** below already show the test that fits this design.

<img src="img/01_data_panel.png" width="360" alt="Columns">

If the guess is not what you want, choose the columns in **Format › Data**:
- **X / categories**: the conditions along the X axis.
- **Values (Y)**: one or more measurement columns.
- **Group by**: a second factor shown in colours (genotype, treatment).
- **Replicate**: the independent experiment, animal or donor (see chapter 4).

![Data table](img/01_table.png)

**Table** shows the data. You can edit cells, paste, and leave values out of the analysis.

<img src="img/01_kept.png" width="220" alt="Kept graph">

**Keep as graph** adds the preview to the project as a graph of its own. A sheet can have many graphs.

## 2. Graph types and style

| Bar | Box | Violin | Scatter dot |
|---|---|---|---|
| <img src="img/02_bar.png" width="200" alt=""> | <img src="img/02_box.png" width="200" alt=""> | <img src="img/02_violin.png" width="200" alt=""> | <img src="img/02_scatter.png" width="200" alt=""> |

Switch the type in **Format › Graph**. Bar, box, violin and scatter dot share the same statistics.

| XY | Survival | Contingency |
|---|---|---|
| <img src="img/02_xy.png" width="260" alt=""> | <img src="img/02_survival.png" width="260" alt=""> | <img src="img/02_contingency.png" width="260" alt=""> |
| **Heatmap** | **Histogram** | **Estimation** |
| <img src="img/02_heatmap.png" width="260" alt=""> | <img src="img/02_histogram.png" width="260" alt=""> | <img src="img/02_estimation.png" width="260" alt=""> |

| Graph | Style | Axes |
|---|---|---|
| <img src="img/02_graph_panel.png" width="260" alt=""> | <img src="img/02_style_panel.png" width="260" alt=""> | <img src="img/02_axes_panel.png" width="260" alt=""> |

- **Graph**: the type, error bars (SD, SEM, 95% CI, range), points and orientation.
- **Style**: colours, fonts and line widths. *File › Save current style as default* uses it for every new
  graph.
- **Axes**: ranges, log scales, ticks, axis breaks and labels.

The plot area has a real print size in cm or inches, so text stays the same size in your figure.

![Gallery](img/02_gallery.png)

**Gallery** shows all graphs of the project side by side. Click one to edit it.

## 3. Statistics

<img src="img/03_stats_panel.png" width="360" alt="Statistics panel">

**Format › Statistics** sets the tests. The defaults are safe for most experiments:
- **Two groups**: Welch's t-test, which does not assume equal SDs.
- **Three or more groups**: Welch's ANOVA, then Dunnett's T3 for the pairs.

Choose **paired** when the same subjects are in every group, **log scale** for effects measured as fold
changes, and **ranks** for clearly skewed data.

![Summary](img/03_results_summary.png)

The **Results** panel has several views:
- **Summary**: the overall result and every comparison.
- **Comparisons** and **Descriptives**: the full tables (Copy pastes them into Excel or Prism).
- **Methods**: a summary of how the graph was made and analysed.

![Comparisons](img/03_results_comparisons.png)

![Methods](img/03_results_methods.png)

The **Methods** view states the tests, corrections, star levels and n, and leaves [brackets] for what only
you know, such as what one value is.

### The Test wizard

Not sure which test fits? **Analyze › Test wizard** asks about your experiment. It shows each answer as a
sketch of your own data, and ends with the test it will run.

| Independent or paired? | Summary |
|---|---|
| <img src="img/03_wizard_1.png" width="400" alt=""> | <img src="img/03_wizard_4.png" width="400" alt=""> |

### Several categories

<img src="img/03_grouped.png" width="300" alt="Grouped graph">

With groups in several categories (for example genotypes in several cell lines), a separate test runs in
each category. The wizard asks how to correct across them, decided by the conclusion you draw:

<img src="img/03_wizard_grouped.png" width="640" alt="Grouped page">

- **No correction**: each category is its own conclusion ("it works in HEK", and separately "in CHO").
- **Family-wise error (Holm-Šídák)**: one conclusion from all categories ("it works in at least one").
- **False discovery rate (Benjamini-Hochberg)**: a list of hits to follow up, as in a screen.
- **Two-way ANOVA**: one model for the whole graph, if the SDs are similar.

### Paired data

<img src="img/03_paired.png" width="400" alt="Paired">

**Paired donors (ratio)**: each donor gave cells for both conditions. The line per donor shows the pairing.
ExPlot uses a ratio paired t-test, because the effect is a fold change.

## 4. Replicates and SuperPlots

![SuperPlot](img/04_superplot_window.png)

Many cells measured in a few experiments are not independent values. Set the experiment column as
**Replicate** (Format › Data):
- The test then compares the **means of the experiments**, so n is the number of experiments, not cells.
- The **SuperPlot** (scatter dot) shows every cell in the colour of its experiment, with the experiment means
  as large symbols (Lord et al. 2020).

| SuperPlot | Bar graph with replicates |
|---|---|
| <img src="img/04_superplot.png" width="380" alt=""> | <img src="img/04_bar_replicates.png" width="260" alt=""> |

In a bar graph with replicates, the bars and error bars show the replicate means too. The points still show
every value.

## 5. Curve fitting

![Curve fit](img/05_fit_window.png)

For an XY graph, tick **Fit a curve** in **Format › Curve fit** and choose a model (here the Four-Parameter
Logistic). Doses spaced by factors get a logarithmic X axis automatically.

<img src="img/05_fit_panel.png" width="360" alt="Fit panel">

- Start values are estimated from the data.
- **Fixed** holds a parameter at its start value.
- **Shared** fits one value for all groups and tests whether the groups differ (extra sum-of-squares F
  test).

![Fit results](img/05_fit_results.png)

**Results › Curve fit** lists the parameters with SE and 95% CI, and R² for each curve. A huge SE or an
interval up to ∞ means the data cannot determine that parameter. Fix it, or add doses where the curve
changes.

## 6. Plate reader data

![Plates](img/06_seap.png)

The **Plates** tab reads plate reader exports (BMG MARS, Tecan, Berthold, generic Excel / CSV). Use
**Import…**, or drop the files on the tab. The example data opens four simulated plates:
- **SEAP kinetic**: absorbance at 405 nm every 2 min. The slope of the linear range becomes SEAP activity
  in U/L.
- **Dual luciferase**: firefly and Renilla, one reading each. Their ratio corrects for transfection.
- **NanoLuc kinetic**: luminescence over 45 min, summarised as the area under the curve. Readings above the
  detector range (OVER) are left out.
- **Light-induced SEAP** (BMG CLARIOstar): the plate behind the *Reporter assay* sheet. Five cell lines
  and constructs, kept dark or under 455 nm light, in 4 experiments with technical duplicates. The
  supernatants were diluted 1:5, as entered under SEAP activity.

**Label the wells**: drag over wells, then set type, sample, treatment and replicate (Layout, on the right):
- The replicate number (r1, r2 … on the wells) is the independent experiment: its own day, culture or
  transfection. n counts it.
- Wells with the same sample, treatment and replicate are technical replicates. The statistics use their
  mean, so they never count as n.
- Clear ▾ removes the replicate, treatment or sample name of the selected wells, or empties them.
- Copy and paste wells, paste names from Excel, or save a layout for the next plate.

![Curves](img/06_seap_curves.png)

Select wells to see their curves. The blue part is the linear range used for the slope. Drag across a curve
to set the range yourself.

| Dual luciferase | NanoLuc |
|---|---|
| <img src="img/06_luciferase.png" width="420" alt=""> | <img src="img/06_nanoluc.png" width="420" alt=""> |

**Analysis** sets the read and the result of each well: the slope of the linear range, the area under the
curve, the maximum, the mean or the time to peak, within a time window if you like. It also sets blank
subtraction, the ratio and the SEAP units. **Create data sheet** makes a sheet with one row per well
(tick *Average technical replicates* for one row per experiment instead). Sample goes along X, treatment
becomes the groups and replicate the replicate. The tests are the same either way.

The sheet stays linked: change the layout, and the sheet and its graphs follow.

**Several plates:**
- **Experiments on separate plates** (the same layout measured on other days): tick *Combine with the
  plates of other experiments* and the other plates. Each plate becomes one experiment (replicate 1, 2,
  3 …) in one sheet with a Plate column, so n is the number of experiments. *Same layout on every plate*
  uses this plate's labels for all of them.
- **Normalising by a read on another plate** (SEAP or a reporter on one plate; luciferase, fluorescence or
  cell number on another): under Ratio, choose that plate and read, matched by the same well or the same
  sample. It works either way round: SEAP in U/L divided by luciferase, or mCherry divided by SEAP. The
  other plate's read is taken as that plate's own analysis gives it (its result, range, blank, SEAP units).
  Ratios are fold changes: in Statistics, *Compare on a log scale* tests them as such, and
  Format › Data › Normalise expresses them relative to the control of each experiment.
- **Any other calculation:** under Calculate, write a formula over the reads, for example
  `Firefly / Renilla * 100`, `(GFP - mCherry) / mCherry`, `log2(Firefly / Renilla)` or
  `SEAP / [Other plate: Firefly]`. The panel lists the names you can use; names with spaces or brackets go
  in `[ ]`. It replaces the ratio, and the formula and a name for the value are kept with the plate.
- The same works in any data sheet: right-click the table › **Calculate a column…**. The column follows
  changes of the columns it uses, also when a plate updates the sheet; its name is shown in italics.

The tests compare the experiment means as independent groups. If the conditions of one experiment were done
together (the same day, culture or transfection), **Use paired tests** in Results compares them within each
experiment instead.

## 7. qPCR

![qPCR](img/07_qpcr.png)

The **qPCR** tab turns the results of a qPCR run into relative expression (fold changes). Export the run
from the instrument software as Excel or CSV. For qPCRsoft (qTOWER), use the results table and, if you
like, the melt temperatures (Tm). Then use **Import…** or drop the files on the tab. The project files
(`.rtpx`) cannot be read. A Tm export of the same run (same date and device) joins the run it belongs to.

New to qPCR? **qPCR guide…** on the tab (also in the Help menu) explains what to export and what to assign
to the wells. It also covers how the analysis works, what the checks mean and how to plan a run.

The example run is simulated: Control and Treated, three biological replicates each, the reference genes
GAPDH and ACTB, and two genes of interest (IL6 up, SOX2 down), all in technical triplicate, with NTC and
no-RT wells.

**Layout.** Select wells (drag, or click a row letter or column number) and say what they hold:
- **Type**: a sample, a control (NTC, no RT), a standard …
- **Sample**: the cDNA.
- **Gene**.
- **Condition**: the group, e.g. Control or Treated.
- **Replicate**: the independent experiment.

Wells with the same sample and gene are technical replicates and are averaged. Names written two ways
(GAPDH and GADPH, Fluc and fluc) would count as two genes: **Check names…** writes them one way. **Show**
colours the wells by Ct or Tm.

**Checks** lists what to look at. Click a line to select its wells. The checks cover:
- technical replicates that differ (SD above 0.5 cycles);
- late Ct (above 35) and wells without a Ct;
- controls that amplify (contamination, or primer dimers if very late);
- wells that melt at another temperature than their gene;
- reference genes that change between conditions.

Nothing is left out by itself. **Exclude wells…** crosses wells out, with the reason, and the result
follows. In the example, one IL6 well of *Treated 2* is off its replicates.

![qPCR analysis](img/07_qpcr_analysis.png)

**Analysis** chooses the reference genes (common ones are ticked for you), the control group and the
amplification efficiency of each gene. Each sample is normalised to its reference genes (their geometric
mean when there are several) and compared with the mean of the control group:
- With 100 % efficiency for every gene this is the ΔΔCt method (Livak & Schmittgen).
- With measured efficiencies (from a standard curve or LinRegPCR) the result is corrected (Pfaffl).

The methods text says which was used.

![qPCR graph](img/07_qpcr_graph.png)

Ct values that are already in a table (pasted from Excel or from another instrument) don't need the tab:
**Analyze › qPCR relative expression from Ct values…** maps the columns and does the same calculation.

**Create data sheet ›** makes a sheet with one row per sample and gene of interest: Ct, ΔCt, ΔΔCt, log2
fold change and fold change. It stays linked to the run, so a change of the layout or the analysis updates
it. The first graph shows the fold change per gene and condition. The statistics compare the logarithms
(log2 fold change, ΔΔCt), which is right for fold changes. With *Replicate* named, n is the number of
biological replicates, not wells.

## 8. Figures and export

![Figure](img/08_figure.png)

A **figure** puts several graphs on one page as panels A, B, C…:
- Fit the page to a journal column width.
- Set one font and text size for all panels.
- Match the Y ranges of panels that show the same quantity.

Each panel stays linked to its graph, so editing the graph updates the figure.

**Export graph** writes PDF, SVG, PNG or TIFF at the real size. **Save project** keeps the data, all graphs,
figures and plates in one `.explot` file.

---

*The pictures are made by `docs/tutorial/make_screenshots.py` from the example data. Rerun it after a
change to the interface.*
