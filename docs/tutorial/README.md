# ExPlot tutorial

Every picture comes from ExPlot with its built-in example data, so you can follow along: start ExPlot and
click **Example data**. The 36 example sheets open in the navigator on the left, and three example plates
open on the Plates tab.

1. [Your first graph](#1-your-first-graph)
2. [Graph types and style](#2-graph-types-and-style)
3. [Statistics](#3-statistics)
4. [Replicates and SuperPlots](#4-replicates-and-superplots)
5. [Curve fitting](#5-curve-fitting)
6. [Plate reader data](#6-plate-reader-data)
7. [Figures and export](#7-figures-and-export)

---

## 1. Your first graph

![Start window](img/01_welcome.png)

Open an Excel, CSV or text file (**Open**, or drag it onto the window), or paste cells from Excel with
**File › New sheet from clipboard**. Each sheet of the file becomes a data sheet in the navigator.

![Preview of a sheet](img/01_preview.png)

Click a sheet: ExPlot guesses a graph from the layout of the data and shows a **preview**. The status bar
says what it guessed and why. The **Results** below already show the test that fits this design.

![Columns](img/01_data_panel.png)

If the guess is not what you want, choose the columns in **Format › Data**:
- **X / categories**: the conditions along the X axis.
- **Values (Y)**: one or more measurement columns.
- **Group by**: a second factor shown in colours (genotype, treatment).
- **Replicate**: the independent experiment, animal or donor (see chapter 4).

![Data table](img/01_table.png)

**Table** shows the data. You can edit cells, paste, and leave values out of the analysis.

![Kept graph](img/01_kept.png)

**Keep as graph** adds the preview to the project as a graph of its own. A sheet can have many graphs.

## 2. Graph types and style

| Bar | Box | Violin | Scatter dot |
|---|---|---|---|
| ![](img/02_bar.png) | ![](img/02_box.png) | ![](img/02_violin.png) | ![](img/02_scatter.png) |

Switch the type in **Format › Graph**. Bar, box, violin and scatter dot share the same statistics.

| XY | Survival | Contingency |
|---|---|---|
| ![](img/02_xy.png) | ![](img/02_survival.png) | ![](img/02_contingency.png) |
| **Heatmap** | **Histogram** | **Estimation** |
| ![](img/02_heatmap.png) | ![](img/02_histogram.png) | ![](img/02_estimation.png) |

| Graph | Style | Axes |
|---|---|---|
| ![](img/02_graph_panel.png) | ![](img/02_style_panel.png) | ![](img/02_axes_panel.png) |

- **Graph**: the type, error bars (SD, SEM, 95% CI, range), points and orientation.
- **Style**: colours, fonts and line widths. *File › Save current style as default* uses it for every new
  graph.
- **Axes**: ranges, log scales, ticks, axis breaks and labels.

The plot area has a real print size in cm or inches, so text stays the same size in your figure.

![Gallery](img/02_gallery.png)

**Gallery** shows all graphs of the project side by side. Click one to edit it.

## 3. Statistics

![Statistics panel](img/03_stats_panel.png)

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
| ![](img/03_wizard_1.png) | ![](img/03_wizard_4.png) |

### Several categories

![Grouped graph](img/03_grouped.png)

With groups in several categories (for example genotypes in several cell lines), a separate test runs in
each category. The wizard asks how to correct across them, decided by the conclusion you draw:

![Grouped page](img/03_wizard_grouped.png)

- **No correction**: each category is its own conclusion ("it works in HEK", and separately "in CHO").
- **Family-wise error (Holm-Šídák)**: one conclusion from all categories ("it works in at least one").
- **False discovery rate (Benjamini-Hochberg)**: a list of hits to follow up, as in a screen.
- **Two-way ANOVA**: one model for the whole graph, if the SDs are similar.

### Paired data

![Paired](img/03_paired.png)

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
| ![](img/04_superplot.png) | ![](img/04_bar_replicates.png) |

In a bar graph with replicates, the bars and error bars show the replicate means too. The points still show
every value.

## 5. Curve fitting

![Curve fit](img/05_fit_window.png)

For an XY graph, tick **Fit a curve** in **Format › Curve fit** and choose a model (here the Four-Parameter
Logistic). Doses spaced by factors get a logarithmic X axis automatically.

![Fit panel](img/05_fit_panel.png)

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
**Import…**, or drop the files on the tab. The example data opens three simulated plates:
- **SEAP kinetic**: absorbance at 405 nm every 2 min. The slope of the linear range becomes SEAP activity
  in U/L.
- **Dual luciferase**: firefly and Renilla, one reading each. Their ratio corrects for transfection.
- **NanoLuc kinetic**: luminescence over 45 min, summarised as the area under the curve. Readings above the
  detector range (OVER) are left out.

**Label the wells**: drag over wells, then set type, sample, treatment and replicate (Layout, on the right):
- Wells with the same sample, treatment and replicate are technical replicates and are averaged.
- The replicate number is the independent experiment.
- Copy and paste wells, paste names from Excel, or save a layout for the next plate.

![Curves](img/06_seap_curves.png)

Select wells to see their curves. The blue part is the linear range used for the slope. Drag across a curve
to set the range yourself.

| Dual luciferase | NanoLuc |
|---|---|
| ![](img/06_luciferase.png) | ![](img/06_nanoluc.png) |

**Analysis** sets the read, the metric, blank subtraction, the ratio and the SEAP units. **Create data
sheet** makes a sheet of the results, with sample along X, treatment as groups and replicate as the
replicate. The sheet stays linked: change the layout, and the sheet and its graphs follow.

## 7. Figures and export

![Figure](img/07_figure.png)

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
