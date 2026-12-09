# ExPlot

A cross-platform Python/Tkinter app to plot data from Excel (`.xlsx`/`.xls`), CSV (`.csv`), and TSV (`.tsv`/`.txt`) files using *seaborn* and *matplotlib*, featuring theming with ttkbootstrap. Developed with Claude 3.7 / 4.5 Sonnet, Claude Opus 4.6, Cascade Base, SWE-1, and GPT-4.1 / GPT-5.2 using Windsurf.

No warranty is given or implied. Use at your own risk and after testing and validation of functionality.

![ExPlot](img/ExPlot.png)

Demo video (ExPlot version 0.7.5):

https://github.com/user-attachments/assets/fe1fece0-aa67-49ea-b91b-0498f7f278af

# macOS Installation & First Launch

ExPlot is ad-hoc signed (not notarised by Apple), so macOS Gatekeeper will block it on first launch.

## Installation Steps

1. **Download** the DMG file for your Mac architecture
2. **Open the DMG** and drag `ExPlot.app` to the **Applications** folder
3. **Eject the DMG**

## First Launch (Required Once)

When you first try to open ExPlot from Applications, macOS will show:

> **"ExPlot Not Opened"**
> Apple could not verify "ExPlot.app" is free of malware that may harm your Mac or compromise your privacy.

**To allow ExPlot to run:**

1. Go to **Privacy & Security** (or **Security & Privacy**)
2. Scroll down and click **"Open Anyway"** (or **"Allow"**)

# Linux Installation

Download `ExPlot_v<version>_Linux_x86_64.AppImage` from the [releases](https://github.com/beyerh/ExPlot/releases) page, make it executable and start it:

```bash
chmod +x ExPlot_v*_Linux_x86_64.AppImage
./ExPlot_v*_Linux_x86_64.AppImage
```

It runs on x86_64 distributions with glibc 2.35 or newer (e.g. Ubuntu 22.04+, Debian 12+, Fedora 36+) and needs no installation. To add it to the application menu, use a tool such as Gear Lever or AppImageLauncher. `./ExPlot_v*.AppImage --check-fonts` reports whether the interface text is drawn with smooth fonts.

# Data structure

Provide an Excel file with one or several sheets, or a CSV/TSV file, for the data sets to be plotted. The data should be in one of the following formats:


| x_category | y_value | group   |
| ------------ | --------- | --------- |
| A          | 1       | Treated |
| A          | 2       | Treated |
| A          | 3       | Treated |
| A          | 8       | Control |
| A          | 6       | Control |
| A          | 7       | Control |
| B          | 14      | Treated |
| B          | 15      | Treated |
| B          | 13      | Treated |
| B          | 21      | Control |
| B          | 22      | Control |
| B          | 21      | Control |

The *group* column can be used to plot data as grouped elements. The *x_category* column contains the categories to be plotted on the x-axis, the *y_value* column contains the values to be plotted on the y-axis, and the *group* column contains the categories to be used for grouping data. Alternatively, provide several *y_value* columns, each with a different name. Instead of a single *group* column, you can provide multiple *y_value* columns, each with a different name:


| x_category | Treated | Control |
| ------------ | --------- | --------- |
| A          | 1       | 8       |
| A          | 2       | 6       |
| A          | 3       | 7       |
| B          | 14      | 21      |
| B          | 15      | 22      |
| B          | 13      | 21      |

Rows with identical x_categories will be averaged and used to derive error estimates, or they might be plotted as individual data points. The *group* column can be used to plot data as grouped elements.

# Features

- **Plot Types**: Bar graphs, Box plots, Violin plots, Strip plots, XY plots, Histograms, Heatmaps
- **Secondary Y-Axis**: Plot selected columns or groups on a second Y axis (XY overlay and grouped data)
- **Data Viewer**: Browse and inspect loaded data in a spreadsheet-like interface
- **Curve Fitting**: Predefined and custom models, fitted per group (in `explot_fitting.py`, following GraphPad Prism):
  - Hold any parameter at a constant value (**Fix**), e.g. the baseline at the control mean or a Hill slope at 1
  - **Estimate from data** computes starting values from the plotted data; every fit also tries them automatically
  - Confidence or prediction bands (68/90/95/99%) from the full covariance matrix with a t-multiplier;
    no band is drawn for ambiguous fits
  - Results list each parameter ± SE with 95% CI, R², Sy.x and DF, and warn about poorly determined or
    strongly correlated parameters
- **Statistical Tests**:
  - **Parametric**: Student's t-test, Welch's t-test, Paired t-test
  - **Non-parametric**: Mann-Whitney U, Wilcoxon signed-rank
  - **ANOVA**: One-way, Welch's, Repeated measures
  - **Non-parametric ANOVA**: Kruskal-Wallis H test, Friedman test
  - **Post-hoc**: Tukey's HSD, Games-Howell, Tamhane's T2, Scheffe's, Dunn's (Bonferroni), Conover's (Holm), Nemenyi
  - **Grouped data**: by default the selected t-test (2 groups) or ANOVA + post-hoc test (3+ groups) is run
    within each category, with Holm-Šídák correction of the two-group p-values across categories.
    Alternatives: uncorrected (projects saved with older versions keep this), or a two-way ANOVA (Type III) +
    Šídák-adjusted comparisons (pooled error; ExPlot warns if a Brown-Forsythe test shows unequal variances).
  - All tests run once in `explot_stats.py`; the graph annotations and the **Statistical Details** window
    read the same result, so the asterisks and numbers always agree. Statistical Details lists the tests
    actually run, all p-values, statistics, df, differences with 95% CI, effect sizes, descriptive
    statistics and the asterisk lookup table (Prism levels at α = 0.05: `*` ≤0.05, `**` ≤0.01,
    `***` ≤0.001, `****` ≤0.0001), and can be copied or exported to Excel/CSV.
  - Paired tests, repeated measures ANOVA and Friedman match values by the **Subject column** (statistics
    settings); without one, values are matched by row order within each group.
- **Data Management**: Save/load projects, Excel/CSV/TSV input (open or drag & drop onto the window*), Excel export, multi-sheet support
- **Interface scale**: `Settings > Appearance > Interface scale` (default 100%; Auto adapts to HiDPI screens on Linux)
- **Customization**: Custom colors, palettes, themes, LaTeX labels
- **App themes** (`View > Themes`): ttkbootstrap light/dark themes (default: Nord Light / Nord Dark) plus the custom Nord and Nordic themes
- **Plot background**: the preview matches the app theme; exported PNG/PDF files are always white. Set `Settings > Appearance > Plot background` to *White* for a white preview
- **Update check**: ExPlot checks GitHub for new releases on startup and shows a banner (*Skip this time* / *Skip this version*). Disable it under `Settings > General`, or check manually via `Help > Check for Updates`

\* Drag & drop needs the optional `tkinterdnd2` package. On Linux/Wayland it works wherever the
desktop bridges drops to X11 apps (GNOME, KDE, Hyprland, Sway); on niri it currently does not,
because xwayland-satellite does not forward drops to X11 clients.

# Examples

File --> Load Example Data

# Installation

## Packaged App

Packaged apps for macOS, Windows and Linux (AppImage) can be downloaded from the [releases](https://github.com/beyerh/ExPlot/releases) page.

## Create environment manually

Preferably, use the `build.sh` script wizard to create the environment using the recommended Python version (see below).

```bash
# Create and activate a virtual environment
python -m venv .venv
source .venv/bin/activate  # On Windows: .venv\Scripts\activate

# Install from requirements.txt
pip install -r requirements.txt
```

# Running the Application

## With ttkbootstrap Theme (recommended)

```bash
source .venv/bin/activate
python launch.py
```

## With Default Theme

```bash
source .venv/bin/activate
python explot.py
```

# Generating environments and/or packaging ExPlot on macOS arm64 using Nuitka

```bash
chmod +x build.sh
./build.sh
```

The build script launches an interactive wizard and can:

- Create/update the build environment
- Build an Apple Silicon app bundle
- Build an Intel app bundle
- Build an Intel compatibility app bundle for older macOS (macOS 11+), using pinned dependencies from `requirements_intel_compatibility.txt`

Build outputs are written to:

- `build_apple/ExPlot.app`
- `build_intel/ExPlot.app`
- `build_intel_compat/ExPlot.app`

python.org **universal2 Python 3.12** is recommended for macOS builds.
Installer (3.12.10): https://www.python.org/downloads/release/python-31210/

# Packaging Windows using PyInstaller

```bash
.venv/Scripts/activate
pip install pyinstaller
pyinstaller ExPlot.spec
```
