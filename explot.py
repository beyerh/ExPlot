# ExPlot - Data visualization tool for Excel files

VERSION = "0.8.2"
# =====================================================================

import tkinter as tk
from tkinter import filedialog, messagebox, ttk, colorchooser
import pandas as pd
import seaborn as sns
from pathlib import Path
import os
os.environ['MPLCONFIGDIR'] = str(Path.home())+"/.matplotlib/"
import matplotlib
import matplotlib.pyplot as plt
import matplotlib
from matplotlib.ticker import AutoMinorLocator, MultipleLocator, LogLocator, NullLocator, FixedLocator, FuncFormatter
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.path import Path as MplPath
from matplotlib.lines import Line2D
from matplotlib.transforms import blended_transform_factory
from PIL import Image, ImageTk
import json
import time
import threading
import ssl
import urllib.request
import webbrowser
import re
import numpy as np
import copy
from scipy import stats
import sys
import tempfile
import scikit_posthocs as sp
import math
from scipy.optimize import curve_fit
import warnings
import traceback  # For better error reporting
from matplotlib.patches import Polygon
from matplotlib.collections import PatchCollection
from tkinter import font as tkfont
from statannotations.Annotator import Annotator
from explot_stats import (
    calculate_statistics, export_statistics, TTEST_OPTIONS, ALTERNATIVE_OPTIONS, ANOVA_OPTIONS,
    POSTHOC_OPTIONS, GROUPED_OPTIONS, GROUPED_SEPARATE_HOLM, GROUPED_SEPARATE_RAW, NO_SUBJECT,
)
import explot_fitting as fitting
from explot_io import read_delimited
from explot_ui import (
    UI_SCALE_OPTIONS, DATA_FILE_EXTENSIONS, PROJECT_FILE_EXTENSIONS, config_dir,
    apply_ui_scaling, enable_file_drop, drop_events_reach_app,
)
from explot_palette import (
    DEFAULT_COLORS,
    DEFAULT_PALETTES,
    to_hex,
    load_colors_palettes,
    save_colors_palettes,
    resolve_palette,
    resolve_single_color,
    get_outline_color,
    resolve_markers,
)

# Disable dask imports, nuitka fix for macOS
'''import sys
sys.modules['dask'] = None
sys.modules['dask.array'] = None
sys.modules['dask.dataframe'] = None
sys.modules['dask.array.core'] = None
sys.modules['dask.array.compat'] = None
'''


# DEFAULT_COLORS and DEFAULT_PALETTES are imported from explot_palette

def _canonical_model(info):
    """Comparable form of a fitting model definition (tuples vs. JSON lists ignored)."""
    try:
        return json.dumps(info, sort_keys=True, default=list)
    except (TypeError, ValueError):
        return repr(info)


def _sorted_levels(series):
    """Unique non-missing values in drawing order: numerically when all are numbers, else as text."""
    levels = list(pd.unique(series.dropna()))
    numeric = pd.to_numeric(pd.Series(levels, dtype=object), errors='coerce')
    if len(levels) and numeric.notna().all():
        return [lv for _, lv in sorted(zip(numeric.tolist(), levels), key=lambda t: t[0])]
    return sorted(levels, key=str)


class ExPlotApp:
    def optimize_legend_layout(self, ax, handles, labels, fontsize=10, max_fraction=0.8, min_ncol=1, max_ncol=None):
        """
        Determine the optimal number of legend columns so the legend doesn't exceed max_fraction of figure width.
        Returns the best ncol value.
        """
        from matplotlib.text import Text

        fig = ax.figure
        fig_width = fig.get_figwidth() * fig.dpi  # in pixels
        if max_ncol is None:
            max_ncol = len(labels)
        if len(labels) == 0:
            return 1
        # Estimate width of each label (roughly; matplotlib doesn't provide exact width until drawn)
        label_widths = []
        for label in labels:
            # Use a simple estimate: number of characters * fontsize * 0.6
            width = len(str(label)) * fontsize * 0.6
            label_widths.append(width)
        # Try different ncol values
        best_ncol = 1
        for ncol in range(1, max_ncol + 1):
            rows = int(np.ceil(len(labels) / ncol))
            # Estimate row width as sum of the widest label in each col
            col_widths = [0] * ncol
            for idx, width in enumerate(label_widths):
                col = idx % ncol
                col_widths[col] = max(col_widths[col], width)
            total_width = sum(col_widths) + 40  # Padding
            if total_width < fig_width * max_fraction:
                best_ncol = ncol
            else:
                break
        return best_ncol

    def debug(self, message):
        """Print debug message with prefix"""
        if getattr(self, '_debug', False):
            print(f"[DEBUG] {message}")

    def _parse_custom_marks(self, text, axis):
        if text is None:
            return []
        items = []
        for raw in str(text).split(','):
            spec = raw.strip()
            if not spec:
                continue

            parts = [p.strip() for p in spec.split('|')]
            while len(parts) < 3:
                parts.append('')

            pos_str, label, flags = parts[0], parts[1], parts[2]
            # Backward compatibility:
            # - old format may omit flags entirely -> treat as minor tick
            # - tick flags: t=minor tick, T=major tick, n=no tick
            # - line flag: l=line
            # - major label flag: c=use custom text as major tick label (no numeric)
            if flags is None:
                flags = ''
            flags_raw = str(flags)
            if not flags_raw.strip():
                flags_raw = 't'
            flags_norm = ''
            for c in flags_raw:
                if c in ('T',):
                    flags_norm += 'T'
                elif c in ('t', 'l', 'n', 'c'):
                    flags_norm += c
            if not flags_norm:
                flags_norm = 't'

            tick_type = 'none' if 'n' in flags_norm else ('major' if 'T' in flags_norm else ('minor' if 't' in flags_norm else 'none'))
            line = 'l' in flags_norm
            label_mode = 'custom' if ('c' in flags_norm and tick_type == 'major') else 'number'

            pos = None
            try:
                pos = float(pos_str)
            except Exception:
                if axis == 'x' and hasattr(self, 'x_categorical_map'):
                    try:
                        pos = float(self.x_categorical_map[pos_str])
                    except Exception:
                        pos = None

            if pos is None:
                continue

            items.append({'pos': pos, 'label': label, 'tick_type': tick_type, 'line': line, 'label_mode': label_mode})
        return items

    def _apply_custom_marks_to_axis(self, ax, axis, marks, linewidth, fontsize, draw_labels=True):
        if not marks:
            return

        if axis == 'x':
            lo, hi = ax.get_xlim()
            in_view = [m for m in marks if min(lo, hi) <= m['pos'] <= max(lo, hi)]
        else:
            lo, hi = ax.get_ylim()
            in_view = [m for m in marks if min(lo, hi) <= m['pos'] <= max(lo, hi)]

        if not in_view:
            return

        major_positions = [m['pos'] for m in in_view if m.get('tick_type') == 'major']
        minor_positions = [m['pos'] for m in in_view if m.get('tick_type') == 'minor']

        major_custom_label_map = {
            m['pos']: (m.get('label') or '')
            for m in in_view
            if (m.get('tick_type') == 'major' and m.get('label_mode') == 'custom' and (m.get('label') or '').strip())
        }

        # Major ticks: merge into existing major ticks so they look identical
        if major_positions:
            try:
                if axis == 'x':
                    current = list(ax.get_xticks())
                    merged = sorted(set([*current, *major_positions]))
                    ax.xaxis.set_major_locator(FixedLocator(merged))
                else:
                    current = list(ax.get_yticks())
                    merged = sorted(set([*current, *major_positions]))
                    ax.yaxis.set_major_locator(FixedLocator(merged))
            except Exception:
                pass

        # If any major ticks have custom labels, override the major formatter to replace numeric text
        if major_custom_label_map:
            try:
                if axis == 'x':
                    base_formatter = ax.xaxis.get_major_formatter()
                else:
                    base_formatter = ax.yaxis.get_major_formatter()

                keys = list(major_custom_label_map.keys())
                def _fmt(x, pos=None):
                    try:
                        for k in keys:
                            if abs(float(x) - float(k)) <= 1e-9 * max(1.0, abs(float(k))):
                                return major_custom_label_map[k]
                    except Exception:
                        pass
                    try:
                        return base_formatter(x, pos)
                    except Exception:
                        return str(x)

                if axis == 'x':
                    ax.xaxis.set_major_formatter(FuncFormatter(_fmt))
                else:
                    ax.yaxis.set_major_formatter(FuncFormatter(_fmt))
            except Exception:
                pass

        # Minor ticks: merge into existing minor ticks (and ensure minor tick params are visible)
        if minor_positions:
            try:
                if axis == 'x':
                    current = list(ax.xaxis.get_minorticklocs())
                    merged = sorted(set([*current, *minor_positions]))
                    ax.xaxis.set_minor_locator(FixedLocator(merged))
                    ax.tick_params(axis='x', which='minor', direction='in', length=2, width=linewidth, color='black', bottom=True)
                else:
                    current = list(ax.yaxis.get_minorticklocs())
                    merged = sorted(set([*current, *minor_positions]))
                    ax.yaxis.set_minor_locator(FixedLocator(merged))
                    ax.tick_params(axis='y', which='minor', direction='in', length=2, width=linewidth, color='black', left=True)
            except Exception:
                pass

        for m in in_view:
            pos = m['pos']
            label = m.get('label') or ''
            tick_type = m.get('tick_type')
            line = bool(m.get('line'))
            label_mode = m.get('label_mode') or 'number'

            if line:
                try:
                    if axis == 'x':
                        ax.axvline(pos, color='black', linewidth=max(linewidth, 0.5), alpha=1.0, zorder=1, label='_nolegend_')
                    else:
                        ax.axhline(pos, color='black', linewidth=max(linewidth, 0.5), alpha=1.0, zorder=1, label='_nolegend_')
                except Exception:
                    pass

            # Avoid overlapping with major tick labels.
            # - major+custom is handled by formatter
            # - major+number should not draw a second label
            if draw_labels and label and tick_type != 'major':
                try:
                    if axis == 'x':
                        ax.text(pos, -0.04, label, transform=ax.get_xaxis_transform(), ha='center', va='top', fontsize=fontsize, clip_on=False)
                    else:
                        ax.text(-0.04, pos, label, transform=ax.get_yaxis_transform(), ha='right', va='center', fontsize=fontsize, clip_on=False)
                except Exception:
                    pass

    def _serialize_custom_marks_from_tree(self, tree):
        try:
            items = []
            for iid in tree.get_children():
                pos, label, tick_type, label_mode, line = tree.item(iid, 'values')
                flags = ''
                tick_type_s = str(tick_type).strip().lower()
                if tick_type_s == 'major':
                    flags += 'T'
                elif tick_type_s == 'minor':
                    flags += 't'
                else:
                    flags += 'n'
                if str(label_mode).strip().lower() == 'custom' and tick_type_s == 'major':
                    flags += 'c'
                if str(line).strip().upper() == 'Y':
                    flags += 'l'
                items.append(f"{pos}|{label}|{flags}")
            return ', '.join(items)
        except Exception:
            return ''

    def _load_custom_marks_into_tree(self, tree, text, axis):
        try:
            for iid in tree.get_children():
                tree.delete(iid)
            marks = self._parse_custom_marks(text, axis=axis)
            for m in marks:
                pos = m.get('pos')
                label = m.get('label') or ''
                tick_type = m.get('tick_type') or 'minor'
                label_mode = m.get('label_mode') or 'number'
                line = 'Y' if m.get('line') else 'N'
                tree.insert('', 'end', values=(pos, label, tick_type, label_mode, line))
        except Exception:
            pass

    def _sync_custom_marks_vars_from_ui(self):
        try:
            if hasattr(self, 'custom_x_marks_tree') and hasattr(self, 'custom_x_marks_var'):
                self.custom_x_marks_var.set(self._serialize_custom_marks_from_tree(self.custom_x_marks_tree))
            if hasattr(self, 'custom_y_marks_tree') and hasattr(self, 'custom_y_marks_var'):
                self.custom_y_marks_var.set(self._serialize_custom_marks_from_tree(self.custom_y_marks_tree))
        except Exception:
            pass

    def open_custom_marks_editor(self):
        if not hasattr(self, 'custom_x_marks_var'):
            self.custom_x_marks_var = tk.StringVar(value="")
        if not hasattr(self, 'custom_y_marks_var'):
            self.custom_y_marks_var = tk.StringVar(value="")

        win = tk.Toplevel(self.root)
        win.title("Custom Marks")
        win.transient(self.root)

        container = ttk.Frame(win, padding=8)
        container.pack(fill='both', expand=True)

        xgrp = ttk.LabelFrame(container, text="X marks", padding=6)
        xgrp.pack(fill='x', padx=2, pady=(0, 8))
        x_tree = ttk.Treeview(xgrp, columns=('pos', 'label', 'tick', 'label_mode', 'line'), show='headings', height=5)
        x_tree.heading('pos', text='Position')
        x_tree.heading('label', text='Label')
        x_tree.heading('tick', text='Tick')
        x_tree.heading('label_mode', text='Label')
        x_tree.heading('line', text='Line')
        x_tree.column('pos', width=110, anchor='w')
        x_tree.column('label', width=220, anchor='w')
        x_tree.column('tick', width=70, anchor='center')
        x_tree.column('label_mode', width=80, anchor='center')
        x_tree.column('line', width=55, anchor='center')
        x_tree.pack(fill='x', padx=2, pady=2)
        self._load_custom_marks_into_tree(x_tree, self.custom_x_marks_var.get(), axis='x')

        x_form = ttk.Frame(xgrp)
        x_form.pack(fill='x', padx=2, pady=2)
        ttk.Label(x_form, text="Pos:").grid(row=0, column=0, sticky='w')
        x_pos = ttk.Entry(x_form, width=12)
        x_pos.grid(row=0, column=1, sticky='w', padx=(4, 10))
        ttk.Label(x_form, text="Label:").grid(row=0, column=2, sticky='w')
        x_label = ttk.Entry(x_form, width=22)
        x_label.grid(row=0, column=3, sticky='w', padx=(4, 10))
        x_tick_type_var = tk.StringVar(value='minor')
        x_label_mode_var = tk.StringVar(value='number')
        x_line_var = tk.BooleanVar(value=False)
        ttk.Combobox(x_form, textvariable=x_tick_type_var, values=['none', 'minor', 'major'], width=7, state='readonly').grid(row=0, column=4, padx=(0, 6))
        ttk.Combobox(x_form, textvariable=x_label_mode_var, values=['number', 'custom'], width=8, state='readonly').grid(row=0, column=5, padx=(0, 10))
        ttk.Checkbutton(x_form, text="Line", variable=x_line_var).grid(row=0, column=6, padx=(0, 10))

        def _add_x():
            pos = x_pos.get().strip()
            if not pos:
                return
            tick_type = x_tick_type_var.get()
            label_mode = x_label_mode_var.get()
            line = 'Y' if x_line_var.get() else 'N'
            x_tree.insert('', 'end', values=(pos, x_label.get().strip(), tick_type, label_mode, line))
            x_pos.delete(0, tk.END)
            x_label.delete(0, tk.END)

        def _load_x_selection(*_args):
            sel = x_tree.selection()
            if not sel:
                return
            pos_v, label_v, tick_v, label_mode_v, line_v = x_tree.item(sel[0], 'values')
            x_pos.delete(0, tk.END)
            x_pos.insert(0, str(pos_v))
            x_label.delete(0, tk.END)
            x_label.insert(0, str(label_v))
            x_tick_type_var.set(str(tick_v).lower() if tick_v else 'minor')
            x_label_mode_var.set(str(label_mode_v).lower() if label_mode_v else 'number')
            x_line_var.set(str(line_v).strip().upper() == 'Y')

        def _update_x():
            sel = x_tree.selection()
            if not sel:
                return
            pos = x_pos.get().strip()
            if not pos:
                return
            tick_type = x_tick_type_var.get()
            label_mode = x_label_mode_var.get()
            line = 'Y' if x_line_var.get() else 'N'
            x_tree.item(sel[0], values=(pos, x_label.get().strip(), tick_type, label_mode, line))

        def _remove_x():
            for iid in x_tree.selection():
                x_tree.delete(iid)

        ttk.Button(x_form, text="Add", command=_add_x, width=10).grid(row=0, column=7, padx=(0, 4))
        ttk.Button(x_form, text="Update", command=_update_x, width=10).grid(row=0, column=8, padx=(0, 4))
        ttk.Button(x_form, text="Remove", command=_remove_x, width=10).grid(row=0, column=9)
        x_tree.bind('<<TreeviewSelect>>', _load_x_selection)

        ygrp = ttk.LabelFrame(container, text="Y marks", padding=6)
        ygrp.pack(fill='x', padx=2, pady=(0, 8))
        y_tree = ttk.Treeview(ygrp, columns=('pos', 'label', 'tick', 'label_mode', 'line'), show='headings', height=5)
        y_tree.heading('pos', text='Position')
        y_tree.heading('label', text='Label')
        y_tree.heading('tick', text='Tick')
        y_tree.heading('label_mode', text='Label')
        y_tree.heading('line', text='Line')
        y_tree.column('pos', width=110, anchor='w')
        y_tree.column('label', width=220, anchor='w')
        y_tree.column('tick', width=70, anchor='center')
        y_tree.column('label_mode', width=80, anchor='center')
        y_tree.column('line', width=55, anchor='center')
        y_tree.pack(fill='x', padx=2, pady=2)
        self._load_custom_marks_into_tree(y_tree, self.custom_y_marks_var.get(), axis='y')

        y_form = ttk.Frame(ygrp)
        y_form.pack(fill='x', padx=2, pady=2)
        ttk.Label(y_form, text="Pos:").grid(row=0, column=0, sticky='w')
        y_pos = ttk.Entry(y_form, width=12)
        y_pos.grid(row=0, column=1, sticky='w', padx=(4, 10))
        ttk.Label(y_form, text="Label:").grid(row=0, column=2, sticky='w')
        y_label = ttk.Entry(y_form, width=22)
        y_label.grid(row=0, column=3, sticky='w', padx=(4, 10))
        y_tick_type_var = tk.StringVar(value='minor')
        y_label_mode_var = tk.StringVar(value='number')
        y_line_var = tk.BooleanVar(value=False)
        ttk.Combobox(y_form, textvariable=y_tick_type_var, values=['none', 'minor', 'major'], width=7, state='readonly').grid(row=0, column=4, padx=(0, 6))
        ttk.Combobox(y_form, textvariable=y_label_mode_var, values=['number', 'custom'], width=8, state='readonly').grid(row=0, column=5, padx=(0, 10))
        ttk.Checkbutton(y_form, text="Line", variable=y_line_var).grid(row=0, column=6, padx=(0, 10))

        def _add_y():
            pos = y_pos.get().strip()
            if not pos:
                return
            tick_type = y_tick_type_var.get()
            label_mode = y_label_mode_var.get()
            line = 'Y' if y_line_var.get() else 'N'
            y_tree.insert('', 'end', values=(pos, y_label.get().strip(), tick_type, label_mode, line))
            y_pos.delete(0, tk.END)
            y_label.delete(0, tk.END)

        def _load_y_selection(*_args):
            sel = y_tree.selection()
            if not sel:
                return
            pos_v, label_v, tick_v, label_mode_v, line_v = y_tree.item(sel[0], 'values')
            y_pos.delete(0, tk.END)
            y_pos.insert(0, str(pos_v))
            y_label.delete(0, tk.END)
            y_label.insert(0, str(label_v))
            y_tick_type_var.set(str(tick_v).lower() if tick_v else 'minor')
            y_label_mode_var.set(str(label_mode_v).lower() if label_mode_v else 'number')
            y_line_var.set(str(line_v).strip().upper() == 'Y')

        def _update_y():
            sel = y_tree.selection()
            if not sel:
                return
            pos = y_pos.get().strip()
            if not pos:
                return
            tick_type = y_tick_type_var.get()
            label_mode = y_label_mode_var.get()
            line = 'Y' if y_line_var.get() else 'N'
            y_tree.item(sel[0], values=(pos, y_label.get().strip(), tick_type, label_mode, line))

        def _remove_y():
            for iid in y_tree.selection():
                y_tree.delete(iid)

        ttk.Button(y_form, text="Add", command=_add_y, width=10).grid(row=0, column=7, padx=(0, 4))
        ttk.Button(y_form, text="Update", command=_update_y, width=10).grid(row=0, column=8, padx=(0, 4))
        ttk.Button(y_form, text="Remove", command=_remove_y, width=10).grid(row=0, column=9)
        y_tree.bind('<<TreeviewSelect>>', _load_y_selection)

        button_row = ttk.Frame(container)
        button_row.pack(fill='x', pady=(4, 0))

        def _save_and_close():
            self.custom_x_marks_var.set(self._serialize_custom_marks_from_tree(x_tree))
            self.custom_y_marks_var.set(self._serialize_custom_marks_from_tree(y_tree))
            win.destroy()

        ttk.Button(button_row, text="Cancel", command=win.destroy, width=12).pack(side='right', padx=(4, 0))
        ttk.Button(button_row, text="Save", command=_save_and_close, width=12).pack(side='right')

    def _spread_x(self, x, y, marker_size, linewidth=1.0, spread=1.0):
        """Beeswarm-style x positions: points that would overlap a point at the same x are moved
        sideways in steps of half a marker.  ``spread`` is the maximum offset in marker diameters;
        it never exceeds 45% of the distance to the neighbouring x (the swarm compresses to fit)."""
        if spread <= 0:
            return pd.to_numeric(x, errors='coerce').to_numpy(dtype=float)
        x = pd.to_numeric(x, errors='coerce').to_numpy(dtype=float)
        y = pd.to_numeric(y, errors='coerce').to_numpy(dtype=float)
        xlog, ylog = self.xlogscale_var.get(), self.logscale_var.get()
        with np.errstate(all='ignore'):
            tx = np.where(x > 0, np.log10(x), np.nan) if xlog else x.copy()
            ty = np.where(y > 0, np.log10(y), np.nan) if ylog else y.copy()
        valid = np.isfinite(tx) & np.isfinite(ty)
        if valid.sum() < 2:
            return x
        try:
            width_pt = float(self.plot_width_var.get()) * 72
            height_pt = float(self.plot_height_var.get()) * 72
        except (tk.TclError, ValueError):
            width_pt = height_pt = 108.0
        diam_pt = float(marker_size) + float(linewidth)
        dx = diam_pt / width_pt * ((np.ptp(tx[valid]) or 1.0) * 1.1)
        dy = diam_pt / height_pt * ((np.ptp(ty[valid]) or abs(ty[valid][0]) or 1.0) * 1.1)
        ux = np.unique(tx[valid])
        new_tx = tx.copy()
        for pos, u in enumerate(ux):
            idx = np.where(valid & (tx == u))[0]
            if len(idx) < 2:
                continue
            gaps = [u - ux[pos - 1]] if pos > 0 else []
            gaps += [ux[pos + 1] - u] if pos < len(ux) - 1 else []
            cap = min(0.45 * min(gaps), spread * dx) if gaps else spread * dx
            placed, offsets = [], {}
            for i in idx[np.argsort(ty[idx])]:
                k = 0
                while True:
                    off = (k + 1) // 2 * (1 if k % 2 else -1) * dx / 2
                    if all(((off - po) / dx) ** 2 + ((ty[i] - py) / dy) ** 2 >= 1 for po, py in placed):
                        break
                    k += 1
                placed.append((off, ty[i]))
                offsets[i] = off
            widest = max(abs(o) for o in offsets.values())
            scale = cap / widest if widest > cap else 1.0
            for i, off in offsets.items():
                new_tx[i] = u + off * scale
        out = x.copy()
        out[valid] = 10 ** new_tx[valid] if xlog else new_tx[valid]
        return out

    def _plot_xy_base(self, ax, df_plot, x_col, value_col, hue_col, value_cols, errorbar_black, linewidth, allow_legend=True, palette_override=None, marker_override=None, group_col=None):
        marker_size = self.xy_marker_size_var.get()
        marker_symbol = self.xy_marker_symbol_var.get()
        marker_mode = self.xy_marker_mode_var.get()
        connect = self.xy_connect_var.get()
        draw_band = self.xy_draw_band_var.get()
        tolerance_band = self.xy_tolerance_band_var.get()
        tolerance_value = self.xy_tolerance_value_var.get()
        tol_mode = self.xy_tolerance_mode_var.get()
        tol_fixed_value = self.xy_tolerance_fixed_value_var.get()
        tol_show_mean_line = self.xy_tolerance_show_mean_line_var.get()
        tol_show_mean_text = self.xy_tolerance_show_mean_text_var.get()
        tol_xmin_str = self.xy_tolerance_xmin_var.get().strip()
        tol_xmax_str = self.xy_tolerance_xmax_var.get().strip()
        precomputed_error = self.xy_precomputed_error_var.get()
        error_col = self.xy_error_col_var.get() if precomputed_error else ''
        # When data is melted (overlay mode), errors may be in _plotted_error column
        melted_error_col = '_plotted_error' if (precomputed_error and '_plotted_error' in df_plot.columns) else ''
        show_mean = self.xy_show_mean_var.get()
        show_mean_errorbars = self.xy_show_mean_errorbars_var.get()
        filled = self.xy_filled_var.get()
        line_style = self.xy_line_style_var.get()
        line_black = self.xy_line_black_var.get()
        # Apply marker override if provided (used for secondary Y axis)
        if marker_override is not None:
            marker_mode = marker_override.get('mode', marker_mode)
            marker_symbol = marker_override.get('symbol', marker_symbol)
            if 'size' in marker_override:
                marker_size = marker_override['size']

        if palette_override is not None:
            palette = palette_override
        elif len(value_cols) == 1:
            palette = [resolve_single_color(self.custom_colors, self.single_color_var.get())]
        else:
            if hue_col and hue_col in df_plot.columns:
                n = len(df_plot[hue_col].dropna().unique())
            else:
                n = len(value_cols)
            palette = resolve_palette(self.custom_palettes, self.palette_var.get(), n)

        if tolerance_band or tol_show_mean_line or tol_show_mean_text:
            y_vals = pd.to_numeric(df_plot[value_col], errors='coerce')
            x_vals = pd.to_numeric(df_plot[x_col], errors='coerce')
            valid = y_vals.notna() & x_vals.notna()
            y_vals = y_vals[valid]
            x_vals = x_vals[valid]
            if len(y_vals) > 0:
                tol_xmin = float(tol_xmin_str) if tol_xmin_str else None
                tol_xmax = float(tol_xmax_str) if tol_xmax_str else None

                # Determine groups for per-group tolerance bands
                # When group_col is provided (e.g. overlay mode with a group column),
                # compute tolerance bands per (hue, group) combination.
                has_group = group_col is not None and group_col in df_plot.columns
                if hue_col and hue_col in df_plot.columns:
                    hue_names = list(df_plot[hue_col].dropna().unique())
                    if palette_override is not None:
                        gp = palette_override
                    else:
                        gp = resolve_palette(self.custom_palettes, self.palette_var.get(), len(hue_names))
                    color_map = {name: gp[i] for i, name in enumerate(hue_names)}
                else:
                    hue_names = [None]
                    color_map = {None: palette[0] if palette else 'black'}

                if has_group:
                    group_vals = list(df_plot[group_col].dropna().unique())
                else:
                    group_vals = [None]

                text_y = 0.98
                for gname in hue_names:
                    for gv in group_vals:
                        # Build mask for this (hue, group) combination
                        masks = []
                        if gname is not None:
                            masks.append(df_plot[hue_col] == gname)
                        if gv is not None:
                            masks.append(df_plot[group_col] == gv)
                        if masks:
                            combined_mask = masks[0]
                            for m in masks[1:]:
                                combined_mask = combined_mask & m
                            subset_idx = df_plot[combined_mask].index
                        else:
                            subset_idx = df_plot.index
                        g_y = y_vals[y_vals.index.isin(subset_idx)]
                        g_x = x_vals[x_vals.index.isin(subset_idx)]
                        if len(g_y) == 0:
                            continue
                        mask = pd.Series(True, index=g_y.index)
                        if tol_xmin is not None:
                            mask &= g_x >= tol_xmin
                        if tol_xmax is not None:
                            mask &= g_x <= tol_xmax
                        g_y_filtered = g_y[mask]
                        if len(g_y_filtered) == 0:
                            continue
                        g_mean = g_y_filtered.mean()
                        g_sd = g_y_filtered.std(ddof=1) if len(g_y_filtered) > 1 else 0.0
                        c = color_map.get(gname, 'black')
                        if tolerance_band:
                            if tol_mode == 'fixed':
                                y_lower = g_mean - tol_fixed_value
                                y_upper = g_mean + tol_fixed_value
                            else:
                                tol = tolerance_value / 100.0
                                y_lower = g_mean * (1 - tol)
                                y_upper = g_mean * (1 + tol)
                            ax.axhspan(y_lower, y_upper, facecolor=c, alpha=0.12, edgecolor='none', zorder=0)
                        if tol_show_mean_line:
                            ax.axhline(g_mean, color=c, linewidth=0.5, linestyle='--', alpha=0.5, zorder=0)
                        if tol_show_mean_text:
                            parts = []
                            if gname is not None:
                                parts.append(str(gname))
                            if gv is not None:
                                parts.append(str(gv))
                            label = ': '.join(parts) + ': ' if parts else ''
                            ax.text(0.02, text_y, f'{label}Mean = {g_mean:.4g}, SD = {g_sd:.4g}',
                                    transform=ax.transAxes, fontsize=8, verticalalignment='top', color=c,
                                    bbox=dict(boxstyle='round,pad=0.3', facecolor='white', alpha=0.7, edgecolor='none'))
                            text_y -= 0.05

        if show_mean:
            groupers = [x_col]
            if hue_col:
                groupers.append(hue_col)
            grouped = df_plot.groupby(groupers)[value_col]
            means = grouped.mean().reset_index()
            if precomputed_error and melted_error_col and melted_error_col in df_plot.columns:
                err_grouped = df_plot.groupby(groupers)[melted_error_col].first().reset_index(name='err')
                means = means.merge(err_grouped, on=groupers)
            elif precomputed_error and error_col and error_col in df_plot.columns:
                err_grouped = df_plot.groupby(groupers)[error_col].first().reset_index(name='err')
                means = means.merge(err_grouped, on=groupers)
            elif self.errorbar_type_var.get() == "SEM":
                errors = grouped.apply(lambda x: np.std(x.dropna().astype(float), ddof=1) / np.sqrt(len(x.dropna())) if len(x.dropna()) > 1 else 0).reset_index(name='err')
                means = means.merge(errors, on=groupers)
            else:
                errors = grouped.std(ddof=1).reset_index(name='err')
                means = means.merge(errors, on=groupers)

            if hue_col:
                group_names = list(df_plot[hue_col].dropna().unique())
                if palette_override is not None:
                    palette_full = palette_override
                else:
                    palette_full = resolve_palette(self.custom_palettes, self.palette_var.get(), len(group_names))
                color_map = {name: palette_full[i] for i, name in enumerate(group_names)}
                markers = resolve_markers(marker_mode, marker_symbol, len(group_names))
                for gi, name in enumerate(group_names):
                    group = means[means[hue_col] == name]
                    if group.empty:
                        continue
                    c = color_map[name]
                    ms = markers[gi]
                    x = group[x_col]
                    y = group[value_col]
                    yerr = group['err']
                    # Convert None to NaN (matplotlib rejects None in yerr)
                    yerr = yerr.fillna(0) if hasattr(yerr, 'fillna') else yerr
                    ecolor = 'black' if errorbar_black else c
                    mfc = c if filled else 'none'
                    mec = c

                    if show_mean_errorbars:
                        ax.errorbar(x, y, yerr=yerr, fmt=ms, color=c, markerfacecolor=mfc, markeredgecolor=mec,
                                    markersize=marker_size, linewidth=linewidth, capsize=3, ecolor=ecolor,
                                    label=str(name) if allow_legend else '_nolegend_')
                    else:
                        ax.plot(x, y, marker=ms, color=c, markerfacecolor=mfc, markeredgecolor=mec,
                                markersize=marker_size, linewidth=linewidth, linestyle='None',
                                label=str(name) if allow_legend else '_nolegend_')

                    if draw_band:
                        df_band = pd.DataFrame({
                            'x': pd.to_numeric(x, errors='coerce'),
                            'y': pd.to_numeric(y, errors='coerce'),
                            'yerr': pd.to_numeric(yerr, errors='coerce')
                        }).dropna().sort_values('x')
                        if not df_band.empty:
                            ax.fill_between(df_band['x'], df_band['y'] - df_band['yerr'], df_band['y'] + df_band['yerr'],
                                            color=c, alpha=0.18, zorder=1, linewidth=0)

                    if connect:
                        ax.plot(x, y, color='black' if line_black else c, linewidth=linewidth, alpha=0.7,
                                linestyle=line_style, label='_nolegend_')

                if allow_legend:
                    handles, labels = ax.get_legend_handles_labels()
                    if handles and len(handles) > 0:
                        self.place_legend(ax, handles, labels)
            else:
                c = palette[0]
                x_sorted = _sorted_levels(df_plot[x_col])
                y_means = [df_plot[df_plot[x_col] == x][value_col].mean() for x in x_sorted]
                if precomputed_error and melted_error_col and melted_error_col in df_plot.columns:
                    y_errors = [df_plot[df_plot[x_col] == x][melted_error_col].iloc[0] if len(df_plot[df_plot[x_col] == x]) > 0 else 0
                                for x in x_sorted]
                    y_errors = [0 if v is None or (isinstance(v, float) and np.isnan(v)) else v for v in y_errors]
                elif precomputed_error and error_col and error_col in df_plot.columns:
                    y_errors = [df_plot[df_plot[x_col] == x][error_col].iloc[0] if len(df_plot[df_plot[x_col] == x]) > 0 else 0
                                for x in x_sorted]
                    y_errors = [0 if v is None or (isinstance(v, float) and np.isnan(v)) else v for v in y_errors]
                else:
                    # SD / SEM over the non-missing values only (wide data melts to NaN for unequal replicates)
                    use_sem = self.errorbar_type_var.get() == 'SEM'
                    y_errors = []
                    for x in x_sorted:
                        vals = pd.to_numeric(df_plot.loc[df_plot[x_col] == x, value_col], errors='coerce').dropna()
                        sd = vals.std(ddof=1) if len(vals) > 1 else 0.0
                        y_errors.append(sd / np.sqrt(len(vals)) if use_sem and len(vals) > 1 else sd)

                x_sorted_numeric = pd.to_numeric(x_sorted, errors='coerce')
                y_means_numeric = pd.to_numeric(y_means, errors='coerce')
                y_errors_numeric = pd.to_numeric(y_errors, errors='coerce')

                mfc = c if filled else 'none'
                mec = c
                ecolor = 'black' if errorbar_black else c

                if show_mean_errorbars:
                    ax.errorbar(x_sorted_numeric, y_means_numeric, yerr=y_errors_numeric, fmt=marker_symbol,
                                color=c, markerfacecolor=mfc, markeredgecolor=mec,
                                markersize=marker_size, linewidth=linewidth, capsize=3, ecolor=ecolor)
                else:
                    ax.plot(x_sorted_numeric, y_means_numeric, marker=marker_symbol,
                            color=c, markerfacecolor=mfc, markeredgecolor=mec,
                            markersize=marker_size, linewidth=linewidth, linestyle='None')

                if draw_band:
                    df_band = pd.DataFrame({
                        'x': pd.to_numeric(x_sorted_numeric, errors='coerce'),
                        'y': pd.to_numeric(y_means_numeric, errors='coerce'),
                        'yerr': pd.to_numeric(y_errors_numeric, errors='coerce')
                    }).dropna().sort_values('x')
                    if not df_band.empty:
                        ax.fill_between(df_band['x'], df_band['y'] - df_band['yerr'], df_band['y'] + df_band['yerr'],
                                        color=c, alpha=0.18, zorder=1, linewidth=0)
                if connect:
                    ax.plot(x_sorted_numeric, y_means_numeric,
                            color='black' if line_black else c,
                            linewidth=linewidth, alpha=0.7, linestyle=line_style)
        else:
            # Points are drawn at x_draw (spread sideways if requested); bands, lines and fits use the true x
            try:
                spread = max(0.0, float(self.xy_spread_var.get()))
            except (tk.TclError, ValueError):
                spread = 0.0
            if spread > 0:
                x_draw = pd.Series(self._spread_x(df_plot[x_col], df_plot[value_col], marker_size, linewidth, spread),
                                   index=df_plot.index)
            else:
                x_draw = df_plot[x_col]
            if hue_col:
                group_names = list(df_plot[hue_col].dropna().unique())
                if palette_override is not None:
                    palette_full = palette_override
                else:
                    palette_full = resolve_palette(self.custom_palettes, self.palette_var.get(), len(group_names))
                color_map = {name: palette_full[i] for i, name in enumerate(group_names)}
                markers = resolve_markers(marker_mode, marker_symbol, len(group_names))
                for gi, name in enumerate(group_names):
                    group = df_plot[df_plot[hue_col] == name]
                    if group.empty:
                        continue
                    c = color_map[name]
                    ms = markers[gi]
                    edge = c
                    face = c if filled else 'none'
                    ax.scatter(x_draw.loc[group.index], group[value_col], marker=ms, s=marker_size**2, color=c,
                               label=str(name) if allow_legend else '_nolegend_', edgecolors=edge, facecolors=face,
                               linewidth=linewidth)
                    if draw_band:
                        x_sorted = np.sort(group[x_col].unique())
                        min_vals = [group[group[x_col] == x][value_col].min() for x in x_sorted]
                        max_vals = [group[group[x_col] == x][value_col].max() for x in x_sorted]
                        x_sorted_numeric = pd.to_numeric(x_sorted, errors='coerce')
                        min_vals_numeric = pd.to_numeric(min_vals, errors='coerce')
                        max_vals_numeric = pd.to_numeric(max_vals, errors='coerce')
                        ax.fill_between(x_sorted_numeric, min_vals_numeric, max_vals_numeric, color=c, alpha=0.18, zorder=1, linewidth=0)
                    if connect:
                        x_sorted = np.sort(group[x_col].unique())
                        means = [group[group[x_col] == x][value_col].mean() for x in x_sorted]
                        x_sorted_numeric = pd.to_numeric(x_sorted, errors='coerce')
                        means_numeric = pd.to_numeric(means, errors='coerce')
                        ax.plot(x_sorted_numeric, means_numeric, color='black' if line_black else c,
                                linewidth=linewidth, alpha=0.7, linestyle=line_style)
                if allow_legend:
                    handles, labels = ax.get_legend_handles_labels()
                    if handles and len(handles) > 0:
                        self.place_legend(ax, handles, labels)
            else:
                c = palette[0]
                edge = c
                face = c if filled else 'none'
                ax.scatter(x_draw, df_plot[value_col], marker=marker_symbol, s=marker_size**2, color=c,
                           edgecolors=edge, facecolors=face, linewidth=linewidth)
                if draw_band:
                    x_sorted = _sorted_levels(df_plot[x_col])
                    min_vals = [df_plot[df_plot[x_col] == x][value_col].min() for x in x_sorted]
                    max_vals = [df_plot[df_plot[x_col] == x][value_col].max() for x in x_sorted]
                    x_sorted_numeric = pd.to_numeric(x_sorted, errors='coerce')
                    min_vals_numeric = pd.to_numeric(min_vals, errors='coerce')
                    max_vals_numeric = pd.to_numeric(max_vals, errors='coerce')
                    ax.fill_between(x_sorted_numeric, min_vals_numeric, max_vals_numeric, color=c, alpha=0.18, zorder=1, linewidth=0)
                if connect:
                    x_sorted = _sorted_levels(df_plot[x_col])
                    means = [df_plot[df_plot[x_col] == x][value_col].mean() for x in x_sorted]
                    x_sorted_numeric = pd.to_numeric(x_sorted, errors='coerce')
                    means_numeric = pd.to_numeric(means, errors='coerce')
                    ax.plot(x_sorted_numeric, means_numeric, color='black' if line_black else c,
                            linewidth=linewidth, alpha=0.7, linestyle=line_style)

    def _fit_param_state(self):
        """Current parameter entries (float) and fixed flags, in model order."""
        values, fixed = [], []
        model_info = self.fitting_models.get(self.fitting_model_var.get(), {})
        defaults = dict(model_info.get("parameters", []))
        fixed_vars = getattr(self, 'param_fixed_vars', [])
        for i, (name, var) in enumerate(self.param_entries):
            try:
                values.append(float(var.get()))
            except (tk.TclError, ValueError):
                values.append(float(defaults.get(name, 1.0)))
            fixed.append(bool(fixed_vars[i].get()) if i < len(fixed_vars) else False)
        return values, fixed

    def _format_fit_result(self, title, res, model_info):
        lines = [f"{title}\n"] if title else []
        lo, hi = res.param_ci(0.95)
        for i, name in enumerate(res.param_names):
            if res.fixed[i]:
                lines.append(f"  {name} = {res.popt[i]:.6g}  (fixed)\n")
            elif res.cov_ok:
                lines.append(f"  {name} = {res.popt[i]:.6g} ± {res.perr[i]:.4g}   95% CI [{lo[i]:.4g}, {hi[i]:.4g}]\n")
            else:
                lines.append(f"  {name} = {res.popt[i]:.6g}  (SE not determined)\n")
        lines.append(f"  R² = {res.r_squared:.4f}   Sy.x = {res.sy_x:.4g}   DF = {res.dof}\n")
        for note in res.notes:
            lines.append(f"  ⚠ {note}\n")
        rhs = fitting.formula_rhs(model_info.get("formula", ""))
        if rhs:
            eq = rhs
            for i, name in enumerate(res.param_names):
                eq = re.sub(rf'(?<![\w.]){re.escape(name)}(?!\w)', f"({res.popt[i]:.4g})" if res.popt[i] < 0 else f"{res.popt[i]:.4g}", eq)
            lines.append(f"  y = {eq}\n")
        lines.append("\n")
        return "".join(lines)

    def _plot_xy_fitting(self, ax, df_plot, x_col, value_col, hue_col, palette, linewidth, update_results=True, allow_legend=True):
        if not (hasattr(self, 'use_fitting_var') and self.use_fitting_var.get()):
            return

        model_name = self.fitting_model_var.get()
        model_info = self.fitting_models.get(model_name, {})
        param_names = [p[0] for p in model_info.get("parameters", [])]
        band_kind = self.fitting_ci_var.get()
        level_text = self.fitting_level_var.get()
        level = fitting.parse_level(level_text)
        band_short = "CI" if band_kind == fitting.BAND_CONFIDENCE else "PI"
        output = []
        try:
            model_func = self.generate_model_function(model_name)
            if model_func is None or not param_names:
                raise ValueError("The model formula could not be parsed.")
            entries, fixed = self._fit_param_state()

            grouped = bool(hue_col and hue_col in df_plot.columns and df_plot[hue_col].dropna().nunique() > 1)
            if grouped:
                # same group order as the plotted points (_plot_xy_base), so colours match
                group_names = list(df_plot[hue_col].dropna().unique())
                if palette is not None and len(palette) == len(group_names):
                    palette_full = palette
                else:
                    palette_full = resolve_palette(self.custom_palettes, self.palette_var.get(), len(group_names))
                datasets = [(name, df_plot[df_plot[hue_col] == name], palette_full[i])
                            for i, name in enumerate(group_names)]
            else:
                datasets = [(None, df_plot, palette[0] if palette else 'black')]

            all_x, all_y, any_fit, notes = [], [], False, []
            for group_name, sub, group_color in datasets:
                x = pd.to_numeric(sub[x_col], errors='coerce').to_numpy(dtype=float)
                y = pd.to_numeric(sub[value_col], errors='coerce').to_numpy(dtype=float)
                mask = np.isfinite(x) & np.isfinite(y)
                x, y = x[mask], y[mask]
                title = f"Group: {group_name}" if grouped else None
                if len(x) == 0:
                    continue
                all_x.append(x)
                all_y.append(y)
                try:
                    starts = fitting.start_candidates(model_name, param_names, x, y, entries, fixed, model_func)
                    res = fitting.fit_model(model_func, x, y, starts, fixed, param_names)
                except Exception as e:
                    output.append(f"{title or 'Fit'} – fitting failed: {e}\n\n")
                    continue
                any_fit = True

                if self.fitting_use_black_lines_var.get():
                    fit_color = 'black'
                elif self.fitting_use_group_colors_var.get():
                    fit_color = group_color
                else:
                    fit_color = 'red'
                pos = x[x > 0]
                if self.xlogscale_var.get() and len(pos) and pos.max() > pos.min():
                    # Evenly spaced on the log axis, so low doses are not drawn as straight segments.
                    # Starts at the lowest dose above 0: a 0 control cannot be shown on a log axis.
                    x_smooth = np.geomspace(pos.min(), x.max(), 1000)
                    if len(pos) < len(x):
                        notes.append(f"{title or 'Fit'}: {len(x) - len(pos)} point(s) with X ≤ 0 cannot be shown "
                                     "on the log axis; they are still used in the fit.\n")
                else:
                    x_smooth = np.linspace(x.min(), x.max(), 1000)
                with np.errstate(all='ignore'):
                    y_smooth = np.broadcast_to(np.asarray(model_func(x_smooth, *res.popt), dtype=float), x_smooth.shape)
                ok = np.isfinite(y_smooth)
                ax.plot(x_smooth[ok], y_smooth[ok], color=fit_color, linewidth=linewidth * 1.5, linestyle='solid',
                        label=(f'Fit: {group_name}' if grouped else f'Fit: {model_name}') if allow_legend else '_nolegend_')

                band = fitting.curve_band(model_func, x_smooth, res, band_kind, level)
                if band is not None and fitting.band_too_wide(band, y):
                    # Ambiguous fit (as GraphPad Prism calls it): a band this wide would only
                    # stretch the Y axis and flatten all data, so it is not drawn.
                    band = None
                    notes.append(f"{title or 'Fit'}: no {band_short} band drawn: it would be far wider than the "
                                 "data because the parameters are poorly determined.\n")
                if band is not None:
                    band_label = (f'{group_name} {level_text} {band_short}' if grouped
                                  else f'{level_text} {band_kind.lower()}')
                    ax.fill_between(*band, alpha=0.2,
                                    color='black' if self.fitting_use_black_bands_var.get() else fit_color,
                                    linewidth=0, label=band_label if allow_legend else '_nolegend_')
                output.append(self._format_fit_result(title, res, model_info))

            if notes:
                output.append("Notes\n" + "".join("  " + n for n in notes) + "\n")
            self._last_fit_xy = (np.concatenate(all_x), np.concatenate(all_y)) if all_x else None
            if not any_fit:
                output.append("No data set could be fitted.\nCheck that your data has enough points per group "
                              "and try 'Estimate from data' or fixing a parameter.")
        except Exception as e:
            output = [f"Error in model fitting: {e}\n",
                      "Make sure you've selected numeric data columns for XY plotting."]

        if update_results:
            self.result_text.delete(1.0, tk.END)
            self.result_text.insert(tk.END, f"=== {model_name} Fitting Results ===\n\n" + "".join(output))

        if allow_legend:
            handles, labels = ax.get_legend_handles_labels()
            if handles:
                self.place_legend(ax, handles, labels)

    def calculate_statistics(self, df_plot, x_col, value_col, hue_col=None, value_label=None):
        """Run all statistics for the current plot (single source of truth).

        The result is stored in ``self.latest_stats`` and read by both the plot
        annotations and the Statistical Details window.
        """
        self.latest_stats = None
        if hue_col and hue_col in df_plot.columns and df_plot[hue_col].dropna().nunique() == 1:
            messagebox.showinfo(
                "Statistical Analysis",
                "Only one group detected in the group column. "
                "To calculate statistics between X categories, please set the group to 'None'."
            )
            return None

        settings = {
            'alpha_level': self.alpha_level_var.get(),
            'test_type': self.ttest_type_var.get(),
            'alternative': self.ttest_alternative_var.get(),
            'anova_type': self.anova_type_var.get(),
            'posthoc_type': self.posthoc_type_var.get(),
            'grouped_analysis': self.grouped_analysis_var.get(),
            'subject_col': self.subject_col_var.get(),
        }
        labels = dict(getattr(self, 'x_categorical_reverse_map', None) or {}) if x_col == '_x_plot' else {}
        self.latest_stats = calculate_statistics(
            df_plot, x_col, value_col, hue_col, settings=settings, labels=labels,
            value_label=value_label, x_label=self.xaxis_var.get(), hue_label=hue_col)
        return self.latest_stats
    
    def show_app_status(self, message):
        """Display status message in the status bar"""
        if hasattr(self, 'status_label'):
            self.status_label.config(text=message)

    def prepare_working_dataframe(self):
        """Prepare a working dataframe that will be used for both plotting and statistics.
        This ensures consistency between plot and statistics by using the same data source.
        Returns the working dataframe and relevant column info.
        """
        if self.df is None:
            return None, None, None, None
            
        # Get column selections
        x_col = self.xaxis_var.get()
        group_col = self.group_var.get()
        if not group_col or group_col.strip() == '' or group_col == 'None':
            group_col = None
            
        value_cols = [col for var, col in self.value_vars if var.get() and col != x_col]
        
        # Handle empty selections gracefully
        if not x_col or not value_cols:
            return None, None, None, None
            
        # Create a working copy of the dataframe
        df_work = self.df.copy()
        
        # Filter out excluded X values if any exist
        if hasattr(self, 'excluded_x_values') and self.excluded_x_values:
            df_work = df_work[~df_work[x_col].isin(self.excluded_x_values)]
            if df_work.empty:
                return None, None, None, None
        
        # Apply renames to original values if any exist
        if self.xaxis_renames:
            renamed_series = df_work[x_col].map(lambda x: self.xaxis_renames.get(x, x))
            df_work['_renamed_x'] = renamed_series
            original_x_col = x_col
            x_col = '_renamed_x'
        else:
            original_x_col = x_col
            
        # Store the working dataframe as an instance attribute for later use
        self.df_work = df_work
        
        return df_work, x_col, value_cols, group_col
        

                
    def export_data(self):
        """Export the current working dataframe to a CSV file."""
        if self.df_work is None and self.df is not None:
            # Prepare the working dataframe if it doesn't exist yet
            self.prepare_working_dataframe()
            
        if self.df_work is None:
            messagebox.showinfo("No Data", "There is no data to export.")
            return
            
        # Ask user for save location
        file_path = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")],
            title="Export Data As"
        )
        
        if not file_path:
            return  # User cancelled
            
        try:
            # Export the dataframe to CSV
            self.df_work.to_csv(file_path, index=False)
            messagebox.showinfo("Export Successful", f"Data exported successfully to {file_path}")
        except Exception as e:
            messagebox.showerror("Export Failed", f"Failed to export data: {str(e)}")
            
    def __init__(self, root):
        self.latest_stats = None  # explot_stats.StatsResult of the current plot
        
        # Theme settings
        self.theme_name = 'light'  # Default theme
        self.dark_mode = False  # Track dark mode state
        
        # Initialize preview_scale early so it's available when loading preferences
        # Scale factor as percentage (100 = 100% = 1x, 175 = 175% = 1.75x)
        self.preview_dpi = tk.IntVar(value=175)  # Keep variable name for compatibility, but now means scale %

        self.start_maximized_var = tk.BooleanVar(value=True)
        self.ui_scale_var = tk.StringVar(value="100%")
        self.plot_bg_var = tk.StringVar(value="Theme")
        self.check_updates_var = tk.BooleanVar(value=True)
        self.dismissed_update_version = ''
        self._update_banner_widgets = None
        self._update_glow_job = None

        self.root = root
        self.version = VERSION  # Use the global VERSION constant
        self.root.title(f'ExPlot v{VERSION}')
        self.df = None           # Original raw dataframe
        self.df_work = None      # Working dataframe for plotting and statistics
        self.excel_file = None
        self.preview_label = None
        self.config_dir = self.get_config_dir()
        self.config_dir.mkdir(parents=True, exist_ok=True)
        self.custom_colors_file = str(self.config_dir / "custom_colors.json")
        self.custom_palettes_file = str(self.config_dir / "custom_palettes.json")
        self.default_settings_file = str(self.config_dir / "default_settings.json")
        self.theme_settings_file = str(self.config_dir / "theme_settings.json")
        self.models_file = str(self.config_dir / "fitting_models.json")
        self.session_only_models = set()  # models loaded from a project for this session only
        self.temp_pdf = str(Path(tempfile.gettempdir()) / "explot_temp_plot.pdf")
        self.xaxis_renames = {}
        self.xaxis_order = []
        self.use_stats_var = tk.BooleanVar(value=False)
        self.black_errorbars_var = tk.BooleanVar(value=False)
        self.linewidth = tk.DoubleVar(value=1.0)
        self.errorbar_capsize_var = tk.StringVar(value="Default")  # Capsize style for error bars
        self.upward_errorbar_var = tk.BooleanVar(value=True)  # True = upward-only, False = bidirectional
        self.strip_black_var = tk.BooleanVar(value=True)
        self.show_stripplot_var = tk.BooleanVar(value=True)
        self.strip_color_mode_var = tk.StringVar(value="Black")
        self.strip_custom_color_var = tk.StringVar(value="#000000")
        self.strip_size_var = tk.DoubleVar(value=5.0)
        self.strip_alpha_var = tk.DoubleVar(value=0.55)
        self.strip_jitter_var = tk.StringVar(value="Auto")
        self.strip_marker_var = tk.StringVar(value="o")
        self.bar_outline_var = tk.BooleanVar(value=False)
        self.violin_inner_box_var = tk.BooleanVar(value=True)  # Show box inside violin plots
        self.bar_gap_multiplier_var = tk.DoubleVar(value=0.75)  # Multiplier for bar gap width (higher = less gap)
        self.plot_kind_var = tk.StringVar(value="bar")  # "bar", "box", "violin", or "xy"
        # Outline color setting ("as_set", "black", "gray", "white")
        self.outline_color_var = tk.StringVar(value="as_set")
        # Error bar settings
        self.errorbar_type_var = tk.StringVar(value="SD")
        # Statistics settings
        self.ttest_type_var = tk.StringVar(value="Welch's t-test (unpaired, unequal variances)")
        self.ttest_alternative_var = tk.StringVar(value="two-sided")
        self.anova_type_var = tk.StringVar(value="Welch's ANOVA")
        self.posthoc_type_var = tk.StringVar(value="Tamhane's T2")
        self.alpha_level_var = tk.StringVar(value="0.05")
        self.grouped_analysis_var = tk.StringVar(value=GROUPED_SEPARATE_HOLM)
        self.subject_col_var = tk.StringVar(value=NO_SUBJECT)
        # Log scale variables
        self.xlogscale_var = tk.BooleanVar(value=False)
        self.xlog_base_var = tk.StringVar(value="10")
        self.logscale_var = tk.BooleanVar(value=False)
        self.ylog_base_var = tk.StringVar(value="10")
        # --- XY plot option variables (ensure these are initialized before setup_ui) ---
        self.xy_marker_mode_var = tk.StringVar(value="Single")  # "Single" or "Varied"
        self.xy_marker_symbol_var = tk.StringVar(value="o")
        self.xy_marker_size_var = tk.DoubleVar(value=5)
        self.xy_filled_var = tk.BooleanVar(value=True)
        self.xy_line_style_var = tk.StringVar(value="solid")
        self.xy_line_black_var = tk.BooleanVar(value=False)
        self.xy_connect_var = tk.BooleanVar(value=False)
        self.xy_show_mean_var = tk.BooleanVar(value=True)
        self.xy_show_mean_errorbars_var = tk.BooleanVar(value=True)
        self.xy_draw_band_var = tk.BooleanVar(value=False)
        self.xy_spread_var = tk.DoubleVar(value=0.0)  # max sideways spread in marker diameters, 0 = off
        self.xy_tolerance_band_var = tk.BooleanVar(value=False)
        self.xy_tolerance_value_var = tk.DoubleVar(value=10.0)  # percentage, e.g. 10.0 = ±10%
        self.xy_tolerance_mode_var = tk.StringVar(value='mean')  # 'mean' or 'fixed'
        self.xy_tolerance_fixed_value_var = tk.DoubleVar(value=1.0)  # ±absolute value around mean
        self.xy_tolerance_show_mean_line_var = tk.BooleanVar(value=False)  # show dashed mean line
        self.xy_tolerance_show_mean_text_var = tk.BooleanVar(value=False)  # show mean value text on graph
        self.xy_tolerance_xmin_var = tk.StringVar(value='')  # optional x min for mean computation
        self.xy_tolerance_xmax_var = tk.StringVar(value='')  # optional x max for mean computation
        # Custom Y-axis band (drawn as axhspan, independent of tolerance)
        self.yband_enable_var = tk.BooleanVar(value=False)
        self.yband_min_var = tk.StringVar(value='')
        self.yband_max_var = tk.StringVar(value='')
        self.yband_alpha_var = tk.DoubleVar(value=0.15)
        self.yband_color_var = tk.StringVar(value='gray')
        # Custom X-axis band (drawn as axvspan, independent of tolerance)
        self.xband_enable_var = tk.BooleanVar(value=False)
        self.xband_min_var = tk.StringVar(value='')
        self.xband_max_var = tk.StringVar(value='')
        self.xband_alpha_var = tk.DoubleVar(value=0.15)
        self.xband_color_var = tk.StringVar(value='gray')
        self.xy_precomputed_error_var = tk.BooleanVar(value=False)
        self.xy_error_col_var = tk.StringVar(value='')  # backward compat: single error col
        self.xy_error_col_map_var = tk.StringVar(value='')  # JSON dict: {"Y_col": "err_col", ...}

        # --- Secondary Y-axis (XY plots) ---
        self.use_secondary_yaxis_var = tk.BooleanVar(value=False)
        self.secondary_y_cols_var = tk.StringVar(value="")  # comma-separated column names
        self.secondary_ylabel_var = tk.StringVar(value="")
        self.secondary_ylog_var = tk.BooleanVar(value=False)
        self.secondary_ylog_base_var = tk.StringVar(value="10")
        self.secondary_yaxis_color_var = tk.StringVar(value="all")  # 'all', 'label_only', 'none'
        self.secondary_marker_mode_var = tk.StringVar(value="Same as primary")  # 'Same as primary', 'Single', 'Varied'
        self.secondary_marker_symbol_var = tk.StringVar(value="s")  # default to square
        self.secondary_marker_size_var = tk.StringVar(value="")  # empty = same as primary; numeric = override

        # --- Histogram options ---
        self.hist_bins_var = tk.IntVar(value=20)
        self.hist_kde_var = tk.BooleanVar(value=False)
        self.hist_density_var = tk.BooleanVar(value=False)  # True = density, False = count
        self.hist_stacked_var = tk.BooleanVar(value=False)
        self.hist_alpha_var = tk.DoubleVar(value=0.7)

        # --- Heatmap options ---
        self.heatmap_mode_var = tk.StringVar(value="correlation")  # "correlation" or "pivot"
        self.heatmap_cmap_var = tk.StringVar(value="coolwarm")
        self.heatmap_annot_var = tk.BooleanVar(value=True)
        self.heatmap_fmt_var = tk.StringVar(value=".2f")
        self.heatmap_aggfunc_var = tk.StringVar(value="mean")
        self.heatmap_cbar_width_var = tk.DoubleVar(value=6.0)  # colorbar width as % of axes
        self.heatmap_annot_fontsize_var = tk.IntVar(value=0)  # 0 = auto (fontsize - 2)
        self.heatmap_vmin_var = tk.StringVar(value="")  # empty = auto
        self.heatmap_vmax_var = tk.StringVar(value="")  # empty = auto
        self.heatmap_cmap_invert_var = tk.BooleanVar(value=False)  # invert colormap

        # --- Legend settings ---
        self.legend_visible_var = tk.BooleanVar(value=True)
        self.legend_position_var = tk.StringVar(value="outside top")
        self.legend_ncol_var = tk.IntVar(value=0)  # 0 = auto

        self.ybreak_marker_style_var = tk.StringVar(value="Connected")
        self.ybreak_marker_style_user_set_var = tk.BooleanVar(value=False)
        
        # --- XY Fitting variables ---
        self.use_fitting_var = tk.BooleanVar(value=False)
        self.fitting_model_var = tk.StringVar(value="Linear Regression")
        self.fitting_ci_var = tk.StringVar(value=fitting.BAND_NONE)
        self.fitting_level_var = tk.StringVar(value=fitting.DEFAULT_LEVEL)
        self.param_fixed_vars = []
        self._last_fit_xy = None
        self.fitting_use_black_lines_var = tk.BooleanVar(value=False)
        self.fitting_use_black_bands_var = tk.BooleanVar(value=False)
        self.fitting_use_group_colors_var = tk.BooleanVar(value=True)
        # Initialize default models dictionary for reference
        self.default_fitting_models = {
            # Basic models
            "Linear Regression": {
                "parameters": [("A0", 1.0), ("A1", 1.0)],
                "formula": "# a simple linear model\ny = A0 + A1 * x",
                "description": "A basic linear relationship between variables. Use for data showing a constant rate of change or a straight-line trend. Common in many fields when two variables have a simple proportional relationship."
            },
            "Quadratic": {
                "parameters": [("A0", 1.0), ("A1", 1.0), ("A2", 0.1)],
                "formula": "# quadratic polynomial model\ny = A0 + A1 * x + A2 * x**2",
                "description": "Models data with one curve or inflection point. Useful for processes with acceleration/deceleration or parabolic relationships. Applications include projectile motion, cost functions, and simple optimization problems."
            },
            "Cubic": {
                "parameters": [("A0", 1.0), ("A1", 1.0), ("A2", 0.1), ("A3", 0.01)],
                "formula": "# cubic polynomial model\ny = A0 + A1 * x + A2 * x**2 + A3 * x**3",
                "description": "Models data with two possible inflection points. Useful for more complex curved relationships that change direction multiple times. Common in economics, physics, and engineering when modeling complex systems."
            },
            "Power Law": {
                "parameters": [("A", 1.0), ("b", 1.0)],
                "formula": "# power law relationship (allometric)\ny = A * x**b",
                "description": "Models scaling relationships where one variable changes as a power of another. Essential for allometric scaling in biology (e.g., body mass vs. metabolic rate). Also used in physics, economics, and network science."
            },
            "Exponential": {
                "parameters": [("A", 1.0), ("k", 0.1)],
                "formula": "# simple exponential growth/decay\ny = A * exp(k * x)",
                "description": "Models exponential growth (k > 0) or decay (k < 0) processes. Used for population growth, radioactive decay, compound interest, and many biological processes with constant growth/decay rates."
            },
            
            # Biological/biochemical models
            "Michaelis-Menten": {
                "parameters": [("Vmax", 100.0), ("Km", 10.0)],
                "formula": "# enzyme kinetics model\ny = Vmax * x / (Km + x)",
                "description": "The standard model for enzyme kinetics where reaction velocity approaches a maximum (Vmax) as substrate concentration increases. Km is the substrate concentration at half-maximum velocity. Fundamental in biochemistry and pharmaceutical research."
            },
            "Substrate Inhibition": {
                "parameters": [("Vmax", 100.0), ("Km", 10.0), ("Ki", 200.0)],
                "formula": "# enzyme kinetics with substrate inhibition\ny = Vmax * x / (Km + x + (x**2/Ki))",
                "description": "Extension of Michaelis-Menten that accounts for substrate inhibition at high concentrations. The reaction rate decreases after reaching a peak. Common in various enzyme systems where high substrate concentrations inhibit enzyme activity."
            },
            "Sigmoidal Growth": {
                "parameters": [("A", 1.0), ("k", 0.1), ("x0", 5.0)],
                "formula": "# logistic/sigmoidal growth curve\ny = A / (1 + exp(-k * (x - x0)))",
                "description": "S-shaped curve for processes with initial slow growth, rapid middle phase, and plateau. Models population growth with carrying capacity, cell growth, disease spread, and learning curves. x0 is the inflection point."
            },
            "Gompertz Growth": {
                "parameters": [("A", 1.0), ("b", 1.0), ("k", 0.1)],
                "formula": "# Gompertz growth model (tumor growth)\ny = A * exp(-b * exp(-k * x))",
                "description": "Asymmetric S-shaped growth curve: A is the upper plateau, b sets the starting level (y(0) = A·exp(-b)) and k the growth rate. Unlike the symmetric logistic curve, its inflection point lies at A/e (about 37% of the plateau), so growth slows down earlier and approaches the plateau more gradually. Standard for tumor growth and bacterial growth curves."
            },
            "Four-Parameter Logistic": {
                "parameters": [("A", 0.0), ("B", 1.0), ("C", 0.5), ("D", 1.0)],
                "formula": "# 4PL model for dose-response, ELISA\ny = D + (A - D) / (1 + (x / C)**B)",
                "description": "Standard model for symmetric sigmoidal dose-response curves (x = concentration, not log). With a positive slope B, A is the response at zero dose and D the response at infinite dose (for an inhibition curve A is the top and D the bottom). C is the inflection point (EC50/IC50) and B the slope factor. Widely used for ELISA standard curves, pharmacology and immunology."
            },
            "Five-Parameter Logistic": {
                "parameters": [("A", 0.0), ("B", 1.0), ("C", 0.5), ("D", 1.0), ("E", 1.0)],
                "formula": "# 5PL model for asymmetric dose-response curves\ny = D + (A - D) / (1 + (x / C)**B)**E",
                "description": "Extension of 4PL allowing for asymmetric sigmoidal curves. The additional parameter E controls asymmetry. More accurate for many biological responses where the lower and upper plateaus are approached at different rates."
            },
            "Biphasic Dose Response": {
                "parameters": [("bottom", 0.0), ("top", 1.0), ("frac", 0.5), ("logEC50_1", 0.0), ("logEC50_2", 2.0), ("nH1", 1.0), ("nH2", 1.0)],
                "formula": "# biphasic dose response (two sites, GraphPad Prism form)\ny = bottom + (top - bottom) * frac / (1 + 10**((logEC50_1 - log10(x)) * nH1)) + (top - bottom) * (1 - frac) / (1 + 10**((logEC50_2 - log10(x)) * nH2))",
                "description": "Dose-response through two receptor populations or binding sites with different potencies (x = concentration). bottom and top are the plateaus, frac is the fraction of the total response produced by the more potent site (0 to 1), logEC50_1 and logEC50_2 are the log10 EC50 values of the two phases and nH1, nH2 their Hill slopes. Use it when a single sigmoid clearly misses a shoulder; it needs many concentrations spanning both phases."
            },
            
            # Binding/kinetics models
            "Binding Isotherm": {
                "parameters": [("A0", 1.0), ("A1", 1.0), ("KD", 1.0)],
                "formula": "# a binding isotherm\ny = A0 + A1 * x / (x + KD)",
                "description": "Models single-site binding between a ligand and receptor. A0 is baseline, A1 is maximum binding, and KD is the dissociation constant (concentration at half-maximum binding). Fundamental in pharmacology and biochemistry."
            },
            "Hill Binding": {
                "parameters": [("A0", 1.0), ("A1", 1.0), ("KD", 1.0), ("n", 1.0)],
                "formula": "# a binding isotherm with Hill-type cooperativity\ny = A0 + A1 * x ** n / (x ** n + KD ** n)",
                "description": "Extension of binding isotherm that accounts for cooperative binding. The Hill coefficient (n) represents cooperativity: n > 1 indicates positive cooperativity, n < 1 negative cooperativity. Essential for modeling hemoglobin-oxygen binding and other cooperative systems."
            },
            "Competitive Inhibition": {
                "parameters": [("Vmax", 100.0), ("Km", 10.0), ("Ki", 50.0), ("I", 1.0)],
                "formula": "# competitive enzyme inhibition model\ny = Vmax * x / (Km * (1 + I/Ki) + x)",
                "description": "Substrate-velocity curve (x = substrate concentration) in the presence of a competitive inhibitor at concentration I. The apparent Km rises to Km(1 + I/Ki) while Vmax is unchanged. Enter the inhibitor concentration as I and FIX it. From one curve only the apparent Km is defined, so also fix Km at the value from a no-inhibitor fit to estimate Ki (or fit curves at several inhibitor concentrations)."
            },
            "Non-competitive Inhibition": {
                "parameters": [("Vmax", 100.0), ("Km", 10.0), ("Ki", 50.0), ("I", 1.0)],
                "formula": "# non-competitive enzyme inhibition model\ny = Vmax * x / ((Km + x) * (1 + I/Ki))",
                "description": "Substrate-velocity curve (x = substrate concentration) with a non-competitive inhibitor at concentration I: the apparent Vmax falls to Vmax/(1 + I/Ki) while Km is unchanged. Enter the inhibitor concentration as I and FIX it. From one curve only the apparent Vmax is defined, so also fix Vmax at the value from a no-inhibitor fit to estimate Ki."
            },
            
            # Specialized dose-response models
            "Hormesis (Brain-Cousens)": {
                "parameters": [("slope", 1.0), ("bottom", 0.0), ("top", 1.0), ("ED", 10.0), ("f", 0.1)],
                "formula": "# Brain-Cousens hormesis model (log-logistic with low-dose stimulation)\ny = bottom + (top - bottom + f * x) / (1 + exp(slope * (log(x) - log(ED))))",
                "description": "Dose-response with stimulation at low doses followed by inhibition at higher doses (hormesis), as used in toxicology and herbicide/ecotoxicology studies (Brain & Cousens 1989; drc model BC.5). top is the response of the untreated control (x = 0), bottom the response at very high doses, slope the steepness of the decline, ED a location parameter (not the ED50 when f > 0) and f the size of the low-dose stimulation; f = 0 gives an ordinary log-logistic curve, f > 0 indicates hormesis."
            },
            "EC50 with Variable Slope": {
                "parameters": [("bottom", 0.0), ("top", 1.0), ("EC50", 10.0), ("hillSlope", 1.0)],
                "formula": "# Variable slope EC50 model\ny = bottom + (top - bottom) / (1 + 10**((log10(EC50) - log10(x)) * hillSlope))",
                "description": "Standard dose-response model used to determine EC50/IC50 with variable slope. HillSlope controls steepness (efficacy) while EC50 represents potency. Preferred model for receptor-ligand interactions in pharmacology and drug discovery where slope is not assumed to be 1."
            },
            "Drug Interaction (Greco)": {
                "parameters": [("E0", 0.0), ("Emax", 100.0), ("EC50_A", 10.0), ("EC50_B", 20.0), ("alpha", 0.0), ("A_conc", 5.0)],
                "formula": "# Greco/Loewe response surface (Hill slopes 1); x = concentration of drug B at fixed A_conc\ny = E0 + (Emax - E0) * (A_conc / EC50_A + x / EC50_B + alpha * A_conc * x / (EC50_A * EC50_B)) / (1 + A_conc / EC50_A + x / EC50_B + alpha * A_conc * x / (EC50_A * EC50_B))",
                "description": "Concentration-response of drug B (x) in the presence of a fixed concentration of drug A, using the Greco universal response surface with Hill slopes of 1 (Greco et al. 1995). alpha = 0 means Loewe additivity, alpha > 0 synergy and alpha < 0 antagonism. Enter and FIX A_conc, and fix EC50_A and EC50_B at the values from single-drug fits; then fit alpha (and E0/Emax). One curve alone cannot separate alpha from the EC50s."
            },
            "Isobologram": {
                "parameters": [("EC50_A", 10.0), ("EC50_B", 20.0), ("alpha", 0.0)],
                "formula": "# Isobole of the Greco/Loewe interaction model; x = concentration of A, y = concentration of B\ny = EC50_B * (1 - x / EC50_A) / (1 + alpha * x / EC50_A)",
                "description": "Isobole: the combinations of drug A (x) and drug B (y) that together give the same effect level (e.g. 50%). EC50_A and EC50_B are the concentrations of each drug alone that give this effect. alpha is the interaction parameter: alpha = 0 is a straight line (Loewe additivity), alpha > 0 bows toward the origin (synergy) and alpha < 0 bows outward (antagonism). Data: the measured equi-effective concentration pairs, including the single-drug values on the axes."
            },
            
            # Survival/time-to-event models
            "Weibull Survival": {
                "parameters": [("scale", 10.0), ("shape", 2.0)],
                "formula": "# Weibull survival function\ny = exp(-(x/scale)**shape)",
                "description": "Models survival probability as a function of time. The shape parameter determines whether hazard increases (>1), decreases (<1), or remains constant (=1) over time. Widely used in reliability engineering, medical survival analysis, and lifetime testing due to its flexibility."
            },
            "Exponential Survival": {
                "parameters": [("lambda", 0.05)],
                "formula": "# Exponential survival function\ny = exp(-lambda * x)",
                "description": "Models survival with constant hazard rate (lambda) over time. Simplest survival model, assuming risk of failure/death doesn't change with time. Used as a baseline in clinical trials and for modeling events that occur randomly without aging/wear effects."
            },
            "Log-logistic Survival": {
                "parameters": [("alpha", 10.0), ("beta", 2.0)],
                "formula": "# Log-logistic survival function\ny = 1 / (1 + (x/alpha)**beta)",
                "description": "Survival fraction over time (y between 0 and 1). alpha is the median survival time and beta the shape: for beta > 1 the hazard first rises and then falls (unimodal), for beta <= 1 it only decreases. Used for time-to-event data whose risk peaks and then declines. Fitting a curve to a survival plot gives a descriptive summary; use Kaplan-Meier and Cox/parametric survival regression for inference."
            },
            "Gompertz-Makeham": {
                "parameters": [("a", 0.01), ("b", 0.1), ("c", 0.001)],
                "formula": "# Gompertz-Makeham survival model\ny = exp(-(c*x + a/b * (exp(b*x) - 1)))",
                "description": "Extends Gompertz model by adding age-independent mortality component (c). Models human mortality combining background risk (c) with age-dependent risk (a,b). Standard in actuarial science, demography, and gerontology for human lifespan modeling."
            },
            
            # Signal/peak models
            "Gaussian": {
                "parameters": [("A", 1.0), ("mu", 5.0), ("sigma", 1.0), ("y0", 0.0)],
                "formula": "# Gaussian/normal distribution peak\ny = y0 + A * exp(-(x - mu)**2 / (2 * sigma**2))",
                "description": "Bell-shaped curve for modeling normally distributed data or peaks. mu is the center, sigma is the width, A is amplitude, and y0 is baseline. Used for chromatography peaks, spectral lines, and many natural distributions in biology and chemistry."
            },
            "Lorentzian": {
                "parameters": [("A", 1.0), ("x0", 5.0), ("gamma", 1.0), ("y0", 0.0)],
                "formula": "# Lorentzian peak (spectroscopy)\ny = y0 + A * gamma**2 / ((x - x0)**2 + gamma**2)",
                "description": "Models peaks with wider 'tails' than Gaussian. Common in spectroscopy, particularly for modeling spectral line shapes in NMR, IR, and other resonance phenomena. x0 is center, gamma controls width, and A is amplitude."
            },
            "Boltzmann Sigmoid": {
                "parameters": [("A1", 0.0), ("A2", 1.0), ("x0", 5.0), ("dx", 1.0)],
                "formula": "# Boltzmann sigmoid for transitions\ny = A2 + (A1 - A2) / (1 + exp((x - x0) / dx))",
                "description": "Models sharp transitions between two states. Used for voltage-dependent channel activation in electrophysiology, phase transitions, and other threshold phenomena. A1 and A2 are the asymptotes, x0 is the midpoint, and dx controls steepness."
            },
            
            # Periodic/oscillation models
            "Sine Wave": {
                "parameters": [("A", 1.0), ("f", 0.1), ("phi", 0.0), ("y0", 0.0)],
                "formula": "# Sine wave oscillation\ny = y0 + A * sin(2 * pi * f * x + phi)",
                "description": "Basic model for oscillatory processes. A is amplitude, f is frequency, phi is phase shift, and y0 is vertical offset. Used for modeling circadian rhythms, seasonal cycles, sound waves, electrical oscillations, and other periodic phenomena."
            },
            "Damped Oscillation": {
                "parameters": [("A", 1.0), ("f", 0.1), ("phi", 0.0), ("lambda", 0.05), ("y0", 0.0)],
                "formula": "# Damped oscillation\ny = y0 + A * exp(-lambda * x) * sin(2 * pi * f * x + phi)",
                "description": "Models oscillations that decay over time. Lambda controls damping rate. Used for systems returning to equilibrium like pendulums with friction, RLC circuits, population oscillations, and mechanical resonance with damping."
            },
            
            # Exponential models
            "Single Exponential": {
                "parameters": [("A0", 1.0), ("A1", 1.0), ("k1", 1.0)],
                "formula": "# a single exponential function\ny = A0 + A1 * exp(-k1 * x)",
                "description": "Models processes with one characteristic decay/growth rate. A0 is baseline, A1 is amplitude, and k1 is rate constant. Used for simple radioactive decay, material cooling, drug clearance, and first-order chemical reactions."
            },
            "Base-10 Exponential Decay": {
                "parameters": [("A0", 0.0), ("A1", 1.0)],
                "formula": "# base-10 exponential decay\ny = A0 + A1 * 10**(-x)",
                "description": "Decay by a factor of 10 per unit of x towards the baseline A0; A1 is the amplitude (y = A0 + A1 at x = 0). The rate is fixed at one decade per unit x, so the model is linear in A0 and A1 and the fit is always unique. Use it when x is on a log10 scale of a quantity that the response follows in direct proportion, e.g. x = pH with y following the H+ concentration, or x = log10 dilution step. For a decay whose rate must be estimated, use Single Exponential."
            },
            "Double Exponential": {
                "parameters": [("A0", 1.0), ("A1", -1.0), ("k1", 1.0), ("A2", 1.0), ("k2", 5.0)],
                "formula": "# a double exponential function\ny = A0 + A1 * exp(-k1 * x) + A2 * exp(-k2 * x)",
                "description": "Models processes with two different decay/growth rates. Used for biexponential drug clearance, complex fluorescence decay, hormone release, and systems with two distinct compartments or kinetic processes."
            },
            "Triple Exponential": {
                "parameters": [("A0", 1.0), ("A1", -1.0), ("k1", 1.0), ("A2", 1.0), ("k2", 5.0), ("A3", -2.0), ("k3", 1.2)],
                "formula": "# a triple exponential function\ny = A0 + A1 * exp(-k1 * x) + A2 * exp(-k2 * x) + A3 * exp(-k3 * x)",
                "description": "Models complex systems with three different time scales or compartments. Used for multicompartment pharmacokinetic models, complex decay processes in physics, and systems with multiple parallel or sequential processes with different rates."
            }
        }
        
        # Load saved models or initialize with defaults
        self.fitting_models = self.load_fitting_models()
        
        # If no saved models exist, initialize with defaults
        if not self.fitting_models:
            self.fitting_models = self.default_fitting_models.copy()
            self.save_fitting_models()
        else:
            # Apply corrections of built-in models to unedited saved copies and add new built-ins
            self.fitting_models, model_changes = fitting.upgrade_models(
                self.fitting_models, self.default_fitting_models, self._load_seen_default_models())
            if model_changes:
                print("Fitting models updated: " + "; ".join(model_changes))
                self.save_fitting_models()
        self._save_seen_default_models()
        
        self.load_custom_colors_palettes()
        
        # Initialize default plot dimensions for the plot area
        self.plot_width_var = tk.DoubleVar(value=1.5)
        self.plot_height_var = tk.DoubleVar(value=1.5)
        
        # Initialize color variables *before* loading preferences
        self.single_color_var = tk.StringVar(value=list(self.custom_colors.keys())[0] if self.custom_colors else "")
        self.palette_var = tk.StringVar(value=list(self.custom_palettes.keys())[0] if self.custom_palettes else "")
        
        self.load_user_preferences()
        self.setup_menu()
        self.setup_ui()
        self.setup_statistics_settings_tab()
        # Register even when drops can't arrive (e.g. niri's xwayland-satellite):
        # registration is harmless and starts working if the desktop bridge improves.
        self.show_drop_hint = enable_file_drop(self.root, [self.root], self.open_dropped_files) \
            and drop_events_reach_app()
        # Show the empty-canvas placeholder (with the drop hint where supported) at startup
        self.root.after_idle(self.display_preview)
        # Check for a newer release once the UI is up (non-blocking)
        self.root.after(2000, self._check_for_updates)

    def setup_statistics_settings_tab(self):
        # Scrollable container: the guidance text can exceed small screens
        outer = self.stats_settings_tab
        canvas = tk.Canvas(outer, highlightthickness=0, borderwidth=0)
        try:
            canvas.configure(bg=ttk.Style().lookup('TFrame', 'background') or canvas.cget('bg'))
        except tk.TclError:
            pass
        vsb = ttk.Scrollbar(outer, orient='vertical', command=canvas.yview)
        canvas.configure(yscrollcommand=vsb.set)
        vsb.pack(side='right', fill='y')
        canvas.pack(side='left', fill='both', expand=True)
        frame = ttk.Frame(canvas)
        window_id = canvas.create_window((0, 0), window=frame, anchor='nw')
        frame.bind('<Configure>', lambda e: canvas.configure(scrollregion=canvas.bbox('all')))
        canvas.bind('<Configure>', lambda e: canvas.itemconfigure(window_id, width=e.width))
        self._stats_canvas = canvas
        wrap = 420

        header = ttk.Frame(frame)
        header.pack(fill='x', padx=6, pady=(8, 2))
        ttk.Label(header, text="Statistical Tests", font=(None, 12, 'bold')).pack(side='left', padx=2)
        ttk.Button(header, text="ℹ️ Guide", command=self.show_stats_info).pack(side='right', padx=2)
        ttk.Button(header, text="Reset to defaults", command=self._reset_stats_to_recommended).pack(side='right', padx=2)

        def section(title, hint):
            grp = ttk.LabelFrame(frame, text=title, padding=(6, 2, 6, 4))
            grp.pack(fill='x', padx=6, pady=2)
            grp.columnconfigure(1, weight=1)
            ttk.Label(grp, text=hint, wraplength=wrap, justify='left', foreground='gray').grid(
                row=99, column=0, columnspan=2, sticky='w', pady=(2, 0))
            return grp

        def row(grp, r, label, var, values):
            ttk.Label(grp, text=label).grid(row=r, column=0, sticky='w', padx=(0, 6), pady=2)
            cb = ttk.Combobox(grp, textvariable=var, values=values, state='readonly', width=30)
            cb.grid(row=r, column=1, sticky='ew', pady=1)
            return cb

        # 1. Study design: unpaired (common) vs. paired
        grp = section("1. Unpaired or paired samples?",
                      "Unpaired ✓ (most common): each group has its own separate samples "
                      "(wells, cultures, animals). Keep 'None'.\n"
                      "Paired: the same animal, donor or experiment day is measured in every group "
                      "(e.g. before/after). Select the column that names it and use paired tests below.")
        columns = list(self.df.columns) if getattr(self, 'df', None) is not None else []
        self.subject_dropdown = row(grp, 0, "Subject IDs:", self.subject_col_var, [NO_SUBJECT] + columns)

        # 2. Two groups
        grp = section("2. Two groups (t-test)",
                      "Unpaired: Welch's t-test ✓ (or Mann-Whitney*)\n"
                      "Paired: Paired t-test (or Wilcoxon*)\n"
                      "* non-parametric: compares ranks, for skewed data or outliers; needs n ≥ 5 per group.")
        row(grp, 0, "Test:", self.ttest_type_var, TTEST_OPTIONS)
        row(grp, 1, "Alternative:", self.ttest_alternative_var, ALTERNATIVE_OPTIONS)

        # 3. Three or more groups
        grp = section("3. Three or more groups (ANOVA + post-hoc)",
                      "Unpaired: Welch's ANOVA + Tamhane's T2 ✓ (or Kruskal-Wallis + Dunn*)\n"
                      "Paired: Repeated measures ANOVA (or Friedman + Conover*)\n"
                      "The ANOVA tests whether any group differs; the post-hoc shows which pairs differ.")
        row(grp, 0, "ANOVA:", self.anova_type_var, ANOVA_OPTIONS)
        row(grp, 1, "Post-hoc:", self.posthoc_type_var, POSTHOC_OPTIONS)

        # 4. Correction across x categories (two-group tests) and significance level
        grp = section("4. Correction and significance level",
                      "With 2 groups per x category, Holm-Šídák ✓ corrects the t-tests across all "
                      "categories. Use 'uncorrected' only if each category is its own planned question. "
                      "With 3+ groups, the post-hoc test corrects. Alpha 0.05 ✓ is standard.")
        row(grp, 0, "Correction:", self.grouped_analysis_var, GROUPED_OPTIONS)
        row(grp, 1, "Alpha:", self.alpha_level_var, ["0.05", "0.01", "0.001", "0.0001"])

        # Live consistency check of the current combination
        self.stats_advice_label = ttk.Label(frame, wraplength=wrap, justify='left')
        self.stats_advice_label.pack(fill='x', padx=10, pady=(6, 8))
        for var in (self.ttest_type_var, self.ttest_alternative_var, self.anova_type_var,
                    self.posthoc_type_var, self.grouped_analysis_var, self.subject_col_var,
                    self.alpha_level_var):
            var.trace_add('write', lambda *a: self._update_stats_advice())
        self._update_stats_advice()

        # The preview binds the mouse wheel globally (bind_all); widget-level
        # bindings run first, so scroll this tab instead and stop there. This
        # also keeps the wheel from silently changing combobox selections.
        def on_wheel(event):
            if canvas.yview() != (0.0, 1.0):
                canvas.yview_scroll(int(-1 * (event.delta / 120)) or (-1 if event.delta > 0 else 1), 'units')
            return 'break'
        def bind_wheel(widget):
            widget.bind('<MouseWheel>', on_wheel)
            for child in widget.winfo_children():
                bind_wheel(child)
        bind_wheel(canvas)

    def _stats_advice(self):
        """Plain-language checks of the current statistics settings."""
        from explot_stats import (PAIRED_TWO_SAMPLE, REPEATED_OMNIBUS, NONPARAMETRIC_OMNIBUS,
                                  NONPARAMETRIC_POSTHOC, BLOCKED_POSTHOC, GROUPED_TWO_WAY)
        test, anova = self.ttest_type_var.get(), self.anova_type_var.get()
        posthoc, grouped = self.posthoc_type_var.get(), self.grouped_analysis_var.get()
        subject = self.subject_col_var.get()
        has_subject = bool(subject) and subject != NO_SUBJECT
        paired_test, paired_anova = test in PAIRED_TWO_SAMPLE, anova in REPEATED_OMNIBUS
        tips = []
        if has_subject and not (paired_test or paired_anova):
            tips.append("Subject IDs are set, but the tests are unpaired and ignore them. "
                        "Set Subject IDs to 'None' or choose paired tests.")
        if (paired_test or paired_anova) and not has_subject:
            tips.append("Paired test without Subject IDs: values are matched by row order.")
        if paired_test != paired_anova:
            tips.append("Test (2 groups) and ANOVA (3+ groups) differ in pairing: use paired or "
                        "unpaired for both.")
        if anova in NONPARAMETRIC_OMNIBUS and posthoc not in NONPARAMETRIC_POSTHOC:
            tips.append(f"Non-parametric ANOVA needs a non-parametric post-hoc: Dunn's "
                        "(Conover/Nemenyi after Friedman).")
        elif anova not in NONPARAMETRIC_OMNIBUS and posthoc in NONPARAMETRIC_POSTHOC:
            tips.append(f"{posthoc} is non-parametric; it does not match a parametric ANOVA.")
        if paired_anova and posthoc not in BLOCKED_POSTHOC:
            tips.append(f"{posthoc} ignores the pairing; Conover or Nemenyi respect it.")
        if anova == "One-way ANOVA" and posthoc in ("Games-Howell", "Tamhane's T2"):
            tips.append("After one-way ANOVA use Tukey's HSD (Tamhane/Games-Howell go with Welch's ANOVA).")
        if anova == "Welch's ANOVA" and posthoc in ("Tukey's HSD", "Scheffe's test"):
            tips.append(f"{posthoc} assumes equal variances; use Tamhane's T2 after Welch's ANOVA.")
        if self.ttest_alternative_var.get() != 'two-sided':
            tips.append("One-sided: only if the direction was fixed before the experiment.")
        if grouped == GROUPED_SEPARATE_RAW:
            tips.append("Uncorrected p-values: state 'uncorrected' in the figure legend.")
        elif grouped == GROUPED_TWO_WAY:
            tips.append("Two-way ANOVA assumes equal variances in all groups.")
        if self.alpha_level_var.get() != "0.05":
            tips.append(f"Alpha = {self.alpha_level_var.get()}: report it in your methods.")
        return tips

    def _update_stats_advice(self):
        label = getattr(self, 'stats_advice_label', None)
        if label is None:
            return
        try:
            tips = self._stats_advice()
        except Exception:
            return
        if tips:
            label.configure(text="Check your settings:\n" + "\n".join(f"• {t}" for t in tips),
                            foreground='#c0392b')
        else:
            label.configure(text="✓ Settings are consistent.", foreground='#2e8b57')

    def _reset_stats_to_recommended(self):
        from explot_stats import DEFAULT_SETTINGS
        self.ttest_type_var.set(DEFAULT_SETTINGS['test_type'])
        self.ttest_alternative_var.set(DEFAULT_SETTINGS['alternative'])
        self.anova_type_var.set(DEFAULT_SETTINGS['anova_type'])
        self.posthoc_type_var.set(DEFAULT_SETTINGS['posthoc_type'])
        self.grouped_analysis_var.set(DEFAULT_SETTINGS['grouped_analysis'])
        self.alpha_level_var.set(str(DEFAULT_SETTINGS['alpha_level']))
        self.subject_col_var.set(NO_SUBJECT)


    def get_config_dir(self):
        """Return the user config directory for settings (cross-platform)."""
        return config_dir()

    def open_dropped_files(self, paths):
        """Load the first supported file dropped onto the window (data file or .explt project)."""
        supported = [p for p in paths if p.lower().endswith(DATA_FILE_EXTENSIONS + PROJECT_FILE_EXTENSIONS)]
        if not supported:
            messagebox.showwarning("Unsupported File",
                                   "Drop an Excel (.xlsx, .xls), CSV, TSV/TXT file or an ExPlot project (.explt).")
            return
        path = supported[0]
        try:
            if path.lower().endswith(PROJECT_FILE_EXTENSIONS):
                self.load_project(path)
            else:
                self.load_file(path)
        except Exception as e:
            messagebox.showerror("Error Loading File", f"Could not load {os.path.basename(path)}:\n{e}")

    def setup_menu(self):
        """Setup the application menu."""
        menubar = tk.Menu(self.root)
        self.root.config(menu=menubar)
        
        # File menu
        file_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="File", menu=file_menu)
        file_menu.add_command(label="Open Excel File", command=self.open_file)
        file_menu.add_command(label="Load Example Data", command=self.load_example_data)
        file_menu.add_command(label="Export to Excel", command=self.export_to_excel)
        file_menu.add_command(label="View Data", command=self.show_data_viewer)
        file_menu.add_separator()
        file_menu.add_command(label="Save PNG", command=lambda: self.save_graph('png'))
        file_menu.add_command(label="Save PDF", command=lambda: self.save_graph('pdf'))
        file_menu.add_separator()
        file_menu.add_command(label="Save Project", command=self.save_project)
        file_menu.add_command(label="Load Project", command=self.load_project)
        file_menu.add_separator()
        file_menu.add_command(label="Exit", command=self.root.quit)
        
        # Options menu
        option_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="Options", menu=option_menu)
        option_menu.add_command(label="Default Settings", command=self.show_settings)
        
        # Help menu
        help_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="Help", menu=help_menu)
        help_menu.add_command(label="About", command=self.show_about)
        help_menu.add_command(label="Package Information", command=self.show_package_info)
        help_menu.add_separator()
        help_menu.add_command(label="Check for Updates", command=lambda: self._check_for_updates(manual=True))

    def process_excel_file(self, file_path):
        try:
            # Store file paths
            self.excel_file = file_path
            self.current_excel_file = file_path  # Store path for project saving/loading
            
            lower_path = file_path.lower()
            if lower_path.endswith('.csv') or lower_path.endswith('.tsv') or lower_path.endswith('.txt'):
                # Handle CSV/TSV files. Let pandas infer dtypes so numeric
                # columns are not loaded as strings (which would break plotting).
                # Separator, encoding and decimal comma are detected (European/instrument exports)
                self.df, read_info = read_delimited(file_path)
                print(f"Read {os.path.basename(file_path)}: {read_info}")
                # Create a single sheet name for delimited text files
                self.sheet_options = ['Sheet1']
                if hasattr(self, 'sheet_dropdown'):
                    self.sheet_dropdown['values'] = self.sheet_options
                self.sheet_var.set('Sheet1')
                
                # Initialize both raw and modified dataframes
                self.raw_df = self.df.copy()
                self.modified_df = self.df.copy()
                
                # Initialize modification tracking variables
                self.xaxis_renames = {}
                self.excluded_x_values = set()
                self.xaxis_order = []
                self.current_sheet_type = 'external'
                
                # Update columns
                self.update_columns(reset_labels=True)
            else:
                # Handle Excel files
                xls = pd.ExcelFile(file_path)
                all_sheets = xls.sheet_names
                
                # Filter out sheets that start with underscore
                visible_sheets = [sheet for sheet in all_sheets if not str(sheet).startswith('_')]
                self.sheet_options = visible_sheets
                
                # Add special options for raw and modified data
                if hasattr(self, 'raw_df') and self.raw_df is not None:
                    self.sheet_options = ['Raw Embedded Data', 'Modified Embedded Data'] + self.sheet_options
                
                # Update the sheet dropdown
                if hasattr(self, 'sheet_dropdown'):
                    self.sheet_dropdown['values'] = self.sheet_options
                
                # Set the sheet (prefer 'export' if it exists)
                if "export" in self.sheet_options:
                    sheet_name = "export"
                else:
                    sheet_name = self.sheet_options[0]
                
                # Set the sheet variable
                self.sheet_var.set(sheet_name)
                
                # Load the selected sheet
                self.load_sheet()
                
        except Exception as e:
            raise Exception(f"Error processing file: {str(e)}")
    
    def open_file(self):
        """Open an Excel file through a file dialog.
        
        Returns:
            bool: True if a file was successfully loaded, False otherwise.
        """
        file_path = filedialog.askopenfilename(
            filetypes=[
                ("All supported", "*.xlsx *.xls *.csv *.tsv *.txt"),
                ("Excel files", "*.xlsx *.xls"),
                ("CSV files", "*.csv"),
                ("TSV files", "*.tsv *.txt"),
                ("All files", "*.*"),
            ],
            title="Open Data File"
        )
        
        if file_path:
            try:
                self.process_excel_file(file_path)
                return True
            except Exception as e:
                messagebox.showerror("Error", f"Failed to open file: {str(e)}")
                return False
        return False
                
    def load_example_data(self):
        """Load the example data file included with the application."""
        # Construct the path to the example_data.xlsx file
        script_dir = os.path.dirname(os.path.abspath(__file__))
        example_data_path = os.path.join(script_dir, "example_data.xlsx")
        
        try:
            print(f"Attempting to load example data from: {example_data_path}")
            if os.path.exists(example_data_path):
                print("Example data file exists, processing...")
                try:
                    self.process_excel_file(example_data_path)
                    print("Example data loaded successfully")
                except Exception as e:
                    error_msg = f"Error processing example data file: {str(e)}"
                    print(error_msg)
                    messagebox.showerror("Error", error_msg)
            else:
                error_msg = f"Example data file not found at {example_data_path}"
                print(error_msg)
                messagebox.showerror("Error", error_msg)
        except Exception as e:
            error_msg = f"Failed to load example data: {str(e)}"
            print(error_msg)
            messagebox.showerror("Error", error_msg)
            
    def export_to_excel(self):
        """Export the current data to an Excel file, preserving any modifications.
        This includes reordering or renaming of x values.
        """
        if not hasattr(self, 'df') or self.df is None or self.df.empty:
            messagebox.showerror("Error", "No data to export. Please load data first.")
            return
            
        # Ask the user for a file to save to
        file_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            title="Export Data to Excel"
        )
        
        if not file_path:
            return  # User cancelled
            
        try:
            # Export the DataFrame to Excel
            self.df.to_excel(file_path, index=False)
            messagebox.showinfo("Success", f"Data successfully exported to {file_path}")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to export data: {str(e)}")
    
    def save_graph(self, file_format='png'):
        """Save the current graph as an image file.
        
        Args:
            file_format (str): The format to save the graph in ('png' or 'pdf')
        """
        if not hasattr(self, 'fig') or self.fig is None:
            messagebox.showerror("Error", "No graph to save. Please generate a graph first.")
            return
            
        # Set up file dialog options based on format
        if file_format == 'pdf':
            defaultextension = ".pdf"
            filetypes = [("PDF files", "*.pdf"), ("All files", "*.*")]
            title = "Save as PDF"
        else:  # Default to PNG
            defaultextension = ".png"
            filetypes = [("PNG files", "*.png"), ("All files", "*.*")]
            title = "Save as PNG"
            
        file_path = filedialog.asksaveasfilename(
            defaultextension=defaultextension,
            filetypes=filetypes,
            title=title
        )
        
        if not file_path:
            return  # User cancelled
            
        try:
            # Ensure the file has the correct extension
            if not file_path.lower().endswith(f".{file_format}"):
                file_path = f"{os.path.splitext(file_path)[0]}.{file_format}"
            
            # Save with appropriate settings based on format
            if file_format == 'pdf':
                self._save_fig_white(file_path, format='pdf', bbox_inches='tight')
                message = f"PDF saved to {file_path}"
            else:  # PNG
                self._save_fig_white(file_path, format='png', dpi=300, bbox_inches='tight')
                message = f"PNG image saved to {file_path}"
                
            messagebox.showinfo("Success", message)
            
        except Exception as e:
            messagebox.showerror("Error", f"Failed to save graph: {str(e)}")

    def show_settings(self):
        window = tk.Toplevel(self.root)
        window.title("Default Settings")
        window.geometry("650x750")
        
        # Pack the button frame first so the buttons stay visible even when the
        # window is too short to show the full tab content
        button_frame = ttk.Frame(window)
        button_frame.pack(side='bottom', fill='x', padx=10, pady=10)
        
        # Create notebook for tabs
        notebook = ttk.Notebook(window)
        notebook.pack(fill='both', expand=True, padx=10, pady=(10, 0))
        
        # Create tabs
        general_tab = ttk.Frame(notebook)
        plot_settings_tab = ttk.Frame(notebook)
        stats_tab = ttk.Frame(notebook)
        appearance_tab = ttk.Frame(notebook)
        bar_graph_tab = ttk.Frame(notebook)
        xy_plot_tab = ttk.Frame(notebook)
        colors_tab = ttk.Frame(notebook)
        
        notebook.add(general_tab, text='General')
        notebook.add(plot_settings_tab, text='Plot Settings')
        notebook.add(stats_tab, text='Statistics')
        notebook.add(appearance_tab, text='Appearance')
        notebook.add(bar_graph_tab, text='Bar Graph')
        heatmap_tab = ttk.Frame(notebook)
        notebook.add(xy_plot_tab, text='XY Plot')
        notebook.add(heatmap_tab, text='Heatmap')
        notebook.add(colors_tab, text='Colors')
        
        # Variables to hold settings
        # General tab
        self.settings_plot_kind_var = tk.StringVar(value=self.plot_kind_var.get())
        self.settings_ui_scale_var = tk.StringVar(value=self.ui_scale_var.get())
        self.settings_plot_bg_var = tk.StringVar(value=self.plot_bg_var.get())
        self.settings_check_updates_var = tk.BooleanVar(value=self.check_updates_var.get() if hasattr(self, 'check_updates_var') else True)
        self.settings_start_maximized_var = tk.BooleanVar(value=self.start_maximized_var.get() if hasattr(self, 'start_maximized_var') else True)
        
        # Plot Settings tab
        self.settings_show_stripplot_var = tk.BooleanVar(value=self.show_stripplot_var.get())
        self.settings_strip_color_mode_var = tk.StringVar(value=self.strip_color_mode_var.get())
        self.settings_strip_custom_color_var = tk.StringVar(value=self.strip_custom_color_var.get())
        self.settings_strip_size_var = tk.DoubleVar(value=self.strip_size_var.get())
        self.settings_strip_alpha_var = tk.DoubleVar(value=self.strip_alpha_var.get())
        self.settings_strip_jitter_var = tk.StringVar(value=self.strip_jitter_var.get())
        self.settings_strip_marker_var = tk.StringVar(value=self.strip_marker_var.get())
        self.settings_errorbar_type_var = tk.StringVar(value=self.errorbar_type_var.get())
        self.settings_errorbar_black_var = tk.BooleanVar(value=self.errorbar_black_var.get())
        self.settings_errorbar_capsize_var = tk.StringVar(value=self.errorbar_capsize_var.get())
        
        # Bar Graph tab
        self.settings_bar_outline_var = tk.BooleanVar(value=self.bar_outline_var.get())
        self.settings_upward_errorbar_var = tk.BooleanVar(value=self.upward_errorbar_var.get())
        
        # Statistics tab
        self.settings_use_stats_var = tk.BooleanVar(value=self.use_stats_var.get())
        self.settings_ttest_type_var = tk.StringVar(value=self.ttest_type_var.get())
        self.settings_ttest_alternative_var = tk.StringVar(value=self.ttest_alternative_var.get())
        self.settings_anova_type_var = tk.StringVar(value=self.anova_type_var.get())
        self.settings_alpha_level_var = tk.StringVar(value=self.alpha_level_var.get())
        self.settings_posthoc_type_var = tk.StringVar(value=self.posthoc_type_var.get())
        self.settings_grouped_analysis_var = tk.StringVar(value=self.grouped_analysis_var.get())
        
        # Bar Graph tab
        self.settings_bar_gap_multiplier_var = tk.DoubleVar(value=self.bar_gap_multiplier_var.get())
        
        # Appearance tab
        self.settings_linewidth = tk.DoubleVar(value=self.linewidth.get())
        self.settings_plot_width_var = tk.DoubleVar(value=self.plot_width_var.get())
        self.settings_plot_height_var = tk.DoubleVar(value=self.plot_height_var.get())
        self.settings_preview_dpi_var = tk.IntVar(value=self.preview_dpi.get() if hasattr(self, 'preview_dpi') else 175)

        try:
            self.settings_ybreak_marker_style_var = tk.StringVar(value=self.ybreak_marker_style_var.get())
        except Exception:
            self.settings_ybreak_marker_style_var = tk.StringVar(value="Connected")

        try:
            gap_val = 0.07
            if hasattr(self, 'ybreak_gap_entry'):
                gap_str = self.ybreak_gap_entry.get().strip()
                if gap_str:
                    if '-' in gap_str and not gap_str.startswith('-'):
                        gap_str = gap_str.split('-')[0]
                    gap_val = float(gap_str)
            gap_val = max(0.0, min(0.3, gap_val))
        except Exception:
            gap_val = 0.07
        self.settings_ybreak_gap_var = tk.DoubleVar(value=gap_val)
        
        # XY Plot tab
        self.settings_xy_marker_mode_var = tk.StringVar(value=self.xy_marker_mode_var.get())
        self.settings_xy_marker_symbol_var = tk.StringVar(value=self.xy_marker_symbol_var.get())
        self.settings_xy_marker_size_var = tk.DoubleVar(value=self.xy_marker_size_var.get())
        self.settings_xy_filled_var = tk.BooleanVar(value=self.xy_filled_var.get())
        self.settings_xy_line_style_var = tk.StringVar(value=self.xy_line_style_var.get())
        self.settings_xy_line_black_var = tk.BooleanVar(value=self.xy_line_black_var.get())
        self.settings_xy_connect_var = tk.BooleanVar(value=self.xy_connect_var.get())
        self.settings_xy_show_mean_var = tk.BooleanVar(value=self.xy_show_mean_var.get())
        self.settings_xy_show_mean_errorbars_var = tk.BooleanVar(value=self.xy_show_mean_errorbars_var.get())
        self.settings_xy_draw_band_var = tk.BooleanVar(value=self.xy_draw_band_var.get())
        self.settings_xy_tolerance_band_var = tk.BooleanVar(value=self.xy_tolerance_band_var.get())
        self.settings_xy_tolerance_value_var = tk.DoubleVar(value=self.xy_tolerance_value_var.get())
        self.settings_xy_tolerance_mode_var = tk.StringVar(value=self.xy_tolerance_mode_var.get())
        self.settings_xy_tolerance_fixed_value_var = tk.DoubleVar(value=self.xy_tolerance_fixed_value_var.get())
        self.settings_xy_tolerance_show_mean_line_var = tk.BooleanVar(value=self.xy_tolerance_show_mean_line_var.get())
        self.settings_xy_tolerance_show_mean_text_var = tk.BooleanVar(value=self.xy_tolerance_show_mean_text_var.get())
        self.settings_xy_tolerance_xmin_var = tk.StringVar(value=self.xy_tolerance_xmin_var.get())
        self.settings_xy_tolerance_xmax_var = tk.StringVar(value=self.xy_tolerance_xmax_var.get())
        self.settings_xy_precomputed_error_var = tk.BooleanVar(value=self.xy_precomputed_error_var.get())
        self.settings_xy_error_col_var = tk.StringVar(value=self.xy_error_col_var.get())
        self.settings_xy_error_col_map_var = tk.StringVar(value=self.xy_error_col_map_var.get())
        
        # Heatmap tab
        self.settings_heatmap_mode_var = tk.StringVar(value=self.heatmap_mode_var.get())
        self.settings_heatmap_cmap_var = tk.StringVar(value=self.heatmap_cmap_var.get())
        self.settings_heatmap_annot_var = tk.BooleanVar(value=self.heatmap_annot_var.get())
        self.settings_heatmap_fmt_var = tk.StringVar(value=self.heatmap_fmt_var.get())
        self.settings_heatmap_aggfunc_var = tk.StringVar(value=self.heatmap_aggfunc_var.get())
        self.settings_heatmap_cbar_width_var = tk.DoubleVar(value=self.heatmap_cbar_width_var.get())
        self.settings_heatmap_annot_fontsize_var = tk.IntVar(value=self.heatmap_annot_fontsize_var.get())
        self.settings_heatmap_vmin_var = tk.StringVar(value=self.heatmap_vmin_var.get())
        self.settings_heatmap_vmax_var = tk.StringVar(value=self.heatmap_vmax_var.get())
        self.settings_heatmap_cmap_invert_var = tk.BooleanVar(value=self.heatmap_cmap_invert_var.get())
        
        # Colors tab
        self.settings_single_color_var = tk.StringVar(value=self.single_color_var.get() if hasattr(self, 'single_color_var') else list(self.custom_colors.keys())[0])
        self.settings_palette_var = tk.StringVar(value=self.palette_var.get() if hasattr(self, 'palette_var') else list(self.custom_palettes.keys())[0])
        self.settings_outline_color_var = tk.StringVar(value=self.outline_color_var.get())
        
        # General Tab Content
        ttk.Label(general_tab, text="Default Plot Type:", anchor="w").grid(row=0, column=0, sticky="w", padx=10, pady=10)
        ttk.Combobox(general_tab, textvariable=self.settings_plot_kind_var, values=["bar", "box", "violin", "xy", "histogram", "heatmap"], width=15, state="readonly").grid(row=0, column=1, sticky="w", padx=10, pady=10)

        ttk.Checkbutton(general_tab, text="Start maximized", variable=self.settings_start_maximized_var).grid(row=1, column=0, columnspan=2, sticky="w", padx=10, pady=5)
        ttk.Checkbutton(general_tab, text="Check for updates on startup", variable=self.settings_check_updates_var).grid(row=2, column=0, columnspan=2, sticky="w", padx=10, pady=5)
        
        # Plot Settings Tab Content
        # Stripplot section with compact 2-column layout
        strip_frame = ttk.LabelFrame(plot_settings_tab, text="Stripplot", padding=5)
        strip_frame.grid(row=0, column=0, columnspan=2, sticky="ew", padx=10, pady=5)
        
        ttk.Checkbutton(strip_frame, text="Overlay single data points (Stripplot)", variable=self.settings_show_stripplot_var).grid(row=0, column=0, columnspan=2, sticky="w", pady=2)
        
        # Row 1: Color and Marker
        ttk.Label(strip_frame, text="Color:").grid(row=1, column=0, sticky="w", padx=2, pady=2)
        self.strip_color_combo = ttk.Combobox(strip_frame, textvariable=self.settings_strip_color_mode_var, values=["Black", "Palette", "Single color", "Custom"], width=12, state="readonly")
        self.strip_color_combo.grid(row=1, column=1, sticky="w", padx=2, pady=2)
        self.strip_color_combo.bind('<<ComboboxSelected>>', lambda e: self._update_strip_color_ui())
        
        ttk.Label(strip_frame, text="Marker:").grid(row=1, column=2, sticky="w", padx=(8,2), pady=2)
        ttk.Combobox(strip_frame, textvariable=self.settings_strip_marker_var, values=["o", "s", "^", "D", "v", "P", "X", "+", "x", "*", "."], width=12, state="readonly").grid(row=1, column=3, sticky="w", padx=2, pady=2)
        
        # Row 2: Size and Alpha
        ttk.Label(strip_frame, text="Size:").grid(row=2, column=0, sticky="w", padx=2, pady=2)
        tk.Spinbox(strip_frame, from_=1, to=20, increment=0.5, textvariable=self.settings_strip_size_var, width=6).grid(row=2, column=1, sticky="w", padx=2, pady=2)
        
        ttk.Label(strip_frame, text="Alpha:").grid(row=2, column=2, sticky="w", padx=(8,2), pady=2)
        tk.Spinbox(strip_frame, from_=0.05, to=1.0, increment=0.05, textvariable=self.settings_strip_alpha_var, width=6).grid(row=2, column=3, sticky="w", padx=2, pady=2)
        
        # Row 3: Placement and Custom color
        ttk.Label(strip_frame, text="Placement:").grid(row=3, column=0, sticky="w", padx=2, pady=2)
        ttk.Combobox(strip_frame, textvariable=self.settings_strip_jitter_var, values=["None", "Tight", "Auto", "Wide"], width=12, state="readonly").grid(row=3, column=1, sticky="w", padx=2, pady=2)
        
        # Custom color picker (initially hidden, in column 2-3)
        self.strip_color_button = ttk.Button(strip_frame, text="Choose", 
                                           style='Accent.TButton', width=8,
                                           command=lambda: self._choose_strip_color())
        
        # Initialize UI state
        self._update_strip_color_ui()
        
        ttk.Label(plot_settings_tab, text="Error bar type:", anchor="w").grid(row=1, column=0, sticky="w", padx=10, pady=10)
        ttk.Combobox(plot_settings_tab, textvariable=self.settings_errorbar_type_var, values=["SD", "SEM"], width=15, state="readonly").grid(row=1, column=1, sticky="w", padx=10, pady=10)
        
        ttk.Checkbutton(plot_settings_tab, text="Black error bars", variable=self.settings_errorbar_black_var).grid(row=2, column=0, sticky="w", padx=10, pady=5)
        
        ttk.Label(plot_settings_tab, text="Error bar capsize:", anchor="w").grid(row=3, column=0, sticky="w", padx=10, pady=10)
        ttk.Combobox(plot_settings_tab, textvariable=self.settings_errorbar_capsize_var, values=["Default", "None", "Small", "Medium", "Large"], width=15, state="readonly").grid(row=3, column=1, sticky="w", padx=10, pady=10)
        
        # Statistics Tab Content
        # Use statistics checkbox at the top
        ttk.Checkbutton(stats_tab, text="Use statistics by default", variable=self.settings_use_stats_var).grid(row=0, column=0, columnspan=2, sticky="w", padx=10, pady=5)
        
        ttk.Label(stats_tab, text="t-test type:", anchor="w").grid(row=1, column=0, sticky="w", padx=10, pady=10)
        ttest_options = ["Student's t-test (unpaired, equal variances)", "Welch's t-test (unpaired, unequal variances)", "Paired t-test", "Mann-Whitney U test (non-parametric)", "Wilcoxon signed-rank test (non-parametric)"]
        ttk.Combobox(stats_tab, textvariable=self.settings_ttest_type_var, values=ttest_options, width=35, state="readonly").grid(row=1, column=1, sticky="w", padx=10, pady=10)
        
        ttk.Label(stats_tab, text="T-test Alternative:", anchor="w").grid(row=2, column=0, sticky="w", padx=10, pady=10)
        ttest_alternative_options = ["two-sided", "less", "greater"]
        ttk.Combobox(stats_tab, textvariable=self.settings_ttest_alternative_var, values=ttest_alternative_options, width=35, state="readonly").grid(row=2, column=1, sticky="w", padx=10, pady=10)
        
        ttk.Label(stats_tab, text="ANOVA type:", anchor="w").grid(row=3, column=0, sticky="w", padx=10, pady=10)
        anova_options = ["One-way ANOVA", "Welch's ANOVA", "Repeated measures ANOVA", "Kruskal-Wallis H test (non-parametric)", "Friedman test (non-parametric)"]
        ttk.Combobox(stats_tab, textvariable=self.settings_anova_type_var, values=anova_options, width=35, state="readonly").grid(row=3, column=1, sticky="w", padx=10, pady=10)
        
        ttk.Label(stats_tab, text="Alpha level:", anchor="w").grid(row=4, column=0, sticky="w", padx=10, pady=10)
        alpha_options = ["0.05", "0.01", "0.001", "0.0001"]
        ttk.Combobox(stats_tab, textvariable=self.settings_alpha_level_var, values=alpha_options, width=35, state="readonly").grid(row=4, column=1, sticky="w", padx=10, pady=10)
        
        ttk.Label(stats_tab, text="Post-hoc test:", anchor="w").grid(row=5, column=0, sticky="w", padx=10, pady=10)
        ttk.Combobox(stats_tab, textvariable=self.settings_posthoc_type_var, values=POSTHOC_OPTIONS, width=35, state="readonly").grid(row=5, column=1, sticky="w", padx=10, pady=10)

        ttk.Label(stats_tab, text="Grouped data:", anchor="w").grid(row=6, column=0, sticky="w", padx=10, pady=10)
        ttk.Combobox(stats_tab, textvariable=self.settings_grouped_analysis_var, values=GROUPED_OPTIONS, width=35, state="readonly").grid(row=6, column=1, sticky="w", padx=10, pady=10)
        
        # Appearance Tab Content
        ttk.Label(appearance_tab, text="Line width:", anchor="w").grid(row=0, column=0, sticky="w", padx=10, pady=10)
        tk.Spinbox(appearance_tab, from_=0.5, to=5.0, increment=0.5, textvariable=self.settings_linewidth, width=5).grid(row=0, column=1, sticky="w", padx=10, pady=10)
        
        ttk.Label(appearance_tab, text="Plot width (inches):", anchor="w").grid(row=1, column=0, sticky="w", padx=10, pady=10)
        tk.Spinbox(appearance_tab, from_=0.5, to=5.0, increment=0.1, textvariable=self.settings_plot_width_var, width=5).grid(row=1, column=1, sticky="w", padx=10, pady=10)
        
        ttk.Label(appearance_tab, text="Plot height (inches):", anchor="w").grid(row=2, column=0, sticky="w", padx=10, pady=10)
        tk.Spinbox(appearance_tab, from_=0.5, to=5.0, increment=0.1, textvariable=self.settings_plot_height_var, width=5).grid(row=2, column=1, sticky="w", padx=10, pady=10)
        
        ttk.Label(appearance_tab, text="Preview DPI:", anchor="w").grid(row=3, column=0, sticky="w", padx=10, pady=10)
        tk.Spinbox(appearance_tab, from_=50, to=300, increment=25, textvariable=self.settings_preview_dpi_var, width=5).grid(row=3, column=1, sticky="w", padx=10, pady=10)

        ttk.Label(appearance_tab, text="Y-break gap:", anchor="w").grid(row=4, column=0, sticky="w", padx=10, pady=10)
        tk.Spinbox(appearance_tab, from_=0.0, to=0.3, increment=0.01, textvariable=self.settings_ybreak_gap_var, width=6).grid(row=4, column=1, sticky="w", padx=10, pady=10)

        ttk.Label(appearance_tab, text="Y-break marker:", anchor="w").grid(row=5, column=0, sticky="w", padx=10, pady=10)
        ttk.Combobox(appearance_tab, textvariable=self.settings_ybreak_marker_style_var, values=["Connected", "Diagonal"], width=12, state="readonly").grid(row=5, column=1, sticky="w", padx=10, pady=10)

        ttk.Label(appearance_tab, text="Interface scale:", anchor="w").grid(row=6, column=0, sticky="w", padx=10, pady=10)
        ttk.Combobox(appearance_tab, textvariable=self.settings_ui_scale_var, values=UI_SCALE_OPTIONS, width=12, state="readonly").grid(row=6, column=1, sticky="w", padx=10, pady=10)
        ttk.Label(appearance_tab, text="Size of the app's text and controls. Takes effect after restarting ExPlot.\n"
                                       "Auto adapts to HiDPI screens on Linux; Windows and macOS scale natively.",
                  foreground='gray').grid(row=7, column=0, columnspan=2, sticky="w", padx=10, pady=(0, 10))

        ttk.Label(appearance_tab, text="Plot background:", anchor="w").grid(row=8, column=0, sticky="w", padx=10, pady=10)
        ttk.Combobox(appearance_tab, textvariable=self.settings_plot_bg_var, values=["Theme", "White"], width=12, state="readonly").grid(row=8, column=1, sticky="w", padx=10, pady=10)
        ttk.Label(appearance_tab, text="Theme matches the preview background to the app theme.\n"
                                       "Exports are always white regardless of this setting.",
                  foreground='gray').grid(row=9, column=0, columnspan=2, sticky="w", padx=10, pady=(0, 10))
        
        # Bar Graph Tab Content
        ttk.Checkbutton(bar_graph_tab, text="Draw bar outlines", variable=self.settings_bar_outline_var).grid(row=0, column=0, sticky="w", padx=10, pady=10)
        ttk.Checkbutton(bar_graph_tab, text="Upward-only error bars", variable=self.settings_upward_errorbar_var).grid(row=1, column=0, sticky="w", padx=10, pady=10)
        
        ttk.Label(bar_graph_tab, text="Bar gap multiplier:", anchor="w").grid(row=2, column=0, sticky="w", padx=10, pady=10)
        tk.Spinbox(bar_graph_tab, from_=0.5, to=1.0, increment=0.05, textvariable=self.settings_bar_gap_multiplier_var, width=5).grid(row=2, column=1, sticky="w", padx=10, pady=10)
        
        # XY Plot Tab Content
        ttk.Label(xy_plot_tab, text="Marker Mode:", anchor="w").grid(row=0, column=0, sticky="w", padx=10, pady=10)
        ttk.Combobox(xy_plot_tab, textvariable=self.settings_xy_marker_mode_var, values=["Single", "Varied"], width=10, state="readonly").grid(row=0, column=1, sticky="w", padx=10, pady=10)
        
        ttk.Label(xy_plot_tab, text="Marker Symbol:", anchor="w").grid(row=1, column=0, sticky="w", padx=10, pady=10)
        ttk.Combobox(xy_plot_tab, textvariable=self.settings_xy_marker_symbol_var, values=["o", "s", "^", "D", "v", "P", "X", "+", "x", "*", "."], width=5, state="readonly").grid(row=1, column=1, sticky="w", padx=10, pady=10)
        
        ttk.Label(xy_plot_tab, text="Marker Size:", anchor="w").grid(row=2, column=0, sticky="w", padx=10, pady=10)
        tk.Spinbox(xy_plot_tab, from_=1, to=15, increment=0.5, textvariable=self.settings_xy_marker_size_var, width=5).grid(row=2, column=1, sticky="w", padx=10, pady=10)
        
        ttk.Checkbutton(xy_plot_tab, text="Filled Symbols", variable=self.settings_xy_filled_var).grid(row=3, column=0, sticky="w", padx=10, pady=5, columnspan=2)
        
        ttk.Label(xy_plot_tab, text="Line Style:", anchor="w").grid(row=4, column=0, sticky="w", padx=10, pady=10)
        ttk.Combobox(xy_plot_tab, textvariable=self.settings_xy_line_style_var, values=["solid", "dashed", "dotted", "dashdot"], width=10, state="readonly").grid(row=4, column=1, sticky="w", padx=10, pady=10)
        
        ttk.Checkbutton(xy_plot_tab, text="Lines in Black", variable=self.settings_xy_line_black_var).grid(row=5, column=0, sticky="w", padx=10, pady=5, columnspan=2)
        ttk.Checkbutton(xy_plot_tab, text="Connect Mean with Lines", variable=self.settings_xy_connect_var).grid(row=6, column=0, sticky="w", padx=10, pady=5, columnspan=2)
        ttk.Checkbutton(xy_plot_tab, text="Show Mean Values", variable=self.settings_xy_show_mean_var).grid(row=7, column=0, sticky="w", padx=10, pady=5, columnspan=2)
        ttk.Checkbutton(xy_plot_tab, text="With Error Bars", variable=self.settings_xy_show_mean_errorbars_var).grid(row=8, column=0, sticky="w", padx=30, pady=5, columnspan=2)
        ttk.Checkbutton(xy_plot_tab, text="Draw Bands", variable=self.settings_xy_draw_band_var).grid(row=9, column=0, sticky="w", padx=10, pady=5, columnspan=2)
        ttk.Checkbutton(xy_plot_tab, text="Tolerance Band (±%)", variable=self.settings_xy_tolerance_band_var).grid(row=10, column=0, sticky="w", padx=10, pady=5)
        tk.Spinbox(xy_plot_tab, from_=0.1, to=100.0, increment=0.5, textvariable=self.settings_xy_tolerance_value_var, width=6).grid(row=10, column=1, sticky="w", padx=10, pady=5)
        # Tolerance mode
        tol_mode_row = 14
        ttk.Label(xy_plot_tab, text="Tol. mode:", anchor="w").grid(row=tol_mode_row, column=0, sticky="w", padx=10, pady=2)
        tol_mode_f = ttk.Frame(xy_plot_tab)
        tol_mode_f.grid(row=tol_mode_row, column=1, sticky="w", padx=10, pady=2)
        ttk.Radiobutton(tol_mode_f, text="Mean ±%", variable=self.settings_xy_tolerance_mode_var, value="mean").pack(side="left")
        ttk.Radiobutton(tol_mode_f, text="Mean ±val", variable=self.settings_xy_tolerance_mode_var, value="fixed").pack(side="left", padx=(4,0))
        ttk.Entry(tol_mode_f, textvariable=self.settings_xy_tolerance_fixed_value_var, width=6).pack(side="left", padx=(4,0))
        ttk.Label(xy_plot_tab, text="Tol. x interval:", anchor="w").grid(row=11, column=0, sticky="w", padx=10, pady=2)
        tol_x_frame = ttk.Frame(xy_plot_tab)
        tol_x_frame.grid(row=11, column=1, sticky="w", padx=10, pady=2)
        ttk.Entry(tol_x_frame, textvariable=self.settings_xy_tolerance_xmin_var, width=6).pack(side="left")
        ttk.Label(tol_x_frame, text=" - ").pack(side="left")
        ttk.Entry(tol_x_frame, textvariable=self.settings_xy_tolerance_xmax_var, width=6).pack(side="left")
        ttk.Checkbutton(xy_plot_tab, text="Show Mean Line", variable=self.settings_xy_tolerance_show_mean_line_var).grid(row=12, column=0, sticky="w", padx=10, pady=5)
        ttk.Checkbutton(xy_plot_tab, text="Show Mean Text", variable=self.settings_xy_tolerance_show_mean_text_var).grid(row=12, column=1, sticky="w", padx=10, pady=5)
        ttk.Checkbutton(xy_plot_tab, text="Precomputed Error Col", variable=self.settings_xy_precomputed_error_var).grid(row=13, column=0, sticky="w", padx=10, pady=5)
        ttk.Entry(xy_plot_tab, textvariable=self.settings_xy_error_col_var, width=15).grid(row=13, column=1, sticky="w", padx=10, pady=5)
        ttk.Label(xy_plot_tab, text="Error Col Map (JSON):").grid(row=14, column=0, sticky="w", padx=10, pady=5)
        ttk.Entry(xy_plot_tab, textvariable=self.settings_xy_error_col_map_var, width=30).grid(row=14, column=1, sticky="w", padx=10, pady=5)
        
        # Heatmap Tab Content
        ttk.Label(heatmap_tab, text="Mode:", anchor="w").grid(row=0, column=0, sticky="w", padx=10, pady=8)
        ttk.Combobox(heatmap_tab, textvariable=self.settings_heatmap_mode_var, values=["correlation", "pivot"], width=12, state="readonly").grid(row=0, column=1, sticky="w", padx=10, pady=8)
        
        ttk.Label(heatmap_tab, text="Colormap:", anchor="w").grid(row=1, column=0, sticky="w", padx=10, pady=8)
        ttk.Combobox(heatmap_tab, textvariable=self.settings_heatmap_cmap_var, values=["coolwarm", "RdBu", "viridis", "plasma",
                              "inferno", "magma", "cividis",
                              "YlOrRd", "YlGnBu", "Blues",
                              "Greens", "Reds", "Oranges",
                              "Purples", "Greys",
                              "Spectral", "bwr", "seismic",
                              "turbo", "jet", "rainbow"], width=14, state="readonly").grid(row=1, column=1, sticky="w", padx=10, pady=8)
        
        ttk.Checkbutton(heatmap_tab, text="Show annotations", variable=self.settings_heatmap_annot_var).grid(row=2, column=0, columnspan=2, sticky="w", padx=10, pady=5)
        
        ttk.Label(heatmap_tab, text="Annotation size (0=auto):", anchor="w").grid(row=3, column=0, sticky="w", padx=10, pady=8)
        tk.Spinbox(heatmap_tab, from_=0, to=24, increment=1, textvariable=self.settings_heatmap_annot_fontsize_var, width=5).grid(row=3, column=1, sticky="w", padx=10, pady=8)
        
        ttk.Label(heatmap_tab, text="Format:", anchor="w").grid(row=4, column=0, sticky="w", padx=10, pady=8)
        ttk.Combobox(heatmap_tab, textvariable=self.settings_heatmap_fmt_var, values=[".2f", ".3f", ".1f", ".0f", ".2g"], width=8, state="readonly").grid(row=4, column=1, sticky="w", padx=10, pady=8)
        
        ttk.Label(heatmap_tab, text="Aggregation:", anchor="w").grid(row=5, column=0, sticky="w", padx=10, pady=8)
        ttk.Combobox(heatmap_tab, textvariable=self.settings_heatmap_aggfunc_var, values=["mean", "median", "sum", "count", "std"], width=8, state="readonly").grid(row=5, column=1, sticky="w", padx=10, pady=8)
        
        ttk.Label(heatmap_tab, text="Colorbar width (%):", anchor="w").grid(row=6, column=0, sticky="w", padx=10, pady=8)
        tk.Spinbox(heatmap_tab, from_=1, to=15, increment=0.5, textvariable=self.settings_heatmap_cbar_width_var, width=5).grid(row=6, column=1, sticky="w", padx=10, pady=8)
        
        ttk.Label(heatmap_tab, text="Colorbar min (blank=auto):", anchor="w").grid(row=7, column=0, sticky="w", padx=10, pady=8)
        ttk.Entry(heatmap_tab, textvariable=self.settings_heatmap_vmin_var, width=10).grid(row=7, column=1, sticky="w", padx=10, pady=8)
        
        ttk.Label(heatmap_tab, text="Colorbar max (blank=auto):", anchor="w").grid(row=8, column=0, sticky="w", padx=10, pady=8)
        ttk.Entry(heatmap_tab, textvariable=self.settings_heatmap_vmax_var, width=10).grid(row=8, column=1, sticky="w", padx=10, pady=8)
        
        ttk.Checkbutton(heatmap_tab, text="Invert colormap", variable=self.settings_heatmap_cmap_invert_var).grid(row=9, column=0, columnspan=2, sticky="w", padx=10, pady=5)
        
        # Colors Tab Content
        # Reset colors/palettes section
        reset_frame = ttk.Frame(colors_tab)
        reset_frame.grid(row=0, column=0, columnspan=2, sticky="w", padx=10, pady=(10, 20))
        
        ttk.Label(reset_frame, text="Reset options:", font=(None, 10, 'bold')).pack(side=tk.LEFT, padx=5)
        
        def reset_colors():
            if messagebox.askyesno("Reset Colors", "This will delete your custom colors and cannot be undone. Continue?"):
                if os.path.exists(self.custom_colors_file):
                    os.remove(self.custom_colors_file)
                self.load_custom_colors_palettes()
                self.update_color_palette_dropdowns()
                messagebox.showinfo("Reset Colors", "Colors have been reset to default.")
                
        def reset_palettes():
            if messagebox.askyesno("Reset Palettes", "This will delete your custom palettes and cannot be undone. Continue?"):
                if os.path.exists(self.custom_palettes_file):
                    os.remove(self.custom_palettes_file)
                self.load_custom_colors_palettes()
                self.update_color_palette_dropdowns()
                messagebox.showinfo("Reset Palettes", "Color palettes have been reset to default.")
        
        ttk.Button(reset_frame, text="Reset Colors", command=reset_colors, width=15).pack(side=tk.LEFT, padx=5)
        ttk.Button(reset_frame, text="Reset Palettes", command=reset_palettes, width=15).pack(side=tk.LEFT, padx=5)
        
        # Single Color section
        ttk.Label(colors_tab, text="Single Data Color:", anchor="w", font=(None, 10, 'bold')).grid(row=1, column=0, sticky="w", padx=10, pady=(10, 5))
        self.settings_single_color_dropdown = ttk.Combobox(colors_tab, textvariable=self.settings_single_color_var, values=list(self.custom_colors.keys()), width=20, state="readonly")
        self.settings_single_color_dropdown.grid(row=1, column=0, sticky="w", padx=10, pady=5)
        
        # Create a frame for the color preview
        single_color_preview_frame = ttk.Frame(colors_tab)
        single_color_preview_frame.grid(row=2, column=0, sticky="w", padx=10, pady=5)
        self.settings_single_color_preview = tk.Canvas(single_color_preview_frame, width=60, height=20, highlightthickness=1, bg='white')
        self.settings_single_color_preview.pack()
        
        # Function to update single color preview
        def update_settings_single_color_preview(event=None):
            self.settings_single_color_preview.delete('all')
            name = self.settings_single_color_var.get()
            hexcode = self.custom_colors.get(name)
            if hexcode:
                self.settings_single_color_preview.create_rectangle(10, 2, 50, 18, fill=hexcode, outline='black')
            else:
                # If color not found, reset to first available color
                if self.custom_colors:
                    self.settings_single_color_var.set(list(self.custom_colors.keys())[0])
                    update_settings_single_color_preview()
        
        self.settings_single_color_dropdown.bind('<<ComboboxSelected>>', update_settings_single_color_preview)
        update_settings_single_color_preview()
        
        # Group Palette section
        ttk.Label(colors_tab, text="Group Palette:", anchor="w", font=(None, 10, 'bold')).grid(row=3, column=0, sticky="w", padx=10, pady=(20, 5))
        self.settings_palette_dropdown = ttk.Combobox(colors_tab, textvariable=self.settings_palette_var, values=list(self.custom_palettes.keys()), width=20, state="readonly")
        self.settings_palette_dropdown.grid(row=4, column=0, sticky="w", padx=10, pady=5)
        
        # Create a frame for the palette preview
        palette_preview_frame = ttk.Frame(colors_tab)
        palette_preview_frame.grid(row=5, column=0, sticky="ew", padx=10, pady=5)
        self.settings_palette_preview = tk.Canvas(palette_preview_frame, height=20, highlightthickness=1, bg='white')
        self.settings_palette_preview.pack(fill='x')
        
        # Function to update palette preview
        def update_settings_palette_preview(event=None):
            self.settings_palette_preview.delete('all')
            name = self.settings_palette_var.get()
            colors = self.custom_palettes.get(name, [])
            if colors:
                for i, hexcode in enumerate(colors):
                    x0 = 5 + i*14
                    x1 = x0 + 12
                    self.settings_palette_preview.create_rectangle(x0, 2, x1, 18, fill=hexcode, outline='black')
            else:
                # If palette not found, reset to first available palette
                if self.custom_palettes:
                    self.settings_palette_var.set(list(self.custom_palettes.keys())[0])
                    update_settings_palette_preview()
        
        self.settings_palette_dropdown.bind('<<ComboboxSelected>>', update_settings_palette_preview)
        update_settings_palette_preview()
        
        # Outline Color section
        ttk.Label(colors_tab, text="Outline Color:", anchor="w", font=(None, 10, 'bold')).grid(row=6, column=0, sticky="w", padx=10, pady=(20, 5))
        outline_frame = ttk.Frame(colors_tab)
        outline_frame.grid(row=7, column=0, sticky="w", padx=10, pady=5)
        
        ttk.Radiobutton(outline_frame, text="As set", variable=self.settings_outline_color_var, value="as_set").pack(anchor="w", pady=2)
        ttk.Radiobutton(outline_frame, text="Black", variable=self.settings_outline_color_var, value="black").pack(anchor="w", pady=2)
        ttk.Radiobutton(outline_frame, text="Gray", variable=self.settings_outline_color_var, value="gray").pack(anchor="w", pady=2)
        ttk.Radiobutton(outline_frame, text="White", variable=self.settings_outline_color_var, value="white").pack(anchor="w", pady=2)
        
        # Buttons at the bottom
        def save_settings():
            # Update main variables from settings first
            self.bar_outline_var.set(self.settings_bar_outline_var.get())
            self.bar_gap_multiplier_var.set(self.settings_bar_gap_multiplier_var.get())
            # Update color settings
            self.single_color_var.set(self.settings_single_color_var.get())
            self.palette_var.set(self.settings_palette_var.get())
            self.outline_color_var.set(self.settings_outline_color_var.get())
            # Update preview DPI
            if hasattr(self, 'preview_dpi'):
                self.preview_dpi.set(self.settings_preview_dpi_var.get())

            if hasattr(self, 'start_maximized_var') and hasattr(self, 'settings_start_maximized_var'):
                self.start_maximized_var.set(self.settings_start_maximized_var.get())
            if hasattr(self, 'settings_ui_scale_var'):
                self.ui_scale_var.set(self.settings_ui_scale_var.get())
            if hasattr(self, 'settings_plot_bg_var') and hasattr(self, 'plot_bg_var'):
                self.plot_bg_var.set(self.settings_plot_bg_var.get())
                self.update_colors()
            if hasattr(self, 'settings_check_updates_var') and hasattr(self, 'check_updates_var'):
                self.check_updates_var.set(self.settings_check_updates_var.get())

            try:
                if hasattr(self, 'ybreak_marker_style_var') and hasattr(self, 'settings_ybreak_marker_style_var'):
                    self.ybreak_marker_style_var.set(self.settings_ybreak_marker_style_var.get())
                    if hasattr(self, 'ybreak_marker_style_user_set_var'):
                        self.ybreak_marker_style_user_set_var.set(True)
            except Exception:
                pass

            try:
                if hasattr(self, 'ybreak_gap_entry') and hasattr(self, 'settings_ybreak_gap_var'):
                    gap = float(self.settings_ybreak_gap_var.get())
                    gap = max(0.0, min(0.3, gap))
                    self.ybreak_gap_entry.delete(0, tk.END)
                    self.ybreak_gap_entry.insert(0, f"{gap:g}")
            except Exception:
                pass
            # Update heatmap settings
            self.heatmap_mode_var.set(self.settings_heatmap_mode_var.get())
            self.heatmap_cmap_var.set(self.settings_heatmap_cmap_var.get())
            self.heatmap_annot_var.set(self.settings_heatmap_annot_var.get())
            self.heatmap_fmt_var.set(self.settings_heatmap_fmt_var.get())
            self.heatmap_aggfunc_var.set(self.settings_heatmap_aggfunc_var.get())
            self.heatmap_cbar_width_var.set(self.settings_heatmap_cbar_width_var.get())
            self.heatmap_annot_fontsize_var.set(self.settings_heatmap_annot_fontsize_var.get())
            self.heatmap_vmin_var.set(self.settings_heatmap_vmin_var.get())
            self.heatmap_vmax_var.set(self.settings_heatmap_vmax_var.get())
            self.heatmap_cmap_invert_var.set(self.settings_heatmap_cmap_invert_var.get())
            # Then save preferences
            self.save_user_preferences()
            messagebox.showinfo("Settings Saved", "Your preferences have been saved.")
            window.destroy()
            
        def reset_all_preferences():
            if messagebox.askyesno("Reset All Preferences", "This will reset all preferences to default values and cannot be undone. Continue?"):
                if os.path.exists(self.default_settings_file):
                    os.remove(self.default_settings_file)
                messagebox.showinfo("Reset Preferences", "All preferences have been reset to default values.")
                window.destroy()
        
        ttk.Button(button_frame, text="Save Settings", command=save_settings, width=15).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="Reset All Preferences", command=reset_all_preferences, width=20).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="Cancel", command=window.destroy, width=10).pack(side=tk.RIGHT, padx=5)
        
        # Grow the window to fit the tallest tab, capped to the screen size
        window.update_idletasks()
        width = min(max(650, window.winfo_reqwidth()), window.winfo_screenwidth() - 60)
        height = min(max(750, window.winfo_reqheight()), window.winfo_screenheight() - 60)
        window.geometry(f"{width}x{height}")
        window.minsize(min(width, 600), min(height, 450))

    def show_data_viewer(self):
        """Open a popup window showing the loaded DataFrame in a scrollable table."""
        if not hasattr(self, 'df') or self.df is None or self.df.empty:
            messagebox.showinfo("Data Viewer", "No data loaded. Please open a file first.")
            return

        viewer = tk.Toplevel(self.root)
        viewer.title("Data Viewer")
        viewer.geometry("900x600")
        viewer.transient(self.root)

        # Search / filter bar
        filter_frame = ttk.Frame(viewer)
        filter_frame.pack(fill='x', padx=8, pady=(8, 4))
        ttk.Label(filter_frame, text="Filter:").pack(side='left', padx=(0, 4))
        filter_var = tk.StringVar()
        filter_entry = ttk.Entry(filter_frame, textvariable=filter_var, width=30)
        filter_entry.pack(side='left', padx=(0, 4))

        # Info label
        info_var = tk.StringVar()
        ttk.Label(filter_frame, textvariable=info_var).pack(side='right', padx=4)

        # Treeview
        tree_frame = ttk.Frame(viewer)
        tree_frame.pack(fill='both', expand=True, padx=8, pady=4)

        cols = list(self.df.columns)
        tree = ttk.Treeview(tree_frame, columns=cols, show='headings', selectmode='browse')

        # Scrollbars
        vsb = ttk.Scrollbar(tree_frame, orient='vertical', command=tree.yview)
        hsb = ttk.Scrollbar(tree_frame, orient='horizontal', command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        tree.grid(row=0, column=0, sticky='nsew')
        vsb.grid(row=0, column=1, sticky='ns')
        hsb.grid(row=1, column=0, sticky='ew')
        tree_frame.rowconfigure(0, weight=1)
        tree_frame.columnconfigure(0, weight=1)

        # Configure columns
        for col in cols:
            tree.heading(col, text=str(col), anchor='w')
            max_width = max(len(str(col)) * 10, 80)
            tree.column(col, width=min(max_width, 200), minwidth=50, anchor='w')

        def populate(df_display):
            tree.delete(*tree.get_children())
            for _, row in df_display.iterrows():
                tree.insert('', 'end', values=[str(v) for v in row])
            info_var.set(f"{len(df_display)} rows × {len(df_display.columns)} columns")

        def on_filter(*args):
            term = filter_var.get().strip().lower()
            if not term:
                populate(self.df)
                return
            mask = self.df.apply(lambda row: any(term in str(v).lower() for v in row), axis=1)
            populate(self.df[mask])

        filter_var.trace_add('write', on_filter)
        populate(self.df)

        # Bottom buttons
        btn_frame = ttk.Frame(viewer)
        btn_frame.pack(fill='x', padx=8, pady=(4, 8))
        ttk.Button(btn_frame, text="Close", command=viewer.destroy).pack(side='right', padx=4)
        ttk.Button(btn_frame, text="Copy to Clipboard", command=lambda: self.root.clipboard_clear() or self.root.clipboard_append(self.df.to_csv(sep='\t', index=False))).pack(side='right', padx=4)

    def show_about(self):
        messagebox.showinfo("About ExPlot", f"ExPlot\nVersion: {self.version}\n\n"
                            "A tool for plotting Excel, CSV and TSV data.\n\n"
                            "https://github.com/beyerh/ExPlot")
        
    def show_package_info(self):
        """Display information about packages used in the application for scientific publications."""
        window = tk.Toplevel(self.root)
        window.title("Package Information for Publications")
        window.geometry("800x600")
        
        # Create notebook with tabs for different package categories
        notebook = ttk.Notebook(window)
        notebook.pack(fill='both', expand=True, padx=10, pady=10)
        
        # Create frames for each category
        plotting_frame = ttk.Frame(notebook)
        stats_frame = ttk.Frame(notebook)
        fitting_frame = ttk.Frame(notebook)
        
        notebook.add(plotting_frame, text="Plotting")
        notebook.add(stats_frame, text="Statistics")
        notebook.add(fitting_frame, text="Fitting")
        
        # Get package versions
        try:
            import pandas as pd
            pandas_version = pd.__version__
        except:
            pandas_version = "Not available"
            
        try:
            import matplotlib
            matplotlib_version = matplotlib.__version__
        except:
            matplotlib_version = "Not available"
            
        try:
            import seaborn as sns
            seaborn_version = sns.__version__
        except:
            seaborn_version = "Not available"
            
        try:
            import numpy as np
            numpy_version = np.__version__
        except:
            numpy_version = "Not available"
            
        try:
            import scipy
            scipy_version = scipy.__version__
        except:
            scipy_version = "Not available"
            
        try:
            import statsmodels
            statsmodels_version = statsmodels.__version__
        except Exception:
            statsmodels_version = "Not available"
            
        try:
            import scikit_posthocs as sp
            scikit_posthocs_version = sp.__version__
        except:
            scikit_posthocs_version = "Not available"
        
        # Plotting packages information
        plotting_text = tk.Text(plotting_frame, wrap=tk.WORD, padx=10, pady=10)
        plotting_text.pack(fill='both', expand=True)
        plotting_text.insert(tk.END, "Packages for Data Visualization and Plotting:\n\n")
        plotting_text.insert(tk.END, f"1. Matplotlib (version {matplotlib_version})\n")
        plotting_text.insert(tk.END, "   Essential functions: pyplot, Figure, Axes, FigureCanvasTkAgg\n")
        plotting_text.insert(tk.END, "   Purpose: Core plotting library providing comprehensive visualization capabilities\n\n")
        
        plotting_text.insert(tk.END, f"2. Seaborn (version {seaborn_version})\n")
        plotting_text.insert(tk.END, "   Essential functions: barplot, boxplot, violinplot, stripplot, color_palette\n")
        plotting_text.insert(tk.END, "   Purpose: High-level interface for creating statistical graphics with enhanced aesthetics\n\n")
        
        plotting_text.insert(tk.END, f"3. Pandas (version {pandas_version})\n")
        plotting_text.insert(tk.END, "   Essential functions: DataFrame, read_excel\n")
        plotting_text.insert(tk.END, "   Purpose: Data manipulation and analysis, loading Excel data\n\n")
        
        plotting_text.configure(state='disabled')  # Make read-only
        
        # Statistics packages information
        stats_text = tk.Text(stats_frame, wrap=tk.WORD, padx=10, pady=10)
        stats_text.pack(fill='both', expand=True)
        stats_text.insert(tk.END, "Packages for Statistical Analysis:\n\n")
        
        stats_text.insert(tk.END, f"1. SciPy (version {scipy_version})\n")
        stats_text.insert(tk.END, "   Functions: stats.ttest_ind, ttest_rel, mannwhitneyu, wilcoxon, f_oneway, kruskal, "
                                  "friedmanchisquare, tukey_hsd, studentized_range, levene\n")
        stats_text.insert(tk.END, "   Purpose: t-tests (Student, Welch, paired), Mann-Whitney, Wilcoxon, one-way ANOVA, "
                                  "Kruskal-Wallis, Friedman, Tukey's HSD, Games-Howell (studentized range), "
                                  "Brown-Forsythe test\n\n")
        
        stats_text.insert(tk.END, f"2. Scikit-posthocs (version {scikit_posthocs_version})\n")
        stats_text.insert(tk.END, "   Functions: posthoc_tamhane, posthoc_scheffe, posthoc_dunn, posthoc_conover, "
                                  "posthoc_conover_friedman, posthoc_nemenyi, posthoc_nemenyi_friedman\n")
        stats_text.insert(tk.END, "   Purpose: Tamhane's T2, Scheffé, Dunn's (Bonferroni), Conover (Holm) and Nemenyi post-hoc tests\n\n")
        
        stats_text.insert(tk.END, f"3. statsmodels (version {statsmodels_version})\n")
        stats_text.insert(tk.END, "   Functions: formula.api.ols, stats.anova.anova_lm (Type III)\n")
        stats_text.insert(tk.END, "   Purpose: Two-way ANOVA\n\n")
        
        stats_text.insert(tk.END, f"4. ExPlot (version {self.version}), module explot_stats\n")
        stats_text.insert(tk.END, "   Implemented directly (validated against R): Welch's ANOVA, repeated-measures one-way ANOVA "
                                  "with Greenhouse-Geisser correction, Games-Howell, Holm-Šídák and Šídák adjustments\n\n")
        
        stats_text.configure(state='disabled')  # Make read-only
        
        # Fitting packages information
        fitting_text = tk.Text(fitting_frame, wrap=tk.WORD, padx=10, pady=10)
        fitting_text.pack(fill='both', expand=True)
        fitting_text.insert(tk.END, "Packages for Curve Fitting and Modeling:\n\n")
        
        fitting_text.insert(tk.END, f"1. SciPy (version {scipy_version})\n")
        fitting_text.insert(tk.END, "   Functions: optimize.curve_fit (Levenberg-Marquardt), stats.t\n")
        fitting_text.insert(tk.END, "   Purpose: Unweighted non-linear least-squares fitting; t multipliers for confidence intervals\n\n")
        
        fitting_text.insert(tk.END, f"2. ExPlot (version {self.version}), module explot_fitting\n")
        fitting_text.insert(tk.END, "   Purpose: Starting values, confidence and prediction bands (delta method with the "
                                    "full parameter covariance and a t multiplier), fit diagnostics\n\n")
        
        fitting_text.insert(tk.END, f"3. NumPy (version {numpy_version})\n")
        fitting_text.insert(tk.END, "   Functions: polyfit\n")
        fitting_text.insert(tk.END, "   Purpose: Starting values for the fit\n\n")
        
        fitting_text.configure(state='disabled')  # Make read-only
        
        # Add note about scientific publications in the fitting frame
        fitting_text.configure(state='normal')  # Temporarily enable for adding more text
        fitting_text.insert(tk.END, "\n\nNote for Scientific Publications:\n")
        fitting_text.insert(tk.END, "When citing this software in scientific publications, please include the essential packages ")
        fitting_text.insert(tk.END, "listed above with their version numbers and mention any specific statistical tests used ")
        fitting_text.insert(tk.END, "(e.g., Welch's ANOVA with Games-Howell post-hoc tests).")
        fitting_text.configure(state='disabled')  # Make read-only again
        
        # Add a button to copy information to clipboard
        def copy_to_clipboard():
            package_info = f"\"ExPlot\" (version {self.version}) was used for data visualization and statistical analysis. "
            package_info += f"It utilizes the following Python packages: matplotlib {matplotlib_version}, seaborn {seaborn_version}, "
            package_info += f"pandas {pandas_version}, numpy {numpy_version}, scipy {scipy_version}, statsmodels {statsmodels_version}, "
            package_info += f"and scikit-posthocs {scikit_posthocs_version}.\n"
            
            # Copy to clipboard
            window.clipboard_clear()
            window.clipboard_append(package_info)
            messagebox.showinfo("Copied", "Package information copied to clipboard!")
            
        button_frame = ttk.Frame(window)
        button_frame.pack(fill='x', padx=10, pady=10)
        
        copy_button = ttk.Button(button_frame, text="Copy Citation Text", command=copy_to_clipboard)
        copy_button.pack(side='right')
        
    def open_label_formatter(self, axis_type):
        """Open a dialog for formatting axis labels with rich text capabilities."""
        # Get current label text
        if axis_type == 'x':
            entry_widget = self.xlabel_entry
        elif axis_type == 'y2':
            entry_widget = self.secondary_ylabel_entry
        else:
            entry_widget = self.ylabel_entry
        current_text = entry_widget.get()
        
        # Create dialog window
        axis_titles = {'x': 'X', 'y': 'Y', 'y2': '2nd Y'}
        window = tk.Toplevel(self.root)
        window.title(f"Format {axis_titles.get(axis_type, 'Y')}-Axis Label")
        window.geometry("650x650")
        window.transient(self.root)
        window.grab_set()
        
        # Create main frame with padding
        main_frame = ttk.Frame(window, padding="10")
        main_frame.pack(fill='both', expand=True)
        
        # Create preview frame
        preview_frame = ttk.LabelFrame(main_frame, text="Preview")
        preview_frame.pack(fill='x', padx=5, pady=5)
        
        # Create canvas for preview
        preview_fig = plt.Figure(figsize=(3, 3), dpi=75)
        preview_ax = preview_fig.add_subplot(111)
        preview_canvas = FigureCanvasTkAgg(preview_fig, master=preview_frame)
        preview_canvas.get_tk_widget().pack(fill='both', expand=True)
        preview_ax.set_xticks([])
        preview_ax.set_yticks([])
        
        # Function to update preview
        def update_preview(text=None):
            if text is None:
                text = text_entry.get("1.0", tk.END).strip()
            preview_ax.clear()
            preview_ax.set_xticks([])
            preview_ax.set_yticks([])
            if axis_type == 'x':
                preview_ax.set_xlabel(text, fontsize=12)
            else:
                preview_ax.set_ylabel(text, fontsize=12)
            preview_fig.tight_layout()
            preview_canvas.draw()
        
        # Create editing frame
        edit_frame = ttk.LabelFrame(main_frame, text="Edit Label Text")
        edit_frame.pack(fill='both', expand=True, padx=5, pady=5)
        
        # Text entry for the label
        text_entry = tk.Text(edit_frame, height=3, width=50, wrap=tk.WORD)
        text_entry.pack(fill='both', expand=True, padx=5, pady=5)
        text_entry.insert("1.0", current_text)
        
        # Bind text change to preview update
        text_entry.bind("<KeyRelease>", lambda e: update_preview())
        
        # Create formatting buttons frame
        format_frame = ttk.LabelFrame(main_frame, text="Formatting Options")
        format_frame.pack(fill='x', padx=5, pady=5)
        
        # Create two rows for buttons to ensure they all fit
        buttons_row1 = ttk.Frame(format_frame)
        buttons_row1.pack(fill='x', padx=5, pady=5)
        
        buttons_row2 = ttk.Frame(format_frame)
        buttons_row2.pack(fill='x', padx=5, pady=5)
        
        # First row of formatting buttons
        ttk.Button(buttons_row1, text="Bold", width=12,
                  command=lambda: insert_format_tag(r"\mathbf{", "}")).pack(side=tk.LEFT, padx=5, pady=3)
        ttk.Button(buttons_row1, text="Italic", width=12,
                  command=lambda: insert_format_tag(r"\it{", "}")).pack(side=tk.LEFT, padx=5, pady=3)
        ttk.Button(buttons_row1, text="Superscript", width=12,
                  command=lambda: insert_format_tag("^{", "}")).pack(side=tk.LEFT, padx=5, pady=3)
        
        # Second row of formatting buttons
        ttk.Button(buttons_row2, text="Subscript", width=12,
                  command=lambda: insert_format_tag("_{", "}")).pack(side=tk.LEFT, padx=5, pady=3)
        ttk.Button(buttons_row2, text="Greek μ", width=12,
                  command=lambda: insert_text(r"\mu")).pack(side=tk.LEFT, padx=5, pady=3)
        ttk.Button(buttons_row2, text="°C", width=12,
                  command=lambda: insert_text(r"^{\circ}C")).pack(side=tk.LEFT, padx=5, pady=3)
        
        # Mathematical mode frame
        math_frame = ttk.LabelFrame(main_frame, text="Mathematical Mode")
        math_frame.pack(fill='x', padx=5, pady=5)
        
        ttk.Label(math_frame, text="For formatting to work, you must wrap parts that use formatting in $ signs.").pack(pady=2)
        example_text = "$\\mathbf{Bold}$ normal $\\it{italic}$ $\\mu$mol$^{-1}$"
        ttk.Label(math_frame, text=f"Example: {example_text}").pack(pady=2)
        
        # Insert formatting function
        def insert_format_tag(prefix, suffix):
            try:
                # Get selection or insert position
                if text_entry.tag_ranges(tk.SEL):
                    start = text_entry.index(tk.SEL_FIRST)
                    end = text_entry.index(tk.SEL_LAST)
                    selected_text = text_entry.get(start, end)
                    
                    # Check if we need to add dollar signs
                    text_before = text_entry.get("1.0", start)
                    text_after = text_entry.get(end, tk.END)
                    
                    needs_dollars = True
                    if "$" in text_before and text_before.count("$") % 2 == 1:
                        # We're already in math mode
                        needs_dollars = False
                    
                    # Apply formatting
                    formatted_text = selected_text
                    if needs_dollars:
                        formatted_text = f"${prefix}{selected_text}{suffix}$"
                    else:
                        formatted_text = f"{prefix}{selected_text}{suffix}"
                        
                    text_entry.delete(start, end)
                    text_entry.insert(start, formatted_text)
                else:
                    # No selection, insert at cursor
                    cursor_pos = text_entry.index(tk.INSERT)
                    text_entry.insert(cursor_pos, f"${prefix}text{suffix}$")
                    
                    # Select the word "text" for easy replacement
                    start_pos = f"{cursor_pos}+{1 + len(prefix)}c"
                    end_pos = f"{start_pos}+4c"  # "text" is 4 characters
                    text_entry.mark_set(tk.INSERT, start_pos)
                    text_entry.tag_add(tk.SEL, start_pos, end_pos)
                    text_entry.focus_set()
                
                update_preview()
            except Exception as e:
                print(f"Error in insert_format_tag: {e}")
        
        # Insert text function
        def insert_text(text):
            cursor_pos = text_entry.index(tk.INSERT)
            
            # Check if we're in math mode
            text_before = text_entry.get("1.0", cursor_pos)
            text_after = text_entry.get(cursor_pos, tk.END)
            
            in_math_mode = text_before.count("$") % 2 == 1
            
            if in_math_mode:
                text_entry.insert(cursor_pos, text)
            else:
                text_entry.insert(cursor_pos, f"${text}$")
            
            update_preview()
        
        # Buttons frame
        button_frame = ttk.Frame(main_frame)
        button_frame.pack(fill='x', padx=5, pady=10)
        
        # Apply and cancel buttons
        def apply_format():
            new_text = text_entry.get("1.0", tk.END).strip()
            entry_widget.delete(0, tk.END)
            entry_widget.insert(0, new_text)
            window.destroy()
        
        ttk.Button(button_frame, text="Apply", command=apply_format).pack(side=tk.RIGHT, padx=5)
        ttk.Button(button_frame, text="Cancel", command=window.destroy).pack(side=tk.RIGHT, padx=5)
        
        # Initial preview
        update_preview(current_text)
        
        # Set focus to text entry
        text_entry.focus_set()
        
    def show_stats_info(self):
        """Display information about statistical tests and when to use them."""
        window = tk.Toplevel(self.root)
        window.title("Statistical Tests Information")
        window.geometry("800x600")
        
        # Create notebook with tabs for different test categories
        notebook = ttk.Notebook(window)
        notebook.pack(fill='both', expand=True, padx=10, pady=10)
        
        # Create tabs
        t_test_frame = ttk.Frame(notebook)
        anova_frame = ttk.Frame(notebook)
        posthoc_frame = ttk.Frame(notebook)
        general_frame = ttk.Frame(notebook)
        multiple_frame = ttk.Frame(notebook)
        
        notebook.add(general_frame, text='General Guidelines')
        notebook.add(t_test_frame, text='t-tests')
        notebook.add(anova_frame, text='ANOVA')
        notebook.add(posthoc_frame, text='Post-hoc Tests')
        notebook.add(multiple_frame, text='Multiple Comparisons')
        
        # Function to create formatted text widgets
        def create_text_widget(parent):
            text = tk.Text(parent, wrap='word', padx=10, pady=10)
            text.pack(fill='both', expand=True)
            scrollbar = ttk.Scrollbar(text, command=text.yview)
            text.configure(yscrollcommand=scrollbar.set)
            scrollbar.pack(side='right', fill='y')
            text.tag_configure('heading', font=(None, 12, 'bold'))
            text.tag_configure('subheading', font=(None, 11, 'bold'))
            text.tag_configure('normal', font=(None, 10))
            text.tag_configure('mono', font='TkFixedFont')
            return text
        
        # General guidelines
        general_text = create_text_widget(general_frame)
        general_text.insert('end', 'When to Use Which Statistical Test\n', 'heading')
        general_text.insert('end', '\nThis guide helps you choose the appropriate statistical test for your data.\n\n', 'normal')
        
        general_text.insert('end', 'Quick Decision Guide:\n', 'subheading')
        general_text.insert('end', '\n', 'normal')
        general_text.insert('end', 'You make two independent choices:\n\n', 'normal')
        general_text.insert('end', 'A) Unpaired or paired?  (how the samples were obtained)\n', 'subheading')
        general_text.insert('end', '   • Unpaired (most common): every group has its own samples – separate wells,\n', 'normal')
        general_text.insert('end', '     cultures, animals or patients. Leave the Subject IDs at "None".\n', 'normal')
        general_text.insert('end', '   • Paired: the same subject/donor/batch is measured in every group, e.g. before/after\n', 'normal')
        general_text.insert('end', '     treatment, cells from the same donor split into conditions, or replicates done on\n', 'normal')
        general_text.insert('end', '     different days with every condition in each run. Select the column with the\n', 'normal')
        general_text.insert('end', '     subject IDs so ExPlot knows which values belong together.\n', 'normal')
        general_text.insert('end', '   • Why it matters: pairing removes the differences between subjects/runs, so real\n', 'normal')
        general_text.insert('end', '     effects are easier to detect. Treating unpaired data as paired, however, gives\n', 'normal')
        general_text.insert('end', '     wrong p-values. Decide from how the experiment was done, not from the results.\n', 'normal')
        general_text.insert('end', '     Analysing paired data as unpaired is cautious: it may miss real effects but\n', 'normal')
        general_text.insert('end', '     rarely creates false ones.\n\n', 'normal')
        general_text.insert('end', 'B) Parametric or non-parametric?  (what the values look like)\n', 'subheading')
        general_text.insert('end', '   • Parametric (default): compares means; assumes roughly normal data. Robust and\n', 'normal')
        general_text.insert('end', '     the best choice for most measurements, especially with small n.\n', 'normal')
        general_text.insert('end', '   • Non-parametric: compares ranks instead of values. Only for clearly skewed data,\n', 'normal')
        general_text.insert('end', '     outliers or scores, and only with n ≥ 5 per group.\n\n', 'normal')
        general_text.insert('end', 'Every combination exists:\n\n', 'subheading')
        table = [
            ('', 'Parametric', 'Non-parametric'),
            ('2 groups', '', ''),
            ('  unpaired', "Welch's t-test (default)", 'Mann-Whitney U'),
            ('  paired', 'Paired t-test', 'Wilcoxon signed-rank'),
            ('3+ groups', '', ''),
            ('  unpaired', "Welch's ANOVA + Tamhane (default)", "Kruskal-Wallis + Dunn's"),
            ('  paired', 'Repeated measures ANOVA', 'Friedman + Conover'),
        ]
        for a, b, c in table:
            general_text.insert('end', f'{a:<13}{b:<36}{c}\n', 'mono')
        general_text.insert('end', '\n', 'normal')
        
        general_text.insert('end', 'Parametric vs. Non-parametric Tests:\n', 'subheading')
        general_text.insert('end', '\n• Parametric tests (t-test, ANOVA) assume your data follows a normal distribution.\n', 'normal')
        general_text.insert('end', '  They are more powerful when assumptions are met.\n\n', 'normal')
        general_text.insert('end', '• Non-parametric tests (Mann-Whitney, Wilcoxon, Dunn\'s) make no assumptions about\n', 'normal')
        general_text.insert('end', '  the distribution. Use them when:\n', 'normal')
        general_text.insert('end', '  - Data is clearly skewed or has outliers AND you have enough samples (n ≥ 5 per group)\n', 'normal')
        general_text.insert('end', '  - Data is ordinal (ranked, scores) rather than continuous\n', 'normal')
        general_text.insert('end', '• Small samples are NOT a reason to switch to non-parametric tests: with n = 3 per\n', 'normal')
        general_text.insert('end', '  group a Mann-Whitney test can never give p < 0.05. Use Welch\'s tests instead.\n\n', 'normal')

        general_text.insert('end', 'Typical Lab Experiments (n = 3–6 per group):\n', 'subheading')
        general_text.insert('end', '\n• Use the recommended settings: Welch\'s t-test, Welch\'s ANOVA + Tamhane\'s T2,\n', 'normal')
        general_text.insert('end', '  Holm-Šídák across categories, two-sided, α = 0.05 ("Reset to defaults").\n', 'normal')
        general_text.insert('end', '• Fluorescence, expression and concentration data are often right-skewed with a spread\n', 'normal')
        general_text.insert('end', '  that grows with the mean. Plotting them on a log y-axis is often more appropriate.\n', 'normal')
        general_text.insert('end', '• With n = 3, Welch\'s tests have only about 2 degrees of freedom. A clearly visible\n', 'normal')
        general_text.insert('end', '  difference can still be "ns" when one group is variable. More replicates help most.\n', 'normal')
        general_text.insert('end', '• Paired designs (same donor/batch in every condition) are much more powerful: set the\n', 'normal')
        general_text.insert('end', '  Subject column and choose a paired test.\n\n', 'normal')
        
        general_text.insert('end', 'Important Notes on Small Sample Sizes:\n', 'subheading')
        general_text.insert('end', '\n• Non-parametric tests with small samples have LIMITED resolution.\n', 'normal')
        general_text.insert('end', '• Example: Mann-Whitney U with n=4 vs n=4 has a minimum p-value of 0.029.\n', 'normal')
        general_text.insert('end', '  This means you cannot achieve p < 0.029 regardless of how different the groups are.\n', 'normal')
        general_text.insert('end', '• If all your comparisons show identical p-values, this is likely because all\n', 'normal')
        general_text.insert('end', '  groups show complete separation (the minimum possible p-value).\n', 'normal')
        general_text.insert('end', '• Consider increasing sample size or using parametric tests if appropriate.\n', 'normal')
        general_text.configure(state='disabled')  # Make read-only
        
        # t-tests information
        t_test_text = create_text_widget(t_test_frame)
        t_test_text.insert('end', 'Two-Group Comparison Tests\n', 'heading')
        t_test_text.insert('end', '\nThese tests compare measurements between exactly two groups.\n\n', 'normal')
        
        t_test_text.insert('end', '═══ PARAMETRIC TESTS (assume normal distribution) ═══\n\n', 'subheading')
        
        t_test_text.insert('end', 'Student\'s t-test (unpaired, equal variances):\n', 'subheading')
        t_test_text.insert('end', '• Best for: Two independent groups with similar spread (variance)\n', 'normal')
        t_test_text.insert('end', '• Example: Comparing cell counts between two different cell lines\n', 'normal')
        t_test_text.insert('end', '• Assumptions: Normal distribution, equal variances, independent samples\n', 'normal')
        t_test_text.insert('end', '• Note: Rarely used in practice—Welch\'s is usually preferred\n\n', 'normal')
        
        t_test_text.insert('end', 'Welch\'s t-test (unpaired, unequal variances):\n', 'subheading')
        t_test_text.insert('end', '• Best for: Two independent groups (default choice for most comparisons)\n', 'normal')
        t_test_text.insert('end', '• Example: Control vs. Treatment groups with different variability\n', 'normal')
        t_test_text.insert('end', '• Assumptions: Normal distribution, independent samples\n', 'normal')
        t_test_text.insert('end', '• Advantage: Does NOT require equal variances—more robust\n', 'normal')
        t_test_text.insert('end', '• ✓ RECOMMENDED as default for unpaired comparisons\n\n', 'normal')
        
        t_test_text.insert('end', 'Paired t-test:\n', 'subheading')
        t_test_text.insert('end', '• Best for: Matched or repeated measurements on the same subjects\n', 'normal')
        t_test_text.insert('end', '• Example: Before vs. After treatment in the same patients\n', 'normal')
        t_test_text.insert('end', '• Example: Left eye vs. Right eye measurements\n', 'normal')
        t_test_text.insert('end', '• Requirement: Equal number of data points in both groups\n', 'normal')
        t_test_text.insert('end', '• Pairing: values are matched by the Subject column; without one, the n-th value of\n', 'normal')
        t_test_text.insert('end', '  group 1 is paired with the n-th value of group 2 (row order)\n', 'normal')
        t_test_text.insert('end', '• Advantage: More powerful than unpaired tests for paired data\n\n', 'normal')
        
        t_test_text.insert('end', '═══ NON-PARAMETRIC TESTS (no distribution assumptions) ═══\n\n', 'subheading')
        
        t_test_text.insert('end', 'Mann-Whitney U test (unpaired):\n', 'subheading')
        t_test_text.insert('end', '• Best for: Two independent groups when data is NOT normally distributed\n', 'normal')
        t_test_text.insert('end', '• Also called: Wilcoxon rank-sum test (different from signed-rank!)\n', 'normal')
        t_test_text.insert('end', '• Example: Comparing scores when data is skewed or has outliers\n', 'normal')
        t_test_text.insert('end', '• How it works: Compares RANKS of values, not the values themselves\n', 'normal')
        t_test_text.insert('end', '• ⚠ IMPORTANT: With small samples, p-values have limited resolution!\n', 'normal')
        t_test_text.insert('end', '    - n=4 vs n=4: minimum p-value = 0.029 (cannot go lower)\n', 'normal')
        t_test_text.insert('end', '    - n=5 vs n=5: minimum p-value = 0.008\n', 'normal')
        t_test_text.insert('end', '    - n=10 vs n=10: minimum p-value = 0.00006\n\n', 'normal')
        
        t_test_text.insert('end', 'Wilcoxon signed-rank test (paired):\n', 'subheading')
        t_test_text.insert('end', '• Best for: Paired/matched data when differences are NOT normally distributed\n', 'normal')
        t_test_text.insert('end', '• Example: Before vs. After when the differences are skewed\n', 'normal')
        t_test_text.insert('end', '• How it works: Ranks the absolute differences, then compares signed ranks\n', 'normal')
        t_test_text.insert('end', '• Requirement: Equal number of data points in both groups\n', 'normal')
        t_test_text.insert('end', '• ⚠ Same small-sample limitations as Mann-Whitney U\n\n', 'normal')
        
        t_test_text.insert('end', '═══ ALTERNATIVE HYPOTHESIS OPTIONS ═══\n\n', 'subheading')
        
        t_test_text.insert('end', '• two-sided: Are the groups different? (most common, use when unsure)\n', 'normal')
        t_test_text.insert('end', '• greater: Is group 1 larger than group 2?\n', 'normal')
        t_test_text.insert('end', '• less: Is group 1 smaller than group 2?\n', 'normal')
        t_test_text.insert('end', '\nNote: One-sided tests are more powerful but require prior hypothesis.\n', 'normal')
        t_test_text.configure(state='disabled')  # Make read-only
        
        # ANOVA information
        anova_text = create_text_widget(anova_frame)
        anova_text.insert('end', 'Multi-Group Comparison Tests (ANOVA)\n', 'heading')
        anova_text.insert('end', '\nANOVA (Analysis of Variance) tests whether means differ across 3+ groups.\n', 'normal')
        anova_text.insert('end', 'It answers: "Is there ANY difference among these groups?"\n\n', 'normal')
        
        anova_text.insert('end', '═══ PARAMETRIC ANOVA TYPES ═══\n\n', 'subheading')
        
        anova_text.insert('end', 'One-way ANOVA:\n', 'subheading')
        anova_text.insert('end', '• Best for: Comparing 3+ independent groups with similar variances\n', 'normal')
        anova_text.insert('end', '• Example: Comparing expression levels across 4 different cell types\n', 'normal')
        anova_text.insert('end', '• Assumptions: Normal distribution, equal variances, independent samples\n', 'normal')
        anova_text.insert('end', '• Output: F-statistic and p-value for overall group difference\n\n', 'normal')
        
        anova_text.insert('end', 'Welch\'s ANOVA:\n', 'subheading')
        anova_text.insert('end', '• Best for: Comparing 3+ independent groups with UNEQUAL variances\n', 'normal')
        anova_text.insert('end', '• Example: Treatment groups where one group is more variable\n', 'normal')
        anova_text.insert('end', '• Assumptions: Normal distribution, independent samples\n', 'normal')
        anova_text.insert('end', '• Advantage: Does NOT require equal variances—more robust\n', 'normal')
        anova_text.insert('end', '• ✓ RECOMMENDED as default for most multi-group comparisons\n\n', 'normal')
        
        anova_text.insert('end', 'Repeated Measures ANOVA:\n', 'subheading')
        anova_text.insert('end', '• Best for: Multiple measurements on the SAME subjects\n', 'normal')
        anova_text.insert('end', '• Example: Drug response measured at 0h, 6h, 12h, 24h in same patients\n', 'normal')
        anova_text.insert('end', '• Example: Same mice tested under 3 different conditions\n', 'normal')
        anova_text.insert('end', '• Advantage: Much more powerful because it accounts for within-subject variation\n', 'normal')
        anova_text.insert('end', '• Requirement: Balanced design (same subjects in all conditions)\n', 'normal')
        anova_text.insert('end', '• Subjects: matched by the "Subject column" if set, otherwise by row order within each group\n', 'normal')
        anova_text.insert('end', '  (same for the Friedman test, paired t-test and Wilcoxon test)\n\n', 'normal')

        anova_text.insert('end', '═══ GROUPED DATA (group column with 2+ groups) ═══\n\n', 'subheading')
        anova_text.insert('end', 'Separate tests per category (default):\n', 'subheading')
        anova_text.insert('end', '• Uses the selected t-test (2 groups) or ANOVA + post-hoc test (3+ groups) within each category\n', 'normal')
        anova_text.insert('end', '• Works with Welch, paired, repeated-measures and non-parametric tests\n', 'normal')
        anova_text.insert('end', '• "Holm-Šídák" corrects the two-group p-values across categories (recommended); "uncorrected" does not\n\n', 'normal')
        anova_text.insert('end', 'Two-way ANOVA + Šídák multiple comparisons:\n', 'subheading')
        anova_text.insert('end', '• Tests the X factor, the group factor and their interaction (Type III sums of squares)\n', 'normal')
        anova_text.insert('end', '• Compares the groups within each X category using the pooled variance of the ANOVA\n', 'normal')
        anova_text.insert('end', '• p-values are Šídák-adjusted for all comparisons in the graph\n', 'normal')
        anova_text.insert('end', '• Assumes independent values, normal residuals and EQUAL variances in all groups\n', 'normal')
        anova_text.insert('end', '  (ExPlot warns when a Brown-Forsythe test shows unequal variances)\n', 'normal')
        anova_text.insert('end', '• Requires data in every category × group cell\n\n', 'normal')
        
        anova_text.insert('end', '═══ NON-PARAMETRIC ALTERNATIVE ═══\n\n', 'subheading')
        
        anova_text.insert('end', 'Kruskal-Wallis test:\n', 'subheading')
        anova_text.insert('end', '• Best for: 3+ independent groups when data is NOT normally distributed\n', 'normal')
        anova_text.insert('end', '• How it works: Compares ranks instead of actual values\n', 'normal')
        anova_text.insert('end', '• Follow with Dunn\'s test for pairwise comparisons\n\n', 'normal')

        anova_text.insert('end', 'Friedman test:\n', 'subheading')
        anova_text.insert('end', '• Best for: 3+ repeated measurements on the same subjects, non-normal data\n', 'normal')
        anova_text.insert('end', '• Non-parametric counterpart of the repeated measures ANOVA\n', 'normal')
        anova_text.insert('end', '• Follow with Conover\'s or Nemenyi test (they respect the pairing)\n\n', 'normal')
        
        anova_text.insert('end', '═══ IMPORTANT NOTES ═══\n\n', 'subheading')
        
        anova_text.insert('end', '⚠ ANOVA only tells you IF differences exist, not WHERE.\n', 'normal')
        anova_text.insert('end', '  A significant ANOVA means at least one group differs from another,\n', 'normal')
        anova_text.insert('end', '  but it does NOT tell you which specific groups are different.\n\n', 'normal')
        anova_text.insert('end', '→ Always follow significant ANOVA with POST-HOC TESTS to identify\n', 'normal')
        anova_text.insert('end', '  which specific pairs of groups differ (see Post-hoc Tests tab).\n', 'normal')
        anova_text.configure(state='disabled')  # Make read-only
        
        # Post-hoc tests information
        posthoc_text = create_text_widget(posthoc_frame)
        posthoc_text.insert('end', 'Post-hoc Tests (Pairwise Comparisons)\n', 'heading')
        posthoc_text.insert('end', '\nAfter ANOVA shows significant differences, post-hoc tests identify WHICH\n', 'normal')
        posthoc_text.insert('end', 'specific pairs of groups differ from each other.\n\n', 'normal')
        
        posthoc_text.insert('end', '═══ WHY POST-HOC TESTS? ═══\n\n', 'subheading')
        posthoc_text.insert('end', 'When comparing multiple groups, running many t-tests inflates false positive\n', 'normal')
        posthoc_text.insert('end', 'rate (Type I error). Post-hoc tests correct for multiple comparisons.\n\n', 'normal')
        posthoc_text.insert('end', 'Example: With 5 groups, there are 10 possible pairwise comparisons.\n', 'normal')
        posthoc_text.insert('end', 'At α=0.05, you\'d expect ~0.5 false positives by chance alone!\n\n', 'normal')
        
        posthoc_text.insert('end', '═══ PARAMETRIC POST-HOC TESTS ═══\n\n', 'subheading')
        
        posthoc_text.insert('end', 'Tukey\'s HSD (Honestly Significant Difference):\n', 'subheading')
        posthoc_text.insert('end', '• Best for: Balanced designs with equal sample sizes and variances\n', 'normal')
        posthoc_text.insert('end', '• Tests ALL possible pairwise comparisons simultaneously\n', 'normal')
        posthoc_text.insert('end', '• Controls family-wise error rate (probability of ANY false positive)\n', 'normal')
        posthoc_text.insert('end', '• Good balance between power and Type I error control\n', 'normal')
        posthoc_text.insert('end', '• Use after: Standard one-way ANOVA\n\n', 'normal')
        
        posthoc_text.insert('end', 'Tamhane\'s T2:\n', 'subheading')
        posthoc_text.insert('end', '• Best for: Unequal variances across groups, especially with small groups\n', 'normal')
        posthoc_text.insert('end', '• Does not assume equal variances or sample sizes\n', 'normal')
        posthoc_text.insert('end', '• Conservative: keeps the false positive rate at α even with n = 3\n', 'normal')
        posthoc_text.insert('end', '• ✓ RECOMMENDED after Welch\'s ANOVA (ExPlot default)\n\n', 'normal')

        posthoc_text.insert('end', 'Games-Howell:\n', 'subheading')
        posthoc_text.insert('end', '• Best for: Unequal variances with larger groups (n ≥ 6 per group)\n', 'normal')
        posthoc_text.insert('end', '• Does not assume equal variances or sample sizes\n', 'normal')
        posthoc_text.insert('end', '• More powerful than Tamhane\'s T2, but slightly too liberal with very small groups\n', 'normal')
        posthoc_text.insert('end', '• Use after: Welch\'s ANOVA\n\n', 'normal')
        
        posthoc_text.insert('end', 'Scheffé\'s test:\n', 'subheading')
        posthoc_text.insert('end', '• Best for: Complex contrasts beyond simple pairwise comparisons\n', 'normal')
        posthoc_text.insert('end', '• Most conservative test—least likely to find significance\n', 'normal')
        posthoc_text.insert('end', '• Can test ANY combination of group comparisons\n', 'normal')
        posthoc_text.insert('end', '• Use when: You want to compare group combinations (e.g., A vs B+C)\n\n', 'normal')
        
        posthoc_text.insert('end', '═══ NON-PARAMETRIC POST-HOC TEST ═══\n\n', 'subheading')
        
        posthoc_text.insert('end', 'Dunn\'s test:\n', 'subheading')
        posthoc_text.insert('end', '• Best for: Non-normally distributed data\n', 'normal')
        posthoc_text.insert('end', '• Works on ranks, not raw values\n', 'normal')
        posthoc_text.insert('end', '• Use after: Kruskal-Wallis test (non-parametric ANOVA)\n', 'normal')
        posthoc_text.insert('end', '• Includes Bonferroni correction for multiple comparisons\n\n', 'normal')

        posthoc_text.insert('end', 'Conover\'s test / Nemenyi test:\n', 'subheading')
        posthoc_text.insert('end', '• Use after: Friedman test (repeated measures, non-normal data)\n', 'normal')
        posthoc_text.insert('end', '• Respect the pairing of the subjects\n', 'normal')
        posthoc_text.insert('end', '• Conover (Holm-adjusted) is more powerful; Nemenyi is more conservative\n\n', 'normal')
        
        posthoc_text.insert('end', '═══ QUICK SELECTION GUIDE ═══\n\n', 'subheading')
        posthoc_text.insert('end', '• Welch\'s ANOVA, small groups (n < 6) → Tamhane\'s T2 (default)\n', 'normal')
        posthoc_text.insert('end', '• Welch\'s ANOVA, larger groups → Games-Howell\n', 'normal')
        posthoc_text.insert('end', '• One-way ANOVA (equal variances) → Tukey\'s HSD\n', 'normal')
        posthoc_text.insert('end', '• Kruskal-Wallis → Dunn\'s test\n', 'normal')
        posthoc_text.insert('end', '• Friedman / Repeated measures ANOVA → Conover\'s or Nemenyi test\n', 'normal')
        posthoc_text.configure(state='disabled')  # Make read-only

        # Multiple comparisons across categories
        mc_text = create_text_widget(multiple_frame)
        mc_text.insert('end', 'Correcting for Multiple Comparisons (Holm-Šídák)\n', 'heading')
        mc_text.insert('end', '\nEvery test at α = 0.05 has a 5% chance of a false positive. With many tests in one\n', 'normal')
        mc_text.insert('end', 'graph, the chance that at least one "*" is wrong grows quickly:\n', 'normal')
        mc_text.insert('end', '   1 test → 5%     4 tests → 19%     8 tests → 34%     20 tests → 64%\n\n', 'normal')
        mc_text.insert('end', 'Holm-Šídák adjusts the p-values so that this overall risk stays at 5%. It is a\n', 'normal')
        mc_text.insert('end', 'step-down method: the smallest p-value is corrected most, larger ones less.\n\n', 'normal')

        mc_text.insert('end', '═══ WHEN TO CORRECT (recommended default) ═══\n\n', 'subheading')
        mc_text.insert('end', '• You screen several conditions/constructs/genes and look for the ones that work\n', 'normal')
        mc_text.insert('end', '• The conclusion is drawn from the graph as a whole ("constructs A and C respond")\n', 'normal')
        mc_text.insert('end', '• You did not decide in advance which comparisons matter\n', 'normal')
        mc_text.insert('end', '• When in doubt: correct. Reviewers rarely object to it.\n\n', 'normal')

        mc_text.insert('end', '═══ WHEN NOT TO CORRECT ═══\n\n', 'subheading')
        mc_text.insert('end', '• Each category is a separate, pre-planned question whose conclusion does not depend\n', 'normal')
        mc_text.insert('end', '  on the other categories (e.g. independent experiments shown side by side)\n', 'normal')
        mc_text.insert('end', '• Only one or two comparisons are shown\n', 'normal')
        mc_text.insert('end', '• Then choose "Separate tests per category (uncorrected)" and write "uncorrected"\n', 'normal')
        mc_text.insert('end', '  in the figure legend or methods.\n\n', 'normal')

        mc_text.insert('end', '═══ WHY A VISIBLE DIFFERENCE CAN BE "ns" ═══\n\n', 'subheading')
        mc_text.insert('end', '• The correction makes each test stricter: with 8 categories, a raw p = 0.02 can become\n', 'normal')
        mc_text.insert('end', '  0.09 after adjustment. Statistical Details lists the raw and the adjusted p-values.\n', 'normal')
        mc_text.insert('end', '• With n = 3 the tests have very little power, especially when one group is variable.\n', 'normal')
        mc_text.insert('end', '• Tips: include only the categories you want to test (exclude controls that are not\n', 'normal')
        mc_text.insert('end', '  part of the question), add replicates, or use a paired design.\n', 'normal')
        mc_text.insert('end', '• Never switch the correction off just because a result becomes significant: decide\n', 'normal')
        mc_text.insert('end', '  before looking at the p-values.\n\n', 'normal')

        mc_text.insert('end', '═══ HOW EXPLOT CORRECTS ═══\n\n', 'subheading')
        mc_text.insert('end', '• Two groups per category: Holm-Šídák across all categories of the graph\n', 'normal')
        mc_text.insert('end', '• 3+ groups per category: the post-hoc test adjusts within the category\n', 'normal')
        mc_text.insert('end', '• Two-way ANOVA option: Šídák-adjusted comparisons across the whole graph\n', 'normal')
        mc_text.configure(state='disabled')
        
        # Close button at bottom
        ttk.Button(window, text="Close", command=window.destroy).pack(pady=10)

    def show_statistical_details(self):
        """Show the statistics of the current plot.

        Renders ``self.latest_stats`` – the same result object the plot
        annotations were drawn from – so the numbers always match the graph.
        """
        result = getattr(self, 'latest_stats', None)
        if result is None:
            messagebox.showinfo("No Statistics",
                                "No statistics are available. Enable 'Use statistics' and generate a plot first.")
            return

        window = tk.Toplevel(self.root)
        window.title("Statistical Details")
        window.geometry("1000x720")

        frame = ttk.Frame(window)
        frame.pack(fill='both', expand=True, padx=10, pady=(10, 0))
        fixed = tkfont.nametofont('TkFixedFont')
        window._bold_font = bold = fixed.copy()
        bold.configure(weight='bold')
        text = tk.Text(frame, wrap='none', font=fixed, padx=8, pady=8)
        ysb = ttk.Scrollbar(frame, orient='vertical', command=text.yview)
        xsb = ttk.Scrollbar(frame, orient='horizontal', command=text.xview)
        text.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
        text.grid(row=0, column=0, sticky='nsew')
        ysb.grid(row=0, column=1, sticky='ns')
        xsb.grid(row=1, column=0, sticky='ew')
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)

        report = result.report()
        text.insert('1.0', report)
        text.tag_configure('heading', font=bold)
        text.tag_configure('warning', foreground='#b00020')
        for i, line in enumerate(report.splitlines(), start=1):
            if line and not line.startswith(' '):
                text.tag_add('heading', f'{i}.0', f'{i}.end')
            elif line.startswith('  ! ') or line.startswith('  Not computed'):
                text.tag_add('warning', f'{i}.0', f'{i}.end')
        text.config(state='disabled')

        def copy_report():
            # On Linux, Tk's clipboard does not reach other apps reliably (Wayland/XWayland), and claiming it
            # would override the system tool. Use the system tool if available, Tk's clipboard otherwise.
            cmd = None
            if sys.platform.startswith('linux'):
                import shutil
                if os.environ.get('WAYLAND_DISPLAY') and shutil.which('wl-copy'):
                    cmd = ['wl-copy']
                elif shutil.which('xclip'):
                    cmd = ['xclip', '-selection', 'clipboard']
                elif shutil.which('xsel'):
                    cmd = ['xsel', '--clipboard', '--input']
            copied = False
            if cmd:
                import subprocess
                try:
                    copied = subprocess.run(cmd, input=report.encode('utf-8'), timeout=5).returncode == 0
                except Exception as e:
                    print(f"Clipboard tool {cmd[0]} failed: {e}")
            if not copied:
                self.root.clipboard_clear()
                self.root.clipboard_append(report)
                self.root.update()
            copy_btn.config(text='Copied ✓')
            window.after(1500, lambda: copy_btn.winfo_exists() and copy_btn.config(text='Copy to clipboard'))

        def export_report():
            path = filedialog.asksaveasfilename(
                parent=window, title="Export Statistics", defaultextension=".xlsx",
                filetypes=[("Excel workbook", "*.xlsx"), ("CSV file", "*.csv")])
            if not path:
                return
            try:
                export_statistics(result, path)
                messagebox.showinfo("Export Successful", f"Statistics exported to {path}", parent=window)
            except Exception as e:
                messagebox.showerror("Export Failed", f"Failed to export statistics: {e}", parent=window)

        buttons = ttk.Frame(window)
        buttons.pack(fill='x', padx=10, pady=8)
        copy_btn = ttk.Button(buttons, text='Copy to clipboard', command=copy_report)
        copy_btn.pack(side='left')
        ttk.Button(buttons, text='Export…', command=export_report).pack(side='left', padx=6)
        ttk.Button(buttons, text='Close', command=window.destroy).pack(side='right')


    def load_custom_colors_palettes(self):
        self.custom_colors, self.custom_palettes = load_colors_palettes(
            self.custom_colors_file, self.custom_palettes_file)

    def save_custom_colors_palettes(self):
        save_colors_palettes(
            self.custom_colors, self.custom_palettes,
            self.custom_colors_file, self.custom_palettes_file)

    def _to_hex(self, color):
        return to_hex(color)

    def _plot_facecolor(self):
        """Background color for the preview figure (patch and axes).

        Light themes match the app background; dark themes get a soft light
        tone to soften the contrast with the dark UI. Exports always save on
        white (savefig is called with facecolor='white').
        """
        try:
            plot_bg_var = getattr(self, 'plot_bg_var', None)
            if plot_bg_var is not None and plot_bg_var.get() == 'White':
                return 'white'
            if getattr(self, 'dark_mode', False):
                return '#ECEFF4'
            style = getattr(self, 'style', None)
            if style is not None:
                return style.colors.bg
        except Exception:
            pass
        return 'white'

    def _app_bg(self):
        """The application's theme background color."""
        try:
            style = getattr(self, 'style', None)
            if style is not None:
                return style.colors.bg
        except Exception:
            pass
        return 'white'

    def update_colors(self):
        """Re-apply theme-dependent colors to the preview area and figure."""
        # Empty state uses the app background; once a figure exists the
        # preview surface uses the plot facecolor instead.
        color = self._plot_facecolor() if getattr(self, 'fig', None) is not None else self._app_bg()
        for widget in (getattr(self, 'preview_scroll_canvas', None),
                       getattr(self, '_preview_padding_frame', None)):
            try:
                if widget is not None:
                    widget.configure(bg=color)
            except Exception:
                pass
        try:
            fig = getattr(self, 'fig', None)
            if fig is not None:
                fig.set_facecolor(color)
                for ax in fig.get_axes():
                    ax.set_facecolor(color)
                canvas = getattr(self, 'mpl_canvas', None)
                if canvas is not None:
                    canvas.draw_idle()
        except Exception:
            pass
        self._update_banner_colors()

    def _save_fig_white(self, file_path, **kwargs):
        """Save the figure on a white background regardless of preview tint."""
        fig = self.fig
        axes = fig.get_axes()
        saved = [ax.get_facecolor() for ax in axes]
        try:
            for ax in axes:
                ax.set_facecolor('white')
            fig.savefig(file_path, facecolor='white', edgecolor='white', **kwargs)
        finally:
            for ax, c in zip(axes, saved):
                ax.set_facecolor(c)
            canvas = getattr(self, 'mpl_canvas', None)
            if canvas is not None:
                canvas.draw_idle()

    @staticmethod
    def _version_tuple(v):
        """Extract a comparable version tuple from a tag.

        Handles both tag schemes in use: 'v0.8.0' (workflow releases) and
        'ExPlot_0.7.8' (older manual releases).
        """
        try:
            m = re.search(r'(\d+(?:\.\d+)*)', str(v))
            return tuple(int(p) for p in m.group(1).split('.')) if m else ()
        except Exception:
            return ()

    def _check_for_updates(self, manual=False):
        """Check GitHub for a newer release in the background; never blocks.

        The automatic startup check respects the 'check for updates' setting
        and stays silent on failure; a manual check always runs and reports
        the result (up-to-date info / failure warning).
        """
        if not manual:
            try:
                if not getattr(self, 'check_updates_var', None) or not self.check_updates_var.get():
                    return
            except Exception:
                return
        # The worker only does network I/O and stores its result; all Tk calls
        # happen on the main thread via polling (Tk is not thread-safe).
        result = {}
        def worker():
            try:
                req = urllib.request.Request(
                    'https://api.github.com/repos/beyerh/ExPlot/releases/latest',
                    headers={'Accept': 'application/vnd.github+json',
                             'User-Agent': f'ExPlot/{VERSION}'})
                # Packaged macOS builds have no system CA bundle for OpenSSL;
                # use certifi's bundle when available.
                try:
                    import certifi
                    ctx = ssl.create_default_context(cafile=certifi.where())
                except Exception:
                    ctx = ssl.create_default_context()
                with urllib.request.urlopen(req, timeout=5, context=ctx) as resp:
                    result['data'] = json.loads(resp.read().decode('utf-8'))
            except Exception as e:
                result['error'] = e
        thread = threading.Thread(target=worker, daemon=True)
        thread.start()

        def poll():
            if thread.is_alive():
                self.root.after(200, poll)
                return
            data = result.get('data')
            if data is None:
                if manual:
                    messagebox.showwarning('Check for Updates',
                                           'Could not check for updates. Check your internet connection.',
                                           parent=self.root)
                return
            ver = self._version_tuple(data.get('tag_name'))
            if ver and ver > self._version_tuple(VERSION):
                self._show_update_banner('.'.join(str(p) for p in ver),
                                         str(data.get('html_url') or ''), force=manual)
            elif manual:
                messagebox.showinfo('Check for Updates', f'ExPlot is up to date (v{VERSION}).',
                                    parent=self.root)
        self.root.after(200, poll)

    def _update_banner_colors(self):
        """(Re)color the update banner for the current theme."""
        w = getattr(self, '_update_banner_widgets', None)
        if not w:
            return
        try:
            from ttkbootstrap.utils.color import color_to_hsl, color_to_hex, contrast_color, HSL
            style = getattr(self, 'style', None)
            accent = style.colors.info if style is not None else '#0dcaf0'
            h, s, l = color_to_hsl(accent)
            accent2 = color_to_hex([h, s, min(100, l + 12)], HSL)
            fg = contrast_color(accent, model='hex')
        except Exception:
            accent, accent2, fg = '#0dcaf0', '#17a2b8', '#ffffff'
        self._update_banner_palette = (accent, accent2)
        banner, label, skip_time, skip_version = w
        banner.configure(bg=accent)
        for widget in (label, skip_time, skip_version):
            widget.configure(bg=accent, fg=fg)

    def _pulse_update_banner(self):
        """Gently pulse the banner background to draw attention."""
        w = getattr(self, '_update_banner_widgets', None)
        if not w:
            self._update_glow_job = None
            return
        try:
            accent, accent2 = self._update_banner_palette
            self._update_glow_state = not getattr(self, '_update_glow_state', False)
            bg = accent2 if self._update_glow_state else accent
            for widget in w:
                widget.configure(bg=bg)
            self._update_glow_job = self.root.after(900, self._pulse_update_banner)
        except Exception:
            self._update_glow_job = None

    def _show_update_banner(self, version, url, force=False):
        """Show the update banner at the bottom of the window.

        'Skip this time' hides it until the next launch; 'Skip this version'
        hides it until a newer release exists. force=True (manual check)
        shows the banner even for a version the user previously skipped.
        """
        if getattr(self, '_update_banner_widgets', None) is not None:
            return
        if not force and version == getattr(self, 'dismissed_update_version', ''):
            return
        parent = getattr(self, 'bottom_frame', None) or self.root
        banner = tk.Frame(parent)
        label = tk.Label(banner, text=f"New version v{version} available — click to download",
                         cursor='hand2', padx=10, pady=4)
        skip_time = tk.Label(banner, text='Skip this time', cursor='hand2', padx=8, pady=4)
        skip_version = tk.Label(banner, text='Skip this version', cursor='hand2', padx=8, pady=4)
        label.pack(side='left')
        skip_version.pack(side='right')
        skip_time.pack(side='right')
        banner.pack(fill='x')
        self._update_banner_widgets = (banner, label, skip_time, skip_version)
        self._update_banner_colors()
        open_release = (lambda e: webbrowser.open(url)) if url else (lambda e: None)
        label.bind('<Button-1>', open_release)
        banner.bind('<Button-1>', open_release)
        skip_time.bind('<Button-1>', lambda e: self._dismiss_update_banner())
        skip_version.bind('<Button-1>', lambda e: self._dismiss_update_banner(version))
        self._pulse_update_banner()

    def _dismiss_update_banner(self, version=None):
        """Hide the update banner; if a version is given, don't show it again."""
        if self._update_glow_job is not None:
            try:
                self.root.after_cancel(self._update_glow_job)
            except Exception:
                pass
            self._update_glow_job = None
        w = getattr(self, '_update_banner_widgets', None)
        self._update_banner_widgets = None
        if w:
            try:
                w[0].destroy()
            except Exception:
                pass
        if version:
            self.dismissed_update_version = version
            try:
                self.save_user_preferences(silent=True)
            except Exception:
                pass

    def _load_theme_settings(self):
        """Load theme settings from JSON file."""
        if os.path.exists(self.theme_settings_file):
            try:
                with open(self.theme_settings_file, 'r', encoding='utf-8') as f:
                    return json.load(f)
            except (json.JSONDecodeError, IOError) as e:
                print(f"Warning: Could not load theme settings: {e}")
        return {}

    def _save_theme_settings(self, theme_name, dark_mode):
        """Save theme settings to JSON file."""
        try:
            with open(self.theme_settings_file, 'w', encoding='utf-8') as f:
                json.dump({
                    'theme_name': theme_name,
                    'dark_mode': dark_mode,
                    'timestamp': time.time()
                }, f, indent=2)
        except IOError as e:
            print(f"Warning: Could not save theme settings: {e}")

    def load_user_preferences(self):
        """Load user preferences from JSON files and apply them to the application."""
        # Load theme settings first
        theme_settings = self._load_theme_settings()
        
        # Initialize default preferences
        default_preferences = {
            # Initialize theme settings from saved file or use defaults
            'theme_name': theme_settings.get('theme_name', 'light'),
            'dark_mode': theme_settings.get('dark_mode', False),
            'plot_kind': 'bar',
            'show_stripplot': True,
            'strip_black': True,
            'strip_color_mode': 'Black',
            'strip_custom_color': '#000000',
            'strip_size': 5.0,
            'strip_alpha': 0.55,
            'strip_jitter': 'Auto',
            'strip_marker': 'o',
            'errorbar_type': 'SD',
            'errorbar_black': True,
            'errorbar_capsize': 'Default',
            'bar_outline': False,
            'outline_color': 'as_set',  # Default outline color setting
            'upward_errorbar': True,  # Use upward-only error bars by default
            'bar_gap_multiplier': 0.75,  # Default bar gap multiplier
            'use_stats': False,  # Default 'Use statistics' setting
            'ttest_type': "Welch's t-test (unpaired, unequal variances)",
            'ttest_alternative': 'two-sided',
            'anova_type': "Welch's ANOVA",
            'alpha_level': "0.05",
            'posthoc_type': "Tamhane's T2",
            'grouped_analysis': GROUPED_SEPARATE_HOLM,
            'linewidth': 1.0,
            'plot_width': 1.5,
            'plot_height': 1.5,
            'xy_marker_mode': 'Single',
            'xy_marker_symbol': 'o',
            'xy_marker_size': 5,
            'xy_filled': True,
            'xy_line_style': 'solid',
            'xy_line_black': False,
            'xy_connect': False,
            'xy_show_mean': True,
            'xy_show_mean_errorbars': True,
            'xy_draw_band': False,
            'xy_tolerance_band': False,
            'xy_tolerance_value': 10.0,
            'xy_tolerance_mode': 'mean',
            'xy_tolerance_fixed_value': 1.0,
            'xy_tolerance_show_mean_line': False,
            'xy_tolerance_show_mean_text': False,
            'xy_tolerance_xmin': '',
            'xy_tolerance_xmax': '',
            'yband_enable': False,
            'yband_min': '',
            'yband_max': '',
            'yband_alpha': 0.15,
            'yband_color': 'gray',
            'xband_enable': False,
            'xband_min': '',
            'xband_max': '',
            'xband_alpha': 0.15,
            'xband_color': 'gray',
            'xy_precomputed_error': False,
            'xy_error_col': '',
            'xy_error_col_map': '',
            # Default color settings
            'single_color': None,  # Will be set after colors are loaded
            'palette': None,  # Will be set after palettes are loaded
            # Theme settings
            'theme_name': 'light',
            'dark_mode': False,
            # Preview settings
            'preview_dpi': 175,  # Default DPI for preview images
            'start_maximized': True,
            'ui_scale': "100%",
            'plot_bg': "Theme",
            'check_updates': True,
            'dismissed_update_version': '',
            'ybreak_marker_style': "Connected",
            'ybreak_marker_style_user_set': False,
            'ybreak_marker_style_user_set_schema': 1,
            'ybreak_gap': 0.07,
            # Heatmap defaults
            'heatmap_mode': 'correlation',
            'heatmap_cmap': 'coolwarm',
            'heatmap_annot': True,
            'heatmap_fmt': '.2f',
            'heatmap_aggfunc': 'mean',
            'heatmap_cbar_width': 6.0,
            'heatmap_annot_fontsize': 0,
            'heatmap_vmin': '',
            'heatmap_vmax': '',
            'heatmap_cmap_invert': False,
        }
        
        # Set default colors after loading custom colors
        if hasattr(self, 'custom_colors') and self.custom_colors and default_preferences['single_color'] is None:
            default_preferences['single_color'] = list(self.custom_colors.keys())[0]
        if hasattr(self, 'custom_palettes') and self.custom_palettes and default_preferences['palette'] is None:
            default_preferences['palette'] = list(self.custom_palettes.keys())[0]
        
        # Check if user preferences file exists
        if os.path.exists(self.default_settings_file):
            try:
                with open(self.default_settings_file, 'r', encoding='utf-8') as f:
                    user_prefs = json.load(f)
                # Update default_preferences with user's saved preferences
                default_preferences.update(user_prefs)
                
                # Validate color settings exist in current colors/palettes
                if 'single_color' in user_prefs and user_prefs['single_color'] not in self.custom_colors:
                    default_preferences['single_color'] = list(self.custom_colors.keys())[0]
                if 'palette' in user_prefs and user_prefs['palette'] not in self.custom_palettes:
                    default_preferences['palette'] = list(self.custom_palettes.keys())[0]
            except Exception as e:
                messagebox.showwarning("Error Loading Preferences", f"Could not load preferences: {str(e)}")
        
        # Apply the preferences to the UI
        self._apply_user_preferences(default_preferences)
    
    def _apply_user_preferences(self, preferences):
        """Apply the loaded preferences to UI elements."""
        # Apply theme settings first, before other UI elements
        if 'theme_name' in preferences and 'dark_mode' in preferences:
            theme_name = preferences['theme_name']
            dark_mode = preferences['dark_mode']
            self.theme_name = theme_name
            self.dark_mode = dark_mode
            
            # Apply the theme if the style object is available
            if hasattr(self, 'style'):
                try:
                    # Map themes removed in ttkbootstrap 2.x to their replacements
                    from ttkbootstrap_theme import resolve_theme_name
                    theme_name = resolve_theme_name(theme_name)
                    self.theme_name = theme_name
                    # For custom themes (nord, nordic), use _change_theme to properly set them up
                    if theme_name.lower() in ['nord', 'nordic']:
                        from launch import _change_theme
                        _change_theme(self.style, theme_name, dark_mode, self, update_menu=False, silent=True)
                    elif theme_name in self.style.theme_names():
                        # For standard ttkbootstrap themes
                        self.style.theme_use(theme_name)
                    else:
                        # Unknown theme - fall back to default
                        self.style.theme_use('nord-dark' if dark_mode else 'nord-light')
                    
                    # Update the theme-dependent styles
                    from launch import _update_theme_dependent_styles
                    _update_theme_dependent_styles(self.style, dark_mode)
                    
                except Exception as e:
                    print(f"Warning: Could not apply theme {theme_name}: {e}")
                    import traceback
                    traceback.print_exc()
        
        # General tab settings
        if hasattr(self, 'plot_kind_var') and 'plot_kind' in preferences:
            self.plot_kind_var.set(preferences['plot_kind'])
        
        # Plot Settings
        if hasattr(self, 'show_stripplot_var') and 'show_stripplot' in preferences:
            self.show_stripplot_var.set(preferences['show_stripplot'])
        if hasattr(self, 'strip_black_var') and 'strip_black' in preferences:
            self.strip_black_var.set(preferences['strip_black'])
        if hasattr(self, 'strip_custom_color_var') and 'strip_custom_color' in preferences:
            self.strip_custom_color_var.set(preferences['strip_custom_color'])
        if hasattr(self, 'strip_color_mode_var') and 'strip_color_mode' in preferences:
            self.strip_color_mode_var.set(preferences['strip_color_mode'])
        elif hasattr(self, 'strip_color_mode_var'):
            self.strip_color_mode_var.set('Black' if preferences.get('strip_black', True) else 'Palette')
        if hasattr(self, 'strip_size_var') and 'strip_size' in preferences:
            self.strip_size_var.set(preferences['strip_size'])
        if hasattr(self, 'strip_alpha_var') and 'strip_alpha' in preferences:
            self.strip_alpha_var.set(preferences['strip_alpha'])
        if hasattr(self, 'strip_jitter_var') and 'strip_jitter' in preferences:
            self.strip_jitter_var.set(preferences['strip_jitter'])
        if hasattr(self, 'strip_marker_var') and 'strip_marker' in preferences:
            self.strip_marker_var.set(preferences['strip_marker'])
        if hasattr(self, 'errorbar_type_var') and 'errorbar_type' in preferences:
            self.errorbar_type_var.set(preferences['errorbar_type'])
        if hasattr(self, 'errorbar_black_var') and 'errorbar_black' in preferences:
            self.errorbar_black_var.set(preferences['errorbar_black'])
        if hasattr(self, 'errorbar_capsize_var') and 'errorbar_capsize' in preferences:
            self.errorbar_capsize_var.set(preferences['errorbar_capsize'])
        if hasattr(self, 'bar_outline_var') and 'bar_outline' in preferences:
            self.bar_outline_var.set(preferences['bar_outline'])
        if hasattr(self, 'outline_color_var') and 'outline_color' in preferences:
            self.outline_color_var.set(preferences['outline_color'])
        if hasattr(self, 'upward_errorbar_var') and 'upward_errorbar' in preferences:
            self.upward_errorbar_var.set(preferences['upward_errorbar'])
        if hasattr(self, 'bar_gap_multiplier_var') and 'bar_gap_multiplier' in preferences:
            self.bar_gap_multiplier_var.set(preferences['bar_gap_multiplier'])
            
        # Statistics tab
        if hasattr(self, 'use_stats_var') and 'use_stats' in preferences:
            self.use_stats_var.set(preferences['use_stats'])
        if hasattr(self, 'ttest_type_var') and 'ttest_type' in preferences:
            self.ttest_type_var.set(preferences['ttest_type'])
        if hasattr(self, 'ttest_alternative_var') and 'ttest_alternative' in preferences:
            self.ttest_alternative_var.set(preferences['ttest_alternative'])
        if hasattr(self, 'anova_type_var') and 'anova_type' in preferences:
            self.anova_type_var.set(preferences['anova_type'])
        if hasattr(self, 'alpha_level_var') and 'alpha_level' in preferences:
            self.alpha_level_var.set(preferences['alpha_level'])
        if hasattr(self, 'posthoc_type_var') and 'posthoc_type' in preferences:
            self.posthoc_type_var.set(preferences['posthoc_type'])
        if hasattr(self, 'grouped_analysis_var') and preferences.get('grouped_analysis') in GROUPED_OPTIONS:
            self.grouped_analysis_var.set(preferences['grouped_analysis'])
            
        # Appearance tab
        if hasattr(self, 'linewidth') and 'linewidth' in preferences:
            self.linewidth.set(preferences['linewidth'])
        if 'plot_width' in preferences and hasattr(self, 'plot_width_var'):
            self.plot_width_var.set(preferences['plot_width'])
        if 'plot_height' in preferences and hasattr(self, 'plot_height_var'):
            self.plot_height_var.set(preferences['plot_height'])
        if hasattr(self, 'preview_dpi') and 'preview_dpi' in preferences:
            self.preview_dpi.set(preferences['preview_dpi'])

        if hasattr(self, 'start_maximized_var') and 'start_maximized' in preferences:
            self.start_maximized_var.set(preferences['start_maximized'])
        if hasattr(self, 'ui_scale_var') and preferences.get('ui_scale') in UI_SCALE_OPTIONS:
            self.ui_scale_var.set(preferences['ui_scale'])
        if hasattr(self, 'plot_bg_var') and preferences.get('plot_bg') in ("Theme", "White"):
            self.plot_bg_var.set(preferences['plot_bg'])
        if hasattr(self, 'check_updates_var'):
            self.check_updates_var.set(bool(preferences.get('check_updates', True)))
        self.dismissed_update_version = str(preferences.get('dismissed_update_version', ''))

        if hasattr(self, 'ybreak_marker_style_var') and 'ybreak_marker_style' in preferences:
            user_set = bool(preferences.get('ybreak_marker_style_user_set', False))
            schema = int(preferences.get('ybreak_marker_style_user_set_schema', 0) or 0)
            if schema < 1:
                user_set = False

            if not user_set:
                self.ybreak_marker_style_var.set('Connected')
                if hasattr(self, 'ybreak_marker_style_user_set_var'):
                    self.ybreak_marker_style_user_set_var.set(False)
            else:
                self.ybreak_marker_style_var.set(preferences['ybreak_marker_style'])
                if hasattr(self, 'ybreak_marker_style_user_set_var'):
                    self.ybreak_marker_style_user_set_var.set(True)

        if hasattr(self, 'ybreak_gap_entry') and 'ybreak_gap' in preferences:
            try:
                gap = float(preferences['ybreak_gap'])
                gap = max(0.0, min(0.3, gap))
                self.ybreak_gap_entry.delete(0, tk.END)
                self.ybreak_gap_entry.insert(0, f"{gap:g}")
            except Exception:
                pass
            
        # Color settings
        if 'single_color' in preferences and hasattr(self, 'single_color_var'):
            if preferences['single_color'] in self.custom_colors:
                self.single_color_var.set(preferences['single_color'])
        if 'palette' in preferences and hasattr(self, 'palette_var'):
            if preferences['palette'] in self.custom_palettes:
                self.palette_var.set(preferences['palette'])
                
        # Theme settings
        # Load theme settings
        if 'theme_name' in preferences:
            self.theme_name = preferences['theme_name']
        if 'dark_mode' in preferences:
            self.dark_mode = preferences['dark_mode']
            
        # Save theme settings to dedicated file
        if hasattr(self, 'theme_name') and hasattr(self, 'dark_mode'):
            self._save_theme_settings(self.theme_name, self.dark_mode)
        
        # XY Plot tab
        if hasattr(self, 'xy_marker_mode_var') and 'xy_marker_mode' in preferences:
            self.xy_marker_mode_var.set(preferences['xy_marker_mode'])
        if hasattr(self, 'xy_marker_symbol_var') and 'xy_marker_symbol' in preferences:
            self.xy_marker_symbol_var.set(preferences['xy_marker_symbol'])
        if hasattr(self, 'xy_marker_size_var') and 'xy_marker_size' in preferences:
            self.xy_marker_size_var.set(preferences['xy_marker_size'])
        if hasattr(self, 'xy_filled_var') and 'xy_filled' in preferences:
            self.xy_filled_var.set(preferences['xy_filled'])
        if hasattr(self, 'xy_line_style_var') and 'xy_line_style' in preferences:
            self.xy_line_style_var.set(preferences['xy_line_style'])
        if hasattr(self, 'xy_line_black_var') and 'xy_line_black' in preferences:
            self.xy_line_black_var.set(preferences['xy_line_black'])
        if hasattr(self, 'xy_connect_var') and 'xy_connect' in preferences:
            self.xy_connect_var.set(preferences['xy_connect'])
        if hasattr(self, 'xy_show_mean_var') and 'xy_show_mean' in preferences:
            self.xy_show_mean_var.set(preferences['xy_show_mean'])
        if hasattr(self, 'xy_show_mean_errorbars_var') and 'xy_show_mean_errorbars' in preferences:
            self.xy_show_mean_errorbars_var.set(preferences['xy_show_mean_errorbars'])
        if hasattr(self, 'xy_draw_band_var') and 'xy_draw_band' in preferences:
            self.xy_draw_band_var.set(preferences['xy_draw_band'])
        if hasattr(self, 'xy_tolerance_band_var') and 'xy_tolerance_band' in preferences:
            self.xy_tolerance_band_var.set(preferences['xy_tolerance_band'])
        if hasattr(self, 'xy_tolerance_value_var') and 'xy_tolerance_value' in preferences:
            self.xy_tolerance_value_var.set(preferences['xy_tolerance_value'])
        if hasattr(self, 'xy_tolerance_mode_var') and 'xy_tolerance_mode' in preferences:
            self.xy_tolerance_mode_var.set(preferences['xy_tolerance_mode'])
        if hasattr(self, 'xy_tolerance_fixed_value_var') and 'xy_tolerance_fixed_value' in preferences:
            self.xy_tolerance_fixed_value_var.set(preferences['xy_tolerance_fixed_value'])
        if hasattr(self, 'xy_tolerance_show_mean_line_var') and 'xy_tolerance_show_mean_line' in preferences:
            self.xy_tolerance_show_mean_line_var.set(preferences['xy_tolerance_show_mean_line'])
        if hasattr(self, 'xy_tolerance_show_mean_text_var') and 'xy_tolerance_show_mean_text' in preferences:
            self.xy_tolerance_show_mean_text_var.set(preferences['xy_tolerance_show_mean_text'])
        if hasattr(self, 'xy_tolerance_xmin_var') and 'xy_tolerance_xmin' in preferences:
            self.xy_tolerance_xmin_var.set(preferences['xy_tolerance_xmin'])
        if hasattr(self, 'xy_tolerance_xmax_var') and 'xy_tolerance_xmax' in preferences:
            self.xy_tolerance_xmax_var.set(preferences['xy_tolerance_xmax'])
        if hasattr(self, 'yband_enable_var') and 'yband_enable' in preferences:
            self.yband_enable_var.set(preferences['yband_enable'])
        if hasattr(self, 'yband_min_var') and 'yband_min' in preferences:
            self.yband_min_var.set(preferences['yband_min'])
        if hasattr(self, 'yband_max_var') and 'yband_max' in preferences:
            self.yband_max_var.set(preferences['yband_max'])
        if hasattr(self, 'yband_alpha_var') and 'yband_alpha' in preferences:
            self.yband_alpha_var.set(preferences['yband_alpha'])
        if hasattr(self, 'yband_color_var') and 'yband_color' in preferences:
            self.yband_color_var.set(preferences['yband_color'])
        if hasattr(self, 'xband_enable_var') and 'xband_enable' in preferences:
            self.xband_enable_var.set(preferences['xband_enable'])
        if hasattr(self, 'xband_min_var') and 'xband_min' in preferences:
            self.xband_min_var.set(preferences['xband_min'])
        if hasattr(self, 'xband_max_var') and 'xband_max' in preferences:
            self.xband_max_var.set(preferences['xband_max'])
        if hasattr(self, 'xband_alpha_var') and 'xband_alpha' in preferences:
            self.xband_alpha_var.set(preferences['xband_alpha'])
        if hasattr(self, 'xband_color_var') and 'xband_color' in preferences:
            self.xband_color_var.set(preferences['xband_color'])
        if hasattr(self, 'xy_precomputed_error_var') and 'xy_precomputed_error' in preferences:
            self.xy_precomputed_error_var.set(preferences['xy_precomputed_error'])
        if hasattr(self, 'xy_error_col_var') and 'xy_error_col' in preferences:
            self.xy_error_col_var.set(preferences['xy_error_col'])
        if hasattr(self, 'xy_error_col_map_var') and 'xy_error_col_map' in preferences:
            self.xy_error_col_map_var.set(preferences['xy_error_col_map'])
        # Histogram preferences
        if 'hist_bins' in preferences:
            self.hist_bins_var.set(preferences['hist_bins'])
        if 'hist_kde' in preferences:
            self.hist_kde_var.set(preferences['hist_kde'])
        if 'hist_density' in preferences:
            self.hist_density_var.set(preferences['hist_density'])
        if 'hist_stacked' in preferences:
            self.hist_stacked_var.set(preferences['hist_stacked'])
        if 'hist_alpha' in preferences:
            self.hist_alpha_var.set(preferences['hist_alpha'])
        # Heatmap preferences
        if 'heatmap_mode' in preferences:
            self.heatmap_mode_var.set(preferences['heatmap_mode'])
        if 'heatmap_cmap' in preferences:
            self.heatmap_cmap_var.set(preferences['heatmap_cmap'])
        if 'heatmap_annot' in preferences:
            self.heatmap_annot_var.set(preferences['heatmap_annot'])
        if 'heatmap_fmt' in preferences:
            self.heatmap_fmt_var.set(preferences['heatmap_fmt'])
        if 'heatmap_aggfunc' in preferences:
            self.heatmap_aggfunc_var.set(preferences['heatmap_aggfunc'])
        if 'heatmap_cbar_width' in preferences:
            self.heatmap_cbar_width_var.set(preferences['heatmap_cbar_width'])
        if 'heatmap_annot_fontsize' in preferences:
            self.heatmap_annot_fontsize_var.set(preferences['heatmap_annot_fontsize'])
        if 'heatmap_vmin' in preferences:
            self.heatmap_vmin_var.set(preferences['heatmap_vmin'])
        if 'heatmap_vmax' in preferences:
            self.heatmap_vmax_var.set(preferences['heatmap_vmax'])
        if 'heatmap_cmap_invert' in preferences:
            self.heatmap_cmap_invert_var.set(preferences['heatmap_cmap_invert'])

    def save_user_preferences(self, silent=False):
        """
        Save current UI settings as user preferences to a JSON file.
        
        Args:
            silent: If True, suppresses the success message (used for automatic saves)
        """
        preferences = {}
        
        # Always save current color settings (not just from the settings dialog)
        if hasattr(self, 'single_color_var') and self.single_color_var.get() in self.custom_colors:
            preferences['single_color'] = self.single_color_var.get()
        if hasattr(self, 'palette_var') and self.palette_var.get() in self.custom_palettes:
            preferences['palette'] = self.palette_var.get()
        if hasattr(self, 'outline_color_var'):
            preferences['outline_color'] = self.outline_color_var.get()
        if hasattr(self, 'bar_gap_multiplier_var'):
            preferences['bar_gap_multiplier'] = self.bar_gap_multiplier_var.get()

        if hasattr(self, 'start_maximized_var'):
            preferences['start_maximized'] = self.start_maximized_var.get()
        if hasattr(self, 'ui_scale_var'):
            preferences['ui_scale'] = self.ui_scale_var.get()
        if hasattr(self, 'plot_bg_var'):
            preferences['plot_bg'] = self.plot_bg_var.get()
        if hasattr(self, 'check_updates_var'):
            preferences['check_updates'] = bool(self.check_updates_var.get())
        preferences['dismissed_update_version'] = getattr(self, 'dismissed_update_version', '')

        if hasattr(self, 'ybreak_marker_style_var'):
            preferences['ybreak_marker_style'] = self.ybreak_marker_style_var.get()
            if hasattr(self, 'ybreak_marker_style_user_set_var'):
                preferences['ybreak_marker_style_user_set'] = bool(self.ybreak_marker_style_user_set_var.get())
            else:
                preferences['ybreak_marker_style_user_set'] = False
            preferences['ybreak_marker_style_user_set_schema'] = 1

        if hasattr(self, 'ybreak_gap_entry'):
            try:
                gap_str = self.ybreak_gap_entry.get().strip()
                if gap_str:
                    if '-' in gap_str and not gap_str.startswith('-'):
                        gap_str = gap_str.split('-')[0]
                    gap = float(gap_str)
                    gap = max(0.0, min(0.3, gap))
                    preferences['ybreak_gap'] = gap
            except Exception:
                pass
            
        # Save theme settings to both preferences and dedicated file
        if hasattr(self, 'theme_name') and hasattr(self, 'dark_mode'):
            preferences['theme_name'] = self.theme_name
            preferences['dark_mode'] = self.dark_mode
            self._save_theme_settings(self.theme_name, self.dark_mode)
        
        # General tab settings
        if hasattr(self, 'settings_plot_kind_var'):
            preferences['plot_kind'] = self.settings_plot_kind_var.get()
            
        # Plot Settings
        if hasattr(self, 'settings_show_stripplot_var'):
            preferences['show_stripplot'] = self.settings_show_stripplot_var.get()
        if hasattr(self, 'settings_strip_custom_color_var'):
            preferences['strip_custom_color'] = self.settings_strip_custom_color_var.get()
        if hasattr(self, 'settings_strip_color_mode_var'):
            preferences['strip_color_mode'] = self.settings_strip_color_mode_var.get()
        if hasattr(self, 'settings_strip_size_var'):
            preferences['strip_size'] = self.settings_strip_size_var.get()
        if hasattr(self, 'settings_strip_alpha_var'):
            preferences['strip_alpha'] = self.settings_strip_alpha_var.get()
        if hasattr(self, 'settings_strip_jitter_var'):
            preferences['strip_jitter'] = self.settings_strip_jitter_var.get()
        if hasattr(self, 'settings_strip_marker_var'):
            preferences['strip_marker'] = self.settings_strip_marker_var.get()
        if hasattr(self, 'settings_errorbar_type_var'):
            preferences['errorbar_type'] = self.settings_errorbar_type_var.get()
        if hasattr(self, 'settings_errorbar_black_var'):
            preferences['errorbar_black'] = self.settings_errorbar_black_var.get()
        if hasattr(self, 'settings_errorbar_capsize_var'):
            preferences['errorbar_capsize'] = self.settings_errorbar_capsize_var.get()
            
        # Bar Graph tab
        if hasattr(self, 'settings_bar_outline_var'):
            preferences['bar_outline'] = self.settings_bar_outline_var.get()
        if hasattr(self, 'settings_upward_errorbar_var'):
            preferences['upward_errorbar'] = self.settings_upward_errorbar_var.get()
        if hasattr(self, 'settings_bar_gap_multiplier_var'):
            preferences['bar_gap_multiplier'] = self.settings_bar_gap_multiplier_var.get()
            
        # Colors tab settings
        if hasattr(self, 'settings_single_color_var'):
            preferences['single_color'] = self.settings_single_color_var.get()
        if hasattr(self, 'settings_palette_var'):
            preferences['palette'] = self.settings_palette_var.get()
        if hasattr(self, 'settings_outline_color_var'):
            preferences['outline_color'] = self.settings_outline_color_var.get()
            
        # Statistics tab
        if hasattr(self, 'settings_use_stats_var'):
            preferences['use_stats'] = self.settings_use_stats_var.get()
        if hasattr(self, 'settings_ttest_type_var'):
            preferences['ttest_type'] = self.settings_ttest_type_var.get()
        if hasattr(self, 'settings_ttest_alternative_var'):
            preferences['ttest_alternative'] = self.settings_ttest_alternative_var.get()
        if hasattr(self, 'settings_anova_type_var'):
            preferences['anova_type'] = self.settings_anova_type_var.get()
        if hasattr(self, 'settings_alpha_level_var'):
            preferences['alpha_level'] = self.settings_alpha_level_var.get()
        if hasattr(self, 'settings_posthoc_type_var'):
            preferences['posthoc_type'] = self.settings_posthoc_type_var.get()
        if hasattr(self, 'settings_grouped_analysis_var'):
            preferences['grouped_analysis'] = self.settings_grouped_analysis_var.get()
            
            self.xy_show_mean_errorbars_var.set(preferences.get('xy_show_mean_errorbars', True))
        if hasattr(self, 'xy_draw_band_var') and 'xy_draw_band' in preferences:
            self.xy_draw_band_var.set(preferences['xy_draw_band'])
        if hasattr(self, 'settings_xy_tolerance_band_var'):
            preferences['xy_tolerance_band'] = self.settings_xy_tolerance_band_var.get()
            self.xy_tolerance_band_var.set(preferences['xy_tolerance_band'])
        if hasattr(self, 'settings_xy_tolerance_value_var'):
            preferences['xy_tolerance_value'] = self.settings_xy_tolerance_value_var.get()
            self.xy_tolerance_value_var.set(preferences['xy_tolerance_value'])
        if hasattr(self, 'settings_xy_tolerance_mode_var'):
            preferences['xy_tolerance_mode'] = self.settings_xy_tolerance_mode_var.get()
            self.xy_tolerance_mode_var.set(preferences['xy_tolerance_mode'])
        if hasattr(self, 'settings_xy_tolerance_fixed_value_var'):
            preferences['xy_tolerance_fixed_value'] = self.settings_xy_tolerance_fixed_value_var.get()
            self.xy_tolerance_fixed_value_var.set(preferences['xy_tolerance_fixed_value'])
        if hasattr(self, 'settings_xy_tolerance_show_mean_line_var'):
            preferences['xy_tolerance_show_mean_line'] = self.settings_xy_tolerance_show_mean_line_var.get()
            self.xy_tolerance_show_mean_line_var.set(preferences['xy_tolerance_show_mean_line'])
        if hasattr(self, 'settings_xy_tolerance_show_mean_text_var'):
            preferences['xy_tolerance_show_mean_text'] = self.settings_xy_tolerance_show_mean_text_var.get()
            self.xy_tolerance_show_mean_text_var.set(preferences['xy_tolerance_show_mean_text'])
        if hasattr(self, 'settings_xy_tolerance_xmin_var'):
            preferences['xy_tolerance_xmin'] = self.settings_xy_tolerance_xmin_var.get()
            self.xy_tolerance_xmin_var.set(preferences['xy_tolerance_xmin'])
        if hasattr(self, 'settings_xy_tolerance_xmax_var'):
            preferences['xy_tolerance_xmax'] = self.settings_xy_tolerance_xmax_var.get()
            self.xy_tolerance_xmax_var.set(preferences['xy_tolerance_xmax'])
        if hasattr(self, 'yband_enable_var'):
            preferences['yband_enable'] = self.yband_enable_var.get()
        if hasattr(self, 'yband_min_var'):
            preferences['yband_min'] = self.yband_min_var.get()
        if hasattr(self, 'yband_max_var'):
            preferences['yband_max'] = self.yband_max_var.get()
        if hasattr(self, 'yband_alpha_var'):
            preferences['yband_alpha'] = self.yband_alpha_var.get()
        if hasattr(self, 'yband_color_var'):
            preferences['yband_color'] = self.yband_color_var.get()
        if hasattr(self, 'xband_enable_var'):
            preferences['xband_enable'] = self.xband_enable_var.get()
        if hasattr(self, 'xband_min_var'):
            preferences['xband_min'] = self.xband_min_var.get()
        if hasattr(self, 'xband_max_var'):
            preferences['xband_max'] = self.xband_max_var.get()
        if hasattr(self, 'xband_alpha_var'):
            preferences['xband_alpha'] = self.xband_alpha_var.get()
        if hasattr(self, 'xband_color_var'):
            preferences['xband_color'] = self.xband_color_var.get()
        if hasattr(self, 'settings_xy_precomputed_error_var'):
            preferences['xy_precomputed_error'] = self.settings_xy_precomputed_error_var.get()
            self.xy_precomputed_error_var.set(preferences['xy_precomputed_error'])
        if hasattr(self, 'settings_xy_error_col_var'):
            preferences['xy_error_col'] = self.settings_xy_error_col_var.get()
            self.xy_error_col_var.set(preferences['xy_error_col'])
        if hasattr(self, 'settings_xy_error_col_map_var'):
            preferences['xy_error_col_map'] = self.settings_xy_error_col_map_var.get()
            self.xy_error_col_map_var.set(preferences['xy_error_col_map'])
            
        # Appearance tab
        if hasattr(self, 'settings_linewidth'):
            preferences['linewidth'] = self.settings_linewidth.get()
        if hasattr(self, 'settings_plot_width_var'):
            plot_width = self.settings_plot_width_var.get()
            preferences['plot_width'] = plot_width
            self.plot_width_var.set(plot_width)  # Apply to main app immediately
        if hasattr(self, 'settings_plot_height_var'):
            plot_height = self.settings_plot_height_var.get()
            preferences['plot_height'] = plot_height
            self.plot_height_var.set(plot_height)  # Apply to main app immediately
        if hasattr(self, 'preview_dpi'):
            preferences['preview_dpi'] = self.preview_dpi.get()
            
        # XY Plot tab
        if hasattr(self, 'settings_xy_marker_mode_var'):
            preferences['xy_marker_mode'] = self.settings_xy_marker_mode_var.get()
        if hasattr(self, 'settings_xy_marker_symbol_var'):
            preferences['xy_marker_symbol'] = self.settings_xy_marker_symbol_var.get()
        if hasattr(self, 'settings_xy_marker_size_var'):
            preferences['xy_marker_size'] = self.settings_xy_marker_size_var.get()
        if hasattr(self, 'settings_xy_filled_var'):
            preferences['xy_filled'] = self.settings_xy_filled_var.get()
        if hasattr(self, 'settings_xy_line_style_var'):
            preferences['xy_line_style'] = self.settings_xy_line_style_var.get()
        if hasattr(self, 'settings_xy_line_black_var'):
            preferences['xy_line_black'] = self.settings_xy_line_black_var.get()
        if hasattr(self, 'settings_xy_connect_var'):
            preferences['xy_connect'] = self.settings_xy_connect_var.get()
        if hasattr(self, 'settings_xy_show_mean_var'):
            preferences['xy_show_mean'] = self.settings_xy_show_mean_var.get()
        if hasattr(self, 'settings_xy_show_mean_errorbars_var'):
            preferences['xy_show_mean_errorbars'] = self.settings_xy_show_mean_errorbars_var.get()
        if hasattr(self, 'settings_xy_draw_band_var'):
            preferences['xy_draw_band'] = self.settings_xy_draw_band_var.get()
        if hasattr(self, 'settings_xy_tolerance_band_var'):
            preferences['xy_tolerance_band'] = self.settings_xy_tolerance_band_var.get()
        if hasattr(self, 'settings_xy_tolerance_value_var'):
            preferences['xy_tolerance_value'] = self.settings_xy_tolerance_value_var.get()
        if hasattr(self, 'settings_xy_tolerance_mode_var'):
            preferences['xy_tolerance_mode'] = self.settings_xy_tolerance_mode_var.get()
        if hasattr(self, 'settings_xy_tolerance_fixed_value_var'):
            preferences['xy_tolerance_fixed_value'] = self.settings_xy_tolerance_fixed_value_var.get()
        if hasattr(self, 'settings_xy_tolerance_show_mean_line_var'):
            preferences['xy_tolerance_show_mean_line'] = self.settings_xy_tolerance_show_mean_line_var.get()
        if hasattr(self, 'settings_xy_tolerance_show_mean_text_var'):
            preferences['xy_tolerance_show_mean_text'] = self.settings_xy_tolerance_show_mean_text_var.get()
        if hasattr(self, 'settings_xy_tolerance_xmin_var'):
            preferences['xy_tolerance_xmin'] = self.settings_xy_tolerance_xmin_var.get()
        if hasattr(self, 'settings_xy_tolerance_xmax_var'):
            preferences['xy_tolerance_xmax'] = self.settings_xy_tolerance_xmax_var.get()
        if hasattr(self, 'yband_enable_var'):
            preferences['yband_enable'] = self.yband_enable_var.get()
        if hasattr(self, 'yband_min_var'):
            preferences['yband_min'] = self.yband_min_var.get()
        if hasattr(self, 'yband_max_var'):
            preferences['yband_max'] = self.yband_max_var.get()
        if hasattr(self, 'yband_alpha_var'):
            preferences['yband_alpha'] = self.yband_alpha_var.get()
        if hasattr(self, 'yband_color_var'):
            preferences['yband_color'] = self.yband_color_var.get()
        if hasattr(self, 'xband_enable_var'):
            preferences['xband_enable'] = self.xband_enable_var.get()
        if hasattr(self, 'xband_min_var'):
            preferences['xband_min'] = self.xband_min_var.get()
        if hasattr(self, 'xband_max_var'):
            preferences['xband_max'] = self.xband_max_var.get()
        if hasattr(self, 'xband_alpha_var'):
            preferences['xband_alpha'] = self.xband_alpha_var.get()
        if hasattr(self, 'xband_color_var'):
            preferences['xband_color'] = self.xband_color_var.get()
        if hasattr(self, 'settings_xy_precomputed_error_var'):
            preferences['xy_precomputed_error'] = self.settings_xy_precomputed_error_var.get()
        if hasattr(self, 'settings_xy_error_col_var'):
            preferences['xy_error_col'] = self.settings_xy_error_col_var.get()
        if hasattr(self, 'settings_xy_error_col_map_var'):
            preferences['xy_error_col_map'] = self.settings_xy_error_col_map_var.get()

        # Histogram settings (saved directly from main vars)
        preferences['hist_bins'] = self.hist_bins_var.get()
        preferences['hist_kde'] = self.hist_kde_var.get()
        preferences['hist_density'] = self.hist_density_var.get()
        preferences['hist_stacked'] = self.hist_stacked_var.get()
        preferences['hist_alpha'] = self.hist_alpha_var.get()
        # Heatmap settings
        preferences['heatmap_mode'] = self.heatmap_mode_var.get()
        preferences['heatmap_cmap'] = self.heatmap_cmap_var.get()
        preferences['heatmap_annot'] = self.heatmap_annot_var.get()
        preferences['heatmap_fmt'] = self.heatmap_fmt_var.get()
        preferences['heatmap_aggfunc'] = self.heatmap_aggfunc_var.get()
        preferences['heatmap_cbar_width'] = self.heatmap_cbar_width_var.get()
        preferences['heatmap_annot_fontsize'] = self.heatmap_annot_fontsize_var.get()
        preferences['heatmap_vmin'] = self.heatmap_vmin_var.get()
        preferences['heatmap_vmax'] = self.heatmap_vmax_var.get()
        preferences['heatmap_cmap_invert'] = self.heatmap_cmap_invert_var.get()

        # Save preferences to file
        try:
            # Ensure config directory exists
            os.makedirs(os.path.dirname(self.default_settings_file), exist_ok=True)
            
            # Save preferences
            with open(self.default_settings_file, 'w', encoding='utf-8') as f:
                json.dump(preferences, f, indent=2)
                
            # Apply preferences to application variables
            self.plot_kind_var.set(preferences.get('plot_kind', 'bar'))
            self.show_stripplot_var.set(preferences.get('show_stripplot', True))
            self.strip_black_var.set(preferences.get('strip_black', True))
            self.strip_custom_color_var.set(preferences.get('strip_custom_color', '#000000'))
            self.strip_color_mode_var.set(preferences.get('strip_color_mode', 'Black' if preferences.get('strip_black', True) else 'Palette'))
            self.strip_size_var.set(preferences.get('strip_size', 5.0))
            self.strip_alpha_var.set(preferences.get('strip_alpha', 0.55))
            self.strip_jitter_var.set(preferences.get('strip_jitter', 'Auto'))
            self.strip_marker_var.set(preferences.get('strip_marker', 'o'))
            self.errorbar_type_var.set(preferences.get('errorbar_type', 'SD'))
            self.errorbar_black_var.set(preferences.get('errorbar_black', True))
            self.errorbar_capsize_var.set(preferences.get('errorbar_capsize', 'Default'))
            self.use_stats_var.set(preferences.get('use_stats', False))
            self.ttest_type_var.set(preferences.get('ttest_type', "Welch's t-test (unpaired, unequal variances)"))
            self.ttest_alternative_var.set(preferences.get('ttest_alternative', 'two-sided'))
            self.anova_type_var.set(preferences.get('anova_type', "Welch's ANOVA"))
            self.alpha_level_var.set(preferences.get('alpha_level', "0.05"))
            self.posthoc_type_var.set(preferences.get('posthoc_type', "Tamhane's T2"))
            self.grouped_analysis_var.set(preferences.get('grouped_analysis', GROUPED_SEPARATE_HOLM))
            self.linewidth.set(preferences.get('linewidth', 1.0))
            self.plot_width_var.set(preferences.get('plot_width', 1.5))
            self.plot_height_var.set(preferences.get('plot_height', 1.5))
            self.xy_marker_mode_var.set(preferences.get('xy_marker_mode', 'Single'))
            self.xy_marker_symbol_var.set(preferences.get('xy_marker_symbol', 'o'))
            self.xy_marker_size_var.set(preferences.get('xy_marker_size', 5))
            self.xy_filled_var.set(preferences.get('xy_filled', True))
            self.xy_line_style_var.set(preferences.get('xy_line_style', 'solid'))
            self.xy_line_black_var.set(preferences.get('xy_line_black', False))
            self.xy_connect_var.set(preferences.get('xy_connect', False))
            self.xy_show_mean_var.set(preferences.get('xy_show_mean', True))
            self.xy_show_mean_errorbars_var.set(preferences.get('xy_show_mean_errorbars', True))
            self.xy_draw_band_var.set(preferences.get('xy_draw_band', False))
            self.xy_tolerance_band_var.set(preferences.get('xy_tolerance_band', False))
            self.xy_tolerance_value_var.set(preferences.get('xy_tolerance_value', 10.0))
            self.xy_tolerance_mode_var.set(preferences.get('xy_tolerance_mode', 'mean'))
            self.xy_tolerance_fixed_value_var.set(preferences.get('xy_tolerance_fixed_value', 1.0))
            self.xy_tolerance_show_mean_line_var.set(preferences.get('xy_tolerance_show_mean_line', False))
            self.xy_tolerance_show_mean_text_var.set(preferences.get('xy_tolerance_show_mean_text', False))
            self.xy_tolerance_xmin_var.set(preferences.get('xy_tolerance_xmin', ''))
            self.xy_tolerance_xmax_var.set(preferences.get('xy_tolerance_xmax', ''))
            self.yband_enable_var.set(preferences.get('yband_enable', False))
            self.yband_min_var.set(preferences.get('yband_min', ''))
            self.yband_max_var.set(preferences.get('yband_max', ''))
            self.yband_alpha_var.set(preferences.get('yband_alpha', 0.15))
            self.yband_color_var.set(preferences.get('yband_color', 'gray'))
            self.xband_enable_var.set(preferences.get('xband_enable', False))
            self.xband_min_var.set(preferences.get('xband_min', ''))
            self.xband_max_var.set(preferences.get('xband_max', ''))
            self.xband_alpha_var.set(preferences.get('xband_alpha', 0.15))
            self.xband_color_var.set(preferences.get('xband_color', 'gray'))
            self.xy_precomputed_error_var.set(preferences.get('xy_precomputed_error', False))
            self.xy_error_col_var.set(preferences.get('xy_error_col', ''))
            if hasattr(self, 'xy_error_col_map_var'):
                self.xy_error_col_map_var.set(preferences.get('xy_error_col_map', ''))
            self.bar_outline_var.set(preferences.get('bar_outline', False))
            # Histogram preferences
            self.hist_bins_var.set(preferences.get('hist_bins', 20))
            self.hist_kde_var.set(preferences.get('hist_kde', False))
            self.hist_density_var.set(preferences.get('hist_density', False))
            self.hist_stacked_var.set(preferences.get('hist_stacked', False))
            self.hist_alpha_var.set(preferences.get('hist_alpha', 0.7))
            # Heatmap preferences
            self.heatmap_mode_var.set(preferences.get('heatmap_mode', 'correlation'))
            self.heatmap_cmap_var.set(preferences.get('heatmap_cmap', 'coolwarm'))
            self.heatmap_annot_var.set(preferences.get('heatmap_annot', True))
            self.heatmap_fmt_var.set(preferences.get('heatmap_fmt', '.2f'))
            self.heatmap_aggfunc_var.set(preferences.get('heatmap_aggfunc', 'mean'))
            self.heatmap_cbar_width_var.set(preferences.get('heatmap_cbar_width', 6.0))
            self.heatmap_annot_fontsize_var.set(preferences.get('heatmap_annot_fontsize', 0))
            self.heatmap_vmin_var.set(preferences.get('heatmap_vmin', ''))
            self.heatmap_vmax_var.set(preferences.get('heatmap_vmax', ''))
            self.heatmap_cmap_invert_var.set(preferences.get('heatmap_cmap_invert', False))

            # Only show success message if not in silent mode
            if not silent:
                messagebox.showinfo("Settings Saved", "Your preferences have been saved and applied.")
        except Exception as e:
            if not silent:  # Only show error dialog if not in silent mode
                messagebox.showerror("Error Saving Preferences", f"Could not save preferences: {str(e)}")
            print(f"Error saving preferences: {str(e)}")

    def setup_ui(self):
        main_frame = ttk.Frame(self.root)
        main_frame.pack(fill='both', expand=True)

        left_frame = ttk.Frame(main_frame, width=480)
        left_frame.pack(side='left', fill='y', expand=False)
        left_frame.pack_propagate(False)

        self.tab_control = ttk.Notebook(left_frame)
        self.tab_control.pack(fill='both', expand=True)

        self.basic_tab = ttk.Frame(self.tab_control)
        self.appearance_tab = ttk.Frame(self.tab_control)
        self.axis_tab = ttk.Frame(self.tab_control)
        self.colors_tab = ttk.Frame(self.tab_control)
        self.stats_settings_tab = ttk.Frame(self.tab_control)
        self.xy_fitting_tab = ttk.Frame(self.tab_control)
        self.secondary_y_tab = ttk.Frame(self.tab_control)

        self.tab_control.add(self.basic_tab, text="Basic")
        self.tab_control.add(self.appearance_tab, text="Appearance")
        self.tab_control.add(self.axis_tab, text="Axis")
        self.tab_control.add(self.secondary_y_tab, text="2nd Y Axis")
        self.tab_control.add(self.stats_settings_tab, text="Statistics")
        self.tab_control.add(self.xy_fitting_tab, text="XY Fitting")
        self.tab_control.add(self.colors_tab, text="Colors")

        right_frame = ttk.Frame(main_frame)
        right_frame.pack(side='right', fill='both', expand=True)
        
        # Create a top frame for action buttons with fixed height
        top_button_frame = ttk.Frame(right_frame, padding=10)
        top_button_frame.pack(fill='x', padx=10, pady=(5, 10))
        top_button_frame.columnconfigure(0, weight=1)
        top_button_frame.columnconfigure(1, weight=1)
        
        # Create a sub-frame to hold the buttons with fixed size
        button_container = ttk.Frame(top_button_frame)
        button_container.grid(row=0, column=0, sticky='w')
        
        # Plot and Stats buttons side by side with fixed positioning
        button_style = {'style': 'Accent.TButton', 'width': 14, 'padding': (5, 4)}
        
        # First button (always visible)
        plot_button = ttk.Button(
            button_container, 
            text="Generate Plot", 
            command=self.plot_graph,
            **button_style
        )
        plot_button.grid(row=0, column=0, padx=3, pady=2, sticky='nsew')
        
        # Second button (toggled by stats checkbox)
        self.stats_details_btn = ttk.Button(
            button_container, 
            text="Stats Details", 
            command=self.show_statistical_details,
            **button_style
        )
        self.stats_details_btn.grid(row=0, column=1, padx=3, pady=2, sticky='nsew')
        
        # Store reference to the container for toggling
        self.button_container = button_container
        
        # Scrollable canvas frame for the plot
        # Outer frame holds canvas + scrollbars
        self.preview_outer_frame = ttk.Frame(right_frame)
        self.preview_outer_frame.pack(fill='both', expand=True, padx=10, pady=(0, 10))
        
        # Create canvas for scrolling (this is the viewport)
        self.preview_scroll_canvas = tk.Canvas(self.preview_outer_frame, highlightthickness=0, bg='white')
        
        # Create scrollbars
        self.preview_v_scrollbar = ttk.Scrollbar(self.preview_outer_frame, orient='vertical', 
                                                  command=self.preview_scroll_canvas.yview)
        self.preview_h_scrollbar = ttk.Scrollbar(self.preview_outer_frame, orient='horizontal', 
                                                  command=self.preview_scroll_canvas.xview)
        
        # Configure canvas scrolling
        self.preview_scroll_canvas.configure(yscrollcommand=self.preview_v_scrollbar.set, 
                                             xscrollcommand=self.preview_h_scrollbar.set)
        
        # Grid layout
        self.preview_scroll_canvas.grid(row=0, column=0, sticky='nsew')
        self.preview_v_scrollbar.grid(row=0, column=1, sticky='ns')
        self.preview_h_scrollbar.grid(row=1, column=0, sticky='ew')
        
        # Configure grid weights so canvas expands
        self.preview_outer_frame.grid_rowconfigure(0, weight=1)
        self.preview_outer_frame.grid_columnconfigure(0, weight=1)
        
        # Create inner frame for plot content - this frame will NOT be resized
        self.canvas_frame = ttk.Frame(self.preview_scroll_canvas)
        
        # Create window at top-left, anchor to northwest
        self.preview_window_id = self.preview_scroll_canvas.create_window(
            (0, 0), window=self.canvas_frame, anchor='nw'
        )
        
        # Update scroll region when content changes
        def update_scrollregion(event=None):
            self.preview_scroll_canvas.configure(scrollregion=self.preview_scroll_canvas.bbox('all'))
        self.canvas_frame.bind('<Configure>', update_scrollregion)
        
        # Mouse wheel scrolling
        def on_mousewheel(event):
            self.preview_scroll_canvas.yview_scroll(int(-1 * (event.delta / 120)), 'units')
        def on_shift_mousewheel(event):
            self.preview_scroll_canvas.xview_scroll(int(-1 * (event.delta / 120)), 'units')
        self.preview_scroll_canvas.bind_all('<MouseWheel>', on_mousewheel)
        self.preview_scroll_canvas.bind_all('<Shift-MouseWheel>', on_shift_mousewheel)
        
        # Bottom frame (kept for potential future use)
        self.bottom_frame = ttk.Frame(self.root)
        self.bottom_frame.pack(side="bottom", fill="x")


        self.setup_basic_tab()
        self.setup_appearance_tab()
        self.setup_axis_tab()
        self.setup_colors_tab()
        self.setup_xy_fitting_tab()
        self.setup_secondary_y_tab()

    def setup_basic_tab(self):
        frame = self.basic_tab
        # File/Sheet group
        file_grp = ttk.LabelFrame(frame, text="File/Sheet", padding=6)
        file_grp.pack(fill='x', padx=6, pady=(8,4))
        ttk.Button(file_grp, text='Load Data File', command=self.load_file).pack(fill='x', pady=2)
        ttk.Label(file_grp, text="Sheet:").pack(anchor="w")
        self.sheet_var = tk.StringVar()
        self.sheet_dropdown = ttk.Combobox(file_grp, textvariable=self.sheet_var, width=18)
        self.sheet_dropdown.pack(fill='x', pady=2)
        self.sheet_dropdown.bind('<<ComboboxSelected>>', self.load_sheet)
        # Columns group
        col_grp = ttk.LabelFrame(frame, text="Columns", padding=6)
        col_grp.pack(fill='x', padx=6, pady=4)
        ttk.Label(col_grp, text="X-axis column:").grid(row=0, column=0, sticky="w", pady=2)
        self.xaxis_var = tk.StringVar()
        self.xaxis_var.trace_add('write', self.update_x_axis_label)
        self.xaxis_dropdown = ttk.Combobox(col_grp, textvariable=self.xaxis_var, width=18)
        self.xaxis_dropdown.grid(row=0, column=1, sticky="ew", padx=2, pady=2)
        ttk.Label(col_grp, text="Group column:").grid(row=1, column=0, sticky="w", pady=2)
        self.group_var = tk.StringVar()
        self.group_dropdown = ttk.Combobox(col_grp, textvariable=self.group_var, width=18)
        self.group_dropdown.grid(row=1, column=1, sticky="ew", padx=2, pady=2)
        ttk.Label(col_grp, text="Y-axis columns:").grid(row=2, column=0, sticky="nw", pady=(4,0))
        # Scrollable frame for value checkbuttons
        value_vars_scroll_frame = ttk.Frame(col_grp)
        value_vars_scroll_frame.grid(row=2, column=1, sticky="ew", pady=(2,0))
        value_vars_canvas = tk.Canvas(value_vars_scroll_frame, height=150)
        value_vars_scrollbar = ttk.Scrollbar(value_vars_scroll_frame, orient="vertical", command=value_vars_canvas.yview)
        self.value_vars_inner_frame = ttk.Frame(value_vars_canvas)
        self.value_vars_inner_frame.bind(
            "<Configure>", lambda e: value_vars_canvas.configure(scrollregion=value_vars_canvas.bbox("all")))
        value_vars_canvas.create_window((0, 0), window=self.value_vars_inner_frame, anchor="nw")
        value_vars_canvas.configure(yscrollcommand=value_vars_scrollbar.set)
        value_vars_canvas.pack(side="left", fill="both", expand=True)
        value_vars_scrollbar.pack(side="right", fill="y")
        self.value_vars = []
        self.value_checkbuttons = []
        col_grp.columnconfigure(1, weight=1)

        # Row 3: Error column assignment button (only for bar and XY plots)
        self.assign_error_btn = ttk.Button(col_grp, text="Assign Error Cols...", command=self.open_error_col_mapping)
        self.assign_error_btn.grid(row=3, column=0, columnspan=2, sticky="ew", pady=(4, 0))

        # Options group
        opt_grp = ttk.LabelFrame(frame, text="Options", padding=6)
        opt_grp.pack(fill='x', padx=6, pady=4)
        
        # Grid layout for options
        opt_grp.columnconfigure(0, weight=1)
        opt_grp.columnconfigure(1, weight=1)
        
        # Row 0: Statistics
        ttk.Checkbutton(opt_grp, text="Use statistics", variable=self.use_stats_var).grid(row=0, column=0, sticky="w", pady=1)
        
        # Add checkbox for showing statistical annotations
        self.show_statistics_annotations_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(opt_grp, text="Show annotations", variable=self.show_statistics_annotations_var).grid(row=0, column=1, sticky="w", pady=1)
        
        # Row 1: Error bars
        errorbar_frame = ttk.Frame(opt_grp)
        errorbar_frame.grid(row=1, column=0, sticky="w", pady=1)
        ttk.Label(errorbar_frame, text="Err:").pack(side="left")
        ttk.Radiobutton(errorbar_frame, text="SD", variable=self.errorbar_type_var, value="SD").pack(side="left", padx=(4,0))
        ttk.Radiobutton(errorbar_frame, text="SEM", variable=self.errorbar_type_var, value="SEM").pack(side="left", padx=(4,0))
        
        # Black errorbars option
        self.errorbar_black_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(opt_grp, text="Black errorbars", variable=self.errorbar_black_var).grid(row=1, column=1, sticky="w", pady=1)
        
        # Row 2: Precomputed error (only for bar and XY plots)
        self.precomputed_err_cb = ttk.Checkbutton(opt_grp, text="Precomputed err", variable=self.xy_precomputed_error_var)
        self.precomputed_err_cb.grid(row=2, column=0, sticky="w", pady=1)

        # Row 3: Modify categories button
        ttk.Button(opt_grp, text="Modify X Categories", command=self.modify_x_categories).grid(row=3, column=0, columnspan=2, sticky="ew", pady=(4,0))

        # Plot Type group
        type_grp = ttk.LabelFrame(frame, text="Plot Type", padding=6)
        type_grp.pack(fill='x', padx=6, pady=4)
        type_grp.columnconfigure(2, weight=1)

        # Frame for radio buttons (left)
        plot_type_radio_frame = ttk.Frame(type_grp)
        plot_type_radio_frame.grid(row=0, column=0, sticky="nw")
        ttk.Label(plot_type_radio_frame, text="Plot Type:", font=(None, 9, 'bold')).pack(anchor="w", pady=(0,2))
        bar_radio = ttk.Radiobutton(plot_type_radio_frame, text="Bar Graph", variable=self.plot_kind_var, value="bar")
        box_radio = ttk.Radiobutton(plot_type_radio_frame, text="Box Plot", variable=self.plot_kind_var, value="box")
        violin_radio = ttk.Radiobutton(plot_type_radio_frame, text="Violin Plot", variable=self.plot_kind_var, value="violin")
        xy_radio = ttk.Radiobutton(plot_type_radio_frame, text="XY Plot", variable=self.plot_kind_var, value="xy")
        hist_radio = ttk.Radiobutton(plot_type_radio_frame, text="Histogram", variable=self.plot_kind_var, value="histogram")
        heatmap_radio = ttk.Radiobutton(plot_type_radio_frame, text="Heatmap", variable=self.plot_kind_var, value="heatmap")
        bar_radio.pack(anchor="w")
        box_radio.pack(anchor="w")
        violin_radio.pack(anchor="w")
        xy_radio.pack(anchor="w")
        hist_radio.pack(anchor="w")
        heatmap_radio.pack(anchor="w")

        # Divider for visual hierarchy
        ttk.Separator(type_grp, orient='vertical').grid(row=0, column=1, sticky="ns", padx=10)

        # Options container frame (right of divider)
        self.options_container = ttk.Frame(type_grp)
        self.options_container.grid(row=0, column=2, sticky="nsew")
        self.options_container.columnconfigure(0, weight=1)

        # XY options frame
        self.xy_options_frame = ttk.Frame(self.options_container)
        # Row 0: Marker and Symbol
        ttk.Label(self.xy_options_frame, text="Mark:").grid(row=0, column=0, sticky="w", padx=1, pady=1)
        ttk.Combobox(self.xy_options_frame, textvariable=self.xy_marker_mode_var, values=["Single", "Varied"], width=7, state="readonly").grid(row=0, column=1, sticky="w", padx=1, pady=1)
        ttk.Label(self.xy_options_frame, text="Sym:").grid(row=0, column=2, sticky="w", padx=(4,1), pady=1)
        self.xy_marker_symbol_dropdown = ttk.Combobox(self.xy_options_frame, textvariable=self.xy_marker_symbol_var, values=["o", "s", "^", "D", "v", "P", "X", "+", "x", "*", "."], width=3)
        self.xy_marker_symbol_dropdown.grid(row=0, column=3, sticky="w", padx=1, pady=1)
        
        def _update_marker_mode_ui(*_):
            if self.xy_marker_mode_var.get() == "Varied":
                self.xy_marker_symbol_dropdown.config(state="disabled")
            else:
                self.xy_marker_symbol_dropdown.config(state="readonly")
        self.xy_marker_mode_var.trace_add("write", _update_marker_mode_ui)
        
        # Row 1: Size and Style
        ttk.Label(self.xy_options_frame, text="Size:").grid(row=1, column=0, sticky="w", padx=1, pady=1)
        ttk.Entry(self.xy_options_frame, textvariable=self.xy_marker_size_var, width=5).grid(row=1, column=1, sticky="w", padx=1, pady=1)
        ttk.Label(self.xy_options_frame, text="Style:").grid(row=1, column=2, sticky="w", padx=(4,1), pady=1)
        ttk.Combobox(self.xy_options_frame, textvariable=self.xy_line_style_var, values=["solid", "dashed", "dotted", "dashdot"], width=7).grid(row=1, column=3, sticky="w", padx=1, pady=1)
        
        # Row 2: Checkboxes (2 columns)
        ttk.Checkbutton(self.xy_options_frame, text="Filled", variable=self.xy_filled_var).grid(row=2, column=0, columnspan=2, sticky="w", padx=1, pady=1)
        ttk.Checkbutton(self.xy_options_frame, text="Black lines", variable=self.xy_line_black_var).grid(row=2, column=2, columnspan=2, sticky="w", padx=(4,1), pady=1)
        
        # Row 3: Connect and Mean
        ttk.Checkbutton(self.xy_options_frame, text="Connect", variable=self.xy_connect_var).grid(row=3, column=0, columnspan=2, sticky="w", padx=1, pady=1)
        ttk.Checkbutton(self.xy_options_frame, text="Mean", variable=self.xy_show_mean_var, command=self.update_xy_mean_errorbar_state).grid(row=3, column=2, columnspan=2, sticky="w", padx=(4,1), pady=1)
        
        # Row 4: Errorbars and Bands
        self.xy_show_mean_errorbars_check = ttk.Checkbutton(self.xy_options_frame, text="With errbars", variable=self.xy_show_mean_errorbars_var)
        self.xy_show_mean_errorbars_check.grid(row=4, column=0, columnspan=2, sticky="w", padx=10, pady=1)
        ttk.Checkbutton(self.xy_options_frame, text="Bands", variable=self.xy_draw_band_var).grid(row=4, column=2, columnspan=2, sticky="w", padx=(4,1), pady=1)

        # Row 5: spread overlapping individual points sideways (only without Mean)
        self.xy_spread_label = ttk.Label(self.xy_options_frame, text="Spread:")
        self.xy_spread_label.grid(row=5, column=0, sticky="w", padx=1, pady=1)
        self.xy_spread_entry = ttk.Entry(self.xy_options_frame, textvariable=self.xy_spread_var, width=5)
        self.xy_spread_entry.grid(row=5, column=1, sticky="w", padx=1, pady=1)
        self.xy_spread_hint = ttk.Label(self.xy_options_frame, text="marker widths, 0 = off", foreground="gray")
        self.xy_spread_hint.grid(row=5, column=2, columnspan=2, sticky="w", padx=(4, 1), pady=1)
        def _spread_state(*_):
            state = 'disabled' if self.xy_show_mean_var.get() else 'normal'
            for w in (self.xy_spread_entry, self.xy_spread_label, self.xy_spread_hint):
                w.config(state=state)
        self.xy_show_mean_var.trace_add('write', _spread_state)
        _spread_state()

        # --- Histogram options frame ---
        self.hist_options_frame = ttk.Frame(self.options_container)
        ttk.Label(self.hist_options_frame, text="Bins:").grid(row=0, column=0, sticky="w", padx=1, pady=1)
        ttk.Entry(self.hist_options_frame, textvariable=self.hist_bins_var, width=5).grid(row=0, column=1, sticky="w", padx=1, pady=1)
        ttk.Label(self.hist_options_frame, text="Alpha:").grid(row=0, column=2, sticky="w", padx=(4,1), pady=1)
        ttk.Entry(self.hist_options_frame, textvariable=self.hist_alpha_var, width=5).grid(row=0, column=3, sticky="w", padx=1, pady=1)
        
        ttk.Checkbutton(self.hist_options_frame, text="Show KDE", variable=self.hist_kde_var).grid(row=1, column=0, columnspan=2, sticky="w", padx=1, pady=1)
        ttk.Checkbutton(self.hist_options_frame, text="Density (normalize)", variable=self.hist_density_var).grid(row=1, column=2, columnspan=2, sticky="w", padx=(4,1), pady=1)
        ttk.Checkbutton(self.hist_options_frame, text="Stacked groups", variable=self.hist_stacked_var).grid(row=2, column=0, columnspan=4, sticky="w", padx=1, pady=1)

        # --- Heatmap options frame ---
        self.heatmap_options_frame = ttk.Frame(self.options_container)
        # Configure columns for better alignment
        self.heatmap_options_frame.columnconfigure(1, weight=1)
        self.heatmap_options_frame.columnconfigure(3, weight=1)
        
        # Row 0: Mode and Colormap
        ttk.Label(self.heatmap_options_frame, text="Mode:").grid(row=0, column=0, sticky="w", padx=1, pady=1)
        ttk.Combobox(self.heatmap_options_frame, textvariable=self.heatmap_mode_var, values=["correlation", "pivot"], width=10, state="readonly").grid(row=0, column=1, sticky="w", padx=1, pady=1)
        ttk.Label(self.heatmap_options_frame, text="Colormap:").grid(row=0, column=2, sticky="w", padx=(4,1), pady=1)
        ttk.Combobox(self.heatmap_options_frame, textvariable=self.heatmap_cmap_var,
                      values=["coolwarm", "RdBu", "viridis", "plasma",
                              "inferno", "magma", "cividis",
                              "YlOrRd", "YlGnBu", "Blues",
                              "Greens", "Reds", "Oranges",
                              "Purples", "Greys",
                              "Spectral", "bwr", "seismic",
                              "turbo", "jet", "rainbow"],
                      width=12, state="readonly").grid(row=0, column=3, sticky="w", padx=1, pady=1)
        
        # Row 1: Annotation options
        ttk.Checkbutton(self.heatmap_options_frame, text="Annotations", variable=self.heatmap_annot_var).grid(row=1, column=0, sticky="w", padx=1, pady=1)
        ttk.Label(self.heatmap_options_frame, text="Size:").grid(row=1, column=2, sticky="w", padx=(4,1), pady=1)
        ttk.Spinbox(self.heatmap_options_frame, from_=0, to=24, increment=1, textvariable=self.heatmap_annot_fontsize_var, width=4).grid(row=1, column=3, sticky="w", padx=1, pady=1)
        
        # Row 2: Format and Aggregation
        ttk.Label(self.heatmap_options_frame, text="Format:").grid(row=2, column=0, sticky="w", padx=1, pady=1)
        ttk.Combobox(self.heatmap_options_frame, textvariable=self.heatmap_fmt_var, values=[".2f", ".3f", ".1f", ".0f", ".2g"], width=6, state="readonly").grid(row=2, column=1, sticky="w", padx=1, pady=1)
        ttk.Label(self.heatmap_options_frame, text="Aggregation:").grid(row=2, column=2, sticky="w", padx=(4,1), pady=1)
        ttk.Combobox(self.heatmap_options_frame, textvariable=self.heatmap_aggfunc_var, values=["mean", "median", "sum", "count", "std"], width=8, state="readonly").grid(row=2, column=3, sticky="w", padx=1, pady=1)
        
        # Row 3: Colorbar width and vmin/vmax
        ttk.Label(self.heatmap_options_frame, text="Colorbar %:").grid(row=3, column=0, sticky="w", padx=1, pady=1)
        ttk.Spinbox(self.heatmap_options_frame, from_=1, to=15, increment=0.5, textvariable=self.heatmap_cbar_width_var, width=5).grid(row=3, column=1, sticky="w", padx=1, pady=1)
        ttk.Label(self.heatmap_options_frame, text="Min:").grid(row=3, column=2, sticky="w", padx=(4,1), pady=1)
        ttk.Entry(self.heatmap_options_frame, textvariable=self.heatmap_vmin_var, width=6).grid(row=3, column=3, sticky="w", padx=1, pady=1)
        
        # Row 4: Max and Invert
        ttk.Label(self.heatmap_options_frame, text="Max:").grid(row=4, column=2, sticky="w", padx=(4,1), pady=1)
        ttk.Entry(self.heatmap_options_frame, textvariable=self.heatmap_vmax_var, width=6).grid(row=4, column=3, sticky="w", padx=1, pady=1)
        ttk.Checkbutton(self.heatmap_options_frame, text="Invert colors", variable=self.heatmap_cmap_invert_var).grid(row=4, column=0, columnspan=2, sticky="w", padx=1, pady=1)

        # --- Bar Graph options frame ---
        self.bar_options_frame = ttk.Frame(self.options_container)
        ttk.Checkbutton(self.bar_options_frame, text="Outlines", variable=self.bar_outline_var).grid(row=0, column=0, columnspan=2, sticky="w", padx=2, pady=1)
        ttk.Checkbutton(self.bar_options_frame, text="Upward Error Bars", variable=self.upward_errorbar_var).grid(row=0, column=2, columnspan=2, sticky="w", padx=(8,2), pady=1)
        ttk.Label(self.bar_options_frame, text="Gap mult:").grid(row=1, column=0, sticky="w", padx=2, pady=1)
        tk.Spinbox(self.bar_options_frame, from_=0.5, to=1.0, increment=0.05, textvariable=self.bar_gap_multiplier_var, width=5).grid(row=1, column=1, sticky="w", padx=2, pady=1)
        self._setup_stripplot_ui(self.bar_options_frame, start_row=2)

        # --- Box Plot options frame ---
        self.box_options_frame = ttk.Frame(self.options_container)
        self._setup_stripplot_ui(self.box_options_frame, start_row=0)

        # --- Violin Plot options frame ---
        self.violin_options_frame = ttk.Frame(self.options_container)
        ttk.Checkbutton(self.violin_options_frame, text="Show box inside", variable=self.violin_inner_box_var).grid(row=0, column=0, columnspan=4, sticky="w", padx=2, pady=1)
        self._setup_stripplot_ui(self.violin_options_frame, start_row=1)

        # Show/hide options frames based on plot type
        def update_plot_type_options(*args):
            kind = self.plot_kind_var.get()
            self.xy_options_frame.grid_forget()
            self.hist_options_frame.grid_forget()
            self.heatmap_options_frame.grid_forget()
            self.bar_options_frame.grid_forget()
            self.box_options_frame.grid_forget()
            self.violin_options_frame.grid_forget()
            
            # Precomputed error and error col assignment only for bar and XY plots
            show_precomputed = kind in ("bar", "xy")
            if show_precomputed:
                self.precomputed_err_cb.grid()
                self.assign_error_btn.grid()
            else:
                self.precomputed_err_cb.grid_forget()
                self.assign_error_btn.grid_forget()
                # Reset precomputed error when switching to unsupported plot type
                if self.xy_precomputed_error_var.get():
                    self.xy_precomputed_error_var.set(False)
            
            if kind == "xy":
                self.xy_options_frame.grid(row=0, column=0, sticky="nsew")
                self.show_stripplot_var.set(False)
                self.update_xy_mean_errorbar_state()
            elif kind == "histogram":
                self.hist_options_frame.grid(row=0, column=0, sticky="nsew")
                self.show_stripplot_var.set(False)
            elif kind == "heatmap":
                self.heatmap_options_frame.grid(row=0, column=0, sticky="nsew")
                self.show_stripplot_var.set(False)
            elif kind == "bar":
                self.bar_options_frame.grid(row=0, column=0, sticky="nsew")
                self.show_stripplot_var.set(True)
            elif kind == "box":
                self.box_options_frame.grid(row=0, column=0, sticky="nsew")
                self.show_stripplot_var.set(True)
            elif kind == "violin":
                self.violin_options_frame.grid(row=0, column=0, sticky="nsew")
                self.show_stripplot_var.set(True)
            
            # Update stripplot color button visibility for the newly shown frame
            self._update_strip_color_ui()

        self.plot_kind_var.trace_add('write', update_plot_type_options)
        update_plot_type_options()  # Initialize display

    def _setup_stripplot_ui(self, parent, start_row=0):
        """Helper to add compact stripplot options to a frame."""
        # Main toggle
        ttk.Checkbutton(parent, text="Overlay data points (Stripplot)", 
                        variable=self.show_stripplot_var).grid(row=start_row, column=0, columnspan=4, sticky="w", padx=2, pady=(4, 2))
        
        # Color and Marker row
        ttk.Label(parent, text="Color:").grid(row=start_row+1, column=0, sticky="w", padx=2, pady=1)
        strip_color_combo = ttk.Combobox(parent, textvariable=self.strip_color_mode_var, 
                                        values=["Black", "Palette", "Single color", "Custom"], width=10, state="readonly")
        strip_color_combo.grid(row=start_row+1, column=1, sticky="w", padx=2, pady=1)
        strip_color_combo.bind('<<ComboboxSelected>>', lambda e: self._update_strip_color_ui())
        
        ttk.Label(parent, text="Mark:").grid(row=start_row+1, column=2, sticky="w", padx=(4,2), pady=1)
        ttk.Combobox(parent, textvariable=self.strip_marker_var, 
                     values=["o", "s", "^", "D", "v", "P", "X", "+", "x", "*", "."], width=3, state="readonly").grid(row=start_row+1, column=3, sticky="w", padx=2, pady=1)
        
        # Size and Alpha row
        ttk.Label(parent, text="Size:").grid(row=start_row+2, column=0, sticky="w", padx=2, pady=1)
        tk.Spinbox(parent, from_=1, to=20, increment=0.5, textvariable=self.strip_size_var, width=5).grid(row=start_row+2, column=1, sticky="w", padx=2, pady=1)
        
        ttk.Label(parent, text="Alpha:").grid(row=start_row+2, column=2, sticky="w", padx=(4,2), pady=1)
        tk.Spinbox(parent, from_=0.05, to=1.0, increment=0.05, textvariable=self.strip_alpha_var, width=4).grid(row=start_row+2, column=3, sticky="w", padx=2, pady=1)
        
        # Jitter and Color Button row
        ttk.Label(parent, text="Jitter:").grid(row=start_row+3, column=0, sticky="w", padx=2, pady=1)
        ttk.Combobox(parent, textvariable=self.strip_jitter_var, 
                     values=["None", "Tight", "Auto", "Wide"], width=10, state="readonly").grid(row=start_row+3, column=1, sticky="w", padx=2, pady=1)
        
        # Special case: choose button needs to be placed correctly
        setattr(parent, 'strip_color_button', ttk.Button(parent, text="Choose", style='Accent.TButton', width=8,
                                           command=self._choose_strip_color))
        
        return strip_color_combo, getattr(parent, 'strip_color_button')

    def update_xy_mean_errorbar_state(self):
        if self.xy_show_mean_var.get():
            self.xy_show_mean_errorbars_check.config(state='normal')
        else:
            self.xy_show_mean_errorbars_var.set(False)
            self.xy_show_mean_errorbars_check.config(state='disabled')
        if hasattr(self, 'xy_spread_entry'):
            state = 'disabled' if self.xy_show_mean_var.get() else 'normal'
            for w in (self.xy_spread_entry, self.xy_spread_label, self.xy_spread_hint):
                w.config(state=state)

    def setup_appearance_tab(self):
        frame = self.appearance_tab
        # --- Size group ---
        size_grp = ttk.LabelFrame(frame, text="Figure Size", padding=6)
        size_grp.pack(fill='x', padx=6, pady=(8,4))
        ttk.Label(size_grp, text="Plot Width (inches):").grid(row=0, column=0, sticky="w", pady=2)
        self.width_entry = ttk.Entry(size_grp, textvariable=self.plot_width_var)
        self.width_entry.grid(row=0, column=1, sticky="ew", padx=2, pady=2)
        ttk.Label(size_grp, text="Plot Height per plot (inches):").grid(row=1, column=0, sticky="w", pady=2)
        self.height_entry = ttk.Entry(size_grp, textvariable=self.plot_height_var)
        self.height_entry.grid(row=1, column=1, sticky="ew", padx=2, pady=2)
        size_grp.columnconfigure(1, weight=1)
        # --- Font/Line group ---
        font_grp = ttk.LabelFrame(frame, text="Font & Line", padding=6)
        font_grp.pack(fill='x', padx=6, pady=4)
        ttk.Label(font_grp, text="Font Size:").grid(row=0, column=0, sticky="w", pady=2)
        self.fontsize_entry = ttk.Entry(font_grp)
        self.fontsize_entry.insert(0, "10")
        self.fontsize_entry.grid(row=0, column=1, sticky="ew", padx=2, pady=2)
        ttk.Label(font_grp, text="Line Width:").grid(row=1, column=0, sticky="w", pady=2)
        self.linewidth_entry = ttk.Entry(font_grp, textvariable=self.linewidth)
        self.linewidth_entry.grid(row=1, column=1, sticky="ew", padx=2, pady=2)
        ttk.Label(font_grp, text="Error Bar Capsize:").grid(row=2, column=0, sticky="w", pady=2)
        self.capsize_dropdown = ttk.Combobox(font_grp, textvariable=self.errorbar_capsize_var, 
                                        values=["Default", "Narrow", "Wide", "Wider", "None"], width=10)
        self.capsize_dropdown.grid(row=2, column=1, sticky="ew", padx=2, pady=2)
        font_grp.columnconfigure(1, weight=1)

        # --- Display Options and Legend in same row ---
        display_legend_row = ttk.Frame(frame)
        display_legend_row.pack(fill='x', padx=6, pady=4)
        
        # Display options group (left side)
        disp_grp = ttk.LabelFrame(display_legend_row, text="Display Options", padding=6)
        disp_grp.pack(side='left', fill='both', expand=True, padx=(0,3))
        self.show_frame_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(disp_grp, text="Show graph frame", variable=self.show_frame_var).pack(anchor="w", pady=1)
        self.show_hgrid_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(disp_grp, text="Show horizontal grid", variable=self.show_hgrid_var).pack(anchor="w", pady=1)
        self.show_vgrid_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(disp_grp, text="Show vertical grid", variable=self.show_vgrid_var).pack(anchor="w", pady=1)
        
        # Preview DPI setting
        dpi_frame = ttk.Frame(disp_grp)
        dpi_frame.pack(anchor="w", pady=1, fill='x')
        ttk.Label(dpi_frame, text="Preview DPI:").pack(side="left")
        # DPI controls pixel size of preview (higher = larger preview, same layout)
        tk.Spinbox(dpi_frame, from_=50, to=300, increment=25, 
                  textvariable=self.preview_dpi, width=5).pack(side="left", padx=4)
        ttk.Label(dpi_frame, text="dpi").pack(side="left")
        
        # Legend settings group (right side)
        legend_grp = ttk.LabelFrame(display_legend_row, text="Legend", padding=6)
        legend_grp.pack(side='left', fill='both', expand=True, padx=(3,0))
        
        # Show/hide legend
        ttk.Checkbutton(legend_grp, text="Show legend", variable=self.legend_visible_var).pack(anchor="w", pady=1)
        
        # Legend position
        pos_frame = ttk.Frame(legend_grp)
        pos_frame.pack(anchor="w", pady=1, fill='x')
        ttk.Label(pos_frame, text="Position:").pack(side="left")
        legend_positions = ["best", "upper right", "upper left", "lower left", "lower right", 
                           "right", "center left", "center right", "lower center", "upper center", 
                           "center", "outside right", "outside top"]
        ttk.Combobox(pos_frame, textvariable=self.legend_position_var, 
                    values=legend_positions, width=12, state="readonly").pack(side="left", padx=4)
        
        # Legend columns
        col_frame = ttk.Frame(legend_grp)
        col_frame.pack(anchor="w", pady=1, fill='x')
        ttk.Label(col_frame, text="Columns:").pack(side="left")
        tk.Spinbox(col_frame, from_=0, to=10, increment=1, 
                  textvariable=self.legend_ncol_var, width=5).pack(side="left", padx=4)
        ttk.Label(col_frame, text="(0 = auto)").pack(side="left")
        
        # Note: Swap axes setting moved to Axis tab

    def setup_axis_tab(self):
        # --- Scrollable wrapper for laptop compatibility ---
        outer = ttk.Frame(self.axis_tab)
        outer.pack(fill='both', expand=True)

        canvas = tk.Canvas(outer, highlightthickness=0)
        vsb = ttk.Scrollbar(outer, orient='vertical', command=canvas.yview)
        canvas.configure(yscrollcommand=vsb.set)

        vsb.pack(side='right', fill='y')
        canvas.pack(side='left', fill='both', expand=True)

        frame = ttk.Frame(canvas)
        canvas_window = canvas.create_window((0, 0), window=frame, anchor='nw')

        def _on_frame_configure(_event=None):
            canvas.configure(scrollregion=canvas.bbox('all'))
        frame.bind('<Configure>', _on_frame_configure)

        def _on_canvas_configure(_event=None):
            canvas.itemconfig(canvas_window, width=_event.width)
        canvas.bind('<Configure>', _on_canvas_configure)

        def _on_mousewheel(event):
            canvas.yview_scroll(int(-1 * (event.delta / 120)), 'units')
        canvas.bind_all('<MouseWheel>', _on_mousewheel)
        canvas.bind('<Enter>', lambda e: canvas.bind_all('<MouseWheel>', _on_mousewheel))
        canvas.bind('<Leave>', lambda e: canvas.unbind_all('<MouseWheel>'))

        # --- Combined X/Y Labels frame ---
        labels_frame = ttk.Frame(frame)
        labels_frame.pack(fill='x', padx=4, pady=1)
        
        # X-axis label row with grid layout for alignment
        xlabel_frame = ttk.Frame(labels_frame)
        xlabel_frame.pack(fill='x', padx=0, pady=1)
        xlabel_frame.columnconfigure(1, weight=1)
        ttk.Label(xlabel_frame, text="X-axis Label:", width=14, anchor="w").grid(row=0, column=0, padx=2)
        self.xlabel_entry = ttk.Entry(xlabel_frame)
        self.xlabel_entry.grid(row=0, column=1, sticky="ew", padx=2)
        ttk.Button(xlabel_frame, text="Format", command=lambda: self.open_label_formatter('x')).grid(row=0, column=2, padx=2)
        
        # Y-axis label row (just below X)
        ylabel_frame = tk.Frame(labels_frame)
        ylabel_frame.pack(fill='x', padx=0, pady=1)
        ylabel_frame.columnconfigure(1, weight=1)
        ttk.Label(ylabel_frame, text="Y-axis Label:", width=14, anchor="w").grid(row=0, column=0, padx=2)
        self.ylabel_entry = ttk.Entry(ylabel_frame)
        self.ylabel_entry.grid(row=0, column=1, sticky="ew", padx=2)
        ttk.Button(ylabel_frame, text="Format", command=lambda: self.open_label_formatter('y')).grid(row=0, column=2, padx=2)
        
        # --- Label orientation (horizontal layout) ---
        orient_frame = tk.Frame(frame)
        orient_frame.pack(fill='x', padx=4, pady=1)
        ttk.Label(orient_frame, text="X-axis Label Orientation:").pack(side="left")
        self.label_orientation = tk.StringVar(value="vertical")
        ttk.Radiobutton(orient_frame, text="Vertical", variable=self.label_orientation, 
                      value="vertical").pack(side="left", padx=5)
        ttk.Radiobutton(orient_frame, text="Horizontal", variable=self.label_orientation, 
                       value="horizontal").pack(side="left", padx=5)
        ttk.Radiobutton(orient_frame, text="Angled", variable=self.label_orientation, 
                      value="angled").pack(side="left", padx=5)
        
        # --- Axis swap option ---
        swap_frame = tk.Frame(frame)
        swap_frame.pack(fill='x', padx=4, pady=(10, 1))
        self.swap_axes_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(swap_frame, text="Swap X and Y axes", variable=self.swap_axes_var).pack(anchor="w", pady=2)
        
        # --- X-Axis settings (more compact with grid layout) ---
        xaxis_grp = ttk.LabelFrame(frame, text="X-Axis Settings", padding=4)
        xaxis_grp.pack(fill='x', padx=4, pady=1)
        
        # Use grid layout for better alignment
        xaxis_grid = tk.Frame(xaxis_grp)
        xaxis_grid.pack(fill='x', padx=2, pady=1)
        
        # Configure columns for alignment - fixed label widths
        xaxis_grid.columnconfigure(1, weight=0) # Min Entry
        xaxis_grid.columnconfigure(3, weight=0) # Max Entry
        
        # Row 1: Min/Max values
        tk.Label(xaxis_grid, text="Minimum:", width=12, anchor="w").grid(row=0, column=0, sticky="w", pady=2)
        self.xmin_entry = ttk.Entry(xaxis_grid, width=9)
        self.xmin_entry.grid(row=0, column=1, sticky="w", pady=2)
        tk.Label(xaxis_grid, text="Maximum:", width=12, anchor="w").grid(row=0, column=2, sticky="w", padx=(10,0), pady=2)
        self.xmax_entry = ttk.Entry(xaxis_grid, width=9)
        self.xmax_entry.grid(row=0, column=3, sticky="w", pady=2)
        
        # Row 2: Tick settings
        tk.Label(xaxis_grid, text="Major Interval:", width=12, anchor="w").grid(row=1, column=0, sticky="w", pady=2)
        self.xinterval_entry = ttk.Entry(xaxis_grid, width=9)
        self.xinterval_entry.grid(row=1, column=1, sticky="w", pady=2)
        tk.Label(xaxis_grid, text="Minor/Major:", width=12, anchor="w").grid(row=1, column=2, sticky="w", padx=(10,0), pady=2)
        self.xminor_ticks_entry = ttk.Entry(xaxis_grid, width=9)
        self.xminor_ticks_entry.grid(row=1, column=3, sticky="w", pady=2)
        
        # Row 3: Log options
        self.xlogscale_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(xaxis_grid, text="Logarithmic X-axis", variable=self.xlogscale_var, 
                      command=self.update_xlog_options).grid(row=2, column=0, columnspan=2, sticky="w", pady=2)
        tk.Label(xaxis_grid, text="Base:", width=6, anchor="e").grid(row=2, column=2, sticky="e", pady=2)
        self.xlog_base_var = tk.StringVar(value="10")
        self.xlog_base_dropdown = ttk.Combobox(xaxis_grid, textvariable=self.xlog_base_var, 
                                          values=["10", "2"], state="disabled", width=5)
        self.xlog_base_dropdown.grid(row=2, column=3, sticky="w", pady=2)
        
        # --- Y-Axis settings with grid layout ---
        yaxis_grp = ttk.LabelFrame(frame, text="Y-Axis Settings", padding=4)
        yaxis_grp.pack(fill='x', padx=4, pady=1)
        
        # Use grid layout for better alignment
        yaxis_grid = tk.Frame(yaxis_grp)
        yaxis_grid.pack(fill='x', padx=2, pady=1)
        
        # Configure columns for alignment - fixed label widths
        yaxis_grid.columnconfigure(1, weight=0) # Min Entry
        yaxis_grid.columnconfigure(3, weight=0) # Max Entry
        
        # Row 1: Min/Max values
        tk.Label(yaxis_grid, text="Minimum:", width=12, anchor="w").grid(row=0, column=0, sticky="w", pady=2)
        self.ymin_entry = ttk.Entry(yaxis_grid, width=9)
        self.ymin_entry.grid(row=0, column=1, sticky="w", pady=2)
        tk.Label(yaxis_grid, text="Maximum:", width=12, anchor="w").grid(row=0, column=2, sticky="w", padx=(10,0), pady=2)
        self.ymax_entry = ttk.Entry(yaxis_grid, width=9)
        self.ymax_entry.grid(row=0, column=3, sticky="w", pady=2)
        
        # Row 2: Tick settings
        tk.Label(yaxis_grid, text="Major Interval:", width=12, anchor="w").grid(row=1, column=0, sticky="w", pady=2)
        self.yinterval_entry = ttk.Entry(yaxis_grid, width=9)
        self.yinterval_entry.grid(row=1, column=1, sticky="w", pady=2)
        tk.Label(yaxis_grid, text="Minor/Major:", width=12, anchor="w").grid(row=1, column=2, sticky="w", padx=(10,0), pady=2)
        self.minor_ticks_entry = ttk.Entry(yaxis_grid, width=9)
        self.minor_ticks_entry.grid(row=1, column=3, sticky="w", pady=2)
        
        # Row 3: Log options
        self.logscale_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(yaxis_grid, text="Logarithmic Y-axis", variable=self.logscale_var, 
                      command=self.update_ylog_options).grid(row=2, column=0, columnspan=2, sticky="w", pady=2)
        tk.Label(yaxis_grid, text="Base:", width=6, anchor="e").grid(row=2, column=2, sticky="e", pady=2)
        self.ylog_base_var = tk.StringVar(value="10")
        self.ylog_base_dropdown = ttk.Combobox(yaxis_grid, textvariable=self.ylog_base_var, 
                                          values=["10", "2"], state="disabled", width=5)
        self.ylog_base_dropdown.grid(row=2, column=3, sticky="w", pady=2)

        if not hasattr(self, 'custom_x_marks_var'):
            self.custom_x_marks_var = tk.StringVar(value="")
        if not hasattr(self, 'custom_y_marks_var'):
            self.custom_y_marks_var = tk.StringVar(value="")

        custom_row = ttk.Frame(frame)
        custom_row.pack(fill='x', padx=4, pady=(6, 1))
        ttk.Label(custom_row, text="Custom marks:", width=14, anchor='w').pack(side='left')
        ttk.Button(custom_row, text="Edit…", command=self.open_custom_marks_editor, width=10).pack(side='left')

        # --- Y-Axis Break settings ---
        ybreak_grp = ttk.LabelFrame(frame, text="Y-Axis Break", padding=4)
        ybreak_grp.pack(fill='x', padx=4, pady=4)
        
        # Enable axis break checkbox
        self.yaxis_break_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(ybreak_grp, text="Enable Y-axis break", variable=self.yaxis_break_var,
                       command=self.update_ybreak_options).pack(anchor="w", pady=2)
        
        # Break range settings with grid layout
        ybreak_grid = tk.Frame(ybreak_grp)
        ybreak_grid.pack(fill='x', padx=2, pady=1)
        
        tk.Label(ybreak_grid, text="Break from:", width=12, anchor="w").grid(row=0, column=0, sticky="w", pady=2)
        self.ybreak_min_entry = ttk.Entry(ybreak_grid, width=10, state="disabled")
        self.ybreak_min_entry.grid(row=0, column=1, sticky="w", pady=2)
        tk.Label(ybreak_grid, text="to:", width=4, anchor="w").grid(row=0, column=2, sticky="w", padx=(10,0), pady=2)
        self.ybreak_max_entry = ttk.Entry(ybreak_grid, width=10, state="disabled")
        self.ybreak_max_entry.grid(row=0, column=3, sticky="w", pady=2)
        
        # Height ratio for upper/lower sections
        tk.Label(ybreak_grid, text="Upper ratio:", width=12, anchor="w").grid(row=1, column=0, sticky="w", pady=2)
        self.ybreak_ratio_var = tk.DoubleVar(value=0.5)
        self.ybreak_ratio_entry = ttk.Entry(ybreak_grid, width=10, state="disabled")
        self.ybreak_ratio_entry.grid(row=1, column=1, sticky="w", pady=2)
        self.ybreak_ratio_entry.insert(0, "0.5")
        tk.Label(ybreak_grid, text="(0.1-0.9)", width=10, anchor="w").grid(row=1, column=2, columnspan=2, sticky="w", padx=(10,0), pady=2)

        tk.Label(ybreak_grid, text="Gap:", width=12, anchor="w").grid(row=2, column=0, sticky="w", pady=2)
        self.ybreak_gap_entry = ttk.Entry(ybreak_grid, width=10, state="disabled")
        self.ybreak_gap_entry.grid(row=2, column=1, sticky="w", pady=2)
        self.ybreak_gap_entry.insert(0, "0.07")
        tk.Label(ybreak_grid, text="(0-0.3)", width=10, anchor="w").grid(row=2, column=2, columnspan=2, sticky="w", padx=(10,0), pady=2)

        tk.Label(ybreak_grid, text="Marker style:", width=12, anchor="w").grid(row=3, column=0, sticky="w", pady=2)
        self.ybreak_marker_style_dropdown = ttk.Combobox(
            ybreak_grid,
            textvariable=self.ybreak_marker_style_var,
            values=["Diagonal", "Connected"],
            state="disabled",
            width=10
        )
        self.ybreak_marker_style_dropdown.grid(row=3, column=1, sticky="w", pady=2)

        try:
            def _on_ybreak_marker_style_selected(_event=None):
                if hasattr(self, 'ybreak_marker_style_user_set_var'):
                    self.ybreak_marker_style_user_set_var.set(True)
            self.ybreak_marker_style_dropdown.bind('<<ComboboxSelected>>', _on_ybreak_marker_style_selected)
        except Exception:
            pass

        # --- Collapsible sections helper ---
        def make_collapsible(parent, title, content_builder):
            """Create a collapsible LabelFrame with a toggle button.

            Returns (content_frame) so the caller can populate it.
            """
            grp = ttk.LabelFrame(parent, text=title, padding=4)
            grp.pack(fill='x', padx=4, pady=2)

            header = ttk.Frame(grp)
            header.pack(fill='x')

            toggle_var = tk.BooleanVar(value=False)
            arrow = ttk.Label(header, text='\u25b6', width=2)
            arrow.pack(side='left')
            ttk.Label(header, text='Show / hide').pack(side='left', padx=(2, 0))

            content = ttk.Frame(grp)
            # Content is packed only when expanded

            def toggle(*_):
                if toggle_var.get():
                    toggle_var.set(False)
                    content.pack_forget()
                    arrow.config(text='\u25b6')
                else:
                    toggle_var.set(True)
                    content.pack(fill='x', padx=2, pady=(4, 2))
                    arrow.config(text='\u25bc')

            header.bind('<Button-1>', toggle)
            for child in header.winfo_children():
                child.bind('<Button-1>', toggle)

            content_builder(content)
            return grp

        # --- Custom Y-Band (collapsible) ---
        def build_yband(content):
            ttk.Checkbutton(content, text="Show Y band", variable=self.yband_enable_var).pack(anchor="w", pady=2)
            yband_grid = ttk.Frame(content)
            yband_grid.pack(fill='x', padx=2, pady=2)
            ttk.Label(yband_grid, text="Min:").pack(side="left")
            ttk.Entry(yband_grid, textvariable=self.yband_min_var, width=8).pack(side="left", padx=(2, 0))
            ttk.Label(yband_grid, text="Max:").pack(side="left", padx=(6, 0))
            ttk.Entry(yband_grid, textvariable=self.yband_max_var, width=8).pack(side="left", padx=(2, 0))
            ttk.Label(yband_grid, text="Alpha:").pack(side="left", padx=(6, 0))
            ttk.Entry(yband_grid, textvariable=self.yband_alpha_var, width=4).pack(side="left", padx=(2, 0))
            ttk.Label(yband_grid, text="Color:").pack(side="left", padx=(6, 0))
            ttk.Entry(yband_grid, textvariable=self.yband_color_var, width=8).pack(side="left", padx=(2, 0))
        make_collapsible(frame, "Custom Y Band", build_yband)

        # --- Custom X-Band (collapsible) ---
        def build_xband(content):
            ttk.Checkbutton(content, text="Show X band", variable=self.xband_enable_var).pack(anchor="w", pady=2)
            xband_grid = ttk.Frame(content)
            xband_grid.pack(fill='x', padx=2, pady=2)
            ttk.Label(xband_grid, text="Min:").pack(side="left")
            ttk.Entry(xband_grid, textvariable=self.xband_min_var, width=8).pack(side="left", padx=(2, 0))
            ttk.Label(xband_grid, text="Max:").pack(side="left", padx=(6, 0))
            ttk.Entry(xband_grid, textvariable=self.xband_max_var, width=8).pack(side="left", padx=(2, 0))
            ttk.Label(xband_grid, text="Alpha:").pack(side="left", padx=(6, 0))
            ttk.Entry(xband_grid, textvariable=self.xband_alpha_var, width=4).pack(side="left", padx=(2, 0))
            ttk.Label(xband_grid, text="Color:").pack(side="left", padx=(6, 0))
            ttk.Entry(xband_grid, textvariable=self.xband_color_var, width=8).pack(side="left", padx=(2, 0))
        make_collapsible(frame, "Custom X Band", build_xband)

        # --- Tolerance band settings (collapsible) ---
        def build_tol(content):
            ttk.Checkbutton(content, text="Show tolerance band", variable=self.xy_tolerance_band_var).pack(anchor="w", pady=2)

            tol_mode_frame = ttk.Frame(content)
            tol_mode_frame.pack(fill='x', padx=2, pady=2)
            ttk.Label(tol_mode_frame, text="Mode:").pack(side="left")
            ttk.Radiobutton(tol_mode_frame, text="Mean ±%", variable=self.xy_tolerance_mode_var, value="mean",
                            command=self._update_tol_mode_state).pack(side="left", padx=(4, 0))
            ttk.Radiobutton(tol_mode_frame, text="Mean ±val", variable=self.xy_tolerance_mode_var, value="fixed",
                            command=self._update_tol_mode_state).pack(side="left", padx=(4, 0))

            tol_mean_frame = ttk.Frame(content)
            tol_mean_frame.pack(fill='x', padx=2, pady=2)
            ttk.Label(tol_mean_frame, text="±%:").pack(side="left")
            ttk.Entry(tol_mean_frame, textvariable=self.xy_tolerance_value_var, width=5).pack(side="left", padx=(2, 0))
            ttk.Label(tol_mean_frame, text="±val:").pack(side="left", padx=(6, 0))
            self.tol_fixed_value_entry = ttk.Entry(tol_mean_frame, textvariable=self.xy_tolerance_fixed_value_var, width=5, state="disabled")
            self.tol_fixed_value_entry.pack(side="left", padx=(2, 0))
            ttk.Label(tol_mean_frame, text="x from:").pack(side="left", padx=(6, 0))
            ttk.Entry(tol_mean_frame, textvariable=self.xy_tolerance_xmin_var, width=6).pack(side="left", padx=(1, 0))
            ttk.Label(tol_mean_frame, text="to:").pack(side="left", padx=(2, 0))
            ttk.Entry(tol_mean_frame, textvariable=self.xy_tolerance_xmax_var, width=6).pack(side="left", padx=(1, 0))

            tol_opt_frame = ttk.Frame(content)
            tol_opt_frame.pack(fill='x', padx=2, pady=2)
            ttk.Checkbutton(tol_opt_frame, text="Mean line", variable=self.xy_tolerance_show_mean_line_var).pack(side="left")
            ttk.Checkbutton(tol_opt_frame, text="Mean text", variable=self.xy_tolerance_show_mean_text_var).pack(side="left", padx=(8, 0))
        make_collapsible(frame, "Tolerance Band", build_tol)

    def _update_tol_mode_state(self):
        """Enable/disable tolerance mode-specific entry fields."""
        mode = self.xy_tolerance_mode_var.get()
        if mode == 'fixed':
            self.tol_fixed_value_entry.config(state="normal")
        else:
            self.tol_fixed_value_entry.config(state="disabled")

    def update_ybreak_options(self):
        """Enable or disable Y-axis break options based on checkbox state"""
        if self.yaxis_break_var.get():
            self.ybreak_min_entry.config(state="normal")
            self.ybreak_max_entry.config(state="normal")
            self.ybreak_ratio_entry.config(state="normal")
            if hasattr(self, 'ybreak_gap_entry'):
                self.ybreak_gap_entry.config(state="normal")
            if hasattr(self, 'ybreak_marker_style_dropdown'):
                self.ybreak_marker_style_dropdown.config(state="readonly")
        else:
            self.ybreak_min_entry.config(state="disabled")
            self.ybreak_max_entry.config(state="disabled")
            self.ybreak_ratio_entry.config(state="disabled")
            if hasattr(self, 'ybreak_gap_entry'):
                self.ybreak_gap_entry.config(state="disabled")
            if hasattr(self, 'ybreak_marker_style_dropdown'):
                self.ybreak_marker_style_dropdown.config(state="disabled")

    def update_xlog_options(self):
        """Enable or disable X-axis log options based on checkbox state"""
        if self.xlogscale_var.get():
            self.xlog_base_dropdown.config(state="readonly")
        else:
            self.xlog_base_dropdown.config(state="disabled")
    
    def update_ylog_options(self):
        """Enable or disable Y-axis log options based on checkbox state"""
        if self.logscale_var.get():
            self.ylog_base_dropdown.config(state="readonly")
        else:
            self.ylog_base_dropdown.config(state="disabled")
    
    def _update_secondary_yaxis_ui(self):
        """Enable or disable secondary Y-axis controls based on checkbox state."""
        enabled = self.use_secondary_yaxis_var.get()
        state = "normal" if enabled else "disabled"
        self.secondary_y_listbox.config(state=state)
        self.secondary_ylabel_entry.config(state=state)
        self.secondary_ylabel_format_btn.config(state=state)
        self.secondary_ymin_entry.config(state=state)
        self.secondary_ymax_entry.config(state=state)
        self.secondary_yinterval_entry.config(state=state)
        self.secondary_yminor_entry.config(state=state)
        self.secondary_ylog_check.config(state=state)
        combo_state = "readonly" if enabled else "disabled"
        self.secondary_marker_mode_dropdown.config(state=combo_state)
        self.secondary_marker_symbol_dropdown.config(state=combo_state)
        self.secondary_marker_size_entry.config(state=state)
        if enabled:
            self._update_secondary_ylog_options()
            self._refresh_secondary_y_listbox()
        else:
            self.secondary_ylog_base_dropdown.config(state="disabled")

    def _update_secondary_ylog_options(self):
        """Enable or disable secondary Y-axis log base dropdown."""
        if self.secondary_ylog_var.get() and self.use_secondary_yaxis_var.get():
            self.secondary_ylog_base_dropdown.config(state="readonly")
        else:
            self.secondary_ylog_base_dropdown.config(state="disabled")

    def _refresh_secondary_y_listbox(self):
        """Populate the secondary Y listbox with hue groups.

        In overlay mode (multiple Y columns) the items are the Y column names.
        With a group column the items are the unique group values from the data.
        """
        self.secondary_y_listbox.delete(0, tk.END)
        value_cols = [col for var, col in self.value_vars if var.get()]
        x_col = self.xaxis_var.get()
        value_cols = [c for c in value_cols if c != x_col]

        group_col = self.group_var.get() if hasattr(self, 'group_var') else ''
        if not group_col or group_col.strip() == '' or group_col == 'None':
            group_col = None
        # Overlay mode is determined by having multiple Y columns selected
        is_overlay = len(value_cols) > 1

        items = []
        if is_overlay:
            # Overlay mode: list Y column names
            items = list(value_cols)
        elif group_col and hasattr(self, 'df') and self.df is not None and group_col in self.df.columns:
            # Grouped data: list unique group values
            items = [str(v) for v in self.df[group_col].dropna().unique()]

        saved = set(s.strip() for s in self.secondary_y_cols_var.get().split(",") if s.strip())
        for item in items:
            self.secondary_y_listbox.insert(tk.END, item)
        # Restore selection
        for i, item in enumerate(items):
            if item in saved:
                self.secondary_y_listbox.selection_set(i)

    def _on_secondary_y_listbox_select(self, event=None):
        """Update the secondary_y_cols_var when listbox selection changes."""
        sel = self.secondary_y_listbox.curselection()
        cols = [self.secondary_y_listbox.get(i) for i in sel]
        self.secondary_y_cols_var.set(",".join(cols))

    def _get_secondary_y_cols(self):
        """Return a set of column names assigned to the secondary Y axis."""
        raw = self.secondary_y_cols_var.get()
        return set(s.strip() for s in raw.split(",") if s.strip())

    def setup_xy_fitting_tab(self):
        frame = self.xy_fitting_tab
        
        # Enable fitting checkbox
        fit_enable_frame = tk.Frame(frame)
        fit_enable_frame.pack(fill='x', padx=6, pady=(8,4))
        
        # Set up a function to handle enabling/disabling fitting
        def toggle_fitting():
            if self.use_fitting_var.get():
                self.debug("Fitting enabled, setting plot type to XY")
                self.plot_kind_var.set("xy")
            else:
                self.debug("Fitting disabled")

        self.use_fitting_cb = ttk.Checkbutton(fit_enable_frame, text="Enable Model Fitting", 
                                             variable=self.use_fitting_var, 
                                             command=toggle_fitting)
        self.use_fitting_cb.pack(anchor="w", pady=2)
        
        # Model selection group
        model_grp = ttk.LabelFrame(frame, text="Model Selection", padding=6)
        model_grp.pack(fill='x', padx=6, pady=4)
        
        # Model dropdown
        tk.Label(model_grp, text="Fitting Model:").grid(row=0, column=0, sticky="w", pady=2)
        self.model_dropdown = ttk.Combobox(model_grp, textvariable=self.fitting_model_var, 
                                           values=sorted(list(self.fitting_models.keys())), width=25, state="readonly")
        self.model_dropdown.grid(row=0, column=1, sticky="ew", padx=2, pady=2)
        self.model_dropdown.bind('<<ComboboxSelected>>', self.update_model_parameters)
        
        # Band options (Prism: confidence or prediction band at a chosen level)
        tk.Label(model_grp, text="Band:").grid(row=1, column=0, sticky="w", pady=2)
        band_frame = tk.Frame(model_grp)
        band_frame.grid(row=1, column=1, sticky="ew", padx=2, pady=2)
        self.ci_dropdown = ttk.Combobox(band_frame, textvariable=self.fitting_ci_var,
                                        values=fitting.BAND_OPTIONS, width=17, state="readonly")
        self.ci_dropdown.pack(side=tk.LEFT, fill='x', expand=True)
        self.level_dropdown = ttk.Combobox(band_frame, textvariable=self.fitting_level_var,
                                           values=fitting.LEVEL_OPTIONS, width=5, state="readonly")
        self.level_dropdown.pack(side=tk.LEFT, padx=(4, 0))
        band_hint = ttk.Label(model_grp, foreground="gray")
        band_hint.grid(row=2, column=1, sticky="w", padx=2)
        def update_band_hint(*_):
            band_hint.configure(text=fitting.BAND_HINTS.get(self.fitting_ci_var.get(), ""))
        self.fitting_ci_var.trace_add('write', update_band_hint)
        update_band_hint()
        
        # Color options for fit lines and bands
        tk.Label(model_grp, text="Appearance:").grid(row=3, column=0, sticky="w", pady=2)
        fit_color_frame = tk.Frame(model_grp)
        fit_color_frame.grid(row=3, column=1, sticky="ew", padx=2, pady=2)
        
        # Option to use black lines
        self.fit_black_lines_cb = ttk.Checkbutton(fit_color_frame, text="Black Lines", 
                                               variable=self.fitting_use_black_lines_var)
        self.fit_black_lines_cb.pack(side=tk.LEFT, padx=2)
        
        # Option to use black bands for confidence intervals
        self.fit_black_bands_cb = ttk.Checkbutton(fit_color_frame, text="Black Bands", 
                                               variable=self.fitting_use_black_bands_var)
        self.fit_black_bands_cb.pack(side=tk.LEFT, padx=2)
        
        # Option to match group colors
        self.fit_group_cb = ttk.Checkbutton(fit_color_frame, text="Match Groups", 
                                          variable=self.fitting_use_group_colors_var)
        self.fit_group_cb.pack(side=tk.LEFT, padx=2)
        
        # Button to manage models
        manage_models_btn = ttk.Button(model_grp, text="Manage Models", command=self.manage_fitting_models)
        manage_models_btn.grid(row=4, column=0, columnspan=2, sticky="ew", padx=2, pady=6)
        
        # Parameters group
        self.params_grp = ttk.LabelFrame(frame, text="Model Parameters", padding=6)
        self.params_grp.pack(fill='x', padx=6, pady=4)
        
        # Description display group
        description_grp = ttk.LabelFrame(frame, text="Model Description", padding=6)
        description_grp.pack(fill='x', padx=6, pady=4)
        
        description_frame = tk.Frame(description_grp)
        description_frame.pack(fill='both', expand=True, padx=2, pady=2)
        
        self.description_text = tk.Text(description_frame, height=3, width=40, wrap=tk.WORD)
        description_scrollbar = ttk.Scrollbar(description_frame, command=self.description_text.yview)
        self.description_text.config(yscrollcommand=description_scrollbar.set)
        
        self.description_text.pack(side=tk.LEFT, fill='both', expand=True)
        description_scrollbar.pack(side=tk.RIGHT, fill='y')
        
        # Formula display group
        formula_grp = ttk.LabelFrame(frame, text="Model Formula", padding=6)
        formula_grp.pack(fill='x', padx=6, pady=4)
        
        # Formula display with scrollbar
        formula_frame = tk.Frame(formula_grp)
        formula_frame.pack(fill='both', expand=True, padx=2, pady=2)
        
        self.formula_text = tk.Text(formula_frame, height=2, width=40, wrap=tk.WORD)
        formula_scrollbar = ttk.Scrollbar(formula_frame, command=self.formula_text.yview)
        self.formula_text.config(yscrollcommand=formula_scrollbar.set)
        
        self.formula_text.pack(side=tk.LEFT, fill='both', expand=True)
        formula_scrollbar.pack(side=tk.RIGHT, fill='y')
        
        # Result display group
        result_grp = ttk.LabelFrame(frame, text="Fitting Results", padding=6)
        result_grp.pack(fill='x', padx=6, pady=4)
        
        # Results text with scrollbar
        result_frame = tk.Frame(result_grp)
        result_frame.pack(fill='both', expand=True, padx=2, pady=2)
        
        self.result_text = tk.Text(result_frame, height=8, width=40, wrap=tk.WORD)
        result_scrollbar = ttk.Scrollbar(result_frame, command=self.result_text.yview)
        self.result_text.config(yscrollcommand=result_scrollbar.set)
        
        self.result_text.pack(side=tk.LEFT, fill='both', expand=True)
        result_scrollbar.pack(side=tk.RIGHT, fill='y')
        
        # Initialize parameter fields
        self.param_entries = []
        self.update_model_parameters()
        
    def setup_secondary_y_tab(self):
        frame = self.secondary_y_tab

        # Info label
        ttk.Label(frame, text="Plot selected Y columns or groups on a second Y axis\n(XY overlay mode or grouped data).",
                  wraplength=280, foreground="gray").pack(anchor="w", padx=8, pady=(8, 2))

        # Enable checkbox
        ttk.Checkbutton(frame, text="Enable secondary Y axis",
                        variable=self.use_secondary_yaxis_var,
                        command=self._update_secondary_yaxis_ui).pack(anchor="w", padx=8, pady=(4, 2))

        # Column assignment listbox
        col_grp = ttk.LabelFrame(frame, text="Columns on Secondary Axis", padding=6)
        col_grp.pack(fill='x', padx=6, pady=(4, 4))
        self.secondary_y_listbox = tk.Listbox(col_grp, height=5, selectmode=tk.MULTIPLE,
                                               exportselection=False, state="disabled")
        self.secondary_y_listbox.pack(fill='x', pady=2)
        self.secondary_y_listbox.bind('<<ListboxSelect>>', self._on_secondary_y_listbox_select)

        # Axis styling group
        style_grp = ttk.LabelFrame(frame, text="Axis Settings", padding=6)
        style_grp.pack(fill='x', padx=6, pady=4)

        sec_grid = tk.Frame(style_grp)
        sec_grid.pack(fill='x')
        sec_grid.columnconfigure(1, weight=1)

        # Label row with Format button
        tk.Label(sec_grid, text="Label:", anchor="w").grid(row=0, column=0, sticky="w", pady=2)
        self.secondary_ylabel_entry = ttk.Entry(sec_grid, width=22, state="disabled")
        self.secondary_ylabel_entry.grid(row=0, column=1, sticky="ew", pady=2, padx=(4, 2))
        self.secondary_ylabel_format_btn = ttk.Button(sec_grid, text="Format",
                                                       command=lambda: self.open_label_formatter('y2'),
                                                       state="disabled")
        self.secondary_ylabel_format_btn.grid(row=0, column=2, sticky="w", pady=2)

        # Min / Max
        min_max_row = tk.Frame(style_grp)
        min_max_row.pack(fill='x')
        tk.Label(min_max_row, text="Minimum:", anchor="w").grid(row=0, column=0, sticky="w", pady=2)
        self.secondary_ymin_entry = ttk.Entry(min_max_row, width=10, state="disabled")
        self.secondary_ymin_entry.grid(row=0, column=1, sticky="w", pady=2, padx=(4, 0))
        tk.Label(min_max_row, text="Maximum:", anchor="w").grid(row=0, column=2, sticky="w", padx=(10, 0), pady=2)
        self.secondary_ymax_entry = ttk.Entry(min_max_row, width=10, state="disabled")
        self.secondary_ymax_entry.grid(row=0, column=3, sticky="w", pady=2)

        # Tick interval / minor ticks
        tk.Label(min_max_row, text="Major Interval:", anchor="w").grid(row=1, column=0, sticky="w", pady=2)
        self.secondary_yinterval_entry = ttk.Entry(min_max_row, width=10, state="disabled")
        self.secondary_yinterval_entry.grid(row=1, column=1, sticky="w", pady=2, padx=(4, 0))
        tk.Label(min_max_row, text="Minor/Major:", anchor="w").grid(row=1, column=2, sticky="w", padx=(10, 0), pady=2)
        self.secondary_yminor_entry = ttk.Entry(min_max_row, width=10, state="disabled")
        self.secondary_yminor_entry.grid(row=1, column=3, sticky="w", pady=2)

        # Log scale
        log_row = ttk.Frame(style_grp)
        log_row.pack(fill='x', pady=(4, 0))
        self.secondary_ylog_check = ttk.Checkbutton(log_row, text="Logarithmic",
                                                     variable=self.secondary_ylog_var,
                                                     command=self._update_secondary_ylog_options,
                                                     state="disabled")
        self.secondary_ylog_check.pack(side='left')
        tk.Label(log_row, text="  Base:").pack(side='left')
        self.secondary_ylog_base_dropdown = ttk.Combobox(log_row, textvariable=self.secondary_ylog_base_var,
                                                          values=["10", "2"], state="disabled", width=5)
        self.secondary_ylog_base_dropdown.pack(side='left', padx=4)

        # Marker options group
        marker_grp = ttk.LabelFrame(frame, text="Marker Options", padding=6)
        marker_grp.pack(fill='x', padx=6, pady=4)

        mk_grid = tk.Frame(marker_grp)
        mk_grid.pack(fill='x')
        mk_grid.columnconfigure(1, weight=1)

        tk.Label(mk_grid, text="Marker mode:", anchor="w").grid(row=0, column=0, sticky="w", pady=2)
        self.secondary_marker_mode_dropdown = ttk.Combobox(
            mk_grid, textvariable=self.secondary_marker_mode_var,
            values=["Same as primary", "Single", "Varied"], state="disabled", width=16)
        self.secondary_marker_mode_dropdown.grid(row=0, column=1, sticky="w", padx=(4, 0), pady=2)

        tk.Label(mk_grid, text="Marker symbol:", anchor="w").grid(row=1, column=0, sticky="w", pady=2)
        self.secondary_marker_symbol_dropdown = ttk.Combobox(
            mk_grid, textvariable=self.secondary_marker_symbol_var,
            values=["o", "s", "^", "D", "v", "P", "X", "p", "*", "+", "x"],
            state="disabled", width=5)
        self.secondary_marker_symbol_dropdown.grid(row=1, column=1, sticky="w", padx=(4, 0), pady=2)

        ttk.Label(mk_grid, text="(used when mode is 'Single')", foreground="gray").grid(
            row=1, column=2, sticky="w", padx=(6, 0), pady=2)

        tk.Label(mk_grid, text="Marker size:", anchor="w").grid(row=2, column=0, sticky="w", pady=2)
        self.secondary_marker_size_entry = ttk.Entry(
            mk_grid, textvariable=self.secondary_marker_size_var,
            state="disabled", width=8)
        self.secondary_marker_size_entry.grid(row=2, column=1, sticky="w", padx=(4, 0), pady=2)
        ttk.Label(mk_grid, text="(empty = same as primary)", foreground="gray").grid(
            row=2, column=2, sticky="w", padx=(6, 0), pady=2)

        # Color mode group
        color_grp = ttk.LabelFrame(frame, text="Axis Coloring", padding=6)
        color_grp.pack(fill='x', padx=6, pady=4)

        ttk.Radiobutton(color_grp, text="Color spine, ticks and label",
                        variable=self.secondary_yaxis_color_var, value="all").pack(anchor="w", pady=1)
        ttk.Radiobutton(color_grp, text="Color label only (black spine & ticks)",
                        variable=self.secondary_yaxis_color_var, value="label_only").pack(anchor="w", pady=1)
        ttk.Radiobutton(color_grp, text="No coloring (all black)",
                        variable=self.secondary_yaxis_color_var, value="none").pack(anchor="w", pady=1)

    def update_model_parameters(self, event=None):
        """Update parameter entry fields based on selected model"""
        # Clear existing parameter entries
        for widget in self.params_grp.winfo_children():
            widget.destroy()
        self.param_entries = []
        
        # Get selected model parameters
        model_name = self.fitting_model_var.get()
        model_info = self.fitting_models.get(model_name, {})
        parameters = model_info.get("parameters", [])
        formula = model_info.get("formula", "")
        
        # Update formula display
        self.formula_text.delete(1.0, tk.END)
        self.formula_text.insert(tk.END, formula)
        
        # Update description display
        description = model_info.get("description", "No description available.")
        self.description_text.delete(1.0, tk.END)
        self.description_text.insert(tk.END, description)
        
        # Create parameter rows: name | start or fixed value | Fix
        self.param_fixed_vars = []
        grid = ttk.Frame(self.params_grp)
        grid.pack(fill='x')
        grid.columnconfigure(1, weight=1)
        ttk.Label(grid, text="Parameter").grid(row=0, column=0, sticky="w", padx=2)
        ttk.Label(grid, text="Start / fixed value").grid(row=0, column=1, sticky="w", padx=2)
        ttk.Label(grid, text="Fix").grid(row=0, column=2, padx=2)
        for i, (param_name, default_value) in enumerate(parameters, start=1):
            ttk.Label(grid, text=param_name).grid(row=i, column=0, sticky="w", padx=2, pady=1)
            var = tk.DoubleVar(value=default_value)
            ttk.Entry(grid, textvariable=var, width=12).grid(row=i, column=1, sticky="ew", padx=2, pady=1)
            fixed_var = tk.BooleanVar(value=False)
            ttk.Checkbutton(grid, variable=fixed_var).grid(row=i, column=2, padx=2, pady=1)
            self.param_entries.append((param_name, var))
            self.param_fixed_vars.append(fixed_var)

        ttk.Button(self.params_grp, text="Estimate from data",
                   command=self.estimate_fit_start_values).pack(fill='x', padx=2, pady=(6, 2))
        ttk.Label(self.params_grp, text="Fix = hold at this value (e.g. baseline = control mean)",
                  foreground="gray").pack(anchor='w', padx=2)

    def estimate_fit_start_values(self):
        """Fill the free parameters with starting values computed from the plotted data."""
        if self._last_fit_xy is None:
            messagebox.showinfo("Estimate from data", "Generate an XY plot with fitting enabled first, "
                                                     "then estimate the starting values from its data.")
            return
        x, y = self._last_fit_xy
        model_name = self.fitting_model_var.get()
        values, fixed = self._fit_param_state()
        names = [name for name, _ in self.param_entries]
        estimate, source = fitting.estimate_initial_values(
            model_name, names, x, y, values, self.generate_model_function(model_name), fixed)
        for (name, var), value, is_fixed in zip(self.param_entries, estimate, fixed):
            if not is_fixed:
                var.set(float(f"{value:.6g}"))
        if source == 'search':
            messagebox.showinfo("Estimate from data", "This is a user-defined model, so the starting values "
                                                     "were found by screening random values. Check that they "
                                                     "are plausible.")
    
    def save_project(self):
        """Save the current plot settings to a file"""
        try:
            # Prompt for a filename to save the project to
            file_path = filedialog.asksaveasfilename(
                title="Save Project",
                defaultextension=".explt",
                filetypes=[("ExPlot Project Files", "*.explt"), ("All Files", "*.*")]
            )
            if not file_path:
                return  # User cancelled
                
            # Create a dictionary with all the current settings
            settings = self.get_current_settings()
            
            # Add the XY Fitting settings to the project
            settings['xy_fitting'] = {
                'use_fitting': self.use_fitting_var.get(),
                'fitting_model': self.fitting_model_var.get(),
                'fitting_ci': self.fitting_ci_var.get(),
                'fitting_level': self.fitting_level_var.get(),
                'fitting_models': self.fitting_models,
                'parameters': [(name, var.get()) for name, var in self.param_entries],
                'fixed': [v.get() for v in self.param_fixed_vars]
            }
            
            # Save to JSON file
            with open(file_path, 'w', encoding='utf-8') as f:
                json.dump(settings, f, indent=2)
                
            messagebox.showinfo("Success", f"Project saved to {file_path}")
            
        except Exception as e:
            messagebox.showerror("Error Saving Project", f"An error occurred: {str(e)}")
            
    def get_outline_color(self, color=None):
        """Get the outline color based on the outline_color_var setting."""
        return get_outline_color(self.outline_color_var.get(), color)
    
    def get_current_settings(self):
        """Gather current application settings for saving"""
        settings = {
            'version': self.version,
            'excel_file': self.excel_file,  # Keep as reference only
            'sheet': self.sheet_var.get() if hasattr(self, 'sheet_var') else '',
            'plot_kind': self.plot_kind_var.get(),
            'columns': {
                'x_axis': self.xaxis_var.get() if hasattr(self, 'xaxis_var') else '',
                'group': self.group_var.get() if hasattr(self, 'group_var') else '',
                'y_axis': [col for var, col in self.value_vars if var.get()] if hasattr(self, 'value_vars') else []
            },
            
            # Embed both raw and modified data and any customizations
            'embedded_data': {
                # Store the raw data
                'raw_dataframe': self.raw_df.to_dict() if hasattr(self, 'raw_df') and self.raw_df is not None else 
                               (self.df.to_dict() if hasattr(self, 'df') and self.df is not None else None),
                # Store the modified data
                'modified_dataframe': self.df.to_dict() if hasattr(self, 'df') and self.df is not None else None,
                'xaxis_renames': self.xaxis_renames if hasattr(self, 'xaxis_renames') else {},
                'xaxis_order': self.xaxis_order if hasattr(self, 'xaxis_order') else None,
                'excluded_x_values': list(self.excluded_x_values) if hasattr(self, 'excluded_x_values') else []
            },
            'appearance': {
                'plot_width': self.plot_width_var.get(),
                'plot_height': self.plot_height_var.get(),
                'font_size': self.fontsize_entry.get() if hasattr(self, 'fontsize_entry') else '10',
                'line_width': self.linewidth.get(),
                'swap_axes': self.swap_axes_var.get() if hasattr(self, 'swap_axes_var') else False,
                'show_frame': self.show_frame_var.get() if hasattr(self, 'show_frame_var') else False,
                'show_hgrid': self.show_hgrid_var.get() if hasattr(self, 'show_hgrid_var') else False,
                'show_vgrid': self.show_vgrid_var.get() if hasattr(self, 'show_vgrid_var') else False,
                'bar_gap_multiplier': self.bar_gap_multiplier_var.get() if hasattr(self, 'bar_gap_multiplier_var') else 0.75,
                'strip_size': self.strip_size_var.get() if hasattr(self, 'strip_size_var') else 5.0,
                'strip_alpha': self.strip_alpha_var.get() if hasattr(self, 'strip_alpha_var') else 0.55,
                'strip_jitter': self.strip_jitter_var.get() if hasattr(self, 'strip_jitter_var') else 'Auto',
                'strip_marker': self.strip_marker_var.get() if hasattr(self, 'strip_marker_var') else 'o',
                'strip_custom_color': self.strip_custom_color_var.get() if hasattr(self, 'strip_custom_color_var') else '#000000'
            },
            'axis': {
                'x_label': self.xlabel_entry.get() if hasattr(self, 'xlabel_entry') else '',
                'y_label': self.ylabel_entry.get() if hasattr(self, 'ylabel_entry') else '',
                'x_orientation': self.label_orientation.get() if hasattr(self, 'label_orientation') else 'vertical',
                'x_min': self.xmin_entry.get() if hasattr(self, 'xmin_entry') else '',
                'x_max': self.xmax_entry.get() if hasattr(self, 'xmax_entry') else '',
                'y_min': self.ymin_entry.get() if hasattr(self, 'ymin_entry') else '',
                'y_max': self.ymax_entry.get() if hasattr(self, 'ymax_entry') else '',
                'x_log': self.xlogscale_var.get() if hasattr(self, 'xlogscale_var') else False,
                'y_log': self.logscale_var.get() if hasattr(self, 'logscale_var') else False,
                'x_log_base': self.xlog_base_var.get() if hasattr(self, 'xlog_base_var') else '10',
                'y_log_base': self.ylog_base_var.get() if hasattr(self, 'ylog_base_var') else '10',
                'custom_x_marks': self.custom_x_marks_var.get() if hasattr(self, 'custom_x_marks_var') else '',
                'custom_y_marks': self.custom_y_marks_var.get() if hasattr(self, 'custom_y_marks_var') else '',
                'use_secondary_y': self.use_secondary_yaxis_var.get() if hasattr(self, 'use_secondary_yaxis_var') else False,
                'secondary_y_cols': self.secondary_y_cols_var.get() if hasattr(self, 'secondary_y_cols_var') else '',
                'secondary_y_label': self.secondary_ylabel_entry.get() if hasattr(self, 'secondary_ylabel_entry') else '',
                'secondary_y_min': self.secondary_ymin_entry.get() if hasattr(self, 'secondary_ymin_entry') else '',
                'secondary_y_max': self.secondary_ymax_entry.get() if hasattr(self, 'secondary_ymax_entry') else '',
                'secondary_y_interval': self.secondary_yinterval_entry.get() if hasattr(self, 'secondary_yinterval_entry') else '',
                'secondary_y_minor': self.secondary_yminor_entry.get() if hasattr(self, 'secondary_yminor_entry') else '',
                'secondary_y_log': self.secondary_ylog_var.get() if hasattr(self, 'secondary_ylog_var') else False,
                'secondary_y_log_base': self.secondary_ylog_base_var.get() if hasattr(self, 'secondary_ylog_base_var') else '10',
                'secondary_y_color_axis': self.secondary_yaxis_color_var.get() if hasattr(self, 'secondary_yaxis_color_var') else True,
                'secondary_marker_mode': self.secondary_marker_mode_var.get() if hasattr(self, 'secondary_marker_mode_var') else 'Same as primary',
                'secondary_marker_symbol': self.secondary_marker_symbol_var.get() if hasattr(self, 'secondary_marker_symbol_var') else 's',
                'secondary_marker_size': self.secondary_marker_size_var.get() if hasattr(self, 'secondary_marker_size_var') else '',
                'yband_enable': self.yband_enable_var.get() if hasattr(self, 'yband_enable_var') else False,
                'yband_min': self.yband_min_var.get() if hasattr(self, 'yband_min_var') else '',
                'yband_max': self.yband_max_var.get() if hasattr(self, 'yband_max_var') else '',
                'yband_alpha': self.yband_alpha_var.get() if hasattr(self, 'yband_alpha_var') else 0.15,
                'yband_color': self.yband_color_var.get() if hasattr(self, 'yband_color_var') else 'gray',
                'xband_enable': self.xband_enable_var.get() if hasattr(self, 'xband_enable_var') else False,
                'xband_min': self.xband_min_var.get() if hasattr(self, 'xband_min_var') else '',
                'xband_max': self.xband_max_var.get() if hasattr(self, 'xband_max_var') else '',
                'xband_alpha': self.xband_alpha_var.get() if hasattr(self, 'xband_alpha_var') else 0.15,
                'xband_color': self.xband_color_var.get() if hasattr(self, 'xband_color_var') else 'gray'
            },
            'statistics': {
                'use_stats': self.use_stats_var.get() if hasattr(self, 'use_stats_var') else False,
                'ttest_type': self.ttest_type_var.get() if hasattr(self, 'ttest_type_var') else '',
                'ttest_alternative': self.ttest_alternative_var.get() if hasattr(self, 'ttest_alternative_var') else '',
                'anova_type': self.anova_type_var.get() if hasattr(self, 'anova_type_var') else '',
                'posthoc_type': self.posthoc_type_var.get() if hasattr(self, 'posthoc_type_var') else '',
                'alpha_level': self.alpha_level_var.get() if hasattr(self, 'alpha_level_var') else '0.05',
                'grouped_analysis': self.grouped_analysis_var.get(),
                'subject_col': self.subject_col_var.get(),
            },
            'xy_plot': {
                'marker_mode': self.xy_marker_mode_var.get() if hasattr(self, 'xy_marker_mode_var') else 'Single',
                'marker_symbol': self.xy_marker_symbol_var.get() if hasattr(self, 'xy_marker_symbol_var') else 'o',
                'marker_size': self.xy_marker_size_var.get() if hasattr(self, 'xy_marker_size_var') else 5.0,
                'filled': self.xy_filled_var.get() if hasattr(self, 'xy_filled_var') else True,
                'line_style': self.xy_line_style_var.get() if hasattr(self, 'xy_line_style_var') else 'solid',
                'line_black': self.xy_line_black_var.get() if hasattr(self, 'xy_line_black_var') else False,
                'connect': self.xy_connect_var.get() if hasattr(self, 'xy_connect_var') else False,
                'show_mean': self.xy_show_mean_var.get() if hasattr(self, 'xy_show_mean_var') else True,
                'show_mean_errorbars': self.xy_show_mean_errorbars_var.get() if hasattr(self, 'xy_show_mean_errorbars_var') else True,
                'draw_band': self.xy_draw_band_var.get() if hasattr(self, 'xy_draw_band_var') else False,
                'spread_points': self.xy_spread_var.get(),
                'tolerance_band': self.xy_tolerance_band_var.get() if hasattr(self, 'xy_tolerance_band_var') else False,
                'tolerance_value': self.xy_tolerance_value_var.get() if hasattr(self, 'xy_tolerance_value_var') else 10.0,
                'tolerance_mode': self.xy_tolerance_mode_var.get() if hasattr(self, 'xy_tolerance_mode_var') else 'mean',
                'tolerance_fixed_value': self.xy_tolerance_fixed_value_var.get() if hasattr(self, 'xy_tolerance_fixed_value_var') else 1.0,
                'tolerance_show_mean_line': self.xy_tolerance_show_mean_line_var.get() if hasattr(self, 'xy_tolerance_show_mean_line_var') else False,
                'tolerance_show_mean_text': self.xy_tolerance_show_mean_text_var.get() if hasattr(self, 'xy_tolerance_show_mean_text_var') else False,
                'tolerance_xmin': self.xy_tolerance_xmin_var.get() if hasattr(self, 'xy_tolerance_xmin_var') else '',
                'tolerance_xmax': self.xy_tolerance_xmax_var.get() if hasattr(self, 'xy_tolerance_xmax_var') else '',
                'precomputed_error': self.xy_precomputed_error_var.get() if hasattr(self, 'xy_precomputed_error_var') else False,
                'error_col': self.xy_error_col_var.get() if hasattr(self, 'xy_error_col_var') else '',
                'error_col_map': self.xy_error_col_map_var.get() if hasattr(self, 'xy_error_col_map_var') else ''
            },
            'colors': {
                'single_color': self.single_color_var.get() if hasattr(self, 'single_color_var') else list(self.custom_colors.keys())[0],
                'palette': self.palette_var.get() if hasattr(self, 'palette_var') else list(self.custom_palettes.keys())[0],
                'bar_outline': self.bar_outline_var.get() if hasattr(self, 'bar_outline_var') else False,
                'outline_color': self.outline_color_var.get() if hasattr(self, 'outline_color_var') else 'as_set',
                'strip_black': self.strip_black_var.get() if hasattr(self, 'strip_black_var') else True,
                'strip_color_mode': self.strip_color_mode_var.get() if hasattr(self, 'strip_color_mode_var') else 'Black',
                'strip_custom_color': self.strip_custom_color_var.get() if hasattr(self, 'strip_custom_color_var') else '#000000'
            },
            'x_axis_renames': self.xaxis_renames,
            'x_axis_order': self.xaxis_order,
            'error_bars': {
                'errorbar_type': self.errorbar_type_var.get() if hasattr(self, 'errorbar_type_var') else 'SD',
                'errorbar_black': self.errorbar_black_var.get() if hasattr(self, 'errorbar_black_var') else True,
                'errorbar_capsize': self.errorbar_capsize_var.get() if hasattr(self, 'errorbar_capsize_var') else 'Default',
                'upward_errorbar': self.upward_errorbar_var.get() if hasattr(self, 'upward_errorbar_var') else True,
                'show_stripplot': self.show_stripplot_var.get() if hasattr(self, 'show_stripplot_var') else True,
                'violin_inner_box': self.violin_inner_box_var.get() if hasattr(self, 'violin_inner_box_var') else True
            },
            'legend': {
                'visible': self.legend_visible_var.get() if hasattr(self, 'legend_visible_var') else True,
                'position': self.legend_position_var.get() if hasattr(self, 'legend_position_var') else 'outside top',
                'ncol': self.legend_ncol_var.get() if hasattr(self, 'legend_ncol_var') else 0
            },
            'axis_ticks': {
                'x_interval': self.xinterval_entry.get() if hasattr(self, 'xinterval_entry') else '',
                'x_minor': self.xminor_ticks_entry.get() if hasattr(self, 'xminor_ticks_entry') else '',
                'y_interval': self.yinterval_entry.get() if hasattr(self, 'yinterval_entry') else '',
                'y_minor': self.minor_ticks_entry.get() if hasattr(self, 'minor_ticks_entry') else ''
            },
            'yaxis_break': {
                'enabled': self.yaxis_break_var.get() if hasattr(self, 'yaxis_break_var') else False,
                'break_min': self.ybreak_min_entry.get() if hasattr(self, 'ybreak_min_entry') else '',
                'break_max': self.ybreak_max_entry.get() if hasattr(self, 'ybreak_max_entry') else '',
                'ratio': self.ybreak_ratio_entry.get() if hasattr(self, 'ybreak_ratio_entry') else '0.5',
                'gap': self.ybreak_gap_entry.get() if hasattr(self, 'ybreak_gap_entry') else '0.07',
                'marker_style': self.ybreak_marker_style_var.get() if hasattr(self, 'ybreak_marker_style_var') else 'Connected'
            },
            'histogram': {
                'bins': self.hist_bins_var.get() if hasattr(self, 'hist_bins_var') else 20,
                'kde': self.hist_kde_var.get() if hasattr(self, 'hist_kde_var') else False,
                'density': self.hist_density_var.get() if hasattr(self, 'hist_density_var') else False,
                'stacked': self.hist_stacked_var.get() if hasattr(self, 'hist_stacked_var') else False,
                'alpha': self.hist_alpha_var.get() if hasattr(self, 'hist_alpha_var') else 0.7
            },
            'heatmap': {
                'mode': self.heatmap_mode_var.get() if hasattr(self, 'heatmap_mode_var') else 'correlation',
                'cmap': self.heatmap_cmap_var.get() if hasattr(self, 'heatmap_cmap_var') else 'coolwarm',
                'annot': self.heatmap_annot_var.get() if hasattr(self, 'heatmap_annot_var') else True,
                'fmt': self.heatmap_fmt_var.get() if hasattr(self, 'heatmap_fmt_var') else '.2f',
                'aggfunc': self.heatmap_aggfunc_var.get() if hasattr(self, 'heatmap_aggfunc_var') else 'mean',
                'cbar_width': self.heatmap_cbar_width_var.get() if hasattr(self, 'heatmap_cbar_width_var') else 6.0,
                'annot_fontsize': self.heatmap_annot_fontsize_var.get() if hasattr(self, 'heatmap_annot_fontsize_var') else 0,
                'vmin': self.heatmap_vmin_var.get() if hasattr(self, 'heatmap_vmin_var') else '',
                'vmax': self.heatmap_vmax_var.get() if hasattr(self, 'heatmap_vmax_var') else '',
                'cmap_invert': self.heatmap_cmap_invert_var.get() if hasattr(self, 'heatmap_cmap_invert_var') else False
            }
        }
        
        # Add XY Fitting settings
        settings['xy_fitting'] = {
            'use_fitting': self.use_fitting_var.get(),
            'fitting_model': self.fitting_model_var.get(),
            'fitting_ci': self.fitting_ci_var.get(),
            'fitting_level': self.fitting_level_var.get(),
            'fitting_models': self.fitting_models,
            'parameters': [(name, var.get()) for name, var in self.param_entries],
            'fixed': [v.get() for v in self.param_fixed_vars],
            'use_black_lines': self.fitting_use_black_lines_var.get() if hasattr(self, 'fitting_use_black_lines_var') else False,
            'use_black_bands': self.fitting_use_black_bands_var.get() if hasattr(self, 'fitting_use_black_bands_var') else False,
            'use_group_colors': self.fitting_use_group_colors_var.get() if hasattr(self, 'fitting_use_group_colors_var') else True
        }
        
        return settings
        
    def apply_settings(self, settings):
        """Apply loaded settings to the current state"""
        try:
            # Check if the file is from an older version
            file_version = settings.get('version', '0.0.0')
            current_version = self.version
            
            # Handle embedded data if present
            if 'embedded_data' in settings:
                # Initialize raw and modified dataframes
                raw_df = None
                modified_df = None
                
                # Load raw dataframe if available
                if settings['embedded_data'].get('raw_dataframe'):
                    raw_df = pd.DataFrame.from_dict(settings['embedded_data']['raw_dataframe'])
                
                # Load modified dataframe if available
                if settings['embedded_data'].get('modified_dataframe'):
                    modified_df = pd.DataFrame.from_dict(settings['embedded_data']['modified_dataframe'])
                # If only one is available, use it for both
                elif settings['embedded_data'].get('dataframe'):  # For backward compatibility
                    modified_df = pd.DataFrame.from_dict(settings['embedded_data']['dataframe'])
                    raw_df = modified_df.copy()
                
                # If we have valid dataframes
                if raw_df is not None or modified_df is not None:
                    # Set up the dataframes
                    self.raw_df = raw_df if raw_df is not None else modified_df.copy()
                    self.df = modified_df if modified_df is not None else raw_df.copy()
                    
                    # Load customizations
                    self.xaxis_renames = settings['embedded_data'].get('xaxis_renames', {})
                    self.xaxis_order = settings['embedded_data'].get('xaxis_order', [])
                    self.excluded_x_values = set(settings['embedded_data'].get('excluded_x_values', []))
                    
                    # Update sheet dropdown to show both embedded data options
                    self.sheet_options = ['Raw Embedded Data', 'Modified Embedded Data']
                    if hasattr(self, 'sheet_dropdown'):
                        self.sheet_dropdown['values'] = self.sheet_options
                    if hasattr(self, 'sheet_var'):
                        self.sheet_var.set('Modified Embedded Data')
                        
                    # We initially work with the modified data
                    self.df = self.modified_df if hasattr(self, 'modified_df') else self.df
                
                # Update dropdowns with available columns
                self.update_columns()
            # Otherwise try loading from Excel file
            elif 'excel_file' in settings and os.path.exists(settings['excel_file']):
                self.excel_file = settings['excel_file']
                self.load_file(settings['excel_file'])
                
                # Select sheet
                if 'sheet' in settings and settings['sheet'] in self.sheet_dropdown['values']:
                    self.sheet_var.set(settings['sheet'])
                    self.load_sheet()
            
            # Columns selection
            if 'columns' in settings:
                cols = settings['columns']
                if 'x_axis' in cols and cols['x_axis'] in self.xaxis_dropdown['values']:
                    self.xaxis_var.set(cols['x_axis'])
                
                if 'group' in cols and cols['group'] in self.group_dropdown['values']:
                    self.group_var.set(cols['group'])
                
                if 'y_axis' in cols and hasattr(self, 'value_vars'):
                    for var, col in self.value_vars:
                        var.set(col in cols['y_axis'])
            
            # Plot kind
            if 'plot_kind' in settings:
                self.plot_kind_var.set(settings['plot_kind'])
            
            # Appearance
            if 'appearance' in settings:
                app = settings['appearance']
                if 'plot_width' in app:
                    self.plot_width_var.set(float(app['plot_width']))
                if 'plot_height' in app:
                    self.plot_height_var.set(float(app['plot_height']))
                if 'font_size' in app and hasattr(self, 'fontsize_entry'):
                    self.fontsize_entry.delete(0, tk.END)
                    self.fontsize_entry.insert(0, app['font_size'])
                if 'line_width' in app:
                    self.linewidth.set(float(app['line_width']))
                if 'swap_axes' in app and hasattr(self, 'swap_axes_var'):
                    self.swap_axes_var.set(app['swap_axes'])
                if 'show_frame' in app and hasattr(self, 'show_frame_var'):
                    self.show_frame_var.set(app['show_frame'])
                if 'show_hgrid' in app and hasattr(self, 'show_hgrid_var'):
                    self.show_hgrid_var.set(app['show_hgrid'])
                if 'show_vgrid' in app and hasattr(self, 'show_vgrid_var'):
                    self.show_vgrid_var.set(app['show_vgrid'])
                if 'bar_gap_multiplier' in app and hasattr(self, 'bar_gap_multiplier_var'):
                    self.bar_gap_multiplier_var.set(float(app['bar_gap_multiplier']))
            
            # Axis settings
            if 'axis' in settings:
                axis = settings['axis']
                if 'x_label' in axis and hasattr(self, 'xlabel_entry'):
                    self.xlabel_entry.delete(0, tk.END)
                    self.xlabel_entry.insert(0, axis['x_label'])
                if 'y_label' in axis and hasattr(self, 'ylabel_entry'):
                    self.ylabel_entry.delete(0, tk.END)
                    self.ylabel_entry.insert(0, axis['y_label'])
                if 'x_orientation' in axis and hasattr(self, 'label_orientation'):
                    self.label_orientation.set(axis['x_orientation'])
                if 'x_min' in axis and hasattr(self, 'xmin_entry'):
                    self.xmin_entry.delete(0, tk.END)
                    self.xmin_entry.insert(0, axis['x_min'])
                if 'x_max' in axis and hasattr(self, 'xmax_entry'):
                    self.xmax_entry.delete(0, tk.END)
                    self.xmax_entry.insert(0, axis['x_max'])
                if 'y_min' in axis and hasattr(self, 'ymin_entry'):
                    self.ymin_entry.delete(0, tk.END)
                    self.ymin_entry.insert(0, axis['y_min'])
                if 'y_max' in axis and hasattr(self, 'ymax_entry'):
                    self.ymax_entry.delete(0, tk.END)
                    self.ymax_entry.insert(0, axis['y_max'])
                if 'x_log' in axis and hasattr(self, 'xlogscale_var'):
                    self.xlogscale_var.set(axis['x_log'])
                    self.update_xlog_options()
                if 'y_log' in axis and hasattr(self, 'logscale_var'):
                    self.logscale_var.set(axis['y_log'])
                    self.update_ylog_options()
                if 'x_log_base' in axis and hasattr(self, 'xlog_base_var'):
                    self.xlog_base_var.set(axis['x_log_base'])
                if 'y_log_base' in axis and hasattr(self, 'ylog_base_var'):
                    self.ylog_base_var.set(axis['y_log_base'])
                if 'custom_x_marks' in axis and hasattr(self, 'custom_x_marks_var'):
                    self.custom_x_marks_var.set(axis['custom_x_marks'])
                if 'custom_y_marks' in axis and hasattr(self, 'custom_y_marks_var'):
                    self.custom_y_marks_var.set(axis['custom_y_marks'])
                # Secondary Y-axis
                if 'use_secondary_y' in axis and hasattr(self, 'use_secondary_yaxis_var'):
                    self.use_secondary_yaxis_var.set(axis['use_secondary_y'])
                if 'secondary_y_cols' in axis and hasattr(self, 'secondary_y_cols_var'):
                    self.secondary_y_cols_var.set(axis['secondary_y_cols'])
                if 'secondary_y_label' in axis and hasattr(self, 'secondary_ylabel_entry'):
                    self.secondary_ylabel_entry.config(state='normal')
                    self.secondary_ylabel_entry.delete(0, tk.END)
                    self.secondary_ylabel_entry.insert(0, axis.get('secondary_y_label', ''))
                if 'secondary_y_min' in axis and hasattr(self, 'secondary_ymin_entry'):
                    self.secondary_ymin_entry.config(state='normal')
                    self.secondary_ymin_entry.delete(0, tk.END)
                    self.secondary_ymin_entry.insert(0, axis.get('secondary_y_min', ''))
                if 'secondary_y_max' in axis and hasattr(self, 'secondary_ymax_entry'):
                    self.secondary_ymax_entry.config(state='normal')
                    self.secondary_ymax_entry.delete(0, tk.END)
                    self.secondary_ymax_entry.insert(0, axis.get('secondary_y_max', ''))
                if 'secondary_y_interval' in axis and hasattr(self, 'secondary_yinterval_entry'):
                    self.secondary_yinterval_entry.config(state='normal')
                    self.secondary_yinterval_entry.delete(0, tk.END)
                    self.secondary_yinterval_entry.insert(0, axis.get('secondary_y_interval', ''))
                if 'secondary_y_minor' in axis and hasattr(self, 'secondary_yminor_entry'):
                    self.secondary_yminor_entry.config(state='normal')
                    self.secondary_yminor_entry.delete(0, tk.END)
                    self.secondary_yminor_entry.insert(0, axis.get('secondary_y_minor', ''))
                if 'secondary_y_log' in axis and hasattr(self, 'secondary_ylog_var'):
                    self.secondary_ylog_var.set(axis['secondary_y_log'])
                if 'secondary_y_log_base' in axis and hasattr(self, 'secondary_ylog_base_var'):
                    self.secondary_ylog_base_var.set(axis['secondary_y_log_base'])
                if 'secondary_y_color_axis' in axis and hasattr(self, 'secondary_yaxis_color_var'):
                    val = axis['secondary_y_color_axis']
                    # Backwards compat: old saves stored True/False
                    if val is True:
                        val = 'all'
                    elif val is False:
                        val = 'none'
                    self.secondary_yaxis_color_var.set(val)
                if 'secondary_marker_mode' in axis and hasattr(self, 'secondary_marker_mode_var'):
                    self.secondary_marker_mode_var.set(axis['secondary_marker_mode'])
                if 'secondary_marker_symbol' in axis and hasattr(self, 'secondary_marker_symbol_var'):
                    self.secondary_marker_symbol_var.set(axis['secondary_marker_symbol'])
                if 'secondary_marker_size' in axis and hasattr(self, 'secondary_marker_size_var'):
                    self.secondary_marker_size_var.set(axis['secondary_marker_size'])
                # Custom Y-band
                if 'yband_enable' in axis and hasattr(self, 'yband_enable_var'):
                    self.yband_enable_var.set(axis['yband_enable'])
                if 'yband_min' in axis and hasattr(self, 'yband_min_var'):
                    self.yband_min_var.set(axis['yband_min'])
                if 'yband_max' in axis and hasattr(self, 'yband_max_var'):
                    self.yband_max_var.set(axis['yband_max'])
                if 'yband_alpha' in axis and hasattr(self, 'yband_alpha_var'):
                    self.yband_alpha_var.set(axis['yband_alpha'])
                if 'yband_color' in axis and hasattr(self, 'yband_color_var'):
                    self.yband_color_var.set(axis['yband_color'])
                # Custom X-band
                if 'xband_enable' in axis and hasattr(self, 'xband_enable_var'):
                    self.xband_enable_var.set(axis['xband_enable'])
                if 'xband_min' in axis and hasattr(self, 'xband_min_var'):
                    self.xband_min_var.set(axis['xband_min'])
                if 'xband_max' in axis and hasattr(self, 'xband_max_var'):
                    self.xband_max_var.set(axis['xband_max'])
                if 'xband_alpha' in axis and hasattr(self, 'xband_alpha_var'):
                    self.xband_alpha_var.set(axis['xband_alpha'])
                if 'xband_color' in axis and hasattr(self, 'xband_color_var'):
                    self.xband_color_var.set(axis['xband_color'])
                # Refresh UI state
                if hasattr(self, '_update_secondary_yaxis_ui'):
                    self._update_secondary_yaxis_ui()

            # Statistics settings
            if 'statistics' in settings:
                stats = settings['statistics']
                if 'use_stats' in stats and hasattr(self, 'use_stats_var'):
                    self.use_stats_var.set(stats['use_stats'])
                if 'ttest_type' in stats and hasattr(self, 'ttest_type_var'):
                    self.ttest_type_var.set(stats['ttest_type'])
                if 'ttest_alternative' in stats and hasattr(self, 'ttest_alternative_var'):
                    self.ttest_alternative_var.set(stats['ttest_alternative'])
                if 'anova_type' in stats and hasattr(self, 'anova_type_var'):
                    self.anova_type_var.set(stats['anova_type'])
                if 'posthoc_type' in stats and hasattr(self, 'posthoc_type_var'):
                    self.posthoc_type_var.set(stats['posthoc_type'])
                if 'alpha_level' in stats and hasattr(self, 'alpha_level_var'):
                    self.alpha_level_var.set(stats['alpha_level'])
                # Projects saved before two-way ANOVA existed keep their original (uncorrected) analysis
                grouped = stats.get('grouped_analysis', GROUPED_SEPARATE_RAW)
                self.grouped_analysis_var.set(grouped if grouped in GROUPED_OPTIONS else GROUPED_SEPARATE_HOLM)
                self.subject_col_var.set(stats.get('subject_col') or NO_SUBJECT)
            
            # XY plot settings
            if 'xy_plot' in settings:
                xy = settings['xy_plot']
                if 'marker_mode' in xy and hasattr(self, 'xy_marker_mode_var'):
                    self.xy_marker_mode_var.set(xy['marker_mode'])
                if 'marker_symbol' in xy and hasattr(self, 'xy_marker_symbol_var'):
                    self.xy_marker_symbol_var.set(xy['marker_symbol'])
                if 'marker_size' in xy and hasattr(self, 'xy_marker_size_var'):
                    self.xy_marker_size_var.set(float(xy['marker_size']))
                if 'filled' in xy and hasattr(self, 'xy_filled_var'):
                    self.xy_filled_var.set(xy['filled'])
                if 'line_style' in xy and hasattr(self, 'xy_line_style_var'):
                    self.xy_line_style_var.set(xy['line_style'])
                if 'line_black' in xy and hasattr(self, 'xy_line_black_var'):
                    self.xy_line_black_var.set(xy['line_black'])
                if 'connect' in xy and hasattr(self, 'xy_connect_var'):
                    self.xy_connect_var.set(xy['connect'])
                if 'show_mean' in xy and hasattr(self, 'xy_show_mean_var'):
                    self.xy_show_mean_var.set(xy['show_mean'])
                    self.update_xy_mean_errorbar_state()
                if 'show_mean_errorbars' in xy and hasattr(self, 'xy_show_mean_errorbars_var'):
                    self.xy_show_mean_errorbars_var.set(xy['show_mean_errorbars'])
                if 'draw_band' in xy and hasattr(self, 'xy_draw_band_var'):
                    self.xy_draw_band_var.set(xy['draw_band'])
                spread_val = xy.get('spread_points', 0.0)
                self.xy_spread_var.set(1.0 if spread_val is True else float(spread_val or 0.0))
                if 'tolerance_band' in xy and hasattr(self, 'xy_tolerance_band_var'):
                    self.xy_tolerance_band_var.set(xy['tolerance_band'])
                if 'tolerance_value' in xy and hasattr(self, 'xy_tolerance_value_var'):
                    self.xy_tolerance_value_var.set(xy['tolerance_value'])
                if 'tolerance_mode' in xy and hasattr(self, 'xy_tolerance_mode_var'):
                    self.xy_tolerance_mode_var.set(xy['tolerance_mode'])
                if 'tolerance_fixed_value' in xy and hasattr(self, 'xy_tolerance_fixed_value_var'):
                    self.xy_tolerance_fixed_value_var.set(xy['tolerance_fixed_value'])
                if 'tolerance_show_mean_line' in xy and hasattr(self, 'xy_tolerance_show_mean_line_var'):
                    self.xy_tolerance_show_mean_line_var.set(xy['tolerance_show_mean_line'])
                if 'tolerance_show_mean_text' in xy and hasattr(self, 'xy_tolerance_show_mean_text_var'):
                    self.xy_tolerance_show_mean_text_var.set(xy['tolerance_show_mean_text'])
                if 'tolerance_xmin' in xy and hasattr(self, 'xy_tolerance_xmin_var'):
                    self.xy_tolerance_xmin_var.set(xy['tolerance_xmin'])
                if 'tolerance_xmax' in xy and hasattr(self, 'xy_tolerance_xmax_var'):
                    self.xy_tolerance_xmax_var.set(xy['tolerance_xmax'])
                if 'precomputed_error' in xy and hasattr(self, 'xy_precomputed_error_var'):
                    self.xy_precomputed_error_var.set(xy['precomputed_error'])
                if 'error_col' in xy and hasattr(self, 'xy_error_col_var'):
                    self.xy_error_col_var.set(xy['error_col'])
                if 'error_col_map' in xy and hasattr(self, 'xy_error_col_map_var'):
                    self.xy_error_col_map_var.set(xy['error_col_map'])
            
            # Color settings
            if 'colors' in settings:
                colors = settings['colors']
                if 'single_color' in colors and hasattr(self, 'single_color_var'):
                    if colors['single_color'] in self.single_color_dropdown['values']:
                        self.single_color_var.set(colors['single_color'])
                if 'palette' in colors and hasattr(self, 'palette_var'):
                    if colors['palette'] in self.palette_dropdown['values']:
                        self.palette_var.set(colors['palette'])
                if 'bar_outline' in colors and hasattr(self, 'bar_outline_var'):
                    self.bar_outline_var.set(colors['bar_outline'])
                if 'outline_color' in colors and hasattr(self, 'outline_color_var'):
                    self.outline_color_var.set(colors['outline_color'])
                if 'strip_black' in colors and hasattr(self, 'strip_black_var'):
                    self.strip_black_var.set(colors['strip_black'])
                if 'strip_custom_color' in colors and hasattr(self, 'strip_custom_color_var'):
                    self.strip_custom_color_var.set(colors['strip_custom_color'])
                if 'strip_color_mode' in colors and hasattr(self, 'strip_color_mode_var'):
                    self.strip_color_mode_var.set(colors['strip_color_mode'])
                elif hasattr(self, 'strip_color_mode_var'):
                    self.strip_color_mode_var.set('Black' if colors.get('strip_black', True) else 'Palette')
            
            if 'appearance' in settings:
                appearance = settings['appearance']
                if 'strip_custom_color' in appearance and hasattr(self, 'strip_custom_color_var'):
                    self.strip_custom_color_var.set(appearance['strip_custom_color'])
                if 'strip_size' in appearance and hasattr(self, 'strip_size_var'):
                    self.strip_size_var.set(appearance['strip_size'])
                if 'strip_alpha' in appearance and hasattr(self, 'strip_alpha_var'):
                    self.strip_alpha_var.set(appearance['strip_alpha'])
                if 'strip_jitter' in appearance and hasattr(self, 'strip_jitter_var'):
                    self.strip_jitter_var.set(appearance['strip_jitter'])
                if 'strip_marker' in appearance and hasattr(self, 'strip_marker_var'):
                    self.strip_marker_var.set(appearance['strip_marker'])

            # X-axis customizations
            if 'x_axis_renames' in settings:
                self.xaxis_renames = settings['x_axis_renames']
            if 'x_axis_order' in settings:
                self.xaxis_order = settings['x_axis_order']
            
            # Error bar / display settings
            if 'error_bars' in settings:
                eb = settings['error_bars']
                if 'errorbar_type' in eb and hasattr(self, 'errorbar_type_var'):
                    self.errorbar_type_var.set(eb['errorbar_type'])
                if 'errorbar_black' in eb and hasattr(self, 'errorbar_black_var'):
                    self.errorbar_black_var.set(eb['errorbar_black'])
                if 'errorbar_capsize' in eb and hasattr(self, 'errorbar_capsize_var'):
                    self.errorbar_capsize_var.set(eb['errorbar_capsize'])
                if 'upward_errorbar' in eb and hasattr(self, 'upward_errorbar_var'):
                    self.upward_errorbar_var.set(eb['upward_errorbar'])
                if 'show_stripplot' in eb and hasattr(self, 'show_stripplot_var'):
                    self.show_stripplot_var.set(eb['show_stripplot'])
                if 'violin_inner_box' in eb and hasattr(self, 'violin_inner_box_var'):
                    self.violin_inner_box_var.set(eb['violin_inner_box'])

            # Legend settings
            if 'legend' in settings:
                leg = settings['legend']
                if 'visible' in leg and hasattr(self, 'legend_visible_var'):
                    self.legend_visible_var.set(leg['visible'])
                if 'position' in leg and hasattr(self, 'legend_position_var'):
                    self.legend_position_var.set(leg['position'])
                if 'ncol' in leg and hasattr(self, 'legend_ncol_var'):
                    self.legend_ncol_var.set(leg['ncol'])

            # Axis tick interval settings
            if 'axis_ticks' in settings:
                ticks = settings['axis_ticks']
                if 'x_interval' in ticks and hasattr(self, 'xinterval_entry'):
                    self.xinterval_entry.delete(0, tk.END)
                    self.xinterval_entry.insert(0, ticks['x_interval'])
                if 'x_minor' in ticks and hasattr(self, 'xminor_ticks_entry'):
                    self.xminor_ticks_entry.delete(0, tk.END)
                    self.xminor_ticks_entry.insert(0, ticks['x_minor'])
                if 'y_interval' in ticks and hasattr(self, 'yinterval_entry'):
                    self.yinterval_entry.delete(0, tk.END)
                    self.yinterval_entry.insert(0, ticks['y_interval'])
                if 'y_minor' in ticks and hasattr(self, 'minor_ticks_entry'):
                    self.minor_ticks_entry.delete(0, tk.END)
                    self.minor_ticks_entry.insert(0, ticks['y_minor'])

            # Y-axis break settings
            if 'yaxis_break' in settings:
                yb = settings['yaxis_break']
                if 'enabled' in yb and hasattr(self, 'yaxis_break_var'):
                    self.yaxis_break_var.set(yb['enabled'])
                if hasattr(self, 'ybreak_min_entry'):
                    self.ybreak_min_entry.config(state="normal")
                    self.ybreak_min_entry.delete(0, tk.END)
                    self.ybreak_min_entry.insert(0, yb.get('break_min', ''))
                if hasattr(self, 'ybreak_max_entry'):
                    self.ybreak_max_entry.config(state="normal")
                    self.ybreak_max_entry.delete(0, tk.END)
                    self.ybreak_max_entry.insert(0, yb.get('break_max', ''))
                if hasattr(self, 'ybreak_ratio_entry'):
                    self.ybreak_ratio_entry.config(state="normal")
                    self.ybreak_ratio_entry.delete(0, tk.END)
                    self.ybreak_ratio_entry.insert(0, yb.get('ratio', '0.5'))
                if hasattr(self, 'ybreak_gap_entry'):
                    self.ybreak_gap_entry.config(state="normal")
                    self.ybreak_gap_entry.delete(0, tk.END)
                    self.ybreak_gap_entry.insert(0, yb.get('gap', '0.07'))
                if 'marker_style' in yb and hasattr(self, 'ybreak_marker_style_var'):
                    self.ybreak_marker_style_var.set(yb['marker_style'])
                # Update enable/disable state of break entries
                if hasattr(self, 'update_ybreak_options'):
                    self.update_ybreak_options()

            # Histogram settings
            if 'histogram' in settings:
                hist = settings['histogram']
                if 'bins' in hist and hasattr(self, 'hist_bins_var'):
                    self.hist_bins_var.set(hist['bins'])
                if 'kde' in hist and hasattr(self, 'hist_kde_var'):
                    self.hist_kde_var.set(hist['kde'])
                if 'density' in hist and hasattr(self, 'hist_density_var'):
                    self.hist_density_var.set(hist['density'])
                if 'stacked' in hist and hasattr(self, 'hist_stacked_var'):
                    self.hist_stacked_var.set(hist['stacked'])
                if 'alpha' in hist and hasattr(self, 'hist_alpha_var'):
                    self.hist_alpha_var.set(hist['alpha'])

            # Heatmap settings
            if 'heatmap' in settings:
                hm = settings['heatmap']
                if 'mode' in hm and hasattr(self, 'heatmap_mode_var'):
                    self.heatmap_mode_var.set(hm['mode'])
                if 'cmap' in hm and hasattr(self, 'heatmap_cmap_var'):
                    self.heatmap_cmap_var.set(hm['cmap'])
                if 'annot' in hm and hasattr(self, 'heatmap_annot_var'):
                    self.heatmap_annot_var.set(hm['annot'])
                if 'fmt' in hm and hasattr(self, 'heatmap_fmt_var'):
                    self.heatmap_fmt_var.set(hm['fmt'])
                if 'aggfunc' in hm and hasattr(self, 'heatmap_aggfunc_var'):
                    self.heatmap_aggfunc_var.set(hm['aggfunc'])
                if 'cbar_width' in hm and hasattr(self, 'heatmap_cbar_width_var'):
                    self.heatmap_cbar_width_var.set(hm['cbar_width'])
                if 'annot_fontsize' in hm and hasattr(self, 'heatmap_annot_fontsize_var'):
                    self.heatmap_annot_fontsize_var.set(hm['annot_fontsize'])
                if 'vmin' in hm and hasattr(self, 'heatmap_vmin_var'):
                    self.heatmap_vmin_var.set(hm['vmin'])
                if 'vmax' in hm and hasattr(self, 'heatmap_vmax_var'):
                    self.heatmap_vmax_var.set(hm['vmax'])
                if 'cmap_invert' in hm and hasattr(self, 'heatmap_cmap_invert_var'):
                    self.heatmap_cmap_invert_var.set(hm['cmap_invert'])

            # Apply XY Fitting settings if present
            if 'xy_fitting' in settings and hasattr(self, 'use_fitting_var'):
                xy_settings = settings['xy_fitting']
                
                # Load fitting models if present
                if 'fitting_models' in xy_settings:
                    # Get the saved models
                    saved_models = xy_settings['fitting_models']
                    
                    # Merge without overwriting the user's own models: a model the project
                    # uses whose definition differs from the local one of the same name is
                    # added as "<name> (from project)" for this session, so the project's
                    # fit is reproduced exactly and the local library stays unchanged.
                    selected = xy_settings.get('fitting_model')
                    added_new = False
                    for model_name, model_info in saved_models.items():
                        if not isinstance(model_info, dict):
                            continue
                        if model_name not in self.fitting_models:
                            try:
                                fitting.build_model_function(model_info.get("formula", ""),
                                                             [p[0] for p in model_info.get("parameters", [])])
                            except Exception as e:
                                print(f"Skipped model '{model_name}' from project: {e}")
                                continue
                            self.fitting_models[model_name] = model_info
                            added_new = True
                        elif (model_name == selected
                              and _canonical_model(self.fitting_models[model_name]) != _canonical_model(model_info)):
                            alias = f"{model_name} (from project)"
                            n = 2
                            while alias in self.fitting_models and \
                                    _canonical_model(self.fitting_models[alias]) != _canonical_model(model_info):
                                alias = f"{model_name} (from project {n})"
                                n += 1
                            self.fitting_models[alias] = model_info
                            self.session_only_models.add(alias)
                            xy_settings = dict(xy_settings, fitting_model=alias)
                    if added_new:
                        self.save_fitting_models()
                    
                    # Update the dropdown with all available models
                    if hasattr(self, 'model_dropdown'):
                        self.model_dropdown['values'] = sorted(list(self.fitting_models.keys()))
                    
                # Set the fitting enabled state
                if 'use_fitting' in xy_settings:
                    self.use_fitting_var.set(xy_settings['use_fitting'])
                    
                # Set the model and CI options
                if 'fitting_model' in xy_settings and xy_settings['fitting_model'] in self.fitting_models:
                    self.fitting_model_var.set(xy_settings['fitting_model'])
                    self.update_model_parameters()
                    
                if 'fitting_ci' in xy_settings:
                    band, old_level = fitting.migrate_band_setting(xy_settings['fitting_ci'])
                    self.fitting_ci_var.set(band)
                    self.fitting_level_var.set(xy_settings.get('fitting_level') or old_level or fitting.DEFAULT_LEVEL)
                    
                # Set parameter values if available
                if 'parameters' in xy_settings and hasattr(self, 'param_entries'):
                    params = xy_settings['parameters']
                    for i, (param_name, param_val) in enumerate(params):
                        if i < len(self.param_entries):
                            self.param_entries[i][1].set(param_val)
                for i, is_fixed in enumerate(xy_settings.get('fixed', [])):
                    if i < len(self.param_fixed_vars):
                        self.param_fixed_vars[i].set(bool(is_fixed))

                # Fitting visual settings
                if 'use_black_lines' in xy_settings and hasattr(self, 'fitting_use_black_lines_var'):
                    self.fitting_use_black_lines_var.set(xy_settings['use_black_lines'])
                if 'use_black_bands' in xy_settings and hasattr(self, 'fitting_use_black_bands_var'):
                    self.fitting_use_black_bands_var.set(xy_settings['use_black_bands'])
                if 'use_group_colors' in xy_settings and hasattr(self, 'fitting_use_group_colors_var'):
                    self.fitting_use_group_colors_var.set(xy_settings['use_group_colors'])
            
        except Exception as e:
            print(f"Error applying settings: {e}")
            raise
            
    def load_project(self, file_path=None):
        """Load plot settings from a project file (prompts for the file if no path is given)"""
        try:
            # Prompt for a project file to load
            file_path = file_path or filedialog.askopenfilename(
                title="Open Project",
                filetypes=[("ExPlot Project Files", "*.explt"), ("All Files", "*.*")]
            )
            if not file_path:
                return  # User cancelled
                
            # Load the settings from the file
            with open(file_path, 'r', encoding='utf-8') as f:
                settings = json.load(f)
                
            # Apply the settings to the current state
            self.apply_settings(settings)
            
            messagebox.showinfo("Success", f"Project loaded from {file_path}")
            
        except Exception as e:
            messagebox.showerror("Error Loading Project", f"An error occurred: {str(e)}")
    
    def manage_fitting_models(self):
        """Open a dialog to manage fitting models"""
        # Create a top-level window
        dialog = tk.Toplevel(self.root)
        dialog.title("Manage Fitting Models")
        dialog.geometry("700x600")
        dialog.transient(self.root)  # Set to be on top of the main window
        dialog.grab_set()  # Modal
        
        # Left side - model list
        left_frame = tk.Frame(dialog, borderwidth=1, relief=tk.SUNKEN)
        left_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=False, padx=5, pady=5)
        
        tk.Label(left_frame, text="Models:").pack(anchor=tk.W, padx=5, pady=5)
        
        # Scrollable list of models
        model_listbox_frame = tk.Frame(left_frame)
        model_listbox_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        # Create Treeview for model list with a single column
        model_tree = ttk.Treeview(model_listbox_frame, selectmode='browse', show='tree', height=10)
        model_tree.column('#0', width=200, stretch=tk.YES)
        model_tree.heading('#0', text='Models', anchor='w')
        model_scrollbar = ttk.Scrollbar(model_listbox_frame, orient='vertical', command=model_tree.yview)
        model_tree.configure(yscrollcommand=model_scrollbar.set)
        
        model_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        model_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # Add models to treeview
        for model in sorted(self.fitting_models.keys()):
            model_tree.insert('', 'end', text=model, values=(model,))
        
        # Buttons frame for model management
        btn_frame = tk.Frame(left_frame)
        btn_frame.pack(fill=tk.X, padx=5, pady=5)
        
        add_btn = ttk.Button(btn_frame, text="Add New Model", 
                          command=lambda: self.add_new_model(model_tree, dialog))
        add_btn.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=2)
        
        remove_btn = ttk.Button(btn_frame, text="Remove Model", 
                             command=lambda: self.remove_model(model_tree, dialog))
        remove_btn.pack(side=tk.RIGHT, fill=tk.X, expand=True, padx=2)
        
        # Additional buttons frame
        extra_btn_frame = tk.Frame(left_frame)
        extra_btn_frame.pack(fill=tk.X, padx=5, pady=5)
        
        restore_btn = ttk.Button(extra_btn_frame, text="Restore Default Models", 
                             command=lambda: self.restore_default_models(model_tree))
        restore_btn.pack(fill=tk.X, expand=True)
        
        # Right side - model details
        right_frame = tk.Frame(dialog)
        right_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        # Model name
        name_frame = tk.Frame(right_frame)
        name_frame.pack(fill=tk.X, padx=5, pady=5)
        
        tk.Label(name_frame, text="Model Name:").pack(side=tk.LEFT, padx=2)
        name_var = tk.StringVar()
        name_entry = ttk.Entry(name_frame, textvariable=name_var, width=30)
        name_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=2)
        
        # Description
        desc_frame = ttk.LabelFrame(right_frame, text="Description")
        desc_frame.pack(fill=tk.BOTH, expand=False, padx=5, pady=5)
        
        desc_text = tk.Text(desc_frame, height=9, width=40)
        desc_scrollbar = ttk.Scrollbar(desc_frame, command=desc_text.yview)
        desc_text.config(yscrollcommand=desc_scrollbar.set)
        
        desc_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=5, pady=5)
        desc_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # Parameters
        param_frame = ttk.LabelFrame(right_frame, text="Parameters (name, default value)")
        param_frame.pack(fill=tk.BOTH, expand=False, padx=5, pady=5)
        
        param_text = tk.Text(param_frame, height=5, width=40)
        param_scrollbar = ttk.Scrollbar(param_frame, command=param_text.yview)
        param_text.config(yscrollcommand=param_scrollbar.set)
        
        param_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=5, pady=5)
        param_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # Formula
        formula_frame = ttk.LabelFrame(right_frame, text="Formula")
        formula_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        formula_text = tk.Text(formula_frame, height=4, width=40)
        formula_scrollbar = ttk.Scrollbar(formula_frame, command=formula_text.yview)
        formula_text.config(yscrollcommand=formula_scrollbar.set)
        
        formula_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=5, pady=5)
        formula_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # Save button
        save_btn = ttk.Button(right_frame, text="Save Model", 
                           command=lambda: self.save_model(name_var, desc_text, param_text, formula_text, model_tree, dialog))
        save_btn.pack(fill=tk.X, padx=5, pady=5)
        
        # Function to update right panel when model is selected
        def on_model_select(event):
            selection = model_tree.selection()
            if selection:
                item = model_tree.item(selection[0])
                model_name = item['text']
                model_info = self.fitting_models.get(model_name, {})
                
                name_var.set(model_name)
                
                # Clear and fill description text
                desc_text.delete(1.0, tk.END)
                desc_text.insert(tk.END, model_info.get("description", ""))
                
                # Clear and fill parameter text
                param_text.delete(1.0, tk.END)
                parameters = model_info.get("parameters", [])
                param_str = "\n".join([f"{name}, {value}" for name, value in parameters])
                param_text.insert(tk.END, param_str)
                
                # Clear and fill formula text
                formula_text.delete(1.0, tk.END)
                formula_text.insert(tk.END, model_info.get("formula", ""))
        
        model_tree.bind('<<TreeviewSelect>>', on_model_select)
        
    def add_new_model(self, tree, dialog):
        """Add a new empty model to the list"""
        count = 1
        new_name = f"New Model {count}"
        while new_name in self.fitting_models:
            count += 1
            new_name = f"New Model {count}"
            
        # Add to models dictionary and treeview
        self.fitting_models[new_name] = {
            "parameters": [("A", 1.0), ("B", 1.0)],
            "formula": "# formula here\ny = A * x + B",
            "description": "New model - add description here"
        }
        
        # Save to file
        self.save_fitting_models()
        
        # Add to treeview and select it
        tree.insert('', 'end', text=new_name, values=(new_name,))
        self.model_dropdown['values'] = sorted(list(self.fitting_models.keys()))
        
        # Select the new model
        for item in tree.get_children():
            if tree.item(item, 'text') == new_name:
                tree.selection_set(item)
                tree.focus(item)
                tree.see(item)
                break
    
    def remove_model(self, tree, dialog):
        """Remove the selected model"""
        selection = tree.selection()
        if not selection:
            messagebox.showwarning("No Selection", "Please select a model to remove.")
            return
            
        model_name = tree.item(selection[0], 'text')
        
        # Prevent removing all models
        if len(self.fitting_models) <= 1:
            messagebox.showwarning("Cannot Remove", "You must keep at least one model.")
            return
        
        # Confirm removal
        if messagebox.askyesno("Confirm Removal", f"Are you sure you want to remove the model '{model_name}'?"):
            # User confirmed removal
            self.fitting_models.pop(model_name, None)
            tree.delete(selection[0])
            
            # Save to file
            self.save_fitting_models()
            
            # If current model was removed, select a different one
            if self.fitting_model_var.get() == model_name:
                self.fitting_model_var.set(list(self.fitting_models.keys())[0])
                self.update_model_parameters()
    
    def save_fitting_models(self):
        """Save the fitting models to a JSON file (models loaded only for a project session are left out)"""
        session_only = getattr(self, 'session_only_models', set())
        try:
            with open(self.models_file, 'w', encoding='utf-8') as f:
                json.dump({k: v for k, v in self.fitting_models.items() if k not in session_only}, f, indent=2)
        except Exception as e:
            print(f"Error saving fitting models: {str(e)}")
    
    def _models_meta_file(self):
        return os.path.join(os.path.dirname(self.models_file), "fitting_models_meta.json")

    def _load_seen_default_models(self):
        """Names of the built-in models known at the last start (None if not recorded yet)."""
        try:
            with open(self._models_meta_file(), 'r', encoding='utf-8') as f:
                return set(json.load(f).get("seen_defaults", []))
        except (OSError, ValueError, AttributeError):
            return None

    def _save_seen_default_models(self):
        try:
            with open(self._models_meta_file(), 'w', encoding='utf-8') as f:
                json.dump({"seen_defaults": sorted(self.default_fitting_models)}, f, indent=2)
        except OSError as e:
            print(f"Error saving fitting model metadata: {e}")

    def load_fitting_models(self):
        """Load fitting models from JSON file or return defaults if file doesn't exist"""
        try:
            if os.path.exists(self.models_file):
                with open(self.models_file, 'r', encoding='utf-8') as f:
                    return json.load(f)
            return {}
        except Exception as e:
            print(f"Error loading fitting models: {str(e)}")
            return {}
    
    def restore_default_models(self, tree=None):
        """Restore the default models while preserving custom models"""
        if messagebox.askyesno("Restore Default Models", 
                             "This will restore all default models while preserving your custom models. Continue?"):
            # Get current custom models (any model not in default_fitting_models)
            custom_models = {name: info for name, info in self.fitting_models.items() 
                           if name not in self.default_fitting_models}
            
            # Start with default models
            self.fitting_models = self.default_fitting_models.copy()
            
            # Add back custom models, dropping unedited copies of retired built-in models
            self.fitting_models.update(custom_models)
            self.fitting_models, _ = fitting.upgrade_models(self.fitting_models, self.default_fitting_models)
            
            # Save to file
            self.save_fitting_models()
            
            # Update UI if tree is provided
            if tree is not None:
                for item in tree.get_children():
                    tree.delete(item)
                for model_name in sorted(self.fitting_models.keys()):
                    tree.insert('', 'end', text=model_name, values=(model_name,))
            
            # Update any open model UI
            if hasattr(self, 'model_dropdown'):
                self.model_dropdown['values'] = sorted(list(self.fitting_models.keys()))
                if self.fitting_model_var.get() not in self.fitting_models:
                    self.fitting_model_var.set(list(self.fitting_models.keys())[0])
                self.update_model_parameters()
            
            messagebox.showinfo("Success", "Default models have been restored while preserving custom models.")
    
    def save_model(self, name_var, desc_text, param_text, formula_text, tree, dialog):
        """Save the current model details"""
        model_name = name_var.get().strip()
        if not model_name:
            messagebox.showwarning("Invalid Name", "Please enter a model name.")
            return
            
        # Parse parameters
        param_lines = param_text.get(1.0, tk.END).strip().split('\n')
        parameters = []
        for line in param_lines:
            if line.strip():
                parts = line.split(',', 1)
                if len(parts) != 2:
                    messagebox.showwarning("Invalid Parameter", 
                                         f"Parameter must be in format 'name, value': {line}")
                    return
                param_name = parts[0].strip()
                try:
                    param_value = float(parts[1].strip())
                    parameters.append((param_name, param_value))
                except ValueError:
                    messagebox.showwarning("Invalid Parameter Value", 
                                         f"Parameter value must be a number: {parts[1]}")
                    return
        
        formula = formula_text.get(1.0, tk.END).strip()
        if not formula:
            messagebox.showwarning("Invalid Formula", "Please enter a model formula.")
            return
        try:
            fitting.build_model_function(formula, [name for name, _ in parameters])
        except ValueError as e:
            messagebox.showwarning("Invalid Formula", f"The formula cannot be used: {e}")
            return
            
        # Check if this is a renamed model (selected item has a different name)
        old_name = None
        selected_item = None
        selection = tree.selection()
        if selection:
            selected_item = selection[0]
            old_name = tree.item(selected_item, 'text')
            
        if old_name and old_name != model_name:
            # Handle renaming - remove old name from the models dictionary
            self.fitting_models.pop(old_name, None)
        
        # Get description
        description = desc_text.get(1.0, tk.END).strip()
        
        # Save the model (explicitly saved models become part of the user's library)
        self.session_only_models.discard(model_name)
        if old_name:
            self.session_only_models.discard(old_name)
        self.fitting_models[model_name] = {
            "parameters": parameters,
            "formula": formula,
            "description": description
        }
        
        # Save to file
        self.save_fitting_models()
        
        # Update the tree: drop any other entry that already used this name
        # (it was overwritten), then rename the selected entry or add a new one
        for item in tree.get_children():
            if item != selected_item and tree.item(item, 'text') == model_name:
                tree.delete(item)
        if selected_item is not None:
            if old_name != model_name:
                tree.item(selected_item, text=model_name, values=(model_name,))
            target_item = selected_item
        else:  # New model
            target_item = tree.insert('', 'end', text=model_name, values=(model_name,))
            tree.selection_set(target_item)
            tree.focus(target_item)
        tree.see(target_item)
            
        self.model_dropdown['values'] = sorted(list(self.fitting_models.keys()))
        
        # If the active model was renamed or edited, refresh the fitting panel
        current = self.fitting_model_var.get()
        if old_name and old_name != model_name and old_name == current:
            self.fitting_model_var.set(model_name)
            self.update_model_parameters()
        elif model_name == current:
            self.update_model_parameters()
            
        messagebox.showinfo("Model Saved", f"Model '{model_name}' has been saved.")
    
    def generate_model_function(self, model_name):
        """Generate a callable function based on the model formula"""
        model_info = self.fitting_models.get(model_name, {})
        parameters = [p[0] for p in model_info.get("parameters", [])]
        try:
            return fitting.build_model_function(model_info.get("formula", ""), parameters)
        except Exception as e:
            print(f"Error generating model function: {e}")
            return None
    
    def setup_colors_tab(self):
        frame = self.colors_tab
        # --- Color management group ---
        color_mgmt_grp = ttk.LabelFrame(frame, text="Color Management", padding=6)
        color_mgmt_grp.pack(fill='x', padx=6, pady=(8,4))
        ttk.Button(color_mgmt_grp, text="Manage Colors & Palettes", command=self.manage_colors_palettes).pack(fill='x', pady=2)
        # --- Single color group ---
        single_grp = ttk.LabelFrame(frame, text="Single Data Color", padding=6)
        single_grp.pack(fill='x', padx=6, pady=4)
        # Don't reinitialize single_color_var which already exists and has been set with preferences
        tk.Label(single_grp, text="Single Data Color:").pack(anchor="w")
        self.single_color_dropdown = ttk.Combobox(single_grp, textvariable=self.single_color_var, values=list(self.custom_colors.keys()))
        self.single_color_dropdown.pack(fill='x', pady=2)
        # Add preview canvas for single color
        self.single_color_preview = tk.Canvas(single_grp, width=60, height=20, highlightthickness=0, bg='white')
        self.single_color_preview.pack(pady=(0, 8))
        def update_single_color_preview(event=None):
            self.single_color_preview.delete('all')
            name = self.single_color_var.get()
            hexcode = self.custom_colors.get(name)
            if hexcode:
                self.single_color_preview.create_rectangle(10, 2, 50, 18, fill=hexcode, outline='black')
        self.single_color_dropdown.bind('<<ComboboxSelected>>', update_single_color_preview)
        update_single_color_preview()
        # --- Palette group ---
        palette_grp = ttk.LabelFrame(frame, text="Group Palette", padding=6)
        palette_grp.pack(fill='x', padx=6, pady=4)
        # No need to re-initialize self.palette_var as it's already set in __init__
        tk.Label(palette_grp, text="Group Palette:").pack(anchor="w")
        self.palette_dropdown = ttk.Combobox(palette_grp, textvariable=self.palette_var, values=list(self.custom_palettes.keys()))
        self.palette_dropdown.pack(fill='x', pady=2)
        # Add preview canvas for palette
        self.palette_preview = tk.Canvas(palette_grp, height=20, highlightthickness=0, bg='white')
        self.palette_preview.pack(fill='x', pady=(0, 8))
        def update_palette_preview(event=None):
            self.palette_preview.delete('all')
            name = self.palette_var.get()
            colors = self.custom_palettes.get(name, [])
            for i, hexcode in enumerate(colors):
                x0 = 5 + i*14
                x1 = x0 + 12
                self.palette_preview.create_rectangle(x0, 2, x1, 18, fill=hexcode, outline='black')
        self.palette_dropdown.bind('<<ComboboxSelected>>', update_palette_preview)
        update_palette_preview()
        
        # --- Outline color group ---
        outline_grp = ttk.LabelFrame(frame, text="Outline Color", padding=6)
        outline_grp.pack(fill='x', padx=6, pady=4)
        tk.Label(outline_grp, text="Set the outline color for bar, box, and violin plots:").pack(anchor="w")
        
        # Radio buttons for outline color options
        outline_colors_frame = tk.Frame(outline_grp)
        outline_colors_frame.pack(fill='x', pady=4)
        
        ttk.Radiobutton(outline_colors_frame, text="Black", variable=self.outline_color_var, value="black").pack(anchor="w")
        ttk.Radiobutton(outline_colors_frame, text="Gray", variable=self.outline_color_var, value="gray").pack(anchor="w")
        ttk.Radiobutton(outline_colors_frame, text="As set", variable=self.outline_color_var, value="as_set").pack(anchor="w")
        ttk.Radiobutton(outline_colors_frame, text="White", variable=self.outline_color_var, value="white").pack(anchor="w")

    def update_color_palette_dropdowns(self):
        self.single_color_dropdown['values'] = list(self.custom_colors.keys())
        if self.single_color_var.get() not in self.custom_colors and self.custom_colors:
            self.single_color_var.set(list(self.custom_colors.keys())[0])
        self.palette_dropdown['values'] = list(self.custom_palettes.keys())
        if self.palette_var.get() not in self.custom_palettes and self.custom_palettes:
            self.palette_var.set(list(self.custom_palettes.keys())[0])
        
        # Also update settings dropdowns if they exist
        if hasattr(self, 'settings_single_color_dropdown'):
            self.settings_single_color_dropdown['values'] = list(self.custom_colors.keys())
        if hasattr(self, 'settings_palette_dropdown'):
            self.settings_palette_dropdown['values'] = list(self.custom_palettes.keys())

    def _update_strip_color_ui(self):
        """Update stripplot color UI based on selected mode."""
        try:
            mode = self.strip_color_mode_var.get()
        except (AttributeError, tk.TclError):
            return

        # Handle the settings dialog widgets if they exist and are valid
        if hasattr(self, 'strip_color_combo') and hasattr(self, 'strip_color_button'):
            try:
                # Check if widgets still exist (not destroyed)
                if self.strip_color_combo.winfo_exists() and self.strip_color_button.winfo_exists():
                    if mode == 'Custom':
                        self.strip_color_button.grid(row=3, column=2, columnspan=2, sticky="w", padx=2, pady=1)
                    else:
                        self.strip_color_button.grid_remove()
            except (tk.TclError, AttributeError):
                # Widget likely destroyed or not yet initialized
                pass

        # List of frames that contain stripplot options
        frames = []
        if hasattr(self, 'bar_options_frame'): frames.append(self.bar_options_frame)
        if hasattr(self, 'box_options_frame'): frames.append(self.box_options_frame)
        if hasattr(self, 'violin_options_frame'): frames.append(self.violin_options_frame)
        
        for frame in frames:
            try:
                if frame.winfo_exists() and hasattr(frame, 'strip_color_button'):
                    btn = getattr(frame, 'strip_color_button')
                    if btn.winfo_exists():
                        if mode == 'Custom':
                            # Determine start_row based on frame type
                            if frame == getattr(self, 'bar_options_frame', None):
                                start_row = 2
                            elif frame == getattr(self, 'violin_options_frame', None):
                                start_row = 1
                            else: # box_options_frame
                                start_row = 0
                            
                            # The Choose button should be on the Jitter row
                            btn.grid(row=start_row+3, column=2, columnspan=2, sticky="w", padx=(4,2), pady=1)
                        else:
                            btn.grid_remove()
            except (tk.TclError, AttributeError):
                continue
    
    def _choose_strip_color(self):
        """Open color chooser for stripplot custom color."""
        from tkinter import colorchooser
        color = colorchooser.askcolor(initialcolor=self.strip_custom_color_var.get())
        if color[1]:  # User didn't cancel
            self.strip_custom_color_var.set(color[1])

    def create_dropdown(self, parent, label_text, attr_name):
        tk.Label(parent, text=label_text).pack()
        var = tk.StringVar()
        dropdown = ttk.Combobox(parent, textvariable=var)
        dropdown.pack()
        setattr(self, f"{attr_name}_var", var)
        setattr(self, f"{attr_name}_dropdown", dropdown)

    def add_labeled_entry(self, parent, label):
        tk.Label(parent, text=label).pack()
        entry = ttk.Entry(parent)
        entry.pack()
        return entry

    def load_file(self, file_path=None):
        """Load a data file (Excel/CSV/TSV) either from a provided path or by prompting the user."""
        if file_path is None:
            file_path = filedialog.askopenfilename(filetypes=[
                ("All supported", "*.xlsx *.xls *.csv *.tsv *.txt"),
                ("Excel Files", "*.xlsx *.xls"),
                ("CSV files", "*.csv"),
                ("TSV files", "*.tsv *.txt"),
                ("All files", "*.*"),
            ])

        if file_path:
            lower_path = file_path.lower()
            if lower_path.endswith('.csv') or lower_path.endswith('.tsv') or lower_path.endswith('.txt'):
                # Delegate to the unified loader for delimited text files
                self.process_excel_file(file_path)
                return

            self.excel_file = file_path
            xls = pd.ExcelFile(self.excel_file)
            # Filter out sheets starting with underscore as they're meant for internal use
            visible_sheets = [sheet for sheet in xls.sheet_names if not str(sheet).startswith('_')]
            self.sheet_dropdown['values'] = visible_sheets

            # Select 'export' sheet if it's in the visible sheets, otherwise select first visible sheet
            if visible_sheets and "export" in visible_sheets:
                self.sheet_var.set("export")
            elif visible_sheets:
                self.sheet_var.set(visible_sheets[0])
            else:
                # If there are no visible sheets (unlikely, but possible), show a message
                messagebox.showinfo("No Visible Sheets", "This Excel file only contains hidden sheets (starting with '_').")

            self.load_sheet()

    def load_sheet(self, event=None):
        try:
            # Store previous X and Y axis labels to check if they were from previous sheet columns
            old_xlabel = self.xlabel_entry.get() if hasattr(self, 'xlabel_entry') else ''
            old_ylabel = self.ylabel_entry.get() if hasattr(self, 'ylabel_entry') else ''
            old_columns = list(self.df.columns) if self.df is not None else []
            
            selected_sheet = self.sheet_var.get()
            
            if selected_sheet == 'Raw Embedded Data':
                # Load the raw data
                if hasattr(self, 'raw_df') and self.raw_df is not None:
                    self.df = self.raw_df.copy()
                    
                    # Store the current modifications (to restore later)
                    self._stored_renames = self.xaxis_renames.copy() if hasattr(self, 'xaxis_renames') else {}
                    self._stored_excluded = self.excluded_x_values.copy() if hasattr(self, 'excluded_x_values') else set()
                    self._stored_order = self.xaxis_order.copy() if hasattr(self, 'xaxis_order') else []
                    
                    # When switching to raw data, temporarily clear all modifications
                    # so the plot and dialogs show the original data
                    self.xaxis_renames = {}
                    self.excluded_x_values = set()
                    self.xaxis_order = []
                    self.current_sheet_type = 'raw'
            elif selected_sheet == 'Modified Embedded Data':
                # Load the modified data
                if hasattr(self, 'modified_df') and self.modified_df is not None:
                    self.df = self.modified_df.copy()
                elif hasattr(self, 'df') and self.df is not None and hasattr(self, 'raw_df'):
                    # If we don't have a modified dataframe yet, create one from the current df
                    self.modified_df = self.df.copy()
                    # We're already using the current df, so no need to reassign
                
                # If we're switching back from raw data, restore the saved modifications
                if hasattr(self, '_stored_renames') and self.current_sheet_type == 'raw':
                    self.xaxis_renames = self._stored_renames.copy()
                    self.excluded_x_values = self._stored_excluded.copy()
                    self.xaxis_order = self._stored_order.copy()
                
                self.current_sheet_type = 'modified'
            elif selected_sheet not in ['Raw Embedded Data', 'Modified Embedded Data']:
                # Load from file for normal sheets (Excel/CSV/TSV)
                _src = getattr(self, 'excel_file', '') or ''
                _src_lower = _src.lower()
                if _src_lower.endswith(('.csv', '.tsv', '.txt')):
                    self.df, _ = read_delimited(_src)
                else:
                    self.df = pd.read_excel(self.excel_file, sheet_name=selected_sheet, dtype=object)
                # When loading a new sheet, create a raw copy and initialize modifications
                self.raw_df = self.df.copy()
                self.modified_df = self.df.copy()
                self.xaxis_renames = {}
                self.excluded_x_values = set()
                self.xaxis_order = []
                self.current_sheet_type = 'external'
            
            # Flag to indicate if labels should be reset due to sheet change
            reset_labels = (old_xlabel in old_columns or not old_xlabel) and \
                           (old_ylabel in old_columns or not old_ylabel)
            
            self.update_columns(reset_labels=reset_labels)
            if not hasattr(self, 'xaxis_order'):
                self.xaxis_order = []
            
            # Initialize excluded values if not already done
            if not hasattr(self, 'excluded_x_values'):
                self.excluded_x_values = set()
                
        except Exception as e:
            messagebox.showerror("Error", f"Failed to load sheet: {e}")

    def update_columns(self, reset_labels=False):
        columns = list(self.df.columns)
        
        # Update dropdown values
        self.xaxis_dropdown['values'] = columns
        self.group_dropdown['values'] = ['None'] + columns
        if hasattr(self, 'subject_dropdown'):
            self.subject_dropdown['values'] = [NO_SUBJECT] + columns
        self.subject_col_var.set(NO_SUBJECT)
        
        # Reset selections when switching sheets
        self.xaxis_var.set('')  # Clear X-axis selection
        self.group_var.set('None')  # Reset group selection to None
        
        # Reset axis labels if coming from a different sheet
        if reset_labels:
            if hasattr(self, 'xlabel_entry'):
                self.xlabel_entry.delete(0, tk.END)
            if hasattr(self, 'ylabel_entry'):
                self.ylabel_entry.delete(0, tk.END)
        
        # Clear Y-axis checkboxes
        for cb in self.value_checkbuttons:
            cb.destroy()
        self.value_vars.clear()
        
        # Recreate value column checkboxes
        for col in columns:
            var = tk.BooleanVar()
            var.trace_add('write', lambda *args, c=col: self.update_y_axis_label(c))
            cb = ttk.Checkbutton(self.value_vars_inner_frame, text=col, variable=var)
            cb.pack(anchor='w')
            self.value_vars.append((var, col))
            self.value_checkbuttons.append(cb)

    def update_x_axis_label(self, *args):
        """Update the X-axis label entry with the selected column name."""
        if hasattr(self, 'xlabel_entry') and self.xaxis_var.get():
            # Only update if the field is empty or matches a previous column name
            current_label = self.xlabel_entry.get()
            if not current_label or current_label in self.df.columns:
                self.xlabel_entry.delete(0, tk.END)
                self.xlabel_entry.insert(0, self.xaxis_var.get())
    
    def update_y_axis_label(self, column):
        """Update the Y-axis label entry with the selected Y column name."""
        if hasattr(self, 'ylabel_entry'):
            # Get the first selected Y column
            selected_y_cols = [col for var, col in self.value_vars if var.get()]
            if selected_y_cols:
                # Only update if the field is empty or matches a previous column name
                current_label = self.ylabel_entry.get()
                if not current_label or current_label in self.df.columns:
                    self.ylabel_entry.delete(0, tk.END)
                    self.ylabel_entry.insert(0, selected_y_cols[0])

    def open_error_col_mapping(self):
        """Open a dialog to map each selected Y column to its error column."""
        if self.df is None:
            messagebox.showerror("Error", "Load a data file first.")
            return

        x_col = self.xaxis_var.get()
        value_cols = [col for var, col in self.value_vars if var.get() and col != x_col]
        if not value_cols:
            messagebox.showerror("Error", "Select at least one Y-axis column first.")
            return

        all_columns = list(self.df.columns)

        # Parse existing mapping
        import json
        existing_map = {}
        raw = self.xy_error_col_map_var.get().strip()
        if raw:
            try:
                existing_map = json.loads(raw)
            except Exception:
                existing_map = {}
        # Backward compat: if no map but single error_col set, use it for first Y col
        if not existing_map and self.xy_error_col_var.get():
            existing_map = {value_cols[0]: self.xy_error_col_var.get()}

        win = tk.Toplevel(self.root)
        win.title("Map Error Columns")
        win.transient(self.root)
        win.grab_set()

        ttk.Label(win, text="Assign an error column to each Y column:").pack(padx=10, pady=(10, 5))
        ttk.Label(win, text="When 'Precomputed err' is enabled, error bars are drawn from these\n"
                            "columns instead of computing SD/SEM from raw data.\n"
                            "This is useful when plotting summarized data (e.g. means with\n"
                            "pre-calculated error) rather than raw replicate values.",
                 foreground='gray', justify='left').pack(padx=10, pady=(0, 5))

        scroll_frame = ttk.Frame(win)
        scroll_frame.pack(fill='both', expand=True, padx=10, pady=5)
        canvas = tk.Canvas(scroll_frame, height=300, width=500)
        scrollbar = ttk.Scrollbar(scroll_frame, orient="vertical", command=canvas.yview)
        inner = ttk.Frame(canvas)
        inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=inner, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        col_vars = {}
        for yc in value_cols:
            row = ttk.Frame(inner)
            row.pack(fill='x', pady=2)
            ttk.Label(row, text=yc, width=25, anchor="w").pack(side="left", padx=(0, 8))
            var = tk.StringVar(value=existing_map.get(yc, ''))
            cb = ttk.Combobox(row, textvariable=var, values=[''] + all_columns, width=25, state="readonly")
            cb.pack(side="left")
            col_vars[yc] = var

        def _save():
            mapping = {yc: var.get() for yc, var in col_vars.items() if var.get()}
            self.xy_error_col_map_var.set(json.dumps(mapping))
            # Also update backward-compat single var
            if len(mapping) == 1:
                self.xy_error_col_var.set(list(mapping.values())[0])
            elif mapping:
                self.xy_error_col_var.set('')
            win.destroy()

        btn_row = ttk.Frame(win)
        btn_row.pack(fill='x', padx=10, pady=(5, 10))
        ttk.Button(btn_row, text="Cancel", command=win.destroy).pack(side='right', padx=(4, 0))
        ttk.Button(btn_row, text="Save", command=_save).pack(side='right')

        win.update_idletasks()
        win.geometry(f"+{(win.winfo_screenwidth() - win.winfo_width()) // 2}+{(win.winfo_screenheight() - win.winfo_height()) // 2}")
    
    def modify_x_categories(self):
        """Opens a dialog to modify X-axis categories (rename and reorder)."""
        if self.df is None or not self.xaxis_var.get():
            messagebox.showerror("Error", "Load a file and select an X-axis first.")
            return
            
        # Check if we're working with raw data and give options to the user
        if hasattr(self, 'current_sheet_type') and self.current_sheet_type == 'raw':
            result = messagebox.askyesnocancel("Raw Data Selected", 
                "You are viewing raw data. What would you like to do?\n\n" +
                "Yes: Start over with fresh modifications based on raw data\n" +
                "No: Continue with existing modifications\n" +
                "Cancel: Don't modify data")
            
            if result is None:  # Cancel
                return
                
            if result:  # Yes - start over with raw data
                # Clear any existing modifications but keep working with raw data for now
                # We'll switch to modified view after making changes
                self.xaxis_renames = {}
                self.excluded_x_values = set()
                self.xaxis_order = []
                # We'll update modified_df after changes are made
            else:  # No - continue with existing modifications
                # Switch to modified data and restore existing modifications
                if hasattr(self, 'sheet_var') and 'Modified Embedded Data' in self.sheet_dropdown['values']:
                    self.sheet_var.set('Modified Embedded Data')
                    self.load_sheet()
        
        x_col = self.xaxis_var.get()
        
        # Get original values from dataframe
        all_df_values = list(pd.unique(self.df[x_col].dropna()))
        
        # If we don't have existing excluded values, create an empty set
        if not hasattr(self, 'excluded_x_values'):
            self.excluded_x_values = set()
        
        # Create the dialog window
        modify_window = tk.Toplevel(self.root)
        modify_window.title("Modify X Categories")
        modify_window.geometry("650x500")
        modify_window.resizable(True, True)
        
        # Add main frame with padding
        main_frame = tk.Frame(modify_window, padx=10, pady=10)
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # Add explanation text
        explanation = "Modify X-axis categories: rename labels, reorder items, or exclude them from the plot."
        tk.Label(main_frame, text=explanation, justify=tk.LEFT).pack(anchor="w", pady=(0, 10))
        
        # Create frame for the listbox and edit panel
        list_frame = tk.Frame(main_frame)
        list_frame.pack(fill=tk.BOTH, expand=True, pady=5)
        
        # Create a listbox with scrollbar (left side)
        listbox_frame = tk.Frame(list_frame)
        listbox_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        
        scrollbar = tk.Scrollbar(listbox_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # Create the listbox
        listbox = tk.Listbox(listbox_frame, selectmode=tk.SINGLE, height=15, width=40)
        listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        
        # Connect scrollbar to listbox
        listbox.config(yscrollcommand=scrollbar.set)
        scrollbar.config(command=listbox.yview)
        
        # Create edit panel (right side)
        edit_frame = tk.Frame(list_frame, padx=10)
        edit_frame.pack(side=tk.LEFT, fill=tk.Y)
        
        # Create button frame (for reordering buttons)
        button_frame = tk.Frame(edit_frame)
        button_frame.pack(side=tk.TOP, fill=tk.Y, pady=(0, 15))
        
        # Organize values: first display values in existing order, then any remaining values
        display_order = []
        display_values = {}
        original_values = []
        
        # Map displayed values (for renamed items)
        for val in all_df_values:
            display_val = self.xaxis_renames.get(val, val)
            display_values[val] = display_val
        
        # Start with values that are already ordered (if any)
        if hasattr(self, 'xaxis_order') and self.xaxis_order:
            # Include values that are in both the dataframe and our existing order
            for val in self.xaxis_order:
                # Map renamed values back to original values
                orig_val = None
                for k, v in self.xaxis_renames.items():
                    if v == val and k in all_df_values:
                        orig_val = k
                        break
                # If it's not a renamed value, check if it's directly in the dataframe
                if orig_val is None and val in all_df_values:
                    orig_val = val
                    
                if orig_val is not None and orig_val in all_df_values:
                    display_order.append(display_values.get(orig_val, str(orig_val)))
                    original_values.append(orig_val)
        
        # Add any remaining values from the dataframe that aren't already in display_order
        for val in all_df_values:
            display_val = display_values.get(val, str(val))
            if val not in [ov for ov in original_values]:
                display_order.append(display_val)
                original_values.append(val)
        
        # Populate the listbox
        for i, item in enumerate(display_order):
            # Mark excluded items with an asterisk
            if original_values[i] in self.excluded_x_values:
                listbox.insert(tk.END, f"* {item}")
            else:
                listbox.insert(tk.END, item)
        
        # Select the first item if available
        if listbox.size() > 0:
            listbox.selection_set(0)
        
        # Variables for the edit panel
        selected_index = tk.IntVar(value=-1)
        original_value_var = tk.StringVar()
        display_value_var = tk.StringVar()
        include_var = tk.BooleanVar(value=True)
        
        # Labels for the edit panel
        tk.Label(edit_frame, text="Original Value:").pack(anchor="w", pady=(0, 2))
        original_label = tk.Label(edit_frame, textvariable=original_value_var, wraplength=150)
        original_label.pack(anchor="w", pady=(0, 10))
        
        tk.Label(edit_frame, text="Display Value:").pack(anchor="w", pady=(0, 2))
        display_entry = tk.Entry(edit_frame, textvariable=display_value_var, width=20)
        display_entry.pack(anchor="w", pady=(0, 10))
        
        # Callback function to update when checkbox is changed
        def on_include_change():
            update_listbox_item()
            
        include_check = ttk.Checkbutton(edit_frame, text="Include in plot", variable=include_var, command=on_include_change)
        include_check.pack(anchor="w", pady=(0, 10))
        
        # Function to update the edit panel when a listbox item is selected
        def on_select(event):
            selection = listbox.curselection()
            if not selection:
                return
                
            idx = selection[0]
            selected_index.set(idx)
            
            # Get the original value and current display value
            orig_val = original_values[idx]
            original_value_var.set(str(orig_val))
            
            # Set the display value (either renamed or original)
            display_val = self.xaxis_renames.get(orig_val, str(orig_val))
            display_value_var.set(str(display_val))
            
            # Set the include checkbox
            include_var.set(orig_val not in self.excluded_x_values)
        
        # Function to update the listbox item when display value or inclusion changes
        def update_listbox_item():
            idx = selected_index.get()
            if idx < 0 or idx >= len(original_values):
                return
                
            # Get the original value
            orig_val = original_values[idx]
            
            # Update the display in the listbox
            display_text = display_value_var.get()
            if not include_var.get():
                listbox.delete(idx)
                listbox.insert(idx, f"* {display_text}")
            else:
                listbox.delete(idx)
                listbox.insert(idx, display_text)
                
            # Reselect the item
            listbox.selection_clear(0, tk.END)
            listbox.selection_set(idx)
            listbox.see(idx)
        
        # Bind the listbox selection event
        listbox.bind('<<ListboxSelect>>', on_select)
        
        # Apply button for the current edit
        def apply_current_edit():
            idx = selected_index.get()
            if idx < 0 or idx >= len(original_values):
                return
                
            update_listbox_item()
        
        ttk.Button(edit_frame, text="Apply Edit", command=apply_current_edit).pack(pady=(5, 15))
        
        # Add reordering buttons
        ttk.Label(button_frame, text="Reorder:").pack(anchor="w")
        ttk.Button(button_frame, text="Move Up", command=lambda: move_up()).pack(fill="x", pady=2)
        ttk.Button(button_frame, text="Move Down", command=lambda: move_down()).pack(fill="x", pady=2)
        
        # Function to move an item up in the list
        def move_up():
            selected_idx = listbox.curselection()
            if not selected_idx or selected_idx[0] == 0:
                return
            
            idx = selected_idx[0]
            item = listbox.get(idx)
            orig_val = original_values[idx]
            
            # Remove from current position
            listbox.delete(idx)
            original_values.pop(idx)
            
            # Insert at new position
            new_idx = idx - 1
            listbox.insert(new_idx, item)
            original_values.insert(new_idx, orig_val)
            
            # Select the moved item
            listbox.selection_clear(0, tk.END)
            listbox.selection_set(new_idx)
            listbox.see(new_idx)
        
        # Function to move an item down in the list
        def move_down():
            selected_idx = listbox.curselection()
            if not selected_idx or selected_idx[0] == listbox.size() - 1:
                return
            
            idx = selected_idx[0]
            item = listbox.get(idx)
            orig_val = original_values[idx]
            
            # Remove from current position
            listbox.delete(idx)
            original_values.pop(idx)
            
            # Insert at new position
            new_idx = idx + 1
            listbox.insert(new_idx, item)
            original_values.insert(new_idx, orig_val)
            
            # Select the moved item
            listbox.selection_clear(0, tk.END)
            listbox.selection_set(new_idx)
            listbox.see(new_idx)
        
        # Add control buttons at the bottom
        control_frame = tk.Frame(main_frame)
        control_frame.pack(fill=tk.X, pady=(10, 0))
        
        def save_changes():
            # Clear existing settings
            self.xaxis_renames = {}
            self.excluded_x_values = set()
            self.xaxis_order = []
            
            # Process each item in the listbox
            for i in range(listbox.size()):
                # Get the display text (remove asterisk if present)
                display_text = str(listbox.get(i))
                is_excluded = display_text.startswith("* ")
                if is_excluded:
                    display_text = display_text[2:]  # Remove the "* " prefix
                
                # Get the original value
                orig_val = original_values[i]
                
                # Handle excluded values
                if is_excluded:
                    self.excluded_x_values.add(orig_val)
                    continue
                
                # Add to the order list
                self.xaxis_order.append(display_text)
                
                # Handle renamed values
                if str(display_text) != str(orig_val):
                    # Try to preserve numerical types
                    try:
                        if isinstance(orig_val, (int, float)) and display_text.replace('.', '', 1).isdigit():
                            if '.' in display_text:
                                display_text = float(display_text)
                            else:
                                display_text = int(display_text)
                    except (ValueError, AttributeError):
                        pass  # Keep as string if conversion fails
                    
                    self.xaxis_renames[orig_val] = display_text
            
            # Make sure we have both raw and modified data frames
            if not hasattr(self, 'raw_df') or self.raw_df is None:
                self.raw_df = self.df.copy()
                
            # Apply the changes to create the modified DataFrame
            x_col = self.xaxis_var.get()
            if x_col:
                # Determine which dataframe to start with based on current view
                if hasattr(self, 'current_sheet_type') and self.current_sheet_type == 'raw':
                    # If we're in raw data view and modifying, start with the raw data
                    base_df = self.raw_df.copy()
                else:
                    # Otherwise use the current df
                    base_df = self.df.copy()
                
                # Apply renames to this column
                if x_col in base_df.columns:
                    for orig_val, new_val in self.xaxis_renames.items():
                        # Replace the values in the dataframe
                        base_df.loc[base_df[x_col] == orig_val, x_col] = new_val
                    
                    # Store as the modified dataframe
                    self.modified_df = base_df
                    self.df = base_df.copy()
                    
            # Always switch to modified data view after saving changes
            if hasattr(self, 'sheet_var') and 'Modified Embedded Data' in self.sheet_dropdown['values']:
                self.sheet_var.set('Modified Embedded Data')
                self.current_sheet_type = 'modified'
            
            # Update the sheet options to include both data types if not already there
            if hasattr(self, 'sheet_dropdown'):
                if 'Raw Embedded Data' not in self.sheet_dropdown['values'] or \
                   'Modified Embedded Data' not in self.sheet_dropdown['values']:
                    # Add the embedded data options
                    current_options = list(self.sheet_dropdown['values'])
                    if 'Embedded Data' in current_options:
                        current_options.remove('Embedded Data')
                    if 'Raw Embedded Data' not in current_options:
                        current_options.append('Raw Embedded Data')
                    if 'Modified Embedded Data' not in current_options:
                        current_options.append('Modified Embedded Data')
                    self.sheet_dropdown['values'] = current_options
                    # Set to Modified Embedded Data
                    self.sheet_var.set('Modified Embedded Data')
            
            # Record that we're currently working with modified data
            self.current_sheet_type = 'modified'
            
            modify_window.destroy()
        
        def cancel():
            modify_window.destroy()
        
        # Add save and cancel buttons
        ttk.Button(control_frame, text="Cancel", command=cancel).pack(side=tk.RIGHT, padx=5)
        ttk.Button(control_frame, text="Apply Changes", command=save_changes).pack(side=tk.RIGHT, padx=5)

    def rename_x_labels(self):
        """Opens a dialog to rename X-axis labels using a listbox interface."""
        if self.df is None or not self.xaxis_var.get():
            messagebox.showerror("Error", "Load a file and select an X-axis first.")
            return
        
        x_col = self.xaxis_var.get()
        
        # Get original values from dataframe
        all_df_values = list(pd.unique(self.df[x_col].dropna()))
        
        # If we don't have existing excluded values, create an empty set
        if not hasattr(self, 'excluded_x_values'):
            self.excluded_x_values = set()
        
        # Create the dialog window
        rename_window = tk.Toplevel(self.root)
        rename_window.title("Rename X Labels")
        rename_window.geometry("500x450")
        rename_window.resizable(True, True)
        
        # Add main frame with padding
        main_frame = ttk.Frame(rename_window, padding=10)
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # Add explanation text
        explanation = "Select an item to edit its display name or to exclude it from the plot."
        ttk.Label(main_frame, text=explanation, justify=tk.LEFT).pack(anchor="w", pady=(0, 10))
        
        # Create frame for the listbox and edit panel
        list_frame = tk.Frame(main_frame)
        list_frame.pack(fill=tk.BOTH, expand=True, pady=5)
        
        # Create a listbox with scrollbar (left side)
        listbox_frame = tk.Frame(list_frame)
        listbox_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        
        scrollbar = tk.Scrollbar(listbox_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # Create the listbox
        listbox = tk.Listbox(listbox_frame, selectmode=tk.SINGLE, height=15, width=40)
        listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        
        # Connect scrollbar to listbox
        listbox.config(yscrollcommand=scrollbar.set)
        scrollbar.config(command=listbox.yview)
        
        # Create edit panel (right side)
        edit_frame = tk.Frame(list_frame, padx=10)
        edit_frame.pack(side=tk.LEFT, fill=tk.Y)
        
        # Organize values: first display values in existing order, then any remaining values
        display_order = []
        display_values = {}
        original_values = []
        
        # Map displayed values (for renamed items)
        for val in all_df_values:
            display_val = self.xaxis_renames.get(val, val)
            display_values[val] = display_val
        
        # Start with values that are already ordered (if any)
        if hasattr(self, 'xaxis_order') and self.xaxis_order:
            # Include values that are in both the dataframe and our existing order
            for val in self.xaxis_order:
                # Map renamed values back to original values
                orig_val = None
                for k, v in self.xaxis_renames.items():
                    if v == val and k in all_df_values:
                        orig_val = k
                        break
                # If it's not a renamed value, check if it's directly in the dataframe
                if orig_val is None and val in all_df_values:
                    orig_val = val
                    
                if orig_val is not None and orig_val in all_df_values:
                    display_order.append(display_values.get(orig_val, str(orig_val)))
                    original_values.append(orig_val)
        
        # Add any remaining values from the dataframe that aren't already in display_order
        for val in all_df_values:
            display_val = display_values.get(val, str(val))
            if val not in [ov for ov in original_values]:
                display_order.append(display_val)
                original_values.append(val)
        
        # Populate the listbox
        for i, item in enumerate(display_order):
            # Mark excluded items with an asterisk
            if original_values[i] in self.excluded_x_values:
                listbox.insert(tk.END, f"* {item}")
            else:
                listbox.insert(tk.END, item)
        
        # Select the first item if available
        if listbox.size() > 0:
            listbox.selection_set(0)
        
        # Variables for the edit panel
        selected_index = tk.IntVar(value=-1)
        original_value_var = tk.StringVar()
        display_value_var = tk.StringVar()
        include_var = tk.BooleanVar(value=True)
        
        # Labels for the edit panel
        tk.Label(edit_frame, text="Original Value:").pack(anchor="w", pady=(0, 2))
        original_label = tk.Label(edit_frame, textvariable=original_value_var, wraplength=150)
        original_label.pack(anchor="w", pady=(0, 10))
        
        tk.Label(edit_frame, text="Display Value:").pack(anchor="w", pady=(0, 2))
        display_entry = tk.Entry(edit_frame, textvariable=display_value_var, width=20)
        display_entry.pack(anchor="w", pady=(0, 10))
        
        include_check = ttk.Checkbutton(edit_frame, text="Include in plot", variable=include_var, command=update_listbox_item)
        include_check.pack(anchor="w", pady=(0, 10))
        
        # Function to update the edit panel when a listbox item is selected
        def on_select(event):
            selection = listbox.curselection()
            if not selection:
                return
                
            idx = selection[0]
            selected_index.set(idx)
            
            # Get the original value and current display value
            orig_val = original_values[idx]
            original_value_var.set(str(orig_val))
            
            # Set the display value (either renamed or original)
            display_val = self.xaxis_renames.get(orig_val, str(orig_val))
            display_value_var.set(str(display_val))
            
            # Set the include checkbox
            include_var.set(orig_val not in self.excluded_x_values)
        
        # Function to update the listbox item when display value or inclusion changes
        def update_listbox_item():
            idx = selected_index.get()
            if idx < 0 or idx >= len(original_values):
                return
                
            # Get the original value
            orig_val = original_values[idx]
            
            # Update the display in the listbox
            display_text = display_value_var.get()
            if not include_var.get():
                listbox.delete(idx)
                listbox.insert(idx, f"* {display_text}")
            else:
                listbox.delete(idx)
                listbox.insert(idx, display_text)
                
            # Reselect the item
            listbox.selection_clear(0, tk.END)
            listbox.selection_set(idx)
            listbox.see(idx)
        
        # Bind the listbox selection event
        listbox.bind('<<ListboxSelect>>', on_select)
        
        # Apply button for the current edit
        def apply_current_edit():
            idx = selected_index.get()
            if idx < 0 or idx >= len(original_values):
                return
                
            update_listbox_item()
        
        ttk.Button(edit_frame, text="Apply Edit", command=apply_current_edit).pack(pady=(10, 0))
        
        # Add control buttons at the bottom
        control_frame = tk.Frame(main_frame)
        control_frame.pack(fill=tk.X, pady=(10, 0))
        
        def save_renames():
            # Clear existing settings
            self.xaxis_renames = {}
            self.excluded_x_values = set()
            self.xaxis_order = []
            
            # Process each item in the listbox
            for i in range(listbox.size()):
                # Get the display text (remove asterisk if present)
                display_text = str(listbox.get(i))
                is_excluded = display_text.startswith("* ")
                if is_excluded:
                    display_text = display_text[2:]  # Remove the "* " prefix
                
                # Get the original value
                orig_val = original_values[i]
                
                # Handle excluded values
                if is_excluded:
                    self.excluded_x_values.add(orig_val)
                    continue
                
                # Add to the order list
                self.xaxis_order.append(display_text)
                
                # Handle renamed values
                if str(display_text) != str(orig_val):
                    # Try to preserve numerical types
                    try:
                        if isinstance(orig_val, (int, float)) and display_text.replace('.', '', 1).isdigit():
                            if '.' in display_text:
                                display_text = float(display_text)
                            else:
                                display_text = int(display_text)
                    except (ValueError, AttributeError):
                        pass  # Keep as string if conversion fails
                    
                    self.xaxis_renames[orig_val] = display_text
            
            rename_window.destroy()
        
        def cancel():
            rename_window.destroy()
        
        # Add save and cancel buttons
        tk.Button(control_frame, text="Cancel", command=cancel).pack(side=tk.RIGHT, padx=5)
        ttk.Button(control_frame, text="Apply Changes", command=save_renames).pack(side=tk.RIGHT, padx=5)
    
    def reorder_x_categories(self):
        """Opens a dialog to reorder X-axis categories using a listbox for more reliable reordering."""
        if self.df is None or not self.xaxis_var.get():
            messagebox.showerror("Error", "Load a file and select an X-axis first.")
            return
        
        x_col = self.xaxis_var.get()
        
        # Get original values from dataframe
        all_df_values = list(pd.unique(self.df[x_col].dropna()))
        
        # Create the dialog window
        reorder_window = tk.Toplevel(self.root)
        reorder_window.title("Reorder X Categories")
        reorder_window.geometry("400x450")
        reorder_window.resizable(True, True)
        
        # Add main frame with padding
        main_frame = tk.Frame(reorder_window, padx=10, pady=10)
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # Add explanation text
        explanation = "Select an item and use the buttons to move it up or down in the list."
        tk.Label(main_frame, text=explanation, justify=tk.LEFT).pack(anchor="w", pady=(0, 10))
        
        # Create frame for the listbox and buttons
        list_frame = tk.Frame(main_frame)
        list_frame.pack(fill=tk.BOTH, expand=True, pady=5)
        
        # Create a listbox with scrollbar
        listbox_frame = tk.Frame(list_frame)
        listbox_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        
        scrollbar = tk.Scrollbar(listbox_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # Create the listbox
        listbox = tk.Listbox(listbox_frame, selectmode=tk.SINGLE, height=15, width=40)
        listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        
        # Connect scrollbar to listbox
        listbox.config(yscrollcommand=scrollbar.set)
        scrollbar.config(command=listbox.yview)
        
        # Create button frame
        button_frame = tk.Frame(list_frame)
        button_frame.pack(side=tk.LEFT, fill=tk.Y, padx=10)
        
        # Organize values: first display values in existing order, then any remaining values
        display_order = []
        display_values = {}
        original_values = []
        
        # If we don't have existing excluded values, create an empty set
        if not hasattr(self, 'excluded_x_values'):
            self.excluded_x_values = set()
            
        # Map displayed values (for renamed items)
        for val in all_df_values:
            if val in self.excluded_x_values:
                continue
            display_val = self.xaxis_renames.get(val, val)
            display_values[val] = display_val
        
        # Start with values that are already ordered (if any)
        if hasattr(self, 'xaxis_order') and self.xaxis_order:
            # Include values that are in both the dataframe and our existing order
            for val in self.xaxis_order:
                # Map renamed values back to original values
                orig_val = None
                for k, v in self.xaxis_renames.items():
                    if v == val and k in all_df_values:
                        orig_val = k
                        break
                # If it's not a renamed value, check if it's directly in the dataframe
                if orig_val is None and val in all_df_values:
                    orig_val = val
                    
                if orig_val is not None and orig_val in all_df_values and orig_val not in self.excluded_x_values:
                    display_order.append(display_values.get(orig_val, str(orig_val)))
                    original_values.append(orig_val)
        
        # Add any remaining values from the dataframe that aren't already in display_order
        for val in all_df_values:
            display_val = display_values.get(val, str(val))
            if display_val not in display_order and val not in self.excluded_x_values:
                display_order.append(display_val)
                original_values.append(val)
        
        # Populate the listbox
        for item in display_order:
            listbox.insert(tk.END, item)
        
        # Select the first item if available
        if listbox.size() > 0:
            listbox.selection_set(0)
        
        # Function to move an item up in the list
        def move_up():
            selected_idx = listbox.curselection()
            if not selected_idx or selected_idx[0] == 0:
                return
            
            idx = selected_idx[0]
            item = listbox.get(idx)
            orig_val = original_values[idx]
            
            # Remove from current position
            listbox.delete(idx)
            original_values.pop(idx)
            
            # Insert at new position
            new_idx = idx - 1
            listbox.insert(new_idx, item)
            original_values.insert(new_idx, orig_val)
            
            # Select the moved item
            listbox.selection_clear(0, tk.END)
            listbox.selection_set(new_idx)
            listbox.see(new_idx)
        
        # Function to move an item down in the list
        def move_down():
            selected_idx = listbox.curselection()
            if not selected_idx or selected_idx[0] == listbox.size() - 1:
                return
            
            idx = selected_idx[0]
            item = listbox.get(idx)
            orig_val = original_values[idx]
            
            # Remove from current position
            listbox.delete(idx)
            original_values.pop(idx)
            
            # Insert at new position
            new_idx = idx + 1
            listbox.insert(new_idx, item)
            original_values.insert(new_idx, orig_val)
            
            # Select the moved item
            listbox.selection_clear(0, tk.END)
            listbox.selection_set(new_idx)
            listbox.see(new_idx)
        
        # Function to delete an item from the list
        def delete_item():
            selected_idx = listbox.curselection()
            if not selected_idx:
                return
                
            idx = selected_idx[0]
            item = listbox.get(idx)
            
            # Ask for confirmation before deleting
            confirm = messagebox.askyesno(
                "Confirm Delete", 
                f"Are you sure you want to delete '{item}' from the list?"
            )
            
            if not confirm:
                return
                
            # Remove from listbox and original_values list
            listbox.delete(idx)
            original_values.pop(idx)
            
            # Select the next item if available, or the last item
            if listbox.size() > 0:
                new_idx = min(idx, listbox.size() - 1)
                listbox.selection_set(new_idx)
                listbox.see(new_idx)
        
        # Add buttons to move and delete items
        ttk.Button(button_frame, text="Move Up", command=move_up, width=10).pack(pady=5)
        ttk.Button(button_frame, text="Move Down", command=move_down, width=10).pack(pady=5)
        ttk.Button(button_frame, text="Delete", command=delete_item, width=10).pack(pady=5)
        
        # Add control buttons at the bottom
        control_frame = tk.Frame(main_frame)
        control_frame.pack(fill=tk.X, pady=(10, 0))
        
        def save_order():
            # Clear existing order
            self.xaxis_order = []
            
            # Create new order based on current listbox order
            for i in range(listbox.size()):
                display_val = listbox.get(i)
                self.xaxis_order.append(display_val)
            
            reorder_window.destroy()
        
        def cancel():
            reorder_window.destroy()
        
        # Add save and cancel buttons
        tk.Button(control_frame, text="Cancel", command=cancel).pack(side=tk.RIGHT, padx=5)
        ttk.Button(control_frame, text="Apply Order", command=save_order).pack(side=tk.RIGHT, padx=5)
    
    # The modify_dataframe method has been replaced by rename_x_labels and reorder_x_categories methods

    def plot_graph(self):
        """Generate a plot using the current data and settings.
        This method now integrates statistics calculation directly with plotting.
        If 'Use statistics' is enabled, statistics will be calculated and annotated on the plot
        based on the 'Show statistical annotations on plot' setting.
        """
        try:
            if hasattr(self, 'fig') and self.fig is not None:
                plt.close(self.fig)
                self.fig = None
        except Exception:
            pass

        # Robustly initialize show_errorbars at the very top
        show_errorbars = getattr(self, 'show_errorbars_var', None)
        if show_errorbars is not None:
            show_errorbars = show_errorbars.get()
        else:
            show_errorbars = True
            
        # If model fitting is enabled, ensure we're using XY plot type
        if hasattr(self, 'use_fitting_var') and self.use_fitting_var.get():
            current_plot_kind = self.plot_kind_var.get()
            if current_plot_kind != "xy":
                self.plot_kind_var.set("xy")

        # Clear any existing statistics when generating a new plot
        self.latest_stats = None
        self._secondary_ax = None  # will be set if secondary Y axis is used
        
        # Prepare the working dataframe
        df_work, x_col, value_cols, group_col = self.prepare_working_dataframe()
        
        if df_work is None:
            return
            
        # Store current plot information for statistics generation
        self.current_plot_info = {
            'x_col': x_col,
            'value_cols': value_cols,
            'group_col': group_col
        }

        try:
            linewidth = float(self.linewidth.get())
        except Exception:
            linewidth = 1.0
            
        plot_mode = 'single' if len(value_cols) == 1 else 'overlay'
        plot_width = self.plot_width_var.get()
        plot_height = self.plot_height_var.get()
        fontsize = int(self.fontsize_entry.get())
        n_rows = 1  # No longer supporting split Y-axis

        # Get plot type early for margin calculations
        plot_kind = self.plot_kind_var.get()  # "bar", "box", "violin", or "xy"

        swap_axes_enabled = self.swap_axes_var.get() if plot_kind in ["bar", "box", "violin"] else False
        
        # Store the original X column for reference
        original_x_col = x_col
        if '_renamed_x' in df_work.columns:
            original_x_col = self.xaxis_var.get()
            
        # Handle categorical vs numeric X values
        # For non-swapped categorical plots, create a numeric mapping for consistent spacing.
        # For swapped plots, keep categories as strings (seaborn expects categorical y; numeric y breaks badly).
        if plot_kind in ["bar", "box", "violin"] and not swap_axes_enabled:
            unique_vals = df_work[x_col].unique()
            unique_vals = [val for val in unique_vals if not pd.isna(val)]

            if self.xaxis_order:
                x_values = [val for val in self.xaxis_order if val in unique_vals]
                x_values.extend([val for val in unique_vals if val not in self.xaxis_order])
            else:
                x_values = sorted(unique_vals, key=lambda x: str(x))

            self.x_categorical_map = {val: i for i, val in enumerate(x_values)}
            self.x_categorical_reverse_map = {i: val for val, i in self.x_categorical_map.items()}
            df_work['_x_plot'] = df_work[x_col].map(self.x_categorical_map)
            x_col = '_x_plot'
            self.df = df_work
        else:
            if hasattr(self, 'x_categorical_map'):
                try:
                    delattr(self, 'x_categorical_map')
                except Exception:
                    pass
            if hasattr(self, 'x_categorical_reverse_map'):
                try:
                    delattr(self, 'x_categorical_reverse_map')
                except Exception:
                    pass
            if '_x_plot' in df_work.columns:
                try:
                    df_work = df_work.drop('_x_plot', axis=1)
                except Exception:
                    pass
            if plot_kind in ["bar", "box", "violin"] and swap_axes_enabled and self.xaxis_order:
                try:
                    df_work[x_col] = pd.Categorical(df_work[x_col], categories=self.xaxis_order, ordered=True)
                except Exception:
                    pass
            self.df = df_work
        
        # Scale margins based on plot size - smaller plots need relatively larger margins
        plot_height_val = self.plot_height_var.get()  # User-specified plot height
        
        # Base margins - keep these modest, tight_layout handles the rest for export
        left_margin = 1.0
        right_margin = 0.5
        # Extra right margin for secondary Y axis label + ticks
        if plot_kind == "xy" and self.use_secondary_yaxis_var.get() and self._get_secondary_y_cols():
            right_margin = 1.0
        top_margin = 0.8  # Base top margin
        bottom_margin = 1.5  # Bottom margin for rotated x-tick labels and axis title
        
        # Add modest extra margin for statistics annotations if using statistics
        if group_col and self.use_stats_var.get():
            top_margin += 0.4

        # For heatmaps, inflate plot_width so that after make_axes_locatable
        # steals space for the colorbar, the remaining heatmap area matches
        # the user's intended plot_width (cells square when w==h).
        if plot_kind == "heatmap":
            cbar_pct = self.heatmap_cbar_width_var.get()
            hm_pad = 0.15  # must match pad in append_axes call
            plot_width = (plot_width + hm_pad) / (1.0 - cbar_pct / 100.0)

        fig_width = plot_width + left_margin + right_margin
        fig_height = plot_height * n_rows + top_margin + bottom_margin
        
        # Configure legend placement strategy based on plot size
        if plot_height_val <= 2.0 and plot_kind == "xy" and self.use_fitting_var.get():
            # For small XY plots with fitting, we'll place legends outside the plot area
            self.legend_outside = True
            # Add more space on the right for external legend
            fig_width += 2.0
        else:
            # Default placement within the plot
            self.legend_outside = False
            
        # Get legend settings from UI
        legend_visible = self.legend_visible_var.get()
        legend_position = self.legend_position_var.get()
        legend_ncol = self.legend_ncol_var.get()
        
        # Add extra figure space for outside legend positions
        if legend_visible:
            if legend_position == "outside right":
                fig_width += 2.0  # Extra width for legend on the right
            elif legend_position == "outside top":
                fig_height += 1.0  # Extra height for legend on top
        
        # Define a utility function for consistent legend placement with user settings
        def place_legend(ax, handles, labels, draggable=True):
            """Place legend based on user settings and make it draggable."""
            # Check if legend should be shown
            if not legend_visible:
                return None
            
            # Determine number of columns (0 = auto)
            if legend_ncol > 0:
                ncol = legend_ncol
            elif legend_position == "outside right":
                # For outside right, default to 1 column (vertical layout) for better fit
                ncol = 1
            else:
                ncol = self.optimize_legend_layout(ax, handles, labels, fontsize=fontsize)
            
            # Map position string to matplotlib loc and bbox_to_anchor
            if legend_position == "outside right":
                legend = ax.legend(handles, labels, bbox_to_anchor=(1.02, 1), loc='upper left', 
                                  borderaxespad=0., frameon=False, fontsize=fontsize, ncol=ncol)
            elif legend_position == "outside top":
                legend = ax.legend(handles, labels, bbox_to_anchor=(0.5, 1.15), loc='upper center', 
                                  borderaxespad=0., frameon=False, fontsize=fontsize, ncol=ncol)
            elif self.legend_outside:
                # Override for small XY plots with fitting
                legend = ax.legend(handles, labels, bbox_to_anchor=(1.05, 1), loc='upper left', 
                                  borderaxespad=0., frameon=False, fontsize=fontsize, ncol=ncol)
            else:
                # Standard matplotlib positions
                legend = ax.legend(handles, labels, loc=legend_position, frameon=False, 
                                  fontsize=fontsize, ncol=ncol)
            
            # Make legend draggable so user can fine-tune position
            if legend and draggable:
                legend.set_draggable(True)
            
            return legend
                
        # Add the function as an attribute of the class instance
        self.place_legend = place_legend

        # Set all possible linewidths via rcParams for errorbars, axes, ticks, grid, legend
        matplotlib.rcParams.update({
            'pdf.fonttype': 42,
            'font.size': fontsize,
            'axes.linewidth': linewidth,
            'xtick.major.width': linewidth,
            'ytick.major.width': linewidth,
            'xtick.minor.width': linewidth,
            'ytick.minor.width': linewidth,
            'grid.linewidth': linewidth,
            'legend.edgecolor': 'inherit'
        })

        sns.set_theme(style='white', rc={"axes.grid": False, "axes.edgecolor": "black", "text.color": "black", "axes.labelcolor": "black", "xtick.color": "black", "ytick.color": "black"})
        # Store original figure size for PDF export
        self.original_fig_width = fig_width
        self.original_fig_height = fig_height
        
        # Preview scale controls DPI (pixel output) not figure size (layout)
        # 100% = 100 DPI, 175% = 175 DPI, etc.
        preview_dpi = self.preview_dpi.get()
        
        # Check if Y-axis break is enabled
        use_yaxis_break = self.yaxis_break_var.get() if hasattr(self, 'yaxis_break_var') else False
        ybreak_min = None
        ybreak_max = None
        ybreak_ratio = None
        ybreak_gap = None

        if swap_axes_enabled and use_yaxis_break:
            use_yaxis_break = False
            try:
                messagebox.showwarning("Y-axis break disabled", "Y-axis break is not supported when 'Swap X and Y axes' is enabled. Disable swap to use Y-axis break.")
            except Exception:
                pass
        
        self.debug(f"Y-axis break checkbox: {use_yaxis_break}")
        
        if use_yaxis_break:
            try:
                ybreak_min_str = self.ybreak_min_entry.get().strip()
                ybreak_max_str = self.ybreak_max_entry.get().strip()
                ybreak_ratio_str = self.ybreak_ratio_entry.get().strip()
                ybreak_gap_str = self.ybreak_gap_entry.get().strip() if hasattr(self, 'ybreak_gap_entry') else ''
                self.debug(f"Break values from UI: min='{ybreak_min_str}', max='{ybreak_max_str}', ratio='{ybreak_ratio_str}', gap='{ybreak_gap_str}'")
                
                if not ybreak_min_str or not ybreak_max_str:
                    raise ValueError("Break from/to values are required")
                
                ybreak_min = float(ybreak_min_str)
                ybreak_max = float(ybreak_max_str)
                
                # Handle ratio
                if ybreak_ratio_str:
                    # Handle case where user enters a range like "0.2-0.8" - take first number
                    if '-' in ybreak_ratio_str and not ybreak_ratio_str.startswith('-'):
                        ybreak_ratio_str = ybreak_ratio_str.split('-')[0]
                    ybreak_ratio = float(ybreak_ratio_str)
                    ybreak_ratio = max(0.1, min(0.9, ybreak_ratio))  # Clamp to valid range

                if ybreak_gap_str:
                    if '-' in ybreak_gap_str and not ybreak_gap_str.startswith('-'):
                        ybreak_gap_str = ybreak_gap_str.split('-')[0]
                    ybreak_gap = float(ybreak_gap_str)
                    ybreak_gap = max(0.0, min(0.3, ybreak_gap))
                
                
                if ybreak_min >= ybreak_max:
                    use_yaxis_break = False
                    print("Warning: Break min must be less than break max. Axis break disabled.")
            except (ValueError, AttributeError) as e:
                use_yaxis_break = False
                print(f"Warning: Invalid axis break values (min='{ybreak_min_str}', max='{ybreak_max_str}', ratio='{ybreak_ratio_str}'): {e}. Axis break disabled.")
        
        # Create figure - with or without axis break
        if use_yaxis_break and n_rows == 1:
            # Calculate height ratios from DATA RANGES before creating figure
            # This ensures consistent figure sizing
            try:
                # Get user-specified y-limits if any
                user_ymin = float(self.ymin_entry.get()) if self.ymin_entry.get().strip() else 0
                user_ymax = float(self.ymax_entry.get()) if self.ymax_entry.get().strip() else None
            except ValueError:
                user_ymin = 0
                user_ymax = None
            
            # Calculate data max from dataframe using value_cols (already defined above)
            data_max = max(self.df[col].max() for col in value_cols) * 1.05
            upper_ymax = user_ymax if user_ymax is not None else data_max
            
            # Calculate height ratios based on actual data ranges
            lower_range = ybreak_min - user_ymin  # e.g., 50 - 0 = 50
            upper_range = upper_ymax - ybreak_max  # e.g., 200 - 70 = 130
            total_range = lower_range + upper_range
            
            if total_range > 0:
                calc_lower_ratio = lower_range / total_range
                calc_upper_ratio = upper_range / total_range
            else:
                calc_lower_ratio = 0.5
                calc_upper_ratio = 0.5
            
            
            # First create a reference 1-subplot figure to get its default margins
            ref_fig, ref_ax = plt.subplots(1, 1, figsize=(fig_width, fig_height), dpi=preview_dpi)
            ref_params = ref_fig.subplotpars
            ref_left, ref_right = ref_params.left, ref_params.right
            ref_bottom, ref_top = ref_params.bottom, ref_params.top

            # Store the exact axes position of the reference plot.
            # We'll reuse this bbox for the broken-axis layout so the graph area matches exactly.
            self._ybreak_ref_ax_pos = ref_ax.get_position().frozen()
            plt.close(ref_fig)
            
            # Create 2-subplot figure with SAME margins as 1-subplot figure
            self.ybreak_ratio = ybreak_ratio
            if ybreak_ratio is not None:
                height_ratios = [ybreak_ratio, 1.0 - ybreak_ratio]
            else:
                height_ratios = [calc_upper_ratio, calc_lower_ratio]
            self.fig, (ax_upper, ax_lower) = plt.subplots(
                2, 1, figsize=(fig_width, fig_height), dpi=preview_dpi,
                gridspec_kw={'height_ratios': height_ratios, 'hspace': 0,
                            'left': ref_left, 'right': ref_right, 'bottom': ref_bottom, 'top': ref_top},
                sharex=True
            )
            axes = [ax_lower]  # Use lower axis as the "main" axis for compatibility
            self.ax_upper = ax_upper
            self.ax_lower = ax_lower
            self.ybreak_enabled = True
            self.ybreak_min = ybreak_min
            self.ybreak_max = ybreak_max
            self.ybreak_gap = ybreak_gap
        else:
            # Standard figure creation
            self.fig, axes = plt.subplots(n_rows, 1, figsize=(fig_width, fig_height), dpi=preview_dpi, squeeze=False)
            axes = axes.flatten()
            self.ybreak_enabled = False
            self.ax_upper = None
            self.ax_lower = None
            self.ybreak_gap = None

        # Tint the figure canvas to blend with the app theme (exports stay white)
        self.update_colors()

        show_frame = self.show_frame_var.get()
        show_hgrid = self.show_hgrid_var.get()
        show_vgrid = self.show_vgrid_var.get()
        # Only apply swap_axes to supported plot types (bar, box, violin)
        plot_kind = self.plot_kind_var.get()  # "bar", "box", "violin", or "xy"
        swap_axes = swap_axes_enabled
        strip_black = self.strip_black_var.get()
        show_stripplot = self.show_stripplot_var.get()
        errorbar_black = self.errorbar_black_var.get()

        disable_plot_stat_annotations = False
        # Significance brackets only make sense between categories: on XY (numeric, often log) axes
        # they were placed across the whole axis and blew up the exported image.
        if plot_kind not in ("bar", "box", "violin"):
            disable_plot_stat_annotations = True

        # Default initialization of show_mean
        show_mean = False
        if plot_kind == 'xy':
            show_mean = self.xy_show_mean_var.get()

        for idx, value_col in enumerate(value_cols):
            ax = axes[idx] if n_rows > 1 else axes[0]
            # Use df_work which has the _renamed_x column if it exists
            df_plot = df_work.copy()

            if plot_mode == 'overlay' and len(value_cols) > 1:
                subject_col = self.subject_col_var.get()
                subject_ids = [subject_col] if subject_col in df_plot.columns and subject_col not in (x_col, group_col) else []
                df_plot = pd.melt(df_plot, id_vars=[x_col] + ([group_col] if group_col else []) + subject_ids,
                                   value_vars=value_cols, var_name='Measurement', value_name='_plotted_value')
                value_col = '_plotted_value'  # Use this new column for plotting
                hue_col = 'Measurement'

                # If precomputed error is enabled, melt error columns too and merge
                if self.xy_precomputed_error_var.get():
                    import json as _json
                    err_map = {}
                    raw_map = self.xy_error_col_map_var.get().strip()
                    if raw_map:
                        try:
                            err_map = _json.loads(raw_map)
                        except Exception:
                            err_map = {}
                    # Backward compat: single error_col for all Y cols
                    if not err_map and self.xy_error_col_var.get():
                        err_map = {vc: self.xy_error_col_var.get() for vc in value_cols}

                    # Collect unique error columns that exist in df_work
                    err_cols_for_melt = []
                    rev_map = {}  # error col name -> Y col name
                    for vc in value_cols:
                        ec = err_map.get(vc, '')
                        if ec and ec in df_work.columns and ec not in err_cols_for_melt:
                            err_cols_for_melt.append(ec)
                            rev_map[ec] = vc

                    if err_cols_for_melt:
                        df_err = pd.melt(df_work, id_vars=[x_col] + ([group_col] if group_col else []),
                                         value_vars=err_cols_for_melt, var_name='_err_measurement',
                                         value_name='_plotted_error')
                        # Map error column names back to Y column names
                        df_err['Measurement'] = df_err['_err_measurement'].map(rev_map)
                        df_err = df_err.drop(columns=['_err_measurement'])
                        merge_cols = [x_col, 'Measurement'] + ([group_col] if group_col else [])
                        df_plot = df_plot.merge(df_err[merge_cols + ['_plotted_error']],
                                                on=merge_cols, how='left')
            else:
                # Value column is already set to the selected column
                hue_col = group_col if group_col else None

            # --- Palette assignment: always use full palette for groups ---
            if hue_col:
                palette_name = self.palette_var.get()
                n_hue = len(df_plot[hue_col].dropna().unique())
                palette = resolve_palette(self.custom_palettes, palette_name, n_hue)
            else:
                palette = [resolve_single_color(self.custom_colors, self.single_color_var.get())]

            # --- XY Plot: use one color per group from palette ---
            if plot_kind == "xy" and hue_col:
                n_hue = len(df_plot[hue_col].unique())
                if isinstance(palette, list):
                    if len(palette) < n_hue:
                        palette = "black"
                        messagebox.showwarning("Palette Error", "Palette does not have enough colors for all groups. Using black instead.")
                    else:
                        # Use only as many colors as needed
                        palette = palette[:n_hue]

            # --- Error bar type logic ---
            errorbar_type = self.errorbar_type_var.get()
            sem_mode = False
            if plot_kind == "bar":
                # Always set the appropriate CI value based on error bar type
                if errorbar_type == "SD":
                    ci_val = 'sd'
                    estimator = np.mean
                else: # SEM
                    ci_val = 'sd'  # Will handle SEM manually
                    estimator = np.mean
                    sem_mode = True
                
                # Handle palette consistently regardless of error bar type
                if hue_col and hue_col in df_plot.columns:
                    n_hue = len(df_plot[hue_col].dropna().unique())
                    palette = resolve_palette(self.custom_palettes, self.palette_var.get(), n_hue)
                else:
                    palette = [resolve_single_color(self.custom_colors, self.single_color_var.get())]
                # --- Always use full palette for grouped XY means ---
                if show_mean:
                    groupers = [x_col]
                    if hue_col:
                        groupers.append(hue_col)
                    grouped = df_plot.groupby(groupers)[value_col]
                    means = grouped.mean().reset_index()
                    if self.errorbar_type_var.get() == "SEM":
                        try:
                            errors = grouped.apply(lambda x: np.std(x.dropna().astype(float), ddof=1) / np.sqrt(len(x.dropna())) if len(x.dropna()) > 1 else 0).reset_index(name='err')
                        except Exception as e:
                            print(f"Error calculating SEM: {e}")
                            errors = grouped.std(ddof=1).reset_index(name='err')

            # --- Swap axes logic ---
            if swap_axes:
                plot_args = dict(
                    data=df_plot, y=x_col, x=value_col, hue=hue_col, ax=ax,
                )
                if plot_kind == "bar":
                    plot_dict = dict(ci=ci_val, capsize=0.2, palette=palette, errcolor='black', errwidth=linewidth, estimator=estimator)
                    # Add edge color if bar outline is enabled
                    if self.bar_outline_var.get():
                        # Get the appropriate outline color based on setting
                        if hue_col and hue_col in df_plot.columns:  # Use palette colors for grouped data
                            outline_color = self.get_outline_color(None)  # We'll handle colors per group
                        else:  # Use single color for ungrouped data
                            single_color_name = self.single_color_var.get()
                            single_color = self.custom_colors.get(single_color_name, 'black')
                            outline_color = self.get_outline_color(single_color)
                        
                        # Ensure linewidth is at least 0.5 for visibility
                        effective_linewidth = max(linewidth, 0.5)
                        plot_dict.update(dict(edgecolor=outline_color, linewidth=effective_linewidth))
                    plot_args.update(plot_dict)
                elif plot_kind == "box":
                    plot_args.update(dict(palette=palette, linewidth=linewidth, showcaps=True, boxprops=dict(linewidth=linewidth), medianprops=dict(linewidth=linewidth), dodge=True, width=0.7))
                elif plot_kind == "xy":
                    # XY plotting is fully handled by _plot_xy_base in the main
                    # plot_kind section below — no pre-plotting needed here.
                    pass
                stripplot_args = dict(
                    data=df_plot, y=x_col, x=value_col, hue=hue_col, dodge=True,
                    jitter=True, marker='o', alpha=0.55,
                    ax=ax
                )
            else:
                plot_args = dict(
                    data=df_plot, x=x_col, y=value_col, hue=hue_col, ax=ax,
                )
                # Set default estimator
                estimator = np.mean  # Default to mean if not specified
                

                show_stripplot = self.show_stripplot_var.get()  # Use the actual UI setting
                
                # --- Bar plot: always horizontal bars if swap_axes, for both categorical and numerical x ---
                if plot_kind == "bar":
                    # Build base arguments common to both orientations
                    base_args = {
                        'errorbar': 'sd', 
                        'capsize': 0.2, 
                        'palette': palette, 
                        'err_kws': {'color': 'black', 'linewidth': linewidth}, 
                        'estimator': estimator
                    }
                    
                    # Add edge color if bar outline is enabled
                    if self.bar_outline_var.get():
                        # Get the appropriate outline color based on setting
                        if hue_col and hue_col in df_plot.columns:  # Use palette colors for grouped data
                            outline_color = self.get_outline_color(None)  # We'll handle colors per group
                        else:  # Use single color for ungrouped data
                            single_color_name = self.single_color_var.get()
                            single_color = self.custom_colors.get(single_color_name, 'black')
                            outline_color = self.get_outline_color(single_color)
                        
                        # Ensure linewidth is at least 0.5 for visibility
                        effective_linewidth = max(linewidth, 0.5)
                        base_args.update({'edgecolor': outline_color, 'linewidth': effective_linewidth})
                    
                    if swap_axes:
                        plot_args = dict(
                            data=df_plot, y=x_col, x=value_col, hue=hue_col, ax=ax,
                            **base_args
                        )
                    else:
                        plot_args = dict(
                            data=df_plot, x=x_col, y=value_col, hue=hue_col, ax=ax,
                            **base_args
                        )
                elif plot_kind == "box":
                    plot_args.update(dict(palette=palette, linewidth=linewidth, showcaps=True, boxprops=dict(linewidth=linewidth), medianprops=dict(linewidth=linewidth), dodge=True, width=0.7))
                elif plot_kind == "violin":
                    # Create a fresh set of arguments specifically for violin plots
                    # Don't modify plot_args which might be used by other plot types
                    violin_specific_args = dict(
                        inner="box",  # Show box plot inside violin
                        scale="width",  # Scale violins to have the same width
                    )
                    
                    # Set up violin plot specific arguments without affecting other plot types
                    plot_args.update(dict(
                        palette=palette, 
                        linewidth=linewidth, 
                        dodge=True, 
                        width=0.8,
                        **violin_specific_args  # Add violin-specific arguments separately
                    ))
                elif plot_kind == "xy":
                    # XY plotting is fully handled by _plot_xy_base in the main
                    # plot_kind section below — no pre-plotting needed here.
                    pass
                
                stripplot_args = dict(
                    data=df_plot, x=x_col, y=value_col, hue=hue_col, dodge=True,
                    jitter=True, marker='o', alpha=0.55,
                    ax=ax
                )

            # --- Plotting ---
            # First prepare the palette (common to all plot types)
            if hue_col and hue_col in df_plot.columns:
                n_hue = len(df_plot[hue_col].dropna().unique())
                palette = resolve_palette(self.custom_palettes, self.palette_var.get(), n_hue)
            else:
                palette = [resolve_single_color(self.custom_colors, self.single_color_var.get())]
            
            # Create a separate section for each plot type with its own parameters
            # This prevents parameter leakage between plot types
            if plot_kind == "bar":
                # Start with fresh parameters for bar plots
                bar_args = {}
                
                # Data parameters
                bar_args['data'] = df_plot
                bar_args['x'] = x_col if not swap_axes else value_col
                bar_args['y'] = value_col if not swap_axes else x_col
                bar_args['hue'] = hue_col
                bar_args['ax'] = ax
                bar_args['palette'] = palette
                
                # Bar plot specific settings
                errorbar_type = self.errorbar_type_var.get()
                capsize_option = self.errorbar_capsize_var.get()
                
                # Map text options to numeric capsize values (proportional to typical bar width)
                capsize_values = {
                    "Default": 0.4,  # Approximately half of typical bar width
                    "Narrow": 0.2,  # Narrower than default
                    "Wide": 0.8,    # Wider than default
                    "Wider": 1.2,   # Much wider
                    "None": 0.0     # No capsize
                }
                
                # Get numeric capsize value from the selected option
                capsize = capsize_values.get(capsize_option, 0.4)  # Default to 0.4 if option not found
                
                if errorbar_type == 'SD':
                    bar_args['errorbar'] = 'sd'  # or ci='sd' for older Seaborn
                else:
                    bar_args['errorbar'] = 'se'  # Using native standard error parameter
                
                # Set errorbar styling - capsize needs to be passed directly to barplot
                # and line width needs to be in err_kws
                linewidth = self.linewidth.get()
                
                # Modern way to handle errorbar styling in Seaborn
                # Handle error bars in a way that's compatible with newer seaborn versions
                # Prepare error bar styling
                err_kws = {}
                
                # Set up error bar styling specifically for bar plots
                err_kws = {}
                
                # We're using isolated parameters, so no need to clean up old values

                # Get the linewidth setting
                linewidth = self.linewidth.get()

                # Determine error bar type for Seaborn
                try:
                    if hasattr(self, 'errorbar_type_var'):
                        errorbar_type = self.errorbar_type_var.get().lower()
                    elif hasattr(self, 'settings_errorbar_type_var'):
                        errorbar_type = self.settings_errorbar_type_var.get().lower()
                    else:
                        errorbar_type = 'sd'
                except Exception:
                    errorbar_type = 'sd'

                # Map to Seaborn errorbar parameter
                if errorbar_type == 'sem':
                    # Standard error of the mean
                    bar_args['errorbar'] = 'se'
                else:
                    # Standard deviation
                    bar_args['errorbar'] = 'sd'

                # Get error bar styling preferences
                try:
                    # Check appropriate variable for black errorbars
                    if hasattr(self, 'errorbar_black_var'):
                        black_errorbars = bool(self.errorbar_black_var.get())
                    elif hasattr(self, 'settings_errorbar_black_var'):
                        black_errorbars = bool(self.settings_errorbar_black_var.get())
                    else:
                        black_errorbars = bool(self.black_errorbars_var.get())
                except Exception:
                    black_errorbars = False

                # Apply error bar color based on settings
                if black_errorbars:
                    # Use black when the option is checked
                    err_kws['color'] = 'black'
                else:
                    # Use plot's original color
                    if palette:
                        # Use first color from palette
                        err_kws['color'] = palette[0]
                    elif 'color' in bar_args:
                        # Explicit color specified in bar args
                        err_kws['color'] = bar_args['color']
                    else:
                        # Use single color from custom colors
                        err_kws['color'] = resolve_single_color(self.custom_colors, self.single_color_var.get())

                # Always set linewidth
                err_kws['linewidth'] = linewidth

                # Since we're using isolated parameters, we don't need to clean up old values
                
                # Handle capsize based on errorbar_capsize_var
                capsize_val = 0  # Default to no caps
                if hasattr(self, 'errorbar_capsize_var'):
                    capsize_setting = self.errorbar_capsize_var.get()
                    
                    # Determine bar width (default to 0.8 if not specified)
                    bar_width = bar_args.get('width', 0.8)
                    
                    # Calculate capsize proportional to bar width
                    if capsize_setting == 'Default':
                        capsize_val = bar_width * 0.5  # Moderate caps
                    elif capsize_setting == 'Narrow':
                        capsize_val = bar_width * 0.2  # Narrow caps
                    elif capsize_setting == 'Wide':
                        capsize_val = bar_width * 0.7  # Wide caps
                    elif capsize_setting == 'Wider':
                        capsize_val = bar_width  # Very wide caps
                    elif capsize_setting == 'None':
                        capsize_val = 0  # No caps
                
                # Add capsize to bar_args
                bar_args['capsize'] = capsize_val
                
                # Add error bar styling if we have color settings
                if err_kws:
                    bar_args['err_kws'] = err_kws
                
                # Add yerr to bar_args if provided
                if 'yerr' in bar_args:
                    # Ensure only upward error bars
                    yerr_data = bar_args['yerr']
                    bar_args['yerr'] = [[0] * len(yerr_data), yerr_data]
                
                # Remove parameters that cause issues in newer seaborn versions
                # Keep 'errorbar' since we need it for SD/SEM, but remove others
                for param in ['errwidth', 'elinewidth', 'capthick']:
                    if param in bar_args:
                        bar_args.pop(param)
                
                # Get desired z-order for error bars based on upward-only setting
                # z-order concept: error bars (behind=5, front=15) | bars (10) | stripplot (15) | axes (20)
                
                # Check if upward-only error bars are enabled
                upward_only = self.upward_errorbar_var.get() if hasattr(self, 'upward_errorbar_var') else False
                
                # Modify err_kws to include appropriate z-order
                if 'err_kws' not in bar_args:
                    bar_args['err_kws'] = {}
                    
                if upward_only:
                    # For upward-only: error bars should be BEHIND the bars
                    bar_args['err_kws']['zorder'] = 5  # Lower z-order than bars
                else:
                    # For bidirectional: error bars should be IN FRONT of bars
                    bar_args['err_kws']['zorder'] = 15  # Higher z-order than bars
                
                # Set z-order for bars (always the same)
                bar_args['zorder'] = 10

                # --- Precomputed error support for bar plots ---
                precomputed_err_active = self.xy_precomputed_error_var.get()
                bar_precomputed_errors = None  # list of (x_center, mean, err) tuples
                if precomputed_err_active:
                    import json as _json
                    # Suppress seaborn's own error bars
                    bar_args['errorbar'] = None
                    # Parse error column mapping
                    err_map = {}
                    raw_map = self.xy_error_col_map_var.get().strip()
                    if raw_map:
                        try:
                            err_map = _json.loads(raw_map)
                        except Exception:
                            err_map = {}
                    # Backward compat: single error_col for all Y cols
                    if not err_map and self.xy_error_col_var.get():
                        err_map = {value_col: self.xy_error_col_var.get()}
                    err_col = err_map.get(value_col, '')
                    if err_col and err_col in df_plot.columns:
                        # Compute mean and first error per group
                        groupers_bar = [x_col]
                        if hue_col and hue_col in df_plot.columns:
                            groupers_bar.append(hue_col)
                        bar_means = df_plot.groupby(groupers_bar)[value_col].mean()
                        bar_errs = df_plot.groupby(groupers_bar)[err_col].first()
                        bar_precomputed_errors = []
                        for idx_key in bar_means.index:
                            if isinstance(idx_key, tuple):
                                xv, hv = idx_key
                            else:
                                xv, hv = idx_key, None
                            bar_precomputed_errors.append((xv, hv, bar_means.loc[idx_key], bar_errs.loc[idx_key]))

                # Create barplot with completely isolated parameters
                ax = sns.barplot(**bar_args)

                # Overlay precomputed error bars if enabled
                if bar_precomputed_errors is not None:
                    ecolor = 'black' if black_errorbars else (palette[0] if palette else 'black')
                    if hue_col and hue_col in df_plot.columns:
                        sorted_errors = sorted(bar_precomputed_errors, key=lambda e: (str(e[0]), str(e[1])))
                    else:
                        sorted_errors = sorted(bar_precomputed_errors, key=lambda e: str(e[0]))
                    for i, (xv, hv, mean_val, err_val) in enumerate(sorted_errors):
                        if i < len(ax.patches):
                            p = ax.patches[i]
                            cx = p.get_x() + p.get_width() / 2
                            # Use the actual bar height from the patch as y position
                            bar_h = p.get_height()
                            # Robustly convert err_val to float
                            try:
                                err_f = float(err_val)
                                if np.isnan(err_f):
                                    err_f = 0.0
                            except (TypeError, ValueError):
                                err_f = 0.0
                            # Convert capsize from data coords to points
                            # matplotlib errorbar capsize is in points, seaborn uses data coords
                            bar_w_data = p.get_width()
                            if bar_w_data > 0:
                                # Get display coordinates of bar width
                                bbox = p.get_window_extent()
                                bar_w_points = bbox.width * 72.0 / ax.figure.dpi
                                # Scale capsize proportionally (same ratios as seaborn)
                                capsize_setting = self.errorbar_capsize_var.get() if hasattr(self, 'errorbar_capsize_var') else 'Default'
                                cap_ratio = {'Default': 0.5, 'Narrow': 0.2, 'Wide': 0.7, 'Wider': 1.0, 'None': 0.0}.get(capsize_setting, 0.5)
                                capsize_points = bar_w_points * cap_ratio
                            else:
                                capsize_points = 0
                            if upward_only:
                                ax.errorbar([cx], [bar_h], yerr=[[0], [err_f]],
                                            fmt='none', ecolor=ecolor, capsize=capsize_points,
                                            elinewidth=linewidth, zorder=5)
                            else:
                                ax.errorbar([cx], [bar_h], yerr=[err_f],
                                            fmt='none', ecolor=ecolor, capsize=capsize_points,
                                            elinewidth=linewidth, zorder=15)
                
                # If axis break is enabled, also plot on upper axis with same parameters
                if self.ybreak_enabled and self.ax_upper is not None:
                    bar_args_upper = bar_args.copy()
                    bar_args_upper['ax'] = self.ax_upper
                    sns.barplot(**bar_args_upper)
                    # Remove legend from upper (will be handled in apply_yaxis_break)
                    if self.ax_upper.get_legend():
                        self.ax_upper.get_legend().remove()
                
                # Remove duplicate legend entries for all bar graphs
                if plot_kind == "bar":
                    # Get the current handles and labels
                    handles, labels = ax.get_legend_handles_labels()
                    
                    # Only proceed if we have handles
                    if handles and len(handles) > 0:
                        # Create a dictionary to store unique labels and their handles
                        unique_labels = {}
                        for i, label in enumerate(labels):
                            if label not in unique_labels:
                                unique_labels[label] = handles[i]
                        
                        # Remove the existing legend
                        if ax.get_legend():
                            ax.get_legend().remove()
                        
                        # Create a new legend with unique entries only if we have labels
                        if unique_labels:
                            unique_handles = list(unique_labels.values())
                            unique_label_texts = list(unique_labels.keys())
                            ax.legend(unique_handles, unique_label_texts)
                
                # Adjust bar widths and positions to create gaps between bars within groups
                if plot_kind == "bar" and hue_col and hue_col in df_plot.columns:
                    # Get the number of hue groups
                    n_groups = len(df_plot[hue_col].unique())
                    # Get the bar gap multiplier setting
                    bar_gap_multiplier = self.bar_gap_multiplier_var.get()
                    # Calculate the width for each bar (smaller for more groups)
                    bar_width = 0.8 / n_groups * bar_gap_multiplier  # Adjust bar width based on the multiplier
                    
                    # Adjust each bar's width to create gaps
                    for bar in ax.patches:
                        if swap_axes:
                            current_height = bar.get_height()
                            current_y = bar.get_y()
                            center = current_y + current_height / 2
                            bar.set_height(bar_width)
                            bar.set_y(center - bar_width / 2)
                        else:
                            current_width = bar.get_width()
                            current_x = bar.get_x()
                            center = current_x + current_width / 2
                            bar.set_width(bar_width)
                            bar.set_x(center - bar_width / 2)
                    
                    # Apply same bar width adjustment to upper axis when axis break is enabled
                    if self.ybreak_enabled and self.ax_upper is not None:
                        for bar in self.ax_upper.patches:
                            if swap_axes:
                                current_height = bar.get_height()
                                current_y = bar.get_y()
                                center = current_y + current_height / 2
                                bar.set_height(bar_width)
                                bar.set_y(center - bar_width / 2)
                            else:
                                current_width = bar.get_width()
                                current_x = bar.get_x()
                                center = current_x + current_width / 2
                                bar.set_width(bar_width)
                                bar.set_x(center - bar_width / 2)
                
                # Fix axis element visibility by bringing them to the front
                for spine in ax.spines.values():
                    spine.set_zorder(20)  # Highest z-order for axis elements
                ax.xaxis.set_zorder(20)
                ax.yaxis.set_zorder(20)
                
                # Handle outline colors after bar adjustments
                if hasattr(self, 'bar_outline_var'):
                    if not self.bar_outline_var.get():
                        # When outlines are disabled, set edgecolor to match facecolor
                        for bar in ax.patches:
                            bar.set_edgecolor(bar.get_facecolor())
                    else:
                        # When outlines are enabled, apply the outline color setting
                        # The width adjustments above might have reset the edgecolor, so we need to set it again
                        if hue_col and hue_col in df_plot.columns:
                            # For grouped data, each group needs its own color or the setting's color
                            outline_color = self.get_outline_color(None)
                            if self.outline_color_var.get() == "as_set":
                                # For "As set", make each bar's outline match its own color
                                for bar in ax.patches:
                                    bar.set_edgecolor(bar.get_facecolor())
                                    bar.set_linewidth(max(linewidth, 0.5))
                            else:
                                # Apply the same outline color to all bars
                                for bar in ax.patches:
                                    bar.set_edgecolor(outline_color)
                                    # Ensure the linewidth is visible
                                    bar.set_linewidth(max(linewidth, 0.5))
                        else:
                            # For ungrouped data, use the single color setting
                            single_color_name = self.single_color_var.get()
                            single_color = self.custom_colors.get(single_color_name, 'black')
                            outline_color = self.get_outline_color(single_color)
                            for bar in ax.patches:
                                if self.outline_color_var.get() == "as_set":
                                    # Explicitly set the edgecolor to match the facecolor
                                    bar.set_edgecolor(bar.get_facecolor())
                                    bar.set_linewidth(max(linewidth, 0.5))
                                else:
                                    # Use the explicit outline color
                                    bar.set_edgecolor(outline_color)
                                    bar.set_linewidth(max(linewidth, 0.5))
                
                # Apply same outline settings to upper axis bars when axis break is enabled
                if self.ybreak_enabled and hasattr(self, 'ax_upper') and self.ax_upper is not None:
                    if not self.bar_outline_var.get():
                        for bar in self.ax_upper.patches:
                            bar.set_edgecolor(bar.get_facecolor())
                    else:
                        if hue_col and hue_col in df_plot.columns:
                            outline_color = self.get_outline_color(None)
                            if self.outline_color_var.get() == "as_set":
                                for bar in self.ax_upper.patches:
                                    bar.set_edgecolor(bar.get_facecolor())
                                    bar.set_linewidth(max(linewidth, 0.5))
                            else:
                                for bar in self.ax_upper.patches:
                                    bar.set_edgecolor(outline_color)
                                    bar.set_linewidth(max(linewidth, 0.5))
                        else:
                            single_color_name = self.single_color_var.get()
                            single_color = self.custom_colors.get(single_color_name, 'black')
                            outline_color = self.get_outline_color(single_color)
                            for bar in self.ax_upper.patches:
                                if self.outline_color_var.get() == "as_set":
                                    bar.set_edgecolor(bar.get_facecolor())
                                    bar.set_linewidth(max(linewidth, 0.5))
                                else:
                                    bar.set_edgecolor(outline_color)
                                    bar.set_linewidth(max(linewidth, 0.5))

                # Bars end exactly at their value (as in GraphPad Prism): without an outline no edge is
                # drawn (an edge centred on the bar's border made it 0.5 linewidth too tall and wide), and
                # an outline lies inside the bar (twice the width, clipped to the bar)
                bar_axes = [ax]
                if self.ybreak_enabled and getattr(self, 'ax_upper', None) is not None:
                    bar_axes.append(self.ax_upper)
                outlined = getattr(self, 'bar_outline_var', None) is not None and self.bar_outline_var.get()
                for bar_ax in bar_axes:
                    for bar in bar_ax.patches:
                        if outlined:
                            bar.set_linewidth(2 * bar.get_linewidth())
                            bar.set_clip_path(bar)
                        else:
                            bar.set_linewidth(0)
            elif plot_kind == "box":
                # For ungrouped data, we need to adjust the boxplot parameters
                # to ensure proper centering over X-values
                if 'hue' in plot_args and plot_args['hue'] is None:
                    # Make a copy of plot_args to avoid modifying the original
                    box_args = plot_args.copy()
                    
                    # Remove dodge parameter for ungrouped data
                    if 'dodge' in box_args:
                        box_args.pop('dodge')
                    
                    # Adjust width to ensure proper centering
                    box_args['width'] = 0.5
                    
                    # Get outline color based on setting
                    single_color_name = self.single_color_var.get()
                    single_color = self.custom_colors.get(single_color_name, 'black')
                    outline_color = self.get_outline_color(single_color)
                    
                    # Set outline properties with the determined color
                    box_args['boxprops'] = {'edgecolor': outline_color}
                    box_args['whiskerprops'] = {'color': outline_color}
                    box_args['medianprops'] = {'color': outline_color}
                    box_args['capprops'] = {'color': outline_color}
                    
                    sns.boxplot(**box_args)

                    # If axis break is enabled, also plot on upper axis with same parameters
                    if self.ybreak_enabled and self.ax_upper is not None:
                        box_args_upper = box_args.copy()
                        box_args_upper['ax'] = self.ax_upper
                        sns.boxplot(**box_args_upper)
                        # Remove legend from upper (will be handled in apply_yaxis_break)
                        if self.ax_upper.get_legend():
                            self.ax_upper.get_legend().remove()
                else:
                    # Adjust parameters for grouped data to add spacing
                    if 'hue' in plot_args and plot_args['hue'] is not None:
                        # For grouped box plots
                        plot_args['width'] = 0.6  # Make boxes narrower than default
                        plot_args['dodge'] = True  # Enable dodging for groups
                        plot_args['gap'] = 0.2    # Add gap between boxes in the same group
                    
                    # For grouped data, determine outline color
                    if self.outline_color_var.get() == "as_set":
                        # Will use palette colors for each box
                        # Don't set explicit colors here as Seaborn will handle them
                        plot_args['boxprops'] = {'linewidth': max(linewidth, 0.5)}
                        plot_args['whiskerprops'] = {'linewidth': max(linewidth, 0.5)}
                        plot_args['medianprops'] = {'linewidth': max(linewidth, 0.5)}
                        plot_args['capprops'] = {'linewidth': max(linewidth, 0.5)}
                    else:
                        # Use explicit color from setting
                        outline_color = self.get_outline_color(None)  # No default color provided
                        plot_args['boxprops'] = {'edgecolor': outline_color, 'linewidth': max(linewidth, 0.5)}
                        plot_args['whiskerprops'] = {'color': outline_color, 'linewidth': max(linewidth, 0.5)}
                        plot_args['medianprops'] = {'color': outline_color, 'linewidth': max(linewidth, 0.5)}
                        plot_args['capprops'] = {'color': outline_color, 'linewidth': max(linewidth, 0.5)}
                    
                    sns.boxplot(**plot_args)

                    # If axis break is enabled, also plot on upper axis with same parameters
                    if self.ybreak_enabled and self.ax_upper is not None:
                        plot_args_upper = plot_args.copy()
                        plot_args_upper['ax'] = self.ax_upper
                        sns.boxplot(**plot_args_upper)
                        # Remove legend from upper (will be handled in apply_yaxis_break)
                        if self.ax_upper.get_legend():
                            self.ax_upper.get_legend().remove()
                    
                ax.tick_params(axis='x', which='both', direction='in', length=4, width=linewidth, top=False, bottom=True, labeltop=False, labelbottom=True)
                
            elif plot_kind == "violin":
                # For violin plots, create a completely separate args dictionary
                # with no shared parameters with other plot types
                violin_args = {}
                
                # Basic data parameters
                violin_args['data'] = df_plot
                violin_args['x'] = x_col if not swap_axes else value_col
                violin_args['y'] = value_col if not swap_axes else x_col
                violin_args['hue'] = hue_col
                violin_args['ax'] = ax
                
                # Styling parameters
                violin_args['palette'] = palette
                violin_args['linewidth'] = max(linewidth, 0.5)  # Ensure minimum visible linewidth
                
                # Determine outline color based on settings
                if self.outline_color_var.get() == "as_set":
                    if hue_col and hue_col in df_plot.columns:
                        # For grouped violin plots with 'as_set', each violin will use its own color
                        # Don't set explicit edgecolor here as Seaborn will use the palette colors
                        pass
                    else:
                        # For single color violin plot with 'as_set'
                        single_color_name = self.single_color_var.get()
                        single_color = self.custom_colors.get(single_color_name, 'black')
                        violin_args['edgecolor'] = single_color
                else:
                    # Use the explicit color from settings
                    outline_color = self.get_outline_color(None)
                    violin_args['edgecolor'] = outline_color
                
                # For ungrouped data, we need different width settings
                if hue_col is None or hue_col not in df_plot.columns:
                    # Adjust width for ungrouped data
                    violin_args['width'] = 0.7
                else:
                    # For grouped violin plots
                    violin_args['width'] = 0.8
                    violin_args['dodge'] = True
                    violin_args['gap'] = 0.15    # Add gap between violins in the same group
                
                # Add violin-specific parameters based on user preference
                if self.violin_inner_box_var.get():
                    violin_args['inner'] = "box"  # Shows a mini boxplot inside each violin
                else:
                    violin_args['inner'] = "stick"  # Just show the quartiles
                
                violin_args['scale'] = "width"  # Makes all violins have the same width
                
                # Create the violin plot with completely isolated parameters
                sns.violinplot(**violin_args)

                # If axis break is enabled, also plot on upper axis with same parameters
                if self.ybreak_enabled and self.ax_upper is not None:
                    violin_args_upper = violin_args.copy()
                    violin_args_upper['ax'] = self.ax_upper
                    sns.violinplot(**violin_args_upper)
                    # Remove legend from upper (will be handled in apply_yaxis_break)
                    if self.ax_upper.get_legend():
                        self.ax_upper.get_legend().remove()
                
                # Ensure axis ticks are properly formatted
                ax.tick_params(axis='x', which='both', direction='in', length=4, width=linewidth, top=False, bottom=True, labeltop=False, labelbottom=True)
                
                # Stripplots will be handled by the global show_stripplot functionality
            elif plot_kind == "xy":
                # In overlay mode the first iteration already melts ALL
                # value_cols, so skip subsequent iterations to avoid
                # double-plotting the same data.
                if plot_mode == 'overlay' and len(value_cols) > 1 and idx > 0:
                    continue

                # For XY plots, always use original X values (not categorical)
                if hasattr(self, 'x_categorical_map'):
                    delattr(self, 'x_categorical_map')
                    if '_x_plot' in self.df.columns:
                        self.df = self.df.drop('_x_plot', axis=1)

                if len(value_cols) == 1:
                    palette = [resolve_single_color(self.custom_colors, self.single_color_var.get())]
                else:
                    if hue_col and hue_col in df_plot.columns:
                        n = len(df_plot[hue_col].dropna().unique())
                    else:
                        n = len(value_cols)
                    palette = resolve_palette(self.custom_palettes, self.palette_var.get(), n)

                # --- Secondary Y-axis handling ---
                # Works with overlay mode (multiple Y columns, hue='Measurement')
                # AND with grouped data (single Y column, hue=group_col).
                use_sec = (self.use_secondary_yaxis_var.get()
                           and hue_col
                           and hue_col in df_plot.columns
                           and len(df_plot[hue_col].dropna().unique()) > 1)
                sec_cols = self._get_secondary_y_cols() if use_sec else set()
                all_hue_groups = list(df_plot[hue_col].dropna().unique()) if use_sec else []
                # Only activate if at least one group is on each axis
                use_sec = use_sec and sec_cols and (sec_cols != set(str(g) for g in all_hue_groups))

                if use_sec:
                    # Build full palette colour map across ALL groups
                    all_groups = list(df_plot[hue_col].dropna().unique())
                    full_palette = resolve_palette(self.custom_palettes, self.palette_var.get(), len(all_groups))
                    color_map = {name: full_palette[i] for i, name in enumerate(all_groups)}

                    # sec_cols stores strings; group values may be other types
                    primary_groups = [g for g in all_groups if str(g) not in sec_cols]
                    secondary_groups = [g for g in all_groups if str(g) in sec_cols]

                    # --- Resolve secondary marker settings ---
                    sec_mk_mode = self.secondary_marker_mode_var.get()
                    sec_mk_symbol = self.secondary_marker_symbol_var.get()
                    sec_mk_size_str = self.secondary_marker_size_var.get().strip()
                    try:
                        sec_mk_size = float(sec_mk_size_str) if sec_mk_size_str else None
                    except ValueError:
                        sec_mk_size = None
                    if sec_mk_mode == "Same as primary" and sec_mk_size is None:
                        sec_marker_override = None  # use primary settings entirely
                    else:
                        sec_marker_override = {}
                        if sec_mk_mode != "Same as primary":
                            sec_marker_override['mode'] = sec_mk_mode
                            sec_marker_override['symbol'] = sec_mk_symbol
                        if sec_mk_size is not None:
                            sec_marker_override['size'] = sec_mk_size

                    # --- Primary axis ---
                    df_primary = df_plot[df_plot[hue_col].isin(primary_groups)]
                    pal_primary = [color_map[g] for g in primary_groups]
                    self._plot_xy_base(ax, df_primary, x_col, value_col, hue_col,
                                       primary_groups, errorbar_black, linewidth,
                                       allow_legend=False, palette_override=pal_primary,
                                       group_col=group_col)
                    self._plot_xy_fitting(ax, df_primary, x_col, value_col, hue_col,
                                          pal_primary, linewidth, update_results=True, allow_legend=False)

                    # --- Secondary axis ---
                    ax2 = ax.twinx()
                    self._secondary_ax = ax2  # store for later styling
                    # Ensure primary axis data is visible through the secondary axes:
                    # make ax2 background transparent and draw primary on top.
                    ax2.patch.set_visible(False)
                    ax.set_zorder(ax2.get_zorder() + 1)
                    ax.patch.set_visible(False)
                    df_secondary = df_plot[df_plot[hue_col].isin(secondary_groups)]
                    pal_secondary = [color_map[g] for g in secondary_groups]
                    self._plot_xy_base(ax2, df_secondary, x_col, value_col, hue_col,
                                       secondary_groups, errorbar_black, linewidth,
                                       allow_legend=False, palette_override=pal_secondary,
                                       marker_override=sec_marker_override,
                                       group_col=group_col)
                    self._plot_xy_fitting(ax2, df_secondary, x_col, value_col, hue_col,
                                          pal_secondary, linewidth, update_results=False, allow_legend=False)

                    # --- Merged legend ---
                    # Build legend manually so both axes share a single legend.
                    # Use separate marker lists for primary and secondary axes so
                    # that different marker settings are reflected correctly.
                    from matplotlib.lines import Line2D
                    pri_marker_mode = self.xy_marker_mode_var.get()
                    pri_marker_symbol = self.xy_marker_symbol_var.get()
                    pri_marker_size = self.xy_marker_size_var.get()
                    sec_marker_size = sec_mk_size if sec_mk_size is not None else pri_marker_size
                    filled = self.xy_filled_var.get()
                    connect = self.xy_connect_var.get()
                    line_style = self.xy_line_style_var.get()
                    line_black = self.xy_line_black_var.get()

                    # Resolve markers per axis independently
                    pri_markers = resolve_markers(pri_marker_mode, pri_marker_symbol, len(primary_groups))
                    if sec_mk_mode == "Same as primary":
                        sec_markers = resolve_markers(pri_marker_mode, pri_marker_symbol, len(secondary_groups))
                    else:
                        sec_markers = resolve_markers(sec_mk_mode, sec_mk_symbol, len(secondary_groups))

                    # Map group -> marker symbol and size
                    marker_map = {}
                    size_map = {}
                    for i, g in enumerate(primary_groups):
                        marker_map[g] = pri_markers[i]
                        size_map[g] = pri_marker_size
                    for i, g in enumerate(secondary_groups):
                        marker_map[g] = sec_markers[i]
                        size_map[g] = sec_marker_size

                    all_handles = []
                    all_labels = []
                    for g in all_groups:
                        c = color_map[g]
                        ms = marker_map[g]
                        msz = size_map[g]
                        line_color = 'black' if line_black else c
                        if connect:
                            handle = Line2D([0], [0], marker=ms, color=line_color,
                                            markerfacecolor=c if filled else 'none',
                                            markeredgecolor=c, markersize=msz * 0.8,
                                            markeredgewidth=linewidth,
                                            linestyle=line_style, linewidth=linewidth)
                        else:
                            handle = Line2D([0], [0], marker=ms, color='none',
                                            markerfacecolor=c if filled else 'none',
                                            markeredgecolor=c, markersize=msz * 0.8,
                                            markeredgewidth=linewidth,
                                            linestyle='none')
                        all_handles.append(handle)
                        all_labels.append(str(g))
                    if all_handles:
                        self.place_legend(ax, all_handles, all_labels)
                else:
                    self._secondary_ax = None
                    self._plot_xy_base(ax, df_plot, x_col, value_col, hue_col, value_cols, errorbar_black, linewidth, allow_legend=True, group_col=group_col)
                    self._plot_xy_fitting(ax, df_plot, x_col, value_col, hue_col, palette, linewidth, update_results=True, allow_legend=True)

                if self.ybreak_enabled and self.ax_upper is not None:
                    self._plot_xy_base(self.ax_upper, df_plot, x_col, value_col, hue_col, value_cols, errorbar_black, linewidth, allow_legend=False, group_col=group_col)
                    self._plot_xy_fitting(self.ax_upper, df_plot, x_col, value_col, hue_col, palette, linewidth, update_results=False, allow_legend=False)
                    if self.ax_upper.get_legend():
                        self.ax_upper.get_legend().remove()

                ax.tick_params(axis='x', which='both', direction='in', length=4, width=linewidth, top=False, bottom=True, labeltop=False, labelbottom=True)

            elif plot_kind == "histogram":
                hist_bins = self.hist_bins_var.get()
                hist_kde = self.hist_kde_var.get()
                hist_density = self.hist_density_var.get()
                hist_stacked = self.hist_stacked_var.get()
                hist_alpha = self.hist_alpha_var.get()
                stat_type = "density" if hist_density else "count"

                if hue_col and hue_col in df_plot.columns:
                    groups = df_plot[hue_col].dropna().unique()
                    n_groups = len(groups)
                    colors = resolve_palette(self.custom_palettes, self.palette_var.get(), n_groups)
                    if hist_stacked:
                        data_list = [df_plot[df_plot[hue_col] == g][value_col].dropna().astype(float) for g in groups]
                        ax.hist(data_list, bins=hist_bins, stacked=True, color=colors[:n_groups],
                                label=[str(g) for g in groups], alpha=hist_alpha, density=hist_density,
                                edgecolor='white', linewidth=0.5)
                    else:
                        for i, g in enumerate(groups):
                            vals = df_plot[df_plot[hue_col] == g][value_col].dropna().astype(float)
                            ax.hist(vals, bins=hist_bins, color=colors[i], label=str(g),
                                    alpha=hist_alpha, density=hist_density, edgecolor='white', linewidth=0.5)
                    if hist_kde:
                        from scipy.stats import gaussian_kde
                        for i, g in enumerate(groups):
                            vals = df_plot[df_plot[hue_col] == g][value_col].dropna().astype(float)
                            if len(vals) > 1:
                                kde = gaussian_kde(vals)
                                x_range = np.linspace(vals.min(), vals.max(), 200)
                                if hist_density:
                                    ax.plot(x_range, kde(x_range), color=colors[i], linewidth=linewidth * 1.5)
                                else:
                                    ax.plot(x_range, kde(x_range) * len(vals) * (vals.max() - vals.min()) / hist_bins,
                                            color=colors[i], linewidth=linewidth * 1.5)
                    ax.legend(fontsize=int(self.fontsize_entry.get()))
                else:
                    color = resolve_single_color(self.custom_colors, self.single_color_var.get())
                    vals = df_plot[value_col].dropna().astype(float)
                    ax.hist(vals, bins=hist_bins, color=color, alpha=hist_alpha,
                            density=hist_density, edgecolor='white', linewidth=0.5)
                    if hist_kde and len(vals) > 1:
                        from scipy.stats import gaussian_kde
                        kde = gaussian_kde(vals)
                        x_range = np.linspace(vals.min(), vals.max(), 200)
                        if hist_density:
                            ax.plot(x_range, kde(x_range), color='black', linewidth=linewidth * 1.5)
                        else:
                            ax.plot(x_range, kde(x_range) * len(vals) * (vals.max() - vals.min()) / hist_bins,
                                    color='black', linewidth=linewidth * 1.5)
                ax.set_ylabel("Density" if hist_density else "Count")
                disable_plot_stat_annotations = True

            elif plot_kind == "heatmap":
                # Heatmap should only render once, not per value_col
                if idx > 0:
                    continue

                heatmap_mode = self.heatmap_mode_var.get()
                heatmap_cmap = self.heatmap_cmap_var.get()
                heatmap_annot = self.heatmap_annot_var.get()
                heatmap_fmt = self.heatmap_fmt_var.get()
                heatmap_aggfunc = self.heatmap_aggfunc_var.get()
                fontsize = int(self.fontsize_entry.get())

                # Use string aggfunc for pivot_table (avoids FutureWarning)
                aggfunc_str_map = {"mean": "mean", "median": "median", "sum": "sum", "count": "count", "std": "std"}
                agg_fn = aggfunc_str_map.get(heatmap_aggfunc, "mean")

                heatmap_data = None
                if heatmap_mode == "correlation":
                    if len(value_cols) > 1:
                        numeric_df = df_work[value_cols].apply(pd.to_numeric, errors='coerce').dropna()
                    else:
                        numeric_cols = df_work.select_dtypes(include=[np.number]).columns.tolist()
                        numeric_df = df_work[numeric_cols].dropna()
                    if numeric_df.shape[1] >= 2:
                        heatmap_data = numeric_df.corr()
                    else:
                        ax.text(0.5, 0.5, "Need at least 2 numeric columns\nfor correlation heatmap",
                                ha='center', va='center', fontsize=fontsize, transform=ax.transAxes)
                else:  # pivot mode
                    if hue_col and hue_col in df_plot.columns:
                        try:
                            df_pivot = df_plot.copy()
                            df_pivot[value_col] = pd.to_numeric(df_pivot[value_col], errors='coerce')
                            heatmap_data = df_pivot.pivot_table(values=value_col, index=x_col, columns=hue_col, aggfunc=agg_fn)
                        except Exception as e:
                            ax.text(0.5, 0.5, f"Could not create pivot heatmap:\n{e}",
                                    ha='center', va='center', fontsize=fontsize - 2, transform=ax.transAxes)
                    else:
                        ax.text(0.5, 0.5, "Pivot mode requires a Group column.\nUse 'correlation' mode or select a Group.",
                                ha='center', va='center', fontsize=fontsize, transform=ax.transAxes)

                if heatmap_data is not None:
                    from mpl_toolkits.axes_grid1 import make_axes_locatable

                    # Determine annotation font size
                    annot_fs = self.heatmap_annot_fontsize_var.get()
                    if annot_fs <= 0:
                        annot_fs = max(6, fontsize - 2)

                    # Apply colormap inversion if requested
                    effective_cmap = heatmap_cmap
                    if self.heatmap_cmap_invert_var.get():
                        if heatmap_cmap.endswith('_r'):
                            effective_cmap = heatmap_cmap[:-2]
                        else:
                            effective_cmap = heatmap_cmap + '_r'

                    hm_kwargs = dict(
                        annot=heatmap_annot, fmt=heatmap_fmt, cmap=effective_cmap,
                        ax=ax, linewidths=linewidth, linecolor='white',
                        annot_kws={"size": annot_fs},
                        cbar=False,
                    )
                    # Parse user-defined vmin/vmax (empty = auto)
                    vmin_str = self.heatmap_vmin_var.get().strip()
                    vmax_str = self.heatmap_vmax_var.get().strip()
                    if vmin_str:
                        try:
                            hm_kwargs['vmin'] = float(vmin_str)
                        except ValueError:
                            pass
                    if vmax_str:
                        try:
                            hm_kwargs['vmax'] = float(vmax_str)
                        except ValueError:
                            pass
                    # Default to -1/1 for correlation mode when not user-specified
                    if heatmap_mode == "correlation":
                        if 'vmin' not in hm_kwargs:
                            hm_kwargs['vmin'] = -1
                        if 'vmax' not in hm_kwargs:
                            hm_kwargs['vmax'] = 1

                    sns.heatmap(heatmap_data, **hm_kwargs)

                    # Colorbar via axes_divider — matches heatmap height exactly
                    cbar_pct = self.heatmap_cbar_width_var.get()
                    divider = make_axes_locatable(ax)
                    cax = divider.append_axes("right", size=f"{cbar_pct}%", pad=0.15)
                    mappable = ax.collections[0]
                    cb = self.fig.colorbar(mappable, cax=cax)
                    cb.outline.set_visible(True)
                    cb.outline.set_linewidth(linewidth)
                    cax.tick_params(labelsize=max(6, fontsize - 2))

                    ax.set_xlabel("")
                    ax.set_ylabel("")
                    ax.tick_params(axis='both', labelsize=max(6, fontsize - 1), length=0)
                    # Rotate x-labels but keep seaborn's default centering
                    for lbl in ax.get_xticklabels():
                        lbl.set_rotation(45)
                    for lbl in ax.get_yticklabels():
                        lbl.set_rotation(0)
                    try:
                        self.fig.tight_layout()
                    except Exception:
                        pass
                disable_plot_stat_annotations = True

            # --- Stripplot (if enabled and not XY/histogram/heatmap plot) ---
            if show_stripplot and plot_kind not in ("xy", "histogram", "heatmap"):
                strip_jitter_map = {
                    'None': False,
                    'Tight': 0.08,
                    'Auto': True,
                    'Wide': 0.25,
                }
                strip_alpha = max(0.0, min(1.0, float(self.strip_alpha_var.get())))
                strip_size = max(0.5, float(self.strip_size_var.get()))
                strip_marker = self.strip_marker_var.get().strip() or 'o'
                strip_color_mode = self.strip_color_mode_var.get() if hasattr(self, 'strip_color_mode_var') else 'Black'
                strip_jitter = strip_jitter_map.get(self.strip_jitter_var.get(), True)
                # Rebuild stripplot args here so swap_axes is always applied consistently
                if swap_axes:
                    stripplot_args = dict(
                        data=df_plot, y=x_col, x=value_col, hue=hue_col, dodge=True,
                        jitter=strip_jitter, marker=strip_marker, alpha=strip_alpha, size=strip_size,
                        ax=ax
                    )
                else:
                    stripplot_args = dict(
                        data=df_plot, x=x_col, y=value_col, hue=hue_col, dodge=True,
                        jitter=strip_jitter, marker=strip_marker, alpha=strip_alpha, size=strip_size,
                        ax=ax
                    )

                # First, prepare all the parameters for a single stripplot call
                
                # Apply color mode
                if strip_color_mode == 'Black':
                    # If black dots option is selected, use black color
                    stripplot_args["color"] = "black"
                    # Remove any palette parameter if it exists
                    if "palette" in stripplot_args:
                        del stripplot_args["palette"]
                elif strip_color_mode == 'Single color':
                    if hue_col:
                        # For grouped data with single color, create a single-color palette
                        single_color = resolve_single_color(self.custom_colors, self.single_color_var.get())
                        n_hue = len(df_plot[hue_col].dropna().unique())
                        stripplot_args["palette"] = [single_color] * n_hue
                    else:
                        stripplot_args["color"] = resolve_single_color(self.custom_colors, self.single_color_var.get())
                        if "palette" in stripplot_args:
                            del stripplot_args["palette"]
                elif strip_color_mode == 'Custom':
                    if hue_col:
                        # For grouped data with custom color, create a single-color palette
                        n_hue = len(df_plot[hue_col].dropna().unique())
                        stripplot_args["palette"] = [self.strip_custom_color_var.get()] * n_hue
                    else:
                        stripplot_args["color"] = self.strip_custom_color_var.get()
                        if "palette" in stripplot_args:
                            del stripplot_args["palette"]
                else:
                    # Use palette colors
                    if hue_col:
                        # Make sure stripplot uses the same palette as the barplot
                        n_hue = len(df_plot[hue_col].dropna().unique())
                        stripplot_args["palette"] = resolve_palette(self.custom_palettes, self.palette_var.get(), n_hue)
                    else:
                        # For no hue column, use the first color from palette
                        stripplot_args["palette"] = palette
                
                # Set specific parameters for bar plots without hue
                if plot_kind == 'bar' and not hue_col:
                    # Reduce jitter for more precise positioning
                    if self.strip_jitter_var.get() == 'Auto':
                        stripplot_args['jitter'] = 0.2
                    stripplot_args['dodge'] = False  # Prevent automatic dodging
                
                # Set z-order higher than bars (10) to ensure stripplot points are visible
                stripplot_args['zorder'] = 15
                
                # Suppress legend entries for stripplot (don't show duplicate labels)
                stripplot_args['legend'] = False
                
                # Make a single call to stripplot with all parameters set properly
                sns.stripplot(**stripplot_args)
                
                # If axis break is enabled, also plot stripplot on upper axis
                if self.ybreak_enabled and self.ax_upper is not None:
                    stripplot_args_upper = stripplot_args.copy()
                    stripplot_args_upper['ax'] = self.ax_upper
                    sns.stripplot(**stripplot_args_upper)

            # --- Tolerance band / mean line / mean text overlay for bar/box/violin ---
            if plot_kind in ("bar", "box", "violin"):
                tol_band = self.xy_tolerance_band_var.get()
                tol_mean_line = self.xy_tolerance_show_mean_line_var.get()
                tol_mean_text = self.xy_tolerance_show_mean_text_var.get()
                if tol_band or tol_mean_line or tol_mean_text:
                    tol_mode = self.xy_tolerance_mode_var.get()
                    tol_fixed_value = self.xy_tolerance_fixed_value_var.get()
                    # x-interval filtering (applies when x is numeric)
                    tol_xmin_str = self.xy_tolerance_xmin_var.get().strip()
                    tol_xmax_str = self.xy_tolerance_xmax_var.get().strip()
                    tol_xmin = float(tol_xmin_str) if tol_xmin_str else None
                    tol_xmax = float(tol_xmax_str) if tol_xmax_str else None

                    y_vals_all = pd.to_numeric(df_plot[value_col], errors='coerce')
                    y_vals_all = y_vals_all[y_vals_all.notna()]
                    if len(y_vals_all) > 0:
                        # Determine groups
                        if hue_col and hue_col in df_plot.columns:
                            group_names = list(df_plot[hue_col].dropna().unique())
                            gp = resolve_palette(self.custom_palettes, self.palette_var.get(), len(group_names))
                            color_map = {name: gp[i] for i, name in enumerate(group_names)}
                        else:
                            group_names = [None]
                            color_map = {None: palette[0] if palette else 'black'}

                        text_y = 0.98
                        for gname in group_names:
                            if gname is not None:
                                g_mask = df_plot[hue_col] == gname
                                g_y = pd.to_numeric(df_plot.loc[g_mask, value_col], errors='coerce')
                                g_x = pd.to_numeric(df_plot.loc[g_mask, x_col], errors='coerce')
                            else:
                                g_y = y_vals_all.copy()
                                g_x = pd.to_numeric(df_plot[x_col], errors='coerce')
                            g_y = g_y[g_y.notna()]
                            # Apply x-interval filter if specified
                            if tol_xmin is not None or tol_xmax is not None:
                                valid_x = pd.Series(True, index=g_y.index)
                                if tol_xmin is not None:
                                    valid_x &= g_x >= tol_xmin
                                if tol_xmax is not None:
                                    valid_x &= g_x <= tol_xmax
                                g_y = g_y[valid_x]
                            if len(g_y) == 0:
                                continue
                            g_mean = g_y.mean()
                            g_sd = g_y.std(ddof=1) if len(g_y) > 1 else 0.0
                            c = color_map.get(gname, 'black')
                            if tol_band:
                                if tol_mode == 'fixed':
                                    y_lower = g_mean - tol_fixed_value
                                    y_upper = g_mean + tol_fixed_value
                                else:
                                    tol = self.xy_tolerance_value_var.get() / 100.0
                                    y_lower = g_mean * (1 - tol)
                                    y_upper = g_mean * (1 + tol)
                                ax.axhspan(y_lower, y_upper, facecolor=c, alpha=0.12, edgecolor='none', zorder=0)
                            if tol_mean_line:
                                ax.axhline(g_mean, color=c, linewidth=0.5, linestyle='--', alpha=0.5, zorder=0)
                            if tol_mean_text:
                                label = f'{gname}: ' if gname is not None else ''
                                ax.text(0.02, text_y, f'{label}Mean = {g_mean:.4g}, SD = {g_sd:.4g}',
                                        transform=ax.transAxes, fontsize=8, verticalalignment='top', color=c,
                                        bbox=dict(boxstyle='round,pad=0.3', facecolor='white', alpha=0.7, edgecolor='none'))
                                text_y -= 0.05

            # --- Always rebuild legend after all plotting ---
            if hue_col and (plot_kind == "box" or plot_kind == "violin"):
                import matplotlib.patches as mpatches
                hue_levels = list(df_plot[hue_col].dropna().unique())
                palette_full = resolve_palette(self.custom_palettes, self.palette_var.get(), len(hue_levels))
                handles = [mpatches.Patch(facecolor=palette_full[i], edgecolor='black', label=str(hue_levels[i])) for i in range(len(hue_levels))]
                ax.legend(
                    handles,
                    [str(l) for l in hue_levels],
                    loc="upper center", bbox_to_anchor=(0.5, 1.18), borderaxespad=0,
                    frameon=False, fontsize=fontsize,
                    ncol=self.optimize_legend_layout(ax, handles, [str(l) for l in hue_levels], fontsize=fontsize)
                )
            elif hue_col and plot_kind == "bar":
                # Get all handles and labels
                handles, labels = ax.get_legend_handles_labels()
                
                # For multiple y-axis columns, we need to handle the legend differently
                if len(value_cols) > 1 and hue_col == 'Measurement':
                    # Create a dictionary to store unique labels and their handles
                    unique_labels = {}
                    unique_handles = []
                    
                    # Get the first occurrence of each label
                    for h, label in zip(handles, labels):
                        if label not in unique_labels:
                            unique_labels[label] = h
                    
                    # Create the legend with unique entries
                    if unique_labels:
                        ax.legend(
                            unique_labels.values(),
                            unique_labels.keys(),
                            loc="upper center", 
                            bbox_to_anchor=(0.5, 1.18), 
                            borderaxespad=0,
                            frameon=False, 
                            fontsize=fontsize,
                            ncol=self.optimize_legend_layout(ax, list(unique_labels.values()), list(unique_labels.keys()), fontsize=fontsize)
                        )
                else:
                    # Original behavior for single y-axis column
                    from matplotlib.patches import Rectangle
                    bar_handles = [h for h in handles if isinstance(h, Rectangle) and h.get_height() != 0]
                    bar_labels = [l for h, l in zip(handles, labels) if isinstance(h, Rectangle) and h.get_height() != 0]
                    if not bar_handles:  # fallback: use all handles
                        bar_handles, bar_labels = handles, labels
                    ax.legend(
                        bar_handles,
                        bar_labels,
                        loc="upper center", 
                        bbox_to_anchor=(0.5, 1.18), 
                        borderaxespad=0,
                        frameon=False, 
                        fontsize=fontsize,
                        ncol=self.optimize_legend_layout(ax, bar_handles, bar_labels, fontsize=fontsize)
                    )
            elif hue_col and plot_kind == "xy" and not getattr(self, '_secondary_ax', None):
                # Build legend with marker symbols using palette colors directly
                from matplotlib.lines import Line2D
                
                # Get unique group names and their colors from custom palette (same as XY plot uses)
                group_names = list(df_plot[hue_col].dropna().unique())
                palette_full = resolve_palette(self.custom_palettes, self.palette_var.get(), len(group_names))
                
                marker_symbol = self.xy_marker_symbol_var.get()
                marker_mode = self.xy_marker_mode_var.get()
                marker_size = self.xy_marker_size_var.get()
                filled = self.xy_filled_var.get()
                connect = self.xy_connect_var.get()
                line_style = self.xy_line_style_var.get()
                line_black = self.xy_line_black_var.get()
                markers = resolve_markers(marker_mode, marker_symbol, len(group_names))
                
                # Create legend handles with markers (and lines if connecting)
                legend_handles = []
                legend_labels = []
                for i, name in enumerate(group_names):
                    color = palette_full[i]
                    ms = markers[i]
                    line_color = 'black' if line_black else color
                    
                    if connect:
                        # Show both marker and line
                        marker_handle = Line2D([0], [0], marker=ms,
                                              color=line_color,
                                              markerfacecolor=color if filled else 'none',
                                              markeredgecolor=color,
                                              markersize=marker_size * 0.8,
                                              markeredgewidth=linewidth,
                                              linestyle=line_style,
                                              linewidth=linewidth)
                    else:
                        # Show only marker
                        marker_handle = Line2D([0], [0], marker=ms, color='none',
                                              markerfacecolor=color if filled else 'none',
                                              markeredgecolor=color,
                                              markersize=marker_size * 0.8,
                                              markeredgewidth=linewidth,
                                              linestyle='none')
                    legend_handles.append(marker_handle)
                    legend_labels.append(str(name))
                
                if legend_handles:
                    ax.legend(
                        legend_handles, legend_labels,
                        loc="upper center", bbox_to_anchor=(0.5, 1.18), borderaxespad=0,
                        frameon=False, fontsize=fontsize,
                        ncol=self.optimize_legend_layout(ax, legend_handles, legend_labels, fontsize=fontsize)
                    )

            # Set categorical tick labels for bar, box, and violin plots using categorical mapping
            if plot_kind in ["bar", "box", "violin"] and hasattr(self, 'x_categorical_reverse_map') and not swap_axes:
                # Extract labels from our categorical mapping
                x_tick_locs = sorted(self.x_categorical_reverse_map.keys())
                x_tick_labels = [self.x_categorical_reverse_map[i] for i in x_tick_locs]
                if swap_axes:
                    ax.set_yticks(x_tick_locs)
                    rotation_angle = 0
                    ax.set_yticklabels(x_tick_labels, rotation=rotation_angle, fontsize=fontsize)
                else:
                    ax.set_xticks(x_tick_locs)
                    # Set appropriate rotation based on number of labels and existing settings
                    rotation_angle = 45 if len(x_tick_labels) > 3 else 0
                    ax.set_xticklabels(x_tick_labels, rotation=rotation_angle, fontsize=fontsize)

            # --- Grids ---
            if show_hgrid:
                ax.grid(which='major', axis='y' if not swap_axes else 'x', linestyle='-', color='gray', alpha=0.5, visible=True, linewidth=linewidth)
            if show_vgrid:
                ax.grid(which='major', axis='x' if not swap_axes else 'y', linestyle='-', color='gray', alpha=0.5, visible=True, linewidth=linewidth)

            # --- Frame (spines) ---
            for spine in ax.spines.values():
                spine.set_visible(show_frame)
                spine.set_linewidth(linewidth)
            for side in ['bottom', 'left']:
                if not show_frame:
                    ax.spines[side].set_visible(True)
                    ax.spines[side].set_linewidth(linewidth)

            # --- Axis labels ---
            if swap_axes:
                ax.set_ylabel(self.xlabel_entry.get() or original_x_col, fontsize=fontsize)
                ax.set_xlabel(value_col if n_rows > 1 else (self.ylabel_entry.get() or value_col), fontsize=fontsize)
            else:
                # Enable math text rendering
                plt.rcParams['mathtext.default'] = 'regular'
                ax.set_xlabel(self.xlabel_entry.get() or x_col, fontsize=fontsize)
                # Enable math text rendering
                plt.rcParams['mathtext.default'] = 'regular'
                ax.set_ylabel(value_col if n_rows > 1 else (self.ylabel_entry.get() or value_col), fontsize=fontsize)

            rotation = 90 if self.label_orientation.get() == 'vertical' and not swap_axes else 0
            ax.tick_params(axis='x', labelsize=fontsize, rotation=rotation, direction='in', length=4, width=linewidth)
            ax.tick_params(axis='y', labelsize=fontsize, direction='in', length=4, width=linewidth, color='black', left=True)

            if plot_kind == "bar":
                if swap_axes:
                    ax.tick_params(axis='y', which='both', length=0)
                    ax.tick_params(axis='x', which='both', length=4, width=linewidth)
                else:
                    ax.tick_params(axis='x', which='both', length=0)
                    ax.tick_params(axis='y', which='both', length=4, width=linewidth)

            # --- The rest of your axis/tick/statistics/annotation code ---
            try:
                def _parse_float(val):
                    s = str(val).strip()
                    if not s:
                        return None
                    try:
                        return float(s)
                    except Exception:
                        import re
                        m = re.search(r"[-+]?\d*\.?\d+(?:[eE][-+]?\d+)?", s)
                        return float(m.group(0)) if m else None

                def _parse_int(val):
                    s = str(val).strip()
                    if not s:
                        return None
                    try:
                        return int(s)
                    except Exception:
                        import re
                        m = re.search(r"[-+]?\d+", s)
                        return int(m.group(0)) if m else None

                ymin = _parse_float(self.ymin_entry.get())
                ymax = _parse_float(self.ymax_entry.get())
                yinterval = _parse_float(self.yinterval_entry.get())
                minor_ticks = _parse_int(self.minor_ticks_entry.get())

                xmin = _parse_float(self.xmin_entry.get())
                xmax = _parse_float(self.xmax_entry.get())
                xinterval = _parse_float(self.xinterval_entry.get())
                xminor_ticks = _parse_int(self.xminor_ticks_entry.get())

                # Read log flags early so we can skip linear locators for log axes
                use_log_y_early = self.logscale_var.get()
                use_log_x_early = self.xlogscale_var.get()

                if not swap_axes:
                    # Y-axis settings
                    if ymin is not None or ymax is not None:
                        ax.set_ylim(bottom=ymin, top=ymax)
                    if yinterval and not use_log_y_early:
                        ax.yaxis.set_major_locator(MultipleLocator(yinterval))
                    if not use_log_y_early:
                        if minor_ticks:
                            ax.yaxis.set_minor_locator(AutoMinorLocator(minor_ticks + 1))
                            ax.tick_params(axis='y', which='minor', direction='in', length=2, width=linewidth, color='black', left=True)
                        else:
                            ax.yaxis.set_minor_locator(NullLocator())
                            ax.tick_params(axis='y', which='minor', length=0)
                    # X-axis settings (for XY plots)
                    if xmin is not None or xmax is not None:
                        ax.set_xlim(left=xmin, right=xmax)
                    if xinterval and not use_log_x_early:
                        ax.xaxis.set_major_locator(MultipleLocator(xinterval))
                    if not use_log_x_early:
                        if xminor_ticks:
                            ax.xaxis.set_minor_locator(AutoMinorLocator(xminor_ticks + 1))
                            ax.tick_params(axis='x', which='minor', direction='in', length=2, width=linewidth, color='black', bottom=True)
                        else:
                            ax.xaxis.set_minor_locator(NullLocator())
                            ax.tick_params(axis='x', which='minor', length=0)
                else:
                    # X-axis settings (swapped)
                    if ymin is not None or ymax is not None:
                        ax.set_xlim(left=ymin, right=ymax)
                    if yinterval and not use_log_y_early:
                        ax.xaxis.set_major_locator(MultipleLocator(yinterval))
                    if not use_log_y_early:
                        if minor_ticks:
                            ax.xaxis.set_minor_locator(AutoMinorLocator(minor_ticks + 1))
                            ax.tick_params(axis='x', which='minor', direction='in', length=2, width=linewidth, color='black', bottom=True)
                        else:
                            ax.xaxis.set_minor_locator(NullLocator())
                            ax.tick_params(axis='x', which='minor', length=0)
                    # Y-axis settings (swapped, for XY plots)
                    if xmin is not None or xmax is not None:
                        ax.set_ylim(bottom=xmin, top=xmax)
                    if xinterval and not use_log_x_early:
                        ax.yaxis.set_major_locator(MultipleLocator(xinterval))
                    if not use_log_x_early:
                        if xminor_ticks:
                            ax.yaxis.set_minor_locator(AutoMinorLocator(xminor_ticks + 1))
                            ax.tick_params(axis='y', which='minor', direction='in', length=2, width=linewidth, color='black', left=True)
                        else:
                            ax.yaxis.set_minor_locator(NullLocator())
                            ax.tick_params(axis='y', which='minor', length=0)
            except Exception as e:
                print(f"Axis setting error: {e}")

            # --- Custom Y-Band ---
            try:
                if self.yband_enable_var.get():
                    yb_min_str = self.yband_min_var.get().strip()
                    yb_max_str = self.yband_max_var.get().strip()
                    if yb_min_str and yb_max_str:
                        yb_min = float(yb_min_str)
                        yb_max = float(yb_max_str)
                        yb_alpha = self.yband_alpha_var.get()
                        yb_color = self.yband_color_var.get().strip() or 'gray'
                        if not swap_axes:
                            ax.axhspan(yb_min, yb_max, facecolor=yb_color, alpha=yb_alpha, edgecolor='none', zorder=0)
                        else:
                            ax.axvspan(yb_min, yb_max, facecolor=yb_color, alpha=yb_alpha, edgecolor='none', zorder=0)
            except Exception as e:
                print(f"Custom Y-band error: {e}")

            # --- Custom X-Band ---
            try:
                if self.xband_enable_var.get():
                    xb_min_str = self.xband_min_var.get().strip()
                    xb_max_str = self.xband_max_var.get().strip()
                    if xb_min_str and xb_max_str:
                        xb_min = float(xb_min_str)
                        xb_max = float(xb_max_str)
                        xb_alpha = self.xband_alpha_var.get()
                        xb_color = self.xband_color_var.get().strip() or 'gray'
                        if not swap_axes:
                            ax.axvspan(xb_min, xb_max, facecolor=xb_color, alpha=xb_alpha, edgecolor='none', zorder=0)
                        else:
                            ax.axhspan(xb_min, xb_max, facecolor=xb_color, alpha=xb_alpha, edgecolor='none', zorder=0)
            except Exception as e:
                print(f"Custom X-band error: {e}")

            # Apply logarithmic scales first
            # Y-axis logarithmic scale
            use_log_y = self.logscale_var.get()
            if use_log_y:
                # Get Y-axis log base
                y_log_base = int(self.ylog_base_var.get())
                if not swap_axes:
                    ax.set_yscale('log', base=y_log_base)
                else:
                    ax.set_xscale('log', base=y_log_base)
            
            # X-axis logarithmic scale
            use_log_x = self.xlogscale_var.get()
            if use_log_x:
                # Get X-axis log base
                x_log_base = int(self.xlog_base_var.get())
                if not swap_axes:
                    ax.set_xscale('log', base=x_log_base)
                else:
                    ax.set_yscale('log', base=x_log_base)

            # Apply appropriate tickers/locators for Y-axis
            minor_ticks_str = self.minor_ticks_entry.get().strip()
            minor_ticks_val = None
            if minor_ticks_str:
                try:
                    minor_ticks_val = int(minor_ticks_str)
                except ValueError:
                    pass

            if use_log_y:
                # Log scale: ignore Major Interval, set up proper LogLocator
                y_log_base = int(self.ylog_base_var.get())
                target_axis = ax.yaxis if not swap_axes else ax.xaxis
                target_axis_name = 'y' if not swap_axes else 'x'
                target_axis.set_major_locator(LogLocator(base=y_log_base, numticks=10))

                if minor_ticks_val and minor_ticks_val > 0:
                    # User requested specific number of minor ticks
                    if y_log_base == 10:
                        if minor_ticks_val >= 9:
                            subs = np.arange(2, 10)
                        else:
                            step = max(1, int(8 / minor_ticks_val))
                            subs = np.arange(2, 10, step)[:minor_ticks_val]
                    else:
                        if minor_ticks_val == 1:
                            subs = [1.5]
                        elif minor_ticks_val == 2:
                            subs = [1.33, 1.66]
                        elif minor_ticks_val == 3:
                            subs = [1.25, 1.5, 1.75]
                        else:
                            subs = np.linspace(1, 2, minor_ticks_val + 2)[1:-1]
                    target_axis.set_minor_locator(LogLocator(base=y_log_base, subs=subs, numticks=20))
                    ax.tick_params(axis=target_axis_name, which='minor', direction='in',
                                  length=2, width=linewidth / 2, color='black')
                else:
                    # Empty or 0: use default log minor ticks (all subdivisions)
                    default_subs = np.arange(2, y_log_base) if y_log_base <= 10 else 'auto'
                    target_axis.set_minor_locator(LogLocator(base=y_log_base, subs=default_subs, numticks=20))
                    ax.tick_params(axis=target_axis_name, which='minor', direction='in',
                                  length=2, width=linewidth / 2, color='black')
            elif minor_ticks_val and minor_ticks_val > 0:
                # Linear scale with minor ticks
                if not swap_axes:
                    ax.yaxis.set_minor_locator(AutoMinorLocator(minor_ticks_val + 1))
                    ax.tick_params(axis='y', which='minor', direction='in',
                                  length=2, width=linewidth, color='black', left=True)
                else:
                    ax.xaxis.set_minor_locator(AutoMinorLocator(minor_ticks_val + 1))
                    ax.tick_params(axis='x', which='minor', direction='in',
                                  length=2, width=linewidth, color='black', bottom=True)
            else:
                # No minor ticks requested (linear)
                if not swap_axes:
                    ax.yaxis.set_minor_locator(NullLocator())
                    ax.tick_params(axis='y', which='minor', length=0)
                else:
                    ax.xaxis.set_minor_locator(NullLocator())
                    ax.tick_params(axis='x', which='minor', length=0)
                    
            # Apply appropriate tickers/locators for X-axis
            xminor_ticks_str = self.xminor_ticks_entry.get().strip()
            xminor_ticks_val = None
            if xminor_ticks_str:
                try:
                    xminor_ticks_val = int(xminor_ticks_str)
                except ValueError:
                    pass

            if use_log_x:
                # Log scale: ignore Major Interval, set up proper LogLocator
                x_log_base = int(self.xlog_base_var.get())
                target_axis = ax.xaxis if not swap_axes else ax.yaxis
                target_axis_name = 'x' if not swap_axes else 'y'
                target_axis.set_major_locator(LogLocator(base=x_log_base, numticks=10))

                if xminor_ticks_val and xminor_ticks_val > 0:
                    # User requested specific number of minor ticks
                    if x_log_base == 10:
                        if xminor_ticks_val >= 9:
                            subs = np.arange(2, 10)
                        else:
                            step = max(1, int(8 / xminor_ticks_val))
                            subs = np.arange(2, 10, step)[:xminor_ticks_val]
                    else:
                        if xminor_ticks_val == 1:
                            subs = [1.5]
                        elif xminor_ticks_val == 2:
                            subs = [1.33, 1.66]
                        elif xminor_ticks_val == 3:
                            subs = [1.25, 1.5, 1.75]
                        else:
                            subs = np.linspace(1, 2, xminor_ticks_val + 2)[1:-1]
                    target_axis.set_minor_locator(LogLocator(base=x_log_base, subs=subs, numticks=20))
                    ax.tick_params(axis=target_axis_name, which='minor', direction='in',
                                  length=2, width=linewidth / 2, color='black')
                else:
                    # Empty or 0: use default log minor ticks (all subdivisions)
                    default_subs = np.arange(2, x_log_base) if x_log_base <= 10 else 'auto'
                    target_axis.set_minor_locator(LogLocator(base=x_log_base, subs=default_subs, numticks=20))
                    ax.tick_params(axis=target_axis_name, which='minor', direction='in',
                                  length=2, width=linewidth / 2, color='black')
            elif xminor_ticks_val and xminor_ticks_val > 0:
                # Linear scale with minor ticks
                if not swap_axes:
                    ax.xaxis.set_minor_locator(AutoMinorLocator(xminor_ticks_val + 1))
                    ax.tick_params(axis='x', which='minor', direction='in',
                                  length=2, width=linewidth, color='black', bottom=True)
                else:
                    ax.yaxis.set_minor_locator(AutoMinorLocator(xminor_ticks_val + 1))
                    ax.tick_params(axis='y', which='minor', direction='in',
                                  length=2, width=linewidth, color='black', left=True)
            else:
                # No minor ticks requested (linear)
                if not swap_axes:
                    ax.xaxis.set_minor_locator(NullLocator())
                    ax.tick_params(axis='x', which='minor', length=0)
                else:
                    ax.yaxis.set_minor_locator(NullLocator())
                    ax.tick_params(axis='y', which='minor', length=0)
                    
            # Set general tick parameters
            ax.tick_params(axis='both', which='both', direction='in', width=linewidth)
            ax.tick_params(axis='both', which='major', length=4)
            # Ensure minor ticks never have labels
            ax.tick_params(axis='both', which='minor', labelsize=0, labelbottom=False, labeltop=False, 
                           labelleft=False, labelright=False)

            # --- Apply secondary Y-axis styling ---
            if hasattr(self, '_secondary_ax') and self._secondary_ax is not None:
                ax2 = self._secondary_ax
                try:
                    # Label
                    sec_label = self.secondary_ylabel_entry.get().strip() if hasattr(self, 'secondary_ylabel_entry') else ''
                    if sec_label:
                        ax2.set_ylabel(sec_label, fontsize=fontsize)

                    # Limits
                    sec_ymin_str = self.secondary_ymin_entry.get().strip() if hasattr(self, 'secondary_ymin_entry') else ''
                    sec_ymax_str = self.secondary_ymax_entry.get().strip() if hasattr(self, 'secondary_ymax_entry') else ''
                    sec_ymin = float(sec_ymin_str) if sec_ymin_str else None
                    sec_ymax = float(sec_ymax_str) if sec_ymax_str else None
                    if sec_ymin is not None or sec_ymax is not None:
                        ax2.set_ylim(bottom=sec_ymin, top=sec_ymax)

                    # Log scale
                    sec_log = self.secondary_ylog_var.get()
                    if sec_log:
                        sec_log_base = int(self.secondary_ylog_base_var.get())
                        ax2.set_yscale('log', base=sec_log_base)
                        ax2.yaxis.set_major_locator(LogLocator(base=sec_log_base, numticks=10))
                    else:
                        # Major interval
                        sec_interval_str = self.secondary_yinterval_entry.get().strip() if hasattr(self, 'secondary_yinterval_entry') else ''
                        if sec_interval_str:
                            sec_interval = float(sec_interval_str)
                            if sec_interval > 0:
                                ax2.yaxis.set_major_locator(MultipleLocator(sec_interval))
                        # Minor ticks
                        sec_minor_str = self.secondary_yminor_entry.get().strip() if hasattr(self, 'secondary_yminor_entry') else ''
                        if sec_minor_str:
                            sec_minor = int(sec_minor_str)
                            if sec_minor > 0:
                                ax2.yaxis.set_minor_locator(AutoMinorLocator(sec_minor + 1))
                                ax2.tick_params(axis='y', which='minor', direction='in', length=2, width=linewidth, right=True)
                            else:
                                ax2.yaxis.set_minor_locator(NullLocator())
                        else:
                            ax2.yaxis.set_minor_locator(NullLocator())

                    # Tick formatting
                    ax2.tick_params(axis='y', which='both', direction='in', width=linewidth, labelsize=fontsize)
                    ax2.tick_params(axis='y', which='major', length=4)

                    # Frame / spines — always show right spine for secondary axis
                    for spine_name in ['top', 'bottom', 'left']:
                        ax2.spines[spine_name].set_visible(False)
                    ax2.spines['right'].set_visible(True)
                    ax2.spines['right'].set_linewidth(linewidth)

                    # Color axis to match data
                    color_mode = self.secondary_yaxis_color_var.get()  # 'all', 'label_only', 'none'
                    if color_mode in ('all', 'label_only'):
                        sec_cols_set = self._get_secondary_y_cols()
                        if hue_col and hue_col in df_plot.columns:
                            all_groups = list(df_plot[hue_col].dropna().unique())
                            full_palette = resolve_palette(self.custom_palettes, self.palette_var.get(), len(all_groups))
                            color_map = {name: full_palette[i] for i, name in enumerate(all_groups)}
                            sec_groups = [g for g in all_groups if g in sec_cols_set]
                            if len(sec_groups) == 1:
                                axis_color = color_map[sec_groups[0]]
                                ax2.yaxis.label.set_color(axis_color)
                                if color_mode == 'all':
                                    ax2.spines['right'].set_color(axis_color)
                                    ax2.tick_params(axis='y', colors=axis_color)
                except Exception as e:
                    print(f"Secondary Y-axis styling error: {e}")

            if plot_kind == "bar":
                if swap_axes:
                    ax.tick_params(axis='y', which='both', length=0)
                    ax.tick_params(axis='x', which='major', bottom=True, top=False, length=4, width=linewidth, color='black')
                else:
                    ax.tick_params(axis='x', which='both', length=0)
                    ax.tick_params(axis='y', which='major', left=True, right=False, length=4, width=linewidth, color='black')
            
            # Apply tick label orientation based on user selection
            orientation = self.label_orientation.get()
            if not swap_axes:
                # X-axis orientation when axes are not swapped
                if orientation == "horizontal":
                    ax.tick_params(axis='x', which='major', labelrotation=0)
                elif orientation == "vertical":
                    ax.tick_params(axis='x', which='major', labelrotation=90)
                elif orientation == "angled":
                    # For angled labels, we need to set both rotation and alignment to center properly
                    ax.tick_params(axis='x', which='major', labelrotation=45)
                    # Set proper alignment for angled labels to center under their ticks
                    for label in ax.get_xticklabels():
                        label.set_horizontalalignment('right')
                        label.set_rotation_mode('anchor')
            else:
                # Y-axis orientation when axes are swapped (becomes the category axis)
                if orientation == "horizontal":
                    ax.tick_params(axis='y', which='major', labelrotation=0)
                elif orientation == "vertical":
                    ax.tick_params(axis='y', which='major', labelrotation=90)
                elif orientation == "angled":
                    # For angled labels, we need to set both rotation and alignment to center properly
                    ax.tick_params(axis='y', which='major', labelrotation=45)
                    # Set proper alignment for angled labels to center under their ticks
                    for label in ax.get_yticklabels():
                        label.set_verticalalignment('top')
                        label.set_rotation_mode('anchor')

            ax_position = [left_margin / fig_width,
                           bottom_margin / fig_height,
                           plot_width / fig_width,
                           plot_height / fig_height]
            ax.set_position(ax_position)
            if hasattr(self, '_secondary_ax') and self._secondary_ax is not None:
                self._secondary_ax.set_position(ax_position)

            # --- Statistics/Annotations ---
            # In overlay mode, all iterations produce identical melted data,
            # so only calculate statistics and add annotations on the first pass.
            # Annotation symbols are taken from the result object, the same one the
            # Statistical Details window displays.
            if self.use_stats_var.get() and not (plot_mode == 'overlay' and len(value_cols) > 1 and idx > 0):
                try:
                    value_label = ", ".join(value_cols) if value_col == '_plotted_value' else value_col
                    result = self.calculate_statistics(df_plot, x_col, value_col, hue_col, value_label=value_label)

                    show_annotations = getattr(self, 'show_statistics_annotations_var', None)
                    if (result is not None and not disable_plot_stat_annotations
                            and show_annotations is not None and show_annotations.get()):
                        annot_x_col = x_col
                        annot_y_col = value_col
                        annot_orient = 'v'
                        if swap_axes and plot_kind in ("bar", "box", "violin"):
                            annot_x_col = value_col
                            annot_y_col = x_col
                            annot_orient = 'h'

                        grouped = result.structure == 'grouped'
                        drawable = [c for c in result.comparisons if np.isfinite(c.p_value)]
                        # Grouped data: one annotator per x category (brackets between groups)
                        batches = {}
                        for c in drawable:
                            batches.setdefault(c.category if grouped else None, []).append(c)

                        for category, batch in batches.items():
                            if grouped:
                                pairs = [[(c.category, c.group1), (c.category, c.group2)] for c in batch]
                            else:
                                pairs = [[c.group1, c.group2] for c in batch]
                            try:
                                annotator = Annotator(ax, pairs, data=df_plot, x=annot_x_col, y=annot_y_col,
                                                      hue=hue_col if grouped else None, orient=annot_orient)
                                annotator.configure(test=None, loc='inside', verbose=0,
                                                    line_width=self.linewidth.get(), color='black')
                                annotator.set_custom_annotations([c.significance for c in batch])
                                annotator.annotate()
                            except Exception as e:
                                print(f"[DEBUG] Error adding annotations for {result.label(category)}: {e}")

                    # Save the figure for later reference
                    fig = ax.figure
                except Exception as e:
                    ax.text(0.01, 0.98, f"Stats error: {e}", transform=ax.transAxes, fontsize=fontsize*0.8, va='top', ha='left',
                            bbox=dict(boxstyle="round,pad=0.3", fc="white", alpha=0.8))
            # Reset all linewidths (defensive: after annotations/statistics)
            for spine in ax.spines.values():
                spine.set_linewidth(linewidth)
            ax.tick_params(axis='both', which='both', width=linewidth)
            # (grid lines already set above)

        # Apply Y-axis break if enabled
        if self.ybreak_enabled and self.ax_upper is not None and self.ax_lower is not None:
            self.apply_yaxis_break(self.ax_lower, self.ax_upper, self.ybreak_min, self.ybreak_max,
                                  show_frame, linewidth)

        try:
            self._sync_custom_marks_vars_from_ui()
            x_marks = self._parse_custom_marks(self.custom_x_marks_var.get() if hasattr(self, 'custom_x_marks_var') else '', axis='x')
            y_marks = self._parse_custom_marks(self.custom_y_marks_var.get() if hasattr(self, 'custom_y_marks_var') else '', axis='y')
            for _ax in self.fig.axes:
                draw_x_labels = True
                if getattr(self, 'ybreak_enabled', False) and getattr(self, 'ax_upper', None) is not None and _ax is self.ax_upper:
                    draw_x_labels = False
                self._apply_custom_marks_to_axis(_ax, 'x', x_marks, linewidth=linewidth, fontsize=fontsize, draw_labels=draw_x_labels)
                self._apply_custom_marks_to_axis(_ax, 'y', y_marks, linewidth=linewidth, fontsize=fontsize, draw_labels=True)
        except Exception:
            pass
        
        # Apply legend settings from UI to all axes
        legend_visible = self.legend_visible_var.get()
        legend_position = self.legend_position_var.get()
        legend_ncol = self.legend_ncol_var.get()
        
        for ax in self.fig.axes:
            old_legend = ax.get_legend()
            if old_legend:
                # Get handles and labels from existing legend
                handles = old_legend.legend_handles
                labels = [t.get_text() for t in old_legend.get_texts()]
                
                # Remove old legend
                old_legend.remove()
                
                if not legend_visible or not handles:
                    continue
                
                # Determine number of columns
                if legend_ncol > 0:
                    ncol = legend_ncol
                else:
                    ncol = self.optimize_legend_layout(ax, handles, labels, fontsize=fontsize)
                
                # Create new legend with user settings
                if legend_position == "outside right":
                    new_legend = ax.legend(handles, labels, bbox_to_anchor=(1.02, 1), loc='upper left',
                                          borderaxespad=0., frameon=False, fontsize=fontsize, ncol=ncol)
                elif legend_position == "outside top":
                    # For axis break, the "main" axes bbox is the pre-split bbox stored during apply_yaxis_break.
                    # Anchor the outside-top legend in FIGURE coordinates so its distance to the plot area
                    # matches the non-broken plot.
                    if getattr(self, 'ybreak_enabled', False) and hasattr(self, '_ybreak_base_pos') and self._ybreak_base_pos is not None:
                        base_pos = self._ybreak_base_pos
                        x_center = base_pos.x0 + base_pos.width / 2
                        y_top = base_pos.y0 + base_pos.height
                        new_legend = ax.legend(
                            handles, labels,
                            bbox_to_anchor=(x_center, y_top + base_pos.height * 0.15),
                            bbox_transform=self.fig.transFigure,
                            loc='upper center',
                            borderaxespad=0., frameon=False, fontsize=fontsize, ncol=ncol
                        )
                    else:
                        new_legend = ax.legend(handles, labels, bbox_to_anchor=(0.5, 1.15), loc='upper center',
                                              borderaxespad=0., frameon=False, fontsize=fontsize, ncol=ncol)
                else:
                    # Standard matplotlib positions
                    new_legend = ax.legend(handles, labels, loc=legend_position, frameon=False,
                                          fontsize=fontsize, ncol=ncol)
                
                # Make legend draggable
                if new_legend:
                    new_legend.set_draggable(True)
        
        # Display interactive preview (before saving, to preserve figure state)
        self.display_preview()

    def apply_yaxis_break(self, ax_lower, ax_upper, break_min, break_max, show_frame, linewidth):
        """
        Apply Y-axis break styling to the dual axes.
        Copies plot elements from lower to upper, sets y-limits, hides spines, adds break markers.
        """
        # Get current y-limits from the lower axis (which has all the data)
        y_data_min, y_data_max = ax_lower.get_ylim()
        
        # Get user-specified y-axis limits if provided
        try:
            user_ymin = float(self.ymin_entry.get()) if self.ymin_entry.get().strip() else None
        except ValueError:
            user_ymin = None
        try:
            user_ymax = float(self.ymax_entry.get()) if self.ymax_entry.get().strip() else None
        except ValueError:
            user_ymax = None
        
        # Set y-limits for lower axis (from 0 or user min to break_min)
        lower_ymin = user_ymin if user_ymin is not None else 0
        ax_lower.set_ylim(lower_ymin, break_min)
        
        # Set y-limits for upper axis (from break_max to data max or user max)
        upper_ymax = user_ymax if user_ymax is not None else y_data_max * 1.05
        ax_upper.set_ylim(break_max, upper_ymax)
        
        # Reposition axes while PRESERVING the original y-scale.
        # Previous behavior renormalized (lower+upper) to fill the entire plot height,
        # making the visible bars/points appear larger than the non-broken plot.
        #
        # New behavior: allocate a *proportional* gap height that corresponds to the removed
        # y-range (break_max - break_min). This keeps pixels-per-y-unit consistent with the
        # non-broken plot.
        lower_range = break_min - lower_ymin
        upper_range = upper_ymax - break_max
        total_visible_range = lower_range + upper_range
        
        if total_visible_range > 0:
            # IMPORTANT: the app later sets the "main" axis position explicitly via ax.set_position(...)
            # (see ax_position assignment in plot_graph). When axis break is enabled, that adjustment
            # is applied to ax_lower (the "main" axis) but not necessarily to the combined two-subplot
            # bbox from plt.subplots. If we base our layout on the combined bbox, the broken-axis plot
            # area can become larger than the non-broken plot.
            #
            # Therefore, always split WITHIN the final current bbox of ax_lower.
            base_pos = ax_lower.get_position().frozen()
            self._ybreak_base_pos = base_pos
            left = base_pos.x0
            width = base_pos.width
            bottom = base_pos.y0
            total_height = base_pos.height
            top = bottom + total_height

            gap_frac = getattr(self, 'ybreak_gap', None)
            if gap_frac is None:
                gap_frac = 0.07
            gap_frac = max(0.0, min(0.3, float(gap_frac)))
            gap = total_height * gap_frac
            available_height = max(total_height - gap, 0)
            
            # Allocate heights either from user ratio (upper_ratio) or automatically from visible y ranges
            upper_ratio = getattr(self, 'ybreak_ratio', None)
            if upper_ratio is not None:
                upper_ratio = max(0.1, min(0.9, float(upper_ratio)))
                upper_height = available_height * upper_ratio
                lower_height = available_height - upper_height
            else:
                lower_height = available_height * (lower_range / total_visible_range)
                upper_height = available_height * (upper_range / total_visible_range)
            
            # Position lower axis at bottom, upper axis above it with proportional gap
            ax_lower.set_position([left, bottom, width, lower_height])
            ax_upper.set_position([left, bottom + lower_height + gap, width, upper_height])

            self.debug(
                f"Repositioned (preserve y-scale): lower_h={lower_height:.3f}, gap={gap:.3f}, "
                f"upper_h={upper_height:.3f}, total={lower_height+gap+upper_height:.3f} vs orig={top-bottom:.3f}"
            )
        
        # Note: Plot elements are now created by seaborn on both axes during plotting
        # No need to copy elements - just set y-limits and styling
        
        # Get fontsize from the app settings
        try:
            fontsize = self.fontsize.get()
        except:
            fontsize = 10
        
        # Copy EXACT styling from lower axis to upper axis
        # This ensures identical appearance (font size, tick params, spine visibility, etc.)
        
        # Copy Y-axis tick label font size and tick params from lower
        ax_upper.tick_params(axis='y', labelsize=fontsize, direction='in', length=4, width=linewidth, color='black', left=True)

        # Copy y-axis tick locators/formatters so minor interval settings apply to both axes
        try:
            # IMPORTANT: matplotlib Locator/Formatter instances are bound to a single Axis.
            # Reusing the same instance can detach it from ax_lower (causing missing ticks/labels).
            # Clone them for ax_upper.
            lower_major_loc = ax_lower.yaxis.get_major_locator()
            lower_minor_loc = ax_lower.yaxis.get_minor_locator()
            lower_major_fmt = ax_lower.yaxis.get_major_formatter()
            lower_minor_fmt = ax_lower.yaxis.get_minor_formatter()

            ax_upper.yaxis.set_major_locator(copy.deepcopy(lower_major_loc))
            ax_upper.yaxis.set_minor_locator(copy.deepcopy(lower_minor_loc))
            ax_upper.yaxis.set_major_formatter(copy.deepcopy(lower_major_fmt))
            ax_upper.yaxis.set_minor_formatter(copy.deepcopy(lower_minor_fmt))

            # Mirror minor tick rendering params so minor ticks are visible on upper
            has_minor = not isinstance(lower_minor_loc, NullLocator)
            if has_minor:
                ax_upper.tick_params(axis='y', which='minor', direction='in', length=2, width=linewidth, color='black', left=True)
            else:
                ax_upper.tick_params(axis='y', which='minor', length=0)
        except Exception as e:
            try:
                ax_upper.yaxis.set_major_locator(copy.copy(ax_lower.yaxis.get_major_locator()))
                ax_upper.yaxis.set_minor_locator(copy.copy(ax_lower.yaxis.get_minor_locator()))
                ax_upper.yaxis.set_major_formatter(copy.copy(ax_lower.yaxis.get_major_formatter()))
                ax_upper.yaxis.set_minor_formatter(copy.copy(ax_lower.yaxis.get_minor_formatter()))
            except Exception as e2:
                print(f"[DEBUG] Could not copy y-axis locator/formatter to upper axis: {e}; fallback failed: {e2}")
        
        # Copy spine linewidth from lower to upper
        for spine_name, spine in ax_upper.spines.items():
            lower_spine = ax_lower.spines[spine_name]
            spine.set_linewidth(lower_spine.get_linewidth())
            spine.set_color(lower_spine.get_edgecolor())
        
        # Copy spine visibility from lower (except for the break spines)
        ax_upper.spines['left'].set_visible(ax_lower.spines['left'].get_visible())
        ax_upper.spines['right'].set_visible(ax_lower.spines['right'].get_visible())
        ax_upper.spines['top'].set_visible(ax_lower.spines['top'].get_visible())
        
        # Hide the spines between the two axes (the break)
        ax_upper.spines['bottom'].set_visible(False)
        ax_lower.spines['top'].set_visible(False)
        
        # Hide x-axis ticks on upper plot (they show on lower)
        ax_upper.tick_params(axis='x', which='both', bottom=False, labelbottom=False, top=False, labeltop=False)
        ax_upper.set_xlabel('')  # Remove x-label from upper

        # Mirror grid visibility and styling from lower axis
        try:
            y_gridlines_lower = ax_lower.get_ygridlines()
            y_grid_on = any(gl.get_visible() for gl in y_gridlines_lower)
            ax_upper.grid(y_grid_on, axis='y', which='major')
            if y_gridlines_lower:
                src = y_gridlines_lower[0]
                for gl in ax_upper.get_ygridlines():
                    gl.set_color(src.get_color())
                    gl.set_linestyle(src.get_linestyle())
                    gl.set_linewidth(src.get_linewidth())
                    gl.set_alpha(src.get_alpha())
                    gl.set_zorder(src.get_zorder())

            x_gridlines_lower = ax_lower.get_xgridlines()
            x_grid_on = any(gl.get_visible() for gl in x_gridlines_lower)
            ax_upper.grid(x_grid_on, axis='x', which='major')
            if x_gridlines_lower:
                src = x_gridlines_lower[0]
                for gl in ax_upper.get_xgridlines():
                    gl.set_color(src.get_color())
                    gl.set_linestyle(src.get_linestyle())
                    gl.set_linewidth(src.get_linewidth())
                    gl.set_alpha(src.get_alpha())
                    gl.set_zorder(src.get_zorder())
        except Exception as e:
            print(f"[DEBUG] Could not copy grid settings to upper axis: {e}")

        try:
            if hasattr(self, '_ybreak_marker_artists') and self._ybreak_marker_artists:
                for a in list(self._ybreak_marker_artists):
                    try:
                        a.remove()
                    except Exception:
                        pass
                self._ybreak_marker_artists = []
        except Exception:
            pass

        try:
            if hasattr(self, '_ybreak_frame_connector_artists') and self._ybreak_frame_connector_artists:
                for a in list(self._ybreak_frame_connector_artists):
                    try:
                        a.remove()
                    except Exception:
                        pass
                self._ybreak_frame_connector_artists = []
        except Exception:
            pass

        style = None
        try:
            style = self.ybreak_marker_style_var.get() if hasattr(self, 'ybreak_marker_style_var') else None
        except Exception:
            style = None
        style = style or "Diagonal"

        try:
            marker_lw = ax_lower.spines['left'].get_linewidth()
        except Exception:
            marker_lw = linewidth

        if style == "Connected":
            try:
                fig = ax_lower.figure
                lower_pos = ax_lower.get_position().frozen()
                upper_pos = ax_upper.get_position().frozen()
                y_bot_gap = lower_pos.y0 + lower_pos.height
                y_top_gap = upper_pos.y0
                gap_h = max(y_top_gap - y_bot_gap, 0)

                # Connect directly to the broken spine endpoints
                mid_y = (y_bot_gap + y_top_gap) / 2
                dx_fig = max(0.004, min(0.012, lower_pos.width * 0.03))
                dx_axes = (dx_fig / lower_pos.width) if lower_pos.width else 0.03
                dx_axes = max(0.015, min(0.08, dx_axes))

                # x in axes coords (so it hits the y-axis spine exactly), y in figure coords (so it sits in the gap)
                x0 = 0.0
                t = blended_transform_factory(ax_lower.transAxes, fig.transFigure)

                # Single connected 'zig' (like '>')
                ys = [y_top_gap, mid_y, y_bot_gap]
                xs = [x0, x0 + dx_axes, x0]

                line = Line2D(xs, ys, transform=t, color='black', linewidth=marker_lw, clip_on=False)
                try:
                    line.set_solid_capstyle('projecting')
                except Exception:
                    pass
                try:
                    line.set_zorder(ax_lower.spines['left'].get_zorder() + 2)
                except Exception:
                    pass
                fig.add_artist(line)
                self._ybreak_marker_artists = [line]
            except Exception:
                pass
        else:
            # Diagonal slashes, but drawn as fixed-size marker paths (consistent visual angle)
            marker_path = MplPath([(-1, -1), (1, 1)], [MplPath.MOVETO, MplPath.LINETO])
            x_left = 0.0
            x_right = 1.0
            ms = 5.0

            marker_kwargs_upper = dict(
                marker=marker_path,
                markersize=ms,
                markeredgewidth=marker_lw,
                color='black',
                linestyle='none',
                transform=ax_upper.transAxes,
                clip_on=False
            )
            ax_upper.plot([x_left], [0], **marker_kwargs_upper)
            if show_frame:
                ax_upper.plot([x_right], [0], **marker_kwargs_upper)

            marker_kwargs_lower = marker_kwargs_upper.copy()
            marker_kwargs_lower['transform'] = ax_lower.transAxes
            ax_lower.plot([x_left], [1], **marker_kwargs_lower)
            if show_frame:
                ax_lower.plot([x_right], [1], **marker_kwargs_lower)

        # Close the frame gap on the right side (opposite of the y-axis break) when frame is enabled.
        try:
            if show_frame and ax_lower.spines['right'].get_visible():
                fig = ax_lower.figure
                lower_pos = ax_lower.get_position().frozen()
                upper_pos = ax_upper.get_position().frozen()
                y_bot_gap = lower_pos.y0 + lower_pos.height
                y_top_gap = upper_pos.y0

                x_right = upper_pos.x0 + upper_pos.width
                spine = ax_lower.spines['right']
                spine_lw = spine.get_linewidth()
                spine_color = spine.get_edgecolor()

                conn = Line2D([x_right, x_right], [y_bot_gap, y_top_gap],
                              transform=fig.transFigure, color=spine_color,
                              linewidth=spine_lw, clip_on=False)
                try:
                    conn.set_solid_capstyle('projecting')
                except Exception:
                    pass
                try:
                    conn.set_zorder(spine.get_zorder() + 1)
                except Exception:
                    pass
                fig.add_artist(conn)
                self._ybreak_frame_connector_artists = [conn]
        except Exception:
            pass
        
        # Handle legend - move from lower to upper axis
        lower_legend = ax_lower.get_legend()
        if lower_legend:
            # Get handles and labels from lower axis legend
            handles = lower_legend.legend_handles
            labels = [t.get_text() for t in lower_legend.get_texts()]
            fontsize = lower_legend.get_texts()[0].get_fontsize() if lower_legend.get_texts() else 10
            
            # Remove legend from lower axis
            lower_legend.remove()

            # Remove any existing legend on upper axis, then re-place using the same helper
            # as non-broken plots for consistent layout.
            try:
                if ax_upper.get_legend():
                    ax_upper.get_legend().remove()
            except Exception:
                pass

            if hasattr(self, 'place_legend'):
                self.place_legend(ax_upper, handles, labels)
            else:
                ax_upper.legend(handles, labels, loc='best', frameon=False, fontsize=fontsize)
        
        # Handle Y-axis label: center it across BOTH axes.
        # Remove per-axis ylabels and draw a figure-level ylabel at the midpoint.
        try:
            fig = ax_lower.figure
            ylabel_text = ax_lower.get_ylabel()
            if ylabel_text:
                if hasattr(self, '_ybreak_ylabel_artist') and self._ybreak_ylabel_artist is not None:
                    try:
                        self._ybreak_ylabel_artist.remove()
                    except Exception:
                        pass
                    self._ybreak_ylabel_artist = None

                label_artist = ax_lower.yaxis.label
                x_fig = None
                try:
                    if hasattr(fig, 'canvas') and fig.canvas is not None:
                        fig.canvas.draw()
                        renderer = fig.canvas.get_renderer()
                        bbox = label_artist.get_window_extent(renderer=renderer)
                        x_center_disp = bbox.x0 + bbox.width / 2
                        x_fig, _ = fig.transFigure.inverted().transform((x_center_disp, 0))
                except Exception:
                    x_fig = None

                if x_fig is None:
                    label_pos_axes = label_artist.get_position()
                    x_disp, _ = ax_lower.transAxes.transform(label_pos_axes)
                    x_fig, _ = fig.transFigure.inverted().transform((x_disp, 0))

                lower_pos = ax_lower.get_position().frozen()
                upper_pos = ax_upper.get_position().frozen()
                y_center = (lower_pos.y0 + (upper_pos.y0 + upper_pos.height)) / 2

                self._ybreak_ylabel_artist = fig.text(
                    x_fig,
                    y_center,
                    ylabel_text,
                    rotation=90,
                    va='center',
                    ha='center',
                    fontsize=label_artist.get_fontsize(),
                    color=label_artist.get_color()
                )

            ax_lower.set_ylabel('')
            ax_upper.set_ylabel('')
        except Exception as e:
            print(f"[DEBUG] Could not center y-axis label for axis break: {e}")

    def display_preview(self):
        """Display an interactive preview using matplotlib's native tkinter widget.
        
        This allows draggable legends - drag the legend to reposition it,
        then click 'Save PDF' to export with the new legend position.
        """
        from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
        
        # Clear existing widgets
        for widget in self.canvas_frame.winfo_children():
            widget.destroy()
            
        # Show or hide the statistical details button if statistics were calculated
        if self.use_stats_var.get() and hasattr(self, 'latest_stats') and self.latest_stats:
            try:
                self.stats_details_btn.grid()
            except Exception as e:
                print(f"Error showing stats details button: {e}")
        else:
            try:
                self.stats_details_btn.grid_remove()
            except Exception as e:
                print(f"Error hiding stats details button: {e}")
        
        if not hasattr(self, 'fig') or self.fig is None:
            # No figure available - show placeholder on the app background so
            # the empty area matches the theme (dark themes especially)
            try:
                self.preview_scroll_canvas.configure(bg=self._app_bg())
            except Exception:
                pass
            tip = ("\n\nTip: drop an Excel, CSV or TSV file\n(or an .explt project) onto the window to load it"
                   if getattr(self, 'show_drop_hint', False) else "")
            placeholder = ttk.Label(self.canvas_frame, justify='center',
                                    text="No plot generated yet" + tip)
            placeholder.pack(pady=50)
            return
            
        try:
            fig_dpi = self.fig.dpi

            if (not hasattr(self, '_preview_base_geometry') or
                self._preview_base_geometry is None or
                self._preview_base_geometry.get('fig_id') != id(self.fig)):
                self._preview_base_geometry = {
                    'fig_id': id(self.fig),
                    'fig_size': tuple(self.fig.get_size_inches()),
                    'axes_positions': [ax.get_position().bounds for ax in self.fig.axes]
                }
            else:
                try:
                    base_size = self._preview_base_geometry.get('fig_size')
                    base_axes = self._preview_base_geometry.get('axes_positions')
                    if base_size and base_axes and len(base_axes) == len(self.fig.axes):
                        self.fig.set_size_inches(base_size[0], base_size[1])
                        for ax, pos in zip(self.fig.axes, base_axes):
                            ax.set_position(pos)
                except Exception:
                    pass

            base_w_in, base_h_in = self._preview_base_geometry.get('fig_size')
            base_w_px = int(base_w_in * fig_dpi)
            base_h_px = int(base_h_in * fig_dpi)

            legend_position = self.legend_position_var.get() if hasattr(self, 'legend_position_var') else 'best'

            avg_dim = (base_w_px + base_h_px) / 2
            pad_px = max(int(avg_dim * 0.60), 600)
            if legend_position == 'outside right':
                pad_px = max(int(avg_dim * 0.90), 900)
            elif legend_position == 'outside top':
                pad_px = max(int(avg_dim * 0.75), 800)

            new_w_px = base_w_px + (2 * pad_px)
            new_h_px = base_h_px + (2 * pad_px)
            new_w_in = new_w_px / fig_dpi
            new_h_in = new_h_px / fig_dpi

            self.fig.set_size_inches(new_w_in, new_h_in)

            try:
                base_axes = self._preview_base_geometry.get('axes_positions')
                if base_axes and len(base_axes) == len(self.fig.axes):
                    for ax, b in zip(self.fig.axes, base_axes):
                        left_px = b[0] * base_w_px
                        bottom_px = b[1] * base_h_px
                        width_px = b[2] * base_w_px
                        height_px = b[3] * base_h_px
                        ax.set_position([
                            (left_px + pad_px) / new_w_px,
                            (bottom_px + pad_px) / new_h_px,
                            width_px / new_w_px,
                            height_px / new_h_px
                        ])
            except Exception:
                pass

            try:
                if getattr(self, 'ybreak_enabled', False) and getattr(self, 'ax_lower', None) is not None and getattr(self, 'ax_upper', None) is not None:
                    try:
                        lower_pos = self.ax_lower.get_position().frozen()
                        upper_pos = self.ax_upper.get_position().frozen()

                        x0 = min(lower_pos.x0, upper_pos.x0)
                        y0 = min(lower_pos.y0, upper_pos.y0)
                        x1 = max(lower_pos.x0 + lower_pos.width, upper_pos.x0 + upper_pos.width)
                        y1 = max(lower_pos.y0 + lower_pos.height, upper_pos.y0 + upper_pos.height)

                        bbox_cls = type(lower_pos)
                        self._ybreak_base_pos = bbox_cls.from_extents(x0, y0, x1, y1).frozen()
                    except Exception:
                        self._ybreak_base_pos = self.ax_lower.get_position().frozen()

                    if hasattr(self, '_ybreak_ylabel_artist') and self._ybreak_ylabel_artist is not None:
                        try:
                            old_x, _ = self._ybreak_ylabel_artist.get_position()
                            new_x = (old_x * base_w_px + pad_px) / new_w_px

                            lower_pos = self.ax_lower.get_position().frozen()
                            upper_pos = self.ax_upper.get_position().frozen()
                            y_center = (lower_pos.y0 + (upper_pos.y0 + upper_pos.height)) / 2

                            self._ybreak_ylabel_artist.set_position((new_x, y_center))
                        except Exception:
                            pass

                    try:
                        if (hasattr(self, '_ybreak_marker_artists') and self._ybreak_marker_artists and
                            hasattr(self, 'ybreak_marker_style_var') and self.ybreak_marker_style_var.get() == 'Connected'):
                            lower_pos = self.ax_lower.get_position().frozen()
                            upper_pos = self.ax_upper.get_position().frozen()
                            y_bot_gap = lower_pos.y0 + lower_pos.height
                            y_top_gap = upper_pos.y0
                            gap_h = max(y_top_gap - y_bot_gap, 0)
                            mid_y = (y_bot_gap + y_top_gap) / 2
                            dx_fig = max(0.004, min(0.012, lower_pos.width * 0.03))
                            dx_axes = (dx_fig / lower_pos.width) if lower_pos.width else 0.03
                            dx_axes = max(0.015, min(0.08, dx_axes))
                            x0 = 0.0

                            ys = [y_top_gap, mid_y, y_bot_gap]
                            xs = [x0, x0 + dx_axes, x0]

                            for a in list(self._ybreak_marker_artists):
                                try:
                                    try:
                                        a.set_transform(blended_transform_factory(self.ax_lower.transAxes, self.fig.transFigure))
                                    except Exception:
                                        pass
                                    a.set_data(xs, ys)
                                    try:
                                        a.set_solid_capstyle('projecting')
                                    except Exception:
                                        pass
                                    try:
                                        a.set_zorder(self.ax_lower.spines['left'].get_zorder() + 2)
                                    except Exception:
                                        pass
                                except Exception:
                                    pass
                    except Exception:
                        pass

                    try:
                        if (hasattr(self, '_ybreak_frame_connector_artists') and self._ybreak_frame_connector_artists and
                            getattr(self, 'ax_lower', None) is not None and getattr(self, 'ax_upper', None) is not None):
                            lower_pos = self.ax_lower.get_position().frozen()
                            upper_pos = self.ax_upper.get_position().frozen()
                            y_bot_gap = lower_pos.y0 + lower_pos.height
                            y_top_gap = upper_pos.y0
                            x_right = upper_pos.x0 + upper_pos.width

                            for a in list(self._ybreak_frame_connector_artists):
                                try:
                                    a.set_data([x_right, x_right], [y_bot_gap, y_top_gap])
                                    try:
                                        a.set_transform(self.fig.transFigure)
                                    except Exception:
                                        pass
                                except Exception:
                                    pass
                    except Exception:
                        pass
            except Exception:
                pass

            fig_width_inches, fig_height_inches = self.fig.get_size_inches()
            canvas_width = int(fig_width_inches * fig_dpi)
            canvas_height = int(fig_height_inches * fig_dpi)

            pad_left = 0
            pad_top = 0
            padded_width = canvas_width
            padded_height = canvas_height

            padding_frame = tk.Frame(self.canvas_frame, bg=self._plot_facecolor(), width=padded_width, height=padded_height)
            self._preview_padding_frame = padding_frame
            padding_frame.pack(fill='none', expand=False, anchor='nw')
            padding_frame.pack_propagate(False)
            
            # Create the matplotlib canvas widget (keeps figure at native DPI)
            self.mpl_canvas = FigureCanvasTkAgg(self.fig, master=padding_frame)
            canvas_widget = self.mpl_canvas.get_tk_widget()
            
            # Set fixed size on canvas widget to prevent tkinter from resizing it
            canvas_widget.configure(width=canvas_width, height=canvas_height)
            
            canvas_widget.place(x=pad_left, y=pad_top)
            
            # Draw the canvas
            self.mpl_canvas.draw()

            try:
                if getattr(self, 'ybreak_enabled', False) and legend_position == "outside top":
                    legend_visible = self.legend_visible_var.get() if hasattr(self, 'legend_visible_var') else True
                    legend_ncol = self.legend_ncol_var.get() if hasattr(self, 'legend_ncol_var') else 0
                    fontsize = self.fontsize.get() if hasattr(self, 'fontsize') else 10

                    for ax in self.fig.axes:
                        old_legend = ax.get_legend()
                        if not old_legend:
                            continue

                        handles = old_legend.legend_handles
                        labels = [t.get_text() for t in old_legend.get_texts()]
                        old_legend.remove()

                        if not legend_visible or not handles:
                            continue

                        if legend_ncol > 0:
                            ncol = legend_ncol
                        else:
                            ncol = self.optimize_legend_layout(ax, handles, labels, fontsize=fontsize)

                        if hasattr(self, '_ybreak_base_pos') and self._ybreak_base_pos is not None:
                            base_pos = self._ybreak_base_pos
                            x_center = base_pos.x0 + base_pos.width / 2
                            y_top = base_pos.y0 + base_pos.height
                            new_legend = ax.legend(
                                handles, labels,
                                bbox_to_anchor=(x_center, y_top + base_pos.height * 0.15),
                                bbox_transform=self.fig.transFigure,
                                loc='upper center',
                                borderaxespad=0., frameon=False, fontsize=fontsize, ncol=ncol
                            )
                        else:
                            new_legend = ax.legend(handles, labels, bbox_to_anchor=(0.5, 1.15), loc='upper center',
                                                  borderaxespad=0., frameon=False, fontsize=fontsize, ncol=ncol)

                        if new_legend:
                            new_legend.set_draggable(True)
            except Exception:
                pass

            self.preview_scroll_canvas.config(scrollregion=(0, 0, padded_width, padded_height))

            # Center the plot in the viewport (important when window is not maximized)
            def _center_preview_view():
                try:
                    self.preview_scroll_canvas.update_idletasks()
                    viewport_w = self.preview_scroll_canvas.winfo_width()
                    viewport_h = self.preview_scroll_canvas.winfo_height()

                    max_x = max(padded_width - viewport_w, 0)
                    max_y = max(padded_height - viewport_h, 0)

                    target_x = max((pad_left + (canvas_width / 2)) - (viewport_w / 2), 0)
                    target_y = max((pad_top + (canvas_height / 2)) - (viewport_h / 2), 0)

                    # xview_moveto/yview_moveto expect a fraction of the total scrollregion
                    if padded_width > 0 and max_x > 0:
                        frac_x = min(max(min(target_x, max_x) / padded_width, 0.0), 1.0)
                        self.preview_scroll_canvas.xview_moveto(frac_x)
                    else:
                        self.preview_scroll_canvas.xview_moveto(0)

                    if padded_height > 0 and max_y > 0:
                        frac_y = min(max(min(target_y, max_y) / padded_height, 0.0), 1.0)
                        self.preview_scroll_canvas.yview_moveto(frac_y)
                    else:
                        self.preview_scroll_canvas.yview_moveto(0)
                except Exception as e:
                    print(f"Error centering preview view: {e}")

            self.root.after(80, _center_preview_view)
            
            # Make legends draggable
            for ax in self.fig.axes:
                legend = ax.get_legend()
                if legend:
                    legend.set_draggable(True)
            
            # Add hint about draggable legends
            hint_label = ttk.Label(
                self.canvas_frame,
                text="💡 Drag legends to reposition, then Save PDF",
                font=('TkDefaultFont', 9)
            )
            hint_label.pack(pady=(2, 0))
            
            # Store reference
            self.preview_label = canvas_widget
            
            print(f"Preview: {canvas_width}x{canvas_height}px @ {fig_dpi}dpi (draggable legends enabled)")
            
        except Exception as e:
            print(f"Error creating interactive preview: {e}")
            import traceback
            traceback.print_exc()
            # Fallback to static image
            placeholder = ttk.Label(self.canvas_frame, text=f"Preview error: {e}")
            placeholder.pack(pady=50)

    def save_pdf(self):
        """Save the current figure to PDF at original dimensions, including any legend repositioning done by the user."""
        file_path = filedialog.asksaveasfilename(
            defaultextension='.pdf', 
            filetypes=[("PDF files", "*.pdf")], 
            initialfile='plot_output.pdf'
        )
        if file_path:
            try:
                if hasattr(self, 'fig') and self.fig is not None:
                    # Save directly from the current figure state (preserves dragged legend positions)
                    # PDF is vector format so DPI doesn't affect output quality
                    self._save_fig_white(file_path, format='pdf', bbox_inches='tight')
                    if hasattr(self, 'original_fig_width') and hasattr(self, 'original_fig_height'):
                        print(f"PDF saved to: {file_path} (size: {self.original_fig_width}\" x {self.original_fig_height}\")")
                    else:
                        print(f"PDF saved to: {file_path}")
                elif os.path.exists(self.temp_pdf):
                    # Fallback to temp PDF if figure not available
                    os.replace(self.temp_pdf, file_path)
            except Exception as e:
                print(f"Error saving PDF: {e}")
                from tkinter import messagebox
                messagebox.showerror("Save Error", f"Could not save PDF: {e}")

    def manage_colors_palettes(self):
        window = tk.Toplevel(self.root)
        window.title("Manage Colors & Palettes")
        window.geometry("550x500")
        window.resizable(True, True)
        
        notebook = ttk.Notebook(window)
        notebook.pack(fill='both', expand=True, padx=10, pady=10)
        
        colors_tab = ttk.Frame(notebook)
        palettes_tab = ttk.Frame(notebook)
        notebook.add(colors_tab, text="  Single Colors  ")
        notebook.add(palettes_tab, text="  Palettes  ")
        
        # ==================== COLORS TAB ====================
        colors_tab.columnconfigure(0, weight=1)
        colors_tab.rowconfigure(1, weight=1)
        
        ttk.Label(colors_tab, text="Click a color to edit, or use buttons below", font=(None, 9)).grid(row=0, column=0, pady=(10, 5), sticky='w', padx=10)
        
        colors_list_frame = ttk.Frame(colors_tab)
        colors_list_frame.grid(row=1, column=0, sticky='nsew', padx=10, pady=5)
        colors_list_frame.columnconfigure(0, weight=1)
        colors_list_frame.rowconfigure(0, weight=1)
        
        color_tree = ttk.Treeview(colors_list_frame, columns=('hex',), show='headings', height=10, selectmode='browse')
        color_tree.heading('#1', text='Color Name', anchor='w')
        color_tree.column('#1', width=200, stretch=tk.YES)
        color_tree.grid(row=0, column=0, sticky='nsew')
        
        color_scrollbar = ttk.Scrollbar(colors_list_frame, orient='vertical', command=color_tree.yview)
        color_scrollbar.grid(row=0, column=1, sticky='ns')
        color_tree.configure(yscrollcommand=color_scrollbar.set)
        
        color_preview_frame = ttk.Frame(colors_tab)
        color_preview_frame.grid(row=2, column=0, pady=10, padx=10, sticky='ew')
        ttk.Label(color_preview_frame, text="Preview:").pack(side='left', padx=(0, 10))
        color_preview = tk.Canvas(color_preview_frame, width=80, height=30, highlightthickness=1, highlightbackground='gray', bg='white')
        color_preview.pack(side='left')
        color_hex_label = ttk.Label(color_preview_frame, text="", font=('Courier', 10))
        color_hex_label.pack(side='left', padx=10)
        
        def get_selected_color_name():
            sel = color_tree.selection()
            if sel:
                return color_tree.item(sel[0])['values'][0] if color_tree.item(sel[0])['values'] else None
            return None
        
        def show_color_preview(event=None):
            color_preview.delete('all')
            sel = color_tree.selection()
            if sel:
                item = color_tree.item(sel[0])
                name = item['tags'][0] if item['tags'] else None
                if name and name in self.custom_colors:
                    hexcode = self.custom_colors[name]
                    color_preview.create_rectangle(2, 2, 78, 28, fill=hexcode, outline='black')
                    color_hex_label.config(text=hexcode)
                else:
                    color_hex_label.config(text="")
            else:
                color_hex_label.config(text="")
        color_tree.bind('<<TreeviewSelect>>', show_color_preview)
        
        def refresh_color_list(select_name=None):
            color_tree.delete(*color_tree.get_children())
            for name, hexcode in self.custom_colors.items():
                iid = color_tree.insert('', 'end', values=(f"  ■  {name}",), tags=(name,))
                color_tree.tag_configure(name, foreground=hexcode)
            if select_name:
                for item in color_tree.get_children():
                    if color_tree.item(item)['tags'][0] == select_name:
                        color_tree.selection_set(item)
                        break
            show_color_preview()
        refresh_color_list()
        
        def add_color():
            result = colorchooser.askcolor(title="Pick a new color")
            if result[1]:
                hexcode = result[1]
                popup = tk.Toplevel(window)
                popup.title("New Color Name")
                popup.geometry("300x100")
                popup.transient(window)
                popup.grab_set()
                ttk.Label(popup, text="Enter a name for this color:").pack(pady=(15, 5))
                name_entry = ttk.Entry(popup, width=30)
                name_entry.pack(pady=5)
                name_entry.focus_set()
                def save():
                    name = name_entry.get().strip()
                    if not name:
                        messagebox.showerror("Error", "Please enter a color name.", parent=popup)
                        return
                    self.custom_colors[name] = hexcode
                    self.save_custom_colors_palettes()
                    self.update_color_palette_dropdowns()
                    refresh_color_list(select_name=name)
                    popup.destroy()
                name_entry.bind('<Return>', lambda e: save())
                ttk.Button(popup, text="Save", command=save).pack(pady=5)
        
        def add_color_by_hex():
            popup = tk.Toplevel(window)
            popup.title("Add Color by Hex Code")
            popup.geometry("350x180")
            popup.transient(window)
            popup.grab_set()
            ttk.Label(popup, text="Color Name:").pack(pady=(15, 5))
            name_entry = ttk.Entry(popup, width=35)
            name_entry.pack(pady=2)
            ttk.Label(popup, text="Hex Code (e.g. #FF5733 or FF5733):").pack(pady=(10, 5))
            hex_entry = ttk.Entry(popup, width=35)
            hex_entry.pack(pady=2)
            hex_preview = tk.Canvas(popup, width=60, height=25, highlightthickness=1, highlightbackground='gray', bg='white')
            hex_preview.pack(pady=5)
            def update_preview(event=None):
                hex_preview.delete('all')
                hexcode = hex_entry.get().strip()
                if not hexcode.startswith('#'):
                    hexcode = '#' + hexcode
                try:
                    hex_preview.create_rectangle(2, 2, 58, 23, fill=hexcode, outline='black')
                except:
                    pass
            hex_entry.bind('<KeyRelease>', update_preview)
            name_entry.focus_set()
            def save():
                name = name_entry.get().strip()
                hexcode = hex_entry.get().strip()
                if not name:
                    messagebox.showerror("Error", "Please enter a color name.", parent=popup)
                    return
                if not hexcode:
                    messagebox.showerror("Error", "Please enter a hex code.", parent=popup)
                    return
                if not hexcode.startswith('#'):
                    hexcode = '#' + hexcode
                hexcode = self._to_hex(hexcode)
                self.custom_colors[name] = hexcode
                self.save_custom_colors_palettes()
                self.update_color_palette_dropdowns()
                refresh_color_list(select_name=name)
                popup.destroy()
            hex_entry.bind('<Return>', lambda e: save())
            ttk.Button(popup, text="Save", command=save).pack(pady=5)
        
        def edit_color():
            sel = color_tree.selection()
            if not sel:
                messagebox.showinfo("Edit Color", "Please select a color to edit.", parent=window)
                return
            name = color_tree.item(sel[0])['tags'][0]
            current_hex = self.custom_colors.get(name, '#000000')
            result = colorchooser.askcolor(color=current_hex, title=f"Edit '{name}'")
            if result[1]:
                self.custom_colors[name] = result[1]
                self.save_custom_colors_palettes()
                self.update_color_palette_dropdowns()
                refresh_color_list(select_name=name)
        
        def edit_color_by_hex():
            sel = color_tree.selection()
            if not sel:
                messagebox.showinfo("Edit by Hex", "Please select a color to edit.", parent=window)
                return
            name = color_tree.item(sel[0])['tags'][0]
            current_hex = self.custom_colors.get(name, '#000000')
            popup = tk.Toplevel(window)
            popup.title(f"Edit '{name}' by Hex Code")
            popup.geometry("350x150")
            popup.transient(window)
            popup.grab_set()
            ttk.Label(popup, text=f"Current: {current_hex}", font=(None, 9)).pack(pady=(15, 5))
            ttk.Label(popup, text="New Hex Code:").pack(pady=(5, 2))
            hex_entry = ttk.Entry(popup, width=35)
            hex_entry.insert(0, current_hex)
            hex_entry.pack(pady=2)
            hex_entry.select_range(0, 'end')
            hex_preview = tk.Canvas(popup, width=60, height=25, highlightthickness=1, highlightbackground='gray', bg='white')
            hex_preview.pack(pady=5)
            hex_preview.create_rectangle(2, 2, 58, 23, fill=current_hex, outline='black')
            def update_preview(event=None):
                hex_preview.delete('all')
                hexcode = hex_entry.get().strip()
                if not hexcode.startswith('#'):
                    hexcode = '#' + hexcode
                try:
                    hex_preview.create_rectangle(2, 2, 58, 23, fill=hexcode, outline='black')
                except:
                    pass
            hex_entry.bind('<KeyRelease>', update_preview)
            hex_entry.focus_set()
            def save():
                hexcode = hex_entry.get().strip()
                if not hexcode:
                    messagebox.showerror("Error", "Please enter a hex code.", parent=popup)
                    return
                if not hexcode.startswith('#'):
                    hexcode = '#' + hexcode
                hexcode = self._to_hex(hexcode)
                self.custom_colors[name] = hexcode
                self.save_custom_colors_palettes()
                self.update_color_palette_dropdowns()
                refresh_color_list(select_name=name)
                popup.destroy()
            hex_entry.bind('<Return>', lambda e: save())
            ttk.Button(popup, text="Save", command=save).pack(pady=5)
        
        def rename_color():
            sel = color_tree.selection()
            if not sel:
                messagebox.showinfo("Rename Color", "Please select a color to rename.", parent=window)
                return
            old_name = color_tree.item(sel[0])['tags'][0]
            hexcode = self.custom_colors.get(old_name)
            popup = tk.Toplevel(window)
            popup.title("Rename Color")
            popup.geometry("300x100")
            popup.transient(window)
            popup.grab_set()
            ttk.Label(popup, text=f"Enter new name for '{old_name}':").pack(pady=(15, 5))
            name_entry = ttk.Entry(popup, width=30)
            name_entry.insert(0, old_name)
            name_entry.pack(pady=5)
            name_entry.select_range(0, 'end')
            name_entry.focus_set()
            def save():
                new_name = name_entry.get().strip()
                if not new_name:
                    messagebox.showerror("Error", "Please enter a color name.", parent=popup)
                    return
                if new_name != old_name:
                    del self.custom_colors[old_name]
                    self.custom_colors[new_name] = hexcode
                    self.save_custom_colors_palettes()
                    self.update_color_palette_dropdowns()
                    refresh_color_list(select_name=new_name)
                popup.destroy()
            name_entry.bind('<Return>', lambda e: save())
            ttk.Button(popup, text="Save", command=save).pack(pady=5)
        
        def remove_color():
            sel = color_tree.selection()
            if not sel:
                return
            name = color_tree.item(sel[0])['tags'][0]
            if messagebox.askyesno("Remove Color", f"Remove '{name}'?", parent=window):
                del self.custom_colors[name]
                self.save_custom_colors_palettes()
                self.update_color_palette_dropdowns()
                refresh_color_list()
        
        color_tree.bind('<Double-1>', lambda e: edit_color())
        
        color_buttons_frame = ttk.Frame(colors_tab)
        color_buttons_frame.grid(row=3, column=0, pady=10, padx=10, sticky='ew')
        ttk.Button(color_buttons_frame, text="Add", command=add_color).pack(side='left', padx=2)
        ttk.Button(color_buttons_frame, text="Add Hex", command=add_color_by_hex).pack(side='left', padx=2)
        ttk.Button(color_buttons_frame, text="Edit", command=edit_color).pack(side='left', padx=2)
        ttk.Button(color_buttons_frame, text="Edit Hex", command=edit_color_by_hex).pack(side='left', padx=2)
        ttk.Button(color_buttons_frame, text="Rename", command=rename_color).pack(side='left', padx=2)
        ttk.Button(color_buttons_frame, text="Remove", command=remove_color).pack(side='left', padx=2)
        
        # ==================== PALETTES TAB ====================
        palettes_tab.columnconfigure(0, weight=1)
        palettes_tab.rowconfigure(1, weight=1)
        
        ttk.Label(palettes_tab, text="Select a palette, then edit colors below", font=(None, 9)).grid(row=0, column=0, pady=(10, 5), sticky='w', padx=10)
        
        palettes_list_frame = ttk.Frame(palettes_tab)
        palettes_list_frame.grid(row=1, column=0, sticky='nsew', padx=10, pady=5)
        palettes_list_frame.columnconfigure(0, weight=1)
        palettes_list_frame.rowconfigure(0, weight=1)
        
        palette_tree = ttk.Treeview(palettes_list_frame, columns=('name',), show='headings', height=6, selectmode='browse')
        palette_tree.heading('#1', text='Palette Name', anchor='w')
        palette_tree.column('#1', width=200, stretch=tk.YES)
        palette_tree.grid(row=0, column=0, sticky='nsew')
        
        palette_scrollbar = ttk.Scrollbar(palettes_list_frame, orient='vertical', command=palette_tree.yview)
        palette_scrollbar.grid(row=0, column=1, sticky='ns')
        palette_tree.configure(yscrollcommand=palette_scrollbar.set)
        
        palette_preview_frame = ttk.LabelFrame(palettes_tab, text="Palette Colors (click to edit)")
        palette_preview_frame.grid(row=2, column=0, pady=10, padx=10, sticky='ew')
        
        palette_colors_canvas = tk.Canvas(palette_preview_frame, height=50, highlightthickness=0, bg='#f0f0f0')
        palette_colors_canvas.pack(fill='x', padx=5, pady=10)
        
        current_palette_name = tk.StringVar(value="")
        current_palette_colors = []
        
        def get_selected_palette_name():
            sel = palette_tree.selection()
            if sel:
                return palette_tree.item(sel[0])['tags'][0] if palette_tree.item(sel[0])['tags'] else None
            return None
        
        def draw_palette_preview():
            palette_colors_canvas.delete('all')
            name = current_palette_name.get()
            if not name or name not in self.custom_palettes:
                return
            colors = self.custom_palettes[name]
            canvas_width = palette_colors_canvas.winfo_width()
            if canvas_width < 50:
                canvas_width = 500
            n = len(colors)
            if n == 0:
                return
            swatch_w = min(40, (canvas_width - 20) // max(n, 1))
            swatch_h = 35
            start_x = 10
            for i, hexcode in enumerate(colors):
                x0 = start_x + i * (swatch_w + 4)
                x1 = x0 + swatch_w
                y0 = 5
                y1 = y0 + swatch_h
                rect_id = palette_colors_canvas.create_rectangle(x0, y0, x1, y1, fill=hexcode, outline='black', width=1)
                palette_colors_canvas.tag_bind(rect_id, '<Button-1>', lambda e, idx=i: edit_palette_color(idx))
                palette_colors_canvas.tag_bind(rect_id, '<Enter>', lambda e, rid=rect_id: palette_colors_canvas.itemconfig(rid, width=2))
                palette_colors_canvas.tag_bind(rect_id, '<Leave>', lambda e, rid=rect_id: palette_colors_canvas.itemconfig(rid, width=1))
            add_x = start_x + n * (swatch_w + 4)
            add_tag = 'add_color_button'
            add_rect = palette_colors_canvas.create_rectangle(add_x, 5, add_x + swatch_w, 5 + swatch_h, fill='#e0e0e0', outline='gray', dash=(2, 2), tags=(add_tag,))
            palette_colors_canvas.create_text(add_x + swatch_w//2, 5 + swatch_h//2, text="+", font=(None, 16, 'bold'), fill='gray', tags=(add_tag,))
            palette_colors_canvas.tag_bind(add_tag, '<Button-1>', lambda e: add_color_to_palette())

        def request_draw_palette_preview():
            palette_colors_canvas.update_idletasks()
            palette_colors_canvas.after_idle(draw_palette_preview)
        
        def edit_palette_color(idx):
            name = current_palette_name.get()
            if not name or name not in self.custom_palettes:
                return
            colors = self.custom_palettes[name]
            if idx >= len(colors):
                return
            current_hex = colors[idx]
            popup = tk.Toplevel(window)
            popup.title(f"Edit Color #{idx+1}")
            popup.geometry("320x200")
            popup.transient(window)
            popup.grab_set()
            preview_canvas = tk.Canvas(popup, width=60, height=30, highlightthickness=1, highlightbackground='gray')
            preview_canvas.pack(pady=(10, 5))
            preview_canvas.create_rectangle(2, 2, 58, 28, fill=current_hex, outline='black')
            hex_frame = ttk.Frame(popup)
            hex_frame.pack(pady=5)
            ttk.Label(hex_frame, text="Hex:").pack(side='left', padx=(0, 5))
            hex_entry = ttk.Entry(hex_frame, width=12)
            hex_entry.insert(0, current_hex)
            hex_entry.pack(side='left')
            def update_preview_from_hex(event=None):
                preview_canvas.delete('all')
                hexcode = hex_entry.get().strip()
                if not hexcode.startswith('#'):
                    hexcode = '#' + hexcode
                try:
                    preview_canvas.create_rectangle(2, 2, 58, 28, fill=hexcode, outline='black')
                except:
                    pass
            hex_entry.bind('<KeyRelease>', update_preview_from_hex)
            def save_hex():
                hexcode = hex_entry.get().strip()
                if not hexcode:
                    return
                if not hexcode.startswith('#'):
                    hexcode = '#' + hexcode
                hexcode = self._to_hex(hexcode)
                self.custom_palettes[name][idx] = hexcode
                self.save_custom_colors_palettes()
                self.update_color_palette_dropdowns()
                request_draw_palette_preview()
                popup.destroy()
            ttk.Button(hex_frame, text="Apply", command=save_hex).pack(side='left', padx=5)
            def pick_new():
                result = colorchooser.askcolor(color=current_hex, title="Pick new color")
                if result[1]:
                    self.custom_palettes[name][idx] = result[1]
                    self.save_custom_colors_palettes()
                    self.update_color_palette_dropdowns()
                    request_draw_palette_preview()
                    popup.destroy()
            def remove_this():
                if len(self.custom_palettes[name]) > 1:
                    del self.custom_palettes[name][idx]
                    self.save_custom_colors_palettes()
                    self.update_color_palette_dropdowns()
                    request_draw_palette_preview()
                    popup.destroy()
                else:
                    messagebox.showwarning("Cannot Remove", "Palette must have at least one color.", parent=popup)
            btn_frame = ttk.Frame(popup)
            btn_frame.pack(pady=10)
            ttk.Button(btn_frame, text="Color Picker", command=pick_new).pack(side='left', padx=5)
            ttk.Button(btn_frame, text="Remove", command=remove_this).pack(side='left', padx=5)
            ttk.Button(popup, text="Cancel", command=popup.destroy).pack(pady=5)
        
        def add_color_to_palette():
            name = current_palette_name.get()
            if not name or name not in self.custom_palettes:
                messagebox.showinfo("Add Color", "Please select a palette first.", parent=window)
                return
            result = colorchooser.askcolor(title="Add color to palette")
            if result[1]:
                self.custom_palettes[name].append(result[1])
                self.save_custom_colors_palettes()
                self.update_color_palette_dropdowns()
                request_draw_palette_preview()
        
        def show_palette_preview(event=None):
            sel = palette_tree.selection()
            if sel:
                name = palette_tree.item(sel[0])['tags'][0]
                current_palette_name.set(name)
            else:
                current_palette_name.set("")
            draw_palette_preview()
        palette_tree.bind('<<TreeviewSelect>>', show_palette_preview)
        palette_colors_canvas.bind('<Configure>', lambda e: draw_palette_preview())
        
        def refresh_palette_list(select_name=None):
            palette_tree.delete(*palette_tree.get_children())
            for name in self.custom_palettes.keys():
                palette_tree.insert('', 'end', values=(name,), tags=(name,))
            if select_name:
                for item in palette_tree.get_children():
                    if palette_tree.item(item)['tags'][0] == select_name:
                        palette_tree.selection_set(item)
                        break
            show_palette_preview()
        refresh_palette_list()
        
        def add_palette():
            popup = tk.Toplevel(window)
            popup.title("New Palette")
            popup.geometry("300x100")
            popup.transient(window)
            popup.grab_set()
            ttk.Label(popup, text="Enter a name for the new palette:").pack(pady=(15, 5))
            name_entry = ttk.Entry(popup, width=30)
            name_entry.pack(pady=5)
            name_entry.focus_set()
            def save():
                name = name_entry.get().strip()
                if not name:
                    messagebox.showerror("Error", "Please enter a palette name.", parent=popup)
                    return
                result = colorchooser.askcolor(title="Pick first color for palette")
                if result[1]:
                    self.custom_palettes[name] = [result[1]]
                    self.save_custom_colors_palettes()
                    self.update_color_palette_dropdowns()
                    refresh_palette_list(select_name=name)
                    popup.destroy()
                else:
                    messagebox.showerror("Error", "Please pick at least one color.", parent=popup)
            name_entry.bind('<Return>', lambda e: save())
            ttk.Button(popup, text="Next: Pick Color", command=save).pack(pady=5)
        
        def add_palette_from_hex():
            popup = tk.Toplevel(window)
            popup.title("Create Palette from Hex Codes")
            popup.geometry("450x220")
            popup.transient(window)
            popup.grab_set()
            ttk.Label(popup, text="Palette Name:").pack(pady=(15, 5))
            name_entry = ttk.Entry(popup, width=40)
            name_entry.pack(pady=2)
            ttk.Label(popup, text="Hex Codes (comma or space separated):").pack(pady=(10, 5))
            ttk.Label(popup, text="e.g.: #FF5733, #33FF57, #3357FF  or  FF5733 33FF57 3357FF", font=(None, 8)).pack()
            hex_entry = ttk.Entry(popup, width=50)
            hex_entry.pack(pady=5)
            preview_canvas = tk.Canvas(popup, height=30, highlightthickness=0, bg='#f0f0f0')
            preview_canvas.pack(fill='x', padx=20, pady=5)
            def update_preview(event=None):
                preview_canvas.delete('all')
                text = hex_entry.get().strip()
                if not text:
                    return
                parts = [p.strip() for p in text.replace(',', ' ').split() if p.strip()]
                colors = []
                for p in parts:
                    if not p.startswith('#'):
                        p = '#' + p
                    try:
                        colors.append(self._to_hex(p))
                    except:
                        pass
                for i, c in enumerate(colors[:12]):
                    x0 = 10 + i * 32
                    try:
                        preview_canvas.create_rectangle(x0, 2, x0 + 28, 26, fill=c, outline='black')
                    except:
                        pass
            hex_entry.bind('<KeyRelease>', update_preview)
            name_entry.focus_set()
            def save():
                name = name_entry.get().strip()
                text = hex_entry.get().strip()
                if not name:
                    messagebox.showerror("Error", "Please enter a palette name.", parent=popup)
                    return
                if not text:
                    messagebox.showerror("Error", "Please enter at least one hex code.", parent=popup)
                    return
                parts = [p.strip() for p in text.replace(',', ' ').split() if p.strip()]
                colors = []
                for p in parts:
                    if not p.startswith('#'):
                        p = '#' + p
                    try:
                        colors.append(self._to_hex(p))
                    except:
                        pass
                if not colors:
                    messagebox.showerror("Error", "No valid hex codes found.", parent=popup)
                    return
                self.custom_palettes[name] = colors
                self.save_custom_colors_palettes()
                self.update_color_palette_dropdowns()
                refresh_palette_list(select_name=name)
                popup.destroy()
            hex_entry.bind('<Return>', lambda e: save())
            ttk.Button(popup, text="Create Palette", command=save).pack(pady=10)
        
        def rename_palette():
            sel = palette_tree.selection()
            if not sel:
                messagebox.showinfo("Rename Palette", "Please select a palette to rename.", parent=window)
                return
            old_name = palette_tree.item(sel[0])['tags'][0]
            colors = self.custom_palettes.get(old_name, [])
            popup = tk.Toplevel(window)
            popup.title("Rename Palette")
            popup.geometry("300x100")
            popup.transient(window)
            popup.grab_set()
            ttk.Label(popup, text=f"Enter new name for '{old_name}':").pack(pady=(15, 5))
            name_entry = ttk.Entry(popup, width=30)
            name_entry.insert(0, old_name)
            name_entry.pack(pady=5)
            name_entry.select_range(0, 'end')
            name_entry.focus_set()
            def save():
                new_name = name_entry.get().strip()
                if not new_name:
                    messagebox.showerror("Error", "Please enter a palette name.", parent=popup)
                    return
                if new_name != old_name:
                    del self.custom_palettes[old_name]
                    self.custom_palettes[new_name] = colors
                    self.save_custom_colors_palettes()
                    self.update_color_palette_dropdowns()
                    refresh_palette_list(select_name=new_name)
                popup.destroy()
            name_entry.bind('<Return>', lambda e: save())
            ttk.Button(popup, text="Save", command=save).pack(pady=5)
        
        def duplicate_palette():
            sel = palette_tree.selection()
            if not sel:
                messagebox.showinfo("Duplicate Palette", "Please select a palette to duplicate.", parent=window)
                return
            old_name = palette_tree.item(sel[0])['tags'][0]
            colors = self.custom_palettes.get(old_name, [])[:]
            new_name = f"{old_name} (copy)"
            i = 2
            while new_name in self.custom_palettes:
                new_name = f"{old_name} (copy {i})"
                i += 1
            self.custom_palettes[new_name] = colors
            self.save_custom_colors_palettes()
            self.update_color_palette_dropdowns()
            refresh_palette_list(select_name=new_name)
        
        def remove_palette():
            sel = palette_tree.selection()
            if not sel:
                return
            name = palette_tree.item(sel[0])['tags'][0]
            if messagebox.askyesno("Remove Palette", f"Remove '{name}'?", parent=window):
                del self.custom_palettes[name]
                self.save_custom_colors_palettes()
                self.update_color_palette_dropdowns()
                refresh_palette_list()
        
        palette_buttons_frame = ttk.Frame(palettes_tab)
        palette_buttons_frame.grid(row=3, column=0, pady=10, padx=10, sticky='ew')
        ttk.Button(palette_buttons_frame, text="Add", command=add_palette).pack(side='left', padx=2)
        ttk.Button(palette_buttons_frame, text="From Hex", command=add_palette_from_hex).pack(side='left', padx=2)
        ttk.Button(palette_buttons_frame, text="Rename", command=rename_palette).pack(side='left', padx=2)
        ttk.Button(palette_buttons_frame, text="Duplicate", command=duplicate_palette).pack(side='left', padx=2)
        ttk.Button(palette_buttons_frame, text="Remove", command=remove_palette).pack(side='left', padx=2)
        
        ttk.Button(window, text="Close", command=window.destroy).pack(pady=10)

    def cleanup(self):
        """Clean up resources before exiting the application."""
        try:
            # Close any open matplotlib figures
            if hasattr(self, 'figure'):
                try:
                    import matplotlib.pyplot as plt
                    plt.close(self.figure)
                except Exception as e:
                    print(f"Error closing figure: {e}")
            
            # Clear any data
            if hasattr(self, 'data'):
                if isinstance(self.data, pd.DataFrame):
                    self.data = pd.DataFrame()
            
            # Clear any cached data
            if hasattr(self, 'cached_data'):
                self.cached_data = {}
                
            # Clear any plot elements
            if hasattr(self, 'canvas'):
                try:
                    self.canvas.get_tk_widget().destroy()
                except Exception as e:
                    print(f"Error destroying canvas: {e}")
            
            # Clear any other resources
            if hasattr(self, 'temp_files'):
                for temp_file in self.temp_files:
                    try:
                        if os.path.exists(temp_file):
                            os.unlink(temp_file)
                    except Exception as e:
                        print(f"Error removing temp file {temp_file}: {e}")
            
            # Force garbage collection
            import gc
            gc.collect()
            
            # Destroy the root window if it exists
            if hasattr(self, 'root') and self.root.winfo_exists():
                self.root.quit()
                self.root.destroy()
            
            # Force exit on macOS
            import os
            import sys
            if sys.platform == 'darwin':
                os._exit(0)
                
        except Exception as e:
            print(f"Error during cleanup: {e}")
            # Still try to exit even if cleanup fails
            if hasattr(self, 'root') and self.root.winfo_exists():
                self.root.quit()
                self.root.destroy()
            import os
            os._exit(0)

def on_closing(app):
    """Handle window close event."""
    app.cleanup()

if __name__ == '__main__':
    root = tk.Tk()
    apply_ui_scaling(root)
    app = ExPlotApp(root)
    root.protocol("WM_DELETE_WINDOW", lambda: on_closing(app))
    root.mainloop()