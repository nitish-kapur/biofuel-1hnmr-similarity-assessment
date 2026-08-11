import os, sys, io, math, shutil
from datetime import datetime
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.colors import LinearSegmentedColormap
import seaborn as sns
from scipy.cluster import hierarchy
from scipy.spatial.distance import pdist
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import plotly.figure_factory as ff
from scipy.cluster.hierarchy import linkage, leaves_list
import tkinter as tk
from tkinter import filedialog, messagebox
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import nmr_core as core
from nmr_core import (
    BIN_KEYS, BIN_RANGES, BIN_SHORT_LABELS, FOSSIL_FUELS,
    COLOUR_FOSSIL, COLOUR_HEADER, COLOUR_ALT, COLOUR_WHITE,
    COLOUR_TEXT, COLOUR_MUTED, COLOUR_ACCENT,
    FOSSIL_COLOURS, CHART_COLOURS,
    RADAR_TOP_N,
    FONT_TITLE, FONT_AXIS_LABEL, FONT_TICK_NAMES,
    FONT_TICK_VALS, FONT_VALUE_LABEL, FONT_LEGEND,
    FONT_LEGEND_TTL, FONT_BAR_NAMES,
    fmt, fmt_dev, rank_specimens, get_top_n,
    compute_fossil_fuel_comparison
)

FIG_W      = 24
FIG_H      = 14
FIG_H_TALL = 18
DPI        = 400

PCA_COLOURS = {
    # Reference-fuel colours come from FOSSIL_COLOURS (nmr_core.py), driven
    # by FOSSIL_FUELS — This dict only covers the two solvent-based bio-oil
    # categories, which aren't part of that config.
    'Bio-oil CDCl3':   '#2E8B57',   # sea green
    'Bio-oil DMSO':    '#6A0DAD',   # purple
}

HEATMAP_CMAP = LinearSegmentedColormap.from_list(
    'nmr_sim', ['#1F3864', '#FFFFFF', '#C00000'], N=256)

# ══════════════════════════════════════════════════════════════════════════════
# FILE PICKERS
# ══════════════════════════════════════════════════════════════════════════════

def pick_xml_files():
    root = tk.Tk(); root.withdraw(); root.lift()
    root.attributes('-topmost', True)
    paths = filedialog.askopenfilenames(
        title='Select 1H NMR XML peak list files (multi-select)',
        filetypes=[('XML files', '*.xml'), ('All files', '*.*')])
    root.destroy()
    return list(paths)

def pick_excel_file():
    root = tk.Tk(); root.withdraw(); root.lift()
    root.attributes('-topmost', True)
    path = filedialog.askopenfilename(
        title='Select Parameters Excel file (Cancel to skip)',
        filetypes=[('Excel files', '*.xlsx *.xlsm'), ('All files', '*.*')])
    root.destroy()
    return path if path else None

def pick_output_folder():
    root = tk.Tk(); root.withdraw(); root.lift()
    root.attributes('-topmost', True)
    folder = filedialog.askdirectory(title='Select folder to save output')
    root.destroy()
    return folder if folder else None

# ══════════════════════════════════════════════════════════════════════════════
# FOLDER STRUCTURE
# ══════════════════════════════════════════════════════════════════════════════

def create_folder_structure(base):
    folders = {
        'root':     base,
        'reg_dist': os.path.join(base, 'Regional Distribution'),
        'ff_ref':   os.path.join(base, 'Fossil Fuel Reference'),
        'graphs':   os.path.join(base, 'Graphs'),
        'euclid':   os.path.join(base, 'Graphs', 'Euclidean Similarity'),
        'cosine':   os.path.join(base, 'Graphs', 'Cosine Similarity'),
        'cos_dist': os.path.join(base, 'Graphs', 'Cosine Distance'),
        'weighted': os.path.join(base, 'Graphs', 'Weighted Similarity'),
        'pca':      os.path.join(base, 'PCA'),
        'pca_12':   os.path.join(base, 'PCA', 'PC1 vs PC2'),
        'pca_13':   os.path.join(base, 'PCA', 'PC1 vs PC3'),
        'pca_23':   os.path.join(base, 'PCA', 'PC2 vs PC3'),
    }
    for path in folders.values():
        os.makedirs(path, exist_ok=True)
    return folders

# ══════════════════════════════════════════════════════════════════════════════
# CHART UTILITIES
# ══════════════════════════════════════════════════════════════════════════════

def save_png(fig, path):
    fig.savefig(path, format='png', dpi=DPI, bbox_inches='tight',
                facecolor='white')
    plt.close(fig)
    print(f'  [PNG] {os.path.basename(path)}')

def set_title_left(fig, text, size=None):
    if size is None:
        size = FONT_TITLE
    fig.text(0.01, 0.99, text, fontsize=size, fontweight='bold',
             ha='left', va='top', transform=fig.transFigure)

def new_fig(w=None, h=None):
    return plt.subplots(figsize=(w or FIG_W, h or FIG_H))

# ══════════════════════════════════════════════════════════════════════════════
# DOCX HELPERS
# ══════════════════════════════════════════════════════════════════════════════

def set_cell_bg(cell, hex_color):
    tc = cell._tc; tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear'); shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), hex_color); tcPr.append(shd)

def set_cell_borders(cell, color='AAAAAA'):
    tc = cell._tc; tcPr = tc.get_or_add_tcPr()
    tcB = OxmlElement('w:tcBorders')
    for side in ('top', 'left', 'bottom', 'right'):
        el = OxmlElement(f'w:{side}')
        el.set(qn('w:val'), 'single'); el.set(qn('w:sz'), '4')
        el.set(qn('w:space'), '0'); el.set(qn('w:color'), color)
        tcB.append(el)
    tcPr.append(tcB)

def write_cell(cell, text, bold=False, italic=False, size=8,
               fg=COLOUR_TEXT, bg=None, center=False):
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    set_cell_borders(cell)
    if bg: set_cell_bg(cell, bg)
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after  = Pt(2)
    run = p.add_run(str(text))
    run.bold = bold; run.italic = italic
    run.font.size = Pt(size); run.font.name = 'Arial'
    run.font.color.rgb = RGBColor.from_string(fg)

def add_para(doc, text, bold=False, italic=False, size=10,
             color=COLOUR_TEXT, align=WD_ALIGN_PARAGRAPH.LEFT,
             space_before=0, space_after=4):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after  = Pt(space_after)
    r = p.add_run(text)
    r.bold = bold; r.italic = italic
    r.font.size = Pt(size); r.font.name = 'Arial'
    r.font.color.rgb = RGBColor.from_string(color)
    return p

def section_heading(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after  = Pt(4)
    r = p.add_run(text)
    r.bold = True; r.font.size = Pt(13)
    r.font.name = 'Arial'
    r.font.color.rgb = RGBColor.from_string(COLOUR_ACCENT)

def _make_table(doc, col_defs):
    tbl = doc.add_table(rows=1, cols=len(col_defs))
    tbl.style = 'Table Grid'
    for i, (_, w, _) in enumerate(col_defs):
        for cell in tbl.columns[i].cells:
            cell.width = Cm(w)
    hdr = tbl.rows[0]
    for i, (h, _, c) in enumerate(col_defs):
        write_cell(hdr.cells[i], h, bold=True,
                   fg=COLOUR_WHITE, bg=COLOUR_HEADER, center=True, size=7)
    return tbl

def _row_style(is_fossil, row_idx):
    if is_fossil:
        return COLOUR_FOSSIL, COLOUR_WHITE, True
    bg = COLOUR_ALT if row_idx % 2 == 0 else None
    return bg, COLOUR_TEXT, False

# ══════════════════════════════════════════════════════════════════════════════
# DOCX TABLE BUILDERS
# ══════════════════════════════════════════════════════════════════════════════

def build_fossil_fuel_table(doc, results, fossil_names, ff_comparisons):
    add_para(doc, 'Part A — NMR Regional Distribution (%)',
             bold=True, size=9, color=COLOUR_ACCENT)
    COLS_A = (
        [('Fossil Fuel', 3.5, False), ('Solvent', 1.5, True)] +
        [(f'{s}%', 1.6, True) for s in BIN_SHORT_LABELS] +
        [('Total\nArom%', 1.6, True)]
    )
    tbl_a = _make_table(doc, COLS_A)
    for ri, name in enumerate(fossil_names):
        if name not in results: continue
        spec = results[name]
        row  = tbl_a.add_row()
        bg, fg, bold = _row_style(True, ri)
        vals = (
            [name, spec.get('solvent', 'N/A')] +
            [fmt(spec.get(k)) for k in BIN_KEYS] +
            [fmt(spec.get('Total_Arom'))]
        )
        cents = [c[2] for c in COLS_A]
        for i, (v, ct) in enumerate(zip(vals, cents)):
            write_cell(row.cells[i], v, bold=bold,
                       fg=fg, bg=bg, center=ct, size=7)

    doc.add_paragraph()

    add_para(doc, 'Part B — Pairwise Similarity Between Fossil Fuel References',
             bold=True, size=9, color=COLOUR_ACCENT)
    fossil_pair_cols = [(f, 2.5, True) for f in fossil_names]
    COLS_B = [('Reference A', 3.0, False), ('Reference B', 3.0, False),
              ('Euclidean\nSim%', 2.0, True),
              ('Cosine\nSim%', 2.0, True),
              ('Weighted\nSim%', 2.0, True)]
    tbl_b = _make_table(doc, COLS_B)
    from itertools import combinations
    ri = 0
    for fa, fb in combinations(fossil_names, 2):
        comp = ff_comparisons.get((fa, fb), {})
        row  = tbl_b.add_row()
        bg   = COLOUR_ALT if ri % 2 == 0 else None
        vals = [fa, fb,
                fmt(comp.get('sim_euclid')) + '%',
                fmt(comp.get('sim_cosine')) + '%',
                fmt(comp.get('sim_weighted')) + '%']
        for i, v in enumerate(vals):
            write_cell(row.cells[i], v, fg=COLOUR_TEXT, bg=bg,
                       center=COLS_B[i][2], size=7)
        ri += 1

    doc.add_paragraph()

    add_para(doc, 'Part C — Bin Deviations Between Fossil Fuel References (A \u2212 B)',
             bold=True, size=9, color=COLOUR_ACCENT)
    dev_cols = [(f'Dev\n{s}', 1.5, True) for s in BIN_SHORT_LABELS]
    COLS_C   = [('Reference A', 2.5, False), ('Reference B', 2.5, False)] + dev_cols
    tbl_c    = _make_table(doc, COLS_C)
    ri = 0
    for fa, fb in combinations(fossil_names, 2):
        comp = ff_comparisons.get((fa, fb), {})
        devs = comp.get('deviations', {})
        row  = tbl_c.add_row()
        bg   = COLOUR_ALT if ri % 2 == 0 else None
        vals = [fa, fb] + [fmt_dev(devs.get(k)) for k in BIN_KEYS]
        for i, v in enumerate(vals):
            write_cell(row.cells[i], v, fg=COLOUR_TEXT, bg=bg,
                       center=COLS_C[i][2], size=7)
        ri += 1

def build_executive_summary_table(doc, results, fossil_names):
    COLS = [
        ('Specimen',               4.0, False),
        ('Best Match\n(Euclidean)', 2.2, True),
        ('Euclidean\nSim%',        1.8, True),
        ('Best Match\n(Cosine)',    2.2, True),
        ('Cosine\nSim%',           1.8, True),
        ('Best Match\n(Weighted)',  2.2, True),
        ('Weighted\nSim%',         1.8, True),
    ]
    tbl = _make_table(doc, COLS)

    bio_oils = [n for n in results if n not in fossil_names]
    bio_sorted = sorted(bio_oils,
                        key=lambda n: results[n]['sim_euclid'].get(
                            results[n]['best_euclid'], 0), reverse=True)
    for ri, name in enumerate(bio_sorted):
        spec = results[name]
        row  = tbl.add_row()
        bg   = COLOUR_ALT if ri % 2 == 0 else None
        be   = spec.get('best_euclid',   'N/A')
        bc   = spec.get('best_cosine',   'N/A')
        bw   = spec.get('best_weighted', 'N/A')
        vals = [
            name,
            be, fmt(spec['sim_euclid'].get(be))   + '%',
            bc, fmt(spec['sim_cosine'].get(bc))   + '%',
            bw, fmt(spec['sim_weighted'].get(bw)) + '%',
        ]
        cents = [c[2] for c in COLS]
        for i, (v, ct) in enumerate(zip(vals, cents)):
            write_cell(row.cells[i], v, fg=COLOUR_TEXT,
                       bg=bg, center=ct, size=7)

def build_nmr_scores_table(doc, results, fossil_names, sim_key,
                            method_label, best_key):

    fossil_sim_cols = [(f'Sim%\nvs\n{f}', 1.4, True) for f in fossil_names]
    COLS = (
        [('Specimen', 3.8, False), ('Solvent', 1.3, True)] +
        [('Arom/\nAlkyl%\n(10-12)',    1.2, True),
         ('Hetero\narom%\n(8.5-10)',   1.2, True),
         ('Arom/\nPhenyl%\n(6.5-8.5)', 1.2, True),
         ('Olefinic%\n(4.5-6.5)',      1.2, True),
         ('O-CH%\n(3.3-4.5)',          1.2, True),
         ('\u03b1-C%\n(2.0-3.3)',      1.2, True),
         ('Aliph%\n(0.5-2.0)',         1.2, True),
         ('Term%\n(<0.5)',             1.1, True),
         ('Total\nArom%',              1.2, True)] +
        fossil_sim_cols +
        [('Best\nMatch', 2.0, True)]
    )
    tbl = _make_table(doc, COLS)
    bio_oils = sorted([n for n in results if n not in fossil_names])
    for ri, name in enumerate(fossil_names + bio_oils):
        if name not in results: continue
        spec = results[name]
        is_f = name in fossil_names
        row  = tbl.add_row()
        bg, fg, bold = _row_style(is_f, ri)
        best = spec.get(best_key, 'N/A')
        sims = [fmt(spec.get(sim_key, {}).get(f), 2) + '%'
                for f in fossil_names]
        vals = (
            [name, spec.get('solvent', 'N/A')] +
            [fmt(spec.get(k)) for k in BIN_KEYS] +
            [fmt(spec.get('Total_Arom'))] +
            sims +
            [best if not is_f else '\u2014 Reference \u2014']
        )
        cents = [c[2] for c in COLS]
        for i, (v, ct) in enumerate(zip(vals, cents)):
            write_cell(row.cells[i], v, bold=bold,
                       fg=fg, bg=bg, center=ct, size=7)

def build_deviations_table(doc, results, fossil_names, fossil_ref):
    dev_cols = [(f'Dev\n{s}', 1.4, True) for s in BIN_SHORT_LABELS]
    COLS = (
        [('Specimen', 3.8, False),
         ('Solvent',  1.3, True),
         (f'vs {fossil_ref}', 2.0, True)] +
        dev_cols
    )
    tbl = _make_table(doc, COLS)
    bio_oils = sorted([n for n in results if n not in fossil_names])
    for ri, name in enumerate(fossil_names + bio_oils):
        if name not in results: continue
        spec = results[name]
        is_f = name in fossil_names
        row  = tbl.add_row()
        bg, fg, bold = _row_style(is_f, ri)
        devs     = spec.get('deviations', {}).get(fossil_ref, {})
        dev_vals = [fmt_dev(devs.get(k)) if not is_f else '\u2014'
                    for k in BIN_KEYS]
        ref_label = ('\u2014 This Reference \u2014' if name == fossil_ref
                     else '\u2014 Reference \u2014' if is_f else fossil_ref)
        vals = [name, spec.get('solvent', 'N/A'), ref_label] + dev_vals
        cents = [c[2] for c in COLS]
        for i, (v, ct) in enumerate(zip(vals, cents)):
            write_cell(row.cells[i], v, bold=bold,
                       fg=fg, bg=bg, center=ct, size=7)

def build_chns_table(doc, results, fossil_names):
    COLS = [
        ('Specimen',          4.5, False),
        ('Solvent',           1.5, True),
        ('C (wt%)',           1.8, True),
        ('H (wt%)',           1.8, True),
        ('N (wt%)',           1.8, True),
        ('S (wt%)',           1.8, True),
        ('CH\u2082/CH\u2083', 1.8, True),
    ]
    tbl = _make_table(doc, COLS)
    bio_oils = sorted([n for n in results if n not in fossil_names])
    for ri, name in enumerate(fossil_names + bio_oils):
        if name not in results: continue
        spec = results[name]
        is_f = name in fossil_names
        row  = tbl.add_row()
        bg, fg, bold = _row_style(is_f, ri)
        vals = [
            name, spec.get('solvent', 'N/A'),
            fmt(spec.get('C')), fmt(spec.get('H')),
            fmt(spec.get('N')), fmt(spec.get('S')),
            fmt(spec.get('ch2ch3'), 3),
        ]
        cents = [c[2] for c in COLS]
        for i, (v, ct) in enumerate(zip(vals, cents)):
            write_cell(row.cells[i], v, bold=bold,
                       fg=fg, bg=bg, center=ct, size=7)

# ══════════════════════════════════════════════════════════════════════════════
# CHART BUILDERS — SIMILARITY
# ══════════════════════════════════════════════════════════════════════════════

def build_radar_chart(results, fossil_names, top_n_names, method_label, out_path):
    labels  = BIN_SHORT_LABELS
    n_bins  = len(BIN_KEYS)
    angles  = np.linspace(0, 2*np.pi, n_bins, endpoint=False).tolist()
    angles += angles[:1]

    fig, ax = plt.subplots(figsize=(FIG_W, FIG_H),
                           subplot_kw=dict(polar=True))
    set_title_left(fig,
        f'Radar Chart — {method_label} | Top {RADAR_TOP_N} Bio-oils vs '
        f'Fossil Fuel References')

    c_idx = 0
    for name in fossil_names + top_n_names:
        if name not in results: continue
        spec   = results[name]
        values = [spec.get(k, 0) for k in BIN_KEYS] + [spec.get(BIN_KEYS[0], 0)]
        is_f   = name in fossil_names
        colour = FOSSIL_COLOURS.get(
            name, CHART_COLOURS[c_idx % len(CHART_COLOURS)])
        if not is_f: c_idx += 1
        lw  = 3 if is_f else 1.8
        ls  = 'o-' if is_f else 'o--'
        ax.plot(angles, values, ls, linewidth=lw, color=colour, label=name)
        ax.fill(angles, values, alpha=0.04, color=colour)

    ax.set_xticks(angles[:-1])
    ax.set_xticklabels(labels, fontsize=FONT_TICK_NAMES)
    ax.set_yticklabels([])
    ax.set_ylim(0, 100)
    ax.grid(color='grey', alpha=0.3)
    ax.legend(loc='upper right', bbox_to_anchor=(1.45, 1.1),
              fontsize=FONT_LEGEND, framealpha=0.9)
    plt.tight_layout(rect=[0, 0, 1, 0.95])
    save_png(fig, out_path)

def build_fossil_fuel_radar(results, fossil_names, out_path):
    labels  = BIN_SHORT_LABELS
    n_bins  = len(BIN_KEYS)
    angles  = np.linspace(0, 2*np.pi, n_bins, endpoint=False).tolist()
    angles += angles[:1]

    fig, ax = plt.subplots(figsize=(FIG_W * 0.7, FIG_H),
                           subplot_kw=dict(polar=True))
    set_title_left(fig, 'Radar Chart — Fossil Fuel Reference Profiles')

    for name in fossil_names:
        if name not in results: continue
        spec   = results[name]
        values = [spec.get(k, 0) for k in BIN_KEYS] + [spec.get(BIN_KEYS[0], 0)]
        colour = FOSSIL_COLOURS.get(name, '#333333')
        ax.plot(angles, values, 'o-', linewidth=3, color=colour, label=name)
        ax.fill(angles, values, alpha=0.1, color=colour)

    ax.set_xticks(angles[:-1])
    ax.set_xticklabels(labels, fontsize=FONT_TICK_NAMES)
    ax.set_yticklabels([])
    ax.set_ylim(0, 100)
    ax.grid(color='grey', alpha=0.3)
    ax.legend(loc='upper right', bbox_to_anchor=(1.4, 1.1),
              fontsize=FONT_LEGEND, framealpha=0.9)
    plt.tight_layout(rect=[0, 0, 1, 0.95])
    save_png(fig, out_path)

def build_heatmap(results, fossil_names, sim_key, title, out_path, invert=False):
    bio_oils = sorted([n for n in results if n not in fossil_names])
    all_names = fossil_names + bio_oils

    # Prepare data matrix
    data_values = np.array([
        [results[n].get(sim_key, {}).get(f, 0) for f in fossil_names]
        for n in all_names
    ])

    fig, ax = plt.subplots(figsize=(14, 8))

    cmap = "coolwarm" if not invert else "coolwarm_r"

    sns.heatmap(
        data_values,
        annot=True,
        cmap=cmap,
        fmt=".3f",
        linewidths=0.7,
        annot_kws={'size': 16},
        ax=ax
    )

    cbar = ax.collections[0].colorbar
    cbar.set_label('Similarity %', fontsize=16)
    cbar.ax.tick_params(labelsize=14)

    # Title and Axis formatting
    plt.title(title, fontsize=20)
    plt.xticks(np.arange(len(fossil_names)) + 0.5, fossil_names, rotation=0, fontsize=16)
    plt.yticks(np.arange(len(all_names)) + 0.5, all_names, rotation=0, fontsize=16)

    ax.xaxis.label.set_visible(False)
    ax.yaxis.label.set_visible(False)

    plt.tight_layout()

    save_png(fig, out_path)

def build_clustered_heatmap(results, fossil_names, sim_key, title, out_path, invert=False):
    bio_oils = sorted([n for n in results if n not in fossil_names])
    all_names = fossil_names + bio_oils

    data_mat = np.array([
        [results[n].get(sim_key, {}).get(f, 0) for f in fossil_names]
        for n in all_names
    ])
    df = pd.DataFrame(data_mat, index=all_names, columns=list(fossil_names))

    # 2. Clustering Logic
    metric = 'cosine' if 'Cosine' in sim_key else 'euclidean'
    row_link = linkage(df.values, method='average', metric=metric)
    col_link = linkage(df.values.T, method='average', metric=metric)

    row_order = leaves_list(row_link)
    col_order = leaves_list(col_link)

    df_clustered = df.iloc[row_order, col_order]

    ordered_specimen_names = list(df_clustered.index)
    serial_labels = [str(i + 1) for i in range(len(ordered_specimen_names))]

    # Colour rules are centralised in nmr_core.SPECIMEN_CATEGORY_RULES —
    # see the warning comment there before reusing this on another dataset.
    def get_color(name):
        return core.get_category_colour(name, fossil_names)

    row_thresh = 0.7 * max(row_link[:, 2])
    col_thresh = 0.7 * max(col_link[:, 2])
    dendro_row = ff.create_dendrogram(df.values, orientation='right', color_threshold=row_thresh)
    dendro_col = ff.create_dendrogram(df.values.T, orientation='bottom', color_threshold=col_thresh)

    fig = make_subplots(
        rows=2, cols=2,
        row_heights=[0.15, 0.85],
        column_widths=[0.15, 0.85],
        specs=[[None, {"type": "xy"}],
               [{"type": "xy"}, {"type": "heatmap"}]],
        horizontal_spacing=0.015,
        vertical_spacing=0.01
    )

    for trace in dendro_row['data']:
        trace['showlegend'] = False
        fig.add_trace(trace, row=2, col=1)
    for trace in dendro_col['data']:
        trace['showlegend'] = False
        fig.add_trace(trace, row=1, col=2)

    fig.add_trace(
        go.Heatmap(
            z=df_clustered.values,
            x=list(df_clustered.columns),
            y=serial_labels,
            colorscale='Viridis',
            text=np.round(df_clustered.values, 3),
            texttemplate="%{text}",
            textfont={"size": 16, "family": "Arial Black"},
            colorbar=dict(
                title="Similarity %", thickness=25, x=1.02, y=0.42, len=0.7,
                tickfont=dict(size=16)
            )
        ),
        row=2, col=2
    )

    for i, name in enumerate(ordered_specimen_names):
        fig.add_trace(
            go.Scatter(
                x=[None], y=[None], mode='markers',
                marker=dict(size=14, color=get_color(name)),
                name=f"<b>{i + 1}</b>: {name}",
                showlegend=True
            )
        )

    fig.update_layout(
        title=dict(text=f"<b>{title}</b>", x=0.02, font=dict(size=26)),
        width=2200, height=1300,
        plot_bgcolor='white', paper_bgcolor='white',
        margin=dict(l=80, r=500, t=120, b=100),
        legend=dict(
            title=dict(text="Specimens", font=dict(size=22)),  # New Legend Title
            x=1.12, y=0.5, font=dict(size=20),
            bordercolor="Black", borderwidth=1
        )
    )

    fig.update_yaxes(showticklabels=False, row=2, col=1)
    fig.update_xaxes(showticklabels=False, row=1, col=2)
    fig.update_xaxes(tickfont=dict(size=20), row=2, col=2)
    fig.update_yaxes(tickfont=dict(size=20), autorange="reversed", row=2, col=2)

    html_path = out_path.replace(".png", ".html")
    fig.write_html(html_path)
    fig.write_image(out_path, scale=2)

    print(f"  [PNG] {os.path.basename(out_path)}")
    print(f"  [HTML] {os.path.basename(html_path)}")

def build_fossil_fuel_clustered_heatmap(ff_comparisons, fossil_names, sim_key_label, title, out_path):

    data = np.zeros((len(fossil_names), len(fossil_names)))
    for i, fa in enumerate(fossil_names):
        for j, fb in enumerate(fossil_names):
            comp = ff_comparisons.get((fa, fb), {})
            data[i, j] = comp.get(sim_key_label, 100.0 if fa == fb else 0.0)

    df   = pd.DataFrame(data, index=fossil_names, columns=fossil_names)
    cmap = HEATMAP_CMAP

    g = sns.clustermap(
        df,
        method='ward',
        metric='euclidean',
        cmap=cmap,
        vmin=0, vmax=100,
        figsize=(14, 12),
        annot=True,
        fmt='.1f',
        annot_kws={'size': 18, 'fontweight': 'bold'},
        linewidths=2.0,
        linecolor='white',
        dendrogram_ratio=(0.2, 0.2),
        cbar_pos=(1.02, 0.35, 0.03, 0.30),
    )
    g.ax_heatmap.set_xticklabels(
        g.ax_heatmap.get_xticklabels(),
        fontsize=18, rotation=0, ha='center')
    g.ax_heatmap.set_yticklabels(
        g.ax_heatmap.get_yticklabels(),
        fontsize=18, rotation=0)
    g.cax.set_ylabel('Similarity %', fontsize=16, labelpad=8)
    g.cax.tick_params(labelsize=14)
    g.fig.suptitle(title, fontsize=20, fontweight='bold',
                   x=0.02, y=1.00, ha='left', va='top')
    g.fig.subplots_adjust(top=0.94)
    g.savefig(out_path, dpi=DPI, bbox_inches='tight', facecolor='white')
    plt.close('all')
    print(f'  [PNG] {os.path.basename(out_path)}')

def build_similarity_bar(results, fossil_names, sim_key, fossil_ref, method_label, out_path):
    bio_oils = sorted([n for n in results if n not in fossil_names])
    others   = [f for f in fossil_names if f != fossil_ref]

    bio_sims = [(n, results[n].get(sim_key, {}).get(fossil_ref, 0))
                for n in bio_oils]
    bio_sims.sort(key=lambda x: x[1], reverse=True)

    fossil_bars = [(f, results[f].get(sim_key, {}).get(fossil_ref, 0))
                   for f in others if f in results]

    all_bars  = fossil_bars + bio_sims
    names     = [b[0] for b in all_bars]
    sims      = [b[1] for b in all_bars]
    n_fossil  = len(fossil_bars)

    colours = []
    for name, _ in all_bars:
        if name in fossil_names:
            colours.append(FOSSIL_COLOURS.get(name, '#333333'))
        else:
            colours.append(FOSSIL_COLOURS.get(fossil_ref, '#636363'))

    ref_colour = FOSSIL_COLOURS.get(fossil_ref, '#636363')
    fig_h = max(FIG_H, len(all_bars) * 0.45)
    fig, ax = plt.subplots(figsize=(FIG_W, fig_h))
    y_pos   = np.arange(len(names))

    bars = ax.barh(y_pos, sims, color=colours,
                   edgecolor='black', linewidth=0.6, height=0.7)

    for i in range(n_fossil):
        bars[i].set_hatch('///')
        bars[i].set_edgecolor('black')

    ax.set_yticks(y_pos)
    ax.set_yticklabels(names, fontsize=FONT_TICK_NAMES)
    ax.set_xlabel(f'{method_label} Similarity % vs {fossil_ref}',
                  fontsize=FONT_AXIS_LABEL)
    ax.set_xlim(0, 118)
    ax.tick_params(axis='x', labelsize=FONT_TICK_VALS)
    ax.grid(axis='x', alpha=0.3)
    ax.invert_yaxis()

    if n_fossil > 0:
        ax.axhline(n_fossil - 0.5, color='navy', linewidth=1.5,
                   linestyle='--', alpha=0.6)
        ax.text(1, n_fossil - 0.5, 'Bio-oils below',
                fontsize=10, va='bottom', color='navy', alpha=0.8)

    for bar, val in zip(bars, sims):
        ax.text(bar.get_width() + 0.5,
                bar.get_y() + bar.get_height() / 2,
                f'{val:.1f}%', va='center', fontsize=FONT_VALUE_LABEL)

    legend_handles = [
        mpatches.Patch(facecolor=FOSSIL_COLOURS.get(f, '#333333'),
                       edgecolor='black', hatch='///', label=f'{f} (ref.)')
        for f in others if f in results
    ] + [
        mpatches.Patch(facecolor=ref_colour, edgecolor='black',
                       label='Bio-oil specimens')
    ]
    ax.legend(handles=legend_handles, fontsize=FONT_LEGEND,
              loc='lower right', framealpha=0.9)

    set_title_left(fig, f'{method_label} Similarity to {fossil_ref} — All Specimens')
    plt.tight_layout(rect=[0, 0, 1, 0.96])
    save_png(fig, out_path)

def build_regional_bar(results, fossil_names, out_path):
    all_names = fossil_names + sorted(
        [n for n in results if n not in fossil_names]
    )

    n_bins = len(BIN_KEYS)
    x = np.arange(len(all_names))
    width = 0.8 / n_bins

    fig, ax = plt.subplots(figsize=(FIG_W + 8, FIG_H + 2))

    bins = list(zip(BIN_KEYS, BIN_SHORT_LABELS))
    bins = sorted(bins, key=lambda x: x[1].lower())

    bin_colours = plt.cm.tab10(np.linspace(0, 1, len(bins)))

    for i, ((key, label), colour) in enumerate(zip(bins, bin_colours)):

        vals = [results[n].get(key, 0) for n in all_names]

        offset = (i - len(bins) / 2 + 0.5) * width

        ax.bar(
            x + offset,
            vals,
            width,
            label=label,
            color=colour,
            edgecolor='white',
            linewidth=0.3
        )

    ax.set_xticks(x)
    ax.set_xticklabels(all_names, rotation=45, ha='right', fontsize=FONT_BAR_NAMES)

    ax.set_ylabel('Regional Intensity (%)', fontsize=FONT_AXIS_LABEL)
    ax.tick_params(axis='y', labelsize=FONT_TICK_VALS)

    ax.legend(title='NMR Region',
              fontsize=FONT_LEGEND,
              title_fontsize=FONT_LEGEND_TTL,
              bbox_to_anchor=(1.01, 1),
              loc='upper left')

    ax.set_ylim(0, 105)
    ax.grid(axis='y', alpha=0.3)

    for i, name in enumerate(all_names):
        if name in fossil_names:
            ax.axvspan(i - 0.45, i + 0.45,
                       alpha=0.08,
                       color='navy',
                       zorder=0)

    set_title_left(fig, '1H NMR Regional Distribution — All Specimens')
    plt.tight_layout(rect=[0, 0, 0.88, 0.95])
    save_png(fig, out_path)

# ══════════════════════════════════════════════════════════════════════════════
# CHART BUILDERS — PCA
# ══════════════════════════════════════════════════════════════════════════════

def build_pca_score_plot(pca_scores, explained, results, fossil_names, pc_x, pc_y, out_path):
    pca_font = 20
    pc_x_lbl = f'PC{pc_x+1} ({explained[pc_x]:.1f}%)'
    pc_y_lbl = f'PC{pc_y+1} ({explained[pc_y]:.1f}%)'
    names    = list(pca_scores.index)

    fig, ax  = plt.subplots(figsize=(FIG_W + 4, FIG_H + 2))

    for name in names:
        xi   = float(pca_scores.iloc[pca_scores.index.get_loc(name), pc_x])
        yi   = float(pca_scores.iloc[pca_scores.index.get_loc(name), pc_y])
        is_f = name in fossil_names
        solv = results[name].get('solvent', 'CDCl3')

        if is_f:
            colour = FOSSIL_COLOURS.get(name, '#333333')
            marker = '*'
            size   = 350
            label  = f'{name} (ref.)'
            zorder = 5
        elif 'CDCl' in solv:
            colour = PCA_COLOURS['Bio-oil CDCl3']   # sea green — distinct from navy
            marker = 'o'
            size   = 100
            label  = 'Bio-oil (CDCl\u2083)'
            zorder = 3
        else:
            colour = PCA_COLOURS['Bio-oil DMSO']    # purple — distinct from amber
            marker = 's'
            size   = 100
            label  = 'Bio-oil (DMSO-d\u2086)'
            zorder = 3

        ax.scatter(xi, yi, c=colour, marker=marker, s=size, zorder=zorder,
                   edgecolors='black' if is_f else 'none', linewidth=0.8)
        ax.annotate(name, (xi, yi),
                    textcoords='offset points', xytext=(6, 5),
                    fontsize=pca_font, color='black',
                    bbox=dict(boxstyle='round,pad=0.1', fc='white',
                              alpha=0.6, ec='none'))

    ax.axhline(0, color='grey', linewidth=0.8, linestyle='--')
    ax.axvline(0, color='grey', linewidth=0.8, linestyle='--')
    ax.set_xlabel(pc_x_lbl, fontsize=pca_font)
    ax.set_ylabel(pc_y_lbl, fontsize=pca_font)
    ax.tick_params(labelsize=pca_font - 4)
    ax.grid(alpha=0.3)

    # Built dynamically from fossil_names so renaming/adding/removing
    # reference fuels (via FOSSIL_FUELS in nmr_core.py) needs no edits here.
    handles = [
        mpatches.Patch(color=FOSSIL_COLOURS.get(f, '#333333'),
                       label=f'{f} (ref.)')
        for f in fossil_names
    ] + [
        mpatches.Patch(color=PCA_COLOURS['Bio-oil CDCl3'],
                       label='Bio-oil (CDCl\u2083)'),
        mpatches.Patch(color=PCA_COLOURS['Bio-oil DMSO'],
                       label='Bio-oil (DMSO-d\u2086)'),
    ]
    handles = sorted(handles, key=lambda h: h.get_label().lower())
    ax.legend(handles=handles, fontsize=pca_font - 4,
              loc='best', framealpha=0.9)

    set_title_left(fig,f'PCA Score Plot — PC{pc_x+1} vs PC{pc_y+1}', size=pca_font)
    plt.tight_layout(rect=[0, 0, 1, 0.95])
    save_png(fig, out_path)

def build_pca_loading_plot(pca_loadings, explained, pc_x, pc_y, out_path):
    pca_font = 20
    pc_x_lbl = f'PC{pc_x+1} ({explained[pc_x]:.1f}%)'
    pc_y_lbl = f'PC{pc_y+1} ({explained[pc_y]:.1f}%)'

    fig, ax = plt.subplots(figsize=(FIG_W, FIG_H))
    for i, bin_name in enumerate(BIN_SHORT_LABELS):
        lx     = float(pca_loadings.iloc[i, pc_x])
        ly     = float(pca_loadings.iloc[i, pc_y])
        colour = CHART_COLOURS[i % len(CHART_COLOURS)]
        ax.arrow(0, 0, lx, ly, head_width=0.028, head_length=0.028,
                 fc=colour, ec=colour, linewidth=2.0)
        ax.text(lx*1.12, ly*1.12, bin_name,
                fontsize=pca_font - 2, ha='center', color='black',
                fontweight='bold')

    ax.axhline(0, color='grey', linewidth=0.8, linestyle='--')
    ax.axvline(0, color='grey', linewidth=0.8, linestyle='--')
    ax.set_xlabel(pc_x_lbl, fontsize=pca_font)
    ax.set_ylabel(pc_y_lbl, fontsize=pca_font)
    ax.tick_params(labelsize=pca_font - 4)
    theta = np.linspace(0, 2*np.pi, 100)
    ax.plot(np.cos(theta), np.sin(theta),
            color='grey', linewidth=1, linestyle='--')
    ax.set_aspect('equal')
    ax.grid(alpha=0.3)

    set_title_left(fig,
        f'PCA Loading Plot — PC{pc_x+1} vs PC{pc_y+1}', size=pca_font)
    plt.tight_layout(rect=[0, 0, 1, 0.95])
    save_png(fig, out_path)

def build_pca_scree(explained, out_path):
    pca_font = 20
    pcs      = [f'PC{i+1}' for i in range(len(explained))]
    cumvar   = np.cumsum(explained)

    fig, ax1 = plt.subplots(figsize=(FIG_W * 0.65, FIG_H))
    ax2 = ax1.twinx()
    ax1.bar(pcs, explained, color='steelblue', edgecolor='white',
            label='Individual')
    ax2.plot(pcs, cumvar, 'o-', color='crimson', linewidth=2.5,
             label='Cumulative')
    ax1.set_xlabel('Principal Component', fontsize=pca_font)
    ax1.set_ylabel('Variance Explained (%)', fontsize=pca_font)
    ax2.set_ylabel('Cumulative Variance (%)', fontsize=pca_font)
    ax1.tick_params(labelsize=pca_font - 4)
    ax2.tick_params(labelsize=pca_font - 4)
    ax2.set_ylim(0, 115)
    ax1.grid(axis='y', alpha=0.3)
    for i, (v, cv) in enumerate(zip(explained, cumvar)):
        ax1.text(i, float(v)+1.5, f'{v:.1f}%',
                 ha='center', fontsize=pca_font - 6)
        ax2.text(i, float(cv)+1.5, f'{cv:.1f}%',
                 ha='center', fontsize=pca_font - 6, color='crimson')
    l1, lab1 = ax1.get_legend_handles_labels()
    l2, lab2 = ax2.get_legend_handles_labels()
    ax1.legend(l1+l2, lab1+lab2, fontsize=pca_font - 4, loc='center right')

    set_title_left(fig, 'PCA Scree Plot', size=pca_font)
    plt.tight_layout(rect=[0, 0, 1, 0.95])
    save_png(fig, out_path)

# ══════════════════════════════════════════════════════════════════════════════
# EXCEL EXPORT
# ══════════════════════════════════════════════════════════════════════════════

def export_data_xlsx(results, fossil_names, sim_key, out_path):
    all_names = fossil_names + sorted(
        [n for n in results if n not in fossil_names])
    rows = []
    for name in all_names:
        spec = results[name]
        row  = {'Specimen': name, 'Solvent': spec.get('solvent','N/A'),
                'Group': 'Fossil Fuel' if name in fossil_names else 'Bio-oil'}
        for key, label in zip(BIN_KEYS, BIN_SHORT_LABELS):
            row[label] = spec.get(key)
        row['Total Arom%'] = spec.get('Total_Arom')
        for f in fossil_names:
            row[f'Sim% vs {f}'] = spec.get(sim_key, {}).get(f)
        rows.append(row)
    pd.DataFrame(rows).to_excel(out_path, index=False)
    print(f'  [XLS] {os.path.basename(out_path)}')

def export_weights_xlsx(weights, out_path):
    rows = [{'Bin': k, 'Weight': round(v,6), 'Weight%': round(v*100,4)}
            for k, v in sorted(weights.items(), key=lambda x: -x[1])]
    pd.DataFrame(rows).to_excel(out_path, index=False)
    print(f'  [XLS] {os.path.basename(out_path)}')

def export_nmr_regional_xlsx(results, fossil_names, out_path):
    all_names = fossil_names + sorted(
        [n for n in results if n not in fossil_names])
    rows = []
    for name in all_names:
        spec = results[name]
        row  = {'Specimen': name, 'Solvent': spec.get('solvent','N/A'),
                'Group': 'Fossil Fuel' if name in fossil_names else 'Bio-oil'}
        for key, label in zip(BIN_KEYS, BIN_SHORT_LABELS):
            row[label] = spec.get(key)
        row['Total Arom%'] = spec.get('Total_Arom')
        rows.append(row)
    pd.DataFrame(rows).to_excel(out_path, index=False)
    print(f'  [XLS] {os.path.basename(out_path)}')

def export_deviations_xlsx(results, fossil_names, out_path):
    all_names = fossil_names + sorted(
        [n for n in results if n not in fossil_names])
    with pd.ExcelWriter(out_path, engine='openpyxl') as writer:
        for fossil in fossil_names:
            rows = []
            for name in all_names:
                spec = results[name]
                devs = spec.get('deviations', {}).get(fossil, {})
                row  = {'Specimen': name, 'Solvent': spec.get('solvent','N/A'),
                        'Group': 'Fossil Fuel' if name in fossil_names else 'Bio-oil'}
                for key, label in zip(BIN_KEYS, BIN_SHORT_LABELS):
                    row[f'Dev {label}'] = (
                        round(devs.get(key,0), 4)
                        if name not in fossil_names else None)
                rows.append(row)
            pd.DataFrame(rows).to_excel(
                writer, sheet_name=f'vs {fossil}'[:31], index=False)
    print(f'  [XLS] {os.path.basename(out_path)}')

def export_fossil_fuel_xlsx(results, fossil_names, ff_comparisons, out_path):
    from itertools import combinations
    with pd.ExcelWriter(out_path, engine='openpyxl') as writer:

        rows = []
        for name in fossil_names:
            if name not in results: continue
            spec = results[name]
            row  = {'Fossil Fuel': name, 'Solvent': spec.get('solvent','N/A')}
            for key, label in zip(BIN_KEYS, BIN_SHORT_LABELS):
                row[label] = spec.get(key)
            row['Total Arom%'] = spec.get('Total_Arom')
            rows.append(row)
        pd.DataFrame(rows).to_excel(writer, sheet_name='NMR Regional Data', index=False)

        for method, sim_key in [('Euclidean','sim_euclid'),
                                  ('Cosine','sim_cosine'),
                                  ('Weighted','sim_weighted')]:
            rows = []
            for fa, fb in combinations(fossil_names, 2):
                comp = ff_comparisons.get((fa, fb), {})
                rows.append({
                    'Reference A': fa, 'Reference B': fb,
                    f'{method} Sim%': comp.get(sim_key, None),
                })
            pd.DataFrame(rows).to_excel(
                writer, sheet_name=f'{method} Similarity', index=False)

        rows = []
        for fa, fb in combinations(fossil_names, 2):
            comp = ff_comparisons.get((fa, fb), {})
            devs = comp.get('deviations', {})
            row  = {'Reference A': fa, 'Reference B': fb}
            for key, label in zip(BIN_KEYS, BIN_SHORT_LABELS):
                row[f'Dev {label} (A-B)'] = devs.get(key)
            rows.append(row)
        pd.DataFrame(rows).to_excel(writer, sheet_name='Deviations', index=False)
    print(f'  [XLS] {os.path.basename(out_path)}')

def export_nmr_comparison_xlsx(results, fossil_names, weights, ff_comparisons, out_path):
    from itertools import combinations
    all_names = fossil_names + sorted(
        [n for n in results if n not in fossil_names])

    with pd.ExcelWriter(out_path, engine='openpyxl') as writer:

        rows = []
        for name in fossil_names:
            if name not in results: continue
            spec = results[name]
            row  = {'Fossil Fuel': name, 'Solvent': spec.get('solvent','N/A')}
            for key, label in zip(BIN_KEYS, BIN_SHORT_LABELS):
                row[label] = spec.get(key)
            row['Total Arom%'] = spec.get('Total_Arom')
            rows.append(row)
        for fa, fb in combinations(fossil_names, 2):
            comp = ff_comparisons.get((fa, fb), {})
            rows.append({
                'Fossil Fuel': f'{fa} vs {fb}',
                'Euclid Sim%': comp.get('sim_euclid'),
                'Cosine Sim%': comp.get('sim_cosine'),
                'Weighted Sim%': comp.get('sim_weighted'),
            })
        pd.DataFrame(rows).to_excel(
            writer, sheet_name='Fossil Fuel Reference', index=False)

        bio_oils = [n for n in results if n not in fossil_names]
        bio_sorted = sorted(bio_oils,
                            key=lambda n: results[n]['sim_euclid'].get(
                                results[n]['best_euclid'], 0), reverse=True)
        rows = []
        for name in bio_sorted:
            spec = results[name]
            be = spec.get('best_euclid','N/A')
            bc = spec.get('best_cosine','N/A')
            bw = spec.get('best_weighted','N/A')
            rows.append({
                'Specimen': name,
                'Best Match (Euclidean)': be,
                'Euclidean Sim%': spec.get('sim_euclid',{}).get(be),
                'Best Match (Cosine)': bc,
                'Cosine Sim%': spec.get('sim_cosine',{}).get(bc),
                'Best Match (Weighted)': bw,
                'Weighted Sim%': spec.get('sim_weighted',{}).get(bw),
            })
        pd.DataFrame(rows).to_excel(
            writer, sheet_name='Executive Summary', index=False)

        for method, sim_key, best_key, sheet in [
            ('Euclidean','sim_euclid','best_euclid','NMR Scores Euclidean'),
            ('Cosine','sim_cosine','best_cosine','NMR Scores Cosine'),
            ('Weighted','sim_weighted','best_weighted','NMR Scores Weighted'),
        ]:
            rows = []
            for name in all_names:
                spec = results[name]
                row  = {'Specimen': name, 'Solvent': spec.get('solvent','N/A'),
                        'Group': 'Fossil Fuel' if name in fossil_names else 'Bio-oil'}
                for key, label in zip(BIN_KEYS, BIN_SHORT_LABELS):
                    row[label] = spec.get(key)
                row['Total Arom%'] = spec.get('Total_Arom')
                for f in fossil_names:
                    row[f'Sim% vs {f}'] = spec.get(sim_key,{}).get(f)
                row['Best Match'] = spec.get(best_key,'N/A')
                rows.append(row)
            pd.DataFrame(rows).to_excel(writer, sheet_name=sheet, index=False)

        for fossil in fossil_names:
            rows = []
            for name in all_names:
                spec = results[name]
                devs = spec.get('deviations',{}).get(fossil,{})
                row  = {'Specimen': name, 'Solvent': spec.get('solvent','N/A'),
                        'Group': 'Fossil Fuel' if name in fossil_names else 'Bio-oil'}
                for key, label in zip(BIN_KEYS, BIN_SHORT_LABELS):
                    row[f'Dev {label}'] = (
                        round(devs.get(key,0),4)
                        if name not in fossil_names else None)
                rows.append(row)
            pd.DataFrame(rows).to_excel(
                writer, sheet_name=f'Deviations {fossil}'[:31], index=False)

        rows = []
        for name in all_names:
            spec = results[name]
            rows.append({
                'Specimen': name, 'Solvent': spec.get('solvent','N/A'),
                'Group': 'Fossil Fuel' if name in fossil_names else 'Bio-oil',
                'C (wt%)': spec.get('C'), 'H (wt%)': spec.get('H'),
                'N (wt%)': spec.get('N'), 'S (wt%)': spec.get('S'),
                'CH2/CH3': spec.get('ch2ch3'),
            })
        pd.DataFrame(rows).to_excel(writer, sheet_name='CHNS', index=False)

        rows = []
        for name in all_names:
            spec = results[name]
            row  = {'Specimen': name, 'Solvent': spec.get('solvent','N/A'),
                    'Group': 'Fossil Fuel' if name in fossil_names else 'Bio-oil'}
            for key, label in zip(BIN_KEYS, BIN_SHORT_LABELS):
                row[label] = spec.get(key)
            row['Total Arom%'] = spec.get('Total_Arom')
            for f in fossil_names:
                row[f'Euclid Sim% vs {f}']   = spec.get('sim_euclid',{}).get(f)
                row[f'Cosine Sim% vs {f}']   = spec.get('sim_cosine',{}).get(f)
                row[f'Weighted Sim% vs {f}'] = spec.get('sim_weighted',{}).get(f)
            row['Best Match (Euclidean)'] = spec.get('best_euclid','N/A')
            row['Best Match (Cosine)']    = spec.get('best_cosine','N/A')
            row['Best Match (Weighted)']  = spec.get('best_weighted','N/A')
            rows.append(row)
        pd.DataFrame(rows).to_excel(
            writer, sheet_name='All Similarity Scores', index=False)

    print(f'  [XLS] {os.path.basename(out_path)}')

def export_pca_xlsx(pca_scores, pca_loadings, explained, results, fossil_names, pca_dir):
    all_names = list(pca_scores.index)

    rows = []
    for name in all_names:
        spec = results[name]
        row  = {'Specimen': name, 'Solvent': spec.get('solvent','N/A'),
                'Group': 'Fossil Fuel' if name in fossil_names else 'Bio-oil'}
        for key, label in zip(BIN_KEYS, BIN_SHORT_LABELS):
            row[label] = spec.get(key)
        row['Total Arom%'] = spec.get('Total_Arom')
        row['CH2/CH3'] = spec.get('ch2ch3')
        rows.append(row)
    pd.DataFrame(rows).to_excel(
        os.path.join(pca_dir, 'PCA Input.xlsx'), index=False)

    scree_rows = [{'PC': f'PC{i+1}',
                   'Variance Explained (%)': round(float(e),4),
                   'Cumulative (%)': round(float(np.cumsum(explained)[i]),4)}
                  for i, e in enumerate(explained)]
    pd.DataFrame(scree_rows).to_excel(
        os.path.join(pca_dir, 'PCA Scree.xlsx'), index=False)

    for pc_x, pc_y, sub in [(0,1,'PC1 vs PC2'),(0,2,'PC1 vs PC3'),(1,2,'PC2 vs PC3')]:
        sdir    = os.path.join(pca_dir, sub)
        px_lbl  = f'PC{pc_x+1}'
        py_lbl  = f'PC{pc_y+1}'
        score_rows = [{'Specimen': n,
                        'Group': 'Fossil Fuel' if n in fossil_names else 'Bio-oil',
                        px_lbl: round(float(pca_scores.iloc[pca_scores.index.get_loc(n),pc_x]),6),
                        py_lbl: round(float(pca_scores.iloc[pca_scores.index.get_loc(n),pc_y]),6)}
                       for n in all_names]
        pd.DataFrame(score_rows).to_excel(
            os.path.join(sdir, f'PCA Scores {sub}.xlsx'), index=False)
        load_rows = [{'Bin': BIN_SHORT_LABELS[i],
                       px_lbl: round(float(pca_loadings.iloc[i,pc_x]),6),
                       py_lbl: round(float(pca_loadings.iloc[i,pc_y]),6)}
                      for i in range(len(BIN_SHORT_LABELS))]
        pd.DataFrame(load_rows).to_excel(
            os.path.join(sdir, f'PCA Loadings {sub}.xlsx'), index=False)
    print(f'  [XLS] PCA files written')

# ══════════════════════════════════════════════════════════════════════════════
# DOCX BUILDER
# ══════════════════════════════════════════════════════════════════════════════

def build_docx(results, fossil_names, weights, ff_comparisons, out_path):
    doc     = Document()
    section = doc.sections[0]
    section.orientation  = WD_ORIENT.LANDSCAPE
    section.page_width   = Cm(29.7)
    section.page_height  = Cm(21.0)
    section.left_margin  = section.right_margin  = Cm(1.0)
    section.top_margin   = section.bottom_margin = Cm(1.0)

    add_para(doc, '1H NMR Fossil Fuel Similarity Assessment',
             bold=True, size=18, color=COLOUR_ACCENT,
             align=WD_ALIGN_PARAGRAPH.CENTER, space_after=4)
    add_para(doc,
             f'Generated: {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}   |   '
             f'Specimens: {len(results)}   |   '
             f'References: {", ".join(fossil_names)}',
             italic=True, size=9, color=COLOUR_MUTED,
             align=WD_ALIGN_PARAGRAPH.CENTER, space_after=8)

    section_heading(doc, 'Methodology')
    wt_str = ', '.join(
        f'{k}={v*100:.1f}%'
        for k, v in sorted(weights.items(), key=lambda x: -x[1])
        if v > 0.0001)
    notes = [
        'Normalisation: sum-of-peak-intensities. Bruker TopSpin 15.00\u202fa.u. '
        'factor cancels \u2014 equivalent to relative area integration.',
        '8 spectral bins: \u22120.1 to 12.0\u202fppm. '
        'Total Aromatic\u202f% = bins 1+2+3.',
        'Solvent exclusion per specimen. '
        'CDCl\u2083: 7.20\u20137.30\u202fppm. DMSO-d\u2086: 2.45\u20132.55\u202fppm.',
        'DMSO-d\u2086 residual water (HOD) excluded: 3.28\u20133.38\u202fppm.',
        'TMS excluded universally: \u22120.05 to +0.05\u202fppm.',
        'Three similarity metrics vs each fossil fuel: Euclidean distance '
        '(unweighted, min-max normalised), Cosine similarity (angular, raw\u202f%), '
        'Weighted Euclidean (variance-derived weights).',
        f'Weights (variance across fossil fuel references): {wt_str}.',
        'Euclidean/Weighted Sim\u202f% = 100\u00d7(1\u2212d/d_max). '
        'Cosine Sim\u202f% = cosine score\u202f\u00d7\u202f100.',
        'Deviations = specimen bin\u202f% \u2212 reference bin\u202f%. '
        'Method-independent.',
        'All graphs saved as 400\u202fdpi PNG files in timestamped output folder.',
    ]
    for note in notes:
        add_para(doc, f'\u2022 {note}', size=8, color=COLOUR_MUTED)

    doc.add_paragraph()
    section_heading(doc, 'Methods')
    add_para(doc,
        'The 1H NMR peak-pick XML export files (Bruker TopSpin, peak threshold '
        'MI\u202f\u2265\u202f0.10\u202fcm) were processed to compute spectral regional '
        'percentage distributions across eight chemically defined bins spanning '
        '\u03b4\u202f\u22120.1 to 12.0\u202fppm: aromatic/alkyl-substituted benzene '
        '(10.0\u201312.0\u202fppm), heteroaromatic (8.5\u201310.0\u202fppm), '
        'aromatic/phenyl (6.5\u20138.5\u202fppm), olefinic/vinyl/anomeric '
        '(4.5\u20136.5\u202fppm), O\u2013CH/methoxy/anomeric (3.3\u20134.5\u202fppm), '
        '\u03b1-carbonyl/benzylic/allylic (2.0\u20133.3\u202fppm), aliphatic '
        'CH\u2082/CH\u2083 (0.5\u20132.0\u202fppm), and terminal/sub-0.5\u202fppm '
        '(\u22120.1\u20130.5\u202fppm). Regional percentages were computed as the ratio '
        'of summed peak intensities within each bin to the total spectral intensity. '
        'The Bruker TopSpin 15.00\u202fa.u. scaling factor cancels in this ratio, '
        'rendering percentages equivalent to relative area integration. Solvent '
        'residual signals, residual water in DMSO-d\u2086, and TMS were excluded. '
        'Compositional similarity was assessed using unweighted Euclidean distance, '
        'cosine similarity, and weighted Euclidean distance, with weights derived '
        'objectively from the variance of each bin across the petroleum references. '
        'PCA was performed on eight-dimensional bin vectors following mean-centring '
        'and unit-variance scaling.',
        size=9, color=COLOUR_TEXT)

    doc.add_page_break()
    section_heading(doc, 'Table 1 \u2014 Fossil Fuel Reference Profiles & Pairwise Comparison')
    add_para(doc,
             'NMR regional distributions and pairwise similarity scores between petroleum reference fuels.',
             italic=True, size=8, color=COLOUR_MUTED)
    build_fossil_fuel_table(doc, results, fossil_names, ff_comparisons)

    doc.add_page_break()
    section_heading(doc, 'Table 2 \u2014 Executive Summary')
    add_para(doc,
             'Best Match and similarity\u202f% per method for all bio-oil specimens, ranked by Euclidean similarity\u202f% (descending).',
             italic=True, size=8, color=COLOUR_MUTED)
    build_executive_summary_table(doc, results, fossil_names)

    for i, (method, sim_key, best_key) in enumerate([
        ('Euclidean', 'sim_euclid',   'best_euclid'),
        ('Cosine',    'sim_cosine',   'best_cosine'),
        ('Weighted',  'sim_weighted', 'best_weighted'),
    ], start=3):
        doc.add_page_break()
        section_heading(doc,
            f'Table {i} \u2014 NMR Regional Distribution & Similarity Scores {method}')
        add_para(doc,
                 f'8-bin regional\u202f% and {method} similarity\u202f% vs all '
                 f'fossil fuel references. Fossil fuel rows highlighted.',
                 italic=True, size=8, color=COLOUR_MUTED)
        build_nmr_scores_table(doc, results, fossil_names,
                               sim_key, method, best_key)

    for i, fossil in enumerate(fossil_names, start=6):
        doc.add_page_break()
        section_heading(doc, f'Table {i} \u2014 Deviations vs {fossil}')
        add_para(doc,
                 f'Specimen bin\u202f% \u2212 {fossil} bin\u202f% for all 8 bins. '
                 'Method-independent.',
                 italic=True, size=8, color=COLOUR_MUTED)
        build_deviations_table(doc, results, fossil_names, fossil)

    doc.add_page_break()
    section_heading(doc,
        f'Table {6+len(fossil_names)} \u2014 Elemental Analysis & '
        f'CH\u2082/CH\u2083')
    add_para(doc,
             'CHNS elemental data (wt\u202f%) and CH\u2082/CH\u2083 ratios. '
             'Display only \u2014 not used in similarity calculations.',
             italic=True, size=8, color=COLOUR_MUTED)
    build_chns_table(doc, results, fossil_names)

    doc.save(out_path)
    print(f'  [DOC] NMR Comparison.docx')

# ══════════════════════════════════════════════════════════════════════════════
# FOLDER STRUCTURE TEXT
# ══════════════════════════════════════════════════════════════════════════════

def write_folder_structure(base, fossils, results):
    folder_name = os.path.basename(base)
    lines = [
        folder_name,
        f'Generated: {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}',
        f'Specimens analysed: {len(results)}',
        f'Fossil fuel references: {", ".join(fossils)}',
        '=' * 60, '',
        f'{folder_name}/',
        '\u251c\u2500\u2500 NMR Comparison.docx',
        '\u251c\u2500\u2500 NMR Comparison.xlsx',
        '\u251c\u2500\u2500 Deviations.xlsx',
        '\u251c\u2500\u2500 Folder Structure.txt',
        '\u251c\u2500\u2500 NMR Script Documentation.docx',
        '\u2502',
        '\u251c\u2500\u2500 Regional Distribution/',
        '\u2502   \u251c\u2500\u2500 NMR Regional Data.xlsx',
        '\u2502   \u251c\u2500\u2500 Bar Regional Distribution.png',
        '\u2502   \u2514\u2500\u2500 Radar Fossil Fuels.png',
        '\u2502',
        '\u251c\u2500\u2500 Fossil Fuel Reference/',
        '\u2502   \u251c\u2500\u2500 Fossil Fuel Comparison.xlsx',
        '\u2502   \u251c\u2500\u2500 Clustered Heatmap FF Euclidean.png',
        '\u2502   \u251c\u2500\u2500 Clustered Heatmap FF Cosine.png',
        '\u2502   \u2514\u2500\u2500 Clustered Heatmap FF Weighted.png',
        '\u2502',
        '\u251c\u2500\u2500 Graphs/',
        '\u2502   \u251c\u2500\u2500 Euclidean Similarity/',
        '\u2502   \u2502   \u251c\u2500\u2500 Data.xlsx',
        '\u2502   \u2502   \u251c\u2500\u2500 Radar Euclidean.png',
        '\u2502   \u2502   \u251c\u2500\u2500 Heatmap Euclidean.png',
        '\u2502   \u2502   \u251c\u2500\u2500 Clustered Heatmap Euclidean.png',
    ]
    for f in fossils:
        lines.append(f'\u2502   \u2502   \u251c\u2500\u2500 Similarity Euclidean vs {f}.png')
    lines += [
        '\u2502   \u251c\u2500\u2500 Cosine Similarity/',
        '\u2502   \u2502   \u251c\u2500\u2500 Data.xlsx',
        '\u2502   \u2502   \u251c\u2500\u2500 Radar Cosine.png',
        '\u2502   \u2502   \u251c\u2500\u2500 Heatmap Cosine Similarity.png',
        '\u2502   \u2502   \u251c\u2500\u2500 Heatmap Cosine Distance.png',
        '\u2502   \u2502   \u251c\u2500\u2500 Clustered Heatmap Cosine Similarity.png',
        '\u2502   \u2502   \u251c\u2500\u2500 Clustered Heatmap Cosine Distance.png',
    ]
    for f in fossils:
        lines.append(f'\u2502   \u2502   \u251c\u2500\u2500 Similarity Cosine vs {f}.png')
    lines += [
        '\u2502   \u2514\u2500\u2500 Weighted Similarity/',
        '\u2502       \u251c\u2500\u2500 Data.xlsx',
        '\u2502       \u251c\u2500\u2500 Weights.xlsx',
        '\u2502       \u251c\u2500\u2500 Radar Weighted.png',
        '\u2502       \u251c\u2500\u2500 Heatmap Weighted.png',
        '\u2502       \u251c\u2500\u2500 Clustered Heatmap Weighted.png',
    ]
    for f in fossils:
        lines.append(f'\u2502       \u251c\u2500\u2500 Similarity Weighted vs {f}.png')
    lines += [
        '\u2502',
        '\u2514\u2500\u2500 PCA/',
        '    \u251c\u2500\u2500 PCA Input.xlsx',
        '    \u251c\u2500\u2500 PCA Scree.png',
        '    \u251c\u2500\u2500 PCA Scree.xlsx',
        '    \u251c\u2500\u2500 PC1 vs PC2/',
        '    \u2502   \u251c\u2500\u2500 PCA Scores PC1 vs PC2.png',
        '    \u2502   \u251c\u2500\u2500 PCA Loadings PC1 vs PC2.png',
        '    \u2502   \u251c\u2500\u2500 PCA Scores PC1 vs PC2.xlsx',
        '    \u2502   \u2514\u2500\u2500 PCA Loadings PC1 vs PC2.xlsx',
        '    \u251c\u2500\u2500 PC1 vs PC3/',
        '    \u2502   \u251c\u2500\u2500 PCA Scores PC1 vs PC3.png',
        '    \u2502   \u251c\u2500\u2500 PCA Loadings PC1 vs PC3.png',
        '    \u2502   \u251c\u2500\u2500 PCA Scores PC1 vs PC3.xlsx',
        '    \u2502   \u2514\u2500\u2500 PCA Loadings PC1 vs PC3.xlsx',
        '    \u2514\u2500\u2500 PC2 vs PC3/',
        '        \u251c\u2500\u2500 PCA Scores PC2 vs PC3.png',
        '        \u251c\u2500\u2500 PCA Loadings PC2 vs PC3.png',
        '        \u251c\u2500\u2500 PCA Scores PC2 vs PC3.xlsx',
        '        \u2514\u2500\u2500 PCA Loadings PC2 vs PC3.xlsx',
    ]
    with open(os.path.join(base, 'Folder Structure.txt'), 'w', encoding='utf-8') as f:
        f.write('\n'.join(lines))
    print('  [TXT] Folder Structure.txt')

# ══════════════════════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════════════════════

def main():
    print('=' * 60)
    print('1H NMR Fossil Fuel Similarity Analyser — v3.0')
    print('=' * 60)

    xml_paths = pick_xml_files()
    if not xml_paths:
        messagebox.showerror('Error', 'No XML files selected. Exiting.')
        return

    xml_map = {core.strip_xml_ext(os.path.basename(p)): p
               for p in xml_paths}
    print(f'[OK] {len(xml_map)} XML files selected.')

    excel_path  = pick_excel_file()
    has_excel   = excel_path is not None
    solvent_map = {}; ch2ch3_map = {}; chns_map = {}

    if has_excel:
        solvent_map, ch2ch3_map, chns_map = core.read_excel(excel_path)
        print(f'[OK] Excel: {len(solvent_map)} solvents.')
    else:
        messagebox.showwarning('No Excel',
            'No Parameters Excel selected.\nCDCl3 assumed for all.')

    out_base = pick_output_folder()
    if not out_base:
        messagebox.showerror('Error', 'No output folder selected. Exiting.')
        return

    timestamp = datetime.now().strftime('%Y-%m-%d %H-%M-%S')
    base      = os.path.join(out_base, f'NMR Comparison {timestamp}')
    folders   = create_folder_structure(base)
    print(f'[OK] Output: {base}')

    warnings, errors = core.validate_inputs(
        list(xml_map.keys()), solvent_map, ch2ch3_map, chns_map)
    for w in warnings: print(f'  ! {w}')
    for e in errors:   print(f'  x {e}')
    if errors:
        if not messagebox.askyesno('Errors',
            '\n'.join(errors) + '\n\nProceed anyway?'):
            return
    if warnings:
        if not messagebox.askyesno('Warnings',
            '\n'.join(warnings) + '\n\nProceed?'):
            return

    print('\n[INFO] Processing specimens...')
    results, weights, fossils = core.run_pipeline(
        xml_map, solvent_map, ch2ch3_map, chns_map)

    if not fossils:
        messagebox.showerror('Error',
            f'No fossil fuel XMLs found: {", ".join(FOSSIL_FUELS)}')
        return

    print('\n[INFO] Computing fossil fuel inter-comparison...')
    ff_comparisons = compute_fossil_fuel_comparison(results, fossils, weights)

    print('\n[INFO] Computing PCA...')
    pca_scores, pca_loadings, explained, _, _, _ = core.compute_pca(results)

    # Precompute cosine distance
    for name in results:
        results[name]['_cos_dist'] = {
            f: round((1 - results[name].get('cosine',{}).get(f,0))*100, 4)
            for f in fossils}

    methods = [
        ('Euclidean', 'sim_euclid',   'best_euclid',   folders['euclid']),
        ('Cosine',    'sim_cosine',   'best_cosine',   folders['cosine']),
        ('Weighted',  'sim_weighted', 'best_weighted', folders['weighted']),
    ]

    print('\n[INFO] Building charts...')

    print('\n  -- Fossil Fuel Reference --')
    build_fossil_fuel_radar(
        results, fossils,
        os.path.join(folders['ff_ref'], 'Radar Fossil Fuels.png'))
    build_fossil_fuel_clustered_heatmap(
        ff_comparisons, fossils, 'sim_euclid',
        'Clustered Heatmap — Fossil Fuel Euclidean Similarity (%)',
        os.path.join(folders['ff_ref'], 'Clustered Heatmap FF Euclidean.png'))
    build_fossil_fuel_clustered_heatmap(
        ff_comparisons, fossils, 'sim_cosine',
        'Clustered Heatmap — Fossil Fuel Cosine Similarity (%)',
        os.path.join(folders['ff_ref'], 'Clustered Heatmap FF Cosine.png'))
    build_fossil_fuel_clustered_heatmap(
        ff_comparisons, fossils, 'sim_weighted',
        'Clustered Heatmap — Fossil Fuel Weighted Similarity (%)',
        os.path.join(folders['ff_ref'], 'Clustered Heatmap FF Weighted.png'))
    export_fossil_fuel_xlsx(
        results, fossils, ff_comparisons,
        os.path.join(folders['ff_ref'], 'Fossil Fuel Comparison.xlsx'))

    for method, sim_key, best_key, mdir in methods:
        print(f'\n  -- {method} --')
        top_n = get_top_n(results, fossils, sim_key, fossils[0])

        build_radar_chart(results, fossils, top_n, method,
                          os.path.join(mdir, f'Radar {method}.png'))

        if method == 'Cosine':
            build_heatmap(results, fossils, sim_key,
                          'Cosine Similarity Heatmap (%)',
                          os.path.join(mdir, 'Heatmap Cosine Similarity.png'))
            build_heatmap(results, fossils, '_cos_dist',
                          'Cosine Distance Heatmap (%, lower = more similar)',
                          os.path.join(folders['cos_dist'], 'Heatmap Cosine Distance.png'),
                          invert=True)
            build_clustered_heatmap(
                results, fossils, sim_key,
                'Clustered Heatmap — Cosine Similarity (%)',
                os.path.join(mdir, 'Clustered Heatmap Cosine Similarity.png'))
            build_clustered_heatmap(
                results, fossils, '_cos_dist',
                'Clustered Heatmap — Cosine Distance (%)',
                os.path.join(folders['cos_dist'], 'Clustered Heatmap Cosine Distance.png'),
                invert=True)
        else:
            build_heatmap(results, fossils, sim_key,
                          f'{method} Similarity Heatmap (%)',
                          os.path.join(mdir, f'Heatmap {method}.png'))
            build_clustered_heatmap(
                results, fossils, sim_key,
                f'Clustered Heatmap — {method} Similarity (%)',
                os.path.join(mdir, f'Clustered Heatmap {method}.png'))

        for fossil in fossils:
            build_similarity_bar(
                results, fossils, sim_key, fossil, method,
                os.path.join(mdir, f'Similarity {method} vs {fossil}.png'))

        export_data_xlsx(results, fossils, sim_key,
                         os.path.join(mdir, 'Data.xlsx'))

        if method == 'Cosine':
            export_data_xlsx(results, fossils, '_cos_dist',
                             os.path.join(folders['cos_dist'], 'Data.xlsx'))
        if method == 'Weighted':
            export_weights_xlsx(weights, os.path.join(mdir, 'Weights.xlsx'))

    print('\n  -- Regional Distribution --')
    build_regional_bar(
        results, fossils,
        os.path.join(folders['reg_dist'], 'Bar Regional Distribution.png'))
    export_nmr_regional_xlsx(
        results, fossils,
        os.path.join(folders['reg_dist'], 'NMR Regional Data.xlsx'))

    print('\n  -- PCA --')
    build_pca_scree(explained,
                    os.path.join(folders['pca'], 'PCA Scree.png'))
    for pc_x, pc_y, sub, fkey in [
        (0,1,'PC1 vs PC2','pca_12'),
        (0,2,'PC1 vs PC3','pca_13'),
        (1,2,'PC2 vs PC3','pca_23'),
    ]:
        sdir = folders[fkey]
        build_pca_score_plot(
            pca_scores, explained, results, fossils, pc_x, pc_y,
            os.path.join(sdir, f'PCA Scores {sub}.png'))
        build_pca_loading_plot(
            pca_loadings, explained, pc_x, pc_y,
            os.path.join(sdir, f'PCA Loadings {sub}.png'))
    export_pca_xlsx(pca_scores, pca_loadings, explained,
                    results, fossils, folders['pca'])

    print('\n  -- Root files --')
    build_docx(results, fossils, weights, ff_comparisons,
               os.path.join(base, 'NMR Comparison.docx'))
    export_nmr_comparison_xlsx(
        results, fossils, weights, ff_comparisons,
        os.path.join(base, 'NMR Comparison.xlsx'))
    export_deviations_xlsx(results, fossils,
                           os.path.join(base, 'Deviations.xlsx'))

    doc_src = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                           'NMR Script Documentation.docx')
    if os.path.exists(doc_src):
        shutil.copy(doc_src, os.path.join(base, 'NMR Script Documentation.docx'))

    write_folder_structure(base, fossils, results)

    messagebox.showinfo('Done',
        f'Analysis complete!\n\nOutput:\n{base}\n\n'
        f'Specimens: {len(results)}\nReferences: {", ".join(fossils)}')
    print(f'\n[DONE] {base}')

if __name__ == '__main__':
    main()
