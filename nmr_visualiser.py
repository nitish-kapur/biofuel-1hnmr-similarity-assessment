import os, sys, math
import numpy as np
import pandas as pd
import plotly.graph_objects as go
import plotly.express as px
from plotly.subplots import make_subplots
from scipy.cluster import hierarchy
from scipy.spatial.distance import pdist
import tkinter as tk
from tkinter import filedialog

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import nmr_core as core
from nmr_core import (
    BIN_KEYS, BIN_SHORT_LABELS, FOSSIL_FUELS,
    FOSSIL_COLOURS, CHART_COLOURS,
    RADAR_TOP_N, FONT_TITLE, FONT_AXIS_LABEL,
    FONT_TICK_NAMES, FONT_TICK_VALS, FONT_VALUE_LABEL,
    FONT_LEGEND, FONT_LEGEND_TTL,
    rank_specimens, get_top_n,
    compute_fossil_fuel_comparison
)

PCA_COLOURS = {
    # Reference-fuel colours come from FOSSIL_COLOURS (nmr_core.py), driven
    # by FOSSIL_FUELS — this dict only covers the two solvent-based bio-oil
    # categories, which aren't part of that config.
    'Bio-oil CDCl3': '#2E8B57',
    'Bio-oil DMSO':  '#6A0DAD',
}

HEATMAP_COLORSCALE          = [[0,'#1F3864'],[0.5,'#FFFFFF'],[1,'#C00000']]
HEATMAP_COLORSCALE_INVERTED = [[0,'#C00000'],[0.5,'#FFFFFF'],[1,'#1F3864']]

def _layout(**kwargs):
    base = dict(
        font=dict(size=FONT_TICK_VALS, family='Arial'),
        title_font=dict(size=FONT_TITLE, family='Arial'),
        title_x=0.0,   # left-aligned title
        title_xanchor='left',
        legend=dict(font=dict(size=FONT_LEGEND)),
        hoverlabel=dict(font_size=13),
    )
    base.update(kwargs)
    return base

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

def pick_save_folder():
    root = tk.Tk(); root.withdraw(); root.lift()
    root.attributes('-topmost', True)
    folder = filedialog.askdirectory(title='Select folder to save HTML file')
    root.destroy()
    return folder if folder else None

# ══════════════════════════════════════════════════════════════════════════════
# PLOTLY CHART BUILDERS
# ══════════════════════════════════════════════════════════════════════════════

def chart_regional_bar(results, fossil_names):
    all_names = fossil_names + sorted(
        [n for n in results if n not in fossil_names]
    )

    fig = go.Figure()

    bins = sorted(zip(BIN_KEYS, BIN_SHORT_LABELS),
                  key=lambda x: x[1].lower())

    for i, (key, label) in enumerate(bins):
        vals = [results[n].get(key, 0) for n in all_names]

        fig.add_trace(go.Bar(
            name=label,
            x=all_names,
            y=vals,
            marker_color=px.colors.qualitative.Plotly[i % 10],
            hovertemplate='<b>%{x}</b><br>' + label +
                          ': %{y:.2f}%<extra></extra>',
        ))

    for i in range(len(all_names) - 1):
        fig.add_vline(
            x=i + 0.5,
            line_width=1,
            line_dash="dot",
            line_color="grey",
            opacity=0.5
        )

    fig.update_layout(
        title='1H NMR Regional Distribution — All Specimens',
        barmode='group',
        xaxis=dict(
            tickangle=-45,
            tickfont=dict(size=FONT_TICK_NAMES)
        ),
        xaxis_title='Specimen',
        yaxis_title='Regional Intensity (%)',
        yaxis=dict(tickfont=dict(size=FONT_TICK_VALS)),
        legend_title='NMR Bin',
        hovermode='x unified',
        height=650,
        **_layout(),
    )

    return fig

def chart_fossil_fuel_radar(results, fossil_names):
    categories = BIN_SHORT_LABELS + [BIN_SHORT_LABELS[0]]
    fig = go.Figure()
    for name in fossil_names:
        if name not in results: continue
        spec   = results[name]
        values = [spec.get(k, 0) for k in BIN_KEYS] + [spec.get(BIN_KEYS[0], 0)]
        colour = FOSSIL_COLOURS.get(name, '#333333')
        fig.add_trace(go.Scatterpolar(
            r=values, theta=categories,
            fill='toself', fillcolor=colour, opacity=0.15,
            name=name,
            line=dict(color=colour, width=3),
            hovertemplate='<b>' + name + '</b><br>%{theta}: %{r:.2f}%<extra></extra>',
        ))
    fig.update_layout(
        title='Radar Chart — Fossil Fuel Reference Profiles',
        polar=dict(
            radialaxis=dict(visible=True, range=[0, 100]),
            angularaxis=dict(tickfont=dict(size=FONT_TICK_NAMES)),
        ),
        height=650,
        **_layout(),
    )
    return fig

def chart_radar(results, fossil_names, top_n_names, method_label, sim_key):
    categories = BIN_SHORT_LABELS + [BIN_SHORT_LABELS[0]]
    fig = go.Figure()
    c_idx = 0
    for name in fossil_names + top_n_names:
        if name not in results: continue
        spec   = results[name]
        values = [spec.get(k, 0) for k in BIN_KEYS] + [spec.get(BIN_KEYS[0], 0)]
        is_f   = name in fossil_names
        colour = FOSSIL_COLOURS.get(
            name, px.colors.qualitative.D3[c_idx % len(px.colors.qualitative.D3)])
        if not is_f: c_idx += 1
        fig.add_trace(go.Scatterpolar(
            r=values, theta=categories,
            fill='toself', fillcolor=colour,
            opacity=0.15 if is_f else 0.08,
            name=name,
            line=dict(color=colour, width=3 if is_f else 1.8,
                      dash='solid' if is_f else 'dash'),
            hovertemplate='<b>' + name + '</b><br>%{theta}: %{r:.2f}%<extra></extra>',
        ))
    fig.update_layout(
        title=f'Radar Chart — {method_label} Top {RADAR_TOP_N}',
        polar=dict(
            radialaxis=dict(visible=True, range=[0, 100]),
            angularaxis=dict(tickfont=dict(size=FONT_TICK_NAMES)),
        ),
        height=700,
        **_layout(),
    )
    return fig

def _build_clustered_heatmap_plotly(all_names, fossil_names, data_matrix, cols, title, colorscale):
    import plotly.figure_factory as ff
    from plotly.subplots import make_subplots as _make_subplots

    n_rows = len(all_names)
    n_cols = len(cols)
    data_arr = np.array(data_matrix)

    row_link = hierarchy.linkage(data_arr, method='average', metric='euclidean')
    col_link = hierarchy.linkage(data_arr.T, method='average', metric='euclidean')

    row_order = hierarchy.leaves_list(row_link)
    col_order = hierarchy.leaves_list(col_link)

    data_r = data_arr[np.ix_(row_order, col_order)]
    names_r = [all_names[i] for i in row_order]
    cols_r = [cols[i] for i in col_order]

    serial_labels = [str(i + 1) for i in range(len(names_r))]

    dendro_row = ff.create_dendrogram(data_arr, orientation='right', linkagefun=lambda x: row_link)
    dendro_col = ff.create_dendrogram(data_arr.T, orientation='bottom', linkagefun=lambda x: col_link)

    fig = _make_subplots(
        rows=2, cols=2,
        row_heights=[0.15, 0.85],
        column_widths=[0.2, 0.8],
        specs=[[None, {"type": "xy"}],
               [{"type": "xy"}, {"type": "heatmap"}]],
        horizontal_spacing=0.02,
        vertical_spacing=0.007
    )

    for trace in dendro_row['data']:
        trace['showlegend'] = False
        trace['line']['color'] = '#333333'
        fig.add_trace(trace, row=2, col=1)

    for trace in dendro_col['data']:
        trace['showlegend'] = False
        trace['line']['color'] = '#333333'
        fig.add_trace(trace, row=1, col=2)

    fig.add_trace(
        go.Heatmap(
            z=data_r,
            x=cols_r,
            y=serial_labels,
            colorscale=colorscale,
            text=np.round(data_r, 1),
            texttemplate="%{text}%",
            textfont={"size": 18},
            colorbar=dict(
                title="Similarity %",
                len=0.6,
                thickness=25,
                x=1.05,
                y=0.5,
                yanchor='middle'
            ),
            hovertemplate='<b>Row: %{y}</b><br>Ref: %{x}<br>Val: %{z:.1f}%<extra></extra>'
        ),
        row=2, col=2
    )

    # Colour rules are centralised in nmr_core.SPECIMEN_CATEGORY_RULES —
    # see the warning comment there before reusing this on another dataset.
    def get_color(name):
        return core.get_category_colour(name, fossil_names)

    for i, name in enumerate(names_r):
        fig.add_trace(
            go.Scatter(
                x=[None], y=[None],
                mode='markers',
                marker=dict(size=12, color=get_color(name)),
                name=f"{i + 1}: {name}",
                showlegend=True
            )
        )

    fig.update_yaxes(autorange="reversed", row=2, col=2)
    fig.update_yaxes(showticklabels=False, row=2, col=1)
    fig.update_xaxes(showticklabels=False, row=1, col=2)

    fig.update_layout(
        title=dict(text=title, font=dict(size=24)),
        width=2000,
        height=max(1100, n_rows * 30),
        font=dict(size=18, family='Arial'),
        plot_bgcolor='#f5f5f5',
        paper_bgcolor='#f5f5f5',
        margin=dict(l=80, r=450, t=100, b=100),
        legend=dict(
            title="Specimen Mapping",
            x=1.15, y=0.5,
            xanchor='left', yanchor='middle',
            font=dict(size=16)
        )
    )

    return fig

def _build_heatmap_fig(all_names, fossil_names, data_matrix, cols, title, colorscale, clustered=False):
    if clustered:
        return _build_clustered_heatmap_plotly(all_names, fossil_names, data_matrix, cols, title, colorscale)

    data_arr = np.array(data_matrix)

    fig = go.Figure()

    fig.add_trace(go.Heatmap(
        z=data_arr,
        x=list(cols),
        y=list(all_names),
        text=np.round(data_arr, 1),
        texttemplate='%{text}%',
        # --- INCREASED TEXT SIZE ---
        textfont=dict(size=22, color='black'),
        colorscale=colorscale,
        colorbar=dict(
            title=dict(text='Similarity %', font=dict(size=20)),
            thickness=30,
            tickfont=dict(size=18),
            x=1.01
        ),
        hovertemplate='<b>%{y}</b><br>vs %{x}: %{z:.1f}%<extra></extra>',
    ))

    calculated_height = max(800, len(all_names) * 45)

    fig.update_layout(
        title=dict(
            text=title,
            font=dict(size=32),  # Bold Title
            x=0.02,
            xanchor='left'
        ),
        xaxis=dict(
            title=dict(text='Reference Fuel', font=dict(size=24)),
            tickfont=dict(size=20),
            side='bottom'
        ),
        yaxis=dict(
            title=dict(text='Specimen', font=dict(size=24)),
            tickfont=dict(size=18),
            autorange="reversed"
        ),

        width=1600,
        height=calculated_height,
        plot_bgcolor='#f5f5f5',
        paper_bgcolor='#f5f5f5',
        # Tight margins to push plot to the edges
        margin=dict(l=250, r=100, t=120, b=120),
        showlegend=False
    )

    return fig

def chart_heatmap(results, fossil_names, sim_key, title, invert=False, clustered=False):
    bio_oils  = sorted([n for n in results if n not in fossil_names])
    all_names = fossil_names + bio_oils
    data      = [[results[n].get(sim_key, {}).get(f, 0)
                  for f in fossil_names]
                 for n in all_names]
    colorscale = HEATMAP_COLORSCALE_INVERTED if invert else HEATMAP_COLORSCALE
    return _build_heatmap_fig(all_names, fossil_names, data,
                               fossil_names, title, colorscale, clustered)

def chart_fossil_fuel_heatmap(ff_comparisons, fossil_names, sim_key_label, title, clustered=True):
    data = [[ff_comparisons.get((fa, fb), {}).get(
                sim_key_label, 100.0 if fa == fb else 0.0)
             for fb in fossil_names]
            for fa in fossil_names]
    return _build_heatmap_fig(list(fossil_names), list(fossil_names), data,
                               list(fossil_names), title,
                               HEATMAP_COLORSCALE, clustered)

def chart_similarity_bar(results, fossil_names, sim_key, fossil_ref, method_label):
    bio_oils = sorted([n for n in results if n not in fossil_names])
    others   = [f for f in fossil_names if f != fossil_ref]

    bio_sims = [(n, results[n].get(sim_key, {}).get(fossil_ref, 0))
                for n in bio_oils]
    bio_sims.sort(key=lambda x: x[1], reverse=True)

    fossil_bars = [(f, results[f].get(sim_key, {}).get(fossil_ref, 0))
                   for f in others if f in results]
    all_bars    = fossil_bars + bio_sims
    names_list  = [b[0] for b in all_bars]
    sims_list   = [b[1] for b in all_bars]
    n_fossil    = len(fossil_bars)

    colours = [FOSSIL_COLOURS.get(n, FOSSIL_COLOURS.get(fossil_ref,'#636363'))
               for n, _ in all_bars]

    fig = go.Figure()

    for i, (name, sim) in enumerate(fossil_bars):
        fig.add_trace(go.Bar(
            x=[sim], y=[name], orientation='h',
            marker=dict(
                color=FOSSIL_COLOURS.get(name, '#333333'),
                pattern=dict(shape='/', size=6, solidity=0.4),
                line=dict(color='black', width=1),
            ),
            name=f'{name} (ref.)',
            text=[f'{sim:.1f}%'], textposition='outside',
            textfont=dict(size=FONT_VALUE_LABEL),
            hovertemplate=f'<b>{name} (ref.)</b><br>Sim% vs {fossil_ref}: {sim:.2f}%<extra></extra>',
        ))

    ref_colour = FOSSIL_COLOURS.get(fossil_ref, '#636363')
    fig.add_trace(go.Bar(
        x=sims_list[n_fossil:],
        y=names_list[n_fossil:],
        orientation='h',
        marker=dict(color=ref_colour, line=dict(color='black', width=0.4)),
        name='Bio-oil specimens',
        text=[f'{s:.1f}%' for s in sims_list[n_fossil:]],
        textposition='outside',
        textfont=dict(size=FONT_VALUE_LABEL),
        hovertemplate='<b>%{y}</b><br>Sim% vs ' + fossil_ref +
                      ': %{x:.2f}%<extra></extra>',
    ))

    fig.update_layout(
        title=f'{method_label} Similarity to {fossil_ref} — All Specimens',
        xaxis=dict(title=f'Similarity % vs {fossil_ref}',
                   range=[0, 120],
                   tickfont=dict(size=FONT_TICK_VALS)),
        yaxis=dict(autorange='reversed',
                   tickfont=dict(size=FONT_TICK_NAMES)),
        barmode='overlay',
        height=max(500, len(all_bars) * 26),
        **_layout(),
    )
    return fig

def chart_pca_scores(pca_scores, explained, results, fossil_names, pc_x=0, pc_y=1):
    pc_x_lbl = f'PC{pc_x+1} ({explained[pc_x]:.1f}%)'
    pc_y_lbl = f'PC{pc_y+1} ({explained[pc_y]:.1f}%)'
    names    = list(pca_scores.index)
    fig      = go.Figure()

    traces = []

    for solvent, symbol, label, colour in [
        ('CDCl3',   'circle', 'Bio-oil (CDCl\u2083)', PCA_COLOURS['Bio-oil CDCl3']),
        ('DMSO-d6', 'square', 'Bio-oil (DMSO-d\u2086)', PCA_COLOURS['Bio-oil DMSO']),
        ('DMSO',    'square', 'Bio-oil (DMSO-d\u2086)', PCA_COLOURS['Bio-oil DMSO']),
    ]:
        names_sol = [n for n in names
                     if n not in fossil_names
                     and results[n].get('solvent','CDCl3') == solvent]

        if not names_sol:
            continue

        traces.append(go.Scatter(
            x=[float(pca_scores.iloc[pca_scores.index.get_loc(n), pc_x])
               for n in names_sol],
            y=[float(pca_scores.iloc[pca_scores.index.get_loc(n), pc_y])
               for n in names_sol],
            mode='markers+text',
            name=label,
            text=names_sol,
            textposition='top center',
            textfont=dict(size=13),
            marker=dict(symbol=symbol, size=12, color=colour,
                        line=dict(width=0.5, color='black')),
            hovertemplate='<b>%{text}</b><br>' + f'PC{pc_x+1}' +
                          ': %{x:.3f}<br>' + f'PC{pc_y+1}' +
                          ': %{y:.3f}<extra></extra>',
        ))

    for fossil in fossil_names:
        if fossil not in pca_scores.index:
            continue

        colour = PCA_COLOURS.get(fossil, FOSSIL_COLOURS.get(fossil, '#333333'))

        traces.append(go.Scatter(
            x=[float(pca_scores.iloc[pca_scores.index.get_loc(fossil), pc_x])],
            y=[float(pca_scores.iloc[pca_scores.index.get_loc(fossil), pc_y])],
            mode='markers+text',
            name=f'{fossil} (ref.)',
            text=[f'{fossil} (ref.)'],
            textposition='top center',
            textfont=dict(size=14, color=colour),
            marker=dict(symbol='star', size=22, color=colour,
                        line=dict(width=1.5, color='black')),
            hovertemplate='<b>' + fossil + ' (ref.)</b><br>' +
                          f'PC{pc_x+1}: %{{x:.3f}}<br>' +
                          f'PC{pc_y+1}: %{{y:.3f}}<extra></extra>',
        ))

    traces = sorted(traces, key=lambda t: t.name.lower())

    for t in traces:
        fig.add_trace(t)

    fig.update_layout(
        title=f'PCA Score Plot — PC{pc_x+1} vs PC{pc_y+1}',
        xaxis=dict(title=pc_x_lbl, zeroline=True, zerolinecolor='grey',
                   tickfont=dict(size=FONT_TICK_VALS)),
        yaxis=dict(title=pc_y_lbl, zeroline=True, zerolinecolor='grey',
                   tickfont=dict(size=FONT_TICK_VALS)),
        hovermode='closest',
        height=900,
        width=1800,
        plot_bgcolor='white',
        paper_bgcolor='white',
        margin=dict(l=40, r=40, t=80, b=40),
        **_layout(),
    )
    fig.update_xaxes(showline=True, linewidth=2, linecolor='black', mirror=True)
    fig.update_yaxes(showline=True, linewidth=2, linecolor='black', mirror=True)
    return fig

def chart_pca_loadings(pca_loadings, explained, pc_x=0, pc_y=1):
    pc_x_lbl = f'PC{pc_x+1} ({explained[pc_x]:.1f}%)'
    pc_y_lbl = f'PC{pc_y+1} ({explained[pc_y]:.1f}%)'
    fig = go.Figure()
    traces = []

    colours = px.colors.qualitative.Plotly + px.colors.qualitative.D3

    for i, bin_name in enumerate(BIN_SHORT_LABELS):
        lx = float(pca_loadings.iloc[i, pc_x])
        ly = float(pca_loadings.iloc[i, pc_y])
        colour = colours[i % len(colours)]

        traces.append(go.Scatter(
            x=[0, lx], y=[0, ly],
            mode='lines',
            line=dict(color=colour, width=2.5),
            showlegend=False,
            hoverinfo='skip'
        ))

        traces.append(go.Scatter(
            x=[lx * 1.12], y=[ly * 1.12],
            mode='markers+text',
            name=bin_name,
            text=[bin_name],
            textposition='top center',
            textfont=dict(size=FONT_TICK_NAMES),
            marker=dict(size=10, color=colour),
            hovertemplate=f'<b>{bin_name}</b><br>'
                          f'PC{pc_x + 1}: {lx:.3f}<br>'
                          f'PC{pc_y + 1}: {ly:.3f}<extra></extra>',
        ))

    theta = np.linspace(0, 2*np.pi, 100)
    fig.add_trace(go.Scatter(
        x=np.cos(theta), y=np.sin(theta), mode='lines',
        line=dict(color='grey', width=1, dash='dash'),
        showlegend=False, hoverinfo='skip'))

    fig.update_layout(
        title=f'PCA Loading Plot — PC{pc_x+1} vs PC{pc_y+1}',
        xaxis=dict(title=pc_x_lbl, zeroline=True,
                   scaleanchor='y', scaleratio=1,
                   tickfont=dict(size=FONT_TICK_VALS)),
        yaxis=dict(title=pc_y_lbl, zeroline=True,
                   tickfont=dict(size=FONT_TICK_VALS)),
        hovermode='closest', height=700,
        **_layout(),
    )
    return fig

def chart_pca_scree(explained):
    pcs    = [f'PC{i+1}' for i in range(len(explained))]
    cumvar = list(np.cumsum(explained))
    fig    = make_subplots(specs=[[{'secondary_y': True}]])
    fig.add_trace(go.Bar(
        x=pcs, y=list(explained),
        name='Individual variance', marker_color='steelblue',
        hovertemplate='<b>%{x}</b><br>Variance: %{y:.2f}%<extra></extra>',
    ), secondary_y=False)
    fig.add_trace(go.Scatter(
        x=pcs, y=cumvar,
        name='Cumulative variance',
        mode='lines+markers',
        line=dict(color='crimson', width=2.5),
        marker=dict(size=10),
        hovertemplate='<b>%{x}</b><br>Cumulative: %{y:.2f}%<extra></extra>',
    ), secondary_y=True)
    fig.update_layout(
        title='PCA Scree Plot',
        xaxis=dict(title='Principal Component',
                   tickfont=dict(size=FONT_TICK_VALS)),
        hovermode='x unified', height=600,
        **_layout(),
    )
    fig.update_yaxes(title_text='Variance Explained (%)',
                     tickfont=dict(size=FONT_TICK_VALS), secondary_y=False)
    fig.update_yaxes(title_text='Cumulative Variance (%)',
                     range=[0,115],
                     tickfont=dict(size=FONT_TICK_VALS), secondary_y=True)
    return fig

# ══════════════════════════════════════════════════════════════════════════════
# MENU SYSTEM
# ══════════════════════════════════════════════════════════════════════════════

MENU_GROUPS = [
    ('Regional Distribution', [
        (1,  'Bar Regional Distribution'),
    ]),
    ('Fossil Fuel Reference', [
        (2,  'Radar — Fossil Fuels Only'),
        (3,  'Clustered Heatmap — FF Euclidean Similarity'),
        (4,  'Clustered Heatmap — FF Cosine Similarity'),
        (5,  'Clustered Heatmap — FF Weighted Similarity'),
    ]),
    ('Euclidean Similarity', [
        (6,  f'Radar — Euclidean Top {RADAR_TOP_N}'),
        (7,  'Heatmap — Euclidean Similarity'),
        (8,  'Clustered Heatmap — Euclidean Similarity'),
        (9,  'Similarity vs Diesel'),
        (10, 'Similarity vs Kerosene'),
        (11, 'Similarity vs E20 Petrol'),
    ]),
    ('Cosine Similarity', [
        (12, f'Radar — Cosine Top {RADAR_TOP_N}'),
        (13, 'Heatmap — Cosine Similarity'),
        (14, 'Heatmap — Cosine Distance'),
        (15, 'Clustered Heatmap — Cosine Similarity'),
        (16, 'Clustered Heatmap — Cosine Distance'),
        (17, 'Similarity vs Diesel'),
        (18, 'Similarity vs Kerosene'),
        (19, 'Similarity vs E20 Petrol'),
    ]),
    ('Weighted Similarity', [
        (20, f'Radar — Weighted Top {RADAR_TOP_N}'),
        (21, 'Heatmap — Weighted Similarity'),
        (22, 'Clustered Heatmap — Weighted Similarity'),
        (23, 'Similarity vs Diesel'),
        (24, 'Similarity vs Kerosene'),
        (25, 'Similarity vs E20 Petrol'),
    ]),
    ('PCA', [
        (26, 'PCA Scores — PC1 vs PC2'),
        (27, 'PCA Loadings — PC1 vs PC2'),
        (28, 'PCA Scores — PC1 vs PC3'),
        (29, 'PCA Loadings — PC1 vs PC3'),
        (30, 'PCA Scores — PC2 vs PC3'),
        (31, 'PCA Loadings — PC2 vs PC3'),
        (32, 'PCA Scree'),
    ]),
]

EXIT_OPTION = (33, 'Exit')

def print_menu():
    print('\n' + '=' * 58)
    print('  1H NMR Interactive Visualiser')
    print('=' * 58)
    for group_name, items in MENU_GROUPS:
        print(f'\n  {group_name}')
        print('  ' + '-' * (len(group_name) + 2))
        for num, label in items:
            print(f'  {num:>3}.  {label}')
    print(f'\n  {EXIT_OPTION[0]:>3}.  {EXIT_OPTION[1]}')
    print('=' * 58)

def show_chart(fig, title):
    fig.show()
    save = input(f'\nSave "{title}" as HTML? (y/n): ').strip().lower()
    if save == 'y':
        folder = pick_save_folder()
        if folder:
            fname = title.replace(' ', '_').replace('/', '-') + '.html'
            fpath = os.path.join(folder, fname)
            fig.write_html(fpath)
            print(f'[OK] Saved: {fpath}')
        else:
            print('[!] No folder selected — not saved.')


def run_menu(results, fossil_names, ff_comparisons, pca_scores, pca_loadings, explained):
    for name in results:
        results[name]['_cos_dist'] = {
            f: round((1 - results[name].get('cosine',{}).get(f,0))*100, 4)
            for f in fossil_names}

    dispatch = {
        1:  lambda: chart_regional_bar(results, fossil_names),
        2:  lambda: chart_fossil_fuel_radar(results, fossil_names),
        3:  lambda: chart_fossil_fuel_heatmap(ff_comparisons, fossil_names,
                'sim_euclid',
                'Clustered Heatmap — Fossil Fuel Euclidean Similarity (%)'),
        4:  lambda: chart_fossil_fuel_heatmap(ff_comparisons, fossil_names,
                'sim_cosine',
                'Clustered Heatmap — Fossil Fuel Cosine Similarity (%)'),
        5:  lambda: chart_fossil_fuel_heatmap(ff_comparisons, fossil_names,
                'sim_weighted',
                'Clustered Heatmap — Fossil Fuel Weighted Similarity (%)'),
        6:  lambda: chart_radar(results, fossil_names,
                get_top_n(results, fossil_names, 'sim_euclid', fossil_names[0]),
                'Euclidean', 'sim_euclid'),
        7:  lambda: chart_heatmap(results, fossil_names, 'sim_euclid',
                'Euclidean Similarity Heatmap (%)'),
        8:  lambda: chart_heatmap(results, fossil_names, 'sim_euclid',
                'Clustered Heatmap — Euclidean Similarity (%)', clustered=True),
        9:  lambda: chart_similarity_bar(results, fossil_names,
                'sim_euclid', 'Diesel', 'Euclidean'),
        10: lambda: chart_similarity_bar(results, fossil_names,
                'sim_euclid', 'Kerosene', 'Euclidean'),
        11: lambda: chart_similarity_bar(results, fossil_names,
                'sim_euclid', 'E20 Petrol', 'Euclidean'),
        12: lambda: chart_radar(results, fossil_names,
                get_top_n(results, fossil_names, 'sim_cosine', fossil_names[0]),
                'Cosine', 'sim_cosine'),
        13: lambda: chart_heatmap(results, fossil_names, 'sim_cosine',
                'Cosine Similarity Heatmap (%)'),
        14: lambda: chart_heatmap(results, fossil_names, '_cos_dist',
                'Cosine Distance Heatmap (%, lower = more similar)', invert=True),
        15: lambda: chart_heatmap(results, fossil_names, 'sim_cosine',
                'Clustered Heatmap — Cosine Similarity (%)', clustered=True),
        16: lambda: chart_heatmap(results, fossil_names, '_cos_dist',
                'Clustered Heatmap — Cosine Distance (%)',
                invert=True, clustered=True),
        17: lambda: chart_similarity_bar(results, fossil_names,
                'sim_cosine', 'Diesel', 'Cosine'),
        18: lambda: chart_similarity_bar(results, fossil_names,
                'sim_cosine', 'Kerosene', 'Cosine'),
        19: lambda: chart_similarity_bar(results, fossil_names,
                'sim_cosine', 'E20 Petrol', 'Cosine'),
        20: lambda: chart_radar(results, fossil_names,
                get_top_n(results, fossil_names, 'sim_weighted', fossil_names[0]),
                'Weighted', 'sim_weighted'),
        21: lambda: chart_heatmap(results, fossil_names, 'sim_weighted',
                'Weighted Similarity Heatmap (%)'),
        22: lambda: chart_heatmap(results, fossil_names, 'sim_weighted',
                'Clustered Heatmap — Weighted Similarity (%)', clustered=True),
        23: lambda: chart_similarity_bar(results, fossil_names,
                'sim_weighted', 'Diesel', 'Weighted'),
        24: lambda: chart_similarity_bar(results, fossil_names,
                'sim_weighted', 'Kerosene', 'Weighted'),
        25: lambda: chart_similarity_bar(results, fossil_names,
                'sim_weighted', 'E20 Petrol', 'Weighted'),
        26: lambda: chart_pca_scores(pca_scores, explained, results,
                fossil_names, 0, 1),
        27: lambda: chart_pca_loadings(pca_loadings, explained, 0, 1),
        28: lambda: chart_pca_scores(pca_scores, explained, results,
                fossil_names, 0, 2),
        29: lambda: chart_pca_loadings(pca_loadings, explained, 0, 2),
        30: lambda: chart_pca_scores(pca_scores, explained, results,
                fossil_names, 1, 2),
        31: lambda: chart_pca_loadings(pca_loadings, explained, 1, 2),
        32: lambda: chart_pca_scree(explained),
    }

    title_map = {}
    for _, items in MENU_GROUPS:
        for num, label in items:
            title_map[num] = label
    title_map[33] = 'Exit'

    while True:
        print_menu()
        raw = input('\nEnter number: ').strip()
        if not raw.isdigit():
            print(f'[!] Please enter a number between 1 and 33.')
            continue
        choice = int(raw)

        if choice == 33:
            print('\nExiting. Goodbye!')
            break
        elif choice in dispatch:
            try:
                fig = dispatch[choice]()
                show_chart(fig, title_map.get(choice, str(choice)))
            except Exception as e:
                print(f'[ERROR] Chart {choice} failed: {e}')
                import traceback
                traceback.print_exc()
        else:
            print(f'[!] Invalid choice: {choice}. Enter 1–33.')

# ══════════════════════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════════════════════

def main():
    print('=' * 58)
    print('1H NMR Interactive Visualiser')
    print('=' * 58)

    xml_paths = pick_xml_files()
    if not xml_paths:
        print('No XML files selected. Exiting.')
        return

    xml_map = {core.strip_xml_ext(os.path.basename(p)): p
               for p in xml_paths}
    print(f'[OK] {len(xml_map)} XML files selected.')

    excel_path  = pick_excel_file()
    solvent_map = {}; ch2ch3_map = {}; chns_map = {}
    if excel_path:
        solvent_map, ch2ch3_map, chns_map = core.read_excel(excel_path)
        print(f'[OK] Excel: {len(solvent_map)} solvents.')
    else:
        print('[INFO] No Excel selected. CDCl3 assumed for all.')

    warnings, errors = core.validate_inputs(
        list(xml_map.keys()), solvent_map, ch2ch3_map, chns_map)
    for w in warnings: print(f'  ! {w}')
    for e in errors:   print(f'  x {e}')
    if errors:
        ans = input('Proceed anyway? (y/n): ').strip().lower()
        if ans != 'y': return

    print('\n[INFO] Processing...')
    results, weights, fossils = core.run_pipeline(
        xml_map, solvent_map, ch2ch3_map, chns_map)

    if not fossils:
        print(f'[ERROR] No fossil fuel XMLs: {", ".join(FOSSIL_FUELS)}')
        return

    print(f'[OK] {len(results)} specimens. Fossils: {fossils}')
    print('[INFO] Computing fossil fuel inter-comparison...')
    ff_comparisons = compute_fossil_fuel_comparison(results, fossils, weights)

    print('[INFO] Computing PCA...')
    pca_scores, pca_loadings, explained, _, _, _ = core.compute_pca(results)
    print(f'[OK] PCA: PC1={explained[0]:.1f}%, PC2={explained[1]:.1f}%')
    print(f'[OK] RADAR_TOP_N={RADAR_TOP_N} (change in nmr_core.py)')

    run_menu(results, fossils, ff_comparisons,
             pca_scores, pca_loadings, explained)

if __name__ == '__main__':
    main()
