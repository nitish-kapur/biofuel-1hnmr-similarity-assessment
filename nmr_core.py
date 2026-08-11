import os
import math
import xml.etree.ElementTree as ET
from difflib import get_close_matches
import numpy as np
import pandas as pd
from sklearn.preprocessing import StandardScaler
from sklearn.decomposition import PCA

# ══════════════════════════════════════════════════════════════════════════════
# CONFIGURATION — modify this section only
# ══════════════════════════════════════════════════════════════════════════════

BIN_RANGES = [
    ('Arom/Alkyl-Subst. Benzene (10.0–12.0 ppm)', 'Arom/Alkyl\n(10–12)',    10.0, 12.0),
    ('Heteroaromatic (8.5–10.0 ppm)',              'Heteroarom\n(8.5–10)',    8.5, 10.0),
    ('Aromatic/Phenyl (6.5–8.5 ppm)',              'Arom/Phenyl\n(6.5–8.5)', 6.5,  8.5),
    ('Olefinic/Vinyl/Anomeric (4.5–6.5 ppm)',      'Olefinic\n(4.5–6.5)',    4.5,  6.5),
    ('O-CH/Methoxy/Anomeric (3.3–4.5 ppm)',        'O-CH\n(3.3–4.5)',        3.3,  4.5),
    ('α-Carbonyl/Benzylic/Allylic (2.0–3.3 ppm)', 'α-Carbonyl\n(2.0–3.3)', 2.0,  3.3),
    ('Aliphatic CH₂/CH₃ (0.5–2.0 ppm)',           'Aliphatic\n(0.5–2.0)',   0.5,  2.0),
    ('Terminal/Sub-0.5 ppm (−0.1–0.5 ppm)',        'Terminal\n(<0.5)',       -0.1,  0.5),
]

BIN_KEYS = [
    'Arom_Alkyl', 'Heteroarom', 'Arom_Phenyl', 'Olefinic',
    'O_CH', 'Alpha_C', 'Aliphatic', 'Terminal'
]

BIN_SHORT_LABELS = [
    'Arom/Alkyl', 'Heteroarom', 'Arom/Phenyl', 'Olefinic',
    'O-CH', 'α-Carbonyl', 'Aliphatic', 'Terminal'
]

FOSSIL_FUELS = ['Diesel', 'Kerosene', 'E20 Petrol']

SOLVENT_WINDOWS = {
    'CDCl3':   [(7.20, 7.30)],
    'DMSO-d6': [(2.45, 2.55)],
    'DMSO':    [(2.45, 2.55)],   # Alias
}

# ── DMSO residual water peak exclusion ───────────────────────────────────────
# Residual water (HOD) in DMSO-d6 appears at ~3.33 ppm (broad).
# This is a solvent artefact, not a sample peak. Excluded for all DMSO-d6
# specimens. Window: 3.28-3.38 ppm.
DMSO_WATER_WINDOW = (3.28, 3.38)

# ── CDCl3 residual water peak exclusion (OPTIONAL) ───────────────────────────
# Water in CDCl3 appears at ~1.56 ppm in wet samples.
# Commented out by default — uncomment as per requirement
# CDCL3_WATER_WINDOW = (1.50, 1.62)

TMS_WINDOW = (-0.05, 0.05)

RADAR_TOP_N = 5

FONT_TITLE      = 20
FONT_AXIS_LABEL = 18
FONT_TICK_NAMES = 16
FONT_TICK_VALS  = 14
FONT_VALUE_LABEL= 13
FONT_LEGEND     = 14
FONT_LEGEND_TTL = 15

FONT_BAR_NAMES  = 11

FOSSIL_COLOURS = {
    'Diesel':     '#1F3864',
    'Kerosene':   '#C00000',
    'E20 Petrol': '#ED7D31',
}

#      Study-specific Specimen-category colouring (READ BEFORE REUSE)

# The heatmap and dashboard colouring below recognises specimens by matching
# substrings in their NAMES.This works ONLY because the dataset this toolkit
# was built for a naming convention where "-- D WIN" / "-- WL" mark
# fluid-state/densification behaviour. If your specimens use a different naming
# scheme (or none), these rules will simply fail to match anything and every
# specimen will fall through to DEFAULT_CATEGORY_COLOUR — it will not crash, but the
# categories will not be visually distinguished.

# To adapt this to a new dataset, either:
# (a) edit SPECIMEN_CATEGORY_RULES below to match your own naming convention, or
# (b) set ENABLE_CATEGORY_COLOURING = False to disable this feature entirely and
# fall back to a single default colour for every non-reference specimen.

# Reference-fuel colouring (FOSSIL_COLOURS, above) is unaffected either way
# and is driven entirely by FOSSIL_FUELS, not by name-matching.

ENABLE_CATEGORY_COLOURING = True

DEFAULT_CATEGORY_COLOUR = '#4227F5'

SPECIMEN_CATEGORY_RULES = [
    # (Substring to match in specimen name, colour)
    # Checked in order; first match wins. Add/remove/edit rules freely.
    (' -- D WIN', '#E8B809'),
    (' -- WL', '#07CA24'),
    (('C.25', 'R.25', 'W.25', 'P.25 -- WL'), '#F52787'),
]

def get_category_colour(name, fossil_names=None):
    fossil_names = fossil_names if fossil_names is not None else FOSSIL_FUELS
    if name in fossil_names:
        return FOSSIL_COLOURS.get(name, DEFAULT_CATEGORY_COLOUR)

    if ENABLE_CATEGORY_COLOURING:
        for pattern, colour in SPECIMEN_CATEGORY_RULES:
            if isinstance(pattern, str):
                if pattern in name:
                    return colour
            else:
                if any(s in name for s in pattern):
                    return colour

    return DEFAULT_CATEGORY_COLOUR

CHART_COLOURS = [
    '#2E75B6', '#A9D18E', '#FF0000', '#7030A0', '#00B0F0',
    '#92D050', '#FFC000', '#FF00FF', '#00B050', '#4472C4',
    '#70AD47', '#9E480E', '#636363', '#997300', '#264478',
    '#43682B', '#7F7F7F', '#F4B942', '#D62728', '#17BECF',
    '#BCBD22', '#E377C2',
]

COLOUR_FOSSIL  = '1F3864'
COLOUR_HEADER  = '2E5E8E'
COLOUR_ALT     = 'EEF4FB'
COLOUR_WHITE   = 'FFFFFF'
COLOUR_TEXT    = '1A1A1A'
COLOUR_MUTED   = '555555'
COLOUR_ACCENT  = '2E5E8E'
COLOUR_SECTION = {
    'Euclidean': 'D6E4F0',
    'Cosine':    'D5E8D4',
    'Weighted':  'FFF2CC',
}

# ══════════════════════════════════════════════════════════════════════════════
# PEAK EXCLUSION
# ══════════════════════════════════════════════════════════════════════════════

def is_excluded(ppm, solvent):
    for lo, hi in SOLVENT_WINDOWS.get(solvent, []):
        if lo <= ppm <= hi:
            return True

    if solvent in ('DMSO-d6', 'DMSO'):
        if DMSO_WATER_WINDOW[0] <= ppm <= DMSO_WATER_WINDOW[1]:
            return True

    # CDCl3 residual water peak (~1.56 ppm) — OPTIONAL
    # Uncomment the block below if your CDCl3 specimens show a water peak.
    # if solvent == 'CDCl3':
    #     if CDCL3_WATER_WINDOW[0] <= ppm <= CDCL3_WATER_WINDOW[1]:
    #         return True

    if TMS_WINDOW[0] <= ppm <= TMS_WINDOW[1]:
        return True

    return False

# ══════════════════════════════════════════════════════════════════════════════
# XML PARSER & REGIONALISER
# ══════════════════════════════════════════════════════════════════════════════

def parse_and_regionalise(xml_path, solvent):
    tree  = ET.parse(xml_path)
    root  = tree.getroot()
    peaks = []

    for peak in root.iter('Peak1D'):
        ppm       = float(peak.attrib['F1'])
        intensity = float(peak.attrib['intensity'])
        if not is_excluded(ppm, solvent):
            peaks.append((ppm, intensity))

    total  = sum(i for _, i in peaks)
    result = {}

    for key, (_, _, lo, hi) in zip(BIN_KEYS, BIN_RANGES):
        region_sum   = sum(i for p, i in peaks if lo <= p <= hi)
        result[key]  = round(region_sum / total * 100, 4) if total > 0 else 0.0

    # Total aromatic = bins 1 + 2 + 3
    result['Total_Arom'] = round(
        result['Arom_Alkyl'] + result['Heteroarom'] + result['Arom_Phenyl'], 4)
    result['n_peaks']    = len(peaks)
    result['raw_peaks']  = peaks

    return result

# ══════════════════════════════════════════════════════════════════════════════
# EXCEL READER
# ══════════════════════════════════════════════════════════════════════════════

def read_excel(excel_path):
    xl = pd.read_excel(excel_path, sheet_name=None)

    def clean_df(df):
        df.columns = [str(c).strip() for c in df.columns]
        for col in df.columns:
            df[col] = df[col].apply(
                lambda x: x.strip() if isinstance(x, str) else x)
        return df

    xl = {k.strip(): clean_df(v) for k, v in xl.items()}

    solvent_map = {}
    if 'Solvent' in xl:
        df = xl['Solvent']
        spec_col = next((c for c in df.columns
                         if 'spec' in c.lower() or 'sample' in c.lower()), None)
        sol_col  = next((c for c in df.columns
                         if 'solv' in c.lower()), None)
        if spec_col and sol_col:
            solvent_map = dict(zip(df[spec_col], df[sol_col]))
    else:
        print('[WARNING] "Solvent" sheet not found. CDCl3 assumed for all.')

    ch2ch3_map = {}
    if 'CH2CH3' in xl:
        df = xl['CH2CH3']
        spec_col  = next((c for c in df.columns
                          if 'spec' in c.lower() or 'sample' in c.lower()), None)
        ratio_col = next((c for c in df.columns
                          if 'ch' in c.lower() and
                          any(x in c for x in ['2', '₂', '/', '3', '₃'])), None)
        if spec_col and ratio_col:
            ch2ch3_map = dict(zip(df[spec_col], df[ratio_col]))

    chns_map = {}
    if 'CHNS' in xl:
        df = xl['CHNS']
        spec_col = next((c for c in df.columns
                         if 'spec' in c.lower() or 'sample' in c.lower()), None)
        if spec_col:
            for _, row in df.iterrows():
                name = str(row[spec_col]).strip()
                # Handle trailing space in 'C ' column header
                c_val = row.get('C', row.get('C ', None))
                chns_map[name] = {
                    'C': c_val,
                    'H': row.get('H', None),
                    'N': row.get('N', None),
                    'S': row.get('S', None),
                }

    return solvent_map, ch2ch3_map, chns_map

# ══════════════════════════════════════════════════════════════════════════════
# VALIDATION
# ══════════════════════════════════════════════════════════════════════════════

def validate_inputs(xml_names, solvent_map, ch2ch3_map, chns_map):
    warnings = []
    errors   = []
    all_sol  = set(solvent_map.keys())
    known_solvents = set(SOLVENT_WINDOWS.keys())

    for name in xml_names:
        if name not in all_sol:
            close = get_close_matches(name, all_sol, n=1, cutoff=0.7)
            sug   = f' Did you mean: "{close[0]}"?' if close else ''
            errors.append(f'XML "{name}" not found in Solvent sheet.{sug}')

    for name in all_sol:
        if name not in set(xml_names) and name not in FOSSIL_FUELS:
            close = get_close_matches(name, xml_names, n=1, cutoff=0.7)
            sug   = f' Closest XML: "{close[0]}".' if close else ''
            warnings.append(
                f'Solvent sheet has "{name}" but no matching XML.{sug}')

    for name, solvent in solvent_map.items():
        if solvent not in known_solvents:
            errors.append(
                f'"{name}" has unrecognised solvent "{solvent}". '
                f'Known: {", ".join(sorted(known_solvents))}')

    for name in ch2ch3_map:
        if name not in all_sol:
            warnings.append(
                f'CH2CH3 sheet has "{name}" not found in Solvent sheet.')
    for name in chns_map:
        if name not in all_sol:
            warnings.append(
                f'CHNS sheet has "{name}" not found in Solvent sheet.')

    return warnings, errors

# ══════════════════════════════════════════════════════════════════════════════
# WEIGHT DERIVATION
# ══════════════════════════════════════════════════════════════════════════════

def compute_weights(results, fossil_names):
    fossil_data = {f: results[f] for f in fossil_names if f in results}
    if len(fossil_data) < 2:
        # Fallback to equal weights if < 2 fossil fuels available
        print('[WARNING] Fewer than 2 fossil fuels found. Using equal weights.')
        w = 1.0 / len(BIN_KEYS)
        return {k: w for k in BIN_KEYS}

    variances = {}
    for key in BIN_KEYS:
        vals          = [fossil_data[f][key] for f in fossil_data]
        variances[key] = float(np.var(vals))   # population variance

    total_var = sum(variances.values())

    if total_var == 0:
        # All bins identical across fossils — use equal weights
        w = 1.0 / len(BIN_KEYS)
        return {k: w for k in BIN_KEYS}

    weights = {k: variances[k] / total_var for k in BIN_KEYS}

    print('\n[INFO] Weights derived from fossil fuel variance:')
    for k, w in sorted(weights.items(), key=lambda x: -x[1]):
        print(f'  {k:15s}: {w:.4f} ({w*100:.2f}%)  '
              f'[variance={variances[k]:.4f}]')

    return weights

# ══════════════════════════════════════════════════════════════════════════════
# SIMILARITY CALCULATIONS
# ══════════════════════════════════════════════════════════════════════════════

def normalise_feature(value, min_val, max_val):
    if max_val == min_val:
        return 0.0
    return (value - min_val) / (max_val - min_val)


def compute_similarities(results, fossil_names, weights):
    all_names = list(results.keys())

    # Feature ranges for min-max normalisation (Euclidean and Weighted)
    feature_ranges = {}
    for key in BIN_KEYS:
        vals              = [results[n][key] for n in all_names]
        feature_ranges[key] = (min(vals), max(vals))

    max_euclid   = math.sqrt(len(BIN_KEYS))
    max_weighted = math.sqrt(sum(weights[k] for k in BIN_KEYS))

    for name in all_names:
        spec = results[name]
        spec['euclid']   = {}
        spec['cosine']   = {}
        spec['weighted'] = {}
        spec['sim_euclid']   = {}
        spec['sim_cosine']   = {}
        spec['sim_weighted'] = {}
        spec['deviations']   = {}

        for fossil in fossil_names:
            if fossil not in results:
                continue
            ref = results[fossil]

            sq_e = 0.0
            for key in BIN_KEYS:
                lo, hi = feature_ranges[key]
                sn     = normalise_feature(spec[key], lo, hi)
                rn     = normalise_feature(ref[key],  lo, hi)
                sq_e  += (sn - rn) ** 2
            ed = math.sqrt(sq_e)
            spec['euclid'][fossil]     = round(ed, 6)
            spec['sim_euclid'][fossil] = round(
                max(0.0, 100.0 * (1.0 - ed / max_euclid)), 2)

            s_vec = np.array([spec[k] for k in BIN_KEYS], dtype=float)
            r_vec = np.array([ref[k]  for k in BIN_KEYS], dtype=float)
            dot   = float(np.dot(s_vec, r_vec))
            norm  = float(np.linalg.norm(s_vec) * np.linalg.norm(r_vec))
            cos   = dot / norm if norm > 0 else 0.0
            cos   = max(0.0, min(1.0, cos))   # clip to [0,1]
            spec['cosine'][fossil]     = round(cos, 6)
            spec['sim_cosine'][fossil] = round(cos * 100.0, 2)

            sq_w = 0.0
            for key in BIN_KEYS:
                lo, hi = feature_ranges[key]
                sn     = normalise_feature(spec[key], lo, hi)
                rn     = normalise_feature(ref[key],  lo, hi)
                sq_w  += weights[key] * (sn - rn) ** 2
            wd = math.sqrt(sq_w)
            spec['weighted'][fossil]     = round(wd, 6)
            spec['sim_weighted'][fossil] = round(
                max(0.0, 100.0 * (1.0 - wd / max_weighted)), 2)

            spec['deviations'][fossil] = {
                key: round(spec[key] - ref[key], 4) for key in BIN_KEYS}

        valid = [f for f in fossil_names if f in results]
        if valid:
            spec['best_euclid']   = max(valid,
                key=lambda f: spec['sim_euclid'].get(f, -1))
            spec['best_cosine']   = max(valid,
                key=lambda f: spec['sim_cosine'].get(f, -1))
            spec['best_weighted'] = max(valid,
                key=lambda f: spec['sim_weighted'].get(f, -1))
        else:
            spec['best_euclid']   = 'N/A'
            spec['best_cosine']   = 'N/A'
            spec['best_weighted'] = 'N/A'

        spec['_max_euclid']   = round(max_euclid,   6)
        spec['_max_weighted'] = round(max_weighted, 6)

    return results

def rank_specimens(results, fossil_names, sim_key, fossil):
    bio_oils = [n for n in results if n not in fossil_names]
    ranked   = sorted(bio_oils,
                      key=lambda n: results[n].get(sim_key, {}).get(fossil, 0),
                      reverse=True)
    return fossil_names + ranked

def get_top_n(results, fossil_names, sim_key, fossil, n=None):
    if n is None:
        n = RADAR_TOP_N
    bio_oils = [name for name in results if name not in fossil_names]
    ranked   = sorted(bio_oils,
                      key=lambda name: results[name].get(sim_key, {}).get(fossil, 0),
                      reverse=True)
    return ranked[:n]

def get_top5(results, fossil_names, sim_key, fossil):
    return get_top_n(results, fossil_names, sim_key, fossil, n=5)

# ══════════════════════════════════════════════════════════════════════════════
# PCA
# ══════════════════════════════════════════════════════════════════════════════

def compute_pca(results, n_components=None):
    names   = list(results.keys())
    X       = np.array([[results[n][k] for k in BIN_KEYS] for n in names])

    scaler  = StandardScaler()
    X_scaled = scaler.fit_transform(X)

    n_comp  = n_components or min(len(names), len(BIN_KEYS))
    pca     = PCA(n_components=n_comp)
    scores  = pca.fit_transform(X_scaled)

    pc_labels    = [f'PC{i+1}' for i in range(n_comp)]
    pca_scores   = pd.DataFrame(scores,   index=names,    columns=pc_labels)
    pca_loadings = pd.DataFrame(pca.components_.T,
                                index=BIN_SHORT_LABELS, columns=pc_labels)
    explained    = pca.explained_variance_ratio_ * 100

    return pca_scores, pca_loadings, explained, scaler, pca, names

# ══════════════════════════════════════════════════════════════════════════════
# FULL PIPELINE (used by both scripts)
# ══════════════════════════════════════════════════════════════════════════════

def run_pipeline(xml_map, solvent_map, ch2ch3_map, chns_map, verbose=True):
    results = {}

    for name, path in xml_map.items():
        solvent = solvent_map.get(name, 'CDCl3')
        try:
            r = parse_and_regionalise(path, solvent)
        except Exception as e:
            print(f'[ERROR] Could not parse "{name}": {e}')
            continue

        r['name']    = name
        r['solvent'] = solvent

        r['ch2ch3'] = ch2ch3_map.get(name, None)
        chns = chns_map.get(name, None)
        if chns:
            r['C'] = chns.get('C', chns.get('C ', None))
            r['H'] = chns.get('H', None)
            r['N'] = chns.get('N', None)
            r['S'] = chns.get('S', None)
        else:
            r['C'] = r['H'] = r['N'] = r['S'] = None

        results[name] = r

        if verbose:
            print(f'  [OK] {name} ({solvent}): '
                  f'Aliph={r["Aliphatic"]:.2f}%  '
                  f'Arom={r["Total_Arom"]:.2f}%  '
                  f'O-CH={r["O_CH"]:.2f}%')

    fossils = [f for f in FOSSIL_FUELS if f in results]
    if not fossils:
        print('[ERROR] No fossil fuel XML files found in selection.')
        return results, {}, []

    weights = compute_weights(results, fossils)

    results = compute_similarities(results, fossils, weights)

    return results, weights, fossils

# ══════════════════════════════════════════════════════════════════════════════
# FOSSIL FUEL INTER-COMPARISON
# ══════════════════════════════════════════════════════════════════════════════

def compute_fossil_comparison(results, fossil_names):
    fossil_comp = {}
    for fa in fossil_names:
        fossil_comp[fa] = {}
        for fb in fossil_names:
            if fa not in results or fb not in results:
                continue

            fossil_comp[fa][fb] = {
                'sim_euclid':   results[fa].get('sim_euclid',  {}).get(fb, 0.0),
                'sim_cosine':   results[fa].get('sim_cosine',  {}).get(fb, 0.0),
                'sim_weighted': results[fa].get('sim_weighted',{}).get(fb, 0.0),
                'euclid':       results[fa].get('euclid',      {}).get(fb, 0.0),
                'cosine':       results[fa].get('cosine',      {}).get(fb, 0.0),
                'weighted':     results[fa].get('weighted',    {}).get(fb, 0.0),
                'deviations':   results[fa].get('deviations',  {}).get(fb, {}),
            }
    return fossil_comp

# ══════════════════════════════════════════════════════════════════════════════
# UTILITY
# ══════════════════════════════════════════════════════════════════════════════

def fmt(val, decimals=2, suffix=''):
    if val is None or (isinstance(val, float) and math.isnan(val)):
        return 'N/A'
    try:
        return f'{float(val):.{decimals}f}{suffix}'
    except (TypeError, ValueError):
        return 'N/A'

def fmt_dev(val):
    if val is None:
        return 'N/A'
    try:
        sign = '+' if float(val) >= 0 else ''
        return f'{sign}{float(val):.2f}'
    except (TypeError, ValueError):
        return 'N/A'

def strip_xml_ext(filename):
    if filename.lower().endswith('.xml'):
        return filename[:-4].strip()
    return filename.strip()


# ══════════════════════════════════════════════════════════════════════════════
# FOSSIL FUEL INTER-COMPARISON
# ══════════════════════════════════════════════════════════════════════════════

def compute_fossil_fuel_comparison(results, fossil_names, weights):
    from itertools import combinations
    import math as _math

    all_names = list(results.keys())
    feature_ranges = {}
    for key in BIN_KEYS:
        vals = [results[n][key] for n in all_names]
        feature_ranges[key] = (min(vals), max(vals))

    max_euclid   = _math.sqrt(len(BIN_KEYS))
    max_weighted = _math.sqrt(sum(weights[k] for k in BIN_KEYS))

    comparisons = {}
    for fa, fb in combinations(fossil_names, 2):
        if fa not in results or fb not in results:
            continue
        ra = results[fa]
        rb = results[fb]

        sq_e = 0.0
        sq_w = 0.0
        import numpy as _np
        s_vec = _np.array([ra[k] for k in BIN_KEYS], dtype=float)
        r_vec = _np.array([rb[k] for k in BIN_KEYS], dtype=float)

        for key in BIN_KEYS:
            lo, hi = feature_ranges[key]
            sn = (ra[key] - lo) / (hi - lo) if hi != lo else 0.0
            rn = (rb[key] - lo) / (hi - lo) if hi != lo else 0.0
            sq_e += (sn - rn) ** 2
            sq_w += weights[key] * (sn - rn) ** 2

        ed = _math.sqrt(sq_e)
        wd = _math.sqrt(sq_w)

        dot  = float(_np.dot(s_vec, r_vec))
        norm = float(_np.linalg.norm(s_vec) * _np.linalg.norm(r_vec))
        cos  = max(0.0, min(1.0, dot / norm if norm > 0 else 0.0))

        comparisons[(fa, fb)] = {
            'euclid':   round(ed, 6),
            'cosine':   round(cos, 6),
            'weighted': round(wd, 6),
            'sim_euclid':   round(max(0.0, 100*(1 - ed/max_euclid)), 2),
            'sim_cosine':   round(cos * 100, 2),
            'sim_weighted': round(max(0.0, 100*(1 - wd/max_weighted)), 2),
            'deviations': {k: round(ra[k] - rb[k], 4) for k in BIN_KEYS},
        }

        comparisons[(fb, fa)] = {
            'euclid':   round(ed, 6),
            'cosine':   round(cos, 6),
            'weighted': round(wd, 6),
            'sim_euclid':   round(max(0.0, 100*(1 - ed/max_euclid)), 2),
            'sim_cosine':   round(cos * 100, 2),
            'sim_weighted': round(max(0.0, 100*(1 - wd/max_weighted)), 2),
            'deviations': {k: round(rb[k] - ra[k], 4) for k in BIN_KEYS},
        }

    for f in fossil_names:
        comparisons[(f, f)] = {
            'sim_euclid': 100.0, 'sim_cosine': 100.0, 'sim_weighted': 100.0,
            'euclid': 0.0, 'cosine': 1.0, 'weighted': 0.0,
            'deviations': {k: 0.0 for k in BIN_KEYS},
        }

    return comparisons
