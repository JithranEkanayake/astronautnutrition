from __future__ import annotations

import argparse
import ast
import csv
import math
import os
import tempfile
from collections import Counter
from contextlib import contextmanager
from dataclasses import dataclass
from functools import lru_cache
from numbers import Real
from pathlib import Path
from typing import Dict, Tuple

try:
    import numpy as np
    import pandas as pd
    import openpyxl
except ImportError as exc:
    raise SystemExit(f"Missing dependency: {exc.name}. Install numpy, pandas and openpyxl for the Python interpreter running this file.") from exc

# Settings

MENU_CSV = Path('Revised_Menus/Uncapped/uncapped_10000g_female_menus_macro_energy_5N_avg_abs_pct_diff_lt25.csv')
DEFAULT_REVIEW_ROOT = Path(__file__).resolve().parents[1]
PROFILE = 'female'
DEFAULT_CREW_SIZE = 6
DEFAULT_DAILY_CREW_PHB_DEMAND_G = 200.0
DEFAULT_CHUNK_ROWS = 10000
DEFAULT_OUTPUT_VERSION = 'v11'

NUTRIENT_KEYS = ('carbohydrate_g', 'protein_g', 'fat_g', 'fiber_g', 'energy_kcal', 'calcium_mg', 'iron_mg', 'potassium_mg', 'zinc_mg')
MACRO_INDICES = (0, 1, 2, 3, 4)
MICRO_INDICES = (5, 6, 7, 8)
GRAMS_PER_KILOGRAM = 1000
LITRES_PER_CUBIC_METRE = 1000
PERCENTAGE_SCALE = 100

def configure(args):
    global PROFILE, CREW_PROFILE, CREW_SIZE, DAILY_CREW_PHB_DEMAND_G
    global DAILY_PERSON_PHB_DEMAND_G, CHUNK_ROWS, EXPECTED_ROWS, VERSION
    global REVIEW_ROOT, CALCULATION_ROOT, INPUT_CSV
    global YIELD_XLSX, METHANE_PHB_XLSX, ESM_VALUES_XLSX, OUTPUT_DIR
    global SINGLE_CSV, SIX_CSV, ESM_CSV
    CREW_PROFILE = 'female_31_50_unsuppressed'
    CREW_SIZE = args.crew_size
    if CREW_SIZE <= 0:
        raise ValueError('Crew size must be a positive integer.')
    DAILY_CREW_PHB_DEMAND_G = (args.daily_phb_demand if args.daily_phb_demand is not None else DEFAULT_DAILY_CREW_PHB_DEMAND_G / DEFAULT_CREW_SIZE * CREW_SIZE)
    DAILY_PERSON_PHB_DEMAND_G = DAILY_CREW_PHB_DEMAND_G / CREW_SIZE
    CHUNK_ROWS, EXPECTED_ROWS, VERSION = args.chunk_rows, args.expected_rows, args.output_version
    if CREW_SIZE <= 0 or CHUNK_ROWS <= 0 or (EXPECTED_ROWS is not None and EXPECTED_ROWS <= 0):
        raise ValueError('Crew size, chunk rows and optional expected rows must be positive integers.')
    if not math.isfinite(DAILY_CREW_PHB_DEMAND_G) or DAILY_CREW_PHB_DEMAND_G <= 0:
        raise ValueError('Daily crew PHB demand must be finite and positive.')
    if not VERSION or any(not (c.isalnum() or c in '_-') for c in VERSION):
        raise ValueError('Output version may contain only letters, digits, underscores and hyphens.')
    REVIEW_ROOT = args.review_root.expanduser()
    CALCULATION_ROOT = REVIEW_ROOT / 'Loop_Closure_and_ESM'
    INPUT_CSV = (args.input_csv or REVIEW_ROOT / Path(MENU_CSV).expanduser()).expanduser()
    YIELD_XLSX = (args.yields or CALCULATION_ROOT / '04. Methane and PHB per g-VS.xlsx').expanduser()
    METHANE_PHB_XLSX = YIELD_XLSX
    ESM_VALUES_XLSX = (args.esm_values or CALCULATION_ROOT / 'ESM_Values.xlsx').expanduser()
    OUTPUT_DIR = (args.output_dir or CALCULATION_ROOT / PROFILE).expanduser()
    SINGLE_CSV = OUTPUT_DIR / f'{PROFILE}_Single_Astronaut_1d_{VERSION}.csv'
    SIX_CSV = OUTPUT_DIR / f'{PROFILE}_Crew_{CREW_SIZE}_1d_{VERSION}.csv'
    ESM_CSV = OUTPUT_DIR / f'{PROFILE}_Crew_{CREW_SIZE}_1d_ESM_LC_{VERSION}.csv'


# Crop and column definitions
CROP_CODES = ('M', 'P', 'R', 'D', 'S', 'W', 'Pe', 'Sw', 'St', 'Sn', 'Re', 'Wh', 'Pp', 'C', 'T', 'Ra', 'Ch', 'O', 'G', 'Ce', 'Sp', 'Ca', 'L')
CROP_NAMES = ('Mushroom', 'Peanut', 'Rice', 'DryBean', 'Soybean', 'Wheat', 'Pea', 'SweetPotato', 'Strawberry', 'SnapBean', 'RedBeet', 'WhitePotato', 'Pepper', 'Carrot', 'Tomato', 'Radish', 'Chard', 'Onion', 'GreenOnion', 'Celery', 'Spinach', 'Cabbage', 'Lettuce')
WORKBOOK_NAMES = ('Mushrooms', 'Peanuts', 'Rice', 'Dry Beans', 'Soybeans', 'Wheat', 'Peas', 'Sweet Potatoes', 'Strawberries', 'Snap Beans', 'Red Beets', 'White Potatoes', 'Peppers', 'Carrots', 'Tomatoes', 'Radishes', 'Chard', 'Onions', 'Green Onions', 'Celery', 'Spinach', 'Cabbages', 'Lettuce')
CROP_FULL = dict(zip(CROP_CODES, WORKBOOK_NAMES))
CROP_INDEX = {code: index for index, code in enumerate(CROP_CODES)}
MASS_COLUMNS = [name + '_g' for name in CROP_NAMES]
TOTAL_COLUMNS = ['total_' + key for key in NUTRIENT_KEYS]
PERCENT_COLUMNS = ['abs_pct_diff_' + key for key in NUTRIENT_KEYS]
OVERALL = 'avg_overall_9N_abs_pct_diff'
MACRO = 'avg_macro_energy_5N_abs_pct_diff'
MICRO = 'avg_micronutrients_4N_abs_pct_diff'
RATIO = 'esm_per_loop_closure_kg/%'
NOTEBOOK_COLUMNS = ['crew_profile', 'crop_combination', 'crop_counter', 'total_food_g', *MASS_COLUMNS, *TOTAL_COLUMNS, *PERCENT_COLUMNS, OVERALL, MACRO, MICRO]
COMPONENTS = ('mass', 'vol', 'pow', 'therm', 'ct')

def parse_counter(value):
    if isinstance(value, dict):
        parsed = value
    else:
        if not isinstance(value, str):
            raise ValueError('Missing or non-text crop counter.')
        text = value.strip()
        if text == 'Counter()':
            return Counter()
        if text.startswith('Counter(') and text.endswith(')'):
            text = text[8:-1]
        tree = ast.parse(text, mode='eval').body
        if not isinstance(tree, ast.Dict):
            raise ValueError('Crop counter must contain a dictionary.')
        keys = [ast.literal_eval(key) for key in tree.keys]
        if len(keys) != len(set(keys)):
            raise ValueError('Duplicate crop counter keys.')
        parsed = ast.literal_eval(tree)
    output = Counter()
    for code, mass in parsed.items():
        if code not in CROP_CODES or isinstance(mass, bool) or (not isinstance(mass, (int, float))):
            raise ValueError(f'Invalid crop mass entry: {code!r}.')
        if not np.isfinite(mass) or mass < 0:
            raise ValueError(f'Missing, nonfinite, or negative crop mass for {code}.')
        output[code] = mass
    return output

def require_columns(frame, columns, path):
    missing = sorted(set(columns) - set(frame.columns))
    if missing or not frame.columns.is_unique:
        raise ValueError(f'{path}: missing columns {missing} or duplicate column names.')

def require_finite(frame, columns, path, nonnegative=False):
    values = frame[list(columns)].apply(pd.to_numeric, errors='raise').to_numpy(float)
    if not np.isfinite(values).all() or (nonnegative and (values < 0).any()):
        raise ValueError(f'{path}: missing, nonfinite, or invalid numeric data.')
    return values

def validate_menu_chunk(frame, path, verify_counter=False):
    require_columns(frame, NOTEBOOK_COLUMNS, path)
    if 'daily_phb_demand_g' in frame:
        require_columns(frame, ['crew_size'], path)
        require_finite(frame, ['crew_size', 'daily_phb_demand_g'], path, True)
        if not frame['crew_size'].eq(CREW_SIZE).all() or not np.allclose(frame['daily_phb_demand_g'], DAILY_CREW_PHB_DEMAND_G, rtol=1e-12, atol=0):
            raise ValueError(f'{path}: results use different crew size or PHB demand settings. Rerun this calculator and then sorting with matching crew and PHB-demand settings.')
    for col in ('crew_profile', 'crop_combination', 'crop_counter'):
        if frame[col].isna().any() or not frame[col].map(lambda value: isinstance(value, str) and bool(value.strip())).all():
            raise ValueError(f'{path}: missing {col}.')
    if not frame['crew_profile'].eq(CREW_PROFILE).all():
        raise ValueError(f'{path}: incorrect male/female profile.')
    masses = require_finite(frame, MASS_COLUMNS, path, True)
    food = require_finite(frame, ['total_food_g'], path, True).ravel()
    if not np.equal(masses, np.floor(masses)).all() or not np.array_equal(masses.sum(axis=1), food):
        raise ValueError(f'{path}: whole-gram crop columns do not reconcile to total_food_g.')
    if verify_counter:
        for row, value in enumerate(frame['crop_counter']):
            counter = parse_counter(value)
            if sum(counter.values()) != food[row] or any((mass != masses[row, CROP_INDEX[code]] for code, mass in counter.items())):
                raise ValueError(f'{path}: crop counter disagrees with the crop-mass columns at CSV row {frame.index[row] + 2}.')
    require_finite(frame, TOTAL_COLUMNS, path, True)
    differences = require_finite(frame, PERCENT_COLUMNS, path, True)
    observed = require_finite(frame, [OVERALL, MACRO, MICRO], path, True)
    expected = np.column_stack((differences.mean(axis=1), differences[:, MACRO_INDICES].mean(axis=1), differences[:, MICRO_INDICES].mean(axis=1)))
    if not np.allclose(observed, expected, rtol=1e-09, atol=1e-07):
        raise ValueError(f'{path}: stored mean nutrient differences do not reconcile to the nutrient percentage columns.')
    return masses

# Reference workbooks
@lru_cache(maxsize=None)
def read_workbook(path):
    path = Path(path)
    if not path.is_file():
        raise FileNotFoundError(path)
    return openpyxl.load_workbook(path, data_only=True, read_only=True)

def numeric_cell(path, sheet_name, address, positive=False):
    book = read_workbook(str(path))
    if sheet_name not in book:
        raise ValueError(f'{path}: missing original worksheet {sheet_name!r}.')
    value = book[sheet_name][address].value
    if isinstance(value, bool) or not isinstance(value, Real) or (not math.isfinite(value)) or (value < 0) or (positive and value == 0):
        raise ValueError(f'{path}, {sheet_name}!{address}: required numeric value is missing or invalid. Formula cells must contain saved numeric results.')
    return float(value)

def numeric_cells(path, sheet_name, addresses):
    return tuple((numeric_cell(path, sheet_name, address) for address in addresses))

def crop_stream_cells(path, columns):
    book = read_workbook(str(path))
    if 'Sheet1' not in book:
        raise ValueError(f'{path}: missing original worksheet Sheet1.')
    sheet = book['Sheet1']
    headers = {'A': 'BVAD Crop', 'B': 'Crop Waste Stream', 'K': 'Daily Mass of Waste VS per 1 g of Edible Crop (g)', 'N': 'Daily CMY (g-CH4/g-VS per Gram of Menu)', 'O': 'Daily PHB (g-PHB) per Gram of Menu'}
    for column in ('A', 'B', *columns):
        observed = str(sheet[f'{column}1'].value).strip()
        if observed != headers[column]:
            raise ValueError(f'{path}, Sheet1!{column}1: expected header {headers[column]!r}, found {observed!r}.')
    indices = [openpyxl.utils.column_index_from_string(column) - 1 for column in columns]
    seen = set()
    result = []
    for row_number, row in enumerate(sheet.iter_rows(min_row=2, max_col=max(indices) + 1, values_only=True), 2):
        values = [row[0], row[1], *(row[index] for index in indices)]
        if all((value is None for value in values)):
            continue
        if any((value is None for value in values)):
            raise ValueError(f'{path}, Sheet1 row {row_number}: incomplete crop/waste-stream data.')
        crop, stream = (str(value).replace('\xa0', ' ').strip() for value in values[:2])
        if not crop or not stream or (crop, stream) in seen:
            raise ValueError(f'{path}, Sheet1 row {row_number}: missing or duplicate crop/waste-stream key.')
        numeric = values[2:]
        if any((isinstance(value, bool) or not isinstance(value, Real) or (not math.isfinite(value)) or (value < 0) for value in numeric)):
            raise ValueError(f'{path}, Sheet1 row {row_number}: invalid numeric value in columns {columns}.')
        seen.add((crop, stream))
        result.append((crop, stream, *(float(value) for value in numeric)))
    if not result:
        raise ValueError(f'{path}, Sheet1: no crop/waste-stream data.')
    return result

# Methane and PHB production
@dataclass(frozen=True)
class WasteRow:
    crop: str
    stream: str
    cmy_g_per_gmenu: float
    phb_g_per_gmenu: float

def load_yields():
    lut = {}
    for crop, stream, methane, phb in crop_stream_cells(YIELD_XLSX, ('N', 'O')):
        lut.setdefault(crop, []).append(WasteRow(crop, stream, methane, phb))
    missing = set(WORKBOOK_NAMES) - set(lut)
    if missing:
        raise ValueError(f'Missing yield crops: {sorted(missing)}')
    return lut

def production_arrays(masses, lut):
    streams = sorted({row.stream for rows in lut.values() for row in rows})
    results = {f'{kind}_{stream}_g': np.zeros(len(masses)) for stream in streams for kind in ('methane', 'phb')}
    for crop_index, crop in enumerate(WORKBOOK_NAMES):
        for row in lut[crop]:
            results[f'methane_{row.stream}_g'] += masses[:, crop_index] * row.cmy_g_per_gmenu
            results[f'phb_{row.stream}_g'] += masses[:, crop_index] * row.phb_g_per_gmenu
    results['total_daily_methane_g'] = sum((results[f'methane_{stream}_g'] for stream in streams))
    results['total_daily_phb_g'] = sum((results[f'phb_{stream}_g'] for stream in streams))
    return results

# ESM and loop closure
CROP_SYMBOLS = CROP_FULL

@dataclass(frozen=True)
class CultivationConsts:
    productivity: Dict[str, float]
    res: Tuple[float, float, float, float, float]
    eq: Tuple[float, float, float, float, float]

@dataclass(frozen=True)
class AD_Consts:
    waste_vs_per_g: Dict[Tuple[str, str], float]
    organic_load: float
    hrt: float
    reactor_vol_m3: float
    res: Tuple[float, float, float, float, float]
    eq: Tuple[float, float, float, float, float]

@dataclass(frozen=True)
class PHB_Consts:
    bacterial_prod: float
    res: Tuple[float, float, float, float, float]
    eq: Tuple[float, float, float, float, float]

def load_cultivation() -> CultivationConsts:
    sheet = read_workbook(str(ESM_VALUES_XLSX))['Cultivation']
    productivity_map = {}
    for row in range(2, sheet.max_row + 1):
        name = sheet[f'A{row}'].value
        if name is None:
            continue
        name = str(name).replace('\xa0', ' ').strip()
        if name in productivity_map:
            raise ValueError(f'{ESM_VALUES_XLSX}, Cultivation!A{row}: duplicate crop {name!r}.')
        productivity_map[name] = numeric_cell(ESM_VALUES_XLSX, 'Cultivation', f'B{row}', positive=True)
    resource = numeric_cells(ESM_VALUES_XLSX, 'Cultivation', ('D2', 'E2', 'F2', 'G2', 'H2'))
    equivalencies = numeric_cells(ESM_VALUES_XLSX, 'Cultivation', ('J2', 'K2', 'L2', 'M2', 'N2'))
    return CultivationConsts(productivity_map, resource, equivalencies)

def load_AD() -> AD_Consts:
    resource = numeric_cells(ESM_VALUES_XLSX, 'Anaerobic Digestion', ('A2', 'B2', 'C2', 'D2', 'E2'))
    equivalencies = numeric_cells(ESM_VALUES_XLSX, 'Anaerobic Digestion', ('G2', 'H2', 'I2', 'J2', 'K2'))
    organic_load = numeric_cell(ESM_VALUES_XLSX, 'Anaerobic Digestion', 'M2', positive=True)
    hrt = numeric_cell(ESM_VALUES_XLSX, 'Anaerobic Digestion', 'N2', positive=True)
    reactor_volume = numeric_cell(ESM_VALUES_XLSX, 'Anaerobic Digestion', 'O2', positive=True)
    vs_map = {(crop, stream): value for crop, stream, value in crop_stream_cells(METHANE_PHB_XLSX, ('K',))}
    return AD_Consts(vs_map, organic_load, hrt, reactor_volume, resource, equivalencies)

def load_PHB() -> PHB_Consts:
    resource = numeric_cells(ESM_VALUES_XLSX, 'PHB Synthesis', ('A2', 'B2', 'C2', 'D2', 'E2'))
    equivalencies = numeric_cells(ESM_VALUES_XLSX, 'PHB Synthesis', ('G2', 'H2', 'I2', 'J2', 'K2'))
    productivity = numeric_cell(ESM_VALUES_XLSX, 'PHB Synthesis', 'M2', positive=True)
    return PHB_Consts(productivity, resource, equivalencies)

def esm_from_resource(resource: Tuple[float, ...], eq: Tuple[float, ...]) -> Dict[str, float]:
    return {k: r * e for k, r, e in zip(COMPONENTS, resource, eq)}

def calc_cultivation(counter: Dict[str, float], c: CultivationConsts) -> Dict[str, float]:
    total_area = 0.0
    for sym, edible_mass_g in counter.items():
        crop_fullname = CROP_SYMBOLS.get(sym, '')
        if crop_fullname not in c.productivity:
            raise ValueError(f'No cultivation productivity data for crop: {sym}')
        prod_g_per_m2d = c.productivity[crop_fullname]
        total_area += edible_mass_g / prod_g_per_m2d
    area_ceil = math.ceil(total_area)
    raw_resource = tuple((r * area_ceil for r in c.res))
    esm_dict = esm_from_resource(raw_resource, c.eq)
    esm_dict['total'] = sum(esm_dict.values())
    return esm_dict

def calc_AD(counter: Dict[str, float], ad_c: AD_Consts) -> Dict[str, float]:
    total_vs = 0.0
    for sym, edible_mass_g in counter.items():
        crop_full = CROP_SYMBOLS.get(sym, '')
        for (cname, wstream), vs_per_g in ad_c.waste_vs_per_g.items():
            if cname == crop_full:
                total_vs += edible_mass_g * vs_per_g
    if total_vs <= 0:
        return {f: 0.0 for f in [*COMPONENTS, 'total']}
    flow_Ld = total_vs / ad_c.organic_load
    volume_L = flow_Ld * ad_c.hrt
    volume_m3 = volume_L / LITRES_PER_CUBIC_METRE
    n_reactors = math.ceil(volume_m3 / ad_c.reactor_vol_m3)
    raw_resource = tuple((r * n_reactors for r in ad_c.res))
    esm_dict = esm_from_resource(raw_resource, ad_c.eq)
    esm_dict['total'] = sum(esm_dict.values())
    return esm_dict

def calc_PHB(phb_daily_g: float, phb_c: PHB_Consts) -> Dict[str, float]:
    phb_kg_day = phb_daily_g / GRAMS_PER_KILOGRAM
    if phb_c.bacterial_prod <= 0:
        return {f: 0.0 for f in [*COMPONENTS, 'total']}
    n_reactors = math.ceil(phb_kg_day / phb_c.bacterial_prod)
    raw_resource = tuple((r * n_reactors for r in phb_c.res))
    esm_dict = esm_from_resource(raw_resource, phb_c.eq)
    esm_dict['total'] = sum(esm_dict.values())
    return esm_dict

def daily_phb_demand(crew_size):
    return crew_size * DAILY_PERSON_PHB_DEMAND_G
EXCLUDED_PHB_COLUMNS = {'phb_mass_esm_kg', 'phb_vol_esm_kg', 'phb_pow_esm_kg', 'phb_therm_esm_kg', 'phb_ct_esm_kg', 'phb_total_esm_kg'}
ESM_PER_LOOP_COL = 'esm_per_loop_closure_kg/%'

def add_loop_closure_columns(df: pd.DataFrame, crew_size: int) -> pd.DataFrame:
    demand_g = daily_phb_demand(crew_size)
    overall = df['cultivation_total_esm_kg'] + df['ad_total_esm_kg'] + df['phb_total_esm_kg']
    loop_pct = df['total_daily_phb_g'] / demand_g * PERCENTAGE_SCALE
    ratio = np.full(len(df), np.inf)
    np.divide(overall.to_numpy(float), loop_pct.to_numpy(float), out=ratio, where=loop_pct.to_numpy(float) > 0)
    added = {'overall_esm_kg': overall, 'loop_closure_%': loop_pct, 'daily_phb_demand_g': demand_g, ESM_PER_LOOP_COL: ratio}
    for column in df.columns:
        if column.startswith('phb_') and column.endswith('_g') and (column not in EXCLUDED_PHB_COLUMNS):
            added['loop_closure_%_' + column[4:]] = df[column] / demand_g * PERCENTAGE_SCALE
    return pd.concat((df, pd.DataFrame(added, index=df.index)), axis=1)

def validate_model_constants(cult, ad, phb):
    missing = set(WORKBOOK_NAMES) - set(cult.productivity)
    if missing:
        raise ValueError(f'Missing cultivation crops: {sorted(missing)}')
    for crop in WORKBOOK_NAMES:
        if not np.isfinite(cult.productivity[crop]) or cult.productivity[crop] <= 0:
            raise ValueError(f'Invalid cultivation productivity for {crop}.')
    for obj in (cult, ad, phb):
        if not np.isfinite([*obj.res, *obj.eq]).all() or (np.array([*obj.res, *obj.eq]) < 0).any():
            raise ValueError('Missing or invalid ESM resource/equivalency constants.')
    if not np.isfinite(phb.bacterial_prod) or phb.bacterial_prod <= 0:
        raise ValueError('PHB productivity must be finite and positive.')
    for crop in WORKBOOK_NAMES:
        values = [value for (name, stream), value in ad.waste_vs_per_g.items() if name == crop]
        if not values or not np.isfinite(values).all() or (np.array(values) < 0).any():
            raise ValueError(f'Missing or invalid waste VS values for {crop}.')

def calculate_esm_chunk(frame, cult, ad, phb):
    require_columns(frame, ['menu_id', 'crew_size', 'crop_counter', 'total_daily_phb_g', *MASS_COLUMNS], SIX_CSV)
    if not frame['crew_size'].eq(CREW_SIZE).all():
        raise ValueError(f'The ESM calculation expects daily production for {CREW_SIZE} people, as specified by CREW_SIZE in the settings at the top of this file.')
    daily = require_finite(frame, MASS_COLUMNS, SIX_CSV, True) * CREW_SIZE
    daily_phb = require_finite(frame, ['total_daily_phb_g'], SIX_CSV, True).ravel()
    area = np.zeros(len(frame))
    vs = np.zeros(len(frame))
    for index, crop in enumerate(WORKBOOK_NAMES):
        area += daily[:, index] / cult.productivity[crop]
        for (name, stream), coefficient in ad.waste_vs_per_g.items():
            if name == crop:
                vs += daily[:, index] * coefficient
    ad_units = vs / ad.organic_load * ad.hrt / LITRES_PER_CUBIC_METRE / ad.reactor_vol_m3
    phb_units = daily_phb / GRAMS_PER_KILOGRAM / phb.bacterial_prod
    counts = (np.ceil(area), np.ceil(ad_units), np.ceil(phb_units))
    output = {'cultivation_area_required_m2': area, 'cultivation_chambers': counts[0], 'total_daily_waste_vs_g': vs, 'ad_flow_L_per_d': vs / ad.organic_load, 'ad_volume_required_m3': vs / ad.organic_load * ad.hrt / LITRES_PER_CUBIC_METRE, 'ad_reactors': counts[1], 'phb_volume_required_m3': phb_units, 'phb_reactors': counts[2]}
    for prefix, units, model in zip(('cultivation', 'ad', 'phb'), (counts[0], counts[1], counts[2]), (cult, ad, phb)):
        for component, resource, equivalency in zip(COMPONENTS, model.res, model.eq):
            output[f'{prefix}_{component}_esm_kg'] = resource * units * equivalency
        output[f'{prefix}_total_esm_kg'] = sum((output[f'{prefix}_{part}_esm_kg'] for part in COMPONENTS))
    near_boundary = np.zeros(len(frame), dtype=bool)
    for units in (area, ad_units):
        near_boundary |= np.abs(units - np.rint(units)) <= 128 * np.finfo(float).eps * np.maximum(1, np.abs(units))
    for row_index in np.flatnonzero(near_boundary):
        counter = {code: mass * CREW_SIZE for code, mass in parse_counter(frame.iloc[row_index]['crop_counter']).items()}
        exact_area = sum((mass / cult.productivity[CROP_SYMBOLS[code]] for code, mass in counter.items()))
        exact_vs = sum((mass * coefficient for code, mass in counter.items() for (name, stream), coefficient in ad.waste_vs_per_g.items() if name == CROP_SYMBOLS[code]))
        output['cultivation_area_required_m2'][row_index] = exact_area
        output['cultivation_chambers'][row_index] = math.ceil(exact_area)
        output['total_daily_waste_vs_g'][row_index] = exact_vs
        output['ad_flow_L_per_d'][row_index] = exact_vs / ad.organic_load
        output['ad_volume_required_m3'][row_index] = exact_vs / ad.organic_load * ad.hrt / LITRES_PER_CUBIC_METRE
        output['ad_reactors'][row_index] = math.ceil(output['ad_volume_required_m3'][row_index] / ad.reactor_vol_m3)
        for prefix, values in (('cultivation', calc_cultivation(counter, cult)), ('ad', calc_AD(counter, ad))):
            for component, value in values.items():
                output[f'{prefix}_{component}_esm_kg'][row_index] = value
    result = pd.concat((frame, pd.DataFrame(output, index=frame.index)), axis=1)
    return add_loop_closure_columns(result, CREW_SIZE)


# Input and output

def scalar_production(counter, lut, factor=1):
    streams = sorted({row.stream for rows in lut.values() for row in rows})
    result = {f'{kind}_{stream}_g': 0.0 for stream in streams for kind in ('methane', 'phb')}
    methane_total = phb_total = 0.0
    for code, unscaled_mass in counter.items():
        mass = unscaled_mass * factor
        for row in lut[CROP_FULL[code]]:
            methane = mass * row.cmy_g_per_gmenu
            phb = mass * row.phb_g_per_gmenu
            result[f'methane_{row.stream}_g'] += methane
            result[f'phb_{row.stream}_g'] += phb
            methane_total += methane
            phb_total += phb
    result['total_daily_methane_g'] = methane_total
    result['total_daily_phb_g'] = phb_total
    return result


def preserve_phb_boundaries(production, counters, lut, factor, phb_constants):
    units = production['total_daily_phb_g'] / GRAMS_PER_KILOGRAM / phb_constants.bacterial_prod
    close = np.abs(units - np.rint(units)) <= 128 * np.finfo(float).eps * np.maximum(1, np.abs(units))
    for position in np.flatnonzero(close):
        exact = scalar_production(parse_counter(counters.iloc[position]), lut, factor)
        for key, value in exact.items():
            production[key][position] = value


def validate_results(frame):
    names = [name for name in frame if name.endswith('_esm_kg') or name.startswith('loop_closure_%')]
    require_finite(frame, names, 'calculated results', True)
    total = sum(frame[f'{prefix}_total_esm_kg'] for prefix in ('cultivation', 'ad', 'phb', 'shipping'))
    if not np.allclose(total, frame['overall_esm_kg'], rtol=1e-12, atol=1e-8):
        raise ValueError('ESM components do not reconcile to total ESM.')
    streams = [name for name in frame if name.startswith('loop_closure_%_')]
    if not np.allclose(frame[streams].sum(axis=1), frame['loop_closure_%'], rtol=1e-12, atol=1e-8):
        raise ValueError('Waste-stream contributions do not reconcile to total loop closure.')
    loop = frame['loop_closure_%'].to_numpy(float)
    ratio = frame[RATIO].to_numpy(float)
    positive = loop > 0
    if not np.isposinf(ratio[~positive]).all() or not np.allclose(ratio[positive], frame['overall_esm_kg'].to_numpy(float)[positive] / loop[positive], rtol=1e-12, atol=1e-8):
        raise ValueError('Invalid ESM/loop-closure ratio.')


@contextmanager
def pending_outputs(paths):
    resolved = [path.resolve() for path in paths]
    protected = {path.resolve() for path in (INPUT_CSV, YIELD_XLSX, ESM_VALUES_XLSX)}
    if len(set(resolved)) != len(resolved) or any(path in protected for path in resolved):
        raise ValueError('Output paths must be unique and must not replace original inputs.')
    temporary = []
    try:
        for path in paths:
            path.parent.mkdir(parents=True, exist_ok=True)
            fd, name = tempfile.mkstemp(prefix='.' + path.name + '.', suffix='.partial', dir=path.parent)
            os.close(fd)
            temporary.append(Path(name))
        yield temporary
        for path in temporary:
            if not path.is_file() or path.stat().st_size == 0:
                raise ValueError('A complete output was not produced.')
        for pending, final in zip(temporary, paths):
            os.replace(pending, final)
            print(f'Saved: {final}', flush=True)
    finally:
        for path in temporary:
            path.unlink(missing_ok=True)


def own_menus(lut, cult, ad, phb):
    if not INPUT_CSV.is_file():
        raise FileNotFoundError(INPUT_CSV)
    with INPUT_CSV.open(encoding='utf-8-sig', newline='') as handle:
        header = next(csv.reader(handle), [])
    if not header or len(set(header)) != len(header):
        raise ValueError('Input CSV must have nonduplicate column names.')
    reserved = {'menu_id', 'crew_size', 'daily_phb_demand_g', 'total_daily_methane_g', 'total_daily_phb_g'}
    if reserved.intersection(header):
        raise ValueError('Supply the notebook menu CSV, not an already calculated output.')
    count = 0
    with pending_outputs([SINGLE_CSV, SIX_CSV, ESM_CSV]) as pending:
        with pd.read_csv(INPUT_CSV, chunksize=CHUNK_ROWS, float_precision='round_trip', encoding='utf-8-sig') as reader:
            for frame in reader:
                masses = validate_menu_chunk(frame, INPUT_CSV, verify_counter=True)
                base = frame.copy()
                base.insert(0, 'menu_id', np.arange(count + 1, count + len(frame) + 1, dtype=np.int64))
                crew_frame = None
                for index, factor in enumerate((1, CREW_SIZE)):
                    production = production_arrays(masses * factor, lut)
                    preserve_phb_boundaries(production, frame['crop_counter'], lut, factor, phb)
                    calculated = pd.concat((base, pd.DataFrame(production, index=frame.index)), axis=1)
                    calculated['crew_size'] = factor
                    require_finite(calculated, production, INPUT_CSV, True)
                    calculated.to_csv(pending[index], mode='a', header=count == 0, index=False)
                    if index == 1:
                        crew_frame = calculated
                result = calculate_esm_chunk(crew_frame, cult, ad, phb)
                for component in (*COMPONENTS, 'total'):
                    result[f'shipping_{component}_esm_kg'] = 0.0
                validate_results(result)
                result.to_csv(pending[2], mode='a', header=count == 0, index=False)
                count += len(frame)
                print(f'{PROFILE}: calculated {count:,} menus', flush=True)
        if count == 0:
            raise ValueError('Input CSV contains no menu rows.')
        if EXPECTED_ROWS is not None and count != EXPECTED_ROWS:
            raise ValueError(f'Expected {EXPECTED_ROWS:,} rows, calculated {count:,}. No outputs replaced.')
    print(f'Completed all {count:,} supplied {PROFILE} menus. Shipping ESM is zero.')


def argument_parser():
    parser = argparse.ArgumentParser(description="Calculate methane, PHB, ESM and loop closure for female menus.", formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument('--review-root', type=Path, default=DEFAULT_REVIEW_ROOT)
    parser.add_argument('--input-csv', type=Path, help='Female notebook CSV; overrides MENU_CSV for this run.')
    parser.add_argument('--yields', type=Path, help='04. Methane and PHB per g-VS.xlsx')
    parser.add_argument('--esm-values', type=Path, help='ESM_Values.xlsx')
    parser.add_argument('--output-dir', type=Path)
    parser.add_argument('--crew-size', type=int, default=DEFAULT_CREW_SIZE)
    parser.add_argument('--daily-phb-demand', type=float, help='Total daily crew demand in grams. Default scales the original 200g/6 people/day.')
    parser.add_argument('--chunk-rows', type=int, default=DEFAULT_CHUNK_ROWS)
    parser.add_argument('--expected-rows', type=int, help='Optional complete-file row-count check for own menus.')
    parser.add_argument('--output-version', default=DEFAULT_OUTPUT_VERSION, help='Default v11 keeps existing plot/sorter paths compatible; choose v12 for separate outputs.')
    return parser


def main(argv=None):
    args = argument_parser().parse_args(argv)
    configure(args)
    print(f'Calculator v12; profile={PROFILE}; crew={CREW_SIZE}; daily crew PHB demand={DAILY_CREW_PHB_DEMAND_G:g} g', flush=True)
    print(f'Menu input: {INPUT_CSV}', flush=True)
    print(f'Yield workbook: {YIELD_XLSX}\nESM workbook: {ESM_VALUES_XLSX}', flush=True)
    lut = load_yields()
    cult, ad, phb = load_cultivation(), load_AD(), load_PHB()
    validate_model_constants(cult, ad, phb)
    print(f'AD working volume={ad.reactor_vol_m3:g} m3; PHB productivity={phb.bacterial_prod:g} kg/day per unit', flush=True)
    try:
        own_menus(lut, cult, ad, phb)
    finally:
        read_workbook.cache_clear()


if __name__ == '__main__':
    try:
        main()
    except (ValueError, FileNotFoundError, KeyError) as exc:
        raise SystemExit(f'Calculation stopped: {exc}') from exc
