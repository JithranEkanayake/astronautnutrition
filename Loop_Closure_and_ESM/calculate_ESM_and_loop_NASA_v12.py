from __future__ import annotations

import argparse
import ast
import math
import os
import tempfile
from collections import Counter, OrderedDict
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
NASA_MENU_WORKBOOK = Path(__file__).resolve().parents[1] / 'Revised_Menus/NASA_Menus.xlsx'
YIELD_WORKBOOK = Path(__file__).resolve().parents[1] / 'Loop_Closure_and_ESM/04. Methane and PHB per g-VS.xlsx'
ESM_WORKBOOK = Path(__file__).resolve().parents[1] / 'Loop_Closure_and_ESM/ESM_Values.xlsx'
RESULTS_DIRECTORY = Path(__file__).resolve().parents[1] / 'Loop_Closure_and_ESM/NASA'
DEFAULT_CREW_SIZE = 6
DEFAULT_DAILY_CREW_PHB_DEMAND_G = 200.0
DEFAULT_OUTPUT_VERSION = 'v11'
GRAMS_PER_KILOGRAM = 1000
LITRES_PER_CUBIC_METRE = 1000
PERCENTAGE_SCALE = 100


def configure(args):
    global CREW_SIZE, DAILY_CREW_PHB_DEMAND_G, VERSION
    global NASA_MENUS_XLSX, YIELD_XLSX, METHANE_PHB_XLSX, ESM_VALUES_XLSX, OUTPUT_DIR
    CREW_SIZE = args.crew_size
    if CREW_SIZE <= 0:
        raise ValueError('Crew size must be a positive integer.')
    DAILY_CREW_PHB_DEMAND_G = (args.daily_phb_demand if args.daily_phb_demand is not None else DEFAULT_DAILY_CREW_PHB_DEMAND_G / DEFAULT_CREW_SIZE * CREW_SIZE)
    if not math.isfinite(DAILY_CREW_PHB_DEMAND_G) or DAILY_CREW_PHB_DEMAND_G <= 0:
        raise ValueError('Daily crew PHB demand must be finite and positive.')
    VERSION = args.output_version
    if not VERSION or any(not (c.isalnum() or c in '_-') for c in VERSION):
        raise ValueError('Output version may contain only letters, digits, underscores and hyphens.')
    NASA_MENUS_XLSX = Path(args.nasa_menus or NASA_MENU_WORKBOOK).expanduser()
    YIELD_XLSX = Path(args.yields or YIELD_WORKBOOK).expanduser()
    METHANE_PHB_XLSX = YIELD_XLSX
    ESM_VALUES_XLSX = Path(args.esm_values or ESM_WORKBOOK).expanduser()
    OUTPUT_DIR = Path(args.output_dir or RESULTS_DIRECTORY).expanduser()


# Crops and menus
CROP_CODES = ('M', 'P', 'R', 'D', 'S', 'W', 'Pe', 'Sw', 'St', 'Sn', 'Re', 'Wh', 'Pp', 'C', 'T', 'Ra', 'Ch', 'O', 'G', 'Ce', 'Sp', 'Ca', 'L')

WORKBOOK_NAMES = ('Mushrooms', 'Peanuts', 'Rice', 'Dry Beans', 'Soybeans', 'Wheat', 'Peas', 'Sweet Potatoes', 'Strawberries', 'Snap Beans', 'Red Beets', 'White Potatoes', 'Peppers', 'Carrots', 'Tomatoes', 'Radishes', 'Chard', 'Onions', 'Green Onions', 'Celery', 'Spinach', 'Cabbages', 'Lettuce')

CROP_FULL = dict(zip(CROP_CODES, WORKBOOK_NAMES))

CROP_SYMBOLS = CROP_FULL

COMPONENTS = ('mass', 'vol', 'pow', 'therm', 'ct')

RATIO = 'esm_per_loop_closure_kg/%'

LONG_TO_SHORT = {name: code for code, name in CROP_FULL.items()}

MENU_SHEETS = OrderedDict([('Vegetarian Menu', ('VegetarianMenu', 'Vegetarian Shipping ESM')), ('Mixed Menu', ('MixedMenu', 'Mixed Shipping ESM')), ('BVAD Menu', ('BVADMenu', 'BVAD Shipping ESM'))])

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

def require_finite(frame, columns, path, nonnegative=False):
    values = frame[list(columns)].apply(pd.to_numeric, errors='raise').to_numpy(float)
    if not np.isfinite(values).all() or (nonnegative and (values < 0).any()):
        raise ValueError(f'{path}: missing, nonfinite, or invalid numeric data.')
    return values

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

# ESM and loop closure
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

def calculate_menu(frame, cult, ad, phb, shipping):
    if len(frame) != 1 or 'crew_size' not in frame or (not frame['crew_size'].eq(CREW_SIZE).all()):
        raise ValueError('Expected one NASA crew-production row with the configured crew size. Check the crew-production input.')
    row = frame.iloc[0].to_dict()
    per_person = parse_counter(row['crop_counter'])
    crew = {code: mass * CREW_SIZE for code, mass in per_person.items()}
    models = {'cultivation': calc_cultivation(crew, cult), 'ad': calc_AD(crew, ad), 'phb': calc_PHB(row['total_daily_phb_g'], phb), 'shipping': shipping}
    added = {f'{prefix}_{component}_esm_kg': value for prefix, values in models.items() for component, value in values.items()}
    area = sum((mass / cult.productivity[CROP_FULL[code]] for code, mass in crew.items()))
    vs = sum((mass * value for code, mass in crew.items() for (name, stream), value in ad.waste_vs_per_g.items() if name == CROP_FULL[code]))
    ad_volume = vs / ad.organic_load * ad.hrt / LITRES_PER_CUBIC_METRE
    phb_volume = row['total_daily_phb_g'] / GRAMS_PER_KILOGRAM / phb.bacterial_prod
    added.update({'cultivation_area_required_m2': area, 'cultivation_chambers': math.ceil(area), 'total_daily_waste_vs_g': vs, 'ad_flow_L_per_d': vs / ad.organic_load, 'ad_volume_required_m3': ad_volume, 'ad_reactors': math.ceil(ad_volume / ad.reactor_vol_m3), 'phb_volume_required_m3': phb_volume, 'phb_reactors': math.ceil(phb_volume), 'daily_phb_demand_g': DAILY_CREW_PHB_DEMAND_G})
    added['overall_esm_kg'] = sum((values['total'] for values in models.values()))
    added['loop_closure_%'] = row['total_daily_phb_g'] / DAILY_CREW_PHB_DEMAND_G * PERCENTAGE_SCALE
    added['esm_per_loop_closure_kg/%'] = added['overall_esm_kg'] / added['loop_closure_%'] if added['loop_closure_%'] > 0 else math.inf
    for column, value in row.items():
        if column.startswith('phb_') and column.endswith('_g'):
            added['loop_closure_%_' + column[4:]] = value / DAILY_CREW_PHB_DEMAND_G * PERCENTAGE_SCALE
    partial = sum((value for column, value in added.items() if column.startswith('loop_closure_%_')))
    if not math.isclose(partial, added['loop_closure_%'], rel_tol=1e-10, abs_tol=1e-08):
        raise ValueError('NASA waste-stream loop contributions do not reconcile to total loop closure.')
    finite_values = [value for key, value in added.items() if key != 'esm_per_loop_closure_kg/%']
    if not np.isfinite(finite_values).all() or (np.array(finite_values) < 0).any():
        raise ValueError('NASA results contain invalid or negative values.')
    return pd.DataFrame([{**row, **added}])

def validate_results(frame):
    names = [name for name in frame if name.endswith('_esm_kg') or name.startswith('loop_closure_%')]
    require_finite(frame, names, 'calculated results', True)
    total = sum((frame[f'{prefix}_total_esm_kg'] for prefix in ('cultivation', 'ad', 'phb', 'shipping')))
    if not np.allclose(total, frame['overall_esm_kg'], rtol=1e-12, atol=1e-08):
        raise ValueError('ESM components do not reconcile to total ESM.')
    streams = [name for name in frame if name.startswith('loop_closure_%_')]
    if not np.allclose(frame[streams].sum(axis=1), frame['loop_closure_%'], rtol=1e-12, atol=1e-08):
        raise ValueError('Waste-stream contributions do not reconcile to total loop closure.')
    loop = frame['loop_closure_%'].to_numpy(float)
    ratio = frame[RATIO].to_numpy(float)
    positive = loop > 0
    if not np.isposinf(ratio[~positive]).all() or not np.allclose(ratio[positive], frame['overall_esm_kg'].to_numpy(float)[positive] / loop[positive], rtol=1e-12, atol=1e-08):
        raise ValueError('Invalid ESM/loop-closure ratio.')

# NASA inputs and shipping
def crop_code(value):
    if not isinstance(value, str):
        raise ValueError(f'Invalid crop name: {value!r}.')
    name = ' '.join(value.split())
    if name in CROP_FULL:
        return name
    if name in LONG_TO_SHORT:
        return LONG_TO_SHORT[name]
    raise ValueError(f'Unknown crop name {value!r}; no crop is silently omitted.')

def load_menu_sheet(sheet_name):
    book = read_workbook(str(NASA_MENUS_XLSX))
    if sheet_name not in book:
        raise ValueError(f'{NASA_MENUS_XLSX}: missing worksheet {sheet_name!r}.')
    sheet = book[sheet_name]
    for address, header in (('A1', 'Crop'), ('B1', 'Mass (g)')):
        if sheet[address].value != header:
            raise ValueError(f'{NASA_MENUS_XLSX}, {sheet_name}!{address}: expected {header!r}.')
    counter = {}
    for row in range(2, sheet.max_row + 1):
        name, mass = (sheet[f'A{row}'].value, sheet[f'B{row}'].value)
        if name is None and mass is None:
            continue
        code = crop_code(name)
        value = numeric_cell(NASA_MENUS_XLSX, sheet_name, f'B{row}')
        counter[code] = counter.get(code, 0.0) + value
    if not counter or sum(counter.values()) <= 0:
        raise ValueError(f'{NASA_MENUS_XLSX}, {sheet_name}: no positive crop mass.')
    return counter

def load_shipping(sheet_name):
    values = numeric_cells(ESM_VALUES_XLSX, sheet_name, ('A2', 'B2', 'C2', 'D2', 'E2', 'F2'))
    if not math.isclose(sum(values[:5]), values[5], rel_tol=1e-10, abs_tol=1e-08):
        raise ValueError(f'{ESM_VALUES_XLSX}, {sheet_name}: A2:E2 do not sum to F2.')
    return dict(zip((*COMPONENTS, 'total'), values))

# Output
@contextmanager
def pending_outputs(paths):
    resolved = [path.resolve() for path in paths]
    protected = {path.resolve() for path in (NASA_MENUS_XLSX, YIELD_XLSX, ESM_VALUES_XLSX)}
    if len(set(resolved)) != len(resolved) or any((path in protected for path in resolved)):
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

def nasa_menus(lut, cult, ad, phb):
    tables = []
    final_tables = []
    for sheet_name, (tag, shipping_sheet) in MENU_SHEETS.items():
        counter = load_menu_sheet(sheet_name)
        crew_frame = None
        for factor in (1, CREW_SIZE):
            row = {'menu_name': tag, 'source_sheet': sheet_name, 'crop_counter': f'Counter({counter!r})', 'crew_size': factor}
            row.update(scalar_production(counter, lut, factor))
            frame = pd.DataFrame([row])
            if crew_frame is None:
                path = OUTPUT_DIR / f'{tag}_Single_Astronaut_1d_{VERSION}.csv'
            else:
                path = OUTPUT_DIR / f'{tag}_Crew_{CREW_SIZE}_1d_{VERSION}.csv'
            tables.append((path, frame))
            crew_frame = frame
        result = calculate_menu(crew_frame, cult, ad, phb, load_shipping(shipping_sheet))
        validate_results(result)
        tables.append((OUTPUT_DIR / f'{tag}_Crew_{CREW_SIZE}_1d_ESM_LC_{VERSION}.csv', result))
        final_tables.append(result)
        row = result.iloc[0]
        print(f"{tag}: PHB {row['total_daily_phb_g']:.6f} g/day; loop {row['loop_closure_%']:.6f}%; shipping {row['shipping_total_esm_kg']:.6f} kg; overall ESM {row['overall_esm_kg']:.6f} kg", flush=True)
    tables.append((OUTPUT_DIR / f'NASA_Menu_Results_{VERSION}.csv', pd.concat(final_tables, ignore_index=True)))
    with pending_outputs([path for path, frame in tables]) as pending:
        for destination, (path, frame) in zip(pending, tables):
            frame.to_csv(destination, index=False)
    print('Completed NASA Vegetarian, Mixed and BVAD menus; shipping included once.')

# Run

def argument_parser():
    parser = argparse.ArgumentParser(description='Calculate NASA menu methane, PHB, ESM and loop closure, including shipping.')
    parser.add_argument('--nasa-menus', type=Path)
    parser.add_argument('--yields', type=Path)
    parser.add_argument('--esm-values', type=Path)
    parser.add_argument('--output-dir', type=Path)
    parser.add_argument('--crew-size', type=int, default=DEFAULT_CREW_SIZE)
    parser.add_argument('--daily-phb-demand', type=float)
    parser.add_argument('--output-version', default=DEFAULT_OUTPUT_VERSION)
    return parser


def main(argv=None):
    configure(argument_parser().parse_args(argv))
    print(f'NASA calculator v12; crew={CREW_SIZE}; daily crew PHB demand={DAILY_CREW_PHB_DEMAND_G:g} g', flush=True)
    print(f'Menu workbook: {NASA_MENUS_XLSX}', flush=True)
    print(f'Yield workbook: {YIELD_XLSX}', flush=True)
    print(f'ESM workbook: {ESM_VALUES_XLSX}', flush=True)
    try:
        lut = load_yields()
        cult, ad, phb = load_cultivation(), load_AD(), load_PHB()
        validate_model_constants(cult, ad, phb)
        print(f'AD working volume={ad.reactor_vol_m3:g} m3; PHB productivity={phb.bacterial_prod:g} kg/day per unit', flush=True)
        nasa_menus(lut, cult, ad, phb)
    finally:
        read_workbook.cache_clear()


if __name__ == '__main__':
    try:
        main()
    except (ValueError, FileNotFoundError, KeyError) as exc:
        raise SystemExit(f'Calculation stopped: {exc}') from exc
