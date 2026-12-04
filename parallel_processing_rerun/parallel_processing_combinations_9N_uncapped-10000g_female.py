import itertools
import multiprocessing
from collections import Counter, deque
from operator import attrgetter
import numpy as np
import os
from math import ceil


class Crop:
    def __init__(self, nutrients, indicator, max_val):
        self._nutrients = nutrients
        self._contributions = []
        self._indicator = indicator
        self._max = max_val
        self._used = 0
        self.score = 0

    def getIndicator(self):
        return self._indicator

    def getNutrients(self):
        return self._nutrients

    def getMax(self):
        return self._max

    def getUsed(self):
        return self._used

    def getVariance(self):
        return np.std(self._nutrients)
    
    def isUsedAboveMax(self):
        return self._used >= self._max
    
    def PopAsRecord(self):
        self._used += 1
        return [self._indicator, [n * 0.01 for n in self._nutrients]]
    
    def setUsed(self, increment):
        self._used += increment

    def setContributions(self, maxContributions):
        self._contributions = [
            (self._nutrients[i] / maxContributions[i]) if maxContributions[i] != 0 else 0.0
            for i in range(len(maxContributions))
        ]
        self.score = np.sum(self._contributions)

class Bucket:
    def __init__(self, maxSkew, maxLevels, percentageMaxTolerance, percentageMinTolerance):
        if not (
            len(maxLevels)
            == len(percentageMaxTolerance)
            == len(percentageMinTolerance)
            == 9
        ):
            raise ValueError(
                "maxLevels, percentageMaxTolerance, and "
                f"percentageMinTolerance must each contain "
                "9 values"
            )
        if any(
            value is None
            or not isinstance(value, (int, float, np.integer, np.floating))
            or not np.isfinite(value)
            or value <= 0
            for value in maxLevels
        ):
            raise ValueError(
                "Every target level must be finite, numeric, and greater than zero"
            )
        if any(
            value is None
            or not isinstance(value, (int, float, np.integer, np.floating))
            or np.isnan(value)
            or value < 0
            for value in percentageMaxTolerance
        ):
            raise ValueError(
                "Every maximum-tolerance fraction must be nonnegative and not NaN"
            )
        if any(
            value is None
            or not isinstance(value, (int, float, np.integer, np.floating))
            or not np.isfinite(value)
            or value < 0
            or value > 1
            for value in percentageMinTolerance
        ):
            raise ValueError(
                "Every minimum-tolerance fraction must be from 0 through 1"
            )

        self._maxSkew = maxSkew
        self._currSkew = 0
        self._maxLevels = maxLevels  
        self._currLevels = [0]*len(self._maxLevels)

        self._maxTolerance = [
            self._maxLevels[i] + self._maxLevels[i]*percentageMaxTolerance[i]
            for i in range(len(percentageMaxTolerance))
        ]
        self._minTolerance = [
            self._maxLevels[i] - self._maxLevels[i]*percentageMinTolerance[i]
            for i in range(len(percentageMinTolerance))
        ]

        self._maxContributions = [0]*len(self._maxLevels)
        self._records = []
        self._crops = []
        self._cropsExhausted = []

    def addCrop(self, crop):
        self._crops.append(crop)

        for i in range(len(self._maxContributions)):
            self._maxContributions[i] = max(
                self._crops, key=lambda x: x.getNutrients()[i]
            ).getNutrients()[i]
        
        for c in self._crops:
            c.setContributions(self._maxContributions)

        self._crops.sort(key=lambda x: x.score, reverse=True)
    
    def removeCrop(self, crop):
        self._crops.remove(crop)
        self._crops.sort(key=lambda x: x.score, reverse=True)

    def getCrops(self):
        return self._crops
    
    def getCropsByIndicator(self, indicator):
        for c in self._crops:
            if c.getIndicator() == indicator:
                return c

    def flagCropAsExhausted(self, cropIndicator):
        self._cropsExhausted.append(cropIndicator)

    def addToRecords(self, record):
        self._records.append(record)
        for i in range(len(self._currLevels)):
            self._currLevels[i] += record[1][i]

        fills = [self._currLevels[i]/self._maxLevels[i] for i in range(len(self._maxLevels))]
        self._currSkew = np.std(fills)
    
    def isCurrSkewUnderMax(self):
        return (self._currSkew < self._maxSkew)
    
    def isAnyLevelCrossedMax(self):
        for i in range(len(self._maxLevels)):
            if self._currLevels[i] > self._maxTolerance[i]:
                return True
        return False

    def isAllLevelsReachedMin(self):
        for i in range(len(self._maxLevels)):
            if self._currLevels[i] < self._minTolerance[i]:
                return False
        return True

    def getRecords(self):
        return self._records
    
    def getCurrLevels(self):
        return self._currLevels
    
    def getCurrSkew(self):
        return self._currSkew

    def getBestCropByScore(self):
        if not self._crops:
            return None
        return max(self._crops, key=attrgetter('score'))
    
    def getBestCropByStd(self, curr_crop):
        if not self._crops:
            return None
            
        if curr_crop.getIndicator() not in self._cropsExhausted:
            nextBestCrop = curr_crop
        else:
            nextBestCrop = self._crops[0]

        bestDev = self._currSkew

        for c in self._crops:
            if c.getIndicator() not in self._cropsExhausted:
                newLevels = [
                    self._currLevels[i] + 0.01 * c.getNutrients()[i]
                    for i in range(len(self._currLevels))
                ]
                newFills = [newLevels[i]/self._maxLevels[i] for i in range(len(self._maxLevels))]
                newDev = np.std(newFills)
                if newDev < bestDev:
                    nextBestCrop = c
                    bestDev = newDev
                    break
        return nextBestCrop


all_crops = [
    ('Mushroom', Crop([3.26, 3.09, 0.34, 1.00, 22.00, 3.00, 0.50, 318.00, 0.52], 'M', 10000)),
    ('Peanut', Crop([26.50, 23.20, 43.30, 8.00, 588.00, 49.00, 1.55, 636.00, 2.78], 'P', 10000)),
    ('Rice', Crop([80.30, 7.04, 1.03, 0.10, 359.00, 4.00, 0.14, 82.00, 1.35], 'R', 10000)),
    ('DryBean', Crop([62.60, 21.40, 1.23, 15.50, 347.00, 113.00, 5.07, 1390.00, 2.28], 'D', 10000)),
    ('Soybean', Crop([30.20, 36.50, 19.90, 9.30, 446.00, 277.00, 15.70, 1800.00, 4.89], 'S', 10000)),
    ('Wheat', Crop([68.00, 15.40, 1.92, 12.20, 329.00, 25.00, 3.60, 340.00, 2.78], 'W', 10000)),
    ('Pea', Crop([61.60, 23.10, 3.89, 22.20, 364.00, 46.00, 4.73, 852.00, 3.49], 'Pe', 10000)),
    ('SweetPotato', Crop([20.10, 1.57, 0.05, 3.00, 86.00, 30.00, 0.61, 337.00, 0.30], 'Sw', 10000)),
    ('Strawberry', Crop([7.68, 0.67, 0.30, 2.00, 32.00, 16.00, 0.41, 153.00, 0.14], 'St', 10000)),
    ('SnapBean', Crop([7.41, 1.97, 0.28, 3.00, 40.00, 40.00, 0.65, 290.00, 0.35], 'Sn', 10000)),
    ('RedBeet', Crop([8.79, 1.69, 0.30, 3.10, 45.00, 14.00, 0.43, 342.00, 0.31], 'Re', 10000)),
    ('WhitePotato', Crop([15.70, 1.68, 0.10, 2.40, 69.00, 9.00, 0.52, 407.00, 0.29], 'Wh', 10000)),
    ('Pepper', Crop([6.65, 0.90, 0.13, 1.20, 31.00, 6.00, 0.35, 213.00, 0.20], 'Pp', 10000)),
    ('Carrot', Crop([10.30, 0.94, 0.35, 3.10, 48.00, 30.00, 0.15, 280.00, 0.24], 'C', 10000)),
    ('Tomato', Crop([3.89, 0.88, 0.20, 1.20, 18.00, 10.00, 0.27, 237.00, 0.17], 'T', 10000)),
    ('Radish', Crop([4.06, 0.66, 0.08, 1.30, 20.00, 22.00, 0.00, 198.00, 0.10], 'Ra', 10000)),
    ('Chard', Crop([3.74, 1.80, 0.20, 1.60, 19.00, 51.00, 1.80, 379.00, 0.36], 'Ch', 10000)),
    ('Onion', Crop([9.34, 1.10, 0.10, 1.70, 40.00, 23.00, 0.21, 146.00, 0.17], 'O', 10000)),
    ('GreenOnion', Crop([7.34, 1.83, 0.19, 2.60, 32.00, 72.00, 1.48, 276.00, 0.39], 'G', 10000)),
    ('Celery', Crop([2.97, 0.69, 0.17, 1.60, 14.00, 40.00, 0.20, 260.00, 0.13], 'Ce', 10000)),
    ('Spinach', Crop([2.64, 2.91, 0.60, 1.60, 28.00, 67.00, 1.05, 460.00, 0.42], 'Sp', 10000)),
    ('Cabbage', Crop([5.80, 1.28, 0.10, 2.50, 25.00, 40.00, 0.47, 170.00, 0.18], 'Ca', 10000)),
    ('Lettuce', Crop([2.87, 1.36, 0.15, 1.30, 15.00, 36.00, 0.86, 194.00, 0.18], 'L', 10000)),
]

CREW_PROFILE = "female_31_50_unsuppressed"
TARGET_LEVELS = [263.70, 78.12, 52.09, 25, 2344, 1000, 18, 2600, 8]
MAX_TOLERANCE_FRACTIONS = [
    0.99, 0.99, 0.99, 0.99, 0.99,
    0.99, 0.99, 0.99, 0.99,
]
MIN_TOLERANCE_FRACTIONS = [
    0.01, 0.01, 0.01, 0.01, 0.01,
    0.01, 0.01, 0.01, 0.01,
]


def run_algorithm(crops):
  
    bucket = Bucket(
        maxSkew=0.001,
        maxLevels=TARGET_LEVELS,
        percentageMaxTolerance=MAX_TOLERANCE_FRACTIONS,
        percentageMinTolerance=MIN_TOLERANCE_FRACTIONS
    )
    
    for c in crops:
        bucket.addCrop(c[1])
    
    selected_crop = bucket.getBestCropByScore()
    while (
        selected_crop is not None
        and not bucket.isAnyLevelCrossedMax()
        and not bucket.isAllLevelsReachedMin()
    ):
        cropRecord = selected_crop.PopAsRecord()
        bucket.addToRecords(cropRecord)
        
        if selected_crop.isUsedAboveMax():
            bucket.flagCropAsExhausted(selected_crop.getIndicator())
            bucket.removeCrop(selected_crop)
        
        if bucket.isCurrSkewUnderMax():
            selected_crop = bucket.getBestCropByScore()
        else:
            selected_crop = bucket.getBestCropByStd(selected_crop)
    
    used_crops = [r[0] for r in bucket.getRecords()]
    usage_count = Counter(used_crops)
    levels = bucket.getCurrLevels()
    
    reached_minimums = bucket.isAllLevelsReachedMin()
    crossed_maximum = bucket.isAnyLevelCrossedMax()

    if crossed_maximum:
        termination_reason = "upper_bound_crossed"
    elif reached_minimums:
        termination_reason = "minimums_reached"
    elif selected_crop is None:
        termination_reason = "no_crop_available"
    else:
        termination_reason = "unknown"

    result = {
        "crew_profile": CREW_PROFILE,
        "crop_combination": ", ".join([c[0] for c in crops]),
        "crop_counter": str(usage_count),
        "total_food_g": int(sum(usage_count.values())),
        "valid_menu": bool(reached_minimums and not crossed_maximum),
        "termination_reason": termination_reason,
        "levels": str(levels),
    }
    result.update({
        "total_carbohydrate_g": float(levels[0]),
        "total_protein_g": float(levels[1]),
        "total_fat_g": float(levels[2]),
        "total_fiber_g": float(levels[3]),
        "total_energy_kcal": float(levels[4]),
        "total_calcium_mg": float(levels[5]),
        "total_iron_mg": float(levels[6]),
        "total_potassium_mg": float(levels[7]),
        "total_zinc_mg": float(levels[8]),
    })

    external_support_values = [
        max(TARGET_LEVELS[5] - levels[5], 0.0),
        max(TARGET_LEVELS[6] - levels[6], 0.0),
        max(TARGET_LEVELS[7] - levels[7], 0.0),
        max(TARGET_LEVELS[8] - levels[8], 0.0),
    ]
    result["external_calcium_needed_mg"] = float(external_support_values[0])
    result["external_iron_needed_mg"] = float(external_support_values[1])
    result["external_potassium_needed_mg"] = float(external_support_values[2])
    result["external_zinc_needed_mg"] = float(external_support_values[3])
    result["external_mineral_support_needed"] = bool(
        any(value > 0 for value in external_support_values)
    )
    result["jsc_iron_8mg_limit_applicable"] = False
    result["jsc_iron_8mg_limit_exceeded"] = False
    return result


def process_combo(combo):
    independent_combo = tuple(
        (
            name,
            Crop(
                list(crop.getNutrients()),
                crop.getIndicator(),
                crop.getMax(),
            ),
        )
        for name, crop in combo
    )
    return run_algorithm(independent_combo)


def _initialize_worker():
    """Configure worker-only runtime behavior without changing menu evaluation."""
    import gc

    # Per-menu Crop/Bucket graphs are acyclic and are reclaimed by reference
    # counting. Avoid repeated cyclic-GC scans in these long-lived workers.
    gc.disable()


def _process_combo_indices(combo_indices):
    """Rebuild the original combo tuple after compact cross-process transport."""
    combo = tuple(all_crops[index] for index in combo_indices)
    return process_combo(combo)


def _iter_pending_combo_indices(all_combos, chunk_specs, crop_index_by_id):
    """Yield compact tasks only for output chunks that still need computing."""
    for _, chunk_row_count, _, output_exists in chunk_specs:
        combo_slice = itertools.islice(all_combos, chunk_row_count)

        if output_exists:
            # Advance the canonical combination iterator without allocating a
            # 20,000-item list for an already-completed output part.
            deque(combo_slice, maxlen=0)
            continue

        for combo in combo_slice:
            yield tuple(
                crop_index_by_id[id(crop)]
                for _, crop in combo
            )


def _positive_int_from_env(name, default):
    """Read a positive integer parallel-runtime setting."""
    raw_value = os.environ.get(name)
    if raw_value is None:
        return default

    try:
        value = int(raw_value)
    except ValueError as exc:
        raise ValueError(f"{name} must be a positive integer") from exc

    if value < 1:
        raise ValueError(f"{name} must be a positive integer")
    return value


if __name__ == "__main__":
    import pandas as pd
    from tqdm import tqdm

    temp_files_dir = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "Greedy_Algorithm_Rerun_v7_9N_full_subsets_uncapped_10000g", "female_31_50_unsuppressed")
    os.makedirs(temp_files_dir, exist_ok=True)

    all_combos = itertools.chain.from_iterable(
        itertools.combinations(all_crops, combination_size)
        for combination_size in range(len(all_crops), 0, -1)
    )
    n_combos = (1 << len(all_crops)) - 1
    print(f"Total nonempty crop combinations: {n_combos:,}")

    n_cores = multiprocessing.cpu_count()
    requested_processes = _positive_int_from_env("AD_WORKERS", n_cores)
    n_processes = min(requested_processes, n_cores)
    pool_task_chunksize = _positive_int_from_env("AD_POOL_CHUNKSIZE", 32)
    print(
        f"Detected {n_cores} logical cores. "
        f"Using {n_processes} worker processes with spawn and "
        f"task chunksize {pool_task_chunksize}."
    )

    output_chunk_size = 20_000
    n_chunks = ceil(n_combos / output_chunk_size)
    chunk_specs = []
    for chunk_index in range(n_chunks):
        chunk_row_count = min(
            output_chunk_size,
            n_combos - chunk_index * output_chunk_size,
        )
        out_file = os.path.join(
            temp_files_dir,
            f"crop_combination_results_part_{chunk_index:04d}.parquet"
        )
        chunk_specs.append(
            (chunk_index, chunk_row_count, out_file, os.path.exists(out_file))
        )

    missing_chunk_specs = [spec for spec in chunk_specs if not spec[3]]

    if missing_chunk_specs:
        crop_index_by_id = {
            id(crop): index
            for index, (_, crop) in enumerate(all_crops)
        }
        pending_combo_indices = _iter_pending_combo_indices(
            all_combos,
            chunk_specs,
            crop_index_by_id,
        )

        # macOS uses spawn by default because fork is unsafe when system
        # libraries have started threads. Make that safe behavior explicit.
        mp_context = multiprocessing.get_context("spawn")
        pool = mp_context.Pool(
            processes=n_processes,
            initializer=_initialize_worker,
        )

        try:
            # One ordered stream removes the old compute/write barrier at every
            # 20,000-row boundary. Workers can begin later parts while the
            # parent writes the completed part, without changing row order.
            result_stream = pool.imap(
                _process_combo_indices,
                pending_combo_indices,
                chunksize=pool_task_chunksize,
            )

            for chunk_index, chunk_row_count, out_file, _ in tqdm(
                missing_chunk_specs,
                desc="Chunks processed",
            ):
                chunk_results = list(
                    itertools.islice(result_stream, chunk_row_count)
                )
                if len(chunk_results) != chunk_row_count:
                    raise RuntimeError(
                        f"Chunk {chunk_index} returned {len(chunk_results):,} "
                        f"rows; expected {chunk_row_count:,}"
                    )

                df = pd.DataFrame(chunk_results)
                df.to_parquet(out_file)
                del chunk_results, df
        except BaseException:
            pool.terminate()
            pool.join()
            raise
        else:
            pool.close()
            pool.join()
    else:
        print("All expected output chunks already exist; no workers started.")

    print("All chunks processed. Parquet files saved in:\n", temp_files_dir)
