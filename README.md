**Scripts**

We used `Greedy_Algorithm.ipynb` to develop our greedy algorithm for fully bioregenerative astronaut menus. This notebook contains the original five-target single-menu example. No AI was used to develop this method. After development, the following AI review suggestions were incorporated into our code: (i) divide-by-zero safeguard in Crop.setContributions; (ii) empty list check in getBestCropByScore; (iii) minor stylistic improvements, such as listing the BVAD crops as a list of tuples instead of individual instances.

We used `parallel_processing_rerun/parallel_processing_combinations_9N_uncapped-10000g_female.py` and `parallel_processing_rerun/parallel_processing_combinations_9N_uncapped-10000g_male.py` to parallelize runs of our greedy algorithm over every nonempty combination of the 23 BVAD crops, using Python’s multiprocessing module. This yielded 8,388,607 menus for each nutritional profile, of which 170,437 female menus and 33,363 male menus achieved a mean absolute percentage difference below 25% across the targets for carbohydrate, protein, fat, dietary fiber, and energy. The parallel processing component of these scripts and the subsequent Excel calculation automation scripts was developed with assistance from GPT 6 Astra Ultra.

We used `Sorting/all_greedy_menus_9N_uncapped_10000g_female_v6.ipynb` and `Sorting/all_greedy_menus_9N_uncapped_10000g_male_v6.ipynb` to export the menu combinations, crop masses, nutrient totals, and percentage differences from target, and to generate the filtered CSVs used in our calculations. 

We used `Loop_Closure_and_ESM/calculate_ESM_and_loop_female_v12.py`, `Loop_Closure_and_ESM/calculate_ESM_and_loop_male_v12.py`, and `Loop_Closure_and_ESM/calculate_ESM_and_loop_NASA_v12.py` to calculate methane yield, PHB yield, ESM, loop closure, and ESM per percentage point of loop closure for the new menus and the three existing NASA menus. These calculations use six crew members and a total crew PHB demand of 200 g/day. The v12 scripts retain v11 output filenames.

**System Requirements**

We recommend that code should be run on a MacBook Pro with Apple silicon, containing at least an M2 Pro chip with a 12-core CPU, 32 GB of unified memory, and macOS version no older than Sequoia. The parallel processing scripts were specifically configured for macOS using Python’s spawn multiprocessing method. We recommend Python 3.12 or 3.13 with NumPy, pandas, PyArrow, tqdm, openpyxl, and Jupyter Notebook installed. Compatibility with other operating systems have not been established.

**Data Tables**

`Revised_Menus/NASA_Menus.xlsx` contains the crop masses and shipping inputs used in our calculations for the NASA Vegetarian, NASA Mixed, and BVAD menus.

`Loop_Closure_and_ESM/04. Methane and PHB per g-VS.xlsx` contains the crop-waste properties, methane yields, and PHB conversion values used in our calculations.

`Loop_Closure_and_ESM/ESM_Values.xlsx` contains the resource requirements, equivalency factors, and PHB productivity used in our ESM calculations.

`Revised_Menus/Uncapped/uncapped_10000g_female_menus_macro_energy_5N_avg_abs_pct_diff_lt25.csv` contains the crop composition, nutrient and energy content, and percentage differences from target for each of our 170,437 retained female menus.

`Revised_Menus/Uncapped/uncapped_10000g_male_menus_macro_energy_5N_avg_abs_pct_diff_lt25.csv` contains the crop composition, nutrient and energy content, and percentage differences from target for each of our 33,363 retained male menus.

