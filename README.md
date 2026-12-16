# Net-zero roadmap for urban wastewater treatment plants — reproducible model code

This folder contains a **self-contained, re-usable implementation** of the computational chain behind the study *"Net-zero Roadmap for Urban Wastewater Treatment Plants in China"*. It is designed so that **other researchers can run the same model with their own data**: there are no hard-coded research data anywhere in the code; every case-specific number is read from one Excel workbook.

> **Reproducibility note.** `netzero_roadmap.py` was validated against the original model: with the study's real inputs the generic roadmap solver reproduces the published deployment and residual-gap values exactly (2030/2040/2050/2060 gaps = 14.23 / 7.59 / 4.09 / 3.86 Mt, to 3 decimals).

## Contents

| File | Purpose |
|---|---|
| `netzero_roadmap.py` | **The complete code document.** All 10 model steps in order, each as a documented function. |
| `make_input_template.py` | Generates the Excel input workbook (schema + fictitious example values). |
| `input_template.xlsx` | The single input workbook — replace its data sheets with your own data. |
| `requirements.txt` | Python dependencies. |
| `output/` | CSV results produced by a run (generated). |

## Dependencies

```
numpy, openpyxl
```
Matplotlib is optional (set `PLOT = True` in the script to emit diagnostic figures). Install with:

```bash
pip install -r requirements.txt
```

## Quick start

```bash
# 1. (re)generate the blank-ish example workbook, if needed
python make_input_template.py

# 2. Replace the data sheets in input_template.xlsx with your own data
#    (keep sheet names and header rows unchanged)

# 3. run the whole pipeline
python netzero_roadmap.py

# or point to your own workbook / output folder
python netzero_roadmap.py --excel /path/to/my_data.xlsx --out /path/to/results
```

Two configuration variables near the top of `netzero_roadmap.py` can also be edited directly: `EXCEL_PATH` and `OUT_DIR`.

## Model order (the ten steps)

The script executes these in order; each is a standalone function you can import and call separately.

1. **`load_inputs`** — read and validate all sheets of the Excel workbook.
2. **`project_emissions`** — interpolate node-year scenario drivers annually and recompute waste-water volume and emissions across scenarios (BAU, S1–S4). Scenario 4 subtracts the electricity component's response to grid decarbonisation.
3. **`fit_ef_share` + `ef_band`** — regress grid emission factor (EF) against non-fossil electricity share (linear vs log-linear chosen by R²), then build a central path and a 95 % band.
4. **`plant_params` / `macmap` / `static_macmap`** — for any plant scale and EF, compute each technology's annualised net cost (CAPEX×CRF + O&M − electricity-bill saving − other cost savings), electricity coefficient, direct abatement, and marginal abatement cost (MAC). A single generic formulation covers control, PV, N₂O, AD+CHP and waste heat.
5. **`solve`** — the deployment back-calculation. Because the required abatement R(t) exceeds technical potential at every node, cost minimisation reduces to a **merit-order greedy** deployment up to ramped physical ceilings. Electricity-side measures (control/PV/AD) share one electricity-emission pool; N₂O and waste heat are independent. Returns deployed abatement, residual gap and annual system cost.
6. **`strategies` / `rho_by_target`** — four deployment-pace scenarios (baseline, full by 2040, full by 2050, half pace). `optimal_rates` (step 10) can be used to explore economic-optimal pacing.
7. **`summarize`** — cumulative discounted cost and abatement (5 % discounting) on **static** (fixed EF) and **dynamic** (year-specific EF) bases.
8. **`investment_intensity` / `capex_cashflow`** — annual CAPEX = investment intensity × capacity × incremental ramp; cumulative and discounted totals by strategy.
9. **`bootstrap_paths` / `sobol_indices`** — bootstrap prediction intervals for volume/emissions and Sobol first-order / total-effect indices for scenario-4 emissions across six uncertainty factors.
10. **`optimal_rates`** — (optional) for each technology, scan the deployment rate between the "full by end year" bound and an engineering ceiling, minimising its discounted cost.

## Input workbook schema (`input_template.xlsx`)

All data sheets carry a red title row: **"EXAMPLE VALUES — replace with your own data."** Keep the sheet names and the header row unchanged; only the data rows should be replaced.

| Sheet | Key columns | Meaning |
|---|---|---|
| `global_params` | `key, value, unit, description` | Scalar settings: years, discount rate, baseline plant/scale constants (e_base, EF23, CRF exponents, TN/EF/GWP for N₂O, wh_credit, bootstrap/Sobol sizes, seed). Edit values only. |
| `hist_water` | `year, water_use_L_person_d` | Historical per-capita comprehensive water use (logistic/negative-exponential fitting pool). |
| `hist_pop` | `year, population_10k` | Historical urban population (10⁴ persons). |
| `hist_volume` | `year, volume_1e8m3` | Optional; validation plots only. |
| `hist_emission` | `year, emission_Mt` | Optional; validation plots only. |
| `scenario_nodes` | `year, W_L_person_d, P_10k, c2_collection, r2_external, i2_intensity_kg_m3, EF_kg_kWh, el3_Mt, E_BAU…E_S4, comp_CH4, comp_N2O, comp_tra, comp_chem` | Node-year scenario drivers, the four scenario emissions (E_S4 is used as required abatement R(t)), and emission components. Values between nodes are linearly interpolated. |
| `ef_obs` | `year, nonfossil_share, grid_EF_kg_kWh` | Historical and planning points for the EF–share regression. |
| `tech_params` | `key, name, capex_mode, capex_10kCNY, om_10kCNYa, life_a, om_rate, pv_hours, pv_unit_capex_CNY_W, share_ele, share_chem, price_elec, other_save_10kCNYa, extra_elec_10kWha, direct_abat_ta, n2o_direct, rho, start_year, merit_order, cap_Mt` | Per-technology engineering/economic parameters. `capex_mode='power'` derives PV CAPEX from installed kWp; `n2o_direct=1` computes N₂O abatement from TN×EF×GWP×control share; `cap_Mt` sets absolute ceilings for N₂O and waste heat; `merit_order` sets deployment priority. |

### Adapting to a new case study

1. Set `global_params` (base/end year, baseline scale, prices, emission factors, uncertainty settings).
2. Supply your historical water-use and population series (any length).
3. Supply your node-year scenario drivers and emissions in `scenario_nodes`; add/remove node years freely as long as `year` is increasing.
4. Supply your EF observations and your technology parameters. Add/remove technologies by adding/removing rows in `tech_params` — the code discovers technologies from the sheet, so the model is not hard-wired to five.
5. Run. All result tables are written to `output/` as UTF-8 CSV.

## Outputs (`output/`)

| File | Contents |
|---|---|
| `projection.csv` | Annual emissions for all scenarios, EF and electricity pool. |
| `ef_path.csv` | Central EF path and 2.5/97.5 % bounds. |
| `roadmap_nodes.csv` | Required abatement, deployed abatement, residual gap, annual cost (sample years). |
| `pace_scenarios.csv` | Gap / deployment / cost by pacing strategy at node years. |
| `cost_accounting.csv` | Cumulative discounted cost and abatement, static vs dynamic basis. |
| `capex_cashflow.csv` | Cumulative and discounted CAPEX by strategy. |
| `sobol_indices.csv` | Sobol S1 / ST per uncertainty factor at 2030/2050/2060. |
| `optimal_rates.csv` | Illustrative economic-optimal deployment rate per technology. |

## Units and conventions

- Emissions/abatement in **Mt CO₂-eq a⁻¹**; costs in **10⁸ CNY (a⁻¹)**; MAC in **CNY tCO₂-eq⁻¹**.
- `capex_10kCNY` and `om_10kCNYa` are in **10⁴ CNY** at the reference scale; CAPEX scales as `(Q/Q₀)^alpha`, O&M as `(Q/Q₀)^beta`.
- Discounting uses `(1+r)^-(year - base_year)` with base year 2023 by default.
- `ef_ref_static` is the fixed EF for the static MAC; the dynamic basis uses the year-specific central EF from `ef_path.csv`.
- The clean-basis residual adds `wh_credit_Mt` to the credit-deducted gap (matching the manuscript's 4.16 Mt convention).

## What is intentionally NOT in the code

- **No raw study data.** All numbers are in the Excel workbook, and the shipped workbook contains only *fictitious* examples.
- **No manuscript text, Word/PDF handling, or figure-layout scripts.** The plotting scripts used to produce the paper's figures are presentation code, not model code; this package contains the model itself. If you need those, they are separate files in the project folder.
- **No trial-and-error analysis scripts** (earlier model variants, case-study lookups, sensitivity one-offs). Only the final, consolidated computational chain is included.
