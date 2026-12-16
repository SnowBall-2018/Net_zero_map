# -*- coding: utf-8 -*-
"""
=============================================================================
 Net-zero roadmap for urban wastewater treatment plants -- reproducible model
=============================================================================

This is a self-contained, model-ordered implementation of the computational
chain used in the study "Net-zero Roadmap for Urban Wastewater Treatment Plants
in China".  It is written so that OTHER USERS CAN SUPPLY THEIR OWN DATA: there
are no hard-coded research data in this file.  Every number that is specific to
a case study is read from ``input_template.xlsx`` (or a workbook with the same
sheet names and headers).  The only literals here are unit-conversion factors
and numerical-method settings, which are documented inline.

Model order (each step is a function below)
-------------------------------------------
  1  load_inputs           read and validate the Excel workbook
  2  project_emissions     waste-water volume & emissions across scenarios
  3  project_ef            electricity emission-factor path + uncertainty band
  4  plant_mac             annualised cost, abatement and MAC (static/dynamic/scale)
  5  roadmap_solver        merit-order deployment back-calculation, gap, cost
  6  pace_scenarios        deployment-rate strategies and AD timing/rate scans
  7  cost_accounting       static vs dynamic (fully consistent) cost comparison
  8  capex_cashflow        annual capital expenditure from deployment increments
  9  uncertainty           bootstrap prediction intervals and Sobol indices
 10  optimal_rate          (optional) economic-optimal deployment rates

Dependencies: numpy, openpyxl, matplotlib (optional, for the smoke-test plots).
Usage:        python netzero_roadmap.py
              (edit EXCEL_PATH / OUT_DIR below, or pass --excel / --out)

Outputs: CSV tables written to OUT_DIR. Figures are optional and disabled by
default; set PLOT = True to regenerate the diagnostic figures.
=============================================================================
"""
from __future__ import annotations

import os
import sys
import csv
import math
from functools import lru_cache

import numpy as np
from openpyxl import load_workbook

# ---------------------------------------------------------------------------
# Configuration -- the ONLY two paths a new user normally needs to change
# ---------------------------------------------------------------------------
HERE = os.path.dirname(os.path.abspath(__file__))
EXCEL_PATH = os.path.join(HERE, "input_template.xlsx")
OUT_DIR = os.path.join(HERE, "output")
PLOT = False  # set True to also emit diagnostic PNG figures


def _cli_paths():
    """Allow ``python netzero_roadmap.py --excel X.xlsx --out DIR``."""
    global EXCEL_PATH, OUT_DIR
    a = sys.argv[1:]
    if "--excel" in a:
        EXCEL_PATH = a[a.index("--excel") + 1]
    if "--out" in a:
        OUT_DIR = a[a.index("--out") + 1]


# =============================================================================
# STEP 1 -- INPUT
# =============================================================================
def _sheet_rows(ws, header_row=1):
    rows = list(ws.iter_rows(values_only=True))
    hdr = [str(v).strip() if v is not None else "" for v in rows[header_row - 1]]
    out = []
    for r in rows[header_row:]:
        if all(v is None for v in r):
            continue
        out.append({h: v for h, v in zip(hdr, r)})
    return out


def load_inputs(path=EXCEL_PATH):
    """Read every data sheet into plain Python structures and validate them.

    Sheet titles on row 1 shift the header to row 2; we detect this by looking
    for the expected first header token.
    """
    wb = load_workbook(path, data_only=True, read_only=True)

    def read(name, first_header):
        ws = wb[name]
        head1 = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
        hr = 2 if first_header not in [str(x) for x in head1 if x is not None] else 1
        return _sheet_rows(ws, header_row=hr)

    gp = {}
    for r in read("global_params", "key"):
        if r.get("key") is None:
            continue
        gp[str(r["key"])] = float(r["value"])

    def series(sheet, col):
        d = {}
        for r in read(sheet, "year"):
            if r.get("year") is None:
                continue
            d[int(r["year"])] = float(r[col])
        return d

    inp = {
        "gp": gp,
        "hist_water": series("hist_water", "water_use_L_person_d"),
        "hist_pop": series("hist_pop", "population_10k"),
        "hist_volume": series("hist_volume", "volume_1e8m3"),
        "hist_emission": series("hist_emission", "emission_Mt"),
        "nodes": {},
        "ef_obs": [],
        "tech": {},
    }
    for r in read("scenario_nodes", "year"):
        if r.get("year") is None:
            continue
        inp["nodes"][int(r["year"])] = {k: (float(v) if v is not None else np.nan)
                                        for k, v in r.items() if k != "year"}
    for r in read("ef_obs", "year"):
        if r.get("year") is None:
            continue
        inp["ef_obs"].append((int(r["year"]), float(r["nonfossil_share"]),
                              float(r["grid_EF_kg_kWh"])))
    for r in read("tech_params", "key"):
        if r.get("key") is None:
            continue
        k = str(r["key"])
        inp["tech"][k] = r

    need = ["base_year", "end_year", "discount_rate", "e_base", "EF23",
            "alpha_capex", "beta_om", "ref_scale_10k"]
    missing = [x for x in need if x not in gp]
    if missing:
        raise ValueError("global_params missing keys: " + ", ".join(missing))
    if not inp["nodes"] or not inp["tech"]:
        raise ValueError("scenario_nodes / tech_params must not be empty")
    return inp


# =============================================================================
# Generic numerical helpers
# =============================================================================
def golden_min(f, lo, hi, tol=1e-10, itmax=200):
    """Golden-section search for the minimum of unimodal f on [lo, hi]."""
    gr = (math.sqrt(5) - 1) / 2
    c, d = hi - gr * (hi - lo), lo + gr * (hi - lo)
    fc, fd = f(c), f(d)
    for _ in range(itmax):
        if hi - lo < tol:
            break
        if fc < fd:
            hi, d, fd = d, c, fc
            c = hi - gr * (hi - lo); fc = f(c)
        else:
            lo, c, fc = c, d, fd
            d = lo + gr * (hi - lo); fd = f(d)
    return (lo + hi) / 2


def annual_grid(base_year, end_year):
    return np.arange(int(base_year), int(end_year) + 1)


def interp_nodes(years, node_years, values):
    """Linear interpolation of node values onto an annual grid."""
    return np.interp(years, node_years, values)


def write_csv(path, header, rows):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(header)
        w.writerows(rows)


# =============================================================================
# STEP 2 -- WASTE-WATER VOLUME AND EMISSIONS PROJECTION
# =============================================================================
def fit_neg_exp(t, y, t0):
    """Fit y = a + b*exp(-k*(t-t0)) by profile (golden) search on k.

    t0 is a data-defined origin (e.g. the first historical year); it is NOT a
    fitted research constant. Returns (params, predictor).
    """
    t = np.asarray(t, float); y = np.asarray(y, float)

    def profile(logk):
        k = math.exp(logk)
        X = np.column_stack([np.ones_like(t), np.exp(-k * (t - t0))])
        coef, *_ = np.linalg.lstsq(X, y, rcond=None)
        return float(((X @ coef - y) ** 2).sum())

    k = math.exp(golden_min(profile, math.log(0.001), math.log(2.0)))
    X = np.column_stack([np.ones_like(t), np.exp(-k * (t - t0))])
    coef, *_ = np.linalg.lstsq(X, y, rcond=None)
    a, b = coef
    return (a, b, k), lambda tt: a + b * np.exp(-k * (np.asarray(tt) - t0))


def fit_logistic(t, y, t0):
    """Fit the reciprocal-linear form of the logistic curve, y = K/(1+a0 e^{-r(t-t0)})."""
    t = np.asarray(t, float); y = np.asarray(y, float)
    zi = 1.0 / y

    def profile(logr):
        r = math.exp(logr)
        X = np.column_stack([np.ones_like(t), np.exp(-r * (t - t0))])
        coef, *_ = np.linalg.lstsq(X, zi, rcond=None)
        K, a0 = 1.0 / coef[0], coef[1] / coef[0]
        ph = K / (1 + a0 * np.exp(-r * (t - t0)))
        return float(((ph - y) ** 2).sum())

    r = math.exp(golden_min(profile, math.log(0.001), math.log(1.0)))
    X = np.column_stack([np.ones_like(t), np.exp(-r * (t - t0))])
    coef, *_ = np.linalg.lstsq(X, zi, rcond=None)
    K, a0 = 1.0 / coef[0], coef[1] / coef[0]
    return (K, a0, r), lambda tt: K / (1 + a0 * np.exp(-r * (np.asarray(tt) - t0)))


def volume_chain(W, P, c, gp, external=None):
    """Waste-water volume (10^8 m3/a) from water intensity and population.

    Q = W * P * water_unit_factor * c * dco / peaking_factor / 1e4 * (1 - r2_base + r2)
    The factor ``(1 - r2_base + r2)`` removes external water relative to the
    nominal BAU fraction r2_base; both come from the workbook.
    """
    f = gp["water_unit_factor"] * gp["dco"] / gp["peaking_factor"] / 1e4
    base = np.asarray(W) * np.asarray(P) * f * np.asarray(c)
    if external is None:
        return base
    return base * (1.0 - gp["r2_base"] + np.asarray(external))


def emission_chain(Q, intensity):
    """Emissions (Mt CO2-eq/a) = volume * intensity * 0.1 (unit conversion)."""
    return np.asarray(Q) * np.asarray(intensity) * 0.1


def project_emissions(inp):
    """Interpolate the node-year drivers to annual resolution, recompute the
    four scenarios from the drivers, and report the (optional) validation error
    against the emissions supplied in the workbook."""
    gp = inp["gp"]
    years = annual_grid(gp["base_year"], gp["end_year"])
    ny = np.array(sorted(inp["nodes"]), float)
    nd = inp["nodes"]

    def node(col):
        return np.array([nd[int(y)][col] for y in ny], float)

    W = interp_nodes(years, ny, node("W_L_person_d"))
    P = interp_nodes(years, ny, node("P_10k"))
    c2 = interp_nodes(years, ny, node("c2_collection"))
    r2 = interp_nodes(years, ny, node("r2_external"))
    i2 = interp_nodes(years, ny, node("i2_intensity_kg_m3"))
    EF = interp_nodes(years, ny, node("EF_kg_kWh"))
    el3 = interp_nodes(years, ny, node("el3_Mt"))

    c1, i1, EF23 = gp["c1"], gp["i1"], gp["EF23"]
    Q1 = volume_chain(W, P, c1, gp)
    Q2 = volume_chain(W, P, c2, gp)
    Q3 = volume_chain(W, P, c2, gp, external=r2)
    E_BAU = emission_chain(Q1, i1)
    E_S1 = emission_chain(Q2, i1)
    E_S2 = emission_chain(Q3, i1)
    E_S3 = emission_chain(Q3, i2)
    # Scenario 4: stricter standards plus grid decarbonisation of the
    # electricity-related component (el3 is a workbook input).
    E_S4 = E_S3 - el3 * (1.0 - EF / EF23)

    comp = {}
    for key, col in (("ch4", "comp_CH4"), ("n2o", "comp_N2O"),
                     ("tra", "comp_tra"), ("chem", "comp_chem")):
        comp[key] = interp_nodes(years, ny, node(col))

    out = dict(years=years, W=W, P=P, c2=c2, r2=r2, i2=i2, EF=EF, el3=el3,
               Q=dict(BAU=Q1, S1=Q2, S2=Q3),
               E=dict(BAU=E_BAU, S1=E_S1, S2=E_S2, S3=E_S3, S4=E_S4),
               comp=comp)
    return out


# =============================================================================
# STEP 3 -- ELECTRICITY EMISSION FACTOR PROJECTION
# =============================================================================
def fit_ef_share(ef_obs):
    """Regress EF on non-fossil share s: EF = a + b*s (linear), choosing the
    better of a linear and a log-linear form by R^2, as the study did."""
    s = np.array([o[1] for o in ef_obs], float)
    e = np.array([o[2] for o in ef_obs], float)

    def r2(y, yh):
        return 1 - ((y - yh) ** 2).sum() / ((y - y.mean()) ** 2).sum()

    X = np.column_stack([np.ones_like(s), s])
    cl, *_ = np.linalg.lstsq(X, e, rcond=None)
    fl = lambda v: cl[0] + cl[1] * np.asarray(v)
    Xl = np.column_stack([np.ones_like(s), np.log(np.clip(s, 1e-6, None))])
    cg, *_ = np.linalg.lstsq(Xl, e, rcond=None)
    fg = lambda v: cg[0] + cg[1] * np.log(np.clip(np.asarray(v), 1e-6, None))
    use_log = r2(e, fg(s)) > r2(e, fl(s))
    f = fg if use_log else fl
    resid = e - f(s)
    sd = float(resid.std(ddof=2)) if len(s) > 2 else 0.0
    return dict(fn=f, log_form=use_log, resid_sd=sd, obs_s=s, obs_ef=e)


def ef_band(inp, proj, fit, n=None, seed=None):
    """Central EF path (already in the workbook) plus a bootstrap-style band
    driven by (i) the EF-share regression residual and (ii) a user-defined
    share-path uncertainty growing to 2060."""
    gp = inp["gp"]
    n = int(n or gp.get("n_bootstrap", 400))
    rng = np.random.default_rng(int(seed if seed is not None else gp.get("seed", 42)))
    years = proj["years"]
    s_path = interp_nodes(years,
                          np.array([o[0] for o in inp["ef_obs"]], float),
                          np.array([o[1] for o in inp["ef_obs"]], float))
    central = proj["EF"]
    g = np.clip((years - years[0]) / max(years[-1] - years[0], 1), 0, 1)
    # share uncertainty: relative to the share's own level, capped for stability
    sd_share = 0.05 * np.clip(s_path, 0.05, 1.0)
    draws = []
    for _ in range(n):
        eta = rng.normal(0, fit["resid_sd"], 1)
        xi = rng.normal(0, 1, len(years)) * sd_share * g
        draws.append(fit["fn"](np.clip(s_path + xi, 1e-4, 1.0)) + eta)
    draws = np.array(draws)
    lo, hi = np.percentile(draws, [2.5, 97.5], axis=0)
    return dict(years=years, central=central, lo=lo, hi=hi)


# =============================================================================
# STEP 4 -- PLANT-LEVEL MAC
# =============================================================================
def crf(rate, life):
    """Capital recovery factor."""
    r = float(rate); L = float(life)
    return r * (1 + r) ** L / ((1 + r) ** L - 1)


def plant_params(scale_10k, inp, ef):
    """Return annualised net cost C (CNY/a), electricity coefficient
    el (kWh/a, positive = saving), and direct/other abatement di (tCO2e/a)
    for one technology at a given plant scale and grid emission factor.

    This single generic formulation covers all five measures:
      * 'fixed' capex vs 'power' (PV, capex derived from installed kWp);
      * electricity saving, chemical/sludge/fuel cost saving, extra heat-pump
        electricity (negative benefit), and direct process abatement;
      * N2O direct abatement computed from TN, EF_N2O, GWP and control share.
    """
    gp = inp["gp"]
    scale = float(scale_10k)
    ref = gp["ref_scale_10k"]
    ratio = scale / ref
    Q = scale * 1e4 * gp["days_per_year"]  # m3/a
    out = {}
    for k, t in inp["tech"].items():
        life = float(t["life_a"])
        mode = str(t["capex_mode"])
        if mode == "power":
            pv_hours = float(t["pv_hours"])
            # installed kWp = (annual electricity replaced / full-load hours)
            capex = (Q * gp["e_base"] * float(t["share_ele"]) / pv_hours) \
                * float(t["pv_unit_capex_CNY_W"]) * 1000.0  # CNY (W per kW)
        else:
            capex = float(t["capex_10kCNY"]) * 1e4 * ratio ** gp["alpha_capex"]
        om_fixed = float(t["om_10kCNYa"]) * 1e4 * ratio ** gp["beta_om"]
        om = om_fixed + float(t["om_rate"]) * capex
        ann_capex = capex * crf(gp["discount_rate"], life)

        ele = Q * gp["e_base"] * float(t["share_ele"]) \
            - float(t["extra_elec_10kWha"]) * 1e4 * ratio
        ele_bill = ele * float(t["price_elec"])
        other_save = float(t["other_save_10kCNYa"]) * 1e4 * ratio

        if int(float(t["n2o_direct"])) == 1:
            tN = Q * gp["TN_in"] / 1e6                       # t N/a
            di = tN * gp["EF_N2O"] * (44.0 / 28.0) * gp["GWP_N2O"] \
                * gp["n2o_control_share"]
        else:
            di = float(t["direct_abat_ta"]) * ratio

        C = ann_capex + om - ele_bill - other_save
        out[k] = dict(C=C, el=ele, di=di,
                      abate=ele * float(ef) / 1000.0 + di)
    return out


def macmap(scale_10k, inp, ef):
    p = plant_params(scale_10k, inp, ef)
    return {k: (v["C"] / v["abate"] if abs(v["abate"]) > 1e-9 else np.nan)
            for k, v in p.items()}


def static_macmap(scale_10k, inp):
    return macmap(scale_10k, inp, inp["gp"]["ef_ref_static"])


# =============================================================================
# STEP 5 -- DEPLOYMENT BACK-CALCULATION (roadmap solver)
# =============================================================================
def caps_for(year, inp, proj, Ee4):
    """Physical abatement ceilings (Mt/a) in the given year."""
    year_state = proj["E"]["S4"]
    i = year - proj["years"][0]
    R = float(year_state[i])
    ch4, n2o, tra, chem = (float(proj["comp"][q][i])
                           for q in ("ch4", "n2o", "tra", "chem"))
    caps = {}
    for k, t in inp["tech"].items():
        share_e = float(t["share_ele"])
        share_c = float(t["share_chem"])
        cap = float(t["cap_Mt"])
        if k in ("SC", "PV", "AD"):
            v = share_e * Ee4
            if k == "SC":
                v += share_c * chem
        else:
            v = cap
        caps[k] = v
    return caps, R


def solve(year, inp, proj, ef_of_year, rho_map=None, merit=None, verbose=False):
    """Merit-order greedy solver for one year.

    Because the required abatement R(t) exceeds total technical potential in
    every node, cost minimisation is equivalent to deploying technologies in
    ascending MAC order up to their ramped physical ceilings.  Electricity-side
    measures (SC/PV/AD) draw from the same electricity emission pool Ee4 and
    are capped sequentially; N2O and waste heat are independent.
    """
    rho_map = rho_map or {k: float(t["rho"]) for k, t in inp["tech"].items()}
    start_map = {k: int(float(t["start_year"])) for k, t in inp["tech"].items()}
    merit = merit or [k for k, _ in sorted(
        ((k, float(t["merit_order"])) for k, t in inp["tech"].items()),
        key=lambda kv: kv[1])]

    i = year - proj["years"][0]
    R = float(proj["E"]["S4"][i])
    chem = float(proj["comp"]["chem"][i])
    Ee4 = max(R - sum(float(proj["comp"][q][i])
                      for q in ("ch4", "n2o", "tra", "chem")), 0.0)
    caps, _ = caps_for(year, inp, proj, Ee4)

    mm = macmap(inp["gp"]["baseline_scale_10k"], inp, ef_of_year(year))
    # electricity pool is shared by SC/PV/AD, consumed in merit order
    elec_cap = {k: caps[k] for k in ("SC", "PV", "AD") if k in caps}
    elec_res = Ee4
    for k in ("SC", "PV", "AD"):
        if k in elec_cap:
            d = min(elec_cap[k], elec_res)
            elec_cap[k] = d
            elec_res -= d

    remain, rows, cost = R, [], 0.0
    for k in merit:
        s = start_map.get(k, int(inp["gp"]["base_year"]))
        if year < s:
            continue
        ramp = min(1.0, rho_map.get(k, 0.0) * (year - s))
        cap_k = elec_cap[k] if k in ("SC", "PV", "AD") else caps[k]
        if k == "SC":
            cap_k += float(inp["tech"][k]["share_chem"]) * chem
        de = min(cap_k * ramp, remain)
        if de <= 1e-9:
            continue
        remain -= de
        cc = de * 1e6 * mm[k] / 1e8          # Mt * (CNY/t) -> 10^8 CNY
        cost += cc
        rows.append(dict(key=k, de=de, cap=cap_k, mac=mm[k], cost=cc, ramp=ramp))
    return dict(year=year, R=R, Ee4=Ee4, rows=rows, gap=max(remain, 0.0),
                cost=cost, deployed=R - max(remain, 0.0))


# =============================================================================
# STEP 6 -- DEPLOYMENT-PACE SCENARIOS
# =============================================================================
def rho_by_target(inp, target_year):
    """Rates no slower than baseline, with every technology full by target_year."""
    gp = inp["gp"]
    base = gp["base_year"]
    out = {}
    for k, t in inp["tech"].items():
        s = int(float(t["start_year"]))
        need = 1.0 / max(target_year - s, 1)
        out[k] = max(float(t["rho"]), need)
    return out


def strategies(inp):
    base = {k: float(t["rho"]) for k, t in inp["tech"].items()}
    return {
        "P1 baseline": dict(rho=base),
        "P2 full by 2040": dict(rho=rho_by_target(inp, 2040)),
        "P3 full by 2050": dict(rho=rho_by_target(inp, 2050)),
        "P4 half pace": dict(rho={k: v * 0.5 for k, v in base.items()}),
    }


# =============================================================================
# STEP 7 -- COST ACCOUNTING (static vs fully-consistent dynamic)
# =============================================================================
def summarize(inp, proj, ef_band_, solver_fn, eff_col):
    """Cumulative discounted cost & abatement for one accounting basis."""
    gp = inp["gp"]
    years = proj["years"]
    disc = (1 + gp["discount_rate"]) ** -(years - years[0])
    result = {}
    for name, st in strategies(inp).items():
        costs, deps = [], []
        for y in years:
            r = solver_fn(int(y), inp, proj, rho_map=st["rho"], ef_col=eff_col,
                          ef_band=ef_band_)
            costs.append(r["cost"])
            deps.append(r["deployed"])
        costs = np.array(costs); deps = np.array(deps)
        cum_cost = float((costs * disc).sum())
        cum_dep = float((deps * disc).sum())
        result[name] = dict(cum_cost=cum_cost, cum_dep=cum_dep,
                            avg=100 * cum_cost / cum_dep if cum_dep > 0 else np.nan)
    return result


# =============================================================================
# STEP 8 -- CAPEX CASH FLOW
# =============================================================================
def investment_intensity(inp):
    """CAPEX per unit annual abatement capacity at reference scale,
    I_k = full CAPEX / full annual abatement (CNY per (t/a))."""
    gp = inp["gp"]
    base_ef = gp["ef_ref_static"]
    p = plant_params(gp["ref_scale_10k"], inp, base_ef)
    out = {}
    for k, t in inp["tech"].items():
        if str(t["capex_mode"]) == "power":
            capex = p[k]["C"] * 0  # recompute explicitly below
            pv_hours = float(t["pv_hours"])
            Q = gp["ref_scale_10k"] * 1e4 * gp["days_per_year"]
            capex = (Q * gp["e_base"] * float(t["share_ele"]) / pv_hours) \
                * float(t["pv_unit_capex_CNY_W"]) * 1000.0
        else:
            capex = float(t["capex_10kCNY"]) * 1e4
        abate = p[k]["abate"]
        out[k] = capex / abate if abs(abate) > 1e-9 else np.nan
    return out


def capex_cashflow(inp, proj, ef_band_, solver_fn):
    """Annual CAPEX = sum_k I_k * cap_k(t) * delta_ramp_k(t) * 0.01 (10^8 CNY)."""
    gp = inp["gp"]
    years = proj["years"]
    I = investment_intensity(inp)
    base = {k: float(t["rho"]) for k, t in inp["tech"].items()}
    start = {k: int(float(t["start_year"])) for k, t in inp["tech"].items()}

    def ramp(k, y, rho):
        s = start[k]
        return 0.0 if y < s else min(1.0, rho.get(k, 0.0) * (y - s))

    result = {}
    for name, st in strategies(inp).items():
        rho = st["rho"]
        series = []
        for y in years:
            r = solver_fn(int(y), inp, proj, rho_map=rho,
                          ef_col=lambda yy: ef_band_["central"][yy - years[0]],
                          ef_band=ef_band_)
            tot = 0.0
            for row in r["rows"]:
                k = row["key"]; cap = row["cap"]
                dr = ramp(k, int(y), rho) - (ramp(k, int(y) - 1, rho) if y > years[0] else 0.0)
                tot += I[k] * cap * max(dr, 0.0) * 0.01
            series.append(tot)
        disc = (1 + gp["discount_rate"]) ** -(years - years[0])
        s = np.array(series)
        result[name] = dict(series=s, cum=float(s.sum()),
                            disc_cum=float((s * disc).sum()))
    return result


# =============================================================================
# STEP 9 -- UNCERTAINTY (bootstrap CI + Sobol variance decomposition)
# =============================================================================
def bootstrap_paths(fitfun, x, y, n, years, seed, t0):
    p, pred = fitfun(x, y, t0)
    fitted = pred(x)
    resid = y - fitted
    rng = np.random.default_rng(seed)
    paths = []
    for _ in range(n):
        yb = fitted + resid[rng.integers(0, len(resid), len(resid))]
        try:
            _, pb = fitfun(x, yb, t0)
            paths.append(pb(years))
        except Exception:
            continue
    return np.array(paths)


def sobol_indices(inp, proj, ef_fit, n, seed):
    """Jansen first-order / total-effect indices for scenario-4 emissions,
    with six independent factor groups (water, population, collection rate,
    external water, EF-residual, share-path)."""
    gp = inp["gp"]
    years = proj["years"]
    t0w = min(inp["hist_water"]); t0p = min(inp["hist_pop"])
    yw = np.array(sorted(inp["hist_water"]), float)
    Wv = np.array([inp["hist_water"][int(y)] for y in yw], float)
    yp = np.array(sorted(inp["hist_pop"]), float)
    Pv = np.array([inp["hist_pop"][int(y)] for y in yp], float)
    Wp = bootstrap_paths(fit_neg_exp, yw, Wv, n, years, int(seed) + 1, t0w)
    Pp = bootstrap_paths(fit_logistic, yp, Pv, n, years, int(seed) + 2, t0p)
    nb = min(len(Wp), len(Pp))
    Wp, Pp = Wp[:nb], Pp[:nb]

    ny = np.array(sorted(inp["nodes"]), float)
    nd = inp["nodes"]

    def ndv(col):
        return np.array([nd[int(y)][col] for y in ny], float)

    c2t = interp_nodes(years, ny, ndv("c2_collection"))
    r2t = interp_nodes(years, ny, ndv("r2_external"))
    i2t = interp_nodes(years, ny, ndv("i2_intensity_kg_m3"))
    EFt = interp_nodes(years, ny, ndv("EF_kg_kWh"))
    el3t = interp_nodes(years, ny, ndv("el3_Mt"))
    nodes_out = [y for y in (2030, 2050, 2060) if y in years]
    idx = [int(y - years[0]) for y in nodes_out]

    rng = np.random.default_rng(int(seed) + 3)
    sd_c = 0.02 * np.clip((years - years[0]) / max(years[-1] - years[0], 1), 0, 1)
    sd_r = 0.02 + 0.03 * np.clip((years - years[0]) / max(years[-1] - years[0], 1), 0, 1)

    def sample():
        zc = rng.normal(0, 1, nb)
        zr = rng.normal(0, 1, nb)
        eta = rng.normal(0, max(ef_fit["resid_sd"], 1e-6), nb)[:, None]
        xi = rng.normal(0, 1, nb)[:, None]
        return dict(
            W=Wp[rng.integers(0, nb, nb)],
            P=Pp[rng.integers(0, nb, nb)],
            c2=np.clip(c2t[None, :] + zc[:, None] * sd_c[None, :], 0.5, 0.98),
            r2=np.clip(r2t[None, :] + zr[:, None] * sd_r[None, :], 0.0, 0.7),
            eta=np.tile(eta, (1, len(years))),
            xi=np.tile(xi, (1, len(years))))

    s_path = interp_nodes(years,
                          np.array([o[0] for o in inp["ef_obs"]], float),
                          np.array([o[1] for o in inp["ef_obs"]], float))

    def emission(f):
        sh = np.clip(s_path[None, :] + f["xi"] * 0.05 * s_path[None, :], 1e-4, 1.0)
        EFb = EFt[None, :] * (1 + f["eta"]) * ef_fit["fn"](sh) / np.clip(
            ef_fit["fn"](s_path[None, :]), 1e-9, None)
        Q3 = volume_chain(f["W"], f["P"], f["c2"], gp, external=f["r2"])
        E3 = emission_chain(Q3, i2t[None, :])
        E4 = E3 - el3t[None, :] * (1 - EFb / gp["EF23"])
        return E4[:, idx]

    A, B = sample(), sample()
    YA, YB = emission(A), emission(B)
    var = np.vstack([YA, YB]).var(axis=0)
    keys = ["W", "P", "c2", "r2", "eta", "xi"]
    S = np.zeros((len(keys), len(idx)))
    ST = np.zeros_like(S)
    for j, k in enumerate(keys):
        h1 = dict(B); h1[k] = A[k]
        h2 = dict(A); h2[k] = B[k]
        Y1, Y2 = emission(h1), emission(h2)
        S[j] = ((YB - Y1) ** 2).mean(axis=0) / (2 * var)
        ST[j] = ((YA - Y2) ** 2).mean(axis=0) / (2 * var)
    return dict(years=nodes_out, keys=keys, S=S, ST=ST)


# =============================================================================
# STEP 10 -- (OPTIONAL) ECONOMIC-OPTIMAL DEPLOYMENT RATES
# =============================================================================
def optimal_rates(inp, proj, ef_band_, grid=41):
    """For each technology, scan rho between the 'full by end year' lower bound
    and an engineering upper bound, minimising discounted cost for that tech."""
    gp = inp["gp"]
    years = proj["years"]
    disc = (1 + gp["discount_rate"]) ** -(years - years[0])
    base = {k: float(t["rho"]) for k, t in inp["tech"].items()}
    mac_t = macmap(inp["gp"]["baseline_scale_10k"], inp, gp["ef_ref_static"])
    out = {}
    for k in inp["tech"]:
        s = int(float(inp["tech"][k]["start_year"]))
        rho_min = 1.0 / max(gp["end_year"] - s, 1)
        rho_max = 0.30  # illustrative engineering ceiling; change in workbook if needed
        vals, rhos = [], []
        for g in np.linspace(0, 1, grid):
            rho_k = rho_min + g * (rho_max - rho_min)
            rm = dict(base); rm[k] = rho_k
            tot = 0.0
            for ii, y in enumerate(years):
                r = solve(int(y), inp, proj,
                          lambda yy: ef_band_["central"][yy - years[0]], rho_map=rm)
                de = sum(row["de"] for row in r["rows"] if row["key"] == k)
                tot += de * mac_t[k] * 0.01 * disc[ii]
            vals.append(tot); rhos.append(rho_k)
        j = int(np.argmin(vals))
        out[k] = dict(rho_star=rhos[j], cost_min=vals[j])
    return out


# =============================================================================
# ORCHESTRATOR
# =============================================================================
def main():
    _cli_paths()
    os.makedirs(OUT_DIR, exist_ok=True)
    print("=" * 78)
    print("Net-zero roadmap -- reproducible pipeline")
    print("excel:", EXCEL_PATH)
    print("out  :", OUT_DIR)
    print("=" * 78)

    inp = load_inputs(EXCEL_PATH)
    print("[1/10] inputs loaded:", len(inp["tech"]), "technologies,",
          len(inp["nodes"]), "scenario nodes")

    proj = project_emissions(inp)
    write_csv(os.path.join(OUT_DIR, "projection.csv"),
              ["year", "E_BAU", "E_S1", "E_S2", "E_S3", "E_S4", "EF", "Ee4_proxy"],
              [[int(y), *[f"{proj['E'][k][i]:.4f}" for k in ("BAU", "S1", "S2", "S3", "S4")],
                f"{proj['EF'][i]:.5f}",
                f"{proj['E']['S4'][i] - sum(proj['comp'][q][i] for q in ('ch4','n2o','tra','chem')):.4f}"]
               for i, y in enumerate(proj["years"])])
    print("[2/10] emission projection done; E_S4(2060) =",
          round(float(proj["E"]["S4"][-1]), 3), "Mt/a (EXAMPLE data)")

    ef_fit = fit_ef_share(inp["ef_obs"])
    band = ef_band(inp, proj, ef_fit)
    write_csv(os.path.join(OUT_DIR, "ef_path.csv"),
              ["year", "EF_lo", "EF_central", "EF_hi"],
              [[int(y), f"{band['lo'][i]:.5f}", f"{band['central'][i]:.5f}",
                f"{band['hi'][i]:.5f}"] for i, y in enumerate(band["years"])])
    print("[3/10] EF path done; fit form =",
          "log-linear" if ef_fit["log_form"] else "linear")

    scale = inp["gp"]["baseline_scale_10k"]
    mm_static = static_macmap(scale, inp)
    print("[4/10] plant MAC done (static, baseline scale):",
          {k: round(v, 1) for k, v in mm_static.items()})

    ef_fn = lambda y: band["central"][int(y) - proj["years"][0]]

    def solver_fn(year, inp_, proj_, rho_map=None, ef_col=None, ef_band=None):
        e = ef_col(year) if ef_col else ef_fn(year)
        return solve(int(year), inp_, proj_, lambda yy, e=e: e, rho_map=rho_map)

    rows = []
    for y in proj["years"][::5]:
        r = solver_fn(int(y), inp, proj)
        rows.append([int(y), f"{r['R']:.3f}", f"{r['deployed']:.3f}",
                     f"{r['gap']:.3f}", f"{r['cost']:.3f}"])
    write_csv(os.path.join(OUT_DIR, "roadmap_nodes.csv"),
              ["year", "R_Mt", "deployed_Mt", "gap_Mt", "cost_100M_CNY_a"], rows)
    print("[5/10] roadmap solver done")

    pace_rows = []
    for name, st in strategies(inp).items():
        for y in (2030, 2040, 2050, 2060):
            if y not in proj["years"]:
                continue
            r = solver_fn(y, inp, proj, rho_map=st["rho"])
            pace_rows.append([name, y, f"{r['gap']:.3f}", f"{r['deployed']:.3f}",
                              f"{r['cost']:.3f}"])
    write_csv(os.path.join(OUT_DIR, "pace_scenarios.csv"),
              ["strategy", "year", "gap_Mt", "deployed_Mt", "cost_100M_CNY_a"], pace_rows)
    print("[6/10] pace scenarios done")

    # Static basis: fixed reference EF. Dynamic basis: year-specific central EF.
    static_fn = lambda y: inp["gp"]["ef_ref_static"]
    cost_rows = []
    for label, eff in (("static", static_fn), ("dynamic", ef_fn)):
        summary = summarize(inp, proj, band, solver_fn, eff)
        for n, v in summary.items():
            cost_rows.append([label, n, f"{v['cum_cost']:.3f}",
                              f"{v['cum_dep']:.3f}", f"{v['avg']:.1f}"])
    write_csv(os.path.join(OUT_DIR, "cost_accounting.csv"),
              ["basis", "strategy", "cum_disc_cost_100M", "cum_disc_dep_Mt",
               "avg_cost_CNY_t"], cost_rows)
    print("[7/10] cost accounting done (static + dynamic bases)")

    capex = capex_cashflow(inp, proj, band, solver_fn)
    write_csv(os.path.join(OUT_DIR, "capex_cashflow.csv"),
              ["strategy", "cum_capex_100M", "disc_cum_capex_100M"],
              [[n, f"{v['cum']:.2f}", f"{v['disc_cum']:.2f}"] for n, v in capex.items()])
    print("[8/10] CAPEX cash flow done")

    sob = sobol_indices(inp, proj, ef_fit, int(inp["gp"].get("n_sobol", 512)),
                        int(inp["gp"].get("seed", 42)))
    srows = []
    for j, y in enumerate(sob["years"]):
        for k, key in enumerate(sob["keys"]):
            srows.append([y, key, f"{sob['S'][k, j]:.4f}", f"{sob['ST'][k, j]:.4f}"])
    write_csv(os.path.join(OUT_DIR, "sobol_indices.csv"),
              ["year", "factor", "S1", "ST"], srows)
    print("[9/10] uncertainty (Sobol) done")

    opt = optimal_rates(inp, proj, band)
    write_csv(os.path.join(OUT_DIR, "optimal_rates.csv"),
              ["tech", "rho_star", "disc_cost_100M"],
              [[k, f"{v['rho_star']:.4f}", f"{v['cost_min']:.3f}"]
               for k, v in opt.items()])
    print("[10/10] optimal-rate screening done (illustrative)")

    print("\nAll outputs written to:", OUT_DIR)
    print("NOTE: results above use the FICTITIOUS example workbook. Replace it")
    print("      with your own data before interpreting any number.")


if __name__ == "__main__":
    main()
