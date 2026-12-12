"""
run_all.py -- reproduces every number and table of the paper and the slides.

Usage:   python run_all.py  path/to/psa_data_folder   [output_folder]

The data folder must hold the PSA files (names as downloaded from
https://psa.gov.ph/statistics/supply-and-use-input-output/tables; spaces,
underscores or %20 in the names are all fine):
  80-Industry Transaction Table, 2018.xlsx
  240-Industry Transaction Table, 2018.xlsx
  16-Industry Transaction Table, 2018.xlsx
  2012 Input-Output Tables - Transaction Table.xlsx
  2018 Input-Output Industry Classification.xlsx
  80-Industry Technical Coefficient Matrix, 2018.xlsx   (validation only)
  80-Industry Inverse Matrix, 2018.xlsx                 (validation only)
Requires numpy, scipy, pandas, matplotlib, openpyxl. Runtime about 1 minute.

Steps (each maps to an AI 211 syllabus topic):
  0  read the PSA tables, build cost recipes A, validate against PSA   (matrix multiplication)
  1  baseline price model (I - B)' y = a                               (Ax = b, LU)
  2  rounds, spectral radius, norms, condition numbers                 (eigenvalues, norms, SVD, conditioning)
  3  error bounds: textbook normwise vs our componentwise (APL) rule   (stability and conditioning)
  4  Monte Carlo on 2,000 disturbed tables                             (computational experiment)
  5  sensitivity of household prices by forward/backward solves        (Jacobians, backpropagation)
  6  policy scenarios by Sherman-Morrison                              (Sherman-Morrison-Woodbury)
  7  other tables: 2012, 240 and 16 industries                         (robustness)
  8  data/ files and two plain figures
"""
import sys, os, glob, re, time, timeit
import numpy as np, pandas as pd
from scipy.stats import kendalltau
import matplotlib; matplotlib.use("Agg")
import matplotlib.pyplot as plt
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from fuelio import *

DATA = sys.argv[1] if len(sys.argv) > 1 else "data_raw"
OUT = sys.argv[2] if len(sys.argv) > 2 else "outputs"
for d in ("tables", "figures", "data"): os.makedirs(os.path.join(OUT, d), exist_ok=True)
DELTA, N_MC, SIGMAS = 0.10, 2000, (0.05, 0.10, 0.20)
tab = lambda name: os.path.join(OUT, "tables", name)

def find(pattern):
    """Locate a PSA file whatever its spaces/%20/_ decorations."""
    key = re.sub(r"[^a-z0-9]", "", pattern.lower())
    for f in sorted(glob.glob(os.path.join(DATA, "*.xlsx"))):
        if key in re.sub(r"[^a-z0-9]", "", os.path.basename(f).lower().replace("%20", "").replace("%2c", "")):
            return f
    raise FileNotFoundError(pattern)

# ---- 0. data and validation
T80 = load_psa2018(find("80-Industry Transaction Table"), 80)
T240 = load_psa2018(find("240-Industry Transaction Table"), 240)
T16 = load_psa2018(find("16-Industry Transaction Table"), 16)
T12 = load_psa2012(find("2012 Input-Output Tables - Transaction Table"))
CL = load_classification(find("Input-Output Industry Classification"))
codes, names = np.array(T80["codes"]), np.array(T80["names"])
A80, v80 = coefficients(T80); m80 = import_shares(T80)
w80 = T80["hfce"] / T80["hfce"].sum()

def _psa_matrix(p, n=80):
    g = [list(r) for r in openpyxl.load_workbook(p, read_only=True, data_only=True).worksheets[0].iter_rows(values_only=True)]
    hi = next(i for i, r in enumerate(g) if len(r) > 1 and r[1] == "Description")
    return np.array([[float(g[hi + 1 + i][2 + j] or 0) for j in range(n)] for i in range(n)])
try:
    print("[0] max |A - A_PSA| = %.2e" % np.abs(A80 - _psa_matrix(find("80-Industry Technical Coefficient Matrix"))).max())
    print("[0] max |L - L_PSA| = %.2e" % np.abs(np.linalg.inv(np.eye(80) - A80) - _psa_matrix(find("80-Industry Inverse Matrix"))).max())
except FileNotFoundError:
    print("[0] PSA A/L files not found: validation skipped")

# ---- 1. baseline cost push (80 industries)
k = T80["codes"].index("36")                       # Coke and refined petroleum products
dpD, D = cost_push(A80, [k], [DELTA], m80)          # import-adjusted (baseline)
dpC, C = cost_push(A80, [k], [DELTA], None)         # competitive imports (upper bound)
R, a, B, y = D["R"], D["a"], D["B"], D["y"]; L = leontief(B); APL = apl(a, L); wR = w80[R]
pi = wR @ y
print("[1] household prices: direct %.3f%%, indirect %.3f%%, total %.3f%% (all inputs repriced: %.3f%%)"
      % (100 * w80[k] * DELTA, 100 * pi, 100 * (w80[k] * DELTA + pi), 100 * (w80[k] * DELTA + wR @ C["y"])))

# ---- 2. rounds, eigenvalues, norms, conditioning
rounds = propagation_rounds(a, B, 12) @ wR / pi
M = np.eye(len(B)) - B
print("[2] share of indirect effect by round 1..5:", np.round(rounds[:5], 3))
print("[2] spectral radius %.3f, ||B||_1 %.3f, kappa_1 %.2f, kappa_2 %.2f (from SVD), Skeel %.2f, max APL %.2f"
      % (np.max(np.abs(np.linalg.eigvals(B))), np.linalg.norm(B, 1), np.linalg.cond(M, 1),
         np.linalg.cond(M, 2), skeel_cond(B), np.nanmax(APL)))

# ---- 3. error bounds; our theorems checked numerically
h = 1e-6
el = (np.log(scaled_multiplier(a, B, 1 + h)) - np.log(scaled_multiplier(a, B, 1 - h))) / (2 * h)
print("[3] Thm 1 (elasticity = APL): max diff %.1e" % np.nanmax(np.abs(el - APL)))
print("[3] Thm 2 (Bauer-Skeel factor = APL): max diff %.1e" % np.nanmax(np.abs((L.T @ (B.T @ y + a)) / y - APL)))
rows = []
for eps in (0.01, 0.05, 0.10, 0.20, 0.30):
    lo, hi = monotone_bounds(a, B, eps); nb, kap = normwise_bound(a, B, eps)
    rows.append(dict(eps=eps, worst_up=np.max(hi / y - 1), worst_down=np.max(1 - lo / y), first_order=eps * np.nanmax(APL),
                     median_up=np.median(hi / y - 1), normwise_rel=nb,
                     normwise_implied_worst_sector=nb * np.max(np.abs(y)) / np.min(y), kappa1=kap))
T3 = pd.DataFrame(rows); T3.to_csv(tab("T3_error_bounds_vs_eps.csv"), index=False)
print("[3] at 1%% data error: textbook bound %.0f%% for the least exposed industry, ours %.1f%%"
      % (100 * T3.normwise_implied_worst_sector[0], 100 * T3.worst_up[0]))

# ---- 4. Monte Carlo (seeds fixed, so results repeat exactly)
MC = {s: monte_carlo(A80, [k], [DELTA], m80, w80, s, N_MC, seed=int(s * 1000)) for s in SIGMAS}
top10 = set(np.argsort(-y)[:10]); rows = []
for s, (Y, PI, RHO) in MC.items():
    vy, vpB, vpa = delta_method_var(a, B, wR, np.exp(s ** 2) - 1)
    rel_mc = Y.std(0) / y; rel_dm = np.sqrt(vy) / y
    taus = [kendalltau(y, r).statistic for r in Y]
    rows.append(dict(sigma=s, rho_max=RHO.max(), CPI_ind_mean=100 * PI.mean(), CPI_ind_p05=100 * np.percentile(PI, 5),
                     CPI_ind_p95=100 * np.percentile(PI, 95), CPI_relsd_MC=PI.std() / pi, CPI_relsd_delta=np.sqrt(vpB + vpa) / pi,
                     share_var_from_fuel_row=vpa / (vpa + vpB), sector_relsd_MC_median=np.median(rel_mc), sector_relsd_MC_max=rel_mc.max(),
                     sector_relsd_delta_median=np.median(rel_dm), delta_vs_MC_maxratio=np.max(rel_dm / rel_mc),
                     delta_vs_MC_minratio=np.min(rel_dm / rel_mc), kendall_tau_median=np.median(taus), kendall_tau_p05=np.percentile(taus, 5),
                     top10_overlap_mean=np.mean([len(top10 & set(np.argsort(-r)[:10])) / 10 for r in Y]),
                     top1_same=np.mean([np.argmax(r) == np.argmax(y) for r in Y])))
T4 = pd.DataFrame(rows); T4.to_csv(tab("T4_monte_carlo_summary.csv"), index=False)
print("[4] sigma 10%%: indirect household effect between %.3f%% and %.3f%% in 90%% of tables"
      % (T4.CPI_ind_p05[1], T4.CPI_ind_p95[1]))

Y10, Y20 = MC[0.10][0], MC[0.20][0]
ptop = lambda Ys: np.mean([np.isin(np.arange(len(R)), np.argsort(-r)[:10]) for r in Ys], axis=0)
lo10, hi10 = monotone_bounds(a, B, 0.10)
T2 = pd.DataFrame({"code": codes[R], "industry": names[R], "fuel_coef_a_kj": A80[k, R], "direct_pct": 100 * a, "total_D_pct": 100 * y,
                   "indirect_share": 1 - a / y, "total_C_pct": 100 * C["y"], "APL": APL,
                   "MC10_p05_pct": 100 * np.percentile(Y10, 5, axis=0), "MC10_p95_pct": 100 * np.percentile(Y10, 95, axis=0),
                   "MC10_relsd": Y10.std(0) / y, "worst_eps10_lo_pct": 100 * lo10, "worst_eps10_hi_pct": 100 * hi10,
                   "P_top10_sigma10": ptop(Y10), "P_top10_sigma20": ptop(Y20), "hfce_weight": wR, "output_mPHP": T80["x"][R]})
T2 = T2.sort_values("total_D_pct", ascending=False).reset_index(drop=True); T2.index += 1
T2.to_csv(tab("T2_sector_exposure_80.csv"), index_label="rank")

# ---- 5. sensitivity: elasticities (T5) and the backpropagation check (T8)
pi_s, yv, z, EB, Ea = cpi_sensitivity(a, B, wR)
ent = [("fuel row", f"fuel -> {names[R[i]][:40]}", Ea[i], A80[k, R[i]]) for i in np.argsort(-Ea)[:10]]
for f in np.argsort(-EB.ravel())[:10]:
    i, j = divmod(f, EB.shape[1])
    ent.append(("B", f"{names[R[i]][:30]} -> {names[R[j]][:30]}", EB[i, j], B[i, j]))
T5 = pd.DataFrame(ent, columns=["block", "coefficient", "elasticity", "value"]).sort_values("elasticity", ascending=False)
T5.to_csv(tab("T5_critical_coefficients.csv"), index=False)
allE = np.sort(np.concatenate([Ea[a > 0], EB[B > 0]]))[::-1]
print("[5] %d coefficients; the top 10 carry %.0f%% of the sensitivity" % (len(allE), 100 * allE[:10].sum() / allE.sum()))

_, G, zg = cpi_gradient(a, B, wR)                       # forward + backward solve
fd_rows = []
picks = [("B", i, j) for i, j in (divmod(f, B.shape[1]) for f in np.argsort(-EB.ravel())[:10])]
picks += [("fuel row", None, j) for j in np.argsort(-Ea)[:5]]
for blk, i, j in picks:
    hstep = 1e-6
    if blk == "B":
        Bp, Bm = B.copy(), B.copy(); Bp[i, j] += hstep; Bm[i, j] -= hstep
        fd = (wR @ np.linalg.solve((np.eye(len(B)) - Bp).T, a) - wR @ np.linalg.solve((np.eye(len(B)) - Bm).T, a)) / (2 * hstep)
        g, lab = G[i, j], f"{names[R[i]][:30]} -> {names[R[j]][:30]}"
    else:
        ap, am = a.copy(), a.copy(); ap[j] += hstep; am[j] -= hstep
        fd = (wR @ np.linalg.solve(M.T, ap) - wR @ np.linalg.solve(M.T, am)) / (2 * hstep)
        g, lab = zg[j], f"fuel -> {names[R[j]][:40]}"
    fd_rows.append(dict(block=blk, coefficient=lab, gradient_two_solves=g, gradient_finite_difference=fd, rel_diff=abs(g - fd) / abs(fd)))
T8 = pd.DataFrame(fd_rows); T8.to_csv(tab("T8_backprop_gradient_check.csv"), index=False)
print("[5] backprop-style gradient (2 solves) vs finite differences (%d solves for all): max rel diff %.1e"
      % (2 * (len(allE)) , T8.rel_diff.max()))

# ---- 6. policy scenarios by Sherman-Morrison (T6) and timing at 240 industries (T7)
food = list(R).index(T80["codes"].index("27"))
scen = []
for c in ("57", "58", "59", "60", "61", "49"):
    t = list(R).index(T80["codes"].index(c))
    ysm = sherman_morrison_row_scale(y, L, B, t, 0.20)        # others buy 20% less of industry t
    Bn = B.copy(); Bn[t] *= 0.8
    ydir = np.linalg.solve((np.eye(len(B)) - Bn).T, a)
    scen.append(dict(sector=names[R[t]], cpi_ind_new=100 * ysm @ wR, cpi_change_pct=100 * (ysm @ wR / pi - 1),
                     food_change_pct=100 * (ysm[food] / y[food] - 1), sm_vs_direct_maxrel=np.max(np.abs(ysm - ydir) / ydir),
                     cpi_change_pct_fuel_efficiency=-100 * 0.20 * Ea[t]))  # industry t uses 20% less fuel (exact: pi is linear in a)
T6 = pd.DataFrame(scen); T6.to_csv(tab("T6_sherman_morrison_scenarios.csv"), index=False)
print("[6] land transport: 20%% less fuel -> %.2f%%, 20%% less bought -> %.2f%%"
      % (T6.cpi_change_pct_fuel_efficiency[0], T6.cpi_change_pct[0]))

A240, _ = coefficients(T240); m240 = import_shares(T240)
cl80 = dict((r[0], r[1]) for r in CL)
f240 = [i for i, c in enumerate(T240["codes"]) if cl80[c] == "36"]
dp240, I240 = cost_push(A240, f240, [DELTA] * len(f240), m240)
B240, a240, y240 = I240["B"], I240["a"], I240["y"]; L240 = leontief(B240); t240 = 5
f_solve = lambda: np.linalg.solve((np.eye(len(B240)) - np.where(np.arange(len(B240))[:, None] == t240, 0.8 * B240, B240)).T, a240)
f_sm = lambda: sherman_morrison_row_scale(y240, L240, B240, t240, 0.2)
f_inv = lambda: np.linalg.inv(np.eye(len(B240)) - B240)
ts = {nm: min(timeit.repeat(f, number=50, repeat=5)) / 50 for nm, f in
      (("LU re-solve", f_solve), ("Sherman-Morrison", f_sm), ("full inverse", f_inv))}
pd.Series({nm: v * 1e6 for nm, v in ts.items()}, name=f"microseconds_n{len(B240)}").to_csv(tab("T7_timing_240.csv"))
print("[6] at n=%d: LU re-solve %.0f us, Sherman-Morrison %.0f us (timings vary by computer)"
      % (len(B240), 1e6 * ts["LU re-solve"], 1e6 * ts["Sherman-Morrison"]))

# ---- 7. other tables (T1)
A12, _ = coefficients(T12); m12 = import_shares(T12); w12 = T12["hfce"] / T12["hfce"].sum()
k12 = T12["names"].index("Petroleum and other fuel products")
dp12, I12 = cost_push(A12, [k12], [DELTA], m12)
w240 = T240["hfce"] / T240["hfce"].sum()
summ = []
for lab, T, w_, kk, I in (("2012 (65)", T12, w12, [k12], I12), ("2018 (80)", T80, w80, [k], D), ("2018 (240)", T240, w240, f240, I240)):
    Bq, aq, Rq = I["B"], I["a"], I["R"]; Lq = leontief(Bq); nB = np.linalg.norm(Bq, 1)
    cd = w_[kk].sum() * DELTA; ci = w_[Rq] @ I["y"]
    pi_q, yq, _, _, _ = cpi_sensitivity(aq, Bq, w_[Rq])
    summ.append(dict(table=lab, n=T["n"], fuel_cost_share_economy=T["Z"][kk].sum() / T["x"].sum(), fuel_hfce_weight=w_[kk].sum(),
                     cpi_direct=100 * cd, cpi_indirect=100 * ci, cpi_total=100 * (cd + ci),
                     avg_dp_output_weighted=100 * (T["x"][Rq] @ I["y"]) / T["x"][Rq].sum(),
                     rho_B=np.max(np.abs(np.linalg.eigvals(Bq))), norm1_B=nB, kappa1=np.linalg.cond(np.eye(len(Bq)) - Bq, 1),
                     kappa_bound=(1 + nB) / (1 - nB), APL_cpi=(yq @ Lq @ w_[Rq]) / pi_q, APL_max=np.nanmax(apl(aq, Lq))))
T1 = pd.DataFrame(summ); T1.to_csv(tab("T1_tables_conditioning_cpi.csv"), index=False)
A16, _ = coefficients(T16); w16 = T16["hfce"] / T16["hfce"].sum()
dp16, _ = cost_push(A16, [2], [DELTA * T80["x"][k] / T16["x"][2]], import_shares(T16))
print("[7] household total: 2012 %.2f%%, 2018/80 %.2f%%, 2018/240 %.2f%%, 16-industry proxy %.2f%%"
      % (T1.cpi_total[0], T1.cpi_total[1], T1.cpi_total[2], 100 * w16 @ dp16))
S = np.zeros((80, 240))
for j, c in enumerate(T240["codes"]): S[T80["codes"].index(cl80[c]), j] = 1
print("[7] aggregation S Z240 S' = Z80: max rel diff %.1e" % (np.abs(S @ T240["Z"] @ S.T - T80["Z"]).max() / T80["Z"].max()))

# ---- 8. data/ files and two plain figures (styled figures 1-4 are in figures/ of the project)
pd.DataFrame(A80, index=codes, columns=codes).to_csv(os.path.join(OUT, "data", "A_80_2018.csv"))
pd.DataFrame({"code": codes, "industry": names, "output": T80["x"], "value_added_share": v80, "import_share_m": m80,
              "hfce_weight": w80}).to_csv(os.path.join(OUT, "data", "sector_info_80_2018.csv"), index=False)
plt.rcParams.update({"font.size": 8, "axes.spines.top": False, "axes.spines.right": False, "savefig.dpi": 200, "savefig.bbox": "tight"})
top = T2.head(18).iloc[::-1]; yy = np.arange(len(top))
fig, ax = plt.subplots(figsize=(4.5, 3.9))
ax.barh(yy, top.direct_pct, color="#2f5d8a", height=0.7, label="Direct (own fuel bill)")
ax.barh(yy, top.total_D_pct - top.direct_pct, left=top.direct_pct, color="#9cc3e4", height=0.7, label="Indirect (through other inputs)")
ax.set_yticks(yy); ax.set_yticklabels([n[:32] for n in top.industry]); ax.set_xlabel("Price rise from a 10% fuel price rise (%)")
ax.legend(loc="lower right", fontsize=7); fig.savefig(os.path.join(OUT, "figures", "check_exposure.png")); plt.close(fig)
fig, ax = plt.subplots(figsize=(3.5, 2.6))
ax.semilogx(np.arange(1, len(allE) + 1), np.cumsum(allE) / allE.sum(), "-", color="#555")
ax.set_xlabel("Coefficients, ranked by importance"); ax.set_ylabel("Cumulative share of sensitivity")
fig.savefig(os.path.join(OUT, "figures", "check_sensitivity.png")); plt.close(fig)
print("done; outputs in", OUT)
