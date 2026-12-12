# Propagation of Fuel-Cost Increases through Philippine Industries: A Structured Matrix Sensitivity Analysis

AI 211 Computational Linear Algebra for AI, group project. This folder holds everything: the PSA data, the code, every result table, the slides, the paper and three guides.

Slides in Canva: https://canva.link/9q2lcrms6kt54x1

Start with the three guides in `guides/`: the project pipeline (how the work flows from data to slides), the study guide (the method explained for non-specialists) and the slide guide (what each slide means). They are PDF copies of one shared Claude doc with three tabs.

## Contents

| Folder or file | What it is |
| --- | --- |
| `data_raw/` | The 13 PSA spreadsheets as downloaded (2018: 16, 80, 240 industries; 2012: 65 sectors; classification; PSA's own A and L for validation). |
| `data/` | Cleaned 80-industry cost-recipe matrix A and one row per industry (output, value-added share, import share, household weight). |
| `code/fuelio.py` | The toolbox: data loaders, price model, rounds and APL, error bounds, sensitivity and gradient, Monte Carlo, Sherman–Morrison. |
| `code/run_all.py` | Reproduces every table, T1–T8, in about 15 seconds. |
| `tables/` | Result tables T1–T8 (CSV), the source of every number in the slides and paper. |
| `figures/` | Figures 1–4 of the paper (PNG, 400 dpi). |
| `analysis_notebook.ipynb` | Record of the original analysis session, including the code that drew figures 1–4. |
| `slides/` | 18-slide deck (editable PowerPoint, speaker notes on every slide), a PDF copy, and `build_deck.py`, the python-pptx script that builds the deck. |
| `paper/` | `paper_preview.pdf` (reading copy), `latex/` (the LaTeX source: main.tex, refs.bib, figures, tables) and `AI211_Overleaf_Project.zip` (the same source, ready to upload to Overleaf: New Project, Upload Project; uses the LNCS class and splncs04 style). |
| `guides/` | Project pipeline, study guide and slide guide (PDF copies of the three tabs of the shared Claude doc). |

## Reproduce

```
pip install numpy scipy pandas matplotlib openpyxl
python code/run_all.py data_raw my_outputs
```

Expected console output:

```
[0] max |A - A_PSA| = 6.03e-09
[0] max |L - L_PSA| = 6.22e-09
[1] household prices: direct 0.192%, indirect 0.415%, total 0.607% (all inputs repriced: 0.683%)
[2] share of indirect effect by round 1..5: [0.621 0.238 0.09  0.032 0.012]
[2] spectral radius 0.509, ||B||_1 0.680, kappa_1 4.07, kappa_2 2.69 (from SVD), Skeel 2.81, max APL 3.67
[3] Thm 1 (elasticity = APL): max diff 6.2e-10
[3] Thm 2 (Bauer-Skeel factor = APL): max diff 1.8e-15
[3] at 1% data error: textbook bound 588% for the least exposed industry, ours 3.7%
[4] sigma 10%: indirect household effect between 0.392% and 0.440% in 90% of tables
[5] 6083 coefficients; the top 10 carry 52% of the sensitivity
[5] backprop-style gradient (2 solves) vs finite differences (12166 solves for all): max rel diff 2.2e-09
[6] land transport: 20% less fuel -> -3.56%, 20% less bought -> -1.43%
[6] at n=238: LU re-solve ... us, Sherman-Morrison ... us (timings vary by computer)
[7] household total: 2012 0.72%, 2018/80 0.61%, 2018/240 0.60%, 16-industry proxy 0.37%
[7] aggregation S Z240 S' = Z80: max rel diff 2.2e-16
```

Monte Carlo seeds are fixed, so `my_outputs/tables/*.csv` match `tables/*.csv` exactly, except T7 (timings depend on the computer; the paper reports the values in `tables/T7_timing_240.csv`). `run_all.py` also writes two plain check figures; the styled figures 1–4 were drawn in `analysis_notebook.ipynb`.

## Model in one line

For a fuel price change δ, the price rises y of all other industries solve (I − B)ᵀ y = δ A_XRᵀ, where B is the domestic (import-adjusted) part of the cost-recipe matrix among the non-fuel industries.

## Result tables

- T1: household effect and conditioning for the 2012 (65), 2018 (80) and 2018 (240) tables
- T2: all 79 industries: direct and total price rise (import-adjusted and all-inputs), APL, Monte Carlo band, P(top 10)
- T3: error bounds against the data error level ε (textbook normwise against our componentwise rule)
- T4: Monte Carlo summary for σ = 5, 10, 20%
- T5: the 20 coefficients with the largest elasticity of the household index
- T6: policy scenarios: logistics efficiency (Sherman–Morrison) and fuel efficiency
- T7: timing at n = 238 (LU re-solve, Sherman–Morrison, full inverse)
- T8: backpropagation-style gradient (two solves) against central finite differences

## Fit with the AI 211 syllabus

LU and Ax = b (weeks 1, 4); matrix powers, inverses and eigenvalues (weeks 4, 6); SVD (week 8); norms (week 9); stability, conditioning and Sherman–Morrison–Woodbury (weeks 10–11); Jacobians and backpropagation (weeks 12–13). The per-industry error rule (componentwise condition number = APL) extends the conditioning topic, as the weeks 16–17 project asks. Slide 17 maps each method to its week.

## Data source

Philippine Statistics Authority, 2018 Input–Output Accounts of the Philippines (released December 2021) and 2012 Input–Output Tables: https://psa.gov.ph/statistics/supply-and-use-input-output/tables
