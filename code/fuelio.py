"""
fuelio.py -- Propagation of fuel-cost increases through Philippine industries:
a structured matrix sensitivity analysis of the PSA Input-Output Accounts.

AI 211 Computational Linear Algebra, group project.

Model (exogenous-price Leontief cost-push model)
-------------------------------------------------
Prices are normalised to 1. Sectors are split into X (shocked, exogenous:
refined petroleum) and R (all others). A change dp_X in the price of X
propagates to R as the row vector
        y' = dp_X' A_XR (I - B)^{-1},       B = A_RR (or its domestic part),
i.e. y solves the transposed system (I - B)' y = a with a = A_XR' dp_X.

Everything below is plain NumPy so that each linear-algebra step is visible.
"""
import numpy as np
import openpyxl

# ----------------------------------------------------------------- data ----
def _grid(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    return [list(r) for r in wb.worksheets[0].iter_rows(values_only=True)]

def _num(v):
    return float(v) if v not in (None, "") else 0.0

def load_psa2018(path, n):
    """Read a 2018 PSA n-industry transaction table (n = 16, 80 or 240)."""
    g = _grid(path)
    hi = next(i for i, r in enumerate(g) if len(r) > 1 and r[1] == "Description")
    r0 = hi + 1
    codes = [str(g[r0 + i][0]).strip() for i in range(n)]
    names = [str(g[r0 + i][1]).strip() for i in range(n)]
    Z = np.array([[_num(g[r0 + i][2 + j]) for j in range(n)] for i in range(n)])
    hdr = [str(c).strip() if c else "" for c in g[hi]]
    col = lambda h: np.array([_num(g[r0 + i][hdr.index(h)]) for i in range(n)])
    lab = {str(g[i][0]).strip(): i for i in range(r0 + n, len(g)) if g[i][0]}
    row = lambda k: np.array([_num(g[lab[k]][2 + j]) for j in range(n)])
    return dict(year=2018, n=n, codes=codes, names=names, Z=Z,
                x=col("Total Output"), x_in=row("TI"), va=row("TPI"),
                hfce=col("Household Final Consumption Expenditure"),
                exports=col("Exports of Goods and Services"),
                imports=col("Imports of Goods and Services"),
                tid=col("Total Intermediate Demand"), tfd=col("Total Final Demand"))

def load_psa2012(path, n=65):
    """Read the 2012 PSA 65-sector transaction table (industry technology)."""
    g = _grid(path)
    r0, c0 = 7, 3
    codes = [str(g[r0 + i][1]) for i in range(n)]
    names = [str(g[r0 + i][2]).strip() for i in range(n)]
    Z = np.array([[_num(g[r0 + i][c0 + j]) for j in range(n)] for i in range(n)])
    hdr = [str(c).strip() if c else "" for c in g[6]]
    col = lambda h: np.array([_num(g[r0 + i][hdr.index(h)]) for i in range(n)])
    lab = {str(g[i][1]).strip(): i for i in range(r0 + n, len(g)) if g[i][1] is not None}
    row = lambda k: np.array([_num(g[lab[k]][c0 + j]) for j in range(n)])
    x = row("TI")
    return dict(year=2012, n=n, codes=codes, names=names, Z=Z, x=x, x_in=x,
                x_use=col("Total Use at Purchasers Price"), va=row("TPI"),
                hfce=col("Household Final Consumption Expenditure"),
                exports=col("Exports"), imports=col("Imports"),
                tid=col("Total Intermediate Demand"), tfd=col("Final Demand"))

def load_classification(path):
    """240 -> 80 -> 16 concordance of the 2018 PSA IO industry classification."""
    g = _grid(path)
    hi = next(i for i, r in enumerate(g) if r[0] == "Code")
    c16 = c80 = None
    rows = []
    for r in g[hi + 1:]:
        if r[0]: c16 = str(r[0]).strip()
        if r[2]: c80 = str(r[2]).strip()
        if r[4]: rows.append((str(r[4]).strip(), c80, c16))
    return rows

# ---------------------------------------------------------- coefficients ----
def coefficients(T):
    """Technical coefficients A = Z diag(x)^-1 and value-added shares v."""
    A = T["Z"] / T["x"][None, :]
    v = T["va"] / T["x"]
    return A, v

def import_shares(T):
    """m_i = imports_i / domestic absorption_i, absorption = x - exports + imports."""
    absorption = T["x"] - T["exports"] + T["imports"]
    with np.errstate(divide="ignore", invalid="ignore"):
        m = np.where(absorption > 0, T["imports"] / absorption, 0.0)
    return np.clip(m, 0.0, 1.0)

# ---------------------------------------------------------- price model ----
def partition(A, X, m=None):
    """Return R, a (cost-push vector per unit shock of X) and propagation matrix B.

    m = None  -> competitive-import model (every input repriced; upper bound)
    m = array -> import-adjusted model (only the domestic share of non-shocked
                 inputs is repriced; shocked inputs repriced in full)."""
    n = A.shape[0]
    X = np.atleast_1d(X)
    R = np.setdiff1d(np.arange(n), X)
    Ap = A if m is None else (1.0 - m)[:, None] * A
    B = Ap[np.ix_(R, R)]
    return R, A[np.ix_(X, R)], B

def cost_push(A, X, dpX, m=None):
    """Full price-change vector for an exogenous price change dpX of sectors X."""
    R, AXR, B = partition(A, X, m)
    a = np.atleast_1d(dpX) @ AXR
    y = np.linalg.solve((np.eye(len(R)) - B).T, a)
    dp = np.zeros(A.shape[0]); dp[np.atleast_1d(X)] = dpX; dp[R] = y
    return dp, dict(R=R, a=a, B=B, y=y)

def leontief(B):
    return np.linalg.inv(np.eye(B.shape[0]) - B)

def propagation_rounds(a, B, K):
    """Rows c_k = a' B^k, k = 0..K: the k-th round of indirect cost push."""
    c = [a.copy()]
    for _ in range(K):
        c.append(c[-1] @ B)
    return np.array(c)

def apl(a, L):
    """Average propagation length from the shock to each sector:
    APL_j = sum_k (k+1) (a'B^k)_j / sum_k (a'B^k)_j = (a'L^2)_j / (a'L)_j."""
    y = a @ L
    with np.errstate(divide="ignore", invalid="ignore"):
        return np.where(y > 0, (y @ L) / y, np.nan)

# --------------------------------------------------- conditioning/bounds ----
def scaled_multiplier(a, B, t):
    """m(t) = t a'(I - tB)^{-1}: the multiplier when every coefficient is scaled by t."""
    return t * np.linalg.solve((np.eye(B.shape[0]) - t * B).T, a)

def monotone_bounds(a, B, eps):
    """Sharp componentwise bounds for coefficient errors |dA_ij| <= eps A_ij (Thm 2)."""
    return scaled_multiplier(a, B, 1 - eps), scaled_multiplier(a, B, 1 + eps)

def normwise_bound(a, B, eps):
    """Classical perturbation bound (Golub-Van Loan / Higham) for (I-B)' y = a
    with ||dB||_1 <= eps ||B||_1 and ||da||_inf <= eps ||a||_inf, in the inf-norm."""
    M = np.eye(B.shape[0]) - B
    kappa = np.linalg.norm(M, 1) * np.linalg.norm(np.linalg.inv(M), 1)  # = kappa_inf(M')
    r = eps * np.linalg.norm(B, 1) / np.linalg.norm(M, 1)
    return kappa * (r + eps) / (1 - kappa * r), kappa

def skeel_cond(B):
    """Skeel's componentwise condition number || |M^-1| |M| ||_inf of M = (I-B)'."""
    M = (np.eye(B.shape[0]) - B).T
    Mi = np.linalg.inv(M)
    return np.linalg.norm(np.abs(Mi) @ np.abs(M), np.inf)

# ------------------------------------------------------ rank-one sensitivity ----
def cpi_sensitivity(a, B, w_R):
    """pi = a'(I-B)^{-1} w_R (indirect CPI effect per unit shock).
    d pi / d B_ik = y_i z_k (rank one), d pi / d a_k = z_k,
    with y = L'a and z = L w_R. Returns pi, y, z and elasticity matrices."""
    L = leontief(B)
    y = a @ L
    z = L @ w_R
    pi = y @ w_R
    EB = B * np.outer(y, z) / pi
    Ea = a * z / pi
    return pi, y, z, EB, Ea

def cpi_gradient(a, B, w_R):
    """Gradient of pi = a (I-B)^{-1} w_R with respect to every entry of B and of a.

    One forward solve gives the prices y, one backward solve gives z (household
    weights carried back up the supply chain); then d pi / d B = y z' and
    d pi / d a = z. This is reverse-mode differentiation, the idea behind
    backpropagation in neural networks: all 6,083 derivatives from two solves."""
    M = np.eye(len(a)) - B
    y = np.linalg.solve(M.T, a)      # forward pass
    z = np.linalg.solve(M, w_R)      # backward pass
    return y @ w_R, np.outer(y, z), z

def delta_method_var(a, B, w_R, s2):
    """First-order variance of each y_j and of pi under independent
    multiplicative errors with variance s2 on every coefficient of a and B."""
    L = leontief(B)
    y = a @ L
    z = L @ w_R
    L2 = L * L
    var_y = s2 * (((y * y) @ (B * B)) @ L2 + (a * a) @ L2)
    var_pi_B = s2 * np.sum((B * np.outer(y, z)) ** 2)
    var_pi_a = s2 * np.sum((a * z) ** 2)
    return var_y, var_pi_B, var_pi_a

# ------------------------------------------------------------ Monte Carlo ----
def monte_carlo(A, X, dpX, m, w, sigma, N, seed=0):
    """Multiplicative log-normal errors (mean one) on every non-zero A_ij."""
    rng = np.random.default_rng(seed)
    nz = A > 0
    R = np.setdiff1d(np.arange(A.shape[0]), np.atleast_1d(X))
    Y = np.empty((N, len(R))); PI = np.empty(N); RHO = np.empty(N)
    for s in range(N):
        E = np.exp(sigma * rng.standard_normal(A.shape) - 0.5 * sigma ** 2)
        At = np.where(nz, A * E, 0.0)
        dp, info = cost_push(At, X, dpX, m)
        Y[s] = info["y"]
        PI[s] = w[R] @ info["y"]
        RHO[s] = np.max(np.abs(np.linalg.eigvals(info["B"])))
    return Y, PI, RHO

# ------------------------------------------------------- Sherman-Morrison ----
def sherman_morrison_row_scale(y, L, B, t, theta):
    """Price vector after scaling row t of B by (1-theta), i.e.
    B' = B - theta e_t b_t'.  (I-B')^{-1} = L - (theta L e_t)(b_t' L)/(1 + theta b_t' L e_t),
    so y'_new = y' - theta y_t (b_t' L) / (1 + theta b_t' L e_t).  O(n^2), no new inverse."""
    bL = B[t] @ L
    return y - theta * y[t] * bL / (1.0 + theta * bL[t])

def neumann_errors(a, B, K):
    """Relative 1-norm error of the k-term Neumann (round-by-round) sum, k = 1..K."""
    y = a @ leontief(B)
    s = np.zeros_like(a); c = a.copy(); err = []
    for _ in range(K):
        s = s + c; c = c @ B
        err.append(np.abs(y - s).sum() / np.abs(y).sum())
    return np.array(err)
