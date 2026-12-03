"""統計工具：Newey-West t 值、多重檢驗校正、Deflated Sharpe。僅依賴 numpy。"""
from __future__ import annotations
import math
import numpy as np


def norm_sf(x: float) -> float:
    return 0.5 * math.erfc(x / math.sqrt(2))


def norm_cdf(x: float) -> float:
    return 1 - norm_sf(x)


def norm_ppf(p: float) -> float:
    """標準常態分位數（Acklam 近似，精度約 1e-9）。"""
    a = [-3.969683028665376e+01, 2.209460984245205e+02, -2.759285104469687e+02,
         1.383577518672690e+02, -3.066479806614716e+01, 2.506628277459239e+00]
    b = [-5.447609879822406e+01, 1.615858368580409e+02, -1.556989798598866e+02,
         6.680131188771972e+01, -1.328068155288572e+01]
    c = [-7.784894002430293e-03, -3.223964580411365e-01, -2.400758277161838e+00,
         -2.549732539343734e+00, 4.374664141464968e+00, 2.938163982698783e+00]
    d = [7.784695709041462e-03, 3.224671290700398e-01, 2.445134137142996e+00,
         3.754408661907416e+00]
    pl = 0.02425
    if p < pl:
        q = math.sqrt(-2 * math.log(p))
        return (((((c[0]*q+c[1])*q+c[2])*q+c[3])*q+c[4])*q+c[5]) / ((((d[0]*q+d[1])*q+d[2])*q+d[3])*q+1)
    if p > 1 - pl:
        return -norm_ppf(1 - p)
    q = p - 0.5
    r = q * q
    return (((((a[0]*r+a[1])*r+a[2])*r+a[3])*r+a[4])*r+a[5])*q / (((((b[0]*r+b[1])*r+b[2])*r+b[3])*r+b[4])*r+1)


def newey_west_t(x: np.ndarray, lags: int | None = None) -> tuple[float, float]:
    """對序列均值做 Newey-West 檢定，回傳 (t, 雙尾 p)。p 用常態近似。"""
    x = np.asarray(x, float)
    x = x[~np.isnan(x)]
    n = len(x)
    if n < 12:
        return float("nan"), float("nan")
    if lags is None:
        lags = int(np.floor(4 * (n / 100) ** (2 / 9)))
    e = x - x.mean()
    s = e @ e / n
    for k in range(1, lags + 1):
        w = 1 - k / (lags + 1)
        s += 2 * w * (e[k:] @ e[:-k]) / n
    se = math.sqrt(max(s, 1e-18) / n)
    t = x.mean() / se
    return t, 2 * norm_sf(abs(t))


def benjamini_hochberg(pvals: list[float], q: float = 0.05) -> list[bool]:
    """BH-FDR：回傳每個假說是否通過（與輸入同順序）。NaN 視為未通過。"""
    p = np.array([1.0 if np.isnan(v) else v for v in pvals])
    m = len(p)
    order = np.argsort(p)
    thresh = q * (np.arange(1, m + 1) / m)
    passed = p[order] <= thresh
    k = np.max(np.where(passed)[0]) + 1 if passed.any() else 0
    out = np.zeros(m, bool)
    out[order[:k]] = True
    return out.tolist()


def bonferroni(pvals: list[float], alpha: float = 0.05) -> list[bool]:
    m = len(pvals)
    return [(not np.isnan(v)) and v <= alpha / m for v in pvals]


def deflated_sharpe(sr: float, n_obs: int, n_trials: int, sr_var: float,
                    skew: float = 0.0, kurt: float = 3.0) -> float:
    """Bailey & López de Prado (2014)。sr 為單期（非年化）Sharpe，
    sr_var 為「所有試驗 Sharpe 的變異數」。回傳 SR 真實 > 0 的機率。"""
    if n_trials < 2 or n_obs < 3:
        return float("nan")
    g = 0.5772156649
    sr0 = math.sqrt(sr_var) * ((1 - g) * norm_ppf(1 - 1 / n_trials)
                               + g * norm_ppf(1 - 1 / (n_trials * math.e)))
    denom = math.sqrt(max(1 - skew * sr + (kurt - 1) / 4 * sr * sr, 1e-12))
    return norm_cdf((sr - sr0) * math.sqrt(n_obs - 1) / denom)
