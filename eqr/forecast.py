"""Historical rules still used on past data: the effective tax rate for WACC."""
from __future__ import annotations

import numpy as np
import pandas as pd

ABS_CUTOFF = 0.10
MAD_K, MAD_FLOOR = 2.0, 0.0025
WEIGHTS = np.array([1, 2, 3, 4, 5], dtype=float)   # oldest -> newest
TAX_CLIP, TAX_FALLBACK = (0.0, 0.35), 0.21


def _weighted_median(x: np.ndarray, w: np.ndarray) -> float:
    o = np.argsort(x)
    cw = np.cumsum(w[o])
    return float(x[o][np.searchsorted(cw, cw[-1] / 2)])


def guarded_ratio(series, mode: str = "abs") -> tuple[float | None, bool]:
    """Returns (forecast ratio, outlier_flag). series: yearly ratios, oldest first.
    mode 'abs' = 10pp cutoff, 'mad' = 2 x median absolute deviation."""
    s = np.array([float(x) for x in series if x is not None and not pd.isna(x)
                  and np.isfinite(x)])
    if len(s) == 0:
        return None, False
    last = s[-1]
    prior = s[-6:-1]
    if len(prior) < 4:              # guard needs a real history (young companies: use last year)
        return float(last), False
    med = np.median(prior)
    if mode == "mad":
        cutoff = MAD_K * max(np.median(np.abs(prior - med)), MAD_FLOOR)
    else:
        cutoff = ABS_CUTOFF
    if abs(last - med) <= cutoff:
        return float(last), False
    tail = s[-5:]
    return _weighted_median(tail, WEIGHTS[-len(tail):]), True


def tax_rate(tax: pd.Series, pretax: pd.Series) -> tuple[float, str]:
    """Effective tax rate rule. Returns (rate, note)."""
    if len(pretax.dropna()) == 0 or pd.isna(pretax.iloc[-1]) or pretax.iloc[-1] <= 0:
        return TAX_FALLBACK, "latest year had a pre-tax loss or no data: 21% statutory rate"
    eff = (tax / pretax).where(pretax > 0)
    eff = eff.where((eff > -0.5) & (eff < 1.0))
    if pd.isna(eff.iloc[-1]):
        return TAX_FALLBACK, "no usable effective rate: 21% statutory rate"
    r, flag = guarded_ratio(eff.values)
    r = float(np.clip(r, *TAX_CLIP))
    return r, ("last year looked like an outlier: weighted median used" if flag
               else "last year's effective rate")

