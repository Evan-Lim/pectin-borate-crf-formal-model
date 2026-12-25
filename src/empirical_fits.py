"""Empirical release kinetic model fits (Korsmeyer-Peppas and Higuchi).

Evaluated over the standard 5%-60% cumulative release window (Ritger and Peppas 1987;
Lakshani et al. 2023).
"""

from __future__ import annotations

import numpy as np
from scipy.optimize import curve_fit


def _korsmeyer_peppas(t: np.ndarray, k: float, n: float) -> np.ndarray:
    return k * np.power(t, n)


def _higuchi(t: np.ndarray, k_h: float) -> np.ndarray:
    return k_h * np.sqrt(t)


def _r_squared(y_obs: np.ndarray, y_pred: np.ndarray) -> float:
    ss_res = float(np.sum((y_obs - y_pred) ** 2))
    ss_tot = float(np.sum((y_obs - np.mean(y_obs)) ** 2))
    return 1.0 - ss_res / ss_tot if ss_tot > 0.0 else float("nan")


def fit_empirical_models(
    t_h: np.ndarray,
    release_frac: np.ndarray,
    low_frac: float = 0.05,
    high_frac: float = 0.60,
) -> dict[str, float]:
    """Fit Korsmeyer-Peppas and Higuchi models to the active release window."""
    mask = (release_frac >= low_frac) & (release_frac <= high_frac) & (t_h > 0.0)
    if np.sum(mask) < 4:
        # Fallback for strongly throttled coatings that do not reach 60% by 168 h
        mask = (release_frac >= 0.01) & (release_frac <= high_frac) & (t_h > 0.0)

    t_fit = t_h[mask]
    y_fit = release_frac[mask]

    if len(t_fit) < 3:
        return {
            "kp_k": float("nan"),
            "kp_n": float("nan"),
            "kp_r2": float("nan"),
            "higuchi_k": float("nan"),
            "higuchi_r2": float("nan"),
            "n_points": int(len(t_fit)),
        }

    popt_kp, _ = curve_fit(
        _korsmeyer_peppas,
        t_fit,
        y_fit,
        p0=[0.01, 1.0],
        bounds=([1e-8, 0.05], [10.0, 3.0]),
        maxfev=10000,
    )
    y_kp = _korsmeyer_peppas(t_fit, *popt_kp)

    popt_h, _ = curve_fit(
        _higuchi,
        t_fit,
        y_fit,
        p0=[0.05],
        bounds=([1e-8], [10.0]),
        maxfev=10000,
    )
    y_h = _higuchi(t_fit, *popt_h)

    return {
        "kp_k": float(popt_kp[0]),
        "kp_n": float(popt_kp[1]),
        "kp_r2": _r_squared(y_fit, y_kp),
        "higuchi_k": float(popt_h[0]),
        "higuchi_r2": _r_squared(y_fit, y_h),
        "n_points": int(len(t_fit)),
    }
