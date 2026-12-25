"""Variance-based Sobol global sensitivity analysis using SciPy Saltelli/Jansen estimators.

References:
- Jansen MJW (1999) Computer Physics Communications 117(1-2): 35-43.
- Saltelli A et al. (2010) Computer Physics Communications 181(2): 259-270.
- Virtanen P et al. (2020) Nature Methods 17(3): 261-272.
"""

from __future__ import annotations

from concurrent.futures import ProcessPoolExecutor
import os

import numpy as np
import pandas as pd
from scipy.stats import sobol_indices, uniform

from .core_shell_pde import ModelParams, run_simulation


def _eval_single_point(args: tuple[np.ndarray, bool]) -> float:
    vec, include_d_scale = args
    p = ModelParams(
        alpha=float(vec[0]),
        w_c=float(vec[1]),
        w_b=float(vec[2]),
        urease_scale=float(10.0 ** vec[3]),
        temp_c=float(vec[4]),
        mesh_exp=float(vec[5]),
        d_scale=float(vec[6]) if include_d_scale else 1.0,
        t_end_h=72.0,
        n_cells=16,
    )
    res = run_simulation(p, eval_times_h=np.array([0.0, 24.0, 72.0]))
    return float(res["rel_72h_pct"])


def _eval_72h_release_batch(x_matrix: np.ndarray, include_d_scale: bool) -> np.ndarray:
    """Parallelized wrapper returning 72-h cumulative release (%) for Sobol design matrix.

    scipy.stats.sobol_indices passes x with shape (d, n_eval).
    """
    n_eval = x_matrix.shape[1]
    tasks = [(x_matrix[:, j].copy(), include_d_scale) for j in range(n_eval)]
    n_workers = max(1, min(os.cpu_count() or 1, 8))
    if n_workers > 1 and n_eval >= 32:
        with ProcessPoolExecutor(max_workers=n_workers) as pool:
            vals = list(pool.map(_eval_single_point, tasks, chunksize=max(1, n_eval // (n_workers * 4))))
        return np.asarray(vals, dtype=float)
    return np.asarray([_eval_single_point(t) for t in tasks], dtype=float)


def run_sobol_gsa(
    n_base: int = 128,
    include_d_scale: bool = True,
    seed: int = 2026,
) -> tuple[pd.DataFrame, dict[str, float]]:
    """Run Saltelli/Jansen Sobol GSA for 6-parameter or 7-parameter designs.

    Total PDE evaluations = n_base * (d + 2):
    - 6-parameter design (n_base=128): 1,024 PDE runs
    - 7-parameter design (n_base=128): 1,152 PDE runs
    """
    specs = [
        ("alpha", "Contraction sensitivity (alpha)", 0.0, 0.20),
        ("w_c", "Dry coating mass fraction (w_c)", 0.10, 0.15),
        ("w_b", "Borax fraction in shell (w_B)", 0.05, 0.10),
        ("log10_urease", "Soil urease activity (log10 scale)", np.log10(0.25), np.log10(3.0)),
        ("temp_c", "Floodwater temperature (T)", 25.0, 35.0),
        ("mesh_exp", "Mesh-size scaling exponent (m)", -0.75, -0.25),
    ]
    if include_d_scale:
        specs.append(("d_scale", "Flory-Rehner diffusivity uncertainty", 0.5, 2.0))

    dists = [uniform(loc=lo, scale=hi - lo) for _, _, lo, hi in specs]

    # Track evaluations for summary statistics
    all_outputs: list[np.ndarray] = []

    def func(x: np.ndarray) -> np.ndarray:
        vals = _eval_72h_release_batch(x, include_d_scale=include_d_scale)
        all_outputs.append(vals.copy())
        return vals

    rng = np.random.default_rng(seed)
    res = sobol_indices(func=func, n=n_base, dists=dists, method="saltelli_2010", rng=rng)
    ci = res.bootstrap(confidence_level=0.95, n_resamples=1000)

    y_cat = np.concatenate(all_outputs)
    rows = []
    for i, (key, label, lo, hi) in enumerate(specs):
        rows.append(
            {
                "parameter": key,
                "label": label,
                "low": lo,
                "high": hi,
                "S1": float(res.first_order[i]),
                "S1_ci_low": float(ci.first_order.confidence_interval.low[i]),
                "S1_ci_high": float(ci.first_order.confidence_interval.high[i]),
                "ST": float(res.total_order[i]),
                "ST_ci_low": float(ci.total_order.confidence_interval.low[i]),
                "ST_ci_high": float(ci.total_order.confidence_interval.high[i]),
            }
        )
    df = pd.DataFrame(rows).sort_values("ST", ascending=False).reset_index(drop=True)
    summary = {
        "n_params": len(specs),
        "n_base": n_base,
        "total_runs": int(n_base * (len(specs) + 2)),
        "mean_72h_pct": float(np.mean(y_cat)),
        "sd_72h_pct": float(np.std(y_cat, ddof=1)),
        "min_72h_pct": float(np.min(y_cat)),
        "max_72h_pct": float(np.max(y_cat)),
    }
    return df, summary
