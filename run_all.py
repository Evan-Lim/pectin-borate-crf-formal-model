"""Master reproducibility script for the pectin-RHA nanosilica-borate Formal Model.

Runs all verification checks, constitutive comparisons, contraction sweeps,
empirical kinetic fits, 6- and 7-parameter Sobol global sensitivity analyses,
tropical stress tests, and boron stoichiometry calculations, exporting all
CSV data tables and 300-DPI publication figures.
"""

from __future__ import annotations

import json
from pathlib import Path
import time

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.patches import FancyBboxPatch, Circle, FancyArrowPatch
import numpy as np
import pandas as pd

from src.boron_mass_balance import (
    build_boron_safety_table,
    microsite_urease_inhibition_check,
    seasonal_boron_loading,
)
from src.core_shell_pde import ModelParams, compute_geometry, run_simulation, shell_state_from_ph, structural_hindrance
from src.empirical_fits import fit_empirical_models
from src.sobol_gsa import run_sobol_gsa
from src.thermodynamics import (
    c_sat_urea,
    d0_urea_water,
    frac_borate,
    frac_nh3,
    pka_ammonium,
    pkb_boric_acid,
)

ROOT = Path(__file__).resolve().parent
RESULTS_DIR = ROOT / "results"
FIG_DIR = ROOT / "figures"
SUB_FIG_DIR = ROOT / "submission_files" / "figures"

RESULTS_DIR.mkdir(parents=True, exist_ok=True)
FIG_DIR.mkdir(parents=True, exist_ok=True)
SUB_FIG_DIR.mkdir(parents=True, exist_ok=True)

# Clean scientific Matplotlib styling (white background, legible fonts, no clutter)
plt.rcParams.update(
    {
        "font.family": "DejaVu Sans",
        "font.size": 8.5,
        "axes.titlesize": 9.5,
        "axes.labelsize": 8.5,
        "xtick.labelsize": 8.0,
        "ytick.labelsize": 8.0,
        "legend.fontsize": 7.5,
        "axes.spines.top": False,
        "axes.spines.right": False,
        "axes.linewidth": 0.8,
        "figure.facecolor": "white",
        "axes.facecolor": "white",
        "savefig.facecolor": "white",
        "savefig.dpi": 300,
    }
)

NAVY = "#1B4965"
TEAL = "#2A9D8F"
AMBER = "#D97706"
CRIMSON = "#B91C1C"
SLATE = "#475569"
LIGHT_BLUE = "#62B6CB"
PURPLE = "#6D28D9"


def save_fig(fig: plt.Figure, stem: str) -> None:
    """Save both 300-DPI PNG and vector SVG without outer borders."""
    for folder in (FIG_DIR, SUB_FIG_DIR):
        fig.savefig(folder / f"{stem}.png", dpi=300, bbox_inches="tight", pad_inches=0.06)
    fig.savefig(SUB_FIG_DIR / f"{stem}.svg", bbox_inches="tight", pad_inches=0.06)
    plt.close(fig)


def run_all_analyses() -> dict:
    t0 = time.time()
    summary: dict = {}

    # ------------------------------------------------------------------
    # 1. Grid convergence verification (N = 10, 20, 40, 80)
    # ------------------------------------------------------------------
    conv_rows = []
    for n_cells in (10, 20, 40, 80):
        res = run_simulation(ModelParams(alpha=0.10, n_cells=n_cells, t_end_h=168.0))
        conv_rows.append(
            {
                "n_cells": n_cells,
                "rel_24h_pct": res["rel_24h_pct"],
                "rel_72h_pct": res["rel_72h_pct"],
                "rel_168h_pct": res["rel_168h_pct"],
                "ph_72h": res["ph_72h"],
                "max_mass_err_pct": res["max_mass_err_pct"],
            }
        )
    df_conv = pd.DataFrame(conv_rows)
    df_conv.to_csv(RESULTS_DIR / "grid_convergence.csv", index=False)
    summary["grid_convergence"] = conv_rows

    # ------------------------------------------------------------------
    # 2. Thermodynamics table (25, 30, 35 C)
    # ------------------------------------------------------------------
    thermo_rows = []
    for tc in (25.0, 30.0, 35.0):
        thermo_rows.append(
            {
                "temp_c": tc,
                "pka_nh4": pka_ammonium(tc),
                "frac_nh3_ph9_pct": frac_nh3(9.0, tc) * 100.0,
                "pkb_boric": pkb_boric_acid(tc),
                "frac_borate_ph9_pct": frac_borate(9.0, tc) * 100.0,
                "d0_m2_s": d0_urea_water(tc),
                "c_sat_kg_m3": c_sat_urea(tc),
            }
        )
    pd.DataFrame(thermo_rows).to_csv(RESULTS_DIR / "thermodynamics_reference.csv", index=False)
    summary["thermodynamics"] = thermo_rows

    # ------------------------------------------------------------------
    # 3. Constitutive law comparison (moving vs fixed thickness)
    # ------------------------------------------------------------------
    const_rows = []
    null_res_30 = run_simulation(ModelParams(alpha=0.0, constitutive_law="lustig_peppas", t_end_h=168.0))
    null_72 = float(null_res_30["rel_72h_pct"])
    for law in ("lustig_peppas", "ogston", "steric"):
        for fixed_th in (False, True):
            for alpha in (0.0, 0.05, 0.10, 0.15):
                res = run_simulation(
                    ModelParams(
                        alpha=alpha,
                        constitutive_law=law,
                        fixed_thickness=fixed_th,
                        t_end_h=72.0,
                    )
                )
                red_pct = (null_72 - res["rel_72h_pct"]) / null_72 * 100.0
                const_rows.append(
                    {
                        "law": law,
                        "fixed_thickness": fixed_th,
                        "alpha": alpha,
                        "rel_24h_pct": res["rel_24h_pct"],
                        "rel_72h_pct": res["rel_72h_pct"],
                        "reduction_vs_null_pct": red_pct,
                        "f_v_72h": res["f_v_72h"],
                        "d_eff_72h": res["d_eff_72h"],
                    }
                )
    df_const = pd.DataFrame(const_rows)
    df_const.to_csv(RESULTS_DIR / "constitutive_comparison.csv", index=False)

    # Also test open hydrogel regime (phi_p0 = 0.10, xi_0 = 7.5 nm)
    open_null = run_simulation(ModelParams(alpha=0.0, phi_p0=0.10, xi_0=7.5e-9, constitutive_law="lustig_peppas", t_end_h=72.0))
    open_a10_lp = run_simulation(ModelParams(alpha=0.10, phi_p0=0.10, xi_0=7.5e-9, constitutive_law="lustig_peppas", t_end_h=72.0))
    open_a10_st = run_simulation(ModelParams(alpha=0.10, phi_p0=0.10, xi_0=7.5e-9, constitutive_law="steric", t_end_h=72.0))
    summary["open_hydrogel_check"] = {
        "null_72h_pct": open_null["rel_72h_pct"],
        "lp_a10_72h_pct": open_a10_lp["rel_72h_pct"],
        "lp_a10_red_pct": (open_null["rel_72h_pct"] - open_a10_lp["rel_72h_pct"]) / open_null["rel_72h_pct"] * 100.0,
        "steric_a10_72h_pct": open_a10_st["rel_72h_pct"],
        "steric_a10_red_pct": (open_null["rel_72h_pct"] - open_a10_st["rel_72h_pct"]) / open_null["rel_72h_pct"] * 100.0,
    }

    # ------------------------------------------------------------------
    # 4. Contraction sensitivity sweep (alpha = -0.10 to +0.20)
    # ------------------------------------------------------------------
    alphas = [-0.10, -0.05, 0.00, 0.05, 0.08, 0.10, 0.12, 0.15, 0.20]
    sweep_rows = []
    sweep_curves: dict[float, dict] = {}
    for a in alphas:
        res = run_simulation(ModelParams(alpha=a, t_end_h=168.0))
        fits = fit_empirical_models(res["t_h"], res["release_frac"])
        red_pct = (null_72 - res["rel_72h_pct"]) / null_72 * 100.0
        sweep_curves[a] = res
        sweep_rows.append(
            {
                "alpha": a,
                "f_v_72h": res["f_v_72h"],
                "ph_72h": res["ph_72h"],
                "d_eff_72h_e13": res["d_eff_72h"] * 1e13,
                "rel_24h_pct": res["rel_24h_pct"],
                "rel_72h_pct": res["rel_72h_pct"],
                "rel_168h_pct": res["rel_168h_pct"],
                "reduction_72h_pct": red_pct,
                "t_lag_2pct_h": res["t_lag_2pct_h"],
                "t50_h": res["t50_h"],
                "kp_n": fits["kp_n"],
                "kp_k": fits["kp_k"],
                "kp_r2": fits["kp_r2"],
                "higuchi_r2": fits["higuchi_r2"],
                "max_mass_err_pct": res["max_mass_err_pct"],
            }
        )
    df_sweep = pd.DataFrame(sweep_rows)
    df_sweep.to_csv(RESULTS_DIR / "alpha_sweep.csv", index=False)

    # Fixed external pH 9.0 lag time check (buffered assay comparison)
    fixed_ph65 = run_simulation(ModelParams(alpha=0.10, fixed_ph=6.5, t_end_h=168.0))
    fixed_ph90 = run_simulation(ModelParams(alpha=0.10, fixed_ph=9.0, t_end_h=168.0))
    summary["fixed_ph_assay"] = {
        "ph65_t_lag_2pct_h": fixed_ph65["t_lag_2pct_h"],
        "ph90_t_lag_2pct_h": fixed_ph90["t_lag_2pct_h"],
        "ph65_rel_72h_pct": fixed_ph65["rel_72h_pct"],
        "ph90_rel_72h_pct": fixed_ph90["rel_72h_pct"],
    }

    # ------------------------------------------------------------------
    # 5. Tropical stress testing (urease, temperature, delta_pKB, mesh_exp)
    # ------------------------------------------------------------------
    stress_rows = []
    for u_scale in (0.25, 1.0, 3.0):
        for tc in (25.0, 30.0, 35.0):
            r_null = run_simulation(ModelParams(alpha=0.0, urease_scale=u_scale, temp_c=tc, t_end_h=168.0))
            r_a10 = run_simulation(ModelParams(alpha=0.10, urease_scale=u_scale, temp_c=tc, t_end_h=168.0))
            red = (r_null["rel_72h_pct"] - r_a10["rel_72h_pct"]) / r_null["rel_72h_pct"] * 100.0
            stress_rows.append(
                {
                    "urease_scale": u_scale,
                    "temp_c": tc,
                    "null_72h_pct": r_null["rel_72h_pct"],
                    "a10_72h_pct": r_a10["rel_72h_pct"],
                    "reduction_72h_pct": red,
                    "a10_ph_72h": r_a10["ph_72h"],
                    "a10_fv_72h": r_a10["f_v_72h"],
                    "a10_t50_h": r_a10["t50_h"],
                }
            )
    df_stress = pd.DataFrame(stress_rows)
    df_stress.to_csv(RESULTS_DIR / "tropical_stress_tests.csv", index=False)

    # Apparent pKB shift check & mesh exponent check
    pkb_rows = []
    for dpkb in (0.0, -0.5, -1.0):
        r = run_simulation(ModelParams(alpha=0.10, delta_pkb=dpkb, t_end_h=72.0))
        red = (null_72 - r["rel_72h_pct"]) / null_72 * 100.0
        pkb_rows.append({"delta_pkb": dpkb, "rel_72h_pct": r["rel_72h_pct"], "reduction_72h_pct": red})
    summary["delta_pkb_check"] = pkb_rows

    m_rows = []
    for m_exp in (-0.25, -1.0 / 3.0, -0.50, -0.75):
        r = run_simulation(ModelParams(alpha=0.10, mesh_exp=m_exp, t_end_h=72.0))
        m_rows.append({"mesh_exp": m_exp, "rel_72h_pct": r["rel_72h_pct"]})
    summary["mesh_exp_check"] = m_rows

    # ------------------------------------------------------------------
    # 6. 2D formulation design map (w_c in [10, 15%], w_B in [5, 10%])
    # ------------------------------------------------------------------
    wc_grid = np.linspace(0.10, 0.15, 11)
    wb_grid = np.linspace(0.05, 0.10, 11)
    red_grid = np.zeros((len(wb_grid), len(wc_grid)))
    rel_grid = np.zeros((len(wb_grid), len(wc_grid)))
    b200_grid = np.zeros((len(wb_grid), len(wc_grid)))
    for j, wc in enumerate(wc_grid):
        r_null_wc = run_simulation(ModelParams(alpha=0.0, w_c=float(wc), w_b=0.08, t_end_h=72.0))["rel_72h_pct"]
        for i, wb in enumerate(wb_grid):
            r_wc_wb = run_simulation(ModelParams(alpha=0.10, w_c=float(wc), w_b=float(wb), t_end_h=72.0))["rel_72h_pct"]
            rel_grid[i, j] = r_wc_wb
            red_grid[i, j] = (r_null_wc - r_wc_wb) / r_null_wc * 100.0
            b200_grid[i, j] = seasonal_boron_loading(200.0, float(wc), float(wb), "decahydrate")["b_kg_ha"]

    # ------------------------------------------------------------------
    # 7. Sobol Global Sensitivity Analysis (6-param & 7-param, n_base=512)
    # ------------------------------------------------------------------
    print("Running 6-parameter Sobol GSA (4,096 PDE runs, n_base=512)...")
    df_gsa6, sum_gsa6 = run_sobol_gsa(n_base=512, include_d_scale=False, seed=2026)
    df_gsa6.to_csv(RESULTS_DIR / "sobol_gsa_6param.csv", index=False)

    print("Running 7-parameter Sobol GSA (4,608 PDE runs, n_base=512)...")
    df_gsa7, sum_gsa7 = run_sobol_gsa(n_base=512, include_d_scale=True, seed=2026)
    df_gsa7.to_csv(RESULTS_DIR / "sobol_gsa_7param.csv", index=False)

    summary["gsa6_summary"] = sum_gsa6
    summary["gsa7_summary"] = sum_gsa7

    # ------------------------------------------------------------------
    # 8. Boron stoichiometry & microsite urease-inhibition confounder
    # ------------------------------------------------------------------
    df_boron = build_boron_safety_table()
    df_boron.to_csv(RESULTS_DIR / "boron_safety_matrix.csv", index=False)
    ms_check = microsite_urease_inhibition_check()
    summary["microsite_boron_check"] = ms_check

    # ------------------------------------------------------------------
    # 9. Generate all 5 300-DPI publication figures
    # ------------------------------------------------------------------
    print("Generating Figures 1-5 at 300 DPI...")
    make_figure_1()
    make_figure_2(df_const)
    make_figure_3(sweep_curves, df_sweep)
    make_figure_4(df_gsa7, wc_grid, wb_grid, red_grid, b200_grid)
    make_figure_5(df_stress, df_boron)

    summary["runtime_s"] = round(time.time() - t0, 2)
    with open(RESULTS_DIR / "simulation_summary.json", "w") as f:
        json.dump(summary, f, indent=2)

    print(f"All simulations and figures completed in {summary['runtime_s']} s.")
    return summary


# ======================================================================
# FIGURE BUILDERS (strictly designed for zero overlap, crisp print legibility)
# ======================================================================


def make_figure_1() -> None:
    """Figure 1: Spherical core-shell FVM geometry (A) and process coupling diagram (B)."""
    fig = plt.figure(figsize=(7.2, 3.7))
    gs = fig.add_gridspec(1, 2, width_ratios=[1.0, 1.42], wspace=0.08)

    # Panel A: Concentric spherical geometry and FVM cells
    ax = fig.add_subplot(gs[0, 0])
    ax.set_aspect("equal")
    ax.set_xlim(-1.60, 1.60)
    ax.set_ylim(-1.42, 1.68)
    ax.axis("off")

    c_ms = Circle((0, -0.06), 1.04, facecolor="#E0F2FE", edgecolor=LIGHT_BLUE, linestyle="--", linewidth=1.1, zorder=1)
    c_sh = Circle((0, -0.06), 0.77, facecolor="#CCFBF1", edgecolor=TEAL, linewidth=1.35, zorder=2)
    for r_ring in (0.56, 0.63, 0.70):
        ax.add_patch(Circle((0, -0.06), r_ring, fill=False, edgecolor=TEAL, linewidth=0.55, linestyle=":", zorder=3))
    c_core = Circle((0, -0.06), 0.48, facecolor="#FEF3C7", edgecolor=AMBER, linewidth=1.35, zorder=4)
    for patch in (c_ms, c_sh, c_core):
        ax.add_patch(patch)

    ax.text(0, 0.08, "Solid urea\ncore", ha="center", va="center", fontsize=6.5, fontweight="bold", color="#92400E", zorder=5)
    ax.text(0, -0.15, r"$C = C_{\mathrm{sat}}(T)$", ha="center", va="center", fontsize=6.1, color="#92400E", zorder=5)
    ax.text(0, -0.30, r"$r_{\mathrm{c}} = 1.5$ mm", ha="center", va="center", fontsize=5.9, color="#92400E", zorder=5)

    ax.annotate(
        "Deforming shell\n" + r"$\delta(t)$, $\eta \in [0, 1]$",
        xy=(0.62, 0.24), xytext=(0.82, 1.18),
        ha="center", va="center", fontsize=6.3, color="#0F766E", fontweight="bold",
        arrowprops=dict(arrowstyle="->", color="#0F766E", lw=0.9),
    )
    ax.annotate(
        "External microsite\n" + r"$L_{\mathrm{ms}} = 0.5$ mm" + "\n(soil urease)",
        xy=(-0.86, 0.26), xytext=(-0.78, 1.18),
        ha="center", va="center", fontsize=6.2, color=NAVY,
        arrowprops=dict(arrowstyle="->", color=NAVY, lw=0.9),
    )
    ax.annotate(
        "Urea efflux\n" + r"$Q_N$",
        xy=(0.94, -0.45), xytext=(1.12, -1.04),
        ha="center", va="center", fontsize=6.3, color=CRIMSON, fontweight="bold",
        arrowprops=dict(arrowstyle="<-", color=CRIMSON, lw=1.0),
    )
    ax.text(0.0, -1.32, r"FVM cells ($N = 20$), exact $\sum m_i$ conservation", ha="center", va="center", fontsize=6.2, color=SLATE)
    ax.text(-1.56, 1.64, "A", fontsize=11, fontweight="bold", ha="left", va="top")

    # Panel B: Process coupling flowchart (generous inner padding, zero border collisions)
    ax2 = fig.add_subplot(gs[0, 1])
    ax2.set_xlim(0.0, 11.6)
    ax2.set_ylim(0.0, 10.8)
    ax2.axis("off")

    boxes = [
        (1.05, 7.75, 4.75, 1.85, "#FEF3C7", AMBER, "1. Spherical FVM diffusion", r"$Q_N$ across $r \in [r_{\mathrm{c}}, r_{\mathrm{c}}+\delta(t)]$"),
        (6.60, 7.75, 4.75, 1.85, "#E0F2FE", NAVY, "2. External urease kinetics", r"$R_{\mathrm{u}}(C_{\mathrm{ext}}, \mathrm{pH}, T)$ in $V_{\mathrm{ms}}$"),
        (6.60, 4.50, 4.75, 1.85, "#EDE9FE", PURPLE, "3. Alkalinity & buffering", r"$\mathrm{pH}: 6.5 \rightarrow 9.0$ ($\beta_{\mathrm{soil}} + \beta_{\mathrm{borate}}$)"),
        (1.05, 4.50, 4.75, 1.85, "#CCFBF1", TEAL, "4. Borate & volume shift", r"$f_{\mathrm{B(OH)_4^-}}(\mathrm{pH}, T) \rightarrow f_V(\alpha, w_{\mathrm{B}})$"),
        (1.65, 0.85, 8.95, 2.00, "#FEE2E2", CRIMSON, "5. Competing transport feedback", r"Free-volume collapse ($D_{\mathrm{eff}}\downarrow$) vs. radial thinning ($\delta\downarrow$)"),
    ]
    for x, y, w, h, fc, ec, title, sub in boxes:
        rect = FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.12,rounding_size=0.25", facecolor=fc, edgecolor=ec, linewidth=1.1)
        ax2.add_patch(rect)
        ax2.text(x + w / 2, y + h * 0.66, title, ha="center", va="center", fontsize=6.0, fontweight="bold", color="#0F172A")
        ax2.text(x + w / 2, y + h * 0.28, sub, ha="center", va="center", fontsize=5.6, color="#334155")

    arrow_kw = dict(arrowstyle="-|>,head_length=0.40,head_width=0.20", color=SLATE, lw=1.1)
    ax2.annotate("", xy=(6.44, 8.68), xytext=(5.96, 8.68), arrowprops=arrow_kw)
    ax2.annotate("", xy=(8.98, 6.51), xytext=(8.98, 7.59), arrowprops=arrow_kw)
    ax2.annotate("", xy=(5.96, 5.42), xytext=(6.44, 5.42), arrowprops=arrow_kw)
    ax2.annotate("", xy=(4.00, 3.01), xytext=(3.42, 4.34), arrowprops=arrow_kw)

    ax2.plot([1.50, 0.44, 0.44], [1.85, 1.85, 8.68], color=CRIMSON, lw=1.2)
    ax2.annotate("", xy=(0.90, 8.68), xytext=(0.42, 8.68), arrowprops=dict(arrowstyle="-|>,head_length=0.40,head_width=0.20", color=CRIMSON, lw=1.2))
    ax2.text(0.16, 5.25, "Negative feedback", rotation=90, ha="center", va="center", fontsize=6.2, fontweight="bold", color=CRIMSON)
    ax2.text(0.05, 10.65, "B", fontsize=11, fontweight="bold", ha="left", va="top")

    save_fig(fig, "fig1_model_architecture")


def make_figure_2(df_const: pd.DataFrame) -> None:
    """Figure 2: Thermodynamic speciation (A), D_eff laws vs pH (B), and contraction-thinning trade-off (C)."""
    fig, axes = plt.subplots(1, 3, figsize=(6.8, 2.65))
    plt.subplots_adjust(wspace=0.35)

    # Panel A: Speciation curves at 25 and 35 C
    ax = axes[0]
    ph_arr = np.linspace(6.0, 10.0, 200)
    ax.plot(ph_arr, frac_nh3(ph_arr, 25.0) * 100, color=NAVY, lw=1.5, label=r"$\mathrm{NH_3}$ (25 °C)")
    ax.plot(ph_arr, frac_nh3(ph_arr, 35.0) * 100, color=NAVY, lw=1.5, ls="--", label=r"$\mathrm{NH_3}$ (35 °C)")
    ax.plot(ph_arr, frac_borate(ph_arr, 25.0) * 100, color=TEAL, lw=1.5, label=r"$\mathrm{B(OH)_4^-}$ (25 °C)")
    ax.plot(ph_arr, frac_borate(ph_arr, 35.0) * 100, color=TEAL, lw=1.5, ls="--", label=r"$\mathrm{B(OH)_4^-}$ (35 °C)")
    ax.axvspan(6.5, 9.0, color="#FEF3C7", alpha=0.45, zorder=0)
    ax.set_xlabel("Microsite pH")
    ax.set_ylabel("Equilibrium species (%)")
    ax.set_xlim(6.0, 10.0)
    ax.set_ylim(0, 102)
    ax.legend(frameon=False, loc="upper left", fontsize=6.4, handlelength=1.8)
    ax.text(-0.26, 1.11, "A", transform=ax.transAxes, fontsize=10.5, fontweight="bold", va="top")

    # Panel B: Relative D_eff / D_eff0 vs pH at alpha = 0.10, 30 C
    ax = axes[1]
    ph_eval = np.linspace(6.5, 9.2, 100)
    law_styles = [
        ("lustig_peppas", "Lustig–Peppas", NAVY, "-"),
        ("ogston", "Ogston", AMBER, "--"),
        ("steric", "Steric exp", CRIMSON, ":"),
    ]
    for law, lbl, col, ls in law_styles:
        p = ModelParams(alpha=0.10, constitutive_law=law, temp_c=30.0)
        geom = compute_geometry(p)
        h_0 = structural_hindrance(p.phi_p0, p.xi_0, geom["phi_sio2_dry"] * p.phi_p0, p)
        d_base = shell_state_from_ph(6.5, p, geom, h_0)[4]
        ratios = [shell_state_from_ph(float(phv), p, geom, h_0)[4] / d_base for phv in ph_eval]
        ax.plot(ph_eval, ratios, color=col, lw=1.6, ls=ls, label=lbl)
    ax.set_xlabel("Shell pH")
    ax.set_ylabel(r"$D_{\mathrm{eff}} / D_{\mathrm{eff},0}$")
    ax.set_xlim(6.5, 9.2)
    ax.set_ylim(0.0, 1.12)
    ax.legend(frameon=False, loc="lower left", fontsize=6.5, handlelength=1.8)
    ax.text(-0.26, 1.11, "B", transform=ax.transAxes, fontsize=10.5, fontweight="bold", va="top")

    # Panel C: Contraction-thinning trade-off (72-h release vs alpha)
    ax = axes[2]
    for law, lbl, col, _ in law_styles:
        sub_mov = df_const[(df_const["law"] == law) & (~df_const["fixed_thickness"])]
        sub_fix = df_const[(df_const["law"] == law) & (df_const["fixed_thickness"])]
        ax.plot(sub_mov["alpha"], sub_mov["rel_72h_pct"], color=col, lw=1.6, marker="o", ms=3.5, label=f"{lbl} (mov)")
        ax.plot(sub_fix["alpha"], sub_fix["rel_72h_pct"], color=col, lw=1.1, ls="--", marker="s", ms=2.8, alpha=0.7)
    ax.axhline(df_const[df_const["alpha"] == 0.0]["rel_72h_pct"].iloc[0], color=SLATE, lw=0.8, ls=":", zorder=0)
    ax.set_xlabel(r"Contraction $\alpha$ ($\mathrm{pH^{-1}}$)")
    ax.set_ylabel("72-h urea release (%)")
    ax.set_xlim(-0.005, 0.158)
    ax.set_ylim(0, 92)
    ax.legend(frameon=False, loc="lower left", fontsize=6.0, handlelength=1.6)
    ax.text(0.08, 86, "Dashed: fixed thickness", fontsize=6.0, color=SLATE, ha="center")
    ax.text(-0.26, 1.11, "C", transform=ax.transAxes, fontsize=10.5, fontweight="bold", va="top")

    save_fig(fig, "fig2_thermodynamics_constitutive")


def make_figure_3(sweep_curves: dict[float, dict], df_sweep: pd.DataFrame) -> None:
    """Figure 3: Cumulative release (A), microsite pH (B), and ISO 18644 + Korsmeyer-Peppas n (C)."""
    fig, axes = plt.subplots(1, 3, figsize=(6.8, 2.7))
    plt.subplots_adjust(wspace=0.38)

    sel_alphas = [
        (-0.10, r"$\alpha=-0.10$", CRIMSON, "--"),
        (0.00, r"$\alpha=0.00$", SLATE, "-"),
        (0.05, r"$\alpha=+0.05$", AMBER, "-"),
        (0.10, r"$\alpha=+0.10$", TEAL, "-"),
        (0.15, r"$\alpha=+0.15$", NAVY, "-"),
        (0.20, r"$\alpha=+0.20$", PURPLE, "-."),
    ]

    # Panel A: 168-h cumulative release
    ax = axes[0]
    for a, lbl, col, ls in sel_alphas:
        c = sweep_curves[a]
        ax.plot(c["t_h"], c["release_pct"], color=col, lw=1.45, ls=ls, label=lbl)
    ax.plot([24.0], [15.0], marker="x", color="black", ms=5, zorder=6)
    ax.vlines(24.0, 0, 15.0, color="black", lw=0.75, ls=":")
    ax.hlines(15.0, 0, 24.0, color="black", lw=0.75, ls=":")
    ax.annotate(
        "ISO 18644\n(24 h ≤ 15%)",
        xy=(24.0, 15.0), xytext=(82.0, 10.0),
        fontsize=5.8, color="#111827", ha="center", va="center",
        bbox=dict(boxstyle="round,pad=0.18", fc="white", ec=SLATE, lw=0.5, alpha=0.9),
        arrowprops=dict(arrowstyle="->", color="#111827", lw=0.75),
    )
    ax.set_xlabel("Time (h)")
    ax.set_ylabel("Cumulative urea release (%)")
    ax.set_xlim(0, 168)
    ax.set_ylim(0, 105)
    ax.legend(frameon=False, loc="upper left", fontsize=5.8, ncol=1, handlelength=1.6, labelspacing=0.3)
    ax.text(-0.26, 1.11, "A", transform=ax.transAxes, fontsize=10.5, fontweight="bold", va="top")

    # Panel B: Microsite pH evolution
    ax = axes[1]
    for a, lbl, col, ls in sel_alphas:
        c = sweep_curves[a]
        ax.plot(c["t_h"], c["ph"], color=col, lw=1.45, ls=ls, label=lbl)
    ax.set_xlabel("Time (h)")
    ax.set_ylabel("Microsite pH")
    ax.set_xlim(0, 168)
    ax.set_ylim(6.4, 9.20)
    ax.text(-0.26, 1.11, "B", transform=ax.transAxes, fontsize=10.5, fontweight="bold", va="top")

    # Panel C: 24-h and 72-h release + Korsmeyer-Peppas n vs alpha
    ax = axes[2]
    ax.plot(df_sweep["alpha"], df_sweep["rel_72h_pct"], color=NAVY, lw=1.6, marker="o", ms=3.5, label="72-h release")
    ax.plot(df_sweep["alpha"], df_sweep["rel_24h_pct"], color=TEAL, lw=1.6, marker="s", ms=3.3, label="24-h release")
    ax.axhline(15.0, color=CRIMSON, lw=0.9, ls="--", label="ISO 24-h cap")
    ax.set_xlabel(r"Contraction $\alpha$ ($\mathrm{pH^{-1}}$)")
    ax.set_ylabel("Cumulative release (%)")
    ax.set_xlim(-0.11, 0.21)
    ax.set_ylim(0, 102)

    ax_r = ax.twinx()
    ax_r.spines["top"].set_visible(False)
    ax_r.spines["right"].set_color(AMBER)
    ax_r.plot(df_sweep["alpha"], df_sweep["kp_n"], color=AMBER, lw=1.3, ls=":", marker="^", ms=3.3, label="KP exponent n")
    ax_r.set_ylabel(r"Korsmeyer–Peppas $n$", color=AMBER)
    ax_r.tick_params(axis="y", colors=AMBER)
    ax_r.set_ylim(0.0, 1.48)

    lines1, labels1 = ax.get_legend_handles_labels()
    lines2, labels2 = ax_r.get_legend_handles_labels()
    ax.legend(
        lines1 + lines2, labels1 + labels2,
        frameon=True, facecolor="white", edgecolor="#E2E8F0", framealpha=0.92,
        loc="upper right", fontsize=5.6, handlelength=1.4, labelspacing=0.25,
    )
    ax.text(-0.26, 1.11, "C", transform=ax.transAxes, fontsize=10.5, fontweight="bold", va="top")

    save_fig(fig, "fig3_alpha_sweep_kinetics")


def make_figure_4(
    df_gsa7: pd.DataFrame,
    wc_grid: np.ndarray,
    wb_grid: np.ndarray,
    red_grid: np.ndarray,
    b200_grid: np.ndarray,
) -> None:
    """Figure 4: 7-parameter Sobol GSA indices (A) and 2D formulation design map (B)."""
    fig, axes = plt.subplots(1, 2, figsize=(6.8, 3.0), gridspec_kw={"width_ratios": [1.08, 1.0]})
    plt.subplots_adjust(wspace=0.38)

    ax = axes[0]
    short_labels = {
        "alpha": r"Contraction $\alpha$",
        "d_scale": r"$D_{\mathrm{eff}}$ uncertainty",
        "log10_urease": "Urease activity",
        "w_b": r"Borax loading $w_{\mathrm{B}}$",
        "w_c": r"Shell mass $w_{\mathrm{c}}$",
        "temp_c": r"Temperature $T$",
        "mesh_exp": r"Mesh exponent $m$",
    }
    df_plot = df_gsa7.iloc[::-1].reset_index(drop=True)
    y_pos = np.arange(len(df_plot))
    bar_h = 0.36

    s1 = np.clip(df_plot["S1"].to_numpy(), 0.0, 1.0)
    st = np.clip(df_plot["ST"].to_numpy(), 0.0, 1.0)
    s1_err_lo = np.maximum(0.0, s1 - np.clip(df_plot["S1_ci_low"].to_numpy(), 0.0, 1.0))
    s1_err_hi = np.maximum(0.0, np.clip(df_plot["S1_ci_high"].to_numpy(), 0.0, 1.0) - s1)
    st_err_lo = np.maximum(0.0, st - np.clip(df_plot["ST_ci_low"].to_numpy(), 0.0, 1.0))
    st_err_hi = np.maximum(0.0, np.clip(df_plot["ST_ci_high"].to_numpy(), 0.0, 1.0) - st)

    ax.barh(y_pos - bar_h / 2, s1, height=bar_h, color=LIGHT_BLUE, edgecolor=NAVY, lw=0.6,
            xerr=[s1_err_lo, s1_err_hi], error_kw=dict(lw=0.7, capsize=1.8, ecolor=NAVY), label=r"First-order $S_1$")
    ax.barh(y_pos + bar_h / 2, st, height=bar_h, color=NAVY, edgecolor=NAVY, lw=0.6,
            xerr=[st_err_lo, st_err_hi], error_kw=dict(lw=0.7, capsize=1.8, ecolor="#0F172A"), label=r"Total-order $S_T$")
    ax.set_yticks(y_pos)
    ax.set_yticklabels([short_labels[k] for k in df_plot["parameter"]], fontsize=7.5)
    ax.set_xlabel("Sobol sensitivity index (72-h release)")
    ax.set_xlim(0.0, max(0.75, float(np.max(st + st_err_hi)) + 0.05))
    ax.legend(frameon=False, loc="lower right", fontsize=7.0)
    ax.text(-0.28, 1.09, "A", transform=ax.transAxes, fontsize=10.5, fontweight="bold", va="top")

    ax = axes[1]
    wc_pct = wc_grid * 100.0
    wb_pct = wb_grid * 100.0
    cf = ax.contourf(wc_pct, wb_pct, red_grid, levels=12, cmap="YlGnBu")
    cbar = fig.colorbar(cf, ax=ax, pad=0.03, fraction=0.055)
    cbar.set_label("72-h release reduction (%)", fontsize=7.5)
    cbar.ax.tick_params(labelsize=7.0)

    ax.contour(wc_pct, wb_pct, b200_grid, levels=[0.35], colors=[CRIMSON], linewidths=1.8, linestyles=["--"])
    ax.annotate(
        r"0.35 kg B ha$^{-1}$" + "\n(200 kg urea/ha)",
        xy=(14.3, 9.25), xytext=(13.15, 7.6),
        fontsize=6.2, fontweight="bold", color=CRIMSON, ha="center",
        bbox=dict(boxstyle="round,pad=0.2", fc="white", ec=CRIMSON, alpha=0.9, lw=0.6),
        arrowprops=dict(arrowstyle="->", color=CRIMSON, lw=0.9),
    )

    ax.plot(12.0, 8.0, marker="*", ms=9.5, color=AMBER, markeredgecolor="black", markeredgewidth=0.7, zorder=6)
    ax.annotate(
        "Baseline\n(12%, 8%)",
        xy=(12.0, 8.0), xytext=(10.75, 6.15),
        fontsize=6.5, fontweight="bold", color="#111827", ha="center",
        bbox=dict(boxstyle="round,pad=0.2", fc="white", ec=SLATE, alpha=0.9, lw=0.6),
        arrowprops=dict(arrowstyle="->", color="#111827", lw=0.8),
    )
    ax.set_xlabel(r"Dry shell mass fraction $w_{\mathrm{c}}$ (wt%)")
    ax.set_ylabel(r"Borax decahydrate in shell $w_{\mathrm{B}}$ (wt%)")
    ax.text(-0.22, 1.09, "B", transform=ax.transAxes, fontsize=10.5, fontweight="bold", va="top")

    save_fig(fig, "fig4_sobol_gsa_design_space")


def make_figure_5(df_stress: pd.DataFrame, df_boron: pd.DataFrame) -> None:
    """Figure 5: Tropical urease/temperature stress tests (A) and boron hydrate safety matrix (B)."""
    fig, axes = plt.subplots(1, 2, figsize=(6.8, 2.9), gridspec_kw={"width_ratios": [1.05, 1.0]})
    plt.subplots_adjust(wspace=0.35)

    ax = axes[0]
    temps = [25.0, 30.0, 35.0]
    u_styles = [
        (0.25, "Low urease (0.25×)", AMBER, "s", "--"),
        (1.00, "Baseline urease (1.0×)", TEAL, "o", "-"),
        (3.00, "High urease (3.0×)", NAVY, "^", "-."),
    ]
    for u_val, lbl, col, mk, ls in u_styles:
        sub = df_stress[df_stress["urease_scale"] == u_val].sort_values("temp_c")
        ax.plot(sub["temp_c"], sub["reduction_72h_pct"], color=col, lw=1.6, marker=mk, ms=4.5, ls=ls, label=lbl)
    ax.set_xticks(temps)
    ax.set_xlabel("Floodwater temperature (°C)")
    ax.set_ylabel("72-h release reduction vs. null (%)")
    ax.set_xlim(24.0, 36.0)
    ymax = max(62.0, float(df_stress["reduction_72h_pct"].max()) + 18.0)
    ax.set_ylim(0, ymax)
    ax.legend(frameon=False, loc="upper right", fontsize=6.6, handlelength=1.8)
    ax.text(-0.22, 1.09, "A", transform=ax.transAxes, fontsize=10.5, fontweight="bold", va="top")

    ax = axes[1]
    sel = df_boron[
        df_boron["scenario"].isin(
            ["SBPKP base", "MADA average", "MADA thick-shell", "High-input base", "High-input max"]
        )
    ].copy()
    x = np.arange(len(sel))
    w = 0.36
    ax.bar(x - w / 2, sel["b_deca_kg_ha"], width=w, color=TEAL, edgecolor=NAVY, lw=0.6, label="Decahydrate (11.34% B)")
    ax.bar(x + w / 2, sel["b_anhyd_kg_ha"], width=w, color=AMBER, edgecolor="#78350F", lw=0.6, label="Anhydrous (21.49% B)")
    ax.axhline(0.35, color=CRIMSON, lw=1.3, ls="--", label=r"Gate (0.35 kg B ha$^{-1}$)")
    xlabels = ["80 kg\n12/8%", "140 kg\n12/8%", "140 kg\n15/8%", "200 kg\n12/8%", "200 kg\n15/10%"]
    ax.set_xticks(x)
    ax.set_xticklabels(xlabels, fontsize=6.7)
    ax.set_ylabel(r"Seasonal boron input (kg B ha$^{-1}$)")
    ax.set_ylim(0, 0.85)
    ax.legend(frameon=False, loc="upper left", fontsize=6.3)
    ax.text(-0.22, 1.09, "B", transform=ax.transAxes, fontsize=10.5, fontweight="bold", va="top")

    save_fig(fig, "fig5_tropical_stress_boron")


if __name__ == "__main__":
    run_all_analyses()
