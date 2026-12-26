"""Mass-conserving moving-boundary spherical FVM-MOL solver for core-shell coated urea.

Couples:
1. Exact spherical core-shell geometry and dry-to-hydrated volume mapping.
2. External flooded soil-water microsite urease hydrolysis and pH buffering.
3. Parameterised pH-dependent volumetric contraction or anionic Donnan swelling.
4. Competing hydrogel diffusivity constitutive laws (Lustig-Peppas + Nielsen,
   Ogston + Nielsen, and simple steric exponential).
5. Moving-boundary finite-volume method of lines (FVM-MOL) enforcing exact
   global mass conservation.
"""

from __future__ import annotations

from dataclasses import dataclass
import numpy as np
from scipy.integrate import solve_ivp

from .thermodynamics import (
    M_UREA,
    R_GAS,
    RHO_UREA,
    T_REF,
    c_sat_urea,
    d0_urea_water,
    frac_borate,
    pka_ammonium,
)


@dataclass(frozen=True)
class ModelParams:
    """Parameter configuration for a single spherical core-shell urea granule."""

    # Geometry and dry shell formulation
    r_c: float = 1.5e-3             # m (solid urea core radius)
    w_c: float = 0.12               # dry shell mass fraction of coated granule
    w_b: float = 0.08               # borax decahydrate mass fraction of dry shell
    w_sio2: float = 0.17            # RHA amorphous nanosilica mass fraction of dry shell
    rho_pectin: float = 1500.0      # kg m^-3
    rho_sio2: float = 2200.0        # kg m^-3
    rho_borax: float = 1730.0       # kg m^-3

    # Hydrated network properties
    phi_p0: float = 0.45            # baseline hydrated solid (polymer+filler) volume fraction
    phi_max: float = 0.88           # dense packing upper bound
    xi_0: float = 1.5e-9            # m (baseline effective correlation length)
    r_s: float = 0.25e-9            # m (urea hydrodynamic/molecular radius)
    r_f: float = 0.50e-9            # m (polymer chain radius for Ogston law)
    y_star: float = 1.2             # Lustig-Peppas free-volume scaling factor
    aspect_sio2: float = 2.0        # RHA nanosilica effective aspect ratio (Nielsen)
    mesh_exp: float = -1.0 / 3.0    # mesh-size volume scaling exponent (xi ~ f_V^(-m))
    d_eff0_25c: float = 2.48e-13    # m^2 s^-1 baseline shell diffusivity at 25 C, pH 6.5
    d_scale: float = 1.0            # structural Flory-Rehner diffusivity multiplier (0.5-2.0)

    # Contraction / swelling parameterisation
    alpha: float = 0.10             # pH^-1 (>0 contraction, 0 null, <0 Donnan swelling)
    constitutive_law: str = "lustig_peppas"  # 'lustig_peppas', 'ogston', 'steric'
    fixed_thickness: bool = False   # diagnostic switch to disable moving-boundary thinning

    # Environment and microsite reaction-buffering kinetics
    temp_c: float = 30.0            # deg C (tropical Malaysian paddy baseline)
    ph_0: float = 6.5               # baseline floodwater pH
    fixed_ph: float | None = None   # if set, fixes shell/microsite pH (for buffered assays)
    delta_pkb: float = 0.0          # shift in apparent boric acid pKB
    urease_scale: float = 1.0       # dimensionless multiplier on baseline V_max
    v_max_25c: float = 1.0e-3       # mol urea m^-3 s^-1 (from Malaysian paddy soil range)
    ea_urease: float = 45000.0      # J mol^-1
    k_m_urease: float = 10.0        # mol m^-3 (10 mM)
    l_ms: float = 0.5e-3            # m (external flooded microsite layer thickness)
    beta_soil: float = 20.0         # mol m^-3 pH^-1 (soil pore-water buffer capacity)
    k_ex_urea: float = 1.5e-5       # s^-1 (microsite urea dispersion exchange rate)
    k_ex_alk: float = 2.5e-6        # s^-1 (stagnant floodwater alkalinity dissipation rate)
    k_m_ext: float = 2.0e-7         # m s^-1 (external boundary-layer mass transfer coeff)

    # Hydration lag parameters
    t_lag_ref_h: float = 2.0        # h at w_c = 0.12, 25 C
    ea_hyd: float = 18700.0         # J mol^-1

    # Numerical discretisation
    n_cells: int = 20               # spherical finite-volume shells
    t_end_h: float = 168.0          # h (7-day simulation window)


def compute_geometry(params: ModelParams) -> dict[str, float]:
    """Compute exact spherical core-shell volumes, masses, and baseline thicknesses."""
    w_pectin = 1.0 - params.w_sio2 - params.w_b
    if w_pectin <= 0.0:
        raise ValueError("Dry shell mass fractions exceed 1.0.")

    rho_s = 1.0 / (
        w_pectin / params.rho_pectin
        + params.w_sio2 / params.rho_sio2
        + params.w_b / params.rho_borax
    )
    v_core = (4.0 / 3.0) * np.pi * params.r_c**3
    m_core0 = RHO_UREA * v_core
    m_shell_dry = m_core0 * (params.w_c / (1.0 - params.w_c))
    v_shell_dry = m_shell_dry / rho_s
    delta_dry = params.r_c * (
        (1.0 + (params.w_c / (1.0 - params.w_c)) * (RHO_UREA / rho_s)) ** (1.0 / 3.0) - 1.0
    )

    v_sw0 = v_shell_dry / params.phi_p0
    r_o0 = (params.r_c**3 + 3.0 * v_sw0 / (4.0 * np.pi)) ** (1.0 / 3.0)
    delta_0 = r_o0 - params.r_c

    phi_sio2_dry = params.w_sio2 * (rho_s / params.rho_sio2)
    v_ms = (4.0 / 3.0) * np.pi * ((r_o0 + params.l_ms) ** 3 - r_o0**3)

    # Effective coupled borate pool concentration (mol B m^-3 across shell + microsite water)
    mw_borax_deca = 0.381372  # kg mol^-1
    moles_b_shell = 4.0 * (params.w_b * m_shell_dry) / mw_borax_deca
    v_water_coupled = (1.0 - params.phi_p0) * v_sw0 + v_ms
    c_borate_eff = moles_b_shell / v_water_coupled

    # Pectin carboxylate concentration in coupled water (for explicit buffer evaluation)
    # Galacturonic acid monomer ~0.194 kg mol^-1; ~50% free carboxyl (DE ~ 50%)
    moles_cooh = 0.50 * (w_pectin * m_shell_dry) / 0.194
    c_pectin_eff = moles_cooh / v_water_coupled

    return {
        "w_pectin": w_pectin,
        "rho_s": rho_s,
        "v_core": v_core,
        "m_core0": m_core0,
        "m_shell_dry": m_shell_dry,
        "v_shell_dry": v_shell_dry,
        "delta_dry": delta_dry,
        "v_sw0": v_sw0,
        "r_o0": r_o0,
        "delta_0": delta_0,
        "phi_sio2_dry": phi_sio2_dry,
        "v_ms": v_ms,
        "v_water_coupled": v_water_coupled,
        "r_v_ms": v_ms / v_water_coupled,
        "c_borate_eff": c_borate_eff,
        "c_pectin_eff": c_pectin_eff,
    }


def compute_t_lag_s(params: ModelParams, geom: dict[str, float]) -> float:
    """Hydration lag time (seconds) scaling with delta_dry^2 and Arrhenius diffusivity."""
    ref_params = ModelParams(r_c=params.r_c, w_c=0.12, w_b=0.08, w_sio2=0.17)
    ref_geom = compute_geometry(ref_params)
    temp_k = params.temp_c + 273.15
    arrh = np.exp((params.ea_hyd / R_GAS) * (1.0 / temp_k - 1.0 / T_REF))
    t_lag_h = params.t_lag_ref_h * (geom["delta_dry"] / ref_geom["delta_dry"]) ** 2 * arrh
    return float(t_lag_h * 3600.0)


def volume_ratio(ph: float, params: ModelParams) -> float:
    """Compute instantaneous swollen shell volume ratio f_V = V(pH) / V_sw0."""
    if params.alpha >= 0.0:
        fb_now = frac_borate(ph, params.temp_c, delta_pkb=params.delta_pkb)
        fb_0 = frac_borate(params.ph_0, params.temp_c, delta_pkb=params.delta_pkb)
        fb_ref_hi = frac_borate(9.0, 25.0, delta_pkb=0.0)
        fb_ref_lo = frac_borate(6.5, 25.0, delta_pkb=0.0)
        g_b = max(0.0, fb_now - fb_0) / (fb_ref_hi - fb_ref_lo)
        f_v = 1.0 - 2.5 * params.alpha * g_b * (params.w_b / 0.08)
        f_v_min = params.phi_p0 / params.phi_max
        return float(max(f_v_min, f_v))
    else:
        f_v = 1.0 - params.alpha * max(0.0, ph - params.ph_0)
        return float(min(2.5, f_v))


def structural_hindrance(
    phi_p: float,
    xi: float,
    phi_sio2_sw: float,
    params: ModelParams,
) -> float:
    """Evaluate constitutive hindrance factor H for the selected transport law."""
    nielsen = (1.0 - phi_sio2_sw) / (1.0 + 0.5 * params.aspect_sio2 * phi_sio2_sw)
    law = params.constitutive_law
    if law == "lustig_peppas":
        steric = max(1e-6, 1.0 - params.r_s / xi)
        free_vol = np.exp(-params.y_star * phi_p / (1.0 - phi_p))
        return float(steric * free_vol * nielsen)
    elif law == "ogston":
        obs = np.exp(-((params.r_s + params.r_f) / params.r_f) * np.sqrt(phi_p))
        return float(obs * nielsen)
    elif law == "steric":
        return float(np.exp(-params.r_s / xi))
    else:
        raise ValueError(f"Unknown constitutive_law: {law}")


def shell_state_from_ph(
    ph: float,
    params: ModelParams,
    geom: dict[str, float],
    h_0: float,
) -> tuple[float, float, float, float, float]:
    """Return (f_V, phi_p, xi, delta, D_eff) at a given microsite/shell pH."""
    f_v = volume_ratio(ph, params)
    phi_p = params.phi_p0 / f_v
    # xi(pH) = xi_0 * f_V^(-m), where m = -1/3 gives xi ~ f_V^(+1/3)
    xi = params.xi_0 * (f_v ** (-params.mesh_exp))
    if params.fixed_thickness:
        delta = geom["delta_0"]
    else:
        r_o = (params.r_c**3 + 3.0 * geom["v_sw0"] * f_v / (4.0 * np.pi)) ** (1.0 / 3.0)
        delta = r_o - params.r_c

    phi_sio2_sw = geom["phi_sio2_dry"] * phi_p
    h_now = structural_hindrance(phi_p, xi, phi_sio2_sw, params)
    temp_ratio = d0_urea_water(params.temp_c) / d0_urea_water(25.0)
    d_eff = params.d_scale * params.d_eff0_25c * temp_ratio * (h_now / h_0)
    return f_v, phi_p, xi, delta, float(d_eff)


def run_simulation(
    params: ModelParams,
    eval_times_h: np.ndarray | None = None,
) -> dict[str, np.ndarray | float]:
    """Solve the coupled spherical core-shell PDE-ODE system."""
    geom = compute_geometry(params)
    t_lag_s = compute_t_lag_s(params, geom)
    t_end_s = params.t_end_h * 3600.0

    if eval_times_h is None:
        eval_times_h = np.linspace(0.0, params.t_end_h, int(params.t_end_h * 4) + 1)
    eval_times_s = np.asarray(eval_times_h, dtype=float) * 3600.0

    # Baseline structural hindrance at pH_0
    phi_sio2_sw0 = geom["phi_sio2_dry"] * params.phi_p0
    h_0 = structural_hindrance(params.phi_p0, params.xi_0, phi_sio2_sw0, params)

    c_sat = c_sat_urea(params.temp_c)
    v_core = geom["v_core"]
    m_core0 = geom["m_core0"]
    v_ms = geom["v_ms"]
    r_c = params.r_c
    n_cells = params.n_cells

    # Precompute dimensionless FVM coordinates on eta in [0, 1]
    eta_faces = np.linspace(0.0, 1.0, n_cells + 1)
    eta_centers = 0.5 * (eta_faces[:-1] + eta_faces[1:])

    # Urease temperature scaling and equilibrium pH ceiling
    temp_k = params.temp_c + 273.15
    v_max_t = (
        params.urease_scale
        * params.v_max_25c
        * np.exp(-(params.ea_urease / R_GAS) * (1.0 / temp_k - 1.0 / T_REF))
    )
    ph_eq = pka_ammonium(params.temp_c) - 0.05

    # State vector y = [M_core, m_0, ..., m_{N-1}, M_rel, C_ext, pH]
    idx_m_start = 1
    idx_m_end = 1 + n_cells
    idx_m_rel = idx_m_end
    idx_c_ext = idx_m_rel + 1
    idx_ph = idx_c_ext + 1

    def rhs(_t: float, y: np.ndarray) -> np.ndarray:
        dy = np.zeros_like(y)
        m_core = y[0]
        m_cells = y[idx_m_start:idx_m_end]
        c_ext = max(0.0, y[idx_c_ext])
        ph = params.fixed_ph if params.fixed_ph is not None else float(np.clip(y[idx_ph], 4.0, 10.5))

        _, _, _, delta, d_eff = shell_state_from_ph(ph, params, geom, h_0)

        r_faces = r_c + eta_faces * delta
        r_centers = r_c + eta_centers * delta
        v_cells = (4.0 / 3.0) * np.pi * (r_faces[1:] ** 3 - r_faces[:-1] ** 3)
        c_cells = m_cells / v_cells

        # Core boundary concentration (constant C_sat while solid urea remains)
        if m_core >= v_core * c_sat:
            c_core = c_sat
        else:
            c_core = max(0.0, m_core) / v_core

        # Diffusive fluxes across all N+1 spherical interfaces (kg s^-1)
        q = np.empty(n_cells + 1, dtype=float)
        # Inner core-shell interface
        q[0] = 4.0 * np.pi * (r_c**2) * d_eff * (c_core - c_cells[0]) / (r_centers[0] - r_c)
        # Interior shell interfaces
        if n_cells > 1:
            q[1:n_cells] = (
                4.0
                * np.pi
                * (r_faces[1:n_cells] ** 2)
                * d_eff
                * (c_cells[:-1] - c_cells[1:])
                / (r_centers[1:] - r_centers[:-1])
            )
        # Outer shell-microsite interface (series resistance)
        r_o = r_faces[-1]
        dr_outer = r_o - r_centers[-1]
        q[n_cells] = 4.0 * np.pi * (r_o**2) * (c_cells[-1] - c_ext) / (
            dr_outer / d_eff + 1.0 / params.k_m_ext
        )

        # Exact mass-conserving updates
        dy[0] = -q[0]
        dy[idx_m_start:idx_m_end] = q[:-1] - q[1:]
        dy[idx_m_rel] = q[n_cells]

        # External microsite urea balance (kg m^-3 s^-1)
        c_ext_mol = c_ext / M_UREA
        r_u = (
            v_max_t
            * np.exp(-0.15 * (ph - 7.5) ** 2)
            * (c_ext_mol / (params.k_m_urease + c_ext_mol))
        )
        dy[idx_c_ext] = q[n_cells] / v_ms - r_u * M_UREA - params.k_ex_urea * c_ext

        # Microsite/shell pH evolution
        if params.fixed_ph is not None:
            dy[idx_ph] = 0.0
        else:
            fb = frac_borate(ph, params.temp_c, delta_pkb=params.delta_pkb)
            beta_borate = 2.303 * geom["c_borate_eff"] * fb * (1.0 - fb)
            # Pectin carboxylate pKa = 3.5 -> negligible across pH 6.5-9.0
            f_pec = 1.0 / (1.0 + 10.0 ** (3.5 - ph))
            beta_pectin = 2.303 * geom["c_pectin_eff"] * f_pec * (1.0 - f_pec)
            # Volume-consistent coupled-water pH balance (r_v = V_ms / V_water_coupled)
            r_v = geom["r_v_ms"]
            beta_tot = r_v * params.beta_soil + beta_borate + beta_pectin

            ceiling_damp = 1.0 - np.exp(-max(0.0, ph_eq - ph) / 0.25)
            dy[idx_ph] = (2.0 * r_v * r_u / beta_tot) * ceiling_damp - params.k_ex_alk * (ph - params.ph_0)

        return dy

    y0 = np.zeros(n_cells + 4, dtype=float)
    y0[0] = m_core0
    y0[idx_ph] = params.fixed_ph if params.fixed_ph is not None else params.ph_0

    # Integrate post-lag phase
    mask_post = eval_times_s >= t_lag_s
    t_eval_post = eval_times_s[mask_post]
    if len(t_eval_post) == 0 or t_eval_post[0] > t_lag_s:
        t_solve_eval = np.concatenate(([t_lag_s], t_eval_post))
        drop_first = True
    else:
        t_solve_eval = t_eval_post
        drop_first = False

    sol = solve_ivp(
        rhs,
        (t_lag_s, t_end_s),
        y0,
        method="BDF",
        t_eval=t_solve_eval,
        rtol=1e-7,
        atol=1e-11,
    )
    if not sol.success:
        raise RuntimeError(f"BDF solver failed: {sol.message}")

    y_post = sol.y[:, 1:] if drop_first else sol.y
    n_pre = int(np.sum(~mask_post))

    # Assemble full time series including hydration lag period
    y_full = np.zeros((y0.size, eval_times_s.size), dtype=float)
    if n_pre > 0:
        y_full[:, :n_pre] = y0[:, None]
    y_full[:, n_pre:] = y_post

    m_core_ts = y_full[0, :]
    m_shell_ts = np.sum(y_full[idx_m_start:idx_m_end, :], axis=0)
    m_rel_ts = y_full[idx_m_rel, :]
    c_ext_ts = y_full[idx_c_ext, :]
    ph_ts = y_full[idx_ph, :]

    release_frac = m_rel_ts / m_core0
    total_mass = m_core_ts + m_shell_ts + m_rel_ts
    max_mass_err_pct = float(np.max(np.abs(total_mass - m_core0) / m_core0) * 100.0)

    # Derived diagnostic time series
    f_v_ts = np.empty_like(ph_ts)
    phi_p_ts = np.empty_like(ph_ts)
    xi_ts = np.empty_like(ph_ts)
    delta_ts = np.empty_like(ph_ts)
    d_eff_ts = np.empty_like(ph_ts)
    for k, ph_val in enumerate(ph_ts):
        f_v_ts[k], phi_p_ts[k], xi_ts[k], delta_ts[k], d_eff_ts[k] = shell_state_from_ph(
            float(ph_val), params, geom, h_0
        )

    # Helper to interpolate metrics at exact hours
    def interp_at(hour: float, arr: np.ndarray) -> float:
        return float(np.interp(hour, eval_times_h, arr))

    # Breakthrough lag time (2% release) and t50 (50% release)
    def crossing_time(target_frac: float) -> float:
        idx = np.where(release_frac >= target_frac)[0]
        if len(idx) == 0:
            return float("nan")
        j = int(idx[0])
        if j == 0:
            return float(eval_times_h[0])
        f0, f1 = release_frac[j - 1], release_frac[j]
        t0, t1 = eval_times_h[j - 1], eval_times_h[j]
        if f1 == f0:
            return float(t1)
        return float(t0 + (target_frac - f0) * (t1 - t0) / (f1 - f0))

    return {
        "t_h": eval_times_h,
        "release_frac": release_frac,
        "release_pct": release_frac * 100.0,
        "ph": ph_ts,
        "c_ext": c_ext_ts,
        "f_v": f_v_ts,
        "phi_p": phi_p_ts,
        "xi_nm": xi_ts * 1e9,
        "delta_um": delta_ts * 1e6,
        "d_eff": d_eff_ts,
        "t_lag_hyd_h": t_lag_s / 3600.0,
        "t_lag_2pct_h": crossing_time(0.02),
        "t50_h": crossing_time(0.50),
        "rel_24h_pct": interp_at(24.0, release_frac * 100.0),
        "rel_72h_pct": interp_at(72.0, release_frac * 100.0),
        "rel_168h_pct": interp_at(168.0, release_frac * 100.0),
        "ph_72h": interp_at(72.0, ph_ts),
        "f_v_72h": interp_at(72.0, f_v_ts),
        "d_eff_72h": interp_at(72.0, d_eff_ts),
        "delta_dry_um": geom["delta_dry"] * 1e6,
        "delta_0_um": geom["delta_0"] * 1e6,
        "max_mass_err_pct": max_mass_err_pct,
    }
